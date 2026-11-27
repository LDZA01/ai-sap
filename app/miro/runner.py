"""Run the recorded MIRO flow inside one queue-owned SAP session."""

from __future__ import annotations

from contextlib import contextmanager
from dataclasses import dataclass
from decimal import Decimal
from hashlib import sha256
from io import BytesIO
from types import SimpleNamespace
from zipfile import BadZipFile

import json
import logging
import os
import re
import time

from app.miro.flow import (
    DevMiroOutcome, MiroDevFlowBlocked, MiroInvoiceInputError, PERIOD_ADJUSTMENT,
    finish_dev_invoice, normalize_dev_invoice, sap_amount,
)
from app.miro.reconciliation import (
    AMOUNT_READ_ERRORS, SAP_READ_ERRORS, SapMiroReconciliation, amount_column, amount_editability, column_text,
)
from app.miro.selectors import MAPPINGS, PAYMENT, PREPOST_CONSTANTS, SelectorRegistry
from app.miro.workbook import (
    UNCONFIRMED_POST_MESSAGE, LiveMiroBlocked, _directory, _hash, _read_configured_workbook,
    _validate, parse_workbook, prepare_working_output_headers, source_path,
    write_miro_blocked, write_miro_dev_simulation_pass, write_miro_dev_skip, write_miro_posted,
)


QAS_TARGET = ('QAS', '240')


def supported_target(environment, client):
    return (environment, client) == QAS_TARGET or (
        environment == 'PRD' and isinstance(client, str) and re.fullmatch(r'[0-9]{3}', client) is not None)


NET_DUE_DATE_IN_PAST = re.compile(r'Net due date on [0-9]{2}\.[0-9]{2}\.[0-9]{4} is in the past\.?', re.I)
PAYMENT_TERMS_REVIEW = 'Terms of payment to be changed; please check'
PRIOR_UNCONFIRMED_POST_MESSAGE = 'มีคำสั่ง Post จากรอบก่อน กรุณาตรวจเลข AP ใน SAP ก่อนทำรายการนี้อีกครั้ง'
BUSINESS_PLACE_REQUIRED = 'Make an entry in mandatory field "Bus.Place/Sectn"'
LEGACY_PO_ITEMS_TABLE = ('usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/subITEMS:SAPLMR1M:6010/tabsITEMTAB/tabpITEMS_PO/'
                         'ssubTABS:SAPLMR1M:6020/subITEM:SAPLMR1M:6310/tblSAPLMR1MTC_MR1M')

FIELD_KEYS = {
    ('Payer Company', 0): 'payer_company',
    ('Billing Date', 0): 'invoice_date',
    ('Billing Date', 1): 'posting_date',
    ('Billing Document', 0): 'billing_document',
    ('Amount THB', 0): 'amount_thb',
    ('Reference Document', 0): 'reference_document',
    ('Baseline Payment Dte', 0): 'baseline_payment_date',
}
CONSTANT_KEYS = {
    'currency:THB': 'currency_thb',
    'business_place:0000': 'business_place',
}
REQUIRED_QAS_EVIDENCE = (
    'payer_company', 'invoice_date', 'posting_date',
    'billing_document', 'amount_thb', 'currency_thb', 'business_place',
    'status_bar', 'payment_tab', 'reference_document', 'payment_terms',
    'cash_discount_days', 'baseline_payment_date',
)
REQUIRED_DEV_EVIDENCE = REQUIRED_QAS_EVIDENCE + (
    'calculate_tax', 'delivery_type', 'balance_difference', 'simulation_action', 'simulation_result',
)
DEV_PAYMENT_CONTROLS = {
    'payment_terms': (PAYMENT + 'ctxtINVFO-ZTERM', 'GuiCTextField'),
    'cash_discount_days': (PAYMENT + 'txtINVFO-ZBD1T', 'GuiTextField'),
    'baseline_payment_date': (PAYMENT + 'ctxtINVFO-ZFBDT', 'GuiCTextField'),
}
DEV_SIMULATION_CONTROLS = ('simulation_action', 'simulation_result')
DEV_SIMULATION_RECORDINGS = {
    'simulation_action': ('VERIFIED_FROM_RECORDING', 'tbar[1]/btn[43]'),
    'simulation_result': ('VERIFIED_FROM_XAML', 'usr/txtRM08R-SALDO'),
}
REQUIRED_DEV_ENTRY_EVIDENCE = tuple(
    key for key in REQUIRED_DEV_EVIDENCE if key not in DEV_PAYMENT_CONTROLS and key not in DEV_SIMULATION_CONTROLS
)
@dataclass(frozen=True)
class FieldAssignment:
    key: str
    selector: str
    value: str


@dataclass(frozen=True)
class LiveReadiness:
    ready: bool
    blockers: tuple[str, ...]
    status: str

    @property
    def selector_check_only(self) -> bool:
        return bool(self.blockers) and all(
            code.startswith('SELECTOR_NOT_QAS_VERIFIED:') for code in self.blockers
        )


@dataclass(frozen=True)
class LocalMiroEntry:
    registry: SelectorRegistry
    assignments: tuple[FieldAssignment, ...] | None
    payer_company: str | None = None


def _registry_readiness(registry: SelectorRegistry, keys=REQUIRED_QAS_EVIDENCE) -> tuple[str, ...]:
    statuses = {item['key']: item['status'] for item in registry.classification()}
    blockers = []
    for key in keys:
        if statuses.get(key) != 'VERIFIED_IN_QAS':
            blockers.append(f'SELECTOR_NOT_QAS_VERIFIED:{key}')
    return tuple(blockers)


def _dev_simulation_selector(registry: SelectorRegistry, key):
    item = registry._selectors.get(key, {})
    status, selector = item.get('status'), item.get('selector')
    if status == 'VERIFIED_IN_QAS' or (status, selector) == DEV_SIMULATION_RECORDINGS[key]:
        return selector
    return None


def _dev_simulation_selectors_ready(registry: SelectorRegistry):
    return all(_dev_simulation_selector(registry, key) for key in DEV_SIMULATION_CONTROLS)


def _selector_blockers(*, dev=False) -> tuple[str, ...]:
    try:
        return _registry_readiness(SelectorRegistry.load(), REQUIRED_DEV_ENTRY_EVIDENCE if dev else REQUIRED_QAS_EVIDENCE)
    except Exception:
        return ('SELECTOR_REGISTRY_UNAVAILABLE',)


def local_miro_dev_readiness() -> LiveReadiness:
    """Check selector evidence for Web Dev, which does not discover or attach to SAP."""
    blockers = _selector_blockers(dev=True)
    return LiveReadiness(not blockers, blockers, 'READY_FOR_PROFILE_SESSION' if not blockers else 'BLOCKED')


def _plain_text(row: dict, name: str) -> str:
    value = row.get(name)
    # No culture/date/number formatting is inferred from the workbook display
    # format. A non-text cell must be resolved by the business owner first.
    if type(value) is not str or not value.strip():
        raise LiveMiroBlocked(f'WORKBOOK_VALUE_FORMAT_UNVERIFIED:{name}')
    return value


def build_field_assignments(row: dict, registry: SelectorRegistry, *, dev=False) -> tuple[FieldAssignment, ...]:
    """Translate the legacy mappings. Web Dev verifies hidden Payment fields after opening their tab."""
    blockers = _registry_readiness(registry, REQUIRED_DEV_ENTRY_EVIDENCE if dev else REQUIRED_QAS_EVIDENCE)
    if blockers:
        raise LiveMiroBlocked('REQUIRED_QAS_SELECTOR_EVIDENCE_MISSING')
    assignments: list[FieldAssignment] = []
    occurrence: dict[str, int] = {}
    for field_name, recorded_selector in MAPPINGS:
        offset = occurrence.get(field_name, 0)
        occurrence[field_name] = offset + 1
        key = FIELD_KEYS[(field_name, offset)]
        selector = registry.mapping_selector(field_name, recorded_selector)
        assignments.append(FieldAssignment(key, selector, _plain_text(row, field_name)))
    for label, value, recorded_selector in PREPOST_CONSTANTS:
        selector = registry.mapping_selector(label, recorded_selector)
        assignments.append(FieldAssignment(CONSTANT_KEYS[label], selector, value))
    for key in ('payment_terms', 'cash_discount_days'):
        item = registry._selectors.get(key)
        if not item or not item['selector'] or (not dev and item['status'] != 'VERIFIED_IN_QAS'):
            raise LiveMiroBlocked(f'SELECTOR_NOT_QAS_VERIFIED:{key}')
        if dev and item['selector'] != DEV_PAYMENT_CONTROLS[key][0]:
            raise LiveMiroBlocked(f'SAP_PAYMENT_SELECTOR_MISMATCH:{key}')
        assignments.append(FieldAssignment(key, item['selector'], ''))
    tab = registry._selectors.get('payment_tab')
    if not tab or tab['status'] != 'VERIFIED_IN_QAS' or not tab['selector']:
        raise LiveMiroBlocked('SELECTOR_NOT_QAS_VERIFIED:payment_tab')
    assignments.append(FieldAssignment('payment_tab', tab['selector'], ''))
    return tuple(assignments)


def _session_identity(session, expected_session_id: str, *, allow_modal=False, target=QAS_TARGET) -> None:
    try:
        if session.Id != expected_session_id or session.Busy not in (False, 0):
            raise LiveMiroBlocked('SAP_SESSION_IDENTITY_OR_BUSY_REJECTED')
        info = session.Info
        system_id, client = info.SystemName, info.Client
        transaction = info.Transaction
        program, screen = info.Program, str(info.ScreenNumber)
        if ((system_id, client) != target
                or transaction != 'MIRO' or program not in {'SAPLMR1M', 'SAPLFDCB'}
                or not re.fullmatch(r'[0-9]{1,4}', screen)):
            raise LiveMiroBlocked('SAP_SESSION_CONTEXT_REJECTED')
        if not allow_modal and session.FindById('wnd[1]', False) is not None:
            raise LiveMiroBlocked('SAP_POPUP_REQUIRES_OPERATOR_REVIEW')
    except LiveMiroBlocked:
        raise
    except Exception:
        raise LiveMiroBlocked('SAP_SESSION_METADATA_UNAVAILABLE') from None


class VerifiedMiroDevScreen:
    """Only the input, validation, and simulation actions verified for MIRO Dev."""

    def __init__(self, session, session_id, registry, check, *, target=QAS_TARGET):
        self.session = session
        self.session_id = session_id
        self.registry = registry
        self.check = check
        self.target = target
        self.posting_date = None
        self._verified_payment = {}
        self._net_due_date_acknowledged = False
        self._payment_terms_acknowledged = False

    def _wait_for_idle(self):
        deadline = time.monotonic() + 10
        while True:
            self.check()
            if self.session.Id != self.session_id or time.monotonic() >= deadline:
                raise LiveMiroBlocked('SAP_SESSION_IDENTITY_OR_BUSY_REJECTED')
            if self.session.Busy in (False, 0):
                return
            time.sleep(0.1)

    def _context(self, *, modal=False):
        self._wait_for_idle()
        _session_identity(self.session, self.session_id, allow_modal=modal, target=self.target)

    def _find(self, path, allowed_types, *, key='window'):
        component = self.session.FindById(path, False)
        if component is None:
            raise LiveMiroBlocked(f'SAP_CONTROL_ID_OR_TYPE_UNVERIFIED:{key}:NOT_FOUND')
        if component.Id != f'{self.session_id}/{path}':
            raise LiveMiroBlocked(f'SAP_CONTROL_ID_OR_TYPE_UNVERIFIED:{key}:ID_MISMATCH')
        if component.Type not in allowed_types:
            raise LiveMiroBlocked(f'SAP_CONTROL_ID_OR_TYPE_UNVERIFIED:{key}:TYPE_MISMATCH')
        return component

    def _control(self, key, allowed_types, *, window=0, editable=False):
        self._context(modal=window == 1)
        metadata = self.registry._selectors.get(key)
        if (not metadata or not metadata['selector'] or (metadata['status'] != 'VERIFIED_IN_QAS'
                             and self._verified_payment.get(key) != metadata['selector'])):
            raise LiveMiroBlocked(f'SELECTOR_NOT_QAS_VERIFIED:{key}')
        component = self._find(f'wnd[{window}]/{metadata["selector"]}', allowed_types, key=key)
        if editable and component.Changeable not in (True, 1):
            raise LiveMiroBlocked(f'SAP_FIELD_NOT_EDITABLE:{key}')
        return component

    def _text(self, key, value, *, window=0, reenter=False):
        component = self._control(key, ('GuiTextField', 'GuiCTextField'), window=window)
        if not reenter and component.Text.strip() == value:
            return
        if component.Changeable not in (True, 1):
            raise LiveMiroBlocked(f'SAP_FIELD_NOT_EDITABLE:{key}')
        if reenter:
            self.check()
            component.SetFocus()
            component.Text = ''
        component.Text = value
        observed = self._control(key, ('GuiTextField', 'GuiCTextField'), window=window).Text.strip()
        if key == 'amount_thb':
            if sap_amount(observed) == Decimal(value):
                return
        elif observed == value:
            return
        raise LiveMiroBlocked(f'SAP_FIELD_READBACK_MISMATCH:{key}')

    def _enter_company(self, company):
        context = _dev_selector_check_context(self)
        title = f'Enter Incoming Invoice: Company Code {company}'
        if not context[3]:
            main = self._find('wnd[0]', ('GuiMainWindow',))
            current_title = main.Text.strip()
            if current_title == title:
                return
            if (context != ('MIRO', 'SAPLMR1M', '6000', False)
                    or not re.fullmatch(r'Enter Incoming Invoice: Company Code [A-Za-z0-9]{4}', current_title)):
                raise LiveMiroBlocked('SAP_COMPANY_CODE_MISMATCH')

        metadata = self.registry._selectors.get('payer_company', {})
        if metadata.get('status') != 'VERIFIED_IN_QAS' or metadata.get('selector') != 'usr/ctxtBKPF-BUKRS':
            raise LiveMiroBlocked('SELECTOR_NOT_QAS_VERIFIED:payer_company')
        if not context[3]:
            # UiPath opens Enter Company Code with F7 when MIRO already shows the previous company.
            self.check()
            main.SendVKey(7)
            context = _dev_selector_check_context(self)
        expected_context = ('MIRO', 'SAPLACHD', '1000', True)
        if context != expected_context:
            raise LiveMiroBlocked('SAP_COMPANY_CODE_DIALOG_MISMATCH')
        path = f'wnd[1]/{metadata["selector"]}'
        field = self._find(path, ('GuiCTextField',), key='payer_company')
        if field.Changeable not in (True, 1):
            raise LiveMiroBlocked('SAP_FIELD_NOT_EDITABLE:payer_company')
        self.check()
        field.Text = company
        if _dev_selector_check_context(self) != expected_context:
            raise LiveMiroBlocked('SAP_COMPANY_CODE_DIALOG_MISMATCH')
        if self._find(path, ('GuiCTextField',), key='payer_company').Text.strip() != company:
            raise LiveMiroBlocked('SAP_FIELD_READBACK_MISMATCH:payer_company')
        self.check()
        self._find('wnd[1]', ('GuiModalWindow',)).SendVKey(0)
        self._context()
        if self._find('wnd[0]', ('GuiMainWindow',)).Text.strip() != title:
            raise LiveMiroBlocked('SAP_COMPANY_CODE_MISMATCH')

    def _status(self):
        return self._control('status_bar', ('GuiStatusbar',))

    def _is_period_warning(self, status):
        if self.target != QAS_TARGET or status.MessageType != 'W':
            return False
        match = PERIOD_ADJUSTMENT.fullmatch(status.Text.strip())
        return bool(match and match['posting_date'] == self.posting_date)

    @staticmethod
    def _is_net_due_date_warning(status):
        return status.MessageType == 'W' and bool(NET_DUE_DATE_IN_PAST.fullmatch(status.Text.strip()))

    @staticmethod
    def _is_payment_terms_warning(status):
        return status.MessageType == 'W' and status.Text.strip() == PAYMENT_TERMS_REVIEW

    @staticmethod
    def _is_business_place_error(status):
        return status.MessageType == 'E' and status.Text.strip() == BUSINESS_PLACE_REQUIRED

    def _require_clear_status(self, status):
        if status.MessageType in ('', 'S'):
            return
        if self._is_net_due_date_warning(status):
            raise LiveMiroBlocked('SAP_NET_DUE_DATE_IN_PAST')
        if self._is_payment_terms_warning(status):
            raise LiveMiroBlocked('SAP_PAYMENT_TERMS_CHANGE_REQUIRES_REVIEW')
        if self._is_business_place_error(status):
            raise LiveMiroBlocked('SAP_BUSINESS_PLACE_REQUIRED')
        raise LiveMiroBlocked('SAP_STATUS_REQUIRES_OPERATOR_REVIEW')

    def _enter(self):
        self._context()
        self._find('wnd[0]', ('GuiMainWindow',)).SendVKey(0)

    def _acknowledge_entry_warnings(self, status, *, due_date, payment_terms):
        reviewed_target = self.target == QAS_TARGET or self.target[0] == 'PRD'
        acknowledged = False
        while True:
            if self._is_net_due_date_warning(status):
                if not due_date or not reviewed_target or self._net_due_date_acknowledged:
                    raise LiveMiroBlocked('SAP_NET_DUE_DATE_IN_PAST')
                self._net_due_date_acknowledged = True
            elif self._is_payment_terms_warning(status):
                if not payment_terms or not reviewed_target or self._payment_terms_acknowledged:
                    raise LiveMiroBlocked('SAP_PAYMENT_TERMS_CHANGE_REQUIRES_REVIEW')
                self._payment_terms_acknowledged = True
            else:
                return status, acknowledged
            self._enter()
            status = self._status()
            acknowledged = True

    def validate_entry(self, *, acknowledge_net_due_date=False, acknowledge_payment_terms=False,
                       business_place_reentered=False):
        status, acknowledged = self._acknowledge_entry_warnings(
            self._status(), due_date=acknowledge_net_due_date, payment_terms=acknowledge_payment_terms)
        if acknowledged:
            self._require_clear_status(status)
            return
        already_warning = self._is_period_warning(status)
        # The header can still show the mandatory-field error until Enter submits the corrected value.
        if not already_warning and not (business_place_reentered and self._is_business_place_error(status)):
            self._require_clear_status(status)
        self._enter()
        status = self._status()
        if not already_warning and self._is_period_warning(status):
            self._enter()
            status = self._status()
        status, _ = self._acknowledge_entry_warnings(
            status, due_date=acknowledge_net_due_date, payment_terms=acknowledge_payment_terms)
        self._require_clear_status(status)

    def _select_delivery_note(self):
        selector = self._control('delivery_type', ('GuiComboBox',))
        entries = selector.Entries
        if not 1 <= entries.Count <= 32:
            raise LiveMiroBlocked('SAP_DELIVERY_NOTE_SELECTION_UNVERIFIED')
        keys = [entry.Key for entry in entries
                if re.fullmatch(r'(?:2\s+)?Delivery Note', entry.Value.strip(), re.I)]
        if len(keys) != 1 or not keys[0]:
            raise LiveMiroBlocked('SAP_DELIVERY_NOTE_SELECTION_UNVERIFIED')
        if selector.Key == keys[0]:
            return
        if selector.Changeable not in (True, 1):
            raise LiveMiroBlocked('SAP_FIELD_NOT_EDITABLE:delivery_type')
        self.check()
        selector.Key = keys[0]
        if self._control('delivery_type', ('GuiComboBox',)).Key != keys[0]:
            raise LiveMiroBlocked('SAP_DELIVERY_NOTE_SELECTION_UNVERIFIED')

    def _verify_payment_fields(self, directory, values):
        self._verified_payment.clear()
        before = _dev_selector_check_context(self)
        if before[3]:
            raise LiveMiroBlocked('SAP_POPUP_REQUIRES_OPERATOR_REVIEW')
        observed = []
        for key, (selector, control_type) in DEV_PAYMENT_CONTROLS.items():
            metadata = self.registry._selectors.get(key, {})
            if metadata.get('selector') != selector:
                raise LiveMiroBlocked(f'SAP_PAYMENT_SELECTOR_MISMATCH:{key}')
            path = f'wnd[0]/{selector}'
            control = self._find(path, (control_type,), key=key)
            if control.Text.strip() != values[key] and control.Changeable not in (True, 1):
                raise LiveMiroBlocked(f'SAP_FIELD_NOT_EDITABLE:{key}')
            observed.append({'key': key, 'control_id': path, 'type': control_type})
        if _dev_selector_check_context(self) != before:
            raise LiveMiroBlocked('SAP_SCREEN_CHANGED_DURING_SELECTOR_CHECK')
        _save_dev_selector_check(directory / 'miro-payment-selector-check.json', before, observed, target=self.target)
        self._verified_payment.update({key: selector for key, (selector, _) in DEV_PAYMENT_CONTROLS.items()})

    def enter_header_and_reference(self, values):
        self._enter_company(values['payer_company'])
        if self.target != QAS_TARGET:
            # The saved QAS selectors are candidates for a different profile.
            # Check the actual Basic controls before writing invoice data.
            self._status()
            for key in ('invoice_date', 'posting_date', 'billing_document', 'amount_thb', 'currency_thb', 'business_place'):
                control = self._control(key, ('GuiCTextField', 'GuiTextField'))
                if (key == 'business_place' or control.Text.strip() != values[key]) and control.Changeable not in (True, 1):
                    raise LiveMiroBlocked(f'SAP_FIELD_NOT_EDITABLE:{key}')
            self._control('calculate_tax', ('GuiCheckBox',), editable=True)
            self._control('payment_tab', ('GuiTab',))
        self.posting_date = values['posting_date']
        for key in ('invoice_date', 'posting_date', 'billing_document', 'amount_thb', 'currency_thb'):
            self._text(key, values[key])
        tax = self._control('calculate_tax', ('GuiCheckBox',), editable=True)
        if tax.Selected not in (True, 1):
            tax.Selected = True
        if self._control('calculate_tax', ('GuiCheckBox',)).Selected not in (True, 1):
            raise LiveMiroBlocked('SAP_CALCULATE_TAX_NOT_SELECTED')
        self._text('business_place', values['business_place'], reenter=True)
        self.validate_entry(business_place_reentered=True)
        # The legacy workflow opens Payment before loading the delivery items.
        # Loading the supplier can render a different header layout.
        self._control('payment_tab', ('GuiTab',)).Select()
        self._select_delivery_note()
        self._text('reference_document', values['reference_document'], reenter=True)
        self.validate_entry(acknowledge_net_due_date=True)
        reference = self._control('reference_document', ('GuiTextField', 'GuiCTextField'))
        if reference.Text.strip() != values['reference_document']:
            raise LiveMiroBlocked('SAP_FIELD_READBACK_MISMATCH:reference_document')

    def _po_items_table(self):
        self._context()
        return self._find(f'wnd[0]/{LEGACY_PO_ITEMS_TABLE}', ('GuiTableControl',), key='invoice_items')

    @staticmethod
    def _invoice_item_column(columns):
        matches = [index for index, column in enumerate(columns)
                   if any(column_text(column, prop) == 'invoice item' for prop in ('Tooltip', 'DefaultTooltip'))]
        return matches[0] if len(matches) == 1 else None

    def has_invoice_item(self):
        """Check the recorded Invoice Item column without guessing about hidden rows."""
        table = self._po_items_table()
        try:
            row_count = table.RowCount
            if row_count == 0:
                return False
            visible_rows = table.VisibleRowCount
            if row_count > 0 and visible_rows > 0:
                item_column = self._invoice_item_column(table.Columns)
                if item_column is not None:
                    for row in range(min(row_count, visible_rows)):
                        item = table.GetCell(row, item_column).Text.strip()
                        if not item.strip('_'):
                            continue
                        if not re.fullmatch(r'[0-9]{1,8}', item):
                            raise LiveMiroBlocked('SAP_DELIVERY_NOTE_ITEMS_UNVERIFIED')
                        if int(item) > 0:
                            return True
                    if row_count <= visible_rows and table.VerticalScrollbar.Position == 0 and table.RowCount == row_count:
                        return False
        except LiveMiroBlocked:
            raise
        except Exception:
            pass
        # Table rows can include placeholders or be hidden by the current layout.
        # Use the PO Reference footer only when its Items counter can be identified.
        if self._po_items_footer(table) == (0, 0):
            self._context()
            return False
        raise LiveMiroBlocked('SAP_DELIVERY_NOTE_ITEMS_UNVERIFIED')

    def amounts_locked(self):
        """Find an explicitly read-only Amount on a visible invoice item."""
        table = self._po_items_table()
        try:
            columns = [column for column in table.Columns]
            item_column = self._invoice_item_column(columns)
            if item_column is None:
                return False
            labeled_column = amount_column(columns)
            visible = min(table.RowCount, table.VisibleRowCount)
        except SAP_READ_ERRORS:
            return False

        recorded_cells = None
        for row in range(visible):
            try:
                item = table.GetCell(row, item_column).Text.strip()
            except SAP_READ_ERRORS:
                continue
            if not re.fullmatch(r'[0-9]{1,8}', item) or int(item) == 0:
                continue
            if labeled_column is not None:
                try:
                    field = table.GetCell(row, labeled_column)
                    sap_amount(field.Text)
                    state = amount_editability(field)
                except AMOUNT_READ_ERRORS:
                    state = None
                if state is False:
                    self._context()
                    return True
                if state is True:
                    continue
            if recorded_cells is None:
                try:
                    recorded_cells = self._recorded_amount_cells(table)
                except SAP_READ_ERRORS:
                    recorded_cells = {}
            if amount_editability(recorded_cells.get(row)) is False:
                self._context()
                return True
        return False

    @staticmethod
    def _recorded_amount_cells(table):
        """Find the recorded PO Amount field at its current position in this table."""
        try:
            controls = [control for control in table.Children if 'DRSEG-WRBTR[' in control.Id]
        except Exception:
            controls = []
        if not controls:
            for kind in ('GuiTextField', 'GuiCTextField', 'GuiLabel'):
                try:
                    controls.extend(table.FindAllByName('DRSEG-WRBTR', kind))
                except Exception:
                    # Missing control types can raise on some SAP GUI layouts.
                    continue
        if not controls:
            return {}
        selector = re.compile(rf'{re.escape(table.Id)}/(?:txt|ctxt|lbl)DRSEG-WRBTR\[([0-9]+),([0-9]+)\]')
        by_column = {}
        for control in controls:
            match = selector.fullmatch(control.Id)
            if match:
                column, row = map(int, match.groups())
                by_column.setdefault(column, {}).setdefault(row, []).append(control)
        if not by_column:
            return {}
        column = next(iter(by_column)) if len(by_column) == 1 else amount_column(table.Columns)
        return {row: matches[0] for row, matches in by_column.get(column, {}).items() if len(matches) == 1}

    @staticmethod
    def _po_items_footer(table):
        """Read the labeled counter immediately below the verified PO table."""
        try:
            left, bottom = table.ScreenLeft, table.ScreenTop + table.Height
            right = left + table.Width
            footer = [control for control in table.Parent.Children
                      if control.Type in ('GuiLabel', 'GuiTextField', 'GuiCTextField')
                      and control.ScreenTop >= bottom
                      and left <= control.ScreenLeft < right
                      and control.ScreenLeft + control.Width <= right]
            labels = [control for control in footer
                      if control.Type == 'GuiLabel' and control.Text.strip() == 'Items']
            if len(labels) != 1:
                return None
            label = labels[0]
            center = label.ScreenTop + label.Height // 2
            adjacent = sorted((control for control in footer
                               if control.ScreenTop <= center < control.ScreenTop + control.Height
                               and control.ScreenLeft + control.Width <= label.ScreenLeft),
                              key=lambda control: control.ScreenLeft)
            values = []
            for control in reversed(adjacent[-3:]):
                if control.Type != 'GuiLabel' and control.Changeable not in (False, 0):
                    return None
                values.insert(0, control.Text.strip())
                match = re.fullmatch(r'([0-9]{1,8})\s*/\s*([0-9]{1,8})', ' '.join(values))
                if match:
                    return tuple(map(int, match.groups()))
        except Exception:
            # Metadata is optional and must never turn a failed read into a skip.
            pass
        return None

    def enter_payment(self, values, directory):
        self._verify_payment_fields(directory, values)
        self._text('payment_terms', values['payment_terms'])
        self._text('cash_discount_days', values['cash_discount_days'])
        self.validate_entry(acknowledge_net_due_date=True, acknowledge_payment_terms=True)
        self._text('baseline_payment_date', values['baseline_payment_date'])
        self.validate_entry(acknowledge_net_due_date=True, acknowledge_payment_terms=True)
        for key, (_, control_type) in DEV_PAYMENT_CONTROLS.items():
            if self._control(key, (control_type,)).Text.strip() != values[key]:
                raise LiveMiroBlocked(f'SAP_FIELD_READBACK_MISMATCH:{key}')
        if not self.has_invoice_item():
            raise LiveMiroBlocked('SAP_DELIVERY_NOTE_ITEMS_LOST_AFTER_PAYMENT')

    def balance(self):
        self._require_clear_status(self._status())
        field = self._control('balance_difference', ('GuiTextField', 'GuiCTextField', 'GuiLabel'))
        return sap_amount(field.Text)

    def simulate(self):
        if not supported_target(*self.target):
            raise LiveMiroBlocked('SAP_SIMULATION_TARGET_UNSUPPORTED')
        if self.balance() != Decimal('0.00'):
            raise LiveMiroBlocked('SAP_BALANCE_REMAINS_NONZERO')
        action_selector = _dev_simulation_selector(self.registry, 'simulation_action')
        result_selector = _dev_simulation_selector(self.registry, 'simulation_result')
        if not action_selector or not result_selector:
            raise LiveMiroBlocked('MIRO_DEV_BATCH_SIMULATION_UNVERIFIED')
        self._context()
        action = self._find(f'wnd[0]/{action_selector}', ('GuiButton',), key='simulation_action')
        labels = tuple(str(value).strip() for value in (getattr(action, 'Text', ''), getattr(action, 'Tooltip', '')))
        if (not any(re.fullmatch(r'Simulate(?:\s*\([^\r\n]*\))?', label, re.I) for label in labels)
                or any(re.match(r'(?:Post|Save|Park|Hold)\b', label, re.I) for label in labels)):
            raise LiveMiroBlocked('SAP_SIMULATE_ACTION_UNVERIFIED')
        self.check()
        action.Press()
        self._context(modal=True)
        self._simulation_result_dialog()
        field = self._find(f'wnd[1]/{result_selector}', ('GuiTextField', 'GuiCTextField', 'GuiLabel'), key='simulation_result')
        return sap_amount(field.Text)

    def _simulation_result_dialog(self):
        dialog = self._find('wnd[1]', ('GuiModalWindow',))
        if (dialog.Text.strip() != 'Simulate Document in THB (Document currency)'
                or self.session.FindById('wnd[2]', False) is not None):
            raise LiveMiroBlocked('SAP_SIMULATION_RESULT_UNVERIFIED')
        return dialog

    def close_simulation_result(self):
        self._context(modal=True)
        if self.session.FindById('wnd[1]', False) is not None:
            dialog = self._simulation_result_dialog()
            self.check()
            dialog.Close()
        self._context()


def require_miro_dev_simulation_batch(target):
    if not supported_target(*target):
        raise LiveMiroBlocked('เลือก Profile PRD หรือ QAS/240 สำหรับ MIRO Dev Simulate')
    try:
        registry = SelectorRegistry.load()
    except Exception:
        raise LiveMiroBlocked('อ่านรายการช่อง MIRO สำหรับ Simulate ไม่ได้') from None
    if _registry_readiness(registry, REQUIRED_DEV_ENTRY_EVIDENCE):
        raise LiveMiroBlocked('ยังต้องยืนยันช่องกรอก MIRO ก่อนเริ่มรอบ Simulate')
    if not _dev_simulation_selectors_ready(registry):
        raise LiveMiroBlocked('อ่านข้อมูลปุ่ม Simulate หรือช่อง Balance บนหน้าผลจากหลักฐานที่บันทึกไว้ไม่ได้')


def _verify_dev_home_session(session, connection_id, user, target):
    if (not re.fullmatch(re.escape(connection_id) + r'/ses\[\d+\]', session.Id)
            or not user or session.Info.User != user or (session.Info.SystemName, session.Info.Client) != target
            or session.Busy not in (False, 0) or session.Info.Transaction not in ('', 'SESSION_MANAGER')
            or session.FindById('wnd[1]', False) is not None):
        raise LiveMiroBlocked('MIRO_DEV_BATCH_SESSION_UNVERIFIED')


def _open_dev_session(current, current_id, connection, check, target):
    check()
    _session_identity(current, current_id, target=target)
    connection_id, user = connection.Id, current.Info.User
    opened_ids = [session.Id for session in connection.Sessions]
    seen = set(opened_ids)
    if (not re.fullmatch(r'/app/con\[\d+\]', connection_id) or not user
            or not re.fullmatch(re.escape(connection_id) + r'/ses\[\d+\]', current_id)
            or current_id not in seen or len(opened_ids) != len(seen)):
        raise LiveMiroBlocked('MIRO_DEV_BATCH_SESSION_UNVERIFIED')
    current.CreateSession()
    deadline = time.monotonic() + 10
    while True:
        check()
        opened = list(connection.Sessions)
        ids = {session.Id for session in opened}
        if (connection.Id != connection_id or current.FindById('wnd[1]', False) is not None
                or not seen <= ids or len(opened) != len(ids) or len(ids - seen) > 1 or time.monotonic() >= deadline):
            raise LiveMiroBlocked('MIRO_DEV_BATCH_SESSION_UNVERIFIED')
        fresh = next((session for session in opened if session.Id not in seen), None)
        if fresh is not None and fresh.Busy in (False, 0):
            _verify_dev_home_session(fresh, connection_id, user, target)
            return fresh
        time.sleep(0.1)


@contextmanager
def _vbrp_lookup_window(screen, connection):
    """Open and release just the read-only lookup session created for this MIRO draft."""
    connection_id = connection.Id
    lookup = _open_dev_session(screen.session, screen.session_id, connection, screen.check, screen.target)
    lookup_id, user = lookup.Id, lookup.Info.User
    try:
        yield lookup
    finally:
        screen._context()
        ids = {session.Id for session in connection.Sessions}
        if (connection.Id != connection_id or lookup_id == screen.session_id or screen.session_id not in ids
                or lookup_id not in ids or lookup.Id != lookup_id or lookup.Info.User != user
                or (lookup.Info.SystemName, lookup.Info.Client) != screen.target):
            raise LiveMiroBlocked('VBRP_LOOKUP_SESSION_UNVERIFIED')
        connection.CloseSession(lookup_id)
        deadline = time.monotonic() + 5
        while lookup_id in {session.Id for session in connection.Sessions}:
            screen.check()
            if time.monotonic() >= deadline:
                raise LiveMiroBlocked('VBRP_LOOKUP_SESSION_UNVERIFIED')
            time.sleep(0.1)


class MiroRunner:
    def __init__(self, reconciliation=None):
        self.reconciliation = reconciliation
        self.source_identity = None

    @staticmethod
    def _require_verified_selectors():
        if not local_miro_dev_readiness().ready:
            raise LiveMiroBlocked('MIRO_LIVE_READINESS_CHANGED')

    def copy_workbook(self, workbook_hash, directory, *, source_folder):
        """Preserve the verified snapshot and prepare output headers in the working copy."""
        self.source_identity = None
        path = source_path(source_folder)
        payload, self.source_identity = _read_configured_workbook(path, with_identity=True)
        if sha256(payload).hexdigest() != workbook_hash:
            raise LiveMiroBlocked('MIRO_DEV_WORKBOOK_CHANGED_OR_UNAVAILABLE')
        try:
            directory.mkdir(exist_ok=False)
            _directory(str(directory), (directory.parent,))
        except (ValueError, OSError):
            raise LiveMiroBlocked('MIRO_DEV_COPY_DESTINATION_UNAVAILABLE') from None
        snapshot = directory / 'snapshot.xlsx'
        working = directory / 'STOInvoice.xlsx'
        try:
            for copy in (snapshot, working):
                with copy.open('xb') as output:
                    output.write(payload)
                    output.flush()
                    os.fsync(output.fileno())
                if _hash(copy) != workbook_hash:
                    raise LiveMiroBlocked('MIRO_DEV_WORKBOOK_COPY_UNVERIFIED')
            snapshot.chmod(0o444)
        except OSError:
            raise LiveMiroBlocked('MIRO_DEV_COPY_DESTINATION_UNAVAILABLE') from None
        if not _validate(working):
            raise LiveMiroBlocked('WORKBOOK_SCHEMA_OR_CONTENT_INVALID')
        try:
            prepare_working_output_headers(working)
        except (ValueError, OSError):
            raise LiveMiroBlocked('MIRO_DEV_WORKBOOK_PREPARATION_FAILED') from None
        return working

    def remove_completed_source(self, source_folder, workbook_hash):
        if self.source_identity is None:
            raise LiveMiroBlocked('MIRO_SOURCE_IDENTITY_UNAVAILABLE')
        path = source_path(source_folder)
        _read_configured_workbook(path, remove_if=(self.source_identity, workbook_hash))

    @staticmethod
    def has_complete_results(payload, invoices):
        pending = {invoice['Billing Document'] for invoice in invoices}
        if not pending:
            return False
        try:
            rows = parse_workbook(BytesIO(payload), include_existing_status=True)
        except (ValueError, BadZipFile, KeyError):
            return False
        for row in rows:
            billing_document = row['Billing Document']
            if billing_document not in pending:
                continue
            status = row['Processing Status']
            error = row['Error Message']
            has_document = all(row[field] not in ('', None) for field in ('Document Number', 'CoCode', 'Fisc Year'))
            posted = status == 'Pass' and has_document and not error
            skipped = status == 'SKIPPED' and error and error not in (UNCONFIRMED_POST_MESSAGE, PRIOR_UNCONFIRMED_POST_MESSAGE)
            if not (posted or skipped):
                return False
            pending.remove(billing_document)
        return not pending

    @staticmethod
    def select_invoice(working, *, inspection_invoice=None):
        return MiroRunner.select_invoices(working, limit=1, inspection_invoice=inspection_invoice)[0]

    @staticmethod
    def inspection_billing_document(payload, inspection_invoice):
        row = MiroRunner.select_invoices(BytesIO(payload), limit=1, inspection_invoice=inspection_invoice,
                                               prepared=False)[0]
        return row['Billing Document']

    @staticmethod
    def select_invoices(working, *, limit, inspection_invoice=None, prepared=True):
        try:
            rows = parse_workbook(working, include_existing_status=True, prepared=prepared)
        except (ValueError, BadZipFile, KeyError):
            raise LiveMiroBlocked('WORKBOOK_SCHEMA_OR_CONTENT_INVALID') from None
        result_fields = ('Document Number', 'CoCode', 'Fisc Year', 'Error Message',
                         'Processing Status', 'AP Invoice Number', 'AP Invoice Year')
        if inspection_invoice is not None:
            if type(inspection_invoice) is not int or not 1 <= inspection_invoice <= len(rows):
                raise LiveMiroBlocked('MIRO_DEV_INSPECTION_INVOICE_NOT_FOUND')
            row = rows[inspection_invoice - 1]
            if any(row.get(field) not in ('', None) for field in result_fields):
                raise LiveMiroBlocked('MIRO_DEV_INSPECTION_INVOICE_HAS_OUTCOME')
            return [row]
        selected = [row for row in rows if all(row.get(field) in ('', None) for field in result_fields)][:limit]
        if not selected:
            raise LiveMiroBlocked('MIRO_DEV_EXISTING_OUTCOME_REQUIRES_REVIEW')
        return selected

    @staticmethod
    def _batch_session(client, check, target):
        """Capture the session the Worker logged in to for this batch."""
        try:
            current = client.session
            connection = client.connection
            connection_id = connection.Id
            user = current.Info.User
            if not re.fullmatch(r'/app/con\[\d+\]', connection_id):
                raise LiveMiroBlocked('MIRO_DEV_BATCH_SESSION_UNVERIFIED')
            check()
            _verify_dev_home_session(current, connection_id, user, target)
            current_id = current.Id
            if [session.Id for session in connection.Sessions] != [current_id]:
                raise LiveMiroBlocked('MIRO_DEV_BATCH_SESSION_UNVERIFIED')
            return SimpleNamespace(session=current, connection=connection)
        except LiveMiroBlocked:
            raise
        except Exception:
            raise LiveMiroBlocked('MIRO_DEV_BATCH_SESSION_UNVERIFIED') from None

    def run_batch(self, client, working, invoices, check, *, directory, target, on_invoice_start=None, posting=None):
        from app.miro.posting import MiroPostUnconfirmed

        require_miro_dev_simulation_batch(target)
        if not invoices:
            raise LiveMiroBlocked('Invalid MIRO Dev batch size')
        entries = []
        for invoice in invoices:
            try:
                entry = self.prepare_entry(invoice)
            except MiroInvoiceInputError as exc:
                entries.append((None, exc.field))
                continue
            if entry.assignments is None or not _dev_simulation_selectors_ready(entry.registry):
                raise LiveMiroBlocked('MIRO_DEV_BATCH_SIMULATION_UNVERIFIED')
            entries.append((entry, None))
        batch_client = self._batch_session(client, check, target)
        session = batch_client.session
        session_id, user = session.Id, session.Info.User
        passed = skipped = 0
        unconfirmed_post = False
        completed = False
        preview = None
        restart_miro = False

        def skip_remaining(index, message):
            remaining = invoices[index:]
            if remaining:
                write_miro_blocked(working, (row['Billing Document'] for row in remaining), message)
            return len(remaining)

        for index, (invoice, (entry, invalid_field)) in enumerate(zip(invoices, entries, strict=True), 1):
            check()
            if session.Id != session_id or session.Info.User != user:
                raise LiveMiroBlocked('MIRO_DEV_BATCH_SESSION_UNVERIFIED')
            if on_invoice_start is not None:
                on_invoice_start(index, len(entries))
            key = invoice['Billing Document']
            if entry is None:
                write_miro_blocked(working, (key,), f'รูปแบบข้อมูลใน Excel ไม่ถูกต้อง ({invalid_field})')
                skipped += 1
                continue
            if posting is not None:
                post_key = posting.key(target, invoice)
                existing = posting.store.miro_post_attempt(post_key)
                if existing is not None:
                    document, year = existing
                    if document is not None:
                        # The ledger key retains the Company Code verified against the SAP accounting document.
                        write_miro_posted(working, billing_document=key, document_number=document,
                                          company_code=post_key[2], fiscal_year=year)
                        passed += 1
                    else:
                        write_miro_blocked(working, (key,), PRIOR_UNCONFIRMED_POST_MESSAGE)
                        skipped += 1
                        unconfirmed_post = True
                    continue
            screen = VerifiedMiroDevScreen(session, session_id, entry.registry, check, target=target)
            try:
                if preview is not None:
                    preview.close_simulation_result()
                    preview = None
                invoice_directory = directory / f'invoice-{index}'
                invoice_directory.mkdir()
                outcome = self.enter(batch_client, entry, check, directory=invoice_directory, target=target,
                                     simulation_batch=True, restart_miro=restart_miro)
                if outcome.status not in ('SKIPPED', 'SIMULATED'):
                    raise LiveMiroBlocked('MIRO_DEV_BATCH_SIMULATION_REQUIRES_REVIEW')
            except (LiveMiroBlocked, MiroDevFlowBlocked) as exc:
                write_miro_blocked(working, (key,), f'หน้าจอหรือสถานะ SAP ต้องตรวจสอบ ({exc})')
                skipped += 1
                try:
                    screen._context()
                except LiveMiroBlocked:
                    skipped += skip_remaining(index, 'ยังไม่ได้เริ่มรายการ เนื่องจากหน้าจอ SAP ของรายการก่อนหน้าต้องตรวจสอบ')
                    break
                restart_miro = True
                continue
            check()
            restart_miro = True
            if outcome.status == 'SKIPPED':
                write_miro_dev_skip(working, outcome.reason, billing_document=key, balance=outcome.balance)
                skipped += 1
                continue
            preview = screen
            if posting is None:
                write_miro_dev_simulation_pass(working, billing_document=key)
                passed += 1
                continue
            try:
                document, company, year = posting.post(screen, post_key)
            except (LiveMiroBlocked, MiroDevFlowBlocked) as exc:
                write_miro_blocked(working, (key,), f'เงื่อนไขก่อน Post ไม่ผ่าน ({exc})')
                skipped += 1
                continue
            except MiroPostUnconfirmed:
                preview = None
                write_miro_blocked(working, (key,), UNCONFIRMED_POST_MESSAGE)
                skipped += 1 + skip_remaining(index, 'ยังไม่ได้เริ่มรายการ เนื่องจากต้องตรวจผล Post ของรายการก่อนหน้า')
                break
            preview = None
            write_miro_posted(working, billing_document=key, document_number=document, company_code=company, fiscal_year=year)
            passed += 1
            if index < len(entries):
                try:
                    posting.return_home(screen)
                    screen._wait_for_idle()
                    _verify_dev_home_session(session, batch_client.connection.Id, user, target)
                except (LiveMiroBlocked, MiroPostUnconfirmed):
                    skipped += skip_remaining(index, 'ยังไม่ได้เริ่มรายการ เนื่องจาก SAP กลับหน้าหลักหลัง Post ไม่สำเร็จ')
                    break
                restart_miro = False
        else:
            completed = not unconfirmed_post

        # All Excel results are durable before the final preview or session is closed.
        closed = False
        try:
            if preview is not None:
                preview.close_simulation_result()
            check()
            closed = client.close_opened_session()
        except Exception as exc:
            logging.getLogger(__name__).warning('Could not close the completed MIRO session (%s)', type(exc).__name__)
        return passed, 0, skipped, closed, completed

    def prepare_entry(self, row):
        normalized = normalize_dev_invoice(row)
        try:
            registry = SelectorRegistry.load()
        except Exception:
            raise LiveMiroBlocked('SELECTOR_REGISTRY_UNAVAILABLE') from None
        if _registry_readiness(registry, REQUIRED_DEV_ENTRY_EVIDENCE):
            raise LiveMiroBlocked('REQUIRED_QAS_SELECTOR_EVIDENCE_MISSING')
        return LocalMiroEntry(registry, build_field_assignments(normalized, registry, dev=True))

    def enter(self, client, prepared_entry, check, *, directory=None, target=QAS_TARGET, allow_simulation=True,
              amount_lock_confirmed=False, simulation_batch=False, restart_miro=False):
        """Start MIRO in the Worker session and reuse it between completed batch entries."""
        registry, assignments = prepared_entry.registry, prepared_entry.assignments
        self._require_verified_selectors()
        session = client.session
        if session is None:
            raise LiveMiroBlocked('MIRO_DEV_SAP_SESSION_UNAVAILABLE')
        session_id = session.Id
        if (not isinstance(session_id, str) or not re.fullmatch(r'/app/con\[\d+\]/ses\[\d+\]', session_id)
                or session.Busy not in (False, 0) or session.FindById('wnd[1]', False) is not None):
            raise LiveMiroBlocked('SAP_SESSION_IDENTITY_OR_BUSY_REJECTED')
        info = session.Info
        if (target[0] not in {'QAS', 'PRD'} or not isinstance(target[1], str)
                or not re.fullmatch(r'[0-9]{3}', target[1]) or (info.SystemName, info.Client) != target):
            raise LiveMiroBlocked('Opened SAP session does not match the selected profile')
        if restart_miro and simulation_batch:
            _session_identity(session, session_id, target=target)
        elif restart_miro or info.Transaction not in ('', 'SESSION_MANAGER'):
            raise LiveMiroBlocked('SAP_SESSION_NOT_AT_APPROVED_START_SCREEN')
        if directory is None:
            raise LiveMiroBlocked('MIRO_SELECTOR_CHECK_CONTEXT_REQUIRED')
        # StartTransaction('MIRO') is equivalent to /nMIRO in this session.
        check()
        session.StartTransaction('MIRO')
        screen = VerifiedMiroDevScreen(session, session_id, registry, check, target=target)
        values = {assignment.key: assignment.value for assignment in assignments}
        screen.enter_header_and_reference(values)
        if not screen.has_invoice_item():
            return DevMiroOutcome('SKIPPED', 'DELIVERY_NOTE_ITEMS_MISSING')
        reconciliation = self.reconciliation
        connection = getattr(client, 'connection', None)
        if reconciliation is None and connection is not None:
            reconciliation = SapMiroReconciliation(screen, lambda: _vbrp_lookup_window(screen, connection))
        can_simulate = allow_simulation and (
            (simulation_batch and supported_target(*target) and _dev_simulation_selectors_ready(registry))
            or (target == QAS_TARGET and not _registry_readiness(registry, DEV_SIMULATION_CONTROLS)))
        return finish_dev_invoice(screen, values['billing_document'], reconciliation,
                                  simulate=can_simulate,
                                  prepare_payment=lambda: screen.enter_payment(values, directory),
                                  amount_lock_confirmed=amount_lock_confirmed)


def _dev_selector_check_context(screen):
    """Identify the just-opened MIRO screen or its blocking company-code prompt."""
    screen._wait_for_idle()
    session = screen.session
    info = session.Info
    if session.Id != screen.session_id or (info.SystemName, info.Client) != screen.target:
        raise LiveMiroBlocked('SAP_SESSION_CONTEXT_REJECTED')
    if session.FindById('wnd[2]', False) is not None:
        raise LiveMiroBlocked('SAP_POPUP_REQUIRES_OPERATOR_REVIEW')
    dialog = session.FindById('wnd[1]', False)
    transaction = info.Transaction
    if dialog is None:
        _session_identity(session, screen.session_id, target=screen.target)
    elif (dialog.Id != f'{screen.session_id}/wnd[1]' or dialog.Type != 'GuiModalWindow'
          or dialog.Text.strip() != 'Enter Company Code' or transaction not in ('MIRO', '', 'SESSION_MANAGER')):
        raise LiveMiroBlocked('SAP_POPUP_REQUIRES_OPERATOR_REVIEW')
    # The company-code prompt can precede the normal MIRO dynpro. Field entry
    # additionally requires the live-verified Company Code selector and dynpro.
    return transaction, info.Program, str(info.ScreenNumber), dialog is not None


def _save_dev_selector_check(path, context, controls, *, target):
    transaction, program, screen_number, popup = context
    with path.open('x', encoding='utf-8') as output:
        json.dump({'system_id': target[0], 'client': target[1], 'requested_transaction': 'MIRO',
                   'transaction': transaction or None,
                   'program': program if isinstance(program, str) and re.fullmatch(r'[A-Z][A-Z0-9_]{0,39}', program) else None,
                   'screen_number': screen_number if re.fullmatch(r'[0-9]{1,4}', screen_number) else None,
                   'popup_present': popup,
                   'scope': 'CONTROL_ID_AND_TYPE_ONLY', 'controls': controls}, output, indent=2)
