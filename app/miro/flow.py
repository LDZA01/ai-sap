"""Reviewed MIRO Dev rules, independent of SAP GUI and workbook storage."""
from __future__ import annotations

from collections import Counter
from dataclasses import dataclass
from datetime import date, datetime, time
from decimal import Decimal, InvalidOperation
import re


class MiroDevFlowBlocked(RuntimeError):
    """A stable stop reason that does not contain invoice or SAP values."""


class MiroInvoiceInputError(MiroDevFlowBlocked):
    def __init__(self, field):
        super().__init__(f'WORKBOOK_VALUE_FORMAT_UNVERIFIED:{field}')
        self.field = field


class MiroReconciliationSkipped(MiroDevFlowBlocked):
    """An invoice-level reconciliation failure that leaves the batch safe to continue."""


PERIOD_ADJUSTMENT = re.compile(
    r'Period [0-9]{1,2} adjusted in line with posting date (?P<posting_date>[0-9]{2}\.[0-9]{2}\.[0-9]{4})\.?', re.I
)


def sap_amount(text):
    """Parse the decimal point and grouping observed in the QAS MIRO display."""
    if not isinstance(text, str):
        raise MiroDevFlowBlocked('SAP_AMOUNT_UNREADABLE')
    text = text.strip()
    if text.endswith('-') and not text.startswith('-'):
        text = '-' + text[:-1]
    if not re.fullmatch(r'-?(?:[0-9]+|[0-9]{1,3}(?:,[0-9]{3})+)\.[0-9]{2}', text):
        raise MiroDevFlowBlocked('SAP_AMOUNT_UNREADABLE')
    return Decimal(text.replace(',', ''))


def _date_for_sap(value, field):
    if isinstance(value, datetime):
        value = value.date() if value.time() == time.min else None
    if isinstance(value, date):
        return value.strftime('%d.%m.%Y')
    if isinstance(value, str):
        if re.fullmatch(r'[0-9]{8}', value):
            candidates = set()
            for fmt in ('%Y%m%d', '%d%m%Y'):
                try:
                    parsed = datetime.strptime(value, fmt)
                except ValueError:
                    continue
                if parsed.strftime(fmt) == value and 1900 <= parsed.year <= 2100:
                    candidates.add(parsed.strftime('%d.%m.%Y'))
            if len(candidates) == 1:
                return candidates.pop()
        fmt = ('%d.%m.%Y' if re.fullmatch(r'\d{2}\.\d{2}\.\d{4}', value)
               else '%Y-%m-%d' if re.fullmatch(r'\d{4}-\d{2}-\d{2}', value) else None)
        if fmt:
            try:
                return datetime.strptime(value, fmt).strftime('%d.%m.%Y')
            except ValueError:
                pass
    raise MiroInvoiceInputError(field)


def normalize_dev_invoice(row):
    converted = dict(row)
    for field in ('Billing Date', 'Baseline Payment Dte'):
        converted[field] = _date_for_sap(row.get(field), field)
    try:
        raw = row.get('Amount THB')
        if isinstance(raw, bool):
            raise ValueError
        amount = Decimal(str(raw))
        if not amount.is_finite() or amount <= 0 or amount.quantize(Decimal('0.01')) != amount:
            raise ValueError
    except (InvalidOperation, ValueError):
        raise MiroInvoiceInputError('Amount THB') from None
    converted['Amount THB'] = format(amount, '.2f')
    for field, pattern in (('Payer Company', r'[A-Za-z0-9]{4}'),
                           ('Billing Document', r'[A-Za-z0-9._/-]{1,16}'),
                           ('Reference Document', r'[A-Za-z0-9._/-]{1,16}')):
        if not isinstance(row.get(field), str) or not re.fullmatch(pattern, row[field]):
            raise MiroInvoiceInputError(field)
    return converted


@dataclass(frozen=True)
class DevMiroLine:
    row: int
    purchase_order: str
    item: str
    amount: Decimal


@dataclass(frozen=True)
class VbrpLine:
    sales_doc: str
    item: str
    net_value: Decimal


@dataclass(frozen=True)
class VbrpSnapshot:
    billing_document: str
    currency: str
    lines: tuple[VbrpLine, ...]


@dataclass(frozen=True)
class DevMiroOutcome:
    status: str
    reason: str = ''
    balance: Decimal | None = None


def _key(order, item):
    parts = (order, item)
    if not all(isinstance(part, str) and re.fullmatch(r'[0-9]+', part.strip()) for part in parts):
        return None
    return tuple(part.strip().lstrip('0') or '0' for part in parts)


def plan_line_amounts(miro_lines, vbrp_lines):
    """Plan every edit before changing any MIRO line."""
    if not miro_lines:
        return (), 'VBRP_NO_MATCH'
    source_keys = [_key(line.sales_doc, line.item) for line in vbrp_lines]
    miro_keys = [_key(line.purchase_order, line.item) for line in miro_lines]
    if None in source_keys or None in miro_keys or set(source_keys) != set(miro_keys):
        return (), 'VBRP_NO_MATCH'
    if any(count != 1 for counts in (Counter(source_keys), Counter(miro_keys)) for count in counts.values()):
        return (), 'VBRP_AMBIGUOUS_MATCH'
    if len({line.row for line in miro_lines}) != len(miro_lines):
        raise MiroDevFlowBlocked('MIRO_LINE_IDENTITY_UNVERIFIED')

    known = {key: line.net_value for key, line in zip(source_keys, vbrp_lines)}
    changes = []
    for line, key in zip(miro_lines, miro_keys):
        value = known[key]
        try:
            if (not isinstance(value, Decimal) or not value.is_finite()
                    or value.quantize(Decimal('0.01')) != value):
                raise ValueError
        except (InvalidOperation, ValueError):
            raise MiroDevFlowBlocked('VBRP_NET_VALUE_UNVERIFIED') from None
        if not isinstance(line.amount, Decimal) or not line.amount.is_finite():
            raise MiroDevFlowBlocked('MIRO_LINE_AMOUNT_UNVERIFIED')
        if value != line.amount:
            changes.append((line.row, value))
    return tuple(changes), ''


def finish_dev_invoice(screen, billing_document, reconciliation=None, *, simulate=True, prepare_payment=None,
                       amount_lock_confirmed=False):
    """Check Amount editability only when the invoice balance is nonzero."""
    balance = screen.balance()
    if balance != Decimal('0.00'):
        if amount_lock_confirmed or screen.amounts_locked() is True:
            return DevMiroOutcome('SKIPPED', 'MIRO_AMOUNT_NOT_EDITABLE', balance)
        if reconciliation is None:
            if not simulate:
                return DevMiroOutcome('READY_FOR_MANUAL_REVIEW', 'BALANCE_NONZERO', balance)
            raise MiroDevFlowBlocked('VBRP_READ_ONLY_ADAPTER_UNAVAILABLE')
        try:
            lines = reconciliation.read_miro_lines(require_editable=True)
            if not lines:
                return DevMiroOutcome('SKIPPED', 'MIRO_ITEM_ROWS_UNVERIFIED', balance)
            outcome = _reconcile_dev_invoice(screen, billing_document, balance, reconciliation, lines)
        except MiroReconciliationSkipped as exc:
            return DevMiroOutcome('SKIPPED', str(exc), balance)
        if outcome is not None:
            return outcome
    if prepare_payment is not None:
        prepare_payment()
        if screen.balance() != Decimal('0.00'):
            raise MiroDevFlowBlocked('SAP_BALANCE_CHANGED_AFTER_PAYMENT')
    if not simulate:
        return DevMiroOutcome('READY_FOR_MANUAL_REVIEW', 'BALANCE_ZERO')
    if screen.simulate() != Decimal('0.00'):
        raise MiroDevFlowBlocked('SAP_SIMULATION_BALANCE_NONZERO')
    return DevMiroOutcome('SIMULATED')


def _reconcile_dev_invoice(screen, billing_document, balance, reconciliation, lines):
    snapshot = reconciliation.read_vbrp(billing_document)
    if not isinstance(snapshot, VbrpSnapshot) or snapshot.billing_document != billing_document:
        return DevMiroOutcome('SKIPPED', 'VBRP_DOCUMENT_OR_CURRENCY_UNVERIFIED')
    if not snapshot.lines:
        return DevMiroOutcome('SKIPPED', 'VBRP_NO_MATCH')
    if snapshot.currency != 'THB':
        return DevMiroOutcome('SKIPPED', 'VBRP_DOCUMENT_OR_CURRENCY_UNVERIFIED')
    changes, reason = plan_line_amounts(lines, snapshot.lines)
    if reason:
        return DevMiroOutcome('SKIPPED', reason)
    if not changes:
        return DevMiroOutcome('SKIPPED', 'MIRO_BALANCE_NONZERO_VBRP_MATCH', balance)
    reconciliation.write_miro_amounts(changes)
    screen.validate_entry()
    balance_after_adjustment = screen.balance()
    remaining, reason = plan_line_amounts(reconciliation.read_miro_lines(), snapshot.lines)
    if remaining or reason:
        return DevMiroOutcome('SKIPPED', 'MIRO_LINE_AMOUNT_READBACK_MISMATCH')
    if balance_after_adjustment != Decimal('0.00'):
        return DevMiroOutcome('SKIPPED', 'MIRO_BALANCE_NONZERO_AFTER_VBRP', balance_after_adjustment)
    return None
