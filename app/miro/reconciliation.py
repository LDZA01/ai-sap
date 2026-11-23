"""Read billing items through SE16 and update verified Amount cells in the MIRO draft."""
from __future__ import annotations

import re
import time

from pywintypes import com_error

from app.miro.flow import (
    DevMiroLine, MiroDevFlowBlocked, MiroReconciliationSkipped, VbrpLine, VbrpSnapshot, sap_amount,
)


TEXT_FIELDS = ('GuiTextField', 'GuiCTextField')
ITEM_FIELDS = (*TEXT_FIELDS, 'GuiLabel')
SAP_READ_ERRORS = (AttributeError, LookupError, OSError, TypeError, ValueError, com_error)
AMOUNT_READ_ERRORS = (*SAP_READ_ERRORS, MiroDevFlowBlocked)
SE16_GRID = 'wnd[0]/usr/cntlGRID1/shellcont/shell/shellcont[1]/shell'


def column_text(column, property_name):
    """An optional SAP column label may be unavailable in the current layout."""
    try:
        return (getattr(column, property_name) or '').strip().casefold()
    except (AttributeError, com_error):
        return ''


def amount_column(columns):
    columns = [column for column in columns]
    matches = [index for index, column in enumerate(columns) if column_text(column, 'Title') == 'amount']
    if not matches:
        matches = [index for index, column in enumerate(columns)
                   if any(column_text(column, prop) == 'amount' for prop in ('DefaultTooltip', 'Tooltip'))]
    return matches[0] if len(matches) == 1 else None


def amount_editability(field):
    """Return whether SAP exposes this Amount as editable, or None if unavailable."""
    if field is None:
        return None
    try:
        if field.Type == 'GuiLabel':
            return False
        if field.Type in TEXT_FIELDS:
            changeable = field.Changeable
            if changeable in (0, 1):
                return bool(changeable)
    except SAP_READ_ERRORS:
        pass
    return None


def _labels(control):
    values = [getattr(control, key, '') for key in ('sLeftLabel', 'Tooltip', 'DefaultTooltip')]
    label = getattr(control, 'LeftLabel', None)
    values.append(getattr(label, 'Text', ''))
    return {(value or '').strip().casefold().rstrip(':') for value in values}


def _same_document(value, document):
    value = value.strip()
    return bool(re.fullmatch(r'[0-9]{1,10}', value)) and value.zfill(10) == document.zfill(10)


class Se16BillingReader:
    """The recorded Data Browser flow, restricted to reading one billing document."""

    def __init__(self, session, target, check):
        self.session = session
        self.session_id = session.Id
        self.target = target
        self.user = session.Info.User
        self.check = check

    def read(self, billing_document):
        if not re.fullmatch(r'[0-9]{1,10}', billing_document):
            raise MiroReconciliationSkipped('VBRP_DOCUMENT_OR_CURRENCY_UNVERIFIED')
        try:
            items = self._read_table('VBRP', billing_document, ('VBELN', 'AUBEL', 'AUPOS', 'NETWR'), optional=('WAERK',))
            if not items:
                return VbrpSnapshot(billing_document, '', ())
            currencies = {item.get('WAERK', '').strip().upper() for item in items}
            if currencies == {''}:
                try:
                    headers = self._read_table('VBRK', billing_document, ('VBELN', 'WAERK'))
                except (MiroReconciliationSkipped, *SAP_READ_ERRORS):
                    raise MiroReconciliationSkipped('VBRP_DOCUMENT_OR_CURRENCY_UNVERIFIED') from None
                currencies = {headers[0]['WAERK'].strip().upper()} if len(headers) == 1 else set()
            if currencies != {'THB'}:
                raise MiroReconciliationSkipped('VBRP_DOCUMENT_OR_CURRENCY_UNVERIFIED')
            lines = tuple(VbrpLine(item['AUBEL'].strip(), item['AUPOS'].strip(), sap_amount(item['NETWR'])) for item in items)
        except MiroReconciliationSkipped:
            raise
        except AMOUNT_READ_ERRORS:
            raise MiroReconciliationSkipped('VBRP_LOOKUP_FAILED') from None
        return VbrpSnapshot(billing_document, 'THB', lines)

    def _context(self, transaction):
        deadline = time.monotonic() + 10
        while True:
            self.check()
            if self.session.Id != self.session_id or time.monotonic() >= deadline:
                raise MiroReconciliationSkipped('VBRP_LOOKUP_FAILED')
            if self.session.Busy in (False, 0):
                break
            time.sleep(0.1)
        info = self.session.Info
        if ((info.SystemName, info.Client) != self.target or info.User != self.user
                or info.Transaction not in transaction or self.session.FindById('wnd[1]', False) is not None):
            raise MiroReconciliationSkipped('VBRP_LOOKUP_FAILED')

    def _find(self, path, types, *, required=True):
        control = self.session.FindById(path, False)
        if control is None and not required:
            return None
        if control is None or control.Id != f'{self.session_id}/{path}' or control.Type not in types:
            raise MiroReconciliationSkipped('VBRP_LOOKUP_FAILED')
        return control

    def _table_window(self, table_name):
        self._context(('SE16',))
        window = self._find('wnd[0]', ('GuiMainWindow',))
        if not re.search(rf'\bTable\s+{table_name}\b', window.Text, re.I):
            raise MiroReconciliationSkipped('VBRP_LOOKUP_FAILED')
        return window

    def _read_table(self, table_name, document, columns, *, optional=()):
        self._context(('', 'SESSION_MANAGER', 'SE16'))
        self.session.StartTransaction('SE16')
        self._context(('SE16',))
        table_field = self._find('wnd[0]/usr/ctxtDATABROWSE-TABLENAME', TEXT_FIELDS)
        if table_field.Changeable not in (True, 1):
            raise MiroReconciliationSkipped('VBRP_LOOKUP_FAILED')
        table_field.Text = table_name
        if table_field.Text.strip().upper() != table_name:
            raise MiroReconciliationSkipped('VBRP_LOOKUP_FAILED')
        self._find('wnd[0]', ('GuiMainWindow',)).SendVKey(0)
        self._table_window(table_name)
        lower = self._find('wnd[0]/usr/ctxtI1-LOW', TEXT_FIELDS)
        upper = self._find('wnd[0]/usr/ctxtI1-HIGH', TEXT_FIELDS, required=False)
        if (lower.Changeable not in (True, 1) or not _labels(lower) & {'vbeln', 'billing document', 'billing doc.'}
                or (upper is not None and upper.Text.strip())):
            raise MiroReconciliationSkipped('VBRP_LOOKUP_FAILED')
        lower.Text = document
        if not _same_document(lower.Text, document):
            raise MiroReconciliationSkipped('VBRP_LOOKUP_FAILED')
        limit = self._hit_limit()
        execute = self._find('wnd[0]/tbar[1]/btn[8]', ('GuiButton',))
        if not any(re.fullmatch(r'Execute(?:\s*\(F8\))?', text.strip(), re.I)
                   for text in (execute.Text, execute.Tooltip) if text):
            raise MiroReconciliationSkipped('VBRP_LOOKUP_FAILED')
        execute.Press()
        self._table_window(table_name)
        grid = self._result_grid(required=False)
        if grid is None:
            status = self._find('wnd[0]/sbar', ('GuiStatusbar',))
            if re.fullmatch(r'No (?:table )?(?:entries|records|data) found(?: for (?:the )?specified (?:key|selection))?[.!]?',
                            status.Text.strip(), re.I):
                return []
            raise MiroReconciliationSkipped('VBRP_LOOKUP_FAILED')
        available = set(grid.ColumnOrder)
        if not set(columns) <= available or grid.RowCount >= limit:
            raise MiroReconciliationSkipped('VBRP_LOOKUP_FAILED')
        fields = (*columns, *(name for name in optional if name in available))
        return self._read_grid(table_name, grid, document, fields)

    def _hit_limit(self):
        limit = self._find('wnd[0]/usr/txtMAX_SEL', TEXT_FIELDS, required=False)
        if limit is None:
            area = self._find('wnd[0]/usr', ('GuiUserArea',))
            matches = [field for field in area.Children if field.Type in TEXT_FIELDS
                       and _labels(field) & {'maximum no. of hits', 'max. no. of hits', 'maximum number of hits'}]
            if len(matches) != 1:
                raise MiroReconciliationSkipped('VBRP_LOOKUP_FAILED')
            limit = matches[0]
        value = limit.Text.strip()
        if not re.fullmatch(r'[0-9]+', value) or int(value) < 1:
            raise MiroReconciliationSkipped('VBRP_LOOKUP_FAILED')
        return int(value)

    def _result_grid(self, *, required=True):
        grid = self._find(SE16_GRID, ('GuiShell', 'GuiGridView'), required=required)
        if grid is not None and grid.Type == 'GuiShell' and grid.SubType != 'GridView':
            raise MiroReconciliationSkipped('VBRP_LOOKUP_FAILED')
        return grid

    def _read_grid(self, table_name, grid, document, fields):
        count = grid.RowCount
        result = []
        for row in range(count):
            self.check()
            if not grid.FirstVisibleRow <= row < grid.FirstVisibleRow + grid.VisibleRowCount:
                grid.FirstVisibleRow = row
                self._table_window(table_name)
                grid = self._result_grid()
                if grid.RowCount != count or not grid.FirstVisibleRow <= row < grid.FirstVisibleRow + grid.VisibleRowCount:
                    raise MiroReconciliationSkipped('VBRP_LOOKUP_FAILED')
            values = {field: grid.GetCellValue(row, field) for field in fields}
            if not _same_document(values['VBELN'], document):
                raise MiroReconciliationSkipped('VBRP_DOCUMENT_OR_CURRENCY_UNVERIFIED')
            result.append(values)
        return result


class SapMiroReconciliation:
    """Bind the selected MIRO draft to the isolated lookup window for its billing document."""

    def __init__(self, screen, open_lookup):
        self.screen = screen
        self.open_lookup = open_lookup
        self.before = {}

    def read_vbrp(self, billing_document):
        with self.open_lookup() as session:
            return Se16BillingReader(session, self.screen.target, self.screen.check).read(billing_document)

    def read_miro_lines(self, *, require_editable=False):
        table = self.screen._po_items_table()
        previous_position = table.VerticalScrollbar.Position
        total_rows = table.RowCount
        lines = []
        seen = 0
        total_items = None
        incomplete_amounts = False
        line_error = None
        try:
            start = 0
            while start < total_rows:
                table, position = self._page(start)
                if table.RowCount != total_rows:
                    raise MiroReconciliationSkipped('MIRO_ITEM_ROWS_UNVERIFIED')
                end = min(total_rows, position + table.VisibleRowCount)
                invoice_item = self.screen._invoice_item_column(table.Columns)
                if invoice_item is None:
                    raise MiroReconciliationSkipped('MIRO_ITEM_ROWS_UNVERIFIED')
                footer = self.screen._po_items_footer(table)
                total_items = footer[1] if footer else None
                items = []
                for row in range(start, end):
                    if self._is_invoice_item(table, row - position, invoice_item):
                        items.append(row)
                        if total_items and seen + len(items) == total_items:
                            break
                seen += len(items)
                amount_cells = self._amount_cells(table, (row - position for row in items))
                if require_editable:
                    states = [amount_editability(amount_cells.get(row - position)) for row in items]
                    if False in states:
                        raise MiroReconciliationSkipped('MIRO_AMOUNT_NOT_EDITABLE')
                    incomplete_amounts |= None in states
                if items and not incomplete_amounts and line_error is None:
                    try:
                        columns = self._columns(table)
                        lines.extend(self._line(table, row, position, columns, amount_cells) for row in items)
                    except MiroReconciliationSkipped as exc:
                        # Finish checking Amount on later pages before reporting a PO read error.
                        line_error = exc
                    except SAP_READ_ERRORS:
                        line_error = MiroReconciliationSkipped('MIRO_PO_REFERENCE_UNVERIFIED')
                if total_items is not None and seen >= total_items:
                    break
                start = end
            if incomplete_amounts:
                raise MiroReconciliationSkipped('MIRO_AMOUNT_EDITABILITY_UNVERIFIED')
            if line_error is not None:
                raise line_error
            if total_items is not None and seen != total_items:
                raise MiroReconciliationSkipped('MIRO_ITEM_ROWS_UNVERIFIED')
        except MiroReconciliationSkipped:
            raise
        except AMOUNT_READ_ERRORS:
            raise MiroReconciliationSkipped('MIRO_ITEM_ROWS_UNVERIFIED') from None
        finally:
            self._restore_position(previous_position)
        self.before = {line.row: line for line in lines}
        return tuple(lines)

    def write_miro_amounts(self, changes):
        previous_position = self.screen._po_items_table().VerticalScrollbar.Position
        try:
            # Check all rows before staging any change, then recheck each cell before writing.
            for row, _ in changes:
                self._editable_amount(row)
            for row, value in changes:
                field = self._editable_amount(row)
                field.Text = f'{value:.2f}'
        except MiroReconciliationSkipped:
            raise
        except AMOUNT_READ_ERRORS:
            raise MiroReconciliationSkipped('MIRO_LINE_AMOUNT_READBACK_MISMATCH') from None
        finally:
            self._restore_position(previous_position)

    def _page(self, row):
        table = self.screen._po_items_table()
        position = table.VerticalScrollbar.Position
        if not position <= row < position + table.VisibleRowCount:
            table.VerticalScrollbar.Position = min(row, table.VerticalScrollbar.Maximum)
            table = self.screen._po_items_table()
            position = table.VerticalScrollbar.Position
        if not position <= row < position + table.VisibleRowCount:
            raise MiroReconciliationSkipped('MIRO_ITEM_ROWS_UNVERIFIED')
        return table, position

    def _restore_position(self, position):
        table = self.screen._po_items_table()
        if table.VerticalScrollbar.Position != position:
            table.VerticalScrollbar.Position = position
            if self.screen._po_items_table().VerticalScrollbar.Position != position:
                raise MiroReconciliationSkipped('MIRO_ITEM_ROWS_UNVERIFIED')

    def _columns(self, table):
        columns = [column for column in table.Columns]
        invoice_item = self.screen._invoice_item_column(columns)
        purchase_order = self._named_column(table, columns, 'DRSEG-EBELN',
                                            {'purchase order', 'purchasing document', 'purchasing document number'})
        po_item = self._named_column(table, columns, 'DRSEG-EBELP',
                                     {'purchase order item', 'purchasing document item', 'item of purchasing document',
                                      'item number of purchasing document', 'purchase order item number'})
        result = (invoice_item, purchase_order, po_item)
        if None in result or len(set(result)) != len(result):
            raise MiroReconciliationSkipped('MIRO_PO_REFERENCE_UNVERIFIED')
        return result

    @staticmethod
    def _named_column(table, columns, field_name, labels):
        selector = re.compile(rf'{re.escape(table.Id)}/(?:ctxt|txt|lbl){field_name}\[([0-9]+),[0-9]+\]')
        by_id = set()
        for kind in ITEM_FIELDS:
            try:
                fields = [field for field in table.FindAllByName(field_name, kind)]
            except SAP_READ_ERRORS:
                continue
            for field in fields:
                match = selector.fullmatch(field.Id)
                if match:
                    by_id.add(int(match[1]))
        if by_id:
            return next(iter(by_id)) if len(by_id) == 1 else None
        matches = [index for index, column in enumerate(columns)
                   if any(column_text(column, prop) in labels for prop in ('Title', 'DefaultTooltip', 'Tooltip'))]
        return matches[0] if len(matches) == 1 else None

    def _amount_cells(self, table, rows):
        try:
            recorded = self.screen._recorded_amount_cells(table)
        except SAP_READ_ERRORS:
            recorded = {}
        try:
            labeled = amount_column(table.Columns)
        except SAP_READ_ERRORS:
            labeled = None
        cells = {}
        for row in rows:
            # The caption is useful even when a display-only field has no technical input ID.
            if labeled is not None:
                try:
                    field = table.GetCell(row, labeled)
                    if self._amount_id_at(table, field, labeled, row):
                        cells[row] = field
                        continue
                    if amount_editability(field) is False:
                        sap_amount(field.Text)
                        cells[row] = field
                        continue
                except AMOUNT_READ_ERRORS:
                    pass
            field = recorded.get(row)
            if field is None:
                # The SAP recorder identified column 37. Use it only when the exact ID still exists.
                for column in dict.fromkeys((labeled, 37)):
                    if column is None:
                        continue
                    candidate = self._amount_by_id(table, column, row)
                    if candidate is not None and (column == labeled or amount_editability(candidate) is False):
                        field = candidate
                        break
            if field is not None:
                cells[row] = field
        return cells

    @staticmethod
    def _amount_id_at(table, field, column, row):
        return (field.Type in ITEM_FIELDS and field.Id in
                {f'{table.Id}/{prefix}DRSEG-WRBTR[{column},{row}]' for prefix in ('txt', 'ctxt', 'lbl')})

    def _amount_by_id(self, table, column, row):
        for prefix in ('txt', 'ctxt', 'lbl'):
            try:
                path = f'{table.Id}/{prefix}DRSEG-WRBTR[{column},{row}]'
                field = table.FindById(path, False)
                if field is not None and self._amount_id_at(table, field, column, row):
                    return field
            except SAP_READ_ERRORS:
                continue
        return None

    @staticmethod
    def _is_invoice_item(table, relative, invoice_item):
        indicator = table.GetCell(relative, invoice_item).Text.strip()
        if not indicator.strip('_0'):
            return False
        if not re.fullmatch(r'[0-9]{1,8}', indicator):
            raise MiroReconciliationSkipped('MIRO_ITEM_ROWS_UNVERIFIED')
        return True

    @staticmethod
    def _line(table, row, position, columns, amount_cells):
        relative = row - position
        invoice_item, po_column, item_column = columns
        if not SapMiroReconciliation._is_invoice_item(table, relative, invoice_item):
            raise MiroReconciliationSkipped('MIRO_ITEM_ROWS_UNVERIFIED')
        field = amount_cells.get(relative)
        if field is None:
            raise MiroReconciliationSkipped('MIRO_LINE_AMOUNT_UNREADABLE')
        try:
            po = table.GetCell(relative, po_column).Text.strip()
            item = table.GetCell(relative, item_column).Text.strip()
        except SAP_READ_ERRORS:
            raise MiroReconciliationSkipped('MIRO_PO_REFERENCE_UNVERIFIED') from None
        try:
            amount = sap_amount(field.Text)
        except AMOUNT_READ_ERRORS:
            raise MiroReconciliationSkipped('MIRO_LINE_AMOUNT_UNREADABLE') from None
        return DevMiroLine(row, po, item, amount)

    @staticmethod
    def _require_editable_amounts(fields):
        states = [amount_editability(field) for field in fields]
        if False in states:
            raise MiroReconciliationSkipped('MIRO_AMOUNT_NOT_EDITABLE')
        if None in states:
            raise MiroReconciliationSkipped('MIRO_AMOUNT_EDITABILITY_UNVERIFIED')

    def _editable_amount(self, row):
        table, position = self._page(row)
        amount_cells = self._amount_cells(table, (row - position,))
        current = self._line(table, row, position, self._columns(table), amount_cells)
        if current != self.before.get(row):
            raise MiroReconciliationSkipped('MIRO_LINE_AMOUNT_READBACK_MISMATCH')
        field = amount_cells[row - position]
        self._require_editable_amounts((field,))
        self.screen.check()
        return field
