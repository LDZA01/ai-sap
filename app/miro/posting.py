"""The attended MIRO Post action and the read-back recorded in the original UiPath workflow."""

import re
from decimal import Decimal

from app.miro.flow import sap_amount
from app.miro.runner import LiveMiroBlocked, _dev_simulation_selector


POST_SUCCESS = re.compile(r'Document no\.\s+([0-9]{10})\s+(?:was\s+)?(?:created|posted)(?:[ .].*)?', re.I)
ACCOUNTING_DOCUMENTS_TITLE = 'List of Documents in Accounting'


class MiroPostUnconfirmed(RuntimeError):
    """A Post action may have reached SAP. The durable reservation must be retained."""


class MiroPosting:
    def __init__(self, store, request_id):
        self.store = store
        self.request_id = request_id

    @staticmethod
    def key(target, invoice):
        return (*target, invoice['Payer Company'].upper(), invoice['Billing Document'].upper())

    def post(self, screen, key):
        screen._context(modal=True)
        user = screen.session.Info.User
        if not isinstance(user, str) or not user.strip():
            raise LiveMiroBlocked('SAP_POST_USER_UNVERIFIED')
        screen._simulation_result_dialog()
        balance_id = _dev_simulation_selector(screen.registry, 'simulation_result')
        balance = screen._find(f'wnd[1]/{balance_id}', ('GuiTextField', 'GuiCTextField', 'GuiLabel'), key='simulation_result')
        if sap_amount(balance.Text) != Decimal('0.00'):
            raise LiveMiroBlocked('SAP_BALANCE_REMAINS_NONZERO')
        button = screen._find('wnd[1]/tbar[0]/btn[11]', ('GuiButton',), key='post_button')
        labels = (getattr(button, 'Text', ''), getattr(button, 'Tooltip', ''))
        if not any(re.fullmatch(r'Post(?:\s*\([^\r\n]*\))?', str(label).strip(), re.I) for label in labels):
            raise LiveMiroBlocked('SAP_POST_ACTION_UNVERIFIED')
        status = screen._find('wnd[0]/sbar', ('GuiStatusbar',))
        before = status.MessageType, status.Text.strip()
        screen.check()
        if not self.store.reserve_miro_post(key, self.request_id):
            raise MiroPostUnconfirmed('A posting record already exists')
        try:
            screen._context(modal=True)
            screen._simulation_result_dialog()
            if screen.session.Info.User != user:
                raise MiroPostUnconfirmed('SAP user changed before the posting action')
            button.Press()
            screen._context()
            if screen.session.Info.User != user:
                raise MiroPostUnconfirmed('SAP user changed after the posting action')
            status = screen._status()
            after = status.MessageType, status.Text.strip()
            match = POST_SUCCESS.fullmatch(after[1])
            if after == before or after[0] != 'S' or match is None:
                raise MiroPostUnconfirmed('SAP posting confirmation was not recognized')
            document, company, year = self._follow_on_accounting_document(screen, match[1], key[2])
            self.store.confirm_miro_post(key, self.request_id, document, year)
        except Exception:
            raise MiroPostUnconfirmed('ตรวจผล Post ใน SAP ก่อนทำรายการนี้อีกครั้ง') from None
        return document, company, year

    @staticmethod
    def _follow_on_accounting_document(screen, invoice_document, expected_company):
        window = screen._find('wnd[0]', ('GuiMainWindow',))
        screen.check()
        window.SendVKey(24)  # Shift+F12, Display Invoice Document in the UiPath recording.
        MiroPosting._require_same_window(screen)
        title = screen._find('wnd[0]', ('GuiMainWindow',)).Text.strip()
        if not re.fullmatch(rf'Display Invoice Document\s+{invoice_document}\s+[0-9]{{4}}', title):
            raise MiroPostUnconfirmed('SAP displayed a different invoice document')
        follow_on = screen._find('wnd[0]/tbar[1]/btn[8]', ('GuiButton',), key='follow_on_documents')
        labels = (getattr(follow_on, 'Text', ''), getattr(follow_on, 'Tooltip', ''))
        if not any(re.fullmatch(r'Follow-On Documents\s*\.{0,3}', str(label).strip(), re.I) for label in labels):
            raise MiroPostUnconfirmed('SAP Follow-On Documents action was not recognized')
        screen.check()
        follow_on.Press()
        MiroPosting._require_same_window(screen, allow_dialog=True)
        popup = screen.session.FindById('wnd[1]', False)
        selected_document = MiroPosting._open_accounting_row(screen) if popup is not None else None
        MiroPosting._require_same_window(screen)
        if screen._find('wnd[0]', ('GuiMainWindow',)).Text.strip() != 'Display Document: Data Entry View':
            raise MiroPostUnconfirmed('SAP accounting document screen was not recognized')
        fields = ('txtBKPF-BELNR', 'ctxtBKPF-BUKRS', 'txtBKPF-GJAHR')
        number, company, year = (screen._find(f'wnd[0]/usr/{field}', ('GuiTextField', 'GuiCTextField')).Text.strip()
                                 for field in fields)
        if (not re.fullmatch(r'[0-9]{10}', number) or company != expected_company or not re.fullmatch(r'[0-9]{4}', year)
                or (selected_document is not None and number != selected_document)):
            raise MiroPostUnconfirmed('SAP accounting document does not match the selected company')
        return number, company, year

    @staticmethod
    def _open_accounting_row(screen):
        dialog = screen._find('wnd[1]', ('GuiModalWindow',))
        if dialog.Text.strip() != ACCOUNTING_DOCUMENTS_TITLE or screen.session.FindById('wnd[2]', False) is not None:
            raise MiroPostUnconfirmed('SAP displayed a different Follow-On Documents popup')
        grids = []
        controls = list(dialog.Children)
        while controls:
            control = controls.pop()
            if control.Type == 'GuiGridView' or (control.Type == 'GuiShell' and control.SubType == 'GridView'):
                grids.append(control)
            elif getattr(control, 'ContainerType', False):
                controls.extend(control.Children)
        if len(grids) != 1 or not grids[0].Id.startswith(f'{screen.session_id}/wnd[1]/usr/'):
            raise MiroPostUnconfirmed('SAP accounting document list could not be identified')
        grid = grids[0]
        column_titles = {
            column: {title.strip().casefold() for title in grid.GetColumnTitles(column)}
            for column in grid.ColumnOrder
        }
        document_columns = [column for column, titles in column_titles.items() if 'document' in titles]
        object_columns = [column for column, titles in column_titles.items() if 'object type text' in titles]
        if len(document_columns) != 1 or len(object_columns) != 1 or document_columns == object_columns:
            raise MiroPostUnconfirmed('SAP accounting document columns could not be identified')
        document_column, object_column = document_columns[0], object_columns[0]
        matches = [row for row in range(grid.RowCount)
                   if grid.GetCellValue(row, object_column).strip().casefold() == 'accounting document']
        if len(matches) != 1:
            raise MiroPostUnconfirmed('SAP did not show exactly one Accounting document')
        row = matches[0]
        document = grid.GetCellValue(row, document_column).strip()
        if not re.fullmatch(r'[0-9]{10}', document):
            raise MiroPostUnconfirmed('SAP accounting document number is invalid')
        screen.check()
        grid.SetCurrentCell(row, document_column)
        if grid.GetCellValue(row, document_column).strip() != document:
            raise MiroPostUnconfirmed('SAP accounting document selection changed')
        grid.DoubleClickCurrentCell()
        return document

    @staticmethod
    def _require_same_window(screen, *, allow_dialog=False):
        screen._wait_for_idle()
        info = screen.session.Info
        if ((info.SystemName, info.Client) != screen.target
                or (not allow_dialog and screen.session.FindById('wnd[1]', False) is not None)):
            raise MiroPostUnconfirmed('SAP switched to an unrecognized screen')

    @staticmethod
    def return_home(screen):
        MiroPosting._require_same_window(screen)
        window = screen._find('wnd[0]', ('GuiMainWindow',))
        if window.Text.strip() != 'Display Document: Data Entry View':
            raise LiveMiroBlocked('SAP_POST_RETURN_SCREEN_UNVERIFIED')
        command = screen._find('wnd[0]/tbar[0]/okcd', ('GuiOkCodeField',))
        screen.check()
        command.Text = '/n'
        window.SendVKey(0)
