from decimal import Decimal
from pathlib import Path
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

from app.miro.flow import DevMiroLine, MiroReconciliationSkipped, VbrpLine, VbrpSnapshot, finish_dev_invoice
from app.miro.runner import FieldAssignment, MiroRunner, LocalMiroEntry, VerifiedMiroDevScreen
from app.miro.reconciliation import SE16_GRID, SapMiroReconciliation, Se16BillingReader
from app.miro.selectors import SelectorRegistry


TARGET = ('PRD', '240')
DOCUMENT = '8000000001'


class DataBrowserFixture:
    def __init__(self, tables):
        self.tables = tables
        self.queries = []
        self.session = Mock(Id='/app/con[0]/ses[1]', Busy=False,
                            Info=SimpleNamespace(SystemName=TARGET[0], Client=TARGET[1], User='TEST',
                                                 Transaction='SESSION_MANAGER'))
        self.session.StartTransaction.side_effect = self.start
        self.session.FindById.side_effect = self.find
        self.window = self.control('wnd[0]', 'GuiMainWindow', Text='Data Browser')
        self.window.SendVKey = Mock(side_effect=self.open_selection)
        self.table_field = self.control('wnd[0]/usr/ctxtDATABROWSE-TABLENAME', 'GuiCTextField', Text='', Changeable=True)
        self.lower = self.control('wnd[0]/usr/ctxtI1-LOW', 'GuiCTextField', Text='', Changeable=True, sLeftLabel='VBELN')
        self.upper = self.control('wnd[0]/usr/ctxtI1-HIGH', 'GuiCTextField', Text='')
        self.limit = self.control('wnd[0]/usr/txtMAX_SEL', 'GuiTextField', Text='200')
        self.execute = self.control('wnd[0]/tbar[1]/btn[8]', 'GuiButton', Text='', Tooltip='Execute (F8)')
        self.execute.Press = Mock(side_effect=self.run_query)
        self.grid = None

    def control(self, path, kind, **properties):
        return SimpleNamespace(Id=f'{self.session.Id}/{path}', Type=kind, **properties)

    def find(self, path, _):
        return {'wnd[0]': self.window, 'wnd[0]/usr/ctxtDATABROWSE-TABLENAME': self.table_field,
                'wnd[0]/usr/ctxtI1-LOW': self.lower, 'wnd[0]/usr/ctxtI1-HIGH': self.upper,
                'wnd[0]/usr/txtMAX_SEL': self.limit, 'wnd[0]/tbar[1]/btn[8]': self.execute,
                SE16_GRID: self.grid}.get(path)

    def start(self, transaction):
        self.session.Info.Transaction = transaction
        self.window.Text = 'Data Browser'
        self.lower.Text = ''
        self.grid = None

    def open_selection(self, key):
        if key != 0:
            raise AssertionError('Unexpected SE16 key')
        self.window.Text = f'Data Browser: Table {self.table_field.Text}: Selection Screen'

    def run_query(self):
        name = self.table_field.Text
        self.queries.append((name, self.lower.Text))
        rows = self.tables[name]
        self.window.Text = f'Data Browser: Table {name} Select Entries'
        self.grid = self.control(SE16_GRID, 'GuiShell', SubType='GridView', RowCount=len(rows), ColumnOrder=tuple(rows[0]),
                                 FirstVisibleRow=0, VisibleRowCount=1, GetCellValue=lambda row, key: rows[row][key])


def billing_rows():
    return [{'VBELN': DOCUMENT, 'AUBEL': '0001000001', 'AUPOS': '000010', 'NETWR': '1,500.08'},
            {'VBELN': DOCUMENT, 'AUBEL': '0001000002', 'AUPOS': '000030', 'NETWR': '1,100.00'}]


def miro_table(screen):
    table_id = '/app/con[0]/ses[0]/wnd[0]/usr/tblSAPLMR1MTC_MR1M'
    values = [('1000001', '10', '1,500.01'), ('1000002', '30', '1,100.00')]
    columns = [SimpleNamespace(Title='Item', Tooltip='Invoice Item', DefaultTooltip=''),
               SimpleNamespace(Title='Purchase order', Tooltip='Purchasing Document', DefaultTooltip=''),
               SimpleNamespace(Title='Item', Tooltip='Purchasing Document Item', DefaultTooltip=''),
               SimpleNamespace(Title='Amount', Tooltip='Amount', DefaultTooltip='')]
    rows = []
    for index, (po, item, net) in enumerate(values, 1):
        rows.append([SimpleNamespace(Text=str(index)), SimpleNamespace(Text=po), SimpleNamespace(Text=item),
                     SimpleNamespace(Text=net, Type='GuiTextField', Id=f'{table_id}/txtDRSEG-WRBTR[3,0]', Changeable=True)])
    table = Mock(Id=table_id, Columns=columns, RowCount=2, VisibleRowCount=1,
                 VerticalScrollbar=SimpleNamespace(Position=0, Maximum=1))
    table.GetCell.side_effect = lambda row, col: rows[table.VerticalScrollbar.Position + row][col]
    table.FindAllByName.side_effect = lambda name, kind: (
        [table.GetCell(0, 3)] if (name, kind) == ('DRSEG-WRBTR', 'GuiTextField') else [])
    screen._po_items_table = Mock(return_value=table)
    screen._invoice_item_column = VerifiedMiroDevScreen._invoice_item_column
    screen._recorded_amount_cells = VerifiedMiroDevScreen._recorded_amount_cells
    screen._po_items_footer = Mock(return_value=(2, 2))
    screen.check = Mock()
    return table, rows


class MiroReconciliationTests(unittest.TestCase):
    def test_se16_reads_vbrp_items_and_checks_header_currency_when_needed(self):
        browser = DataBrowserFixture({'VBRP': billing_rows(), 'VBRK': [{'VBELN': DOCUMENT, 'WAERK': 'THB'}]})
        result = Se16BillingReader(browser.session, TARGET, Mock()).read(DOCUMENT)
        self.assertEqual(browser.queries, [('VBRP', DOCUMENT), ('VBRK', DOCUMENT)])
        self.assertEqual(result, VbrpSnapshot(DOCUMENT, 'THB', (
            VbrpLine('0001000001', '000010', Decimal('1500.08')),
            VbrpLine('0001000002', '000030', Decimal('1100.00')),
        )))

    def test_unverified_filter_truncated_results_and_foreign_currency_skip(self):
        items = billing_rows()
        for values in items:
            values['WAERK'] = 'USD'
        with self.subTest('wrong selection field'):
            browser = DataBrowserFixture({'VBRP': items})
            browser.lower.sLeftLabel = 'Material'
            with self.assertRaisesRegex(MiroReconciliationSkipped, 'VBRP_LOOKUP_FAILED'):
                Se16BillingReader(browser.session, TARGET, Mock()).read(DOCUMENT)
            browser.execute.Press.assert_not_called()
        with self.subTest('hit limit reached'):
            browser = DataBrowserFixture({'VBRP': items})
            browser.limit.Text = '2'
            with self.assertRaisesRegex(MiroReconciliationSkipped, 'VBRP_LOOKUP_FAILED'):
                Se16BillingReader(browser.session, TARGET, Mock()).read(DOCUMENT)
        with self.subTest('foreign currency'):
            browser = DataBrowserFixture({'VBRP': items})
            with self.assertRaisesRegex(MiroReconciliationSkipped, 'VBRP_DOCUMENT_OR_CURRENCY_UNVERIFIED'):
                Se16BillingReader(browser.session, TARGET, Mock()).read(DOCUMENT)

    def test_miro_prechecks_all_amount_cells_before_writing(self):
        screen = Mock()
        table, rows = miro_table(screen)
        reconciliation = SapMiroReconciliation(screen, Mock())
        self.assertEqual(reconciliation.read_miro_lines(), (
            DevMiroLine(0, '1000001', '10', Decimal('1500.01')),
            DevMiroLine(1, '1000002', '30', Decimal('1100.00')),
        ))
        rows[1][3].Changeable = False
        with self.assertRaisesRegex(MiroReconciliationSkipped, 'MIRO_AMOUNT_NOT_EDITABLE'):
            reconciliation.write_miro_amounts(((0, Decimal('1500.08')), (1, Decimal('1100.01'))))
        self.assertEqual(rows[0][3].Text, '1,500.01')
        self.assertEqual(table.VerticalScrollbar.Position, 0)

    def test_miro_checks_offscreen_amount_before_opening_se16(self):
        for changeable, expected in ((False, 'MIRO_AMOUNT_NOT_EDITABLE'),
                                     (None, 'MIRO_AMOUNT_EDITABILITY_UNVERIFIED')):
            with self.subTest(changeable=changeable):
                screen = Mock()
                screen.target = TARGET
                screen.balance.return_value = Decimal('0.18')
                screen.amounts_locked.return_value = False
                table, rows = miro_table(screen)
                table.Columns[1].Title = table.Columns[1].Tooltip = ''
                rows[1][3].Changeable = changeable
                open_lookup = Mock()
                reconciliation = SapMiroReconciliation(screen, open_lookup)

                outcome = finish_dev_invoice(screen, DOCUMENT, reconciliation)

                self.assertEqual((outcome.status, outcome.reason, outcome.balance),
                                 ('SKIPPED', expected, Decimal('0.18')))
                open_lookup.assert_not_called()
                screen.simulate.assert_not_called()
                self.assertEqual(table.VerticalScrollbar.Position, 0)

    def test_locked_amount_wins_when_purchase_order_column_cannot_be_read(self):
        screen = Mock()
        screen.target = TARGET
        screen.balance.return_value = Decimal('0.18')
        screen.amounts_locked.return_value = False
        table, rows = miro_table(screen)
        table.Columns[1].Title = table.Columns[1].Tooltip = ''
        amount = rows[0][3]
        amount.Id = amount.Id.replace('/txtDRSEG-WRBTR', '/lblDRSEG-WRBTR')
        amount.Type = 'GuiLabel'
        del amount.Changeable
        table.FindAllByName.side_effect = AttributeError('No name lookup in this SAP layout')
        table.Children = [amount]
        open_lookup = Mock()
        reconciliation = SapMiroReconciliation(screen, open_lookup)

        outcome = finish_dev_invoice(screen, DOCUMENT, reconciliation)

        self.assertEqual((outcome.status, outcome.reason, outcome.balance),
                         ('SKIPPED', 'MIRO_AMOUNT_NOT_EDITABLE', Decimal('0.18')))
        open_lookup.assert_not_called()

    def test_recorded_sap_id_finds_locked_amount_when_column_search_fails(self):
        screen = Mock()
        screen.target = TARGET
        screen.balance.return_value = Decimal('0.18')
        screen.amounts_locked.return_value = False
        table, rows = miro_table(screen)
        table.Columns[3].Title = table.Columns[3].Tooltip = ''
        table.FindAllByName.return_value = []
        table.FindAllByName.side_effect = None
        amount = rows[0][3]
        amount.Id = f'{table.Id}/txtDRSEG-WRBTR[37,0]'
        amount.Changeable = False
        table.FindById.side_effect = lambda path, optional: amount if path == amount.Id else None
        open_lookup = Mock()

        outcome = finish_dev_invoice(screen, DOCUMENT, SapMiroReconciliation(screen, open_lookup))

        self.assertEqual((outcome.status, outcome.reason, outcome.balance),
                         ('SKIPPED', 'MIRO_AMOUNT_NOT_EDITABLE', Decimal('0.18')))
        open_lookup.assert_not_called()

    def test_footer_prevents_blank_rows_from_masking_locked_amount(self):
        screen = Mock()
        screen.target = TARGET
        screen.balance.return_value = Decimal('0.18')
        screen.amounts_locked.return_value = False
        table, rows = miro_table(screen)
        table.RowCount, table.VisibleRowCount = 10, 5
        rows[1][3].Id = f'{table.Id}/txtDRSEG-WRBTR[3,1]'
        rows[1][3].Changeable = False
        table.FindAllByName.side_effect = None
        table.FindAllByName.return_value = []
        open_lookup = Mock()

        outcome = finish_dev_invoice(screen, DOCUMENT, SapMiroReconciliation(screen, open_lookup))

        self.assertEqual((outcome.status, outcome.reason, outcome.balance),
                         ('SKIPPED', 'MIRO_AMOUNT_NOT_EDITABLE', Decimal('0.18')))
        self.assertTrue(all(call.args[0] < 2 for call in table.GetCell.call_args_list))
        open_lookup.assert_not_called()

    def test_dev_entry_uses_se16_then_updates_only_the_matching_amount_and_closes_lookup(self):
        items = billing_rows()
        for values in items:
            values['WAERK'] = 'THB'
        browser = DataBrowserFixture({'VBRP': items})
        main = Mock(Id='/app/con[0]/ses[0]', Busy=False,
                    Info=SimpleNamespace(SystemName=TARGET[0], Client=TARGET[1], User='TEST',
                                         Transaction='SESSION_MANAGER', Program='HOME', ScreenNumber=100))
        main.FindById.return_value = None

        def start_miro(transaction):
            main.Info.Transaction, main.Info.Program, main.Info.ScreenNumber = transaction, 'SAPLMR1M', 6000

        main.StartTransaction.side_effect = start_miro
        sessions = [main]
        connection = Mock(Id='/app/con[0]', Sessions=sessions)
        main.CreateSession.side_effect = lambda: sessions.append(browser.session)
        connection.CloseSession.side_effect = lambda _: sessions.remove(browser.session)
        entry = LocalMiroEntry(SelectorRegistry.load(), (FieldAssignment('billing_document', 'recorded-control', DOCUMENT),))
        with patch('app.miro.runner.VerifiedMiroDevScreen') as screen_class:
            screen = screen_class.return_value
            screen.session, screen.session_id, screen.target = main, main.Id, TARGET
            screen.has_invoice_item.return_value = True
            screen.amounts_locked.return_value = False
            screen.balance.side_effect = [Decimal('0.18'), Decimal('0.00'), Decimal('0.00')]
            screen.simulate.return_value = Decimal('0.00')
            _, rows = miro_table(screen)
            outcome = MiroRunner().enter(SimpleNamespace(session=main, connection=connection), entry, Mock(),
                                              directory=Path('unused'), target=TARGET, simulation_batch=True)
        self.assertEqual(outcome.status, 'SIMULATED')
        self.assertEqual(browser.queries, [('VBRP', DOCUMENT)])
        self.assertEqual([row[3].Text for row in rows], ['1500.08', '1,100.00'])
        connection.CloseSession.assert_called_once_with(browser.session.Id)
        self.assertEqual(sessions, [main])
        screen.validate_entry.assert_called_once_with()
        screen.simulate.assert_called_once_with()
