import logging
import asyncio
import json
import tempfile
import unittest
from pathlib import Path
from threading import Event
from unittest.mock import patch, Mock

from openpyxl import load_workbook

from app.input_templates import build_template
from app.pricing_reader import load_pricing, PricingStatusWriter, ZPD6_SHEET
from app.vk11_pricing_runner import Vk11PricingRunner, REFERENCE_ID, PricingRowError, PricingBatchStopped
from test_pricing import FakeSap, FakeSession, Control
from app.main import create_app
from app.task_queue import TaskQueue
from app.pricing_process import run_pricing_process
from app.sap_gui import SapMessage
from app.models import AppConfig, SapConfig, EmailConfig, RuntimeConfig
from test_task_queue import asgi_request, workbook_bytes


def source(root, count=1):
    path = root / 'zpd6.xlsx'
    path.write_bytes(build_template('zpd6'))
    book = load_workbook(path)
    sheet = book[ZPD6_SHEET]
    sheet['B1'] = '00102739'
    for index in range(count):
        for column, value in enumerate([f'REF{count-index:03}', None, 5+index, None,
                                        '13.05.2026', '31.12.2026'], 1):
            sheet.cell(index+4, column, value)
    book.save(path)
    book.close()
    return path


class Zpd6Session(FakeSession):
    def __init__(self):
        super().__init__(visible=3, capacity=20, sort_on_enter=True)
        self.radio = Control('Customer/Your Reference', 'GuiRadioButton')
        self.wrong_radio = Control('Customer/Your Reference/Material', 'GuiRadioButton')
        self.key_popup = Control(kind='GuiModalWindow', children=[self.wrong_radio, self.radio])

    def enter(self, key):
        if key == 0 and self.state == 'entries':
            self.values = {('ctxtKOMG-MATNR' if name == 'txtKOMG-IHREZ_E' else name, row): value
                           for (name, row), value in self.values.items()}
            super().enter(key)
            self.values = {('txtKOMG-IHREZ_E' if name == 'ctxtKOMG-MATNR' else name, row): value
                           for (name, row), value in self.values.items()}
        else:
            super().enter(key)

    def findById(self, path, required=True):
        if path == REFERENCE_ID or '/ctxtKOMG-MATNR[' in path:
            raise AssertionError('ZPD6 must not use ZP02 header Reference or Material')
        return super().findById(path, required)


class Zpd6Tests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def read(self, path):
        return load_pricing(path, format_name='zpd6')

    def test_template_and_reader(self):
        path = source(self.root)
        item = self.read(path)[0]
        self.assertEqual((item.customer, item.reference, item.amount, item.unit, item.material),
                         ('00102739', 'REF001', '5', '%', ''))
        book = load_workbook(path)
        self.assertIsNone(book[ZPD6_SHEET]['A2'].value)
        self.assertEqual(book[ZPD6_SHEET].freeze_panes, 'A4')
        self.assertIn('คำแนะนำ', book.sheetnames)
        book.close()

    def test_writer_reupload_and_changed_success_review(self):
        path = source(self.root)
        item = self.read(path)[0]
        item.upload_status, item.saved_fingerprint = 'Success', item.fingerprint()
        output = self.root / 'result.xlsx'
        writer = PricingStatusWriter(path, output, format_name='zpd6')
        writer.set_item_status(item)
        writer.save()
        writer.close()
        reread = self.read(output)[0]
        self.assertTrue(reread.already_saved())
        reread.amount = '6'
        self.assertTrue(reread.requires_review())
        reread.amount, reread.format_name = '5', 'zp02'
        self.assertNotEqual(reread.fingerprint(), item.saved_fingerprint)

    def test_bad_cells_and_overlapping_references_rejected(self):
        for cell, value, message in [('B1', None, 'Customer'), ('A4', None, 'Ref.'),
                                     ('C4', '=1+1', 'value'), ('D4', 'THB', 'unit'),
                                     ('C4', -1, 'finite'), ('F4', '01.01.2026', 'after')]:
            with self.subTest(cell=cell, value=value):
                path = source(self.root)
                book = load_workbook(path)
                book[ZPD6_SHEET][cell] = value
                book.save(path)
                book.close()
                with self.assertRaisesRegex(ValueError, message):
                    self.read(path)
        path = source(self.root, 2)
        book = load_workbook(path)
        book[ZPD6_SHEET]['A5'] = 'REF002'
        book.save(path)
        book.close()
        with self.assertRaisesRegex(ValueError, 'overlapping'):
            self.read(path)

    def test_reference_leading_zero_and_optional_columns(self):
        path = source(self.root)
        book = load_workbook(path)
        sheet = book[ZPD6_SHEET]
        sheet['A4'] = '00123'
        sheet.delete_cols(4)
        sheet.delete_cols(2)
        sheet['B1'] = '00102739'
        book.save(path)
        book.close()
        self.assertEqual(self.read(path)[0].reference, '00123')

    def test_multiple_references_pages_and_one_save(self):
        items = self.read(source(self.root, 15))
        sap = FakeSap()
        sap.session = Zpd6Session()
        with patch('app.vk11_pricing_runner.time.sleep'):
            result = Vk11PricingRunner(sap, logging.getLogger('zpd6'), format_name='zpd6').update_items(items)
        self.assertEqual(result.status, 'S')
        self.assertEqual((sap.opens, sap.session.saves), (1, 1))
        self.assertEqual(sap.session.fields['wnd[0]/usr/ctxtRV13A-KSCHL'].Text, 'ZPD6')
        self.assertTrue(sap.session.radio.Selected)
        self.assertFalse(sap.session.wrong_radio.Selected)
        saved = sap.session.saved_values
        self.assertEqual({saved['txtKOMG-IHREZ_E', i]: saved['txtKONP-KBETR', i] for i in range(15)},
                         {item.reference: item.amount for item in items})
        self.assertTrue(all(saved['ctxtKONP-KONWA', i] == '%' for i in range(15)))

    def test_wrong_format_and_customer_block_save(self):
        items = self.read(source(self.root, 2))
        sap = FakeSap()
        runner = Vk11PricingRunner(sap, logging.getLogger('zpd6'), format_name='zpd6')
        items[1].customer = 'OTHER'
        with self.assertRaises(PricingRowError):
            runner.update_items(items)
        items[1].customer, items[1].format_name = items[0].customer, 'zp02'
        with self.assertRaises(PricingRowError):
            runner.update_items(items)
        self.assertEqual(sap.session.saves, 0)

    def test_stop_and_validation_error_never_save(self):
        items = self.read(source(self.root))
        for stopped in (True, False):
            with self.subTest(stopped=stopped):
                sap, event = FakeSap(), Event()
                sap.session = Zpd6Session()
                if stopped:
                    event.set()
                else:
                    sap.session.validation_error = True
                runner = Vk11PricingRunner(sap, logging.getLogger('zpd6'), format_name='zpd6')
                with patch('app.vk11_pricing_runner.time.sleep'):
                    with self.assertRaises(PricingBatchStopped if stopped else PricingRowError):
                        runner.update_items(items, stop_event=event)
                self.assertEqual(sap.session.saves, 0)

    def test_reference_length_error_is_clear_and_never_saves(self):
        items = self.read(source(self.root))
        items[0].reference = 'REFERENCE-TOO-LONG'
        sap = FakeSap()
        sap.session = Zpd6Session()
        find = sap.session.findById
        def limited(path, required=True):
            field = find(path, required)
            if '/txtKOMG-IHREZ_E[' in path:
                field.MaxLength = 12
            return field
        sap.session.findById = limited
        with patch('app.vk11_pricing_runner.time.sleep'):
            with self.assertRaisesRegex(PricingRowError, 'reference exceeds SAP field length 12'):
                Vk11PricingRunner(sap, logging.getLogger('zpd6'), format_name='zpd6').update_items(items)
        self.assertEqual(sap.session.saves, 0)

    def test_process_outputs_reference_and_success_fingerprints(self):
        path = source(self.root, 2)
        config = AppConfig(SapConfig('test', 'test', '240', 'test', 'test'),
                           EmailConfig('', 587, '', '', [], '', ''),
                           RuntimeConfig(dry_run=False, screenshot_on_error=False))
        runner, sap, events = Mock(), Mock(), []
        def save(items, **options):
            for index, item in enumerate(items, 1):
                options['on_preparing'](item, index, len(items))
            self.assertEqual([i.upload_status for i in self.read(self.root/'outputs/zpd6_result.xlsx')],
                             ['Processing', 'Processing'])
            return SapMessage('S', 'Saved')
        runner.update_items.side_effect = save
        with (patch('app.pricing_process.read_logon_config', return_value=config),
              patch('app.pricing_process.SapGuiClient', return_value=sap),
              patch('app.pricing_process.Vk11PricingRunner', return_value=runner) as factory):
            result = run_pricing_process(self.root/'config.xlsx', path, self.root,
                                         format_name='zpd6', progress_callback=events.append)
        factory.assert_called_once_with(sap, unittest.mock.ANY, format_name='zpd6')
        self.assertEqual(result.success_count, 2)
        self.assertTrue(all(i.already_saved() for i in self.read(result.output_path)))
        self.assertEqual([e['material'] for e in events if e['type'] == 'progress'], ['REF002', 'REF001'])

    def test_api_validate_enqueue_template_and_dashboard(self):
        path = source(self.root, 2)
        queue = TaskQueue(self.root/'api', execute=Mock())
        queue.start()
        queue.pause(True)
        self.addCleanup(queue.close)
        app = create_app(self.root/'api', queue)
        config = workbook_bytes([[key, 'test'] for key in
                                 ('SAP_LOGON_PATH', 'CONNECTION_NAME', 'CLIENT', 'USER', 'PASSWORD')])
        boundary = 'zpd6-test'
        parts = []
        for name, value, filename in [('config_file', config, 'config.xlsx'),
                                      ('pricing_file', path.read_bytes(), 'ZPD6.xlsm'),
                                      ('format_name', b'zpd6', None)]:
            disposition = f'Content-Disposition: form-data; name="{name}"'
            if filename:
                disposition += f'; filename="{filename}"'
            parts.append(f'--{boundary}\r\n{disposition}\r\n\r\n'.encode()+value+b'\r\n')
        body = b''.join(parts)+f'--{boundary}--\r\n'.encode()
        mime = 'multipart/form-data; boundary='+boundary
        status, payload = asyncio.run(asgi_request(app, 'POST', '/pricing/validate', body, mime))
        self.assertEqual((status, json.loads(payload)['total']), (200, 2))
        status, payload = asyncio.run(asgi_request(app, 'POST', '/api/tasks/pricing', body, mime))
        self.assertEqual(status, 201)
        task = queue.store.get(json.loads(payload)['job_id'])
        self.assertEqual((task['kind'], task['format_name'], task['state']), ('pricing', 'zpd6', 'queued'))
        status, payload = asyncio.run(asgi_request(app, 'GET', '/api/templates/zpd6'))
        self.assertEqual(status, 200)
        self.assertTrue(payload.startswith(b'PK'))
        status, payload = asyncio.run(asgi_request(app, 'GET', '/'))
        self.assertEqual(status, 200)
        self.assertIn(b'value="zpd6"', payload)
