"""ZPL3 regression scenarios. SAP is simulated; no live Save in this suite."""
import asyncio
import hashlib
import json
import logging
import tempfile
import unittest
import xml.etree.ElementTree as ET
from dataclasses import replace
from copy import copy
from datetime import date
from io import BytesIO
from pathlib import Path
from threading import Event
from unittest.mock import Mock, patch
from zipfile import ZipFile

from openpyxl import load_workbook

from app.input_templates import build_template
from app.main import create_app
from app.models import AppConfig, EmailConfig, RuntimeConfig, SapConfig
from app.pricing_process import run_pricing_process
from app.pricing_reader import PricingStatusWriter, ZPL1_KEYS, ZPL3_HPL_KEYS, load_pricing
from app.sap_gui import SapMessage
from app.task_queue import TaskQueue
from app.vk11_pricing_runner import (
    CONDITION_ID, CUSTOMER_ID, REFERENCE_ID, TABLE_ID, ZPL1_KEY_COMBINATION,
    ZPL1_VALUE_IDS, ZPL3_HPL_KEY_COMBINATION, ZPL3_HPL_VALUE_IDS,
    PricingBatchStopped, PricingRowError, PricingSaveUnconfirmedError,
    Vk11PricingRunner,
)
from app.zpl3_pricing_reader import ZPL3_COLUMNS
from test_pricing import Control, FakeSap, FakeSession
from test_task_queue import asgi_request, workbook_bytes


def legacy_template(format_name):
    """Keep original F:X scenarios independent of the compact download template."""
    from app.zpl3_pricing_reader import MFB_COLUMNS
    book = load_workbook(BytesIO(build_template(format_name)))
    sheet = book['adjust MFB' if format_name == 'zpl3_mfb' else 'adjust HPL']
    styles = {cell.value: (copy(cell.font), copy(cell.fill)) for cell in sheet[3] if cell.value}
    sheet.delete_rows(1, sheet.max_row)
    inputs = MFB_COLUMNS if format_name == 'zpl3_mfb' else ZPL3_COLUMNS
    for name, column in {**inputs, 'Upload Status':25, 'Upload Message':26, 'Upload Fingerprint':27}.items():
        cell=sheet.cell(3,column,name)
        cell.font,cell.fill=styles.get(name,styles['Prd.type'])
    sheet['F1'],sheet['F2']='Customer','Ref'
    sheet.freeze_panes='F4'
    output=BytesIO();book.save(output);book.close();return output.getvalue()


def source(root, count=1):
    path = root / 'source.xlsx'
    path.write_bytes(legacy_template('zpl3'))
    book = load_workbook(path)
    sheet = book['adjust HPL']
    sheet['G1'],sheet['G2']='00301955','000REF'
    for index in range(count):
        values = {'Prd.type': 'HPL', 'HPL PF Grade': 0, 'HPL plate': '09', 'thickness': 'A',
                  'width': 4, 'length': 8, 'color group': f'H{count-index:03}',
                  'amount': 585+index, 'Currency': 'THB', 'Per': 1, 'UoM': 'PC',
                  'Calculation Type': 'C', 'valid from': '21.07.2026', 'valid to': '31.12.2026'}
        for name, value in values.items():
            sheet.cell(index+4, ZPL3_COLUMNS[name], value)
    book.save(path)
    book.close()
    return path


def edit(path, changes):
    book = load_workbook(path)
    for cell, value in changes.items():
        book['adjust HPL'][cell] = value
    book.save(path)
    book.close()


def formula_cache(path, coordinate, value, kind='str'):
    """Supply Excel-style cached results in a disposable XML fixture, not evaluation."""
    with ZipFile(path) as archive:
        files = {name: archive.read(name) for name in archive.namelist()}
    namespace = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    tree = ET.fromstring(files['xl/worksheets/sheet1.xml'])
    cell = next(c for c in tree.iter(namespace+'c') if c.attrib['r'] == coordinate)
    cell.set('t', kind)
    cached = cell.find(namespace+'v')
    if cached is None:
        cached = ET.SubElement(cell, namespace+'v')
    cached.text = str(value)
    files['xl/worksheets/sheet1.xml'] = ET.tostring(tree, encoding='utf-8')
    with ZipFile(path, 'w') as archive:
        for name, content in files.items():
            archive.writestr(name, content)


class HplSession(FakeSession):
    def __init__(self, **options):
        self.legacy = options.pop('legacy', False)
        super().__init__(visible=options.pop('visible', 3), capacity=options.pop('capacity', 24), **options)
        self.radio = Control(ZPL1_KEY_COMBINATION if self.legacy else ZPL3_HPL_KEY_COMBINATION, 'GuiRadioButton')
        self.wrong_radio = Control(ZPL3_HPL_KEY_COMBINATION if self.legacy else ZPL1_KEY_COMBINATION, 'GuiRadioButton')
        self.key_popup = Control(kind='GuiModalWindow', children=[self.wrong_radio, self.radio])
        self.after_validation = None

    def enter(self, key):
        if key != 0 or self.state != 'entries':
            return super().enter(key)
        self.dirty = False
        self.message = SapMessage('E', 'Invalid HPL key') if self.validation_error else SapMessage('', '')
        if not self.validation_error:
            ids = ZPL1_VALUE_IDS if self.legacy else ZPL3_HPL_VALUE_IDS
            keys = ZPL1_KEYS if self.legacy else ZPL3_HPL_KEYS
            names = [ids[name].split('[')[0] for name in keys]
            rows = {row for name, row in self.values if name == names[0]}
            ordered = sorted(rows, key=lambda row: tuple(self.values[name, row] for name in names))
            positions = {old: new for new, old in enumerate(ordered)}
            self.values = {(name, positions[row]): value for (name, row), value in self.values.items()}
            for row in range(len(ordered)):
                for name in ('ctxtKOMG-ZZHPLWIDTHF', 'ctxtKOMG-ZZHPLLENGTHF'):
                    self.values[name, row] = f'{float(self.values[name, row]):.3f}'
        if self.after_validation:
            self.after_validation(self)

    def findById(self, path, required=True):
        if (self.legacy and path in {CUSTOMER_ID, REFERENCE_ID}) or '/ctxtKOMG-MATNR[' in path:
            raise AssertionError('This HPL key combination does not use this field')
        return super().findById(path, required)


class Zpl3Tests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def read(self, path, limit=None):
        return load_pricing(path, limit=limit, format_name='zpl3')

    def test_template_positions_reader_and_leading_zero(self):
        path = source(self.root)
        book = load_workbook(path)
        sheet = book['adjust HPL']
        self.assertEqual((sheet['F3'].value, sheet['H3'].value, sheet['Q3'].value, sheet['X3'].value),
                         ('Prd.type', 'HPL plate', 'amount', 'valid to'))
        self.assertEqual(sheet.freeze_panes, 'F4')
        self.assertEqual(sheet['G1'].value,'00301955')
        self.assertIn('คำแนะนำ', book.sheetnames)
        self.assertEqual(sheet['F3'].fill.fgColor.rgb, '00D9D9D9')
        self.assertEqual(sheet['Q3'].fill.fgColor.rgb, '00C6E0B4')
        book.close()
        item = self.read(path)[0]
        self.assertEqual((item.row_number, item.customer, item.reference, item.hpl_plate), (4, '00301955', '000REF', '09'))
        self.assertEqual((item.amount, item.currency, item.per, item.uom), ('585', 'THB', '1', 'PC'))

    def test_empty_template_has_no_input_rows(self):
        path = self.root/'blank.xlsx'
        path.write_bytes(build_template('zpl3'))
        self.assertEqual(self.read(path), [])

    def test_defaults_zero_amount_excel_dates_and_nbsp(self):
        path = source(self.root)
        edit(path, {'F4': ' HPL\xa0', 'L4': ' H001\xa0', 'Q4': 0, 'R4': None,
                    'S4': None, 'T4': None, 'U4': None, 'W4': date(2026,7,21), 'X4': date(2026,12,31)})
        item = self.read(path)[0]
        self.assertEqual((item.product_type, item.hpl_color_group, item.amount), ('HPL', 'H001', '0'))
        self.assertEqual((item.currency, item.per, item.uom, item.valid_from), ('THB', '1', 'PC', '21.07.2026'))

    def test_bad_input_matrix(self):
        cases = [('F4', None, 'missing'), ('H4', None, 'missing'), ('I4', None, 'missing'),
                 ('J4', 0, 'greater than'), ('J4', -1, 'finite'), ('K4', 'NaN', 'finite'),
                 ('Q4', -1, 'finite'), ('Q4', 'Infinity', 'finite'), ('Q4', True, 'invalid'),
                 ('Q4', '#N/A', 'invalid'), ('W4', 'bad-date', 'date'), ('X4', '01.01.2026', 'after'),
                 ('G4', True, 'invalid'), ('P4', '#N/A', 'invalid'), ('R4', 'USD', 'THB'),
                 ('S4', 2, 'THB'), ('S4', 0, 'positive integer'), ('T4', 'KG', 'THB'), ('U4', 'A', 'Calculation Type')]
        for cell, value, message in cases:
            with self.subTest(cell=cell, value=value):
                path = source(self.root)
                edit(path, {cell: value})
                with self.assertRaisesRegex(ValueError, message):
                    self.read(path)

    def test_formula_cache_read_and_output_reupload(self):
        path = source(self.root)
        edit(path, {'F4': '=UPPER("hpl")', 'G4': '=0', 'H4': '="09"'})
        for cell, value, kind in [('F4','HPL','str'), ('G4',0,'n'), ('H4','09','str')]:
            formula_cache(path, cell, value, kind)
        before = path.read_bytes()
        item = self.read(path)[0]
        item.upload_status, item.saved_fingerprint = 'Success', item.fingerprint()
        output = self.root/'result.xlsx'
        writer = PricingStatusWriter(path, output, format_name='zpl3')
        writer.set_item_status(item)
        writer.save()
        writer.close()
        reread = self.read(output)[0]
        self.assertTrue(reread.already_saved())
        self.assertEqual(reread.hpl_plate, '09')
        self.assertEqual(path.read_bytes(), before)
        book = load_workbook(output)
        self.assertEqual(book['adjust HPL']['F4'].data_type, 's')
        self.assertEqual(book['adjust HPL']['H4'].value, '09')
        self.assertEqual(book['adjust HPL']['Y3'].value, 'Upload Status')
        book.close()

    def test_formula_missing_cache_and_cached_errors_rejected(self):
        for coordinate in ('F4', 'G4', 'R4', 'W4'):
            with self.subTest(coordinate=coordinate):
                path = source(self.root)
                edit(path, {coordinate: '=1+1'})
                with self.assertRaisesRegex(ValueError, 'saved formula result'):
                    self.read(path)
        formula_cache(path, 'W4', '#N/A', 'e')
        with self.assertRaisesRegex(ValueError, 'invalid'):
            self.read(path)

    def test_original_user_workbook_export_reupload_without_modifying_source(self):
        original = Path('C:/Users/naphatch/Downloads/Template ล่าสุด.xlsm')
        if not original.exists():
            self.skipTest('Local user workbook is not present')
        before = hashlib.sha256(original.read_bytes()).hexdigest()
        items = self.read(original)
        self.assertEqual(len(items),60)
        self.assertEqual((items[0].hpl_plate,items[0].amount),('09','585'))
        output = self.root/'original_result.xlsx'
        writer = PricingStatusWriter(original,output,format_name='zpl3')
        for item in items:
            item.upload_status,item.saved_fingerprint='Success',item.fingerprint()
            writer.set_item_status(item)
        writer.save()
        writer.close()
        reread=self.read(output)
        self.assertEqual([i.fingerprint() for i in reread],[i.fingerprint() for i in items])
        self.assertTrue(all(i.already_saved() for i in reread))
        self.assertEqual(hashlib.sha256(original.read_bytes()).hexdigest(),before)
        with ZipFile(output) as archive:
            self.assertNotIn('xl/vbaProject.bin',archive.namelist())

    def test_ignore_helpers_and_other_sheets(self):
        path = source(self.root)
        edit(path, {'A3':'Prd.type', 'A4':'=1/0'})
        book = load_workbook(path)
        book.create_sheet('adjust MFB')['A1'] = '=1/0'
        book.active = book.sheetnames.index('adjust MFB')
        book.save(path)
        book.close()
        self.assertEqual(len(self.read(path)), 1)

    def test_header_errors_and_duplicate_output_rejected(self):
        for changes in ({'F3':'wrong'}, {'R3':'Not Currency'}, {'Z3':'Upload Status'}):
            with self.subTest(changes=changes):
                path = source(self.root)
                edit(path, changes)
                with self.assertRaises(ValueError):
                    self.read(path)

    def test_row_limit_and_blank_row(self):
        path = source(self.root, 3)
        edit(path, {'Q6':-1})
        self.assertEqual(len(self.read(path, 2)), 2)
        with self.assertRaises(ValueError):
            self.read(path)
        with self.assertRaises(ValueError):
            self.read(path, 0)
        path = source(self.root, 2)
        book = load_workbook(path)
        book['adjust HPL'].insert_rows(5)
        book.save(path)
        book.close()
        self.assertEqual([item.row_number for item in self.read(path)], [4,6])

    def test_overlap_key_changes_and_adjacent_periods(self):
        path = source(self.root, 2)
        edit(path, {'L5':'H002'})
        with self.assertRaisesRegex(ValueError, 'overlapping'):
            self.read(path)
        edit(path, {'W5':'01.01.2027', 'X5':'31.12.2027'})
        self.assertEqual(len(self.read(path)), 2)
        for field, value in [('F5','HPL2'), ('G5','1'), ('H5','10'), ('I5','B'), ('J5',5), ('K5',9), ('L5','H003'), ('P5','SP1')]:
            path = source(self.root, 2)
            edit(path, {'L5':'H002', field:value})
            self.assertEqual(len(self.read(path)), 2)

    def make_sap(self, **options):
        sap = FakeSap()
        sap.session = HplSession(**options)
        return sap

    def run_batch(self, items, sap=None, **options):
        sap = sap or self.make_sap()
        with patch('app.vk11_pricing_runner.time.sleep'):
            message = Vk11PricingRunner(sap, logging.getLogger('zpl3'), format_name=items[0].format_name).update_items(items, **options)
        return sap, message

    def test_multiple_pages_sort_and_single_save(self):
        items = self.read(source(self.root, 60))
        sap, message = self.run_batch(items, self.make_sap(visible=7, capacity=65, overlaps=60))
        self.assertEqual((sap.opens, sap.session.saves, sap.session.confirms, message.status), (1,1,60,'S'))
        self.assertTrue(sap.session.radio.Selected)
        self.assertFalse(sap.session.wrong_radio.Selected)
        self.assertEqual(sap.session.fields[CONDITION_ID].Text, 'ZPL3')
        saved = sap.session.saved_values
        self.assertEqual({saved['ctxtKOMG-ZZHPLCOLORGRP',i]:saved['txtKONP-KBETR',i] for i in range(60)},
                         {item.hpl_color_group:item.amount for item in items})
        self.assertTrue(all(saved['ctxtRV13A-KRECH',i] == 'C' for i in range(60)))

    def test_each_hpl_key_and_dates_corruption_blocks_save(self):
        names = [suffix.split('[')[0] for name,suffix in ZPL3_HPL_VALUE_IDS.items() if name in (*ZPL3_HPL_KEYS,'valid_from','valid_to')]
        items = self.read(source(self.root))
        for name in names:
            with self.subTest(name=name):
                sap = self.make_sap()
                sap.session.after_validation = lambda s, name=name: s.values.__setitem__((name,0), '99')
                with self.assertRaises(PricingRowError):
                    self.run_batch(items, sap)
                self.assertEqual(sap.session.saves, 0)

    def test_stop_before_and_during_preparation(self):
        items = self.read(source(self.root, 5))
        for initially in (True,False):
            stop, sap = Event(), self.make_sap()
            if initially:
                stop.set()
            def preparing(item,index,total):
                if index == 4:
                    stop.set()
            with self.assertRaises(PricingBatchStopped):
                self.run_batch(items,sap,stop_event=stop,on_preparing=preparing)
            self.assertEqual(sap.session.saves,0)

    def test_validation_error_no_save_and_unknown_dialog_no_confirmation(self):
        items = self.read(source(self.root))
        sap = self.make_sap(validation_error=True)
        with self.assertRaises(PricingRowError):
            self.run_batch(items,sap)
        self.assertEqual(sap.session.saves,0)
        sap = self.make_sap(unknown_popup=True)
        with self.assertRaises(PricingSaveUnconfirmedError):
            self.run_batch(items,sap)
        self.assertEqual((sap.session.saves,sap.session.confirms),(1,0))

    def test_warning_before_save_and_missing_success_after_save(self):
        items=self.read(source(self.root))
        sap=self.make_sap()
        sap.session.after_validation=lambda s: setattr(s,'message',SapMessage('W','Review this HPL key'))
        with self.assertRaises(PricingRowError):
            self.run_batch(items,sap)
        self.assertEqual(sap.session.saves,0)
        sap=self.make_sap()
        enter=sap.session.enter
        def no_confirmation(key):
            enter(key)
            if key == 11:
                sap.session.message=SapMessage('W','Not confirmed')
        sap.session.enter=no_confirmation
        with self.assertRaises(PricingSaveUnconfirmedError):
            self.run_batch(items,sap)
        self.assertEqual(sap.session.saves,1)

    def test_mixed_condition_types_and_uneditable_field_never_save(self):
        items=self.read(source(self.root,2))
        items[1].format_name='zpl1'
        sap=self.make_sap()
        with self.assertRaises(PricingRowError):
            self.run_batch(items,sap)
        self.assertEqual(sap.opens,0)
        items[1].format_name='zpl3'
        find=sap.session.findById
        def disabled(path,required=True):
            field=find(path,required)
            if '/txtKONP-KBETR[' in path:
                field.Changeable=False
            return field
        sap.session.findById=disabled
        with self.assertRaisesRegex(PricingRowError,'not editable'):
            self.run_batch(items,sap)
        self.assertEqual(sap.session.saves,0)

    def test_reupload_skips_success_retries_error_and_blocks_uncertain(self):
        path=source(self.root,4)
        items=self.read(path)
        for item,status in zip(items,('Success','Error','Review Required','Processing')):
            item.upload_status=status
            item.saved_fingerprint=item.fingerprint() if status == 'Success' else ''
        saved=self.root/'reupload.xlsx'
        writer=PricingStatusWriter(path,saved,format_name='zpl3')
        for item in items: writer.set_item_status(item)
        writer.save()
        writer.close()
        config=AppConfig(SapConfig('test','test','240','test','test'),EmailConfig('',587,'','',[],'',''),
                         RuntimeConfig(dry_run=False,screenshot_on_error=False,skip_success_rows=True))
        sap,runner=Mock(),Mock()
        runner.update_items.return_value=SapMessage('S','Saved error row only')
        with (patch('app.pricing_process.read_logon_config',return_value=config),
              patch('app.pricing_process.SapGuiClient',return_value=sap),
              patch('app.pricing_process.Vk11PricingRunner',return_value=runner)):
            result=run_pricing_process(self.root/'config.xlsx',saved,self.root,format_name='zpl3')
        pending=runner.update_items.call_args.args[0]
        self.assertEqual([i.row_number for i in pending],[5])
        self.assertEqual((result.success_count,result.error_count,result.skipped_count),(1,2,1))

    def test_missing_or_ambiguous_key_combination_never_saves(self):
        items = self.read(source(self.root))
        for controls in ([Control('Wrong','GuiRadioButton')],
                         [Control(ZPL3_HPL_KEY_COMBINATION,'GuiRadioButton'), Control(ZPL3_HPL_KEY_COMBINATION,'GuiRadioButton')]):
            sap = self.make_sap()
            sap.session.key_popup = Control(kind='GuiModalWindow',children=controls)
            with self.assertRaisesRegex(PricingRowError,'exactly one'):
                self.run_batch(items,sap)
            self.assertEqual(sap.session.saves,0)

    def test_zpl1_fingerprint_and_runner_remain_compatible(self):
        items = [replace(item,format_name='zpl1',calculation_type='') for item in self.read(source(self.root,8))]
        item = items[0]
        old_values = ['zpl1',item.processing_status,item.unit,*[getattr(item,key) for key in
                      ('customer','reference','material','amount','currency','per','uom','valid_from','valid_to')],
                      *[getattr(item,key) for key in ZPL1_KEYS]]
        self.assertEqual(item.fingerprint(),hashlib.sha256(json.dumps(old_values,ensure_ascii=False).encode()).hexdigest())
        sap,_ = self.run_batch(items,self.make_sap(legacy=True))
        self.assertEqual(sap.session.fields[CONDITION_ID].Text,'ZPL1')
        self.assertEqual(sap.session.saves,1)
        self.assertFalse(any(name == 'ctxtRV13A-KRECH' for name,row in sap.session.saved_values))

    def test_process_outcomes_and_reupload_matrix(self):
        config = AppConfig(SapConfig('test','test','240','test','test'),
                           EmailConfig('',587,'','',[],'',''),RuntimeConfig(dry_run=False,screenshot_on_error=False))
        for outcome in ('success','error','uncertain','stop'):
            with self.subTest(outcome=outcome):
                path = source(self.root,2)
                runner,sap,events = Mock(),Mock(),[]
                def action(items,**options):
                    for index,item in enumerate(items,1):
                        options['on_preparing'](item,index,len(items))
                    self.assertTrue(all(i.upload_status == 'Processing' for i in self.read(self.root/'outputs/zpl3_result.xlsx')))
                    if outcome == 'error': raise PricingRowError('Invalid HPL')
                    if outcome == 'uncertain': raise PricingSaveUnconfirmedError('No confirmation')
                    if outcome == 'stop': raise PricingBatchStopped('Stopped')
                    return SapMessage('S','Saved')
                runner.update_items.side_effect = action
                with (patch('app.pricing_process.read_logon_config',return_value=config),
                      patch('app.pricing_process.SapGuiClient',return_value=sap),
                      patch('app.pricing_process.Vk11PricingRunner',return_value=runner)):
                    result = run_pricing_process(self.root/'config.xlsx',path,self.root,format_name='zpl3',progress_callback=events.append)
                rows = self.read(result.output_path)
                expected = {'success':'Success','error':'Error','uncertain':'Review Required','stop':'Not Saved'}[outcome]
                self.assertEqual([i.upload_status for i in rows],[expected]*2)
                self.assertEqual(result.halted,outcome == 'uncertain')
                if outcome == 'success':
                    self.assertTrue(all(i.already_saved() for i in rows))
                    rows[0].hpl_plate = '10'
                    self.assertTrue(rows[0].requires_review())
                updates = [e for e in events if e['type'] == 'progress']
                self.assertTrue(all('HPL / 0 / 09 / A / 4 / 8 /' in e['material'] for e in updates))

    def test_api_validate_enqueue_template_and_reject_bad_file(self):
        queue = TaskQueue(self.root/'api',execute=Mock())
        queue.start()
        queue.pause(True)
        self.addCleanup(queue.close)
        app = create_app(self.root/'api',queue)
        config = workbook_bytes([[key,'test'] for key in ('SAP_LOGON_PATH','CONNECTION_NAME','CLIENT','USER','PASSWORD')])
        path = source(self.root,2)
        def upload(route):
            parts=[]
            for name,value,filename in [('config_file',config,'config.xlsx'),('pricing_file',path.read_bytes(),'input.xlsm'),('format_name',b'zpl3',None)]:
                disposition=f'Content-Disposition: form-data; name="{name}"'+(f'; filename="{filename}"' if filename else '')
                parts.append(f'--test\r\n{disposition}\r\n\r\n'.encode()+value+b'\r\n')
            return asyncio.run(asgi_request(app,'POST',route,b''.join(parts)+b'--test--\r\n','multipart/form-data; boundary=test'))
        status,payload=upload('/pricing/validate')
        self.assertEqual((status,json.loads(payload)['total']),(200,2))
        status,payload=upload('/api/tasks/pricing')
        self.assertEqual(status,201)
        self.assertEqual(queue.store.get(json.loads(payload)['job_id'])['format_name'],'zpl3')
        edit(path,{'Q4':-1})
        self.assertFalse(json.loads(upload('/pricing/validate')[1])['ok'])
        self.assertEqual(upload('/api/tasks/pricing')[0],422)
        status,payload=asyncio.run(asgi_request(app,'GET','/api/templates/zpl3'))
        self.assertEqual(status,200)
        book=load_workbook(BytesIO(payload))
        self.assertEqual(book.active['A3'].value,'Prd.type')
        book.close()
