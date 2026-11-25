import asyncio
import hashlib
import json
import logging
import tempfile
import unittest
from dataclasses import replace
from decimal import Decimal
from pathlib import Path
from threading import Event
from unittest.mock import Mock, patch

from openpyxl import load_workbook

from app.input_templates import build_template
from app.main import create_app
from app.models import AppConfig, EmailConfig, RuntimeConfig, SapConfig
from app.pricing_process import run_pricing_process
from app.pricing_reader import PricingStatusWriter, load_pricing
from app.task_queue import TaskQueue
from app.vk11_pricing_runner import (
    AGENT_ID, CUSTOMER_ID, REFERENCE_ID, CONDITION_ID, ZPDA_KEY_COMBINATION,
    PricingBatchStopped, PricingRowError, PricingSaveUnconfirmedError, Vk11PricingRunner,
)
from test_pricing import Cell, Control, Collection, FakeSession, FakeSap
from test_task_queue import asgi_request, workbook_bytes


def source(root, count=1):
    path = root/'source.xlsx'
    path.write_bytes(build_template('zpda'))
    book = load_workbook(path); sheet = book['ZPDA']
    sheet['B4'], sheet['B5'] = '00102860', '00020000'
    for i in range(count):
        for col, value in enumerate([f'MAT{count-i:04}', 5+i, '01.01.2025', '31.01.2025'], 1):
            sheet.cell(i+11, col, value)
    book.save(path); book.close()
    return path


def edit(path, changes):
    book = load_workbook(path)
    for name, value in changes.items(): book['ZPDA'][name] = value
    book.save(path); book.close()


class ReadOnlyCell(Cell):
    Changeable = False


class Session(FakeSession):
    def __init__(self, **options):
        super().__init__(**options)
        self.fields[AGENT_ID] = Control()
        self.radio.Text = ZPDA_KEY_COMBINATION
        self.wrong_radio = Control('Customer/Agent/Material', 'GuiRadioButton')
        self.key_popup.Children = Collection([self.wrong_radio, self.radio])
        self.after_enter = None

    def enter(self, key):
        super().enter(key)
        if key == 0 and self.state == 'entries' and self.message.status != 'E':
            for row in {r for name, r in self.values if name == 'ctxtKOMG-MATNR'}:
                text = self.values['txtKONP-KBETR', row].strip()
                if text.endswith('-'): text = '-'+text[:-1]
                self.values['txtKONP-KBETR', row] = f'{abs(Decimal(text)):.3f}-'
                self.values['ctxtKONP-KONWA', row] = '%'
                self.values['ctxtRV13A-KRECH', row] = 'A'
            if self.after_enter: self.after_enter(self)

    def findById(self, path, required=True):
        if path in {REFERENCE_ID, AGENT_ID} or 'KPEIN[' in path or 'KMEIN[' in path:
            raise AssertionError('ZPDA Customer/Material does not use Agent/Reference or price basis inputs')
        field = super().findById(path, required)
        if ('KONWA[' in path or 'KRECH[' in path) and isinstance(field, Cell):
            return ReadOnlyCell(field.session, field.key)
        return field


class ZpdaTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(); self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
    def read(self, path, limit=None): return load_pricing(path, limit, format_name='zpda')
    def sap(self, **options):
        sap = FakeSap(); sap.session = Session(**options); return sap
    def batch(self, items, sap=None, **options):
        sap = sap or self.sap()
        with patch('app.vk11_pricing_runner.time.sleep'):
            result = Vk11PricingRunner(sap, logging.getLogger('zpda'), format_name='zpda').update_items(items, **options)
        return sap, result

    def test_template_and_headers(self):
        path = source(self.root); item = self.read(path)[0]
        self.assertEqual((item.customer, item.agent, item.reference), ('00102860', '', ''))
        self.assertEqual((item.unit, item.calculation_type, item.currency), ('%', 'A', ''))
        book = load_workbook(path); sheet = book['ZPDA']
        self.assertEqual((sheet['B3'].value, sheet.freeze_panes), ('ZPDA', 'A11'))
        self.assertIsNone(sheet['A5'].value)
        self.assertEqual([c.value for c in sheet[10]][:4], ['Material', 'Amount', 'Valid From', 'Valid To'])
        self.assertEqual(sheet['A10'].font.sz, sheet['A11'].font.sz)
        book.close()

    def test_invalid_input_matrix(self):
        cases = [('B2','/nME12'), ('B3','ZPDI'), ('A4','Customer'), ('B4',None),
                 ('B4','=1+1'), ('B4',True), ('B4','#N/A'), ('A10','wrong'), ('A11',None),
                 ('B11',None), ('B11',-1), ('B11','NaN'), ('B11',True), ('A11','=1+1'),
                 ('C11','bad-date'), ('D11','01.01.2020')]
        for coord, value in cases:
            with self.subTest(coord=coord, value=value):
                path = source(self.root); edit(path, {coord:value})
                with self.assertRaises(ValueError): self.read(path)

    def test_numeric_padding_and_blank_rows_limit(self):
        path = source(self.root,3); book = load_workbook(path); sheet=book['ZPDA']
        sheet['B4']=20000; sheet['B4'].number_format='00000000'
        sheet.insert_rows(12); book.save(path); book.close()
        items = self.read(path,2)
        self.assertEqual((items[0].customer, [i.row_number for i in items]), ('00020000',[11,13]))
        with self.assertRaises(ValueError): self.read(path,0)

    def test_overlapping_duplicate_material_rejected(self):
        path=source(self.root,2); edit(path,{'A12':'MAT0002'})
        with self.assertRaisesRegex(ValueError,'overlapping'): self.read(path)
        edit(path,{'A11':'000123','A12':'123'})
        with self.assertRaisesRegex(ValueError,'overlapping'): self.read(path)

    def test_source_workbook_roundtrip_no_changes(self):
        path=Path('C:/Users/naphatch/Downloads/VBA Price List 6 1.xlsm')
        if not path.exists(): self.skipTest('Source workbook unavailable')
        before=hashlib.sha256(path.read_bytes()).hexdigest(); items=self.read(path)
        self.assertEqual(len(items),8)
        self.assertEqual((items[0].customer,items[0].agent,items[0].amount),('102860','','5'))
        output=self.root/'result.xlsx'; writer=PricingStatusWriter(path,output,format_name='zpda')
        for item in items:
            item.upload_status,item.saved_fingerprint='Success',item.fingerprint(); writer.set_item_status(item)
        writer.save();writer.close()
        self.assertTrue(all(i.already_saved() for i in self.read(output)))
        self.assertEqual(hashlib.sha256(path.read_bytes()).hexdigest(),before)

    def test_same_material_separate_periods_rejected(self):
        path=source(self.root,2)
        edit(path,{'A12':'MAT0002','C12':'01.02.2025','D12':'28.02.2025'})
        with self.assertRaisesRegex(ValueError,'same ZPDA key.*separate tasks'):self.read(path)

    def test_zero_and_fractional_discount_and_unit_variant(self):
        path=source(self.root,2);edit(path,{'B11':0,'B12':2.125})
        items=self.read(path);sap=self.sap();find=sap.session.findById
        def variant(path,required=True):
            if '/ctxtKONP-KONWA[' in path:return None
            if '/txtKONP-KONWA[' in path:return find(path.replace('txtKONP','ctxtKONP'),required)
            return find(path,required)
        sap.session.findById=variant
        self.batch(items,sap)
        self.assertEqual(sap.session.saves,1)
        sap=self.sap();find=sap.session.findById
        sap.session.findById=lambda path,required=True:None if 'KONWA[' in path else find(path,required)
        with self.assertRaises(PricingRowError):self.batch(items,sap)
        self.assertEqual(sap.session.saves,0)

    def test_customer_fingerprint_and_retry_states(self):
        item=self.read(source(self.root))[0]
        old_values=[item.format_name,item.processing_status,item.unit,
                    *(getattr(item,name) for name in ('customer','reference','material','amount','currency','per','uom','valid_from','valid_to')),
                    '00020000',item.calculation_type]
        item.upload_status='Success'
        item.saved_fingerprint=hashlib.sha256(json.dumps(old_values,ensure_ascii=False).encode('utf-8')).hexdigest()
        self.assertTrue(item.requires_review())
        item.upload_status,item.saved_fingerprint='Success',item.fingerprint()
        self.assertTrue(item.already_saved())
        item.customer='30000'; self.assertTrue(item.requires_review())
        item.upload_status='Error';self.assertFalse(item.requires_review())
        item.upload_status='Processing';self.assertTrue(item.requires_review())

    def test_sixty_rows_sorted_paging_one_save(self):
        items=self.read(source(self.root,60));sap,result=self.batch(items,self.sap(visible=4,capacity=64,sort_on_enter=True))
        self.assertEqual((sap.opens,sap.session.saves,result.status),(1,1,'S'))
        self.assertEqual(sap.session.fields[AGENT_ID].Text,'')
        self.assertEqual(sap.session.fields[CUSTOMER_ID].Text,'00102860')
        self.assertEqual(sap.session.fields[CONDITION_ID].Text,'ZPDA')
        self.assertTrue(sap.session.radio.Selected);self.assertFalse(sap.session.wrong_radio.Selected)
        values=sap.session.saved_values
        self.assertEqual({values['ctxtKOMG-MATNR',r]:values['txtKONP-KBETR',r] for r in range(60)},
                         {i.material:f'{Decimal(i.amount):.3f}-' for i in items})

    def test_missing_material_deleted_without_restart(self):
        items=self.read(source(self.root,8));sap=self.sap(visible=3,capacity=10,sort_on_enter=True,missing_materials={items[1].material,items[5].material})
        errors=[];self.batch(items,sap,on_row_error=lambda i,m:errors.append(i.row_number))
        self.assertEqual((sap.opens,sap.session.saves),(1,1))
        self.assertEqual(set(errors),{items[1].row_number,items[5].row_number})
        self.assertEqual(len([1 for name,row in sap.session.saved_values if name=='ctxtKOMG-MATNR']),6)

    def test_all_materials_missing_no_save(self):
        items=self.read(source(self.root,2));sap=self.sap(missing_materials={i.material for i in items})
        errors=[];_,result=self.batch(items,sap,on_row_error=lambda i,m:errors.append(i.row_number))
        self.assertIsNone(result);self.assertEqual((len(errors),sap.session.saves),(2,0))

    def test_readback_corruption_blocks_save(self):
        items=self.read(source(self.root))
        for field,value in [('txtKONP-KBETR','5.000'),('txtKONP-KBETR','6.000-'),('txtKONP-KBETR','NaN'),
                            ('txtKONP-KBETR','bad'),('ctxtKONP-KONWA','THB'),('ctxtRV13A-KRECH','C'),
                            ('ctxtKOMG-MATNR','OTHER'),('ctxtRV13A-DATAB','02.01.2025')]:
            with self.subTest(field=field,value=value):
                sap=self.sap();sap.session.after_enter=lambda s:s.values.__setitem__((field,0),value)
                with self.assertRaises(PricingRowError):self.batch(items,sap)
                self.assertEqual(sap.session.saves,0)

    def test_headers_and_length_guard(self):
        items=self.read(source(self.root,2))
        with self.assertRaises(PricingRowError):self.batch([items[0],replace(items[1],customer='OTHER')])
        sap=self.sap();sap.session.fields[CUSTOMER_ID].MaxLength=3
        with self.assertRaisesRegex(PricingRowError,'length'):self.batch(items,sap)
        self.assertEqual(sap.session.saves,0)
        sap=self.sap();sap.session.after_enter=lambda s:setattr(s.fields[CUSTOMER_ID],'Text','OTHER')
        with self.assertRaises(PricingRowError):self.batch(items,sap)
        self.assertEqual(sap.session.saves,0)

    def test_stop_validation_overlap_and_unknown_dialog(self):
        items=self.read(source(self.root,8));sap=self.sap();stop=Event()
        with self.assertRaises(PricingBatchStopped):self.batch(items,sap,stop_event=stop,on_preparing=lambda *args:stop.set())
        self.assertEqual(sap.session.saves,0)
        sap=self.sap(validation_error=True)
        with self.assertRaises(PricingRowError):self.batch(items,sap)
        self.assertEqual(sap.session.saves,0)
        sap=self.sap(overlaps=8);self.batch(items,sap)
        self.assertEqual((sap.session.saves,sap.session.confirms),(1,8))
        sap=self.sap(unknown_popup=True)
        with self.assertRaises(PricingSaveUnconfirmedError):self.batch(items,sap)
        self.assertEqual((sap.session.saves,sap.session.confirms),(1,0))

    def test_process_persists_material_error_and_success(self):
        path=source(self.root,3);items=self.read(path);sap=self.sap(missing_materials={items[1].material})
        sap.connect=Mock();sap.close=Mock();events=[]
        config=AppConfig(SapConfig('test','test','240','test','test'),EmailConfig('',587,'','',[],'',''),RuntimeConfig(dry_run=False,screenshot_on_error=False))
        with patch('app.pricing_process.read_logon_config',return_value=config),patch('app.pricing_process.SapGuiClient',return_value=sap),patch('app.vk11_pricing_runner.time.sleep'):
            result=run_pricing_process(self.root/'config.xlsx',path,self.root,format_name='zpda',progress_callback=events.append)
        self.assertEqual((result.success_count,result.error_count,result.output_path.name),(2,1,'zpda_result.xlsx'))
        results=self.read(result.output_path)
        self.assertEqual([i.upload_status for i in results],['Success','Error','Success'])
        self.assertTrue(results[0].already_saved())
        self.assertTrue(any(e.get('material')==items[1].material and e.get('status','').startswith('Error') for e in events))

    def test_api_validation_queue_template_and_dropdown(self):
        queue=TaskQueue(self.root/'api',execute=Mock());queue.start();queue.pause(True);self.addCleanup(queue.close)
        app=create_app(self.root/'api',queue);path=source(self.root,2)
        def body():
            parts=[];config=workbook_bytes([[k,'test'] for k in ('SAP_LOGON_PATH','CONNECTION_NAME','CLIENT','USER','PASSWORD')])
            for name,value,filename in [('config_file',config,'config.xlsx'),('pricing_file',path.read_bytes(),'source.xlsm'),('format_name',b'zpda',None)]:
                disposition=f'Content-Disposition: form-data; name="{name}"'+(f'; filename="{filename}"' if filename else '')
                parts.append(f'--test\r\n{disposition}\r\n\r\n'.encode()+value+b'\r\n')
            return b''.join(parts)+b'--test--\r\n'
        mime='multipart/form-data; boundary=test'
        status,payload=asyncio.run(asgi_request(app,'POST','/pricing/validate',body(),mime))
        self.assertEqual((status,json.loads(payload)['total']),(200,2))
        status,payload=asyncio.run(asgi_request(app,'POST','/api/tasks/pricing',body(),mime));self.assertEqual(status,201)
        self.assertEqual(queue.store.get(json.loads(payload)['job_id'])['format_name'],'zpda')
        status,payload=asyncio.run(asgi_request(app,'GET','/api/templates/zpda'));self.assertEqual(status,200);self.assertTrue(payload.startswith(b'PK'))
        status,payload=asyncio.run(asgi_request(app,'GET','/'));self.assertEqual(status,200);self.assertIn(b'data-combination="Customer/Material"',payload)
        edit(path,{'B4':None})
        self.assertEqual(asyncio.run(asgi_request(app,'POST','/api/tasks/pricing',body(),mime))[0],422)
