import asyncio
import hashlib
import json
import logging
import tempfile
import unittest
from dataclasses import replace
from datetime import date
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
    CONDITION_ID, CUSTOMER_ID, REFERENCE_ID, AGENT_ID,
    PricingBatchStopped, PricingRowError, PricingSaveUnconfirmedError, Vk11PricingRunner,
)
from test_pricing import Cell, Collection, Control, FakeSession, FakeSap
from test_task_queue import asgi_request, workbook_bytes

FORMAT = 'zpl3_material'


def source(root, count=1):
    path=root/'material.xlsx';path.write_bytes(build_template(FORMAT))
    book=load_workbook(path);sheet=book['ZPL3-material']
    for i in range(count):
        for col,value in enumerate([f'MAT{count-i:04}',499+i,None,None,None,'01.01.2026','31.12.9999'],1):
            sheet.cell(i+2,col,value)
    book.save(path);book.close();return path


def edit(path, changes):
    book=load_workbook(path)
    for name,value in changes.items():book['ZPL3-material'][name]=value
    book.save(path);book.close()


class Session(FakeSession):
    def __init__(self, **options):
        super().__init__(**options)
        self.radio.Text='Material'
        self.wrong_radio=Control('Customer/Material','GuiRadioButton')
        self.key_popup.Children=Collection([self.wrong_radio,self.radio])
        self.after_enter=None

    def enter(self,key):
        super().enter(key)
        if key==0 and self.state=='entries' and self.message.status!='E':
            for row in {r for name,r in self.values if name=='ctxtKOMG-MATNR'}:
                self.values['ctxtRV13A-KRECH',row]='C'
            if self.after_enter:self.after_enter(self)

    def findById(self,path,required=True):
        if path in {CUSTOMER_ID,REFERENCE_ID,AGENT_ID}:
            raise AssertionError('Material combination has no Customer/Reference/Agent')
        if 'KRECH[' in path:
            assert '/ctxtRV13A-KRECH[8,' in path
        return super().findById(path,required)


class MaterialTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory();self.addCleanup(self.temp.cleanup);self.root=Path(self.temp.name)
    def read(self,path,limit=None):return load_pricing(path,limit,format_name=FORMAT)
    def sap(self,**options):
        sap=FakeSap();sap.session=Session(**options);return sap
    def batch(self,items,sap=None,**options):
        sap=sap or self.sap()
        with patch('app.vk11_pricing_runner.time.sleep'):
            result=Vk11PricingRunner(sap,logging.getLogger('material'),format_name=FORMAT).update_items(items,**options)
        return sap,result

    def test_template_defaults_and_no_customer(self):
        path=source(self.root);item=self.read(path)[0]
        self.assertEqual((item.customer,item.reference,item.currency,item.per,item.uom,item.row_number),('','','THB','1','PC',2))
        book=load_workbook(path);sheet=book['ZPL3-material']
        self.assertEqual((sheet['A1'].value,sheet['B1'].value,sheet.freeze_panes),('Material','Amount','A2'))
        self.assertEqual(sheet['A1'].font.sz,sheet['A2'].font.sz)
        self.assertIn('คำแนะนำ',book.sheetnames);book.close()

    def test_invalid_input_matrix(self):
        cases=[('A1','wrong'),('A2',None),('B2',None),('B2',-1),('B2','NaN'),('B2','Infinity'),
               ('B2',True),('B2','=1+1'),('A2','#N/A'),('C2','USD'),('D2',0),('D2',2),
               ('D2',1.5),('E2','KG'),('F2','bad'),('G2','01.01.2020')]
        for coord,value in cases:
            with self.subTest(coord=coord,value=value):
                path=source(self.root);edit(path,{coord:value})
                with self.assertRaises(ValueError):self.read(path)

    def test_original_header_layout_alias_and_ignored_status(self):
        path=source(self.root);book=load_workbook(path);book.remove(book['ZPL3-material'])
        sheet=book.create_sheet('ZPL3-material (2)')
        sheet.append([None,'Material','Status','Description','proc.stat','amount','unit','per','UoM','calculate','scale','valid from','valid to'])
        sheet.append([1,'000123','Success','description',None,499,'THB',None,None,None,None,'01.01.2026','31.12.9999'])
        book.save(path);book.close();item=self.read(path)[0]
        self.assertEqual((item.material,item.amount,item.upload_status,item.per),('000123','499','','1'))

    def test_sheet_ambiguity_and_duplicate_headers(self):
        for title in ('Unrelated','ZPL3-material (2)'):
            path=source(self.root);book=load_workbook(path)
            if title=='Unrelated':book['ZPL3-material'].title=title
            else:book.copy_worksheet(book['ZPL3-material']).title=title
            book.save(path);book.close()
            with self.assertRaisesRegex(ValueError,'exactly one'):self.read(path)
        path=source(self.root);edit(path,{'K1':'Material'})
        with self.assertRaisesRegex(ValueError,'Duplicate'):self.read(path)

    def test_unsupported_fields_and_calculation(self):
        for name,value in [('proc.stat','1'),('scale',1),('calculate','A')]:
            path=source(self.root);edit(path,{'K1':name,'K2':value})
            with self.assertRaises(ValueError):self.read(path)
        path=source(self.root);edit(path,{'K1':'calculate','K2':'C'})
        self.assertEqual(len(self.read(path)),1)

    def test_zero_excel_dates_blank_rows_and_limit(self):
        path=source(self.root,3);edit(path,{'B2':0,'F2':date(2026,1,1),'B4':-1})
        self.assertEqual((len(self.read(path,2)),self.read(path,2)[0].amount),(2,'0'))
        with self.assertRaises(ValueError):self.read(path)
        with self.assertRaises(ValueError):self.read(path,0)
        path=source(self.root,2);book=load_workbook(path);book['ZPL3-material'].insert_rows(3);book.save(path);book.close()
        self.assertEqual([i.row_number for i in self.read(path)],[2,4])

    def test_duplicate_material_overlapping_and_separate_periods(self):
        path=source(self.root,2);edit(path,{'A3':'MAT0002'})
        with self.assertRaisesRegex(ValueError,'overlapping'):self.read(path)
        edit(path,{'G2':'31.12.2026','F3':'01.01.2027','G3':'31.12.2027'})
        with self.assertRaisesRegex(ValueError,'separate tasks'):self.read(path)

    def test_encrypted_or_legacy_ole_rejected(self):
        path=self.root/'protected.xlsx';path.write_bytes(bytes.fromhex('d0cf11e0a1b11ae1'))
        with self.assertRaisesRegex(ValueError,'OLE'):self.read(path)

    def test_hundred_unsorted_rows_one_save(self):
        items=self.read(source(self.root,100));sap,result=self.batch(items,self.sap(visible=4,capacity=104,sort_on_enter=True))
        self.assertEqual((sap.opens,sap.session.saves,result.status),(1,1,'S'))
        self.assertEqual(sap.session.fields[CONDITION_ID].Text,'ZPL3')
        self.assertTrue(sap.session.radio.Selected);self.assertFalse(sap.session.wrong_radio.Selected)
        saved=sap.session.saved_values
        self.assertEqual({saved['ctxtKOMG-MATNR',r]:saved['txtKONP-KBETR',r] for r in range(100)},
                         {i.material:i.amount for i in items})

    def test_missing_material_in_place_and_all_missing(self):
        items=self.read(source(self.root,8));sap=self.sap(visible=3,capacity=10,sort_on_enter=True,missing_materials={items[1].material,items[5].material})
        errors=[];self.batch(items,sap,on_row_error=lambda i,m:errors.append(i.row_number))
        self.assertEqual((sap.opens,sap.session.saves,len(errors)),(1,1,2))
        sap=self.sap(visible=3,capacity=10,missing_materials={i.material for i in items})
        _,result=self.batch(items,sap,on_row_error=lambda *args:None)
        self.assertIsNone(result);self.assertEqual(sap.session.saves,0)

    def test_readback_price_and_keys_block_save(self):
        items=self.read(source(self.root))
        cases=[('txtKONP-KBETR','500'),('txtKONP-KBETR','499-'),('txtKONP-KBETR','NaN'),
               ('txtKONP-KBETR','bad'),('ctxtKONP-KONWA','USD'),('txtKONP-KPEIN','2'),
               ('ctxtKONP-KMEIN','KG'),('ctxtRV13A-KRECH','A'),('ctxtKOMG-MATNR','OTHER'),
               ('ctxtRV13A-DATBI','31.12.2026')]
        for name,value in cases:
            with self.subTest(name=name,value=value):
                sap=self.sap();sap.session.after_enter=lambda s:s.values.__setitem__((name,0),value)
                with self.assertRaises(PricingRowError):self.batch(items,sap)
                self.assertEqual(sap.session.saves,0)

    def test_stop_validation_and_save_dialogs(self):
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

    def test_roundtrip_success_and_changed_input_review(self):
        path=source(self.root);before=hashlib.sha256(path.read_bytes()).hexdigest();item=self.read(path)[0]
        item.upload_status,item.saved_fingerprint='Success',item.fingerprint()
        output=self.root/'result.xlsx';writer=PricingStatusWriter(path,output,format_name=FORMAT)
        writer.set_item_status(item);writer.save();writer.close()
        reread=self.read(output)[0];self.assertTrue(reread.already_saved())
        reread.amount='600';self.assertTrue(reread.requires_review())
        self.assertEqual(hashlib.sha256(path.read_bytes()).hexdigest(),before)

    def test_process_persists_individual_error_and_success(self):
        path=source(self.root,3);items=self.read(path);sap=self.sap(missing_materials={items[1].material})
        sap.connect=Mock();sap.close=Mock()
        config=AppConfig(SapConfig('test','test','240','test','test'),EmailConfig('',587,'','',[],'',''),RuntimeConfig(dry_run=False,screenshot_on_error=False))
        with patch('app.pricing_process.read_logon_config',return_value=config),patch('app.pricing_process.SapGuiClient',return_value=sap),patch('app.vk11_pricing_runner.time.sleep'):
            result=run_pricing_process(self.root/'config.xlsx',path,self.root,format_name=FORMAT)
        self.assertEqual((result.success_count,result.error_count,result.output_path.name),(2,1,'zpl3_material_result.xlsx'))
        self.assertEqual([i.upload_status for i in self.read(result.output_path)],['Success','Error','Success'])

    def test_api_validate_queue_template_dropdown(self):
        queue=TaskQueue(self.root/'api',execute=Mock());queue.start();queue.pause(True);self.addCleanup(queue.close)
        app=create_app(self.root/'api',queue);path=source(self.root,2)
        def body():
            parts=[];config=workbook_bytes([[k,'test'] for k in ('SAP_LOGON_PATH','CONNECTION_NAME','CLIENT','USER','PASSWORD')])
            for name,value,filename in [('config_file',config,'config.xlsx'),('pricing_file',path.read_bytes(),'source.xlsx'),('format_name',FORMAT.encode(),None)]:
                disposition=f'Content-Disposition: form-data; name="{name}"'+(f'; filename="{filename}"' if filename else '')
                parts.append(f'--test\r\n{disposition}\r\n\r\n'.encode()+value+b'\r\n')
            return b''.join(parts)+b'--test--\r\n'
        mime='multipart/form-data; boundary=test'
        status,payload=asyncio.run(asgi_request(app,'POST','/pricing/validate',body(),mime))
        self.assertEqual((status,json.loads(payload)['total']),(200,2))
        status,payload=asyncio.run(asgi_request(app,'POST','/api/tasks/pricing',body(),mime));self.assertEqual(status,201)
        self.assertEqual(queue.store.get(json.loads(payload)['job_id'])['format_name'],FORMAT)
        status,payload=asyncio.run(asgi_request(app,'GET','/api/templates/'+FORMAT));self.assertEqual(status,200);self.assertTrue(payload.startswith(b'PK'))
        self.assertIn(b'ZPL3',asyncio.run(asgi_request(app,'GET','/'))[1])
        edit(path,{'A2':None});self.assertEqual(asyncio.run(asgi_request(app,'POST','/api/tasks/pricing',body(),mime))[0],422)

    def test_existing_compact_hpl_and_mfb_templates_roundtrip(self):
        # The new Material format must not alter either previously redesigned template.
        for format_name,sheet_name in [('zpl3','adjust HPL'),('zpl3_mfb','adjust MFB')]:
            with self.subTest(format_name=format_name):
                path=self.root/(format_name+'.xlsx');path.write_bytes(build_template(format_name))
                book=load_workbook(path);sheet=book[sheet_name]
                self.assertEqual((sheet['A3'].value,sheet.freeze_panes),('Prd.type','A4'))
                values={'Prd.type':'HPL' if format_name=='zpl3' else 'MFMDF','HPL plate':'09','Prd.cat':'M',
                        'emission':'A','thickness':'A' if format_name=='zpl3' else 'P08','width':4,'length':8,
                        'color group':'H001' if format_name=='zpl3' else '1002','amount':499,'valid from':'01.01.2026','valid to':'31.12.2026'}
                for cell in sheet[3]:
                    if cell.value in values:sheet.cell(4,cell.column,values[cell.value])
                if format_name=='zpl3_mfb':sheet['B1'],sheet['B2']='00301955','000REF'
                else:self.assertNotIn('HPL PF Grade',[c.value for c in sheet[3]])
                book.save(path);book.close()
                item=load_pricing(path,format_name=format_name)[0]
                self.assertEqual(item.amount,'499')
                item.upload_status,item.saved_fingerprint='Success',item.fingerprint()
                output=self.root/(format_name+'_result.xlsx');writer=PricingStatusWriter(path,output,format_name=format_name)
                writer.set_item_status(item);writer.save();writer.close()
                self.assertTrue(load_pricing(output,format_name=format_name)[0].already_saved())
