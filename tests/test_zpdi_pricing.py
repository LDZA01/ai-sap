import asyncio
import hashlib
import json
import logging
import tempfile
import unittest
from decimal import Decimal
from pathlib import Path
from threading import Event
from unittest.mock import Mock,patch

from openpyxl import load_workbook

from app.input_templates import build_template
from app.main import create_app
from app.models import AppConfig,EmailConfig,RuntimeConfig,SapConfig
from app.pricing_process import run_pricing_process
from app.pricing_reader import ZPDI_KEYS,PRICING_HEADERS,PricingStatusWriter,load_pricing
from app.task_queue import TaskQueue
from app.vk11_pricing_runner import (
    CONDITION_ID,CUSTOMER_ID,REFERENCE_ID,ZPDI_KEY_COMBINATION,ZPDI_VALUE_IDS,
    PricingRowError,PricingBatchStopped,PricingSaveUnconfirmedError,Vk11PricingRunner,
)
from test_pricing import Cell,FakeSap
from test_task_queue import asgi_request,workbook_bytes
from test_zpl3_mfb import MfbSession


def source(root,count=1):
    path=root/'source.xlsx';path.write_bytes(build_template('zpdi'))
    book=load_workbook(path);sheet=book['ZPDI']
    for index in range(count):
        for column,value in enumerate(['33','PO','MFMDF','N','A',f'{2000+count-index:04}',15+index,'01.01.2025','31.12.2025'],1):
            sheet.cell(index+11,column,value)
    book.save(path);book.close();return path


def edit(path,changes):
    book=load_workbook(path)
    for coordinate,value in changes.items():book['ZPDI'][coordinate]=value
    book.save(path);book.close()


class ReadOnlyCell(Cell):
    Changeable=False


class Session(MfbSession):
    def __init__(self,**options):
        super().__init__(key_fields=ZPDI_KEYS,value_ids=ZPDI_VALUE_IDS,combination=ZPDI_KEY_COMBINATION,**options)
        self.after_discount=None
    def enter(self,key):
        super().enter(key)
        if key==0 and self.state=='entries' and not self.validation_error:
            for row in {row for name,row in self.values if name=='ctxtKOMG-KONDA'}:
                text=self.values['txtKONP-KBETR',row].strip()
                if text.endswith('-'):text='-'+text[:-1]
                amount=abs(Decimal(text))
                self.values['txtKONP-KBETR',row]=f'{amount:.3f}-'
                self.values['ctxtKONP-KONWA',row]='%'
                self.values['ctxtRV13A-KRECH',row]='A'
            if self.after_discount:self.after_discount(self)
    def findById(self,path,required=True):
        if path in {CUSTOMER_ID,REFERENCE_ID} or 'KPEIN[' in path or 'KMEIN[' in path:
            raise AssertionError('ZPDI does not use Customer/Reference or price basis inputs')
        field=super().findById(path,required)
        if ('KONWA[' in path or 'KRECH[' in path) and isinstance(field,Cell):
            return ReadOnlyCell(field.session,field.key)
        return field


class ZpdiTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory();self.addCleanup(self.temp.cleanup);self.root=Path(self.temp.name)
    def read(self,path,limit=None):return load_pricing(path,limit=limit,format_name='zpdi')
    def sap(self,**options):
        sap=FakeSap();sap.session=Session(**options);return sap
    def batch(self,items,sap=None,**options):
        sap=sap or self.sap()
        with patch('app.vk11_pricing_runner.time.sleep'):
            message=Vk11PricingRunner(sap,logging.getLogger('zpdi'),format_name='zpdi').update_items(items,**options)
        return sap,message

    def test_template_source_metadata_and_leading_zero_codes(self):
        path=source(self.root);edit(path,{'A11':'03','B11':'01','F11':'002001'})
        item=self.read(path)[0]
        self.assertEqual((item.price_group,item.customer_group,item.color_group),('03','01','002001'))
        self.assertEqual((item.unit,item.calculation_type,item.currency,item.per,item.uom),('%','A','','',''))
        book=load_workbook(path);sheet=book['ZPDI']
        self.assertEqual([c.value for c in sheet[10]][:9],list(PRICING_HEADERS['zpdi']))
        self.assertEqual((sheet['B2'].value,sheet['B3'].value,sheet.freeze_panes),('/nVK11','ZPDI','A11'))
        book.close()

    def test_invalid_input_matrix(self):
        cases=[('B2','/nME12','Tcode'),('B3','ZPL1','Condition Type'),('A10','wrong','headers'),
               ('A11',None,'missing'),('B11',None,'missing'),('C11',None,'missing'),('D11',None,'missing'),
               ('E11',None,'missing'),('F11',None,'missing'),('G11',None,'missing'),('G11',-1,'finite'),
               ('G11','NaN','finite'),('G11',True,'invalid'),('G11','=1+1','invalid'),('F11','#N/A','invalid'),
               ('H11','bad-date','date'),('I11','01.01.2020','after')]
        for coordinate,value,message in cases:
            with self.subTest(coordinate=coordinate,value=value):
                path=source(self.root);edit(path,{coordinate:value})
                with self.assertRaisesRegex(ValueError,message):self.read(path)

    def test_zero_discount_blank_rows_and_limit(self):
        path=source(self.root,3);edit(path,{'G11':0,'G13':-1})
        items=self.read(path,2);self.assertEqual(items[0].amount,'0')
        sap,_=self.batch(items);self.assertEqual(sap.session.saves,1)
        with self.assertRaises(ValueError):self.read(path)
        with self.assertRaises(ValueError):self.read(path,0)
        path=source(self.root,2)
        book=load_workbook(path);book['ZPDI'].insert_rows(12);book.save(path);book.close()
        self.assertEqual([i.row_number for i in self.read(path)],[11,13])

    def test_overlap_checks_all_six_key_fields(self):
        path=source(self.root,2);edit(path,{'F12':'2002'})
        with self.assertRaisesRegex(ValueError,'overlapping'):self.read(path)
        for coordinate,value in [('A12','34'),('B12','PT'),('C12','MFC'),('D12','O'),('E12','B'),('F12','3101')]:
            path=source(self.root,2);edit(path,{'F12':'2002',coordinate:value})
            self.assertEqual(len(self.read(path)),2)

    def test_original_workbook_twenty_rows_and_roundtrip(self):
        path=Path('C:/Users/naphatch/Downloads/VBA Price List 6 1.xlsm')
        if not path.exists():self.skipTest('Local source workbook not present')
        before=hashlib.sha256(path.read_bytes()).hexdigest();items=self.read(path)
        self.assertEqual(len(items),20);self.assertEqual(items[0].amount,'30')
        output=self.root/'result.xlsx';writer=PricingStatusWriter(path,output,format_name='zpdi')
        for item in items:
            item.upload_status,item.saved_fingerprint='Success',item.fingerprint();writer.set_item_status(item)
        writer.save();writer.close()
        self.assertTrue(all(i.already_saved() for i in self.read(output)))
        self.assertEqual([i.fingerprint() for i in items],[i.fingerprint() for i in self.read(output)])
        self.assertEqual(hashlib.sha256(path.read_bytes()).hexdigest(),before)

    def test_same_key_separate_periods_rejected_before_sap(self):
        path=source(self.root,2);edit(path,{'F12':'2002','H12':'01.01.2026','I12':'31.12.2026'})
        with self.assertRaisesRegex(ValueError,'same ZPDI key.*separate tasks'):self.read(path)

    def test_reupload_changed_key_or_amount_requires_review(self):
        path=source(self.root);item=self.read(path)[0]
        item.upload_status,item.saved_fingerprint='Success',item.fingerprint()
        self.assertTrue(item.already_saved())
        item.price_group='34';self.assertTrue(item.requires_review())
        item.price_group='33';item.amount='30';self.assertTrue(item.requires_review())

    def test_sixty_unsorted_rows_percentage_sign_and_one_save(self):
        items=self.read(source(self.root,60));sap,message=self.batch(items)
        self.assertEqual((sap.opens,sap.session.saves,message.status),(1,1,'S'))
        self.assertEqual(sap.session.fields[CONDITION_ID].Text,'ZPDI')
        self.assertTrue(sap.session.radio.Selected);self.assertFalse(sap.session.wrong_radio.Selected)
        saved=sap.session.saved_values
        actual={saved['ctxtKOMG-ZZCOLORGRP',row]:saved['txtKONP-KBETR',row] for row in range(60)}
        self.assertEqual(actual,{i.color_group:f'{Decimal(i.amount):.3f}-' for i in items})

    def test_corrupted_keys_dates_block_save(self):
        items=self.read(source(self.root))
        for name in (*ZPDI_KEYS,'valid_from','valid_to'):
            with self.subTest(name=name):
                sap=self.sap();control=ZPDI_VALUE_IDS[name].split('[')[0]
                sap.session.corrupt=lambda s,control=control:s.values.__setitem__((control,0),'99')
                with self.assertRaises(PricingRowError):self.batch(items,sap)
                self.assertEqual(sap.session.saves,0)

    def test_wrong_amount_sign_unit_or_calculation_blocks_save(self):
        items=self.read(source(self.root))
        cases=[('txtKONP-KBETR','15.000'),('txtKONP-KBETR','16.000-'),('txtKONP-KBETR','bad'),
               ('txtKONP-KBETR','NaN'),('ctxtKONP-KONWA','THB'),('ctxtRV13A-KRECH','C')]
        for name,value in cases:
            with self.subTest(name=name,value=value):
                sap=self.sap();sap.session.after_discount=lambda s,name=name,value=value:s.values.__setitem__((name,0),value)
                with self.assertRaises(PricingRowError):self.batch(items,sap)
                self.assertEqual(sap.session.saves,0)

    def test_unit_text_control_variant_and_missing_unit(self):
        items=self.read(source(self.root))
        for available in (True,False):
            sap=self.sap();find=sap.session.findById
            def variant(path,required=True):
                if '/ctxtKONP-KONWA[' in path:return None
                if '/txtKONP-KONWA[' in path:
                    return find(path.replace('txtKONP','ctxtKONP'),required) if available else None
                return find(path,required)
            sap.session.findById=variant
            if available:self.batch(items,sap)
            else:
                with self.assertRaises(PricingRowError):self.batch(items,sap)
                self.assertEqual(sap.session.saves,0)

    def test_stop_error_unknown_dialog_and_known_overlap(self):
        items=self.read(source(self.root,8));sap=self.sap();stop=Event()
        with self.assertRaises(PricingBatchStopped):
            self.batch(items,sap,stop_event=stop,on_preparing=lambda i,index,total:stop.set() if index==6 else None)
        self.assertEqual(sap.session.saves,0)
        sap=self.sap(validation_error=True)
        with self.assertRaises(PricingRowError):self.batch(items,sap)
        self.assertEqual(sap.session.saves,0)
        sap=self.sap(unknown_popup=True)
        with self.assertRaises(PricingSaveUnconfirmedError):self.batch(items,sap)
        self.assertEqual((sap.session.saves,sap.session.confirms),(1,0))
        sap=self.sap(overlaps=8);self.batch(items,sap)
        self.assertEqual((sap.session.saves,sap.session.confirms),(1,8))

    def test_process_percentage_result_and_display_key(self):
        path=source(self.root,2);events=[];sap=self.sap();sap.connect=Mock();sap.close=Mock()
        config=AppConfig(SapConfig('test','test','240','test','test'),EmailConfig('',587,'','',[],'',''),RuntimeConfig(dry_run=False,screenshot_on_error=False))
        with (patch('app.pricing_process.read_logon_config',return_value=config),
              patch('app.pricing_process.SapGuiClient',return_value=sap),patch('app.vk11_pricing_runner.time.sleep')):
            result=run_pricing_process(self.root/'config.xlsx',path,self.root,format_name='zpdi',progress_callback=events.append)
        self.assertEqual((result.success_count,result.output_path.name),(2,'zpdi_result.xlsx'))
        self.assertTrue(all(i.already_saved() for i in self.read(result.output_path)))
        self.assertTrue(all('33 / PO / MFMDF / N / A /' in e['material'] for e in events if e['type']=='progress'))

    def test_api_validation_queue_and_template(self):
        queue=TaskQueue(self.root/'api',execute=Mock());queue.start();queue.pause(True);self.addCleanup(queue.close)
        app=create_app(self.root/'api',queue);path=source(self.root,2);parts=[]
        config=workbook_bytes([[k,'test'] for k in ('SAP_LOGON_PATH','CONNECTION_NAME','CLIENT','USER','PASSWORD')])
        for name,value,filename in [('config_file',config,'config.xlsx'),('pricing_file',path.read_bytes(),'source.xlsm'),('format_name',b'zpdi',None)]:
            disposition=f'Content-Disposition: form-data; name="{name}"'+(f'; filename="{filename}"' if filename else '')
            parts.append(f'--test\r\n{disposition}\r\n\r\n'.encode()+value+b'\r\n')
        body=b''.join(parts)+b'--test--\r\n';mime='multipart/form-data; boundary=test'
        status,payload=asyncio.run(asgi_request(app,'POST','/pricing/validate',body,mime));self.assertEqual((status,json.loads(payload)['total']),(200,2))
        status,payload=asyncio.run(asgi_request(app,'POST','/api/tasks/pricing',body,mime));self.assertEqual(status,201)
        self.assertEqual(queue.store.get(json.loads(payload)['job_id'])['format_name'],'zpdi')
        self.assertEqual(asyncio.run(asgi_request(app,'GET','/api/templates/zpdi'))[0],200)
