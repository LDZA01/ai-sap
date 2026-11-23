import asyncio
import hashlib
import json
import logging
import tempfile
import unittest
from pathlib import Path
from threading import Event
from unittest.mock import Mock,patch

from openpyxl import load_workbook

from app.input_templates import build_template
from app.main import create_app
from app.models import AppConfig,EmailConfig,RuntimeConfig,SapConfig
from app.pricing_process import run_pricing_process
from app.pricing_reader import MFB_KEYS,PRICING_HEADERS,PricingStatusWriter,load_pricing
from app.task_queue import TaskQueue
from app.vk11_pricing_runner import (
    CONDITION_ID,CUSTOMER_ID,REFERENCE_ID,ZPL1_MFB_KEY_COMBINATION,ZPL1_MFB_VALUE_IDS,
    PricingRowError,PricingBatchStopped,PricingSaveUnconfirmedError,Vk11PricingRunner,
)
from test_pricing import FakeSap
from test_task_queue import asgi_request,workbook_bytes
from test_zpl3_mfb import MfbSession


def source(root,count=1):
    path=root/'source.xlsx'
    path.write_bytes(build_template('zpl1_mfb'))
    book=load_workbook(path)
    sheet=book['ZPL1']
    for index in range(count):
        for column,value in enumerate(['MFC','A','D','P10',4,8,f'{3000+count-index:04}',index+1,'14.07.2023','31.03.2025'],1):
            sheet.cell(index+11,column,value)
    book.save(path);book.close()
    return path


def edit(path,changes):
    book=load_workbook(path)
    for coordinate,value in changes.items():book['ZPL1'][coordinate]=value
    book.save(path);book.close()


class Session(MfbSession):
    def __init__(self,**options):
        super().__init__(key_fields=MFB_KEYS[:-1],value_ids=ZPL1_MFB_VALUE_IDS,combination=ZPL1_MFB_KEY_COMBINATION,**options)
    def findById(self,path,required=True):
        if path in {CUSTOMER_ID,REFERENCE_ID} or '/ctxtKOMG-ZZSPECIAL[' in path:
            raise AssertionError('ZPL1 combination must not use Customer/Ref/Special')
        return super().findById(path,required)


class Zpl1MfbTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root=Path(self.temp.name)
    def read(self,path,limit=None):return load_pricing(path,limit=limit,format_name='zpl1_mfb')
    def sap(self,**options):
        sap=FakeSap();sap.session=Session(**options)
        return sap
    def batch(self,items,sap=None,**options):
        sap=sap or self.sap()
        with patch('app.vk11_pricing_runner.time.sleep'):
            result=Vk11PricingRunner(sap,logging.getLogger('zpl1_mfb'),format_name='zpl1_mfb').update_items(items,**options)
        return sap,result

    def test_template_and_leading_zero_codes(self):
        path=source(self.root)
        edit(path,{'G11':'003002'})
        item=self.read(path)[0]
        self.assertEqual((item.color_group,item.currency,item.per,item.uom,item.customer,item.reference),('003002','THB','1','PC','',''))
        book=load_workbook(path)
        self.assertEqual([c.value for c in book['ZPL1'][10]][:10],list(PRICING_HEADERS['zpl1_mfb']))
        self.assertEqual(book['ZPL1'].freeze_panes,'A11')
        self.assertEqual((book['ZPL1']['B2'].value,book['ZPL1']['B3'].value),('/nVK11','ZPL1'))
        book.close()

    def test_invalid_input_matrix(self):
        cases=[('B2','/nME12','Tcode'),('B3','ZPL3','Condition Type'),('A10','wrong','headers'),
               ('A11',None,'missing'),('B11',None,'missing'),('C11',None,'missing'),('D11',None,'missing'),
               ('E11',0,'greater than'),('F11',-1,'finite'),('G11',None,'missing'),('H11',-1,'finite'),
               ('H11',True,'invalid'),('H11','=1+1','invalid'),('G11','#N/A','invalid'),
               ('I11','bad-date','date'),('J11','01.01.2020','after')]
        for coordinate,value,message in cases:
            with self.subTest(coordinate=coordinate,value=value):
                path=source(self.root);edit(path,{coordinate:value})
                with self.assertRaisesRegex(ValueError,message):self.read(path)

    def test_zero_amount_blank_rows_row_limit(self):
        path=source(self.root,3);edit(path,{'H11':0,'H13':-1})
        self.assertEqual(self.read(path,2)[0].amount,'0')
        with self.assertRaises(ValueError):self.read(path)
        with self.assertRaises(ValueError):self.read(path,0)
        path=source(self.root,2)
        book=load_workbook(path);book['ZPL1'].insert_rows(12);book.save(path);book.close()
        self.assertEqual([i.row_number for i in self.read(path)],[11,13])

    def test_overlap_includes_all_seven_fields(self):
        path=source(self.root,2);edit(path,{'G12':'3002'})
        with self.assertRaisesRegex(ValueError,'overlapping'):self.read(path)
        for coordinate,value in [('A12','MFMDF'),('B12','M'),('C12','A'),('D12','P13'),('E12',5),('F12',9),('G12','3102')]:
            path=source(self.root,2);edit(path,{'G12':'3002',coordinate:value})
            self.assertEqual(len(self.read(path)),2)

    def test_original_file_duplicate_prices_reported_without_source_changes(self):
        path=Path('C:/Users/naphatch/Downloads/VBA Price List 6 1.xlsm')
        if not path.exists():self.skipTest('Local source file not present')
        before=hashlib.sha256(path.read_bytes()).hexdigest()
        with self.assertRaisesRegex(ValueError,'Rows 34 and 42: overlapping'):self.read(path)
        self.assertEqual(len(self.read(path,31)),31)
        self.assertEqual(hashlib.sha256(path.read_bytes()).hexdigest(),before)

    def test_same_key_separate_periods_rejected_before_sap(self):
        path=source(self.root,2)
        edit(path,{'G12':'3002','I12':'01.01.2026','J12':'31.12.2026'})
        with self.assertRaisesRegex(ValueError,'same ZPL1 product/category key.*separate tasks'):self.read(path)

    def test_output_reupload_fingerprint_and_other_sheets_ignored(self):
        path=source(self.root)
        book=load_workbook(path);book.create_sheet('ZPL1-HPL')['A1']='=1/0';book.active=book.sheetnames.index('ZPL1-HPL');book.save(path);book.close()
        item=self.read(path)[0]
        item.upload_status,item.saved_fingerprint='Success',item.fingerprint()
        output=self.root/'result.xlsx'
        writer=PricingStatusWriter(path,output,format_name='zpl1_mfb');writer.set_item_status(item);writer.save();writer.close()
        item=self.read(output)[0]
        self.assertTrue(item.already_saved())
        item.emission='A'
        self.assertTrue(item.requires_review())

    def test_sixty_unsorted_rows_save_once_with_correct_price_column(self):
        items=self.read(source(self.root,60))
        sap,message=self.batch(items)
        self.assertEqual((sap.opens,sap.session.saves,message.status),(1,1,'S'))
        self.assertEqual(sap.session.fields[CONDITION_ID].Text,'ZPL1')
        self.assertTrue(sap.session.radio.Selected)
        self.assertFalse(sap.session.wrong_radio.Selected)
        saved=sap.session.saved_values
        self.assertEqual({saved['ctxtKOMG-ZZCOLORGRP',i]:saved['txtKONP-KBETR',i] for i in range(60)},
                         {i.color_group:i.amount for i in items})
        self.assertTrue(all(saved['ctxtKONP-KONWA',i]=='THB' for i in range(60)))

    def test_currency_text_control_fallback_and_missing_control_guard(self):
        items=self.read(source(self.root))
        for available in (True,False):
            sap=self.sap();find=sap.session.findById
            def variant(path,required=True):
                if '/ctxtKONP-KONWA[' in path:return None
                if '/txtKONP-KONWA[' in path and not available:return None
                return find(path,required)
            sap.session.findById=variant
            if available:
                self.batch(items,sap)
                self.assertEqual(sap.session.saved_values['txtKONP-KONWA',0],'THB')
            else:
                with self.assertRaisesRegex(PricingRowError,'currency field'):self.batch(items,sap)
                self.assertEqual(sap.session.saves,0)

    def test_corrupted_keys_or_dates_block_save(self):
        items=self.read(source(self.root))
        for name in (*MFB_KEYS[:-1],'valid_from','valid_to'):
            with self.subTest(name=name):
                sap=self.sap();control=ZPL1_MFB_VALUE_IDS[name].split('[')[0]
                sap.session.corrupt=lambda s,control=control:s.values.__setitem__((control,0),'99')
                with self.assertRaises(PricingRowError):self.batch(items,sap)
                self.assertEqual(sap.session.saves,0)

    def test_stop_validation_error_and_unknown_dialog(self):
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

    def test_process_uses_new_format_and_exports_key(self):
        path=source(self.root,2);events=[];sap=self.sap()
        sap.connect=Mock();sap.close=Mock()
        config=AppConfig(SapConfig('test','test','240','test','test'),EmailConfig('',587,'','',[],'',''),RuntimeConfig(dry_run=False,screenshot_on_error=False))
        with (patch('app.pricing_process.read_logon_config',return_value=config),
              patch('app.pricing_process.SapGuiClient',return_value=sap),patch('app.vk11_pricing_runner.time.sleep')):
            result=run_pricing_process(self.root/'config.xlsx',path,self.root,format_name='zpl1_mfb',progress_callback=events.append)
        self.assertEqual(result.success_count,2)
        self.assertEqual(result.output_path.name,'zpl1_mfb_result.xlsx')
        self.assertTrue(all(i.already_saved() for i in self.read(result.output_path)))
        self.assertTrue(all('MFC / A / D / P10 / 4 / 8 /' in e['material'] for e in events if e['type']=='progress'))

    def test_api_validate_enqueue_and_download_template(self):
        queue=TaskQueue(self.root/'api',execute=Mock());queue.start();queue.pause(True);self.addCleanup(queue.close)
        app=create_app(self.root/'api',queue)
        config=workbook_bytes([[k,'test'] for k in ('SAP_LOGON_PATH','CONNECTION_NAME','CLIENT','USER','PASSWORD')])
        path=source(self.root,2);parts=[]
        for name,value,filename in [('config_file',config,'config.xlsx'),('pricing_file',path.read_bytes(),'source.xlsm'),('format_name',b'zpl1_mfb',None)]:
            disposition=f'Content-Disposition: form-data; name="{name}"'+(f'; filename="{filename}"' if filename else '')
            parts.append(f'--test\r\n{disposition}\r\n\r\n'.encode()+value+b'\r\n')
        body=b''.join(parts)+b'--test--\r\n';mime='multipart/form-data; boundary=test'
        status,payload=asyncio.run(asgi_request(app,'POST','/pricing/validate',body,mime))
        self.assertEqual((status,json.loads(payload)['total']),(200,2))
        status,payload=asyncio.run(asgi_request(app,'POST','/api/tasks/pricing',body,mime))
        self.assertEqual(status,201)
        self.assertEqual(queue.store.get(json.loads(payload)['job_id'])['format_name'],'zpl1_mfb')
        self.assertEqual(asyncio.run(asgi_request(app,'GET','/api/templates/zpl1_mfb'))[0],200)
