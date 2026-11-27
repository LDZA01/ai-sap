import asyncio
import hashlib
import json
import logging
import tempfile
import unittest
from dataclasses import replace
from pathlib import Path
from threading import Event
from unittest.mock import Mock, patch

from openpyxl import load_workbook

from app.input_templates import build_template
from app.main import create_app
from app.pricing_reader import MFB_KEYS, PricingStatusWriter, load_pricing
from app.sap_gui import SapMessage
from app.task_queue import TaskQueue
from app.vk11_pricing_runner import (
    CUSTOMER_ID, REFERENCE_ID, CONDITION_ID, MFB_KEY_COMBINATION, MFB_VALUE_IDS,
    PricingRowError, PricingBatchStopped, PricingSaveUnconfirmedError, Vk11PricingRunner,
)
from app.zpl3_pricing_reader import MFB_COLUMNS
from test_pricing import Control, FakeSession, FakeSap
from test_task_queue import asgi_request, workbook_bytes
from test_zpl3_pricing import formula_cache, legacy_template


def source(root, count=1):
    path=root/'mfb.xlsx'
    path.write_bytes(legacy_template('zpl3_mfb'))
    book=load_workbook(path)
    sheet=book['adjust MFB']
    sheet['G1'],sheet['G2']='00301955','000REF'
    for index in range(count):
        values={'Prd.type':'MFMDF','Prd.cat':'M','emission':'A','thickness':'P08',
                'width':4,'length':8,'color group':str(1000+count-index),'special':'',
                'amount':381+index,'Currency':'THB','Per':1,'UoM':'PC','Calculation Type':'C',
                'valid from':'30.09.2026','valid to':'31.12.2026'}
        for name,value in values.items(): sheet.cell(index+4,MFB_COLUMNS[name],value)
    book.save(path)
    book.close()
    return path


def edit(path, changes):
    book=load_workbook(path)
    for cell,value in changes.items(): book['adjust MFB'][cell]=value
    book.save(path)
    book.close()


class MfbSession(FakeSession):
    def __init__(self,key_fields=MFB_KEYS,value_ids=MFB_VALUE_IDS,combination=MFB_KEY_COMBINATION,**options):
        super().__init__(visible=options.pop('visible',4),capacity=options.pop('capacity',70),**options)
        self.key_fields,self.value_ids=key_fields,value_ids
        self.radio=Control(combination,'GuiRadioButton')
        self.wrong_radio=Control('Customer/Your Reference/Material','GuiRadioButton')
        self.key_popup=Control(kind='GuiModalWindow',children=[self.wrong_radio,self.radio])
        self.corrupt=None

    def enter(self,key):
        if key != 0 or self.state != 'entries': return super().enter(key)
        self.dirty=False
        self.message=SapMessage('E','Invalid MFB key') if self.validation_error else SapMessage('','')
        if not self.validation_error:
            names=[self.value_ids[name].split('[')[0] for name in self.key_fields]
            rows={row for name,row in self.values if name==names[0]}
            ordered=sorted(rows,key=lambda row:tuple(self.values[name,row] for name in names))
            positions={old:new for new,old in enumerate(ordered)}
            self.values={(name,positions[row]):value for (name,row),value in self.values.items()}
            for row in range(len(ordered)):
                for name in ('ctxtKOMG-ZZWIDTH_FT','ctxtKOMG-ZZLENGTH_FT'):
                    if (name,row) in self.values:
                        self.values[name,row]=f'{float(self.values[name,row]):.3f}'
        if self.corrupt: self.corrupt(self)


class MfbTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root=Path(self.temp.name)

    def read(self,path,limit=None): return load_pricing(path,limit=limit,format_name='zpl3_mfb')

    def batch(self,items,sap=None,**options):
        sap=sap or FakeSap()
        if not isinstance(sap.session,MfbSession): sap.session=MfbSession()
        with patch('app.vk11_pricing_runner.time.sleep'):
            result=Vk11PricingRunner(sap,logging.getLogger('mfb'),format_name='zpl3_mfb').update_items(items,**options)
        return sap,result

    def test_template_header_positions_and_codes(self):
        path=source(self.root)
        item=self.read(path)[0]
        self.assertEqual((item.customer,item.reference,item.thickness,item.special),('00301955','000REF','P08',''))
        book=load_workbook(path)
        sheet=book['adjust MFB']
        self.assertEqual([sheet[c].value for c in ('F1','F2','F3','G3','H3','P3')],
                         ['Customer','Ref','Prd.type','Prd.cat','emission','special'])
        self.assertEqual(sheet.freeze_panes,'F4')
        book.close()

    def test_required_and_invalid_matrix(self):
        cases=[('G1',None,'requires Customer'),('G2',None,'requires Ref'),('G1',True,'requires Customer'),
               ('F4',None,'missing'),('G4',None,'missing'),('H4','#N/A','invalid'),('I4',None,'missing'),
               ('J4',0,'greater than'),('K4',-1,'finite'),('Q4',None,'missing'),('Q4',-1,'finite'),
               ('X4','01.01.2026','after'),('R4','USD','THB'),('S4',2,'THB'),('T4','KG','THB')]
        for cell,value,error in cases:
            with self.subTest(cell=cell,value=value):
                path=source(self.root)
                edit(path,{cell:value})
                with self.assertRaisesRegex(ValueError,error): self.read(path)

    def test_special_supported_and_overlap_uses_all_eight_keys(self):
        path=source(self.root,2)
        edit(path,{'L5':'1002'})
        with self.assertRaisesRegex(ValueError,'overlapping'): self.read(path)
        for coordinate,value in [('F5','MFPB'),('G5','D'),('H5','B'),('I5','P10'),('J5',5),('K5',9),('L5','2002'),('P5','SP1')]:
            path=source(self.root,2)
            edit(path,{'L5':'1002',coordinate:value})
            self.assertEqual(len(self.read(path)),2)

    def test_same_key_nonoverlapping_periods_rejected_before_sap(self):
        path=source(self.root,2)
        edit(path,{'L5':'1002','W5':'01.01.2027','X5':'31.12.2027'})
        with self.assertRaisesRegex(ValueError,'same MFB key.*separate tasks'): self.read(path)

    def test_unfilled_formula_scaffolding_skips_but_partial_rows_fail(self):
        path=source(self.root)
        changes={f'{c}5':'=NA()' for c in 'FGHI'}
        changes.update({'J5':4,'K5':8,'L5':1002,'R5':'THB','S5':1,'T5':'PC','W5':'30.09.2026','X5':'31.12.2026'})
        edit(path,changes)
        for c in 'FGHI': formula_cache(path,f'{c}5','#N/A','e')
        self.assertEqual(len(self.read(path)),1)
        edit(path,{'Q5':100})
        with self.assertRaises(ValueError): self.read(path)
        edit(path,{'Q5':None,'A5':'mfmdf'})
        with self.assertRaises(ValueError): self.read(path)
        edit(path,{'A5':None,'P5':'SP1'})
        with self.assertRaises(ValueError): self.read(path)

    def test_header_formula_cache_and_reupload_preserve_leading_zeros(self):
        path=source(self.root)
        edit(path,{'G1':'="00301955"','G2':'="000REF"','F4':'="MFMDF"'})
        for cell,value in [('G1','00301955'),('G2','000REF'),('F4','MFMDF')]: formula_cache(path,cell,value)
        item=self.read(path)[0]
        item.upload_status,item.saved_fingerprint='Success',item.fingerprint()
        output=self.root/'result.xlsx'
        writer=PricingStatusWriter(path,output,format_name='zpl3_mfb')
        writer.set_item_status(item)
        writer.save(); writer.close()
        reread=self.read(output)[0]
        self.assertTrue(reread.already_saved())
        self.assertEqual((reread.customer,reread.reference),('00301955','000REF'))
        reread.special='SP1'
        self.assertTrue(reread.requires_review())

    def test_missing_formula_results_rejected_for_entered_records(self):
        for coordinate in ('G1','G2','F4','P4','Q4'):
            path=source(self.root)
            edit(path,{coordinate:'=1+1'})
            with self.assertRaises(ValueError): self.read(path)

    def test_original_workbook_nine_rows_and_safe_roundtrip(self):
        path=Path('C:/Users/naphatch/Downloads/Template ล่าสุด.xlsm')
        if not path.exists(): self.skipTest('Local source workbook not present')
        before=hashlib.sha256(path.read_bytes()).hexdigest()
        items=self.read(path)
        self.assertEqual(len(items),9)
        self.assertEqual(items[0].amount,'381')
        output=self.root/'original_result.xlsx'
        writer=PricingStatusWriter(path,output,format_name='zpl3_mfb')
        for item in items:
            item.upload_status,item.saved_fingerprint='Success',item.fingerprint()
            writer.set_item_status(item)
        writer.save(); writer.close()
        reread=self.read(output)
        self.assertEqual([i.fingerprint() for i in reread],[i.fingerprint() for i in items])
        self.assertTrue(all(i.already_saved() for i in reread))
        self.assertEqual(hashlib.sha256(path.read_bytes()).hexdigest(),before)

    def test_many_pages_sort_headers_blank_and_nonblank_special_one_save(self):
        items=self.read(source(self.root,60))
        for index,item in enumerate(items): item.special='SP1' if index%2 else ''
        sap,result=self.batch(items)
        self.assertEqual((sap.opens,sap.session.saves,result.status),(1,1,'S'))
        self.assertEqual(sap.session.fields[CONDITION_ID].Text,'ZPL3')
        self.assertEqual(sap.session.fields[CUSTOMER_ID].Text,items[0].customer)
        self.assertEqual(sap.session.fields[REFERENCE_ID].Text,items[0].reference)
        self.assertTrue(sap.session.radio.Selected)
        self.assertFalse(sap.session.wrong_radio.Selected)
        saved=sap.session.saved_values
        self.assertEqual({saved['ctxtKOMG-ZZCOLORGRP',i]:saved['txtKONP-KBETR',i] for i in range(60)},
                         {i.color_group:i.amount for i in items})
        self.assertEqual(sum(saved['ctxtKOMG-ZZSPECIAL',i]=='SP1' for i in range(60)),30)

    def test_header_mismatch_blocks_and_preserves_reference_zeros(self):
        items=self.read(source(self.root,2))
        items[1].reference='OTHER'
        with self.assertRaises(PricingRowError): self.batch(items)
        items[1].reference=items[0].reference
        sap=FakeSap(); sap.session=MfbSession()
        sap.session.corrupt=lambda s: setattr(s.fields[REFERENCE_ID],'Text','REF')
        with self.assertRaisesRegex(PricingRowError,'header differs'): self.batch(items,sap)
        self.assertEqual(sap.session.saves,0)

    def test_each_mfb_key_corruption_blocks_save(self):
        items=self.read(source(self.root))
        for name in MFB_KEYS:
            with self.subTest(name=name):
                sap=FakeSap(); sap.session=MfbSession()
                control=MFB_VALUE_IDS[name].split('[')[0]
                sap.session.corrupt=lambda s,control=control:s.values.__setitem__((control,0),'99')
                with self.assertRaises(PricingRowError): self.batch(items,sap)
                self.assertEqual(sap.session.saves,0)

    def test_stop_error_and_unknown_save_dialog(self):
        items=self.read(source(self.root,7))
        sap=FakeSap(); sap.session=MfbSession()
        stop=Event()
        with self.assertRaises(PricingBatchStopped):
            self.batch(items,sap,stop_event=stop,on_preparing=lambda item,index,total: stop.set() if index==6 else None)
        self.assertEqual(sap.session.saves,0)
        sap=FakeSap(); sap.session=MfbSession(validation_error=True)
        with self.assertRaises(PricingRowError): self.batch(items,sap)
        self.assertEqual(sap.session.saves,0)
        sap=FakeSap(); sap.session=MfbSession(unknown_popup=True)
        with self.assertRaises(PricingSaveUnconfirmedError): self.batch(items,sap)
        self.assertEqual((sap.session.saves,sap.session.confirms),(1,0))

    def test_api_validation_template_enqueue(self):
        queue=TaskQueue(self.root/'api',execute=Mock()); queue.start(); queue.pause(True)
        self.addCleanup(queue.close)
        app=create_app(self.root/'api',queue)
        config=workbook_bytes([[k,'test'] for k in ('SAP_LOGON_PATH','CONNECTION_NAME','CLIENT','USER','PASSWORD')])
        path=source(self.root,2)
        parts=[]
        for name,value,filename in [('config_file',config,'config.xlsx'),('pricing_file',path.read_bytes(),'mfb.xlsm'),('format_name',b'zpl3_mfb',None)]:
            disposition=f'Content-Disposition: form-data; name="{name}"'+(f'; filename="{filename}"' if filename else '')
            parts.append(f'--test\r\n{disposition}\r\n\r\n'.encode()+value+b'\r\n')
        body=b''.join(parts)+b'--test--\r\n'; mime='multipart/form-data; boundary=test'
        status,payload=asyncio.run(asgi_request(app,'POST','/pricing/validate',body,mime))
        self.assertEqual((status,json.loads(payload)['total']),(200,2))
        status,payload=asyncio.run(asgi_request(app,'POST','/api/tasks/pricing',body,mime))
        self.assertEqual(status,201)
        self.assertEqual(queue.store.get(json.loads(payload)['job_id'])['format_name'],'zpl3_mfb')
        status,_=asyncio.run(asgi_request(app,'GET','/api/templates/zpl3_mfb'))
        self.assertEqual(status,200)
