"""Shared-queue integration tests with real workbooks and mocked SAP/Teams."""

import asyncio
from contextlib import closing
from datetime import date, datetime
from decimal import Decimal
from io import BytesIO
import json
from pathlib import Path
import sqlite3
import sys
import tempfile
from threading import Event
from types import SimpleNamespace
import unittest
from unittest.mock import MagicMock, Mock, patch
from uuid import uuid4

from app.main import create_app
from app.models import SapConfig
from app.task_queue import TaskQueue
from app.task_store import TaskStore
from app.miro.delivery import validate_sharepoint_output
from app.miro.flow import DevMiroOutcome
from app.miro.job import prepare_miro_intent
from app.miro.posting import MiroPostUnconfirmed
from app.miro.profiles import read_password, save_password
from app.miro.schedule import BANGKOK, dispatch_due_schedules
from app.miro.workbook import HEADERS, LiveMiroBlocked, parse_workbook
from test_task_queue import asgi_request, fake_result, make_task, wait_for, workbook_bytes


ORIGIN = 'http://127.0.0.1:7001'
PRD_ORIGIN = 'http://10.61.2.59:7000'
PROFILE = {'display_name': 'PRD test', 'sap_logon_path': 'unused', 'connection_name': 'PRD', 'environment': 'PRD',
           'client': '240', 'username': 'TEST', 'language': 'EN', 'credential_mode': 'prompt_each_run'}


@unittest.skipUnless(sys.platform == 'win32', 'MIRO uses Windows handles and Credential Manager')
class MiroQueueTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.source, self.destination = self.root / 'input', self.root / 'results'
        self.source.mkdir()
        self.destination.mkdir()
        self.workbook = self.source / 'STOInvoice.xlsx'
        self.original = workbook_bytes([HEADERS] + [
            [f'INVOICE-{i}', 'F2', '3030', '40', date(2026, 11, 23), 2026, 100, 7, 107, '3030',
             date(2026, 12, 23), f'DELIVERY-{i}', None, None, None, None] for i in range(1, 6)
        ], title='Sheet1')
        self.workbook.write_bytes(self.original)
        self.events = []

        def execute(task, directory, stop, progress):
            self.events.append(task['kind'])
            if task['kind'] == 'miro':
                return self.queue._execute_sap(task, directory, stop, progress)
            return fake_result(task, directory)

        self.queue = TaskQueue(self.root, execute=execute)
        self.queue.start()
        self.addCleanup(self.queue.close)
        self.queue.pause(True)
        self.app = create_app(self.root, self.queue)
        self.profile = self.queue.store.save_miro_profile(uuid4().hex, PROFILE)
        self.queue.store.save_miro_settings(str(self.source), str(self.destination))

    def request(self, method, path, value=None, *, remote=False, origin=None):
        return asyncio.run(asgi_request(self.app, method, path, json.dumps(value).encode() if value else b'',
                                        client_host='192.0.2.2' if remote else '127.0.0.1',
                                        server_host='10.61.2.59' if remote else '127.0.0.1',
                                        port=7000 if remote else 7001,
                                        origin=origin or (PRD_ORIGIN if remote else ORIGIN)))

    def submit(self, mode='miro_post', *, key=None, remote=False):
        options = {'profile_id': self.profile['id'], 'request_key': key or uuid4().hex,
                   'mode': mode, 'row_limit': 3, 'post_confirmed': mode == 'miro_post'}
        status, payload = self.request('POST', '/api/tasks/miro', options, remote=remote)
        self.assertEqual(status, 201, payload)
        return json.loads(payload)['task']

    def fixtures(self, *, unconfirmed=False):
        session = Mock(Id='/app/con[0]/ses[0]', Busy=False, Info=SimpleNamespace(
            SystemName='PRD', Client='240', User='TEST', Transaction='SESSION_MANAGER', Program='HOME', ScreenNumber=100))
        client = Mock(session=session, connection=SimpleNamespace(Id='/app/con[0]', Sessions=[session]))
        client.config = SapConfig('unused', 'PRD', '240', 'TEST', 'test-only')
        client.close_opened_session.return_value = True
        modal = Mock(Id=f'{session.Id}/wnd[1]', Type='GuiModalWindow', Text='Simulate Document in THB (Document currency)')
        popups = {}
        modal.Close.side_effect = lambda: popups.pop('wnd[1]')
        session.FindById.side_effect = lambda path, optional: popups.get(path)

        def enter(batch, entry, check, *, directory, **kwargs):
            check()
            self.assertIs(batch.session, session)
            session.Info.Transaction = 'MIRO'
            session.Info.Program = 'SAPLMR1M'
            session.Info.ScreenNumber = 6000
            if directory.name == 'invoice-1':
                return DevMiroOutcome('SKIPPED', 'MIRO_AMOUNT_NOT_EDITABLE', Decimal('0.18'))
            popups['wnd[1]'] = modal
            return DevMiroOutcome('SIMULATED')

        def post(posting, screen, key):
            popups.pop('wnd[1]')
            self.assertTrue(self.queue.store.reserve_miro_post(key, posting.request_id))
            if unconfirmed:
                raise MiroPostUnconfirmed('synthetic receipt unavailable')
            number = '510000000' + key[-1][-1]
            self.queue.store.confirm_miro_post(key, posting.request_id, number, '2026')
            return number, key[2], '2026'

        def home(screen):
            session.Info.Transaction = 'SESSION_MANAGER'
            session.Info.Program = 'HOME'
            session.Info.ScreenNumber = 100

        return (patch('app.miro.job.MiroSapClient', return_value=client),
                patch('app.miro.job.sap_config', return_value=client.config),
                patch('app.miro.runner.MiroRunner.enter', side_effect=enter),
                patch('app.miro.posting.MiroPosting.post', autospec=True, side_effect=post),
                patch('app.miro.posting.MiroPosting.return_home', side_effect=home))

    def test_miro_runs_after_mm02_with_download_and_teams_and_removes_selected_source(self):
        mm02 = make_task(self.queue)
        status, page = self.request('GET', '/', remote=True)
        self.assertEqual(status, 200)
        for element in (b'tab-miro', b'panel-miro', b'form-miro', b'miro-job-form'):
            self.assertIn(b'id="' + element + b'"', page)
        status, payload = self.request('PUT', '/api/miro/config', {
            'source_folder': str(self.source), 'destination_folder': str(self.destination),
            'webhook_url': 'https://example.api.powerplatform.com/workflow?sig=test-only',
        }, remote=True)
        self.assertEqual(status, 200, payload)
        status, payload = self.request('GET', '/api/miro/config', remote=True)
        self.assertEqual(status, 200, payload)
        self.assertNotIn(b'test-only', payload)
        config = json.loads(payload)
        self.assertTrue(config['settings']['teams_configured'])
        self.assertEqual(config['profiles'][0]['id'], self.profile['id'])
        key = uuid4().hex
        options = {'profile_id': self.profile['id'], 'request_key': key, 'mode': 'miro_post', 'row_limit': 3}
        self.assertEqual(self.request('POST', '/api/tasks/miro', options, remote=True)[0], 422)
        miro = self.submit(key=key, remote=True)
        self.assertEqual(self.submit(key=key, remote=True)['id'], miro['id'])
        status, payload = self.request('GET', '/api/tasks?kind=miro', remote=True)
        self.assertEqual(status, 200, payload)
        self.assertEqual(json.loads(payload)['tasks'][0]['queue_position'], 2)

        connect, credentials, enter, post, home = self.fixtures()
        with connect, credentials, enter, post, home, patch('app.miro.delivery.build_opener', return_value=MagicMock()) as http:
            http.return_value.open.return_value.__enter__.return_value.status = 202
            self.queue.pause(False)
            wait_for(lambda: self.queue.store.miro_job(miro['id'])['delivery_status'] == 'sent', 15)
            notification = json.loads(http.return_value.open.call_args.args[0].data)

        self.assertEqual(self.events, ['mm02', 'miro'])
        self.assertEqual(self.queue.store.get(mm02['id'])['state'], 'completed')
        status, payload = self.request('GET', '/api/tasks/' + miro['id'], remote=True)
        self.assertEqual(status, 200, payload)
        card = json.loads(payload)
        self.assertEqual((card['state'], card['success'], card['skipped']), ('completed', 2, 1))
        self.assertFalse(self.workbook.exists())
        self.assertEqual((self.destination / miro['id'] / 'snapshot.xlsx').read_bytes(), self.original)
        status, payload = self.request('GET', card['result_url'], remote=True)
        self.assertEqual(status, 200)
        result_path = card['result_url'].partition('?')[0]
        self.assertEqual(self.request('GET', result_path, remote=True), (200, payload))
        self.assertEqual(self.request('GET', result_path + '?key=wrong', remote=True)[0], 403)
        rows = parse_workbook(BytesIO(payload), include_existing_status=True)
        self.assertEqual([row['Processing Status'] for row in rows], ['SKIPPED', 'Pass', 'Pass', None, None])
        self.assertEqual(rows[1]['Document Number'], '5100000002')
        report = notification['attachments'][0]['content']
        self.assertEqual(report['actions'][0]['url'], PRD_ORIGIN + card['result_url'])
        self.assertEqual(report['body'][-1]['text'], report['actions'][0]['url'])
        self.assertTrue(report['body'][-1]['wrap'])
        self.assertEqual(self.queue.store.miro_post_attempt(('PRD', '240', '3030', 'INVOICE-2')), ('5100000002', '2026'))

    def test_teams_uses_the_sharepoint_output_saved_when_the_task_was_queued(self):
        folder_url = 'https://tenant.sharepoint.com/sites/Finance/Shared%20Documents/MIRO%20%26%20AP/Output'
        library_view = ('https://tenant.sharepoint.com/sites/Finance/Shared%20Documents/Forms/AllItems.aspx'
                        '?id=%2Fsites%2FFinance%2FShared%20Documents%2FMIRO%20%26%20AP%2FOutput&share=old-token')
        config = {'source_folder': str(self.source), 'destination_folder': str(self.destination)}
        status, result = self.request('PUT', '/api/miro/config', {
            **config, 'sharepoint_output_url': library_view,
            'webhook_url': 'https://example.api.powerplatform.com/workflow?sig=test-only',
        })
        self.assertEqual(status, 200, result)
        self.assertEqual(json.loads(result)['sharepoint_output_url'], folder_url)
        self.assertNotIn(b'old-token', result)
        self.assertEqual(self.request('PUT', '/api/miro/config', config)[0], 200)
        self.assertEqual(self.queue.store.miro_settings()['sharepoint_output_url'], folder_url)

        miro = self.submit('miro_simulate')
        status, result = self.request('PUT', '/api/miro/config', {**config, 'sharepoint_output_url': ''})
        self.assertEqual(status, 200, result)
        self.assertEqual(json.loads(result)['sharepoint_output_url'], '')
        self.assertTrue(json.loads(result)['teams_configured'])

        connect, credentials, enter, post, home = self.fixtures()
        with connect, credentials, enter, post, home, patch('app.miro.delivery.build_opener', return_value=MagicMock()) as http:
            http.return_value.open.return_value.__enter__.return_value.status = 202
            self.queue.pause(False)
            wait_for(lambda: self.queue.store.miro_job(miro['id'])['delivery_status'] == 'sent', 15)
            notification = json.loads(http.return_value.open.call_args.args[0].data)

        report = notification['attachments'][0]['content']
        expected = f'{folder_url}/{miro["id"]}/STOInvoice.xlsx?web=1'
        self.assertEqual(report['actions'][0]['url'], expected)
        self.assertEqual(report['body'][-1]['text'], expected)
        self.assertTrue((self.destination / miro['id'] / 'STOInvoice.xlsx').is_file())
        self.assertEqual(self.workbook.read_bytes(), self.original)

    def test_scheduled_skip_report_reaches_teams_when_sap_closure_is_unverified(self):
        status, payload = self.request('PUT', '/api/miro/config', {
            'source_folder': str(self.source), 'destination_folder': str(self.destination),
            'webhook_url': 'https://example.api.powerplatform.com/workflow?sig=test-only',
        })
        self.assertEqual(status, 200, payload)
        options = {'profile_id': self.profile['id'], 'mode': 'miro_post', 'row_limit': 3}
        intent, total = prepare_miro_intent(self.queue.store, options, ORIGIN)
        intent['schedule_name'] = 'Intercomp Daily'
        task = self.queue.enqueue_miro(uuid4().hex, uuid4().hex, intent, total)
        connect, credentials, enter, post, home = self.fixtures()
        with connect as sap, credentials, enter as entry, post as sap_post, home, \
                patch('app.miro.delivery.build_opener', return_value=MagicMock()) as http:
            sap.return_value.close_opened_session.return_value = False
            entry.side_effect = LiveMiroBlocked('SAP_COMPANY_CODE_DIALOG_MISMATCH')
            http.return_value.open.return_value.__enter__.return_value.status = 202
            self.queue.pause(False)
            wait_for(lambda: self.queue.store.miro_job(task['id'])['delivery_status'] == 'sent', 15)
            sap_post.assert_not_called()
            notification = json.loads(http.return_value.open.call_args.args[0].data)

        report = notification['attachments'][0]['content']
        self.assertEqual(report['body'][1]['text'], 'Pass 0 | Error 0 | Skip 3')
        task = json.loads(self.request('GET', f"/api/tasks/{task['id']}")[1])
        self.assertEqual((task['state'], task['skipped']), ('completed', 3))
        self.assertEqual(report['actions'][0]['url'], ORIGIN + task['result_url'])
        self.assertEqual(self.workbook.read_bytes(), self.original)

    def test_simulate_and_unconfirmed_posts_retain_source(self):
        for mode in ('miro_simulate', 'miro_post'):
            with self.subTest(mode=mode):
                self.queue.pause(True)
                task = self.submit(mode)
                connect, credentials, enter, post, home = self.fixtures(unconfirmed=True)
                with connect, credentials, enter, post, home:
                    self.queue.pause(False)
                    wait_for(lambda: self.queue.store.get(task['id'])['state'] not in ('queued', 'running'), 15)
                self.assertEqual(self.queue.store.get(task['id'])['state'], 'completed')
                self.assertEqual(self.workbook.read_bytes(), self.original)
                if mode == 'miro_simulate':
                    self.assertIsNone(self.queue.store.miro_post_attempt(('PRD', '240', '3030', 'INVOICE-2')))
                else:
                    self.assertEqual(self.queue.store.miro_post_attempt(('PRD', '240', '3030', 'INVOICE-2')), (None, None))

    def test_manual_post_all_processes_every_pending_invoice(self):
        options = {'profile_id': self.profile['id'], 'request_key': uuid4().hex, 'mode': 'miro_post'}
        self.assertEqual(self.request('POST', '/api/tasks/miro', {**options, 'post_confirmed': True})[0], 422)
        self.assertEqual(self.request('POST', '/api/tasks/miro', {**options, 'row_limit': None})[0], 422)
        status, payload = self.request('POST', '/api/tasks/miro', {**options, 'row_limit': None, 'post_confirmed': True})
        self.assertEqual(status, 201, payload)
        task_id = json.loads(payload)['job_id']
        self.assertEqual(json.loads(payload)['task']['total'], 5)
        self.assertIsNone(json.loads(payload)['task']['row_limit'])
        connect, credentials, enter, post, home = self.fixtures()
        with connect, credentials, enter, post as sap_post, home:
            self.queue.pause(False)
            wait_for(lambda: self.queue.store.get(task_id)['state'] not in ('queued', 'running'), 15)
            self.assertEqual(sap_post.call_count, 4)
        task = json.loads(self.request('GET', f'/api/tasks/{task_id}')[1])
        self.assertEqual((task['state'], task['success'], task['skipped']), ('completed', 4, 1))
        self.assertFalse(self.workbook.exists())
        self.assertEqual((self.destination / task_id / 'snapshot.xlsx').read_bytes(), self.original)

    def test_replaced_input_is_never_processed(self):
        task = self.submit()
        self.workbook.write_bytes(b'replacement report')
        with patch('app.miro.job.MiroSapClient') as sap:
            self.queue.pause(False)
            wait_for(lambda: self.queue.store.get(task['id'])['state'] == 'failed')
            sap.assert_not_called()
        self.assertEqual(self.workbook.read_bytes(), b'replacement report')

    def test_jobs_api_requires_post_confirmation_and_adds_to_the_paused_shared_queue(self):
        make_task(self.queue)
        profile = self.queue.store.save_miro_profile(uuid4().hex, {**PROFILE, 'credential_mode': 'windows_credential_manager'})
        payload = {'name': 'Accounting morning', 'profile_id': profile['id'], 'mode': 'miro_post', 'row_limit': 3,
                   'days': [0], 'time': '08:30', 'enabled': True}
        self.assertEqual(self.request('PUT', '/api/miro/schedules', payload, remote=True)[0], 422)
        self.assertEqual(self.request('PUT', '/api/miro/schedules', {**payload, 'post_confirmed': True},
                                      remote=True, origin='https://other.example')[0], 403)
        self.assertEqual(self.request('PUT', '/api/miro/schedules', {**payload, 'profile_id': self.profile['id'],
                                                                 'post_confirmed': True})[0], 422)
        with patch('app.miro.web.datetime', wraps=datetime) as clock:
            clock.now.return_value = datetime(2031, 1, 6, 8, 0, tzinfo=BANGKOK)
            status, result = self.request('PUT', '/api/miro/schedules', {**payload, 'post_confirmed': True}, remote=True)
        self.assertEqual(status, 200, result)
        schedule_id = json.loads(result)['id']
        notify = Mock()
        dispatch_due_schedules(self.queue.store, notify, Event(),
                               now=datetime(2031, 1, 6, 8, 30, tzinfo=BANGKOK))
        notify.assert_called_once_with(True)
        status, result = self.request('GET', '/api/tasks?kind=miro', remote=True)
        self.assertEqual(status, 200, result)
        task, = json.loads(result)['tasks']
        self.assertEqual((task['state'], task['queue_position'], task['schedule_name']), ('queued', 2, payload['name']))
        self.assertEqual(self.queue.store.miro_job(task['id'])['intent']['web_origin'], PRD_ORIGIN)
        self.assertEqual(self.workbook.read_bytes(), self.original)
        self.assertEqual(self.request('POST', f'/api/miro/schedules/{schedule_id}/disable', remote=True)[0], 200)
        self.assertEqual(self.queue.store.get(task['id'])['state'], 'queued')


    def test_scheduled_post_all_adds_every_pending_invoice_to_the_queue(self):
        profile = self.queue.store.save_miro_profile(uuid4().hex, {**PROFILE, 'credential_mode': 'windows_credential_manager'})
        payload = {'name': 'Intercomp Daily', 'profile_id': profile['id'], 'mode': 'miro_post',
                   'days': [0], 'time': '21:00', 'enabled': True}
        self.assertEqual(self.request('PUT', '/api/miro/schedules', {**payload, 'post_confirmed': True})[0], 422)
        payload['row_limit'] = None
        self.assertEqual(self.request('PUT', '/api/miro/schedules', payload)[0], 422)
        with patch('app.miro.web.datetime', wraps=datetime) as clock:
            clock.now.return_value = datetime(2031, 1, 6, 20, 50, tzinfo=BANGKOK)
            status, result = self.request('PUT', '/api/miro/schedules', {**payload, 'post_confirmed': True})
        self.assertEqual(status, 200, result)
        saved_id = json.loads(result)['id']
        status, result = self.request('GET', '/api/miro/schedules')
        self.assertEqual(status, 200, result)
        saved, = json.loads(result)['jobs']
        self.assertEqual(saved['id'], saved_id)
        self.assertIsNone(saved['row_limit'])

        notify = Mock()
        dispatch_due_schedules(self.queue.store, notify, Event(), now=datetime(2031, 1, 6, 21, 0, tzinfo=BANGKOK))
        notify.assert_called_once_with(True)
        task, = self.queue.store.snapshot('miro')['tasks']
        self.assertEqual((task['state'], task['total'], task['row_limit']), ('queued', 5, None))
        intent = self.queue.store.miro_job(task['id'])['intent']
        self.assertEqual(intent['schedule_name'], 'Intercomp Daily')
        self.assertEqual(intent['options']['mode'], 'miro_post')
        self.assertIsNone(intent['options']['row_limit'])
        self.assertEqual(self.workbook.read_bytes(), self.original)


@unittest.skipUnless(sys.platform == 'win32', 'Windows Credential Manager uses pywin32')
class MiroCredentialTests(unittest.TestCase):
    def test_saves_unicode_and_reads_the_windows_credential(self):
        profile = {**PROFILE, 'id': uuid4().hex, 'credential_mode': 'windows_credential_manager'}
        password = 'รหัสทดสอบ-234'
        with patch('win32cred.CredWrite') as write, patch('win32cred.CredRead') as read:
            save_password(profile, password)
            self.assertEqual(write.call_args.args[0]['CredentialBlob'], password)
            for blob in (password.encode('utf-16-le'), password):
                read.return_value = {'UserName': profile['username'], 'CredentialBlob': blob}
                self.assertEqual(read_password(profile), password)


class MiroSharePointTests(unittest.TestCase):
    def test_accepts_folder_urls_and_rejects_unusable_links(self):
        folder = 'https://tenant.sharepoint.com/sites/Finance/Shared%20Documents/Output'
        self.assertEqual(validate_sharepoint_output(folder), folder)
        self.assertEqual(validate_sharepoint_output(folder.replace('/sites/', '/:f:/r/sites/') + '?e=example'), folder)
        for link in (folder.replace('https:', 'http:'), folder.replace('sharepoint.com', 'sharepoint.com.example.test'),
                     folder + '/STOInvoice.xlsx', folder + '/%2e%2e/Elsewhere',
                     'https://tenant.sharepoint.com/sites/Finance/Shared%20Documents/Forms/AllItems.aspx',
                     'https://tenant.sharepoint.com/sites/Finance/Shared%20Documents/Forms/AllItems.aspx?id=%2F%2Fevil%2FOut'):
            with self.subTest(link=link), self.assertRaises(ValueError):
                validate_sharepoint_output(link)

    def test_existing_miro_settings_keep_folders_and_webhook_after_migration(self):
        with tempfile.TemporaryDirectory() as temporary:
            path = Path(temporary) / 'queue.sqlite3'
            with closing(sqlite3.connect(path)) as db:
                db.execute('CREATE TABLE miro_settings (id INTEGER PRIMARY KEY, source_folder TEXT NOT NULL, '
                           'destination_folder TEXT NOT NULL, protected_webhook BLOB)')
                db.execute('INSERT INTO miro_settings VALUES (1,?,?,?)', ('input', 'output', b'encrypted'))
                db.commit()
            store = TaskStore(path)
            store.initialize()
            store.initialize()
            self.assertEqual(store.miro_settings(), {'id': 1, 'source_folder': 'input', 'destination_folder': 'output',
                                                   'protected_webhook': b'encrypted', 'sharepoint_output_url': ''})
            folder = 'https://tenant.sharepoint.com/sites/Finance/Shared%20Documents/Output'
            store.save_miro_settings('input', 'output', sharepoint_output_url=folder)
            self.assertEqual(store.miro_settings()['sharepoint_output_url'], folder)
            with store.connection() as db:
                db.execute('''INSERT INTO miro_settings VALUES(1,?,?,?) ON CONFLICT(id) DO UPDATE SET
                    destination_folder=excluded.destination_folder''', ('input', 'different-output', b'encrypted'))
            self.assertEqual(store.miro_settings()['sharepoint_output_url'], '')
            self.assertEqual(store.miro_settings()['protected_webhook'], b'encrypted')


class MiroHistoryTests(unittest.TestCase):
    def test_confirmed_and_uncertain_legacy_post_history_survives_repeated_import(self):
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            source_path = root / 'test.sqlite3'
            with closing(sqlite3.connect(source_path)) as db:
                db.execute('''CREATE TABLE local_miro_post_attempts(system_id,client,company,billing_document,
                    request_id,document_number,fiscal_year)''')
                db.executemany('INSERT INTO local_miro_post_attempts VALUES(?,?,?,?,?,?,?)', [
                    ('PRD', '240', '3030', '1', uuid4().hex, '5100000001', '2026'),
                    ('PRD', '240', '3030', '2', uuid4().hex, None, None),
                ])
                db.commit()
            store = TaskStore(root / 'queue.sqlite3')
            store.initialize()
            self.assertEqual(store.import_miro_post_history(source_path), 2)
            self.assertEqual(store.import_miro_post_history(source_path), 0)
            self.assertEqual(store.miro_post_attempt(('PRD', '240', '3030', '1')), ('5100000001', '2026'))
            self.assertEqual(store.miro_post_attempt(('PRD', '240', '3030', '2')), (None, None))
