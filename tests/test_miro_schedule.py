"""Recurring MIRO admission, with a controlled Bangkok clock."""

from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta, timezone
from pathlib import Path
import tempfile
from threading import Barrier, Event
import unittest
from unittest.mock import Mock, patch
from uuid import uuid4

from app.miro.schedule import BANGKOK, dispatch_due_schedules, profile_target, schedule_slot
from app.task_store import TaskStore


class MiroScheduleTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.store = TaskStore(Path(temporary.name) / 'queue.sqlite3')
        self.store.initialize()
        self.profile = self.store.save_miro_profile(uuid4().hex, {
            'display_name': 'Schedule fixture', 'environment': 'PRD', 'client': '240', 'username': 'TEST',
            'connection_name': 'PRD', 'sap_logon_path': 'fixture only', 'credential_mode': 'windows_credential_manager',
        })
        self.options = {'profile_id': self.profile['id'], 'mode': 'miro_simulate', 'row_limit': 3}
        self.settings = {'name': 'Morning', 'days': [0, 2], 'time': '08:30', 'options': self.options,
                         'profile_target': profile_target(self.profile), 'web_origin': 'http://127.0.0.1:7001'}
        self.slot = datetime(2031, 1, 6, 8, 30, tzinfo=BANGKOK)
        self.schedule_id = uuid4().hex
        self.store.save_miro_schedule(self.schedule_id, self.settings, True, (self.slot - timedelta(hours=1)).timestamp())
        self.stop = Event()
        self.notify = Mock()

    def intent(self):
        return {'options': self.options, 'profile_revision': self.profile['revision']}, 3

    def tick(self, now):
        dispatch_due_schedules(self.store, self.notify, self.stop, now=now)

    def test_bangkok_time_and_selected_days(self):
        self.assertEqual(schedule_slot(self.settings, self.slot.astimezone(timezone.utc)), self.slot)
        self.assertEqual(schedule_slot(self.settings, self.slot, upcoming=True), self.slot + timedelta(days=2))
        with patch('app.miro.job.prepare_miro_intent', return_value=self.intent()) as prepare:
            self.tick(self.slot - timedelta(seconds=1))
            prepare.assert_not_called()
            self.tick(self.slot)
            self.tick(self.slot + timedelta(days=1, minutes=1))
            prepare.assert_called_once()
        self.assertEqual(len(self.store.snapshot('miro')['tasks']), 1)

    def test_claim_is_atomic_and_uses_existing_fifo(self):
        mm02 = self.store.create(uuid4().hex, 'mm02', 'paper', 'source.xlsx', 1, 1)
        both_read = Barrier(2)

        def prepare(*args):
            both_read.wait(5)
            return self.intent()

        with patch('app.miro.job.prepare_miro_intent', side_effect=prepare), ThreadPoolExecutor(2) as pool:
            for worker in (pool.submit(self.tick, self.slot), pool.submit(self.tick, self.slot)):
                worker.result(timeout=10)
        dispatch_due_schedules(TaskStore(self.store.path), self.notify, self.stop, now=self.slot + timedelta(minutes=1))
        result = self.store.miro_schedules()[0]
        self.assertEqual(result['last_status'], 'queued')
        tasks = self.store.snapshot('miro')['tasks']
        self.assertEqual([(task['id'], task['queue_position']) for task in tasks], [(result['last_task_id'], 2)])
        self.assertEqual(self.store.claim_next()['id'], mm02['id'])
        self.notify.assert_called_once_with(True)

    def test_missing_input_is_retried_within_window_and_never_caught_up_later(self):
        with patch('app.miro.job.prepare_miro_intent', side_effect=[ValueError('file unavailable'), self.intent()]):
            self.tick(self.slot)
            self.assertEqual(self.store.miro_schedules()[0]['last_status'], 'waiting')
            self.tick(self.slot + timedelta(minutes=2))
        self.assertEqual(len(self.store.snapshot('miro')['tasks']), 1)
        with patch('app.miro.job.prepare_miro_intent') as prepare:
            self.tick(self.slot + timedelta(days=2, minutes=16))
            prepare.assert_not_called()
        self.assertEqual(self.store.miro_schedules()[0]['last_status'], 'missed')
        self.assertEqual(len(self.store.snapshot('miro')['tasks']), 1)

    def test_disabling_while_the_input_is_read_prevents_admission(self):
        def prepare(*args):
            self.store.disable_miro_schedule(self.schedule_id)
            return self.intent()

        with patch('app.miro.job.prepare_miro_intent', side_effect=prepare):
            self.tick(self.slot)
        self.assertEqual(self.store.snapshot('miro')['tasks'], [])
        self.notify.assert_not_called()
