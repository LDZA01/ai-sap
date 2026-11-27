from datetime import datetime, timedelta
from pathlib import Path
import tempfile
import unittest
from threading import Event
from unittest.mock import patch

from app.pploadingdate.schedule import BANGKOK, dispatch_due_schedules, schedule_settings, schedule_slot
from app.task_store import TaskStore


PROFILE = {
    "id": "profile-1", "environment": "PRD", "client": "240", "connection_name": "PRD",
    "username": "RPA", "sap_logon_path": r"C:\SAP\saplogon.exe",
    "credential_mode": "windows_credential_manager",
}


class PPLoadingDateScheduleTests(unittest.TestCase):
    def test_settings_and_slot_use_bangkok_weekday(self):
        settings, enabled = schedule_settings({
            "name": "Daily PP", "time": "06:30", "days": [0, 1, 2, 3, 4], "enabled": True,
        }, PROFILE, "http://localhost:7000")
        self.assertTrue(enabled)
        self.assertEqual(settings["profile_id"], "profile-1")
        self.assertEqual(settings["days"], [0, 1, 2, 3, 4])
        self.assertEqual(schedule_slot(settings, datetime(2026, 11, 27, 6, 30, tzinfo=BANGKOK)),
                         datetime(2026, 11, 27, 6, 30, tzinfo=BANGKOK))

    def test_store_allows_retry_of_waiting_slot_only(self):
        with tempfile.TemporaryDirectory() as temporary:
            store = TaskStore(Path(temporary) / "tasks.sqlite3")
            store.initialize()
            settings = {"name": "Daily PP", "time": "06:30", "days": [4], "profile_id": "profile-1"}
            store.save_pploadingdate_schedule("a" * 32, settings, True, 0)
            job = store.pploadingdate_schedules()[0]
            slot = datetime(2026, 11, 27, 6, 30, tzinfo=BANGKOK).timestamp()
            self.assertTrue(store.record_pploadingdate_schedule_slot(job, slot, "waiting", "ยังไม่มีไฟล์"))
            waiting = store.pploadingdate_schedules()[0]
            self.assertTrue(store.record_pploadingdate_schedule_slot(waiting, slot, "queued", task_id="b" * 32))
            queued = store.pploadingdate_schedules()[0]
            self.assertFalse(store.record_pploadingdate_schedule_slot(queued, slot, "queued"))

    def test_dispatch_queues_pp_files_once_and_records_task(self):
        now = datetime(2026, 11, 27, 6, 31, tzinfo=BANGKOK)
        due = datetime(2026, 11, 27, 6, 30, tzinfo=BANGKOK).timestamp()
        config = {
            "source_folder": r"C:\Input", "success_folder": r"C:\Success",
            "webapp_url": "https://app.panelplus.com/bi_service/#/login",
            "webapp_username": "RPAIT01", "sap_profile_id": "profile-1",
        }

        class FakeStore:
            def __init__(self):
                self.schedule = {
                    "id": "c" * 32, "revision": 1, "enabled": 1, "armed_at": 0,
                    "settings": {"name": "Daily PP", "time": "06:30", "days": [4],
                                 "profile_id": "profile-1", "profile_target": {
                                     key: PROFILE[key] for key in (
                                         "environment", "client", "connection_name", "username",
                                         "sap_logon_path", "credential_mode")},
                                 "web_origin": "http://localhost:7000"},
                    "last_slot": None, "last_status": None, "last_detail": None,
                }
                self.recorded = None

            def pploadingdate_schedules(self, *, enabled_only=False):
                return [self.schedule] if enabled_only else [self.schedule]

            def pploadingdate_settings(self):
                return config

            def record_pploadingdate_schedule_slot(self, schedule, slot, status, detail=None, *, task_id=None):
                self.recorded = (slot, status, detail, task_id)
                self.schedule.update(last_slot=slot, last_status=status, last_detail=detail, last_task_id=task_id)
                return True

        store = FakeStore()
        notify_calls = []
        queue = object()
        result = {"tasks": [{"id": "d" * 32}], "already_queued": [], "errors": [],
                  "task_ids": ["d" * 32]}
        with patch("app.pploadingdate.web._usable_sap_profile", return_value=PROFILE), \
                patch("app.pploadingdate.web.enqueue_source_files", return_value=result) as enqueue:
            dispatch_due_schedules(store, queue, notify_calls.append, Event(), now=now)
        enqueue.assert_called_once_with(queue, config, "http://localhost:7000")
        self.assertEqual(store.recorded, (due, "queued", None, "d" * 32))
        self.assertEqual(notify_calls, [True])

    def test_missing_source_retries_for_grace_then_misses(self):
        now = datetime(2026, 11, 27, 6, 31, tzinfo=BANGKOK)
        slot = datetime(2026, 11, 27, 6, 30, tzinfo=BANGKOK).timestamp()

        class FakeStore:
            def __init__(self):
                self.schedule = {"id": "e" * 32, "revision": 1, "enabled": 1, "armed_at": 0,
                                 "settings": {"name": "Daily PP", "time": "06:30", "days": [4]},
                                 "last_slot": None, "last_status": None, "last_detail": None}
                self.events = []

            def pploadingdate_schedules(self, *, enabled_only=False):
                return [self.schedule]

            def pploadingdate_settings(self):
                return None

            def record_pploadingdate_schedule_slot(self, schedule, when, status, detail=None, *, task_id=None):
                self.events.append((when, status, detail))
                self.schedule.update(last_slot=when, last_status=status, last_detail=detail)
                return True

        store = FakeStore()
        notices = []
        dispatch_due_schedules(store, object(), notices.append, Event(), now=now)
        self.assertEqual(store.events[0][1], "waiting")
        dispatch_due_schedules(store, object(), notices.append, Event(),
                               now=now + timedelta(minutes=15))
        self.assertEqual(store.events[1], (slot, "missed", store.events[0][2]))


if __name__ == "__main__":
    unittest.main()
