from __future__ import annotations

import asyncio
import io
import json
import re
import tempfile
import threading
import time
import unittest
from hashlib import sha256
from unittest.mock import patch
from pathlib import Path
from uuid import uuid4

from openpyxl import Workbook

from app.main import BASE_DIR, create_app
from app.characteristic_reader import CharacteristicStatusWriter, load_characteristics
from app.models import RunResult
from app.task_queue import QueueOwnerLock, TaskQueue
from app.task_store import TaskStore


def wait_for(predicate, timeout=5):
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        if predicate():
            return
        time.sleep(0.02)
    raise AssertionError("Queue did not reach the expected state")


def make_task(queue, kind="mm02", format_name="paper", total=2):
    task_id = uuid4().hex
    directory = queue.task_dir(task_id)
    directory.mkdir(parents=True)
    return queue.enqueue(task_id, kind, format_name, "same.xlsx", None, total)


def fake_result(task, directory, stopped=False, halted=False):
    (directory / "outputs").mkdir(exist_ok=True)
    (directory / "logs").mkdir(exist_ok=True)
    output = directory / "outputs" / "result.xlsx"
    log = directory / "logs" / "run.log"
    output.write_bytes(b"PK-test-output")
    log.write_text("test log", encoding="utf-8")
    return RunResult(output, log, 1 if stopped else task["total"], int(halted), 0, False,
                     stopped, halted, "Reset failed" if halted else "")


class TaskQueueTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.base = Path(self.temporary.name)
        self.queue = TaskQueue(self.base, execute=lambda task, directory, stop, progress: fake_result(task, directory))
        self.queue.start()

    def tearDown(self):
        self.queue.close()
        self.temporary.cleanup()

    def test_duplicate_types_and_bom_share_fifo_without_overlap(self):
        self.queue.pause(True)
        order = []
        running = 0
        maximum = 0
        lock = threading.Lock()

        def execute(task, directory, stop, progress):
            nonlocal running, maximum
            with lock:
                running += 1
                maximum = max(maximum, running)
                order.append(task["id"])
            result = fake_result(task, directory)
            with lock:
                running -= 1
            return result

        self.queue.execute = execute
        tasks = [make_task(self.queue), make_task(self.queue), make_task(self.queue, "bom", "bom")]
        self.queue.pause(False)
        wait_for(lambda: self.queue.store.get(tasks[-1]["id"])["state"] == "completed")
        self.assertEqual(order, [task["id"] for task in tasks])
        self.assertEqual(maximum, 1)
        self.assertEqual(len({self.queue.task_dir(task["id"]) for task in tasks}), 3)

    def test_stop_is_per_task_and_pending_cancel_does_not_stop_active_job(self):
        entered = threading.Event()
        started = []

        def execute(task, directory, stop, progress):
            started.append(task["id"])
            if len(started) == 1:
                entered.set()
                self.assertTrue(stop.wait(5))
                progress({"type": "progress", "row": 2, "material": "M1", "status": "Success",
                          "success": 1, "error": 0, "skipped": 0})
                return fake_result(task, directory, stopped=True)
            self.assertFalse(stop.is_set())
            return fake_result(task, directory)

        self.queue.execute = execute
        first = make_task(self.queue)
        self.assertTrue(entered.wait(5))
        second = make_task(self.queue)
        third = make_task(self.queue)
        self.queue.stop(second["id"])
        self.assertEqual(self.queue.store.get(first["id"])["state"], "running")
        self.assertEqual(self.queue.store.get(second["id"])["state"], "cancelled")
        self.queue.stop(first["id"])
        wait_for(lambda: self.queue.store.get(third["id"])["state"] == "completed")
        self.assertEqual(started, [first["id"], third["id"]])
        stopped = self.queue.store.get(first["id"])
        self.assertEqual(stopped["state"], "stopped")
        self.assertEqual(stopped["processed"], 1)
        self.assertIsNotNone(stopped["output_name"])

    def test_failed_reset_pauses_queue_and_preserves_result(self):
        self.queue.pause(True)
        self.queue.execute = lambda task, directory, stop, progress: fake_result(task, directory, halted=True)
        first, second = make_task(self.queue), make_task(self.queue)
        self.queue.pause(False)
        wait_for(lambda: self.queue.store.get(first["id"])["state"] == "failed")
        self.assertEqual(self.queue.store.get(second["id"])["state"], "queued")
        self.assertTrue(self.queue.store.snapshot("mm02")["queue"]["paused"])
        self.assertIsNotNone(self.queue.store.get(first["id"])["output_name"])

    def test_crash_recovery_does_not_replay_uncertain_job(self):
        self.queue.pause(True)
        first, second = make_task(self.queue), make_task(self.queue)
        self.queue.close()
        self.queue.store.pause(False)
        self.queue.store.claim_next()
        fake_result(first, self.queue.task_dir(first["id"]))
        self.queue.start()
        self.assertEqual(self.queue.store.get(first["id"])["state"], "interrupted")
        self.assertEqual(self.queue.store.get(second["id"])["state"], "queued")
        self.assertIsNotNone(self.queue.store.get(first["id"])["output_name"])
        self.assertTrue(self.queue.store.snapshot("mm02")["queue"]["paused"])

    def test_second_worker_cannot_acquire_same_desktop_queue(self):
        second_owner = QueueOwnerLock(self.queue.root / "queue.lock")
        with self.assertRaises(RuntimeError):
            second_owner.acquire()
        second_owner.release()

    def test_active_job_cannot_be_deleted(self):
        self.queue.pause(True)
        task = make_task(self.queue)
        with self.assertRaises(ValueError):
            self.queue.delete(task["id"])
        self.assertTrue(self.queue.task_dir(task["id"]).exists())

    def test_progress_persistence_failure_stops_safely_and_pauses_next_task(self):
        self.queue.pause(True)
        def execute(task, directory, stop, progress):
            try:
                progress({"type": "status", "message": "Starting"})
            except OSError:
                pass  # Existing runners protect SAP from progress callback exceptions.
            self.assertTrue(stop.is_set())
            return fake_result(task, directory, stopped=True)
        self.queue.execute = execute
        first, second = make_task(self.queue), make_task(self.queue)
        with self.assertLogs("app.task_queue", level="ERROR"):
            with patch.object(self.queue.store, "progress", side_effect=OSError("Disk full")):
                self.queue.pause(False)
                wait_for(lambda: self.queue.store.get(first["id"])["state"] == "failed")
        self.assertEqual(self.queue.store.get(second["id"])["state"], "queued")
        self.assertTrue(self.queue.store.snapshot("mm02")["queue"]["paused"])


class TaskStoreTests(unittest.TestCase):
    def test_streaming_reader_preserves_columns_row_numbers_and_status_for_all_formats(self):
        headers = {"paper": "Paper", "vendor": "Vendor code", "country_region": "Country code", "melamine_color": "Melamine Color"}
        with tempfile.TemporaryDirectory() as temporary:
            for format_name, header in headers.items():
                with self.subTest(format=format_name):
                    path = Path(temporary) / f"{format_name}.xlsx"
                    path.write_bytes(workbook_bytes([["Title"], [], ["Status", "Item", "Extra", header],
                                                     ["Success", "M1", "keep", "VALUE1"], [], ["", "M2", "keep2", "VALUE2"]]))
                    items = load_characteristics(path, limit=None, format_name=format_name)
                    self.assertEqual([(item.row_number, item.material, item.value, item.error) for item in items],
                                     [(4, "M1", "VALUE1", "Success"), (6, "M2", "VALUE2", "")])
                    items[1].error = "Success"
                    writer = CharacteristicStatusWriter(path, format_name)
                    writer.set_items_status(items)
                    writer.save()
                    writer.close()
                    self.assertEqual(load_characteristics(path, limit=1, format_name=format_name)[0].row_number, 4)
                    self.assertEqual(load_characteristics(path, limit=None, format_name=format_name)[1].value, "VALUE2")

    def test_detail_storage_retains_all_outcomes_and_status_updates_do_not_duplicate_rows(self):
        with tempfile.TemporaryDirectory() as temporary:
            store = TaskStore(Path(temporary) / "tasks.sqlite3")
            store.initialize()
            task_id = uuid4().hex
            store.create(task_id, "mm02", "paper", "input.xlsx", None, 600)
            for row in range(2, 602):
                data = {"type": "progress", "row": row, "material": "M1", "status": "Success",
                        "success": row - 1, "error": 0, "skipped": 0}
                store.progress(task_id, data)
            store.progress(task_id, data)
            rows = store.rows(task_id)
            self.assertEqual(len(rows), 600)
            self.assertEqual(rows[0]["row_number"], 2)
            self.assertEqual(rows[-1]["row_number"], 601)
            self.assertLess(store.path.stat().st_size, 1024 * 1024)
            store.finish(task_id, "completed", "Done")
            store.delete(task_id)
            self.assertEqual(store.rows(task_id), [])

    def test_history_pagination_keeps_active_jobs_and_queue_order_across_types(self):
        with tempfile.TemporaryDirectory() as temporary:
            store = TaskStore(Path(temporary) / "tasks.sqlite3")
            store.initialize()
            for index in range(25):
                task_id = uuid4().hex
                store.create(task_id, "mm02", "paper", "input.xlsx", None, 1)
                store.finish(task_id, "completed", "Done")
            bom, mm02 = uuid4().hex, uuid4().hex
            store.create(bom, "bom", "bom", "bom.xlsx", None, 1)
            store.create(mm02, "mm02", "paper", "input.xlsx", None, 1)
            page = store.snapshot("mm02")
            self.assertEqual(len(page["tasks"]), 21)
            self.assertEqual(page["tasks"][0]["id"], mm02)
            self.assertEqual(page["tasks"][0]["queue_position"], 2)
            self.assertEqual(len(store.snapshot("mm02", page["next_cursor"])["tasks"]), 5)


async def asgi_request(app, method, path, body=b"", content_type="application/json", *,
                       client_host="127.0.0.1", server_host="test", port=80, origin=None):
    pathname, _, query = path.partition("?")
    scope = {"type": "http", "asgi": {"version": "3.0", "spec_version": "2.4"},
             "method": method, "path": pathname, "raw_path": pathname.encode(),
             "root_path": "", "query_string": query.encode(), "scheme": "http",
             "headers": [(b"content-type", content_type.encode()), (b"content-length", str(len(body)).encode())],
             "client": (client_host, 1234), "server": (server_host, port)}
    if origin:
        scope['headers'].append((b'origin', origin.encode()))
    sent = []
    received = False

    async def receive():
        nonlocal received
        if not received:
            received = True
            return {"type": "http.request", "body": body, "more_body": False}
        await asyncio.Event().wait()

    async def send(message):
        sent.append(message)

    await app(scope, receive, send)
    status = next(message["status"] for message in sent if message["type"] == "http.response.start")
    payload = b"".join(message.get("body", b"") for message in sent)
    return status, payload


def workbook_bytes(rows, *, title=None):
    book = Workbook()
    if title:
        book.active.title = title
    for row in rows:
        book.active.append(row)
    output = io.BytesIO()
    book.save(output)
    book.close()
    return output.getvalue()


def mm02_upload(format_name="paper"):
    boundary = "task-upload-test"
    config = workbook_bytes([[key, "test"] for key in ("SAP_LOGON_PATH", "CONNECTION_NAME", "CLIENT", "USER", "PASSWORD")])
    data = workbook_bytes([["Item", "Paper", "Status"], ["M1", "Yes", ""], ["M2", "No", ""]])
    parts = []
    for name, value, filename in (("config_file", config, "config.xlsx"), ("characteristic_file", data, "same.xlsx"), ("format_name", format_name.encode(), None)):
        disposition = f'Content-Disposition: form-data; name="{name}"' + (f'; filename="{filename}"' if filename else '')
        parts.append(f"--{boundary}\r\n{disposition}\r\n\r\n".encode() + value + b"\r\n")
    return b"".join(parts) + f"--{boundary}--\r\n".encode(), "multipart/form-data; boundary=" + boundary


class TaskApiTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.queue = TaskQueue(Path(self.temporary.name), execute=lambda task, directory, stop, progress: fake_result(task, directory))
        self.queue.start()
        self.queue.pause(True)
        self.app = create_app(Path(self.temporary.name), self.queue)

    def tearDown(self):
        self.queue.close()
        self.temporary.cleanup()

    def request(self, method, path, body=b"", content_type="application/json"):
        return asyncio.run(asgi_request(self.app, method, path, body, content_type))

    def upload(self, format_name="paper"):
        body, content_type = mm02_upload(format_name)
        status, payload = self.request("POST", "/api/tasks/mm02", body, content_type)
        return status, json.loads(payload)

    def test_duplicate_paper_uploads_have_independent_cards_and_pending_stop(self):
        status, first = self.upload()
        second_status, second = self.upload()
        self.assertEqual((status, second_status), (201, 201))
        self.assertNotEqual(first["job_id"], second["job_id"])
        self.assertEqual(len(json.loads(self.request("GET", "/api/tasks?kind=mm02")[1])["tasks"]), 2)
        self.assertEqual(self.request("DELETE", "/api/tasks/" + first["job_id"])[0], 409)
        self.request("POST", "/api/tasks/" + second["job_id"] + "/stop")
        self.assertEqual(self.queue.store.get(first["job_id"])["state"], "queued")
        self.assertEqual(self.queue.store.get(second["job_id"])["state"], "cancelled")

    def test_invalid_upload_never_enters_queue_or_leaves_files(self):
        self.assertEqual(self.upload("unknown")[0], 422)
        self.assertEqual(self.queue.store.snapshot("mm02")["tasks"], [])
        self.assertEqual(list(self.queue.tasks_dir.iterdir()), [])

    def test_result_download_and_delete_are_scoped_to_task(self):
        _status, body = self.upload()
        task_id = body["job_id"]
        result = fake_result(self.queue.store.get(task_id), self.queue.task_dir(task_id))
        self.queue.store.finish(task_id, "completed", "Done", "outputs/result.xlsx", "logs/run.log", result)
        status, payload = self.request("GET", f"/api/tasks/{task_id}/download/result")
        self.assertEqual(status, 200)
        self.assertEqual(payload, b"PK-test-output")
        self.assertEqual(self.request("GET", f"/api/tasks/{task_id}/download/config")[0], 422)
        self.assertEqual(self.request("DELETE", f"/api/tasks/{task_id}")[0], 200)
        self.assertFalse(self.queue.task_dir(task_id).exists())
        self.assertEqual(self.request("GET", f"/api/tasks/{task_id}")[0], 404)

    def test_ui_has_separate_tabs_and_local_assets(self):
        status, payload = self.request("GET", "/")
        self.assertEqual(status, 200)
        self.assertIn(b'id="panel-mm02"', payload)
        self.assertIn(b'id="panel-bom"', payload)
        self.assertIn(b'id="task-template"', payload)
        self.assertNotIn(b"cdn.", payload)

    def test_delete_locked_file_returns_actionable_error_and_can_be_retried(self):
        _status, body = self.upload()
        task_id = body["job_id"]
        directory = self.queue.task_dir(task_id)
        self.queue.store.finish(task_id, "completed", "Done")
        locked = PermissionError(13, "The process cannot access the file", str(directory / "config.xlsx"))
        locked.winerror = 32
        with patch("app.task_queue.shutil.rmtree", side_effect=locked):
            status, payload = self.request("DELETE", f"/api/tasks/{task_id}")
        self.assertEqual(status, 409)
        detail = json.loads(payload)["detail"]
        self.assertIn("config.xlsx", detail)
        self.assertIn("Excel", detail)
        self.assertNotIn(str(directory), detail)
        self.assertIsNotNone(self.queue.store.get(task_id))
        self.assertTrue(directory.exists())
        self.assertEqual(self.request("DELETE", f"/api/tasks/{task_id}")[0], 200)
        self.assertIsNone(self.queue.store.get(task_id))
        self.assertFalse(directory.exists())

    def test_dashboard_is_not_cached_and_assets_change_with_content(self):
        messages = []

        async def capture_app(scope, receive, send):
            async def capture(message):
                messages.append(message)
                await send(message)
            await self.app(scope, receive, capture)

        status, payload = asyncio.run(asgi_request(capture_app, "GET", "/"))
        self.assertEqual(status, 200)
        headers = dict(next(message["headers"] for message in messages
                            if message["type"] == "http.response.start"))
        self.assertEqual(headers[b"cache-control"], b"no-store")
        asset_urls = re.findall(rb'/static/(?:tasks\.js|style\.css)\?v=[a-f0-9]{16}', payload)
        self.assertEqual(len(asset_urls), 2)
        for url in asset_urls:
            self.assertEqual(self.request("GET", url.decode())[0], 200)

        original = (BASE_DIR / "static" / "tasks.js").read_bytes()
        updated_assets = {
            "tasks.js": original + b"\n// Updated deployment",
            "style.css": (BASE_DIR / "static" / "style.css").read_bytes(),
        }
        with patch.object(Path, "read_bytes", autospec=True,
                          side_effect=lambda path: updated_assets[path.name]):
            updated_app = create_app(Path(self.temporary.name), self.queue)
        _status, updated_payload = asyncio.run(asgi_request(updated_app, "GET", "/"))
        updated_version = sha256(original + b"\n// Updated deployment").hexdigest()[:16].encode()
        self.assertIn(b"/static/tasks.js?v=" + updated_version, updated_payload)
        self.assertNotEqual(payload, updated_payload)

    def test_task_websocket_accepts_remote_client_and_notifies_changes(self):
        async def exchange():
            incoming = asyncio.Queue()
            await incoming.put({"type": "websocket.connect"})
            messages = []
            notifications = 0

            async def send(message):
                nonlocal notifications
                messages.append(message)
                if message["type"] == "websocket.send":
                    notifications += 1
                    if notifications == 1:
                        self.queue.changed()
                        await incoming.put({"type": "websocket.receive", "text": "ping"})
                    else:
                        await incoming.put({"type": "websocket.disconnect", "code": 1000})

            scope = {"type": "websocket", "asgi": {"version": "3.0"},
                     "scheme": "ws", "path": "/ws/tasks", "raw_path": b"/ws/tasks",
                     "query_string": b"", "root_path": "", "headers": [],
                     "client": ("10.1.162.58", 62440), "server": ("vm", 8000),
                     "subprotocols": []}
            await asyncio.wait_for(self.app(scope, incoming.get, send), timeout=2)
            return messages

        messages = asyncio.run(exchange())
        self.assertEqual(messages[0]["type"], "websocket.accept")
        events = [json.loads(message["text"]) for message in messages
                  if message["type"] == "websocket.send"]
        self.assertEqual(len(events), 2)
        self.assertEqual(events[0]["type"], "changed")
        self.assertGreater(events[1]["version"], events[0]["version"])

    def test_old_dashboard_websocket_is_rejected_before_accept(self):
        async def exchange():
            messages = []

            async def receive():
                return {"type": "websocket.connect"}

            async def send(message):
                messages.append(message)

            await self.app({"type": "websocket", "path": "/ws/mm02/status",
                            "root_path": "", "query_string": b"", "headers": []}, receive, send)
            return messages

        messages = asyncio.run(exchange())
        self.assertEqual([message["type"] for message in messages], ["websocket.close"])


if __name__ == "__main__":
    unittest.main()
