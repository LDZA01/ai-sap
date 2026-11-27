from __future__ import annotations

from hashlib import sha256
import logging
import os
import re
import shutil
import threading
from dataclasses import replace
from pathlib import Path
from uuid import uuid4

from app.characteristic_process import run_characteristic_process
from app.info_record_process import run_info_record_process
from app.info_record_reader import INFO_RECORD_FORMAT
from app.info_record_flag_reader import INFO_RECORD_FLAG_FORMAT
from app.info_record_flag_actions import FlagActions
from app.min_max_stock_process import run_min_max_stock_process
from app.min_max_stock_reader import MIN_MAX_STOCK_FORMAT
from app.models import RunResult
from app.pricing_process import run_pricing_process
from app.runner import run_process
from app.task_store import ACTIVE_STATES, TaskStore


class QueueOwnerLock:
    """One worker per Windows desktop, including across server processes."""

    def __init__(self, path):
        self.path = path
        self.file = None

    def acquire(self):
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.file = self.path.open("a+b")
        if os.fstat(self.file.fileno()).st_size == 0:
            self.file.write(b"0")
            self.file.flush()
        self.file.seek(0)
        try:
            if os.name == "nt":
                import msvcrt
                msvcrt.locking(self.file.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl
                fcntl.flock(self.file, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError as exc:
            self.file.close()
            self.file = None
            raise RuntimeError("SAP queue is already running. Start the web app with one worker.") from exc

    def release(self):
        if self.file is not None:
            self.file.close()
            self.file = None


class TaskQueue:
    def __init__(self, base_dir: Path, execute=None):
        self.root = base_dir / "data"
        self.tasks_dir = self.root / "tasks"
        self.store = TaskStore(self.root / "tasks.sqlite3")
        self.owner = QueueOwnerLock(self.root / "queue.lock")
        self.execute = execute or self._execute_sap
        self._shutdown = threading.Event()
        self._wake = threading.Event()
        self._mutex = threading.RLock()
        self._thread = None
        self._schedule_thread = None
        self._pploadingdate_schedule_thread = None
        self._active_id = None
        self._active_stop = None
        self._progress_error = None
        self.deleted_ids = []
        self.version = 0

    def changed(self):
        with self._mutex:
            self.version += 1

    def start(self):
        self.owner.acquire()
        try:
            self.tasks_dir.mkdir(parents=True, exist_ok=True)
            self.store.initialize()
            self.store.recover_miro_deliveries()
            self.store.recover_pploadingdate_deliveries()
            for task_id in self.store.recover():
                directory = self.task_dir(task_id)
                outputs = list((directory / "outputs").glob("*.xlsx"))
                logs = list((directory / "logs").glob("*.log"))
                self.store.attach_artifacts(task_id,
                    self._artifact_name(outputs[0], directory) if outputs else None,
                    self._artifact_name(logs[0], directory) if logs else None)
            self._shutdown.clear()
            self._thread = threading.Thread(target=self._work, name="sap-task-queue", daemon=False)
            self._thread.start()
            self._schedule_thread = threading.Thread(target=self._schedule_miro, name="miro-job-scheduler", daemon=False)
            self._schedule_thread.start()
            self._pploadingdate_schedule_thread = threading.Thread(
                target=self._schedule_pploadingdate, name="pploadingdate-job-scheduler", daemon=False)
            self._pploadingdate_schedule_thread.start()
        except Exception:
            self.close()
            raise

    def close(self):
        self._shutdown.set()
        with self._mutex:
            if self._active_stop is not None:
                self._active_stop.set()
        self._wake.set()
        if self._schedule_thread is not None and self._schedule_thread.is_alive():
            self._schedule_thread.join()
        if self._pploadingdate_schedule_thread is not None and self._pploadingdate_schedule_thread.is_alive():
            self._pploadingdate_schedule_thread.join()
        if self._thread is not None and self._thread.is_alive():
            # Do not release ownership while SAP is still finishing its current item.
            self._thread.join()
        self.owner.release()

    def _schedule_miro(self):
        from app.miro.schedule import run_schedule_loop

        def notify(enqueued):
            self.changed()
            if enqueued:
                self._wake.set()

        run_schedule_loop(self.store, notify, self._shutdown)

    def _schedule_pploadingdate(self):
        from app.pploadingdate.schedule import run_schedule_loop

        def notify(enqueued):
            self.changed()
            if enqueued:
                self._wake.set()

        run_schedule_loop(self.store, self, notify, self._shutdown)

    def task_dir(self, task_id):
        if not re.fullmatch(r"[a-f0-9]{32}", task_id):
            raise KeyError(task_id)
        path = (self.tasks_dir / task_id).resolve()
        if path.parent != self.tasks_dir.resolve():
            raise ValueError("Invalid task directory")
        return path

    def enqueue(self, task_id, kind, format_name, filename, row_limit, total, flag_actions=None):
        if format_name == INFO_RECORD_FLAG_FORMAT:
            actions = flag_actions or FlagActions()
            task = self.store.create(task_id, kind, format_name, filename, row_limit, total,
                                     flag_complete=actions.complete, flag_purchasing_org=actions.purchasing_org)
        else:
            task = self.store.create(task_id, kind, format_name, filename, row_limit, total)
        self.changed()
        self._wake.set()
        return task

    def enqueue_miro(self, task_id, request_key, intent, total):
        task = self.store.create_miro_task(task_id, request_key, intent, total)
        self.changed()
        self._wake.set()
        return task

    def enqueue_pploadingdate(self, task_id, source, settings):
        task, created = self.store.create_pploadingdate_task(task_id, source, settings)
        if created:
            self.changed()
            self._wake.set()
        return task, created

    def retry_miro_delivery(self, task_id):
        if not self.store.retry_miro_delivery(task_id):
            return False
        self.changed()
        self._wake.set()
        return True

    def retry_pploadingdate_delivery(self, task_id):
        if not self.store.retry_pploadingdate_delivery(task_id):
            return False
        self.changed()
        self._wake.set()
        return True

    def prepare_pploadingdate_result_deliveries(self, origin):
        prepared = 0
        for item in self.store.pploadingdate_results_without_delivery():
            try:
                directory = self.task_dir(item['task_id']).resolve()
                path = (directory / item['output_name']).resolve()
                if not path.is_relative_to(directory) or not path.is_file():
                    continue
                digest = sha256(path.read_bytes()).hexdigest()
                if self.store.prepare_pploadingdate_result_delivery(item['task_id'], digest, origin, uuid4().hex):
                    prepared += 1
            except (OSError, RuntimeError) as exc:
                logging.getLogger(__name__).warning('Could not prepare previous PPLoadingDate result %s (%s)',
                                                    item['task_id'], type(exc).__name__)
        if prepared:
            self.changed()
        return prepared

    def stop(self, task_id):
        task = self.store.request_stop(task_id)
        with self._mutex:
            if task_id == self._active_id and self._active_stop is not None:
                self._active_stop.set()
        self.changed()
        self._wake.set()
        return task

    def pause(self, paused):
        self.store.pause(paused, "พักคิวตามคำสั่ง" if paused else "")
        self.changed()
        self._wake.set()

    def delete(self, task_id):
        task = self.store.get(task_id)
        if not task:
            raise KeyError(task_id)
        if task["state"] in ACTIVE_STATES:
            raise ValueError("กรุณาหยุดหรือยกเลิกงานก่อนลบ")
        directory = self.task_dir(task_id)
        if directory.exists():
            shutil.rmtree(directory)
        self.store.delete(task_id)
        with self._mutex:
            self.deleted_ids = [*self.deleted_ids[-199:], task_id]
        self.changed()

    def _progress(self, task_id, data):
        try:
            self.store.progress(task_id, data)
        except Exception as exc:
            with self._mutex:
                self._progress_error = str(exc)
                if self._active_stop is not None:
                    self._active_stop.set()
            logging.getLogger(__name__).exception("Could not persist task progress; stopping after current item")
            raise
        self.changed()

    def _execute_sap(self, task, directory, stop, progress):
        # All SAP COM objects are created, used and released on this worker thread.
        import pythoncom
        pythoncom.CoInitialize()
        try:
            # A queued task cancelled during dispatch should never connect to SAP.
            if stop.is_set():
                return RunResult(directory / "missing.xlsx", directory / "missing.log", 0, 0, 0, False, stopped=True)
            if task['kind'] == 'miro':
                from app.miro.job import run_miro_job

                return run_miro_job(self.store, task, directory, stop, progress)
            if task['kind'] == 'pploadingdate':
                from app.pploadingdate.runner import run_import_job

                return run_import_job(self.store, task, directory, stop, progress)
            if task["kind"] == "pricing":
                return run_pricing_process(
                    directory / "config.xlsx", directory / "source.xlsx", directory,
                    stop_event=stop, row_limit=task["row_limit"],
                    progress_callback=progress, artifact_dir=directory, format_name=task["format_name"],
                )
            if task["kind"] == "mm02":
                if task["format_name"] == MIN_MAX_STOCK_FORMAT:
                    return run_min_max_stock_process(
                        directory / "config.xlsx", directory / "source.xlsx", directory,
                        stop_event=stop, row_limit=task["row_limit"],
                        progress_callback=progress, artifact_dir=directory,
                    )
                if task["format_name"] in {INFO_RECORD_FORMAT, INFO_RECORD_FLAG_FORMAT}:
                    return run_info_record_process(
                        directory / "config.xlsx", directory / "source.xlsx", directory,
                        stop_event=stop, row_limit=task["row_limit"],
                        progress_callback=progress, artifact_dir=directory,
                        format_name=task["format_name"],
                        flag_actions=FlagActions(task.get("flag_complete", "on"), task.get("flag_purchasing_org", "on"))
                        if task["format_name"] == INFO_RECORD_FLAG_FORMAT else None,
                    )
                return run_characteristic_process(
                    directory / "config.xlsx", directory / "source.xlsx", directory,
                    format_name=task["format_name"], stop_event=stop,
                    row_limit=task["row_limit"], progress_callback=progress,
                    artifact_dir=directory,
                )
            return run_process(
                directory / "config.xlsx", directory / "source.xlsx", directory,
                stop_event=stop, progress_callback=progress, artifact_dir=directory,
            )
        finally:
            pythoncom.CoUninitialize()

    @staticmethod
    def _artifact_name(path, directory):
        if path is None:
            return None
        resolved = Path(path).resolve()
        if not resolved.is_relative_to(directory.resolve()) or not resolved.is_file():
            return None
        return resolved.relative_to(directory.resolve()).as_posix()

    def _work(self):
        while not self._shutdown.is_set():
            try:
                delivery = self.store.claim_miro_delivery()
                if delivery is not None:
                    self._deliver_miro(delivery)
                    continue
                delivery = self.store.claim_pploadingdate_delivery()
                if delivery is not None:
                    self._deliver_pploadingdate(delivery)
                    continue
                task = self.store.claim_next()
                if task is None:
                    self._wake.wait(1)
                    self._wake.clear()
                    continue
                directory = self.task_dir(task["id"])
                stop = threading.Event()
                with self._mutex:
                    self._active_id, self._active_stop = task["id"], stop
                    self._progress_error = None
                if self._shutdown.is_set() or self.store.get(task["id"])["state"] == "stopping":
                    stop.set()
                self.changed()
                self._run_one(task, directory, stop)
            except Exception:
                logging.getLogger(__name__).exception("Queue worker failed; retaining pending tasks")
                try:
                    self.store.pause(True, "ระบบคิวเกิดข้อผิดพลาด กรุณาตรวจ log ก่อนเริ่มคิว")
                    self.changed()
                except Exception:
                    logging.getLogger(__name__).exception("Could not persist queue failure")
                self._wake.wait(1)
                self._wake.clear()
            finally:
                with self._mutex:
                    self._active_id = self._active_stop = None

    def _run_one(self, task, directory, stop):
        try:
            result: RunResult = self.execute(task, directory, stop, lambda data: self._progress(task["id"], data))
            if self._progress_error:
                result = replace(result, halted=True, halt_reason=f"บันทึกสถานะงานไม่สำเร็จ: {self._progress_error}")
            state = "failed" if result.halted else "stopped" if result.stopped else "completed"
            message = result.halt_reason if result.halted else "หยุดแล้ว ผลที่ทำเสร็จยังดาวน์โหลดได้" if result.stopped else "เสร็จแล้ว มีข้อผิดพลาดบางรายการ" if result.error_count else "เสร็จแล้ว"
            miro_delivery = None
            pploadingdate_delivery = None
            if task['kind'] == 'miro' and getattr(result, 'digest', ''):
                miro_delivery = result.digest, state == 'completed' and result.notify
                if result.message and not result.halted:
                    message += ' · ' + result.message
            output_name = self._artifact_name(result.output_path, directory)
            if task['kind'] == 'pploadingdate' and state == 'completed' and output_name:
                try:
                    digest = sha256((directory / output_name).read_bytes()).hexdigest()
                    pploadingdate_delivery = digest, True
                except OSError as exc:
                    logging.getLogger(__name__).warning('PPLoadingDate result digest unavailable for %s (%s)',
                                                        task['id'], type(exc).__name__)
            if result.halted and getattr(result, 'pause_queue', True):
                self.store.pause(True, result.halt_reason or "SAP ไม่พร้อม กรุณาตรวจสอบก่อนเริ่มคิว")
            self.store.finish(task["id"], state, message,
                              output_name,
                              self._artifact_name(result.log_path, directory), result, miro_delivery=miro_delivery,
                              pploadingdate_delivery=pploadingdate_delivery)
            if miro_delivery is not None and state == 'completed' and result.remove_source and not stop.is_set():
                self._remove_miro_input(task['id'], result.remove_source)
        except Exception as exc:
            # Preserve any partial output. Never replay an uncertain SAP save automatically.
            outputs = list((directory / "outputs").glob("*.xlsx"))
            logs = list((directory / "logs").glob("*.log"))
            self.store.pause(True, "งานล้มเหลว กรุณาตรวจ SAP และผลล่าสุดก่อนเริ่มคิว")
            self.store.finish(task["id"], "failed", str(exc),
                              self._artifact_name(outputs[0], directory) if outputs else None,
                              self._artifact_name(logs[0], directory) if logs else None)
            logging.getLogger(__name__).exception("Task %s failed", task["id"])
        finally:
            self.changed()

    def _remove_miro_input(self, task_id, remove_source):
        try:
            remove_source()
        except Exception as exc:
            message = 'เก็บไฟล์ต้นทางไว้ เพราะไฟล์เปลี่ยนหรือ Windows ไม่อนุญาตให้ลบ'
            logging.getLogger(__name__).warning('MIRO source was retained for %s (%s)', task_id, type(exc).__name__)
        else:
            message = 'ลบ STOInvoice.xlsx ต้นทางแล้ว'
        try:
            self.store.set_miro_cleanup_message(task_id, message)
        except Exception:
            logging.getLogger(__name__).exception('Could not record MIRO source cleanup for %s', task_id)

    def _deliver_miro(self, delivery):
        from app.miro.delivery import send_result

        task_id = delivery['task_id']
        directory = self.task_dir(task_id)
        try:
            task = self.store.get(task_id)
            name = task['output_name'] if task else None
            if not name or self._artifact_name(directory / name, directory) is None:
                status, detail = 'failed', 'DELIVERY_INPUT_UNAVAILABLE'
            elif sha256((directory / name).read_bytes()).hexdigest() != delivery['result_sha256']:
                status, detail = 'failed', 'WORKBOOK_CHANGED'
            elif not delivery['protected_webhook']:
                status, detail = 'ready', None
            else:
                intent = delivery['intent']
                status, detail = send_result({**delivery, 'request_id': task_id,
                                              'result_web_origin': intent['web_origin'],
                                              'post_requested': intent['options']['mode'] == 'miro_post'})
        except Exception as exc:
            status, detail = 'unconfirmed', 'TEAMS_SUBMISSION_UNCONFIRMED'
            logging.getLogger(__name__).warning('MIRO Teams delivery for %s (%s)', task_id, type(exc).__name__)
        self.store.finish_miro_delivery(task_id, status, detail)
        self.changed()

    def _deliver_pploadingdate(self, delivery):
        from app.pploadingdate.delivery import send_result

        task_id = delivery['task_id']
        directory = self.task_dir(task_id)
        try:
            task = self.store.get(task_id)
            name = task['output_name'] if task else None
            if not name or self._artifact_name(directory / name, directory) is None:
                status, detail = 'failed', 'DELIVERY_INPUT_UNAVAILABLE'
            elif sha256((directory / name).read_bytes()).hexdigest() != delivery['result_sha256']:
                status, detail = 'failed', 'WORKBOOK_CHANGED'
            elif not delivery['protected_webhook']:
                status, detail = 'ready', None
            else:
                status, detail = send_result(delivery)
        except Exception as exc:
            status, detail = 'unconfirmed', 'TEAMS_SUBMISSION_UNCONFIRMED'
            logging.getLogger(__name__).warning('PPLoadingDate Teams delivery for %s (%s)', task_id, type(exc).__name__)
        self.store.finish_pploadingdate_delivery(task_id, status, detail)
        self.changed()
