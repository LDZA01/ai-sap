from __future__ import annotations

import sqlite3
import time
from contextlib import contextmanager
from pathlib import Path
from uuid import uuid4

from app.miro.store import MiroStore, initialize_miro
from app.pploadingdate.store import PPLoadingDateStore, initialize_pploadingdate


ACTIVE_STATES = ("queued", "running", "stopping")
TERMINAL_STATES = ("completed", "stopped", "cancelled", "failed", "interrupted")
DETAIL_PAGE_SIZE = 200


class TaskStore(MiroStore, PPLoadingDateStore):
    """Durable task metadata and all row outcomes, without workbook or log copies."""

    def __init__(self, path: Path):
        self.path = path

    @contextmanager
    def connection(self):
        connection = sqlite3.connect(self.path, timeout=15)
        connection.row_factory = sqlite3.Row
        connection.execute("PRAGMA foreign_keys=ON")
        connection.execute("PRAGMA synchronous=FULL")
        connection.execute("PRAGMA wal_autocheckpoint=256")
        connection.execute("PRAGMA journal_size_limit=4194304")
        try:
            with connection:
                yield connection
        finally:
            connection.close()

    def initialize(self):
        self.path.parent.mkdir(parents=True, exist_ok=True)
        with self.connection() as connection:
            connection.execute("PRAGMA auto_vacuum=INCREMENTAL")
            connection.execute("PRAGMA journal_mode=WAL")
            connection.execute("PRAGMA journal_size_limit=4194304")
            connection.executescript("""
                CREATE TABLE IF NOT EXISTS tasks (
                    seq INTEGER PRIMARY KEY,
                    id TEXT NOT NULL UNIQUE,
                    kind TEXT NOT NULL CHECK(kind IN ('mm02','bom','pricing','miro','pploadingdate')),
                    format_name TEXT NOT NULL,
                    filename TEXT NOT NULL,
                    row_limit INTEGER,
                    state TEXT NOT NULL DEFAULT 'queued',
                    created_at REAL NOT NULL,
                    started_at REAL,
                    finished_at REAL,
                    total INTEGER NOT NULL DEFAULT 0,
                    processed INTEGER NOT NULL DEFAULT 0,
                    success INTEGER NOT NULL DEFAULT 0,
                    error INTEGER NOT NULL DEFAULT 0,
                    skipped INTEGER NOT NULL DEFAULT 0,
                    message TEXT NOT NULL DEFAULT '',
                    output_name TEXT,
                    log_name TEXT
                );
                CREATE INDEX IF NOT EXISTS tasks_state_seq ON tasks(state,seq);
                CREATE INDEX IF NOT EXISTS tasks_kind_seq ON tasks(kind,seq);
                CREATE TABLE IF NOT EXISTS task_rows (
                    task_seq INTEGER NOT NULL REFERENCES tasks(seq) ON DELETE CASCADE,
                    row_number INTEGER NOT NULL,
                    material TEXT NOT NULL,
                    status TEXT NOT NULL,
                    PRIMARY KEY(task_seq,row_number)
                ) WITHOUT ROWID;
                CREATE TABLE IF NOT EXISTS queue_settings (
                    id INTEGER PRIMARY KEY CHECK(id=1),
                    paused INTEGER NOT NULL DEFAULT 0,
                    reason TEXT NOT NULL DEFAULT ''
                );
                INSERT OR IGNORE INTO queue_settings(id) VALUES(1);
            """)
            # Add two small task-level values without rebuilding tables or row history.
            columns = {row[1] for row in connection.execute("PRAGMA table_info(tasks)")}
            for name in ("flag_complete", "flag_purchasing_org"):
                if name not in columns:
                    connection.execute(
                        f"ALTER TABLE tasks ADD COLUMN {name} TEXT NOT NULL DEFAULT 'on' "
                        f"CHECK({name} IN ('on','off','keep'))"
                    )
            row_columns = {row[1] for row in connection.execute("PRAGMA table_info(task_rows)")}
            if "info_record" not in row_columns:
                connection.execute("ALTER TABLE task_rows ADD COLUMN info_record TEXT NOT NULL DEFAULT ''")
            connection.commit()
            self._migrate_pricing_kind(connection)
            self._migrate_miro_kind(connection)
            self._migrate_pploadingdate_kind(connection)
            initialize_miro(connection)
            initialize_pploadingdate(connection)
            connection.execute("PRAGMA user_version=7")

    def _migrate_pricing_kind(self, connection):
        self._extend_task_kind(connection, 'pricing', "'mm02','bom'", "'mm02','bom','pricing'")

    def _migrate_miro_kind(self, connection):
        self._extend_task_kind(connection, 'miro', "'mm02','bom','pricing'", "'mm02','bom','pricing','miro'")

    def _migrate_pploadingdate_kind(self, connection):
        self._extend_task_kind(connection, 'pploadingdate', "'mm02','bom','pricing','miro'",
                               "'mm02','bom','pricing','miro','pploadingdate'")

    def _extend_task_kind(self, connection, kind, old_kinds, new_kinds):
        """Rebuild only the CHECK constraint, preserving IDs and child row history."""
        schema = connection.execute("SELECT sql FROM sqlite_master WHERE type='table' AND name='tasks'").fetchone()[0]
        if f"'{kind}'" in schema:
            return
        old_constraint = f'CHECK(kind IN ({old_kinds}))'
        if old_constraint not in schema:
            raise RuntimeError(f'Unknown tasks schema; cannot safely enable {kind}')
        backup_path = self.path.with_name(self.path.name + f'.pre-{kind}.bak')
        if not backup_path.exists():
            pending_backup = backup_path.with_suffix(backup_path.suffix + ".tmp")
            backup = sqlite3.connect(pending_backup)
            try:
                connection.backup(backup)
            finally:
                backup.close()
            pending_backup.replace(backup_path)
        indexes = [row[0] for row in connection.execute(
            "SELECT sql FROM sqlite_master WHERE type='index' AND tbl_name='tasks' AND sql IS NOT NULL"
        )]
        columns = [row[1] for row in connection.execute("PRAGMA table_info(tasks)")]
        names = ",".join('"' + name.replace('"', '""') + '"' for name in columns)
        new_schema = schema.replace(old_constraint, f'CHECK(kind IN ({new_kinds}))')
        # Use the existing CREATE body, retaining every column/default and its constraints.
        new_schema = "CREATE TABLE tasks_miro_migration " + new_schema[new_schema.index("("):]
        connection.execute("PRAGMA foreign_keys=OFF")
        try:
            connection.execute("BEGIN IMMEDIATE")
            connection.execute(new_schema)
            connection.execute(f"INSERT INTO tasks_miro_migration({names}) SELECT {names} FROM tasks")
            connection.execute("DROP TABLE tasks")
            connection.execute("ALTER TABLE tasks_miro_migration RENAME TO tasks")
            for sql in indexes:
                connection.execute(sql)
            if connection.execute("PRAGMA foreign_key_check").fetchone() is not None:
                raise RuntimeError(f'Foreign key validation failed while enabling {kind}')
            connection.commit()
        except Exception:
            connection.rollback()
            raise
        finally:
            connection.execute("PRAGMA foreign_keys=ON")

    def recover(self):
        with self.connection() as connection:
            interrupted = [row[0] for row in connection.execute("SELECT id FROM tasks WHERE state IN ('running','stopping')")]
            cursor = connection.execute(
                "UPDATE tasks SET state='interrupted', finished_at=?, message=? WHERE state IN ('running','stopping')",
                (time.time(), "ระบบหยุดระหว่างทำงาน กรุณาตรวจผลก่อนสร้างงานใหม่"),
            )
            if cursor.rowcount:
                connection.execute("UPDATE queue_settings SET paused=1,reason=? WHERE id=1",
                                   ("พบงานที่ถูกขัดจังหวะ กรุณาตรวจ SAP และผลล่าสุดก่อนเริ่มคิว",))
            return interrupted

    def attach_artifacts(self, task_id, output_name, log_name):
        with self.connection() as connection:
            connection.execute("UPDATE tasks SET output_name=?,log_name=? WHERE id=?", (output_name, log_name, task_id))

    def create(self, task_id, kind, format_name, filename, row_limit, total,
               flag_complete="on", flag_purchasing_org="on"):
        with self.connection() as connection:
            connection.execute(
                "INSERT INTO tasks(id,kind,format_name,filename,row_limit,total,created_at,flag_complete,flag_purchasing_org) "
                "VALUES(?,?,?,?,?,?,?,?,?)",
                (task_id, kind, format_name, filename, row_limit, total, time.time(), flag_complete, flag_purchasing_org),
            )
        return self.get(task_id)

    def pploadingdate_settings(self):
        with self.connection() as connection:
            row = connection.execute("SELECT * FROM pploadingdate_settings WHERE id=1").fetchone()
            return dict(row) if row else None

    def save_pploadingdate_settings(self, settings, *, webhook=None, clear_webhook=False):
        with self.connection() as connection:
            connection.execute('''INSERT INTO pploadingdate_settings
                (id,source_folder,success_folder,webapp_url,webapp_username,sap_profile_id,protected_webhook,updated_at)
                VALUES(1,?,?,?,?,?,?,?) ON CONFLICT(id) DO UPDATE SET
                source_folder=excluded.source_folder,success_folder=excluded.success_folder,
                webapp_url=excluded.webapp_url,webapp_username=excluded.webapp_username,
                sap_profile_id=excluded.sap_profile_id,
                protected_webhook=CASE WHEN ? THEN NULL
                    ELSE COALESCE(excluded.protected_webhook,pploadingdate_settings.protected_webhook) END,
                updated_at=excluded.updated_at''',
                (settings["source_folder"], settings["success_folder"], settings["webapp_url"],
                 settings["webapp_username"], settings["sap_profile_id"], webhook, time.time(), clear_webhook))
        return self.pploadingdate_settings()

    def create_pploadingdate_task(self, task_id, source, settings):
        with self.connection() as connection:
            existing = connection.execute('''SELECT t.* FROM tasks t
                JOIN pploadingdate_jobs j ON j.task_id=t.id
                WHERE j.source_path=? AND j.source_sha256=?''',
                (source["path"], source["sha256"])).fetchone()
            if existing is not None:
                return dict(existing), False
            connection.execute('''INSERT INTO tasks
                (id,kind,format_name,filename,row_limit,total,created_at)
                VALUES(?,'pploadingdate','pploadingdate',?,NULL,1,?)''',
                (task_id, source["filename"], time.time()))
            connection.execute('''INSERT INTO pploadingdate_jobs
                (task_id,source_path,source_folder,success_folder,source_size,source_mtime_ns,source_sha256,
                 webapp_url,webapp_username,sap_profile_id,sap_profile_revision,share_key,result_web_origin,created_at)
                VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)''',
                (task_id, source["path"], settings["source_folder"], settings["success_folder"],
                 source["size"], source["mtime_ns"], source["sha256"],
                 settings["webapp_url"], settings["webapp_username"], settings["sap_profile_id"],
                 settings["sap_profile_revision"], uuid4().hex, settings["result_web_origin"], time.time()))
            task = connection.execute("SELECT * FROM tasks WHERE id=?", (task_id,)).fetchone()
            return dict(task), True

    def pploadingdate_job(self, task_id):
        with self.connection() as connection:
            row = connection.execute("SELECT * FROM pploadingdate_jobs WHERE task_id=?", (task_id,)).fetchone()
            return dict(row) if row else None

    def pploadingdate_results_without_delivery(self):
        with self.connection() as connection:
            rows = connection.execute('''SELECT j.task_id,t.filename,t.output_name FROM pploadingdate_jobs j
                JOIN tasks t ON t.id=j.task_id
                WHERE t.state='completed' AND t.output_name IS NOT NULL AND j.result_sha256 IS NULL''').fetchall()
            return [dict(row) for row in rows]

    def prepare_pploadingdate_result_delivery(self, task_id, digest, origin, share_key):
        with self.connection() as connection:
            return bool(connection.execute('''UPDATE pploadingdate_jobs SET result_sha256=?,result_web_origin=?,
                share_key=?,delivery_status='ready',delivery_detail=NULL
                WHERE task_id=? AND result_sha256 IS NULL AND delivery_status IS NULL''',
                (digest, origin, share_key, task_id)).rowcount)

    def get(self, task_id):
        with self.connection() as connection:
            row = connection.execute("SELECT * FROM tasks WHERE id=?", (task_id,)).fetchone()
            return dict(row) if row else None

    def claim_next(self):
        with self.connection() as connection:
            connection.execute("BEGIN IMMEDIATE")
            if connection.execute("SELECT paused FROM queue_settings WHERE id=1").fetchone()[0]:
                return None
            if connection.execute("SELECT 1 FROM tasks WHERE state IN ('running','stopping') LIMIT 1").fetchone():
                return None
            row = connection.execute("SELECT * FROM tasks WHERE state='queued' ORDER BY seq LIMIT 1").fetchone()
            if not row:
                return None
            connection.execute("UPDATE tasks SET state='running',started_at=?,message=? WHERE seq=?",
                               (time.time(), "กำลังเริ่มงาน", row["seq"]))
            return dict(connection.execute("SELECT * FROM tasks WHERE seq=?", (row["seq"],)).fetchone())

    def progress(self, task_id, data):
        with self.connection() as connection:
            task = connection.execute("SELECT seq FROM tasks WHERE id=?", (task_id,)).fetchone()
            if not task:
                return
            if data["type"] == "start":
                connection.execute("UPDATE tasks SET total=? WHERE id=?", (data["total"], task_id))
            elif data["type"] == "status":
                connection.execute("UPDATE tasks SET message=CASE WHEN state='stopping' THEN message ELSE ? END WHERE id=?", (str(data["message"])[:2048], task_id))
            elif data["type"] == "progress":
                success, error, skipped = (int(data.get(key, 0)) for key in ("success", "error", "skipped"))
                connection.execute(
                    "UPDATE tasks SET success=?,error=?,skipped=?,processed=?,message=CASE WHEN state='stopping' THEN message ELSE ? END WHERE id=?",
                    (success, error, skipped, success + error + skipped,
                     f"กำลังทำรายการ {data['row']}", task_id),
                )
                connection.execute(
                    "INSERT INTO task_rows(task_seq,row_number,material,status,info_record) VALUES(?,?,?,?,?) "
                    "ON CONFLICT(task_seq,row_number) DO UPDATE SET material=excluded.material,"
                    "status=excluded.status,info_record=excluded.info_record",
                    (task["seq"], int(data["row"]), str(data["material"])[:256], str(data["status"])[:2048],
                     str(data.get("info_record", ""))[:256]),
                )

    def finish(self, task_id, state, message, output_name=None, log_name=None, result=None, *,
               miro_delivery=None, pploadingdate_delivery=None):
        with self.connection() as connection:
            connection.execute(
                "UPDATE tasks SET state=?,finished_at=?,message=?,output_name=?,log_name=? WHERE id=?",
                (state, time.time(), message[:2048], output_name, log_name, task_id),
            )
            if result is not None:
                connection.execute(
                    "UPDATE tasks SET success=?,error=?,skipped=?,processed=? WHERE id=?",
                    (result.success_count, result.error_count, result.skipped_count,
                     result.success_count + result.error_count + result.skipped_count, task_id),
                )
            if miro_delivery is not None and output_name:
                digest, send_now = miro_delivery
                connection.execute('''UPDATE miro_jobs SET result_sha256=?,delivery_status=CASE WHEN ?
                    AND EXISTS(SELECT 1 FROM miro_settings WHERE protected_webhook IS NOT NULL)
                    THEN 'pending' ELSE 'ready' END WHERE task_id=?''', (digest, send_now, task_id))
            if pploadingdate_delivery is not None and output_name:
                digest, send_now = pploadingdate_delivery
                connection.execute('''UPDATE pploadingdate_jobs SET result_sha256=?,delivery_status=CASE WHEN ?
                    AND EXISTS(SELECT 1 FROM pploadingdate_settings WHERE id=1 AND protected_webhook IS NOT NULL)
                    THEN 'pending' ELSE 'ready' END,delivery_detail=NULL WHERE task_id=?''',
                    (digest, send_now, task_id))

    def request_stop(self, task_id):
        with self.connection() as connection:
            connection.execute("BEGIN IMMEDIATE")
            row = connection.execute("SELECT state,kind FROM tasks WHERE id=?", (task_id,)).fetchone()
            if not row:
                raise KeyError(task_id)
            if row["state"] == "queued":
                connection.execute("UPDATE tasks SET state='cancelled',finished_at=?,message=? WHERE id=?",
                                   (time.time(), "ยกเลิกก่อนเริ่มงาน", task_id))
            elif row["state"] == "running":
                message = ("กำลังหยุดก่อน Save รวม; หากเริ่ม Save แล้วจะรอผลบันทึก"
                           if row["kind"] == "pricing" else "กำลังหยุดหลังจบรายการปัจจุบัน")
                connection.execute("UPDATE tasks SET state='stopping',message=? WHERE id=?",
                                   (message, task_id))
        return self.get(task_id)

    def pause(self, paused, reason=""):
        with self.connection() as connection:
            connection.execute("UPDATE queue_settings SET paused=?,reason=? WHERE id=1", (int(paused), reason[:2048]))

    def snapshot(self, kind, before=None, limit=20):
        with self.connection() as connection:
            settings = dict(connection.execute("SELECT paused,reason FROM queue_settings WHERE id=1").fetchone())
            counts = dict(connection.execute("SELECT state,COUNT(*) FROM tasks GROUP BY state").fetchall())
            active = connection.execute(
                "SELECT * FROM tasks WHERE kind=? AND state IN ('queued','running','stopping') ORDER BY seq", (kind,)
            ).fetchall() if before is None else []
            history = connection.execute(
                "SELECT * FROM tasks WHERE kind=? AND state NOT IN ('queued','running','stopping') AND seq<? ORDER BY seq DESC LIMIT ?",
                (kind, before if before is not None else 9223372036854775807, limit + 1),
            ).fetchall()
            queued = [row[0] for row in connection.execute("SELECT id FROM tasks WHERE state='queued' ORDER BY seq")]
            positions = {task_id: index + 1 for index, task_id in enumerate(queued)}
            tasks = [dict(row) for row in [*active, *history[:limit]]]
            for task in tasks:
                task["queue_position"] = positions.get(task["id"])
            return {"tasks": tasks, "next_cursor": history[limit - 1]["seq"] if len(history) > limit else None,
                    "queue": {"paused": bool(settings["paused"]), "reason": settings["reason"],
                              "waiting": counts.get("queued", 0),
                              "running": counts.get("running", 0) + counts.get("stopping", 0)}}

    def rows(self, task_id):
        with self.connection() as connection:
            return [dict(row) for row in connection.execute(
                "SELECT row_number,material,status,info_record FROM task_rows WHERE task_seq=(SELECT seq FROM tasks WHERE id=?) ORDER BY row_number",
                (task_id,),
            )]

    def row_page(self, task_id, before=None, after=None, limit=DETAIL_PAGE_SIZE):
        if before is not None and after is not None:
            raise ValueError("Use either before or after, not both")
        with self.connection() as connection:
            # Keep the page and its navigation cursors in the same read snapshot.
            connection.execute("BEGIN")
            task = connection.execute("SELECT seq FROM tasks WHERE id=?", (task_id,)).fetchone()
            if task is None:
                return {"rows": [], "previous_cursor": None, "next_cursor": None, "limit": limit}
            parameters = [task["seq"]]
            clause, order = "", "DESC"
            if before is not None:
                clause = " AND row_number<?"
                parameters.append(before)
            elif after is not None:
                clause, order = " AND row_number>?", "ASC"
                parameters.append(after)
            parameters.append(limit)
            rows = [dict(row) for row in connection.execute(
                "SELECT row_number,material,status,info_record FROM task_rows WHERE task_seq=?"
                + clause + " ORDER BY row_number " + order + " LIMIT ?", parameters,
            )]
            if order == "DESC":
                rows.reverse()
            previous_cursor = next_cursor = None
            if rows:
                first, last = rows[0]["row_number"], rows[-1]["row_number"]
                if connection.execute("SELECT 1 FROM task_rows WHERE task_seq=? AND row_number<? LIMIT 1",
                                      (task["seq"], first)).fetchone():
                    previous_cursor = first
                if connection.execute("SELECT 1 FROM task_rows WHERE task_seq=? AND row_number>? LIMIT 1",
                                      (task["seq"], last)).fetchone():
                    next_cursor = last
            return {"rows": rows, "previous_cursor": previous_cursor, "next_cursor": next_cursor, "limit": limit}

    def backfill_info_records(self, task_id, items):
        """Fill identifiers missing from older history without changing row outcomes."""
        with self.connection() as connection:
            connection.executemany(
                "UPDATE task_rows SET info_record=? WHERE task_seq=(SELECT seq FROM tasks WHERE id=?) "
                "AND row_number=? AND info_record=''",
                ((item.info_record[:256], task_id, item.row_number) for item in items),
            )

    def delete(self, task_id):
        with self.connection() as connection:
            cursor = connection.execute(
                "DELETE FROM tasks WHERE id=? AND state NOT IN ('queued','running','stopping')", (task_id,),
            )
            if not cursor.rowcount:
                raise ValueError("ลบได้เฉพาะงานที่จบแล้ว")
        with self.connection() as connection:
            connection.execute("PRAGMA wal_checkpoint(TRUNCATE)")
            connection.execute("PRAGMA incremental_vacuum(64)")
