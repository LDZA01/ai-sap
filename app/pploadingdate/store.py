from __future__ import annotations

import time
import json
from uuid import uuid4

from app.pploadingdate.settings import DEFAULT_SOURCE_FOLDER, DEFAULT_SUCCESS_FOLDER, DEFAULT_WEBAPP_URL


def initialize_pploadingdate(connection):
    connection.executescript("""
        CREATE TABLE IF NOT EXISTS pploadingdate_settings (
            id INTEGER PRIMARY KEY CHECK(id=1),
            source_folder TEXT NOT NULL,
            success_folder TEXT NOT NULL,
            webapp_url TEXT NOT NULL,
            webapp_username TEXT NOT NULL DEFAULT '',
            sap_profile_id TEXT NOT NULL DEFAULT '',
            protected_webhook BLOB,
            updated_at REAL NOT NULL
        );
        CREATE TABLE IF NOT EXISTS pploadingdate_jobs (
            task_id TEXT PRIMARY KEY REFERENCES tasks(id) ON DELETE CASCADE,
            source_path TEXT NOT NULL,
            source_folder TEXT NOT NULL,
            success_folder TEXT NOT NULL,
            source_size INTEGER NOT NULL,
            source_mtime_ns INTEGER NOT NULL,
            source_sha256 TEXT NOT NULL,
            webapp_url TEXT NOT NULL,
            webapp_username TEXT NOT NULL,
            sap_profile_id TEXT NOT NULL DEFAULT '',
            sap_profile_revision INTEGER NOT NULL DEFAULT 0,
            share_key TEXT,
            result_web_origin TEXT,
            result_sha256 TEXT,
            delivery_status TEXT,
            delivery_detail TEXT,
            created_at REAL NOT NULL,
            UNIQUE(source_path,source_sha256)
        );
        CREATE INDEX IF NOT EXISTS pploadingdate_jobs_source ON pploadingdate_jobs(source_path,created_at);
        CREATE TABLE IF NOT EXISTS pploadingdate_schedules (
            id TEXT PRIMARY KEY, revision INTEGER NOT NULL, enabled INTEGER NOT NULL CHECK(enabled IN (0,1)),
            armed_at REAL NOT NULL, settings TEXT NOT NULL,
            last_slot REAL, last_status TEXT, last_detail TEXT, last_task_id TEXT
        );
    """)
    settings_columns = {row[1] for row in connection.execute("PRAGMA table_info(pploadingdate_settings)")}
    if "sap_profile_id" not in settings_columns:
        connection.execute("ALTER TABLE pploadingdate_settings ADD COLUMN sap_profile_id TEXT NOT NULL DEFAULT ''")
    if "protected_webhook" not in settings_columns:
        connection.execute("ALTER TABLE pploadingdate_settings ADD COLUMN protected_webhook BLOB")
    job_columns = {row[1] for row in connection.execute("PRAGMA table_info(pploadingdate_jobs)")}
    if "sap_profile_id" not in job_columns:
        connection.execute("ALTER TABLE pploadingdate_jobs ADD COLUMN sap_profile_id TEXT NOT NULL DEFAULT ''")
    if "sap_profile_revision" not in job_columns:
        connection.execute("ALTER TABLE pploadingdate_jobs ADD COLUMN sap_profile_revision INTEGER NOT NULL DEFAULT 0")
    for name, declaration in (
        ("share_key", "TEXT"),
        ("result_web_origin", "TEXT"),
        ("result_sha256", "TEXT"),
        ("delivery_status", "TEXT"),
        ("delivery_detail", "TEXT"),
    ):
        if name not in job_columns:
            connection.execute(f"ALTER TABLE pploadingdate_jobs ADD COLUMN {name} {declaration}")
    connection.execute(
        "INSERT OR IGNORE INTO pploadingdate_settings "
        "(id,source_folder,success_folder,webapp_url,webapp_username,sap_profile_id,updated_at) "
        "VALUES(1,?,?,?,?,?,?)",
        (DEFAULT_SOURCE_FOLDER, DEFAULT_SUCCESS_FOLDER, DEFAULT_WEBAPP_URL, "", "", time.time()),
    )


class PPLoadingDateStore:
    def pploadingdate_schedules(self, *, enabled_only=False):
        with self.connection() as db:
            rows = db.execute('SELECT * FROM pploadingdate_schedules WHERE (?=0 OR enabled=1) ORDER BY rowid',
                              (int(enabled_only),)).fetchall()
        return [{**dict(row), 'settings': json.loads(row['settings'])} for row in rows]

    def save_pploadingdate_schedule(self, schedule_id, settings, enabled, armed_at):
        with self.connection() as db:
            db.execute('''INSERT INTO pploadingdate_schedules(id,revision,enabled,armed_at,settings) VALUES(?,1,?,?,?)
                ON CONFLICT(id) DO UPDATE SET revision=pploadingdate_schedules.revision+1,enabled=excluded.enabled,
                armed_at=excluded.armed_at,settings=excluded.settings,
                last_detail=CASE WHEN pploadingdate_schedules.last_status='waiting' THEN NULL ELSE pploadingdate_schedules.last_detail END,
                last_status=CASE WHEN pploadingdate_schedules.last_status='waiting' THEN 'cancelled' ELSE pploadingdate_schedules.last_status END''',
                (schedule_id, int(enabled), armed_at, json.dumps(settings, sort_keys=True)))

    def disable_pploadingdate_schedule(self, schedule_id):
        with self.connection() as db:
            return bool(db.execute('''UPDATE pploadingdate_schedules SET enabled=0,revision=revision+1,
                last_detail=CASE WHEN last_status='waiting' THEN NULL ELSE last_detail END,
                last_status=CASE WHEN last_status='waiting' THEN 'cancelled' ELSE last_status END
                WHERE id=? AND enabled=1''', (schedule_id,)).rowcount)

    def record_pploadingdate_schedule_slot(self, schedule, slot, status, detail=None, *, task_id=None):
        """Persist one scheduled occurrence, retrying only while its slot is waiting."""
        with self.connection() as db:
            db.execute('BEGIN IMMEDIATE')
            row = db.execute('''SELECT 1 FROM pploadingdate_schedules WHERE id=? AND revision=? AND enabled=1 AND armed_at<=?
                AND (last_slot IS NULL OR last_slot<? OR (last_slot=? AND last_status='waiting'))''',
                (schedule['id'], schedule['revision'], slot, slot, slot)).fetchone()
            if row is None:
                return False
            db.execute('''UPDATE pploadingdate_schedules SET last_slot=?,last_status=?,last_detail=?,last_task_id=? WHERE id=?''',
                       (slot, status, detail, task_id, schedule['id']))
        return True

    def recover_pploadingdate_deliveries(self):
        with self.connection() as db:
            db.execute("UPDATE pploadingdate_jobs SET delivery_status='unconfirmed',delivery_detail='WORKER_INTERRUPTED' "
                       "WHERE delivery_status='sending'")

    def retry_pploadingdate_delivery(self, task_id):
        with self.connection() as db:
            return bool(db.execute('''UPDATE pploadingdate_jobs SET delivery_status='pending',delivery_detail=NULL
                WHERE task_id=? AND delivery_status IN ('ready','failed','unconfirmed')
                AND result_sha256 IS NOT NULL
                AND EXISTS(SELECT 1 FROM pploadingdate_settings WHERE id=1 AND protected_webhook IS NOT NULL)''',
                (task_id,)).rowcount)

    def claim_pploadingdate_delivery(self):
        with self.connection() as db:
            db.execute('BEGIN IMMEDIATE')
            row = db.execute('''SELECT j.*,t.filename,t.success AS passed,t.error AS errors,t.skipped,
                s.protected_webhook FROM pploadingdate_jobs j JOIN tasks t ON j.task_id=t.id
                LEFT JOIN pploadingdate_settings s ON s.id=1
                WHERE j.delivery_status='pending' ORDER BY t.seq LIMIT 1''').fetchone()
            if row is None:
                return None
            db.execute("UPDATE pploadingdate_jobs SET delivery_status='sending' WHERE task_id=?", (row['task_id'],))
            return dict(row)

    def finish_pploadingdate_delivery(self, task_id, status, detail):
        with self.connection() as db:
            db.execute("UPDATE pploadingdate_jobs SET delivery_status=?,delivery_detail=? "
                       "WHERE task_id=? AND delivery_status='sending'", (status, detail, task_id))

