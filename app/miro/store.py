"""Durable MIRO profiles, job inputs, posting records, and Teams delivery."""

import json
from contextlib import closing
import sqlite3
import time
from uuid import uuid4


def initialize_miro(connection):
    connection.executescript('''
        CREATE TABLE IF NOT EXISTS miro_profiles (
            id TEXT PRIMARY KEY, revision INTEGER NOT NULL,
            metadata TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS miro_settings (
            id INTEGER PRIMARY KEY CHECK(id=1), source_folder TEXT NOT NULL,
            destination_folder TEXT NOT NULL, protected_webhook BLOB
        );
        CREATE TABLE IF NOT EXISTS miro_jobs (
            task_id TEXT PRIMARY KEY REFERENCES tasks(id) ON DELETE CASCADE,
            request_key TEXT NOT NULL UNIQUE, intent TEXT NOT NULL,
            share_key TEXT NOT NULL, result_sha256 TEXT,
            delivery_status TEXT, delivery_detail TEXT
        );
        CREATE TABLE IF NOT EXISTS miro_post_attempts (
            system_id TEXT NOT NULL, client TEXT NOT NULL, company TEXT NOT NULL,
            billing_document TEXT NOT NULL, task_id TEXT NOT NULL,
            document_number TEXT, fiscal_year TEXT,
            PRIMARY KEY(system_id,client,company,billing_document)
        );
    ''')


class MiroStore:
    def miro_settings(self):
        with self.connection() as db:
            record = db.execute('SELECT * FROM miro_settings WHERE id=1').fetchone()
        return dict(record) if record else None

    def save_miro_settings(self, source, destination, *, webhook=None, clear_webhook=False):
        with self.connection() as db:
            db.execute('''INSERT INTO miro_settings VALUES(1,?,?,?) ON CONFLICT(id) DO UPDATE SET
                source_folder=excluded.source_folder, destination_folder=excluded.destination_folder,
                protected_webhook=CASE WHEN ? THEN NULL
                    ELSE COALESCE(excluded.protected_webhook,miro_settings.protected_webhook) END''',
                (source, destination, webhook, clear_webhook))

    @staticmethod
    def _miro_profile(row):
        return {**json.loads(row['metadata']), 'id': row['id'], 'revision': row['revision']} if row else None

    def miro_profiles(self):
        with self.connection() as db:
            return [self._miro_profile(row) for row in db.execute('SELECT * FROM miro_profiles ORDER BY rowid')]

    def miro_profile(self, profile_id):
        with self.connection() as db:
            return self._miro_profile(db.execute('SELECT * FROM miro_profiles WHERE id=?', (profile_id,)).fetchone())

    def save_miro_profile(self, profile_id, metadata):
        with self.connection() as db:
            db.execute('''INSERT INTO miro_profiles VALUES(?,1,?) ON CONFLICT(id) DO UPDATE SET
                revision=miro_profiles.revision+1, metadata=excluded.metadata''', (profile_id, json.dumps(metadata)))
        return self.miro_profile(profile_id)

    def create_miro_task(self, task_id, request_key, intent, total):
        public_intent = json.dumps(intent, sort_keys=True)
        with self.connection() as db:
            db.execute('BEGIN IMMEDIATE')
            existing = db.execute('SELECT task_id,intent FROM miro_jobs WHERE request_key=?', (request_key,)).fetchone()
            if existing is not None:
                if json.loads(existing['intent'])['options'] != intent['options']:
                    raise ValueError('รหัสคำขอนี้ถูกใช้กับการตั้งค่างานอื่นแล้ว')
                task_id = existing['task_id']
            else:
                options = intent['options']
                db.execute('''INSERT INTO tasks(id,kind,format_name,filename,row_limit,total,created_at)
                    VALUES(?,'miro',?,'STOInvoice.xlsx',?,?,?)''',
                    (task_id, options['mode'], options['row_limit'], total, time.time()))
                db.execute('INSERT INTO miro_jobs(task_id,request_key,intent,share_key) VALUES(?,?,?,?)',
                           (task_id, request_key, public_intent, uuid4().hex))
        return self.get(task_id)

    def miro_job(self, task_id=None, *, request_key=None):
        with self.connection() as db:
            row = db.execute('SELECT * FROM miro_jobs WHERE task_id=? OR request_key=?', (task_id, request_key)).fetchone()
        return {**dict(row), 'intent': json.loads(row['intent'])} if row else None

    def set_miro_cleanup_message(self, task_id, message):
        with self.connection() as db:
            db.execute("UPDATE tasks SET message=substr(message || ?, 1, 2048) WHERE id=? AND state='completed'",
                       (' · ' + message, task_id))

    def recover_miro_deliveries(self):
        with self.connection() as db:
            db.execute("UPDATE miro_jobs SET delivery_status='unconfirmed',delivery_detail='WORKER_INTERRUPTED' "
                       "WHERE delivery_status='sending'")

    def retry_miro_delivery(self, task_id):
        with self.connection() as db:
            return bool(db.execute('''UPDATE miro_jobs SET delivery_status='pending',delivery_detail=NULL
                WHERE task_id=? AND delivery_status IN ('ready','failed','unconfirmed')
                AND result_sha256 IS NOT NULL AND EXISTS(SELECT 1 FROM miro_settings WHERE protected_webhook IS NOT NULL)''',
                (task_id,)).rowcount)

    def claim_miro_delivery(self):
        with self.connection() as db:
            db.execute('BEGIN IMMEDIATE')
            row = db.execute('''SELECT j.*, t.success AS passed,t.error AS errors,t.skipped,s.protected_webhook
                FROM miro_jobs j JOIN tasks t ON j.task_id=t.id LEFT JOIN miro_settings s ON s.id=1
                WHERE j.delivery_status='pending' ORDER BY t.seq LIMIT 1''').fetchone()
            if row is None:
                return None
            db.execute("UPDATE miro_jobs SET delivery_status='sending' WHERE task_id=?", (row['task_id'],))
            return {**dict(row), 'intent': json.loads(row['intent'])}

    def finish_miro_delivery(self, task_id, status, detail):
        with self.connection() as db:
            db.execute("UPDATE miro_jobs SET delivery_status=?,delivery_detail=? WHERE task_id=? AND delivery_status='sending'",
                       (status, detail, task_id))

    def miro_post_attempt(self, key):
        with self.connection() as db:
            row = db.execute('''SELECT document_number,fiscal_year FROM miro_post_attempts
                WHERE (system_id,client,company,billing_document)=(?,?,?,?)''', key).fetchone()
        return tuple(row) if row is not None else None

    def reserve_miro_post(self, key, task_id):
        with self.connection() as db:
            return bool(db.execute('INSERT OR IGNORE INTO miro_post_attempts VALUES(?,?,?,?,?,NULL,NULL)', (*key, task_id)).rowcount)

    def confirm_miro_post(self, key, task_id, document, year):
        with self.connection() as db:
            updated = db.execute('''UPDATE miro_post_attempts SET document_number=?,fiscal_year=?
                WHERE (system_id,client,company,billing_document,task_id)=(?,?,?,?,?) AND document_number IS NULL''',
                (document, year, *key, task_id))
            if not updated.rowcount:
                raise RuntimeError('MIRO Post result could not be recorded')

    def import_miro_post_history(self, path):
        with closing(sqlite3.connect(path.resolve(strict=True).as_uri() + '?mode=ro', uri=True)) as source:
            rows = source.execute('''SELECT system_id,client,company,billing_document,request_id,document_number,fiscal_year
                FROM local_miro_post_attempts''').fetchall()
        with self.connection() as db:
            db.execute('BEGIN IMMEDIATE')
            count = 0
            for row in rows:
                key, document, year = row[:4], row[5], row[6]
                existing = db.execute('''SELECT document_number,fiscal_year FROM miro_post_attempts
                    WHERE (system_id,client,company,billing_document)=(?,?,?,?)''', key).fetchone()
                if existing is None:
                    db.execute('INSERT INTO miro_post_attempts VALUES(?,?,?,?,?,?,?)', row)
                    count += 1
                elif document is not None and tuple(existing) != (document, year):
                    if existing[0] is not None:
                        raise ValueError('MIRO history contains conflicting AP documents')
                    db.execute('''UPDATE miro_post_attempts SET document_number=?,fiscal_year=?
                        WHERE (system_id,client,company,billing_document)=(?,?,?,?)''', (document, year, *key))
                    count += 1
        return count
