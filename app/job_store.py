# app/job_store.py
import base64
import hashlib
import json
import os
import sqlite3
from contextlib import contextmanager

from cryptography.fernet import Fernet


DATA_DIR = os.path.join(os.path.dirname(__file__), "data")
DATABASE_PATH = os.environ.get(
    "JOB_DB_PATH", os.path.join(DATA_DIR, "email_jobs.sqlite3")
)


@contextmanager
def _connection():
    os.makedirs(os.path.dirname(os.path.abspath(DATABASE_PATH)), exist_ok=True)
    connection = sqlite3.connect(DATABASE_PATH, timeout=30)
    connection.row_factory = sqlite3.Row
    try:
        connection.execute("PRAGMA busy_timeout = 30000")
        yield connection
        connection.commit()
    finally:
        connection.close()


def _cipher():
    secret_key = os.environ.get("SECRET_KEY")
    if not secret_key:
        raise RuntimeError("SECRET_KEY must be configured to encrypt queued credentials")
    key = base64.urlsafe_b64encode(hashlib.sha256(secret_key.encode()).digest())
    return Fernet(key)


def seal_secret(value):
    return _cipher().encrypt(value.encode()).decode()


def open_secret(value):
    return _cipher().decrypt(value.encode()).decode()


def initialize_database():
    with _connection() as connection:
        connection.execute(
            """CREATE TABLE IF NOT EXISTS email_jobs (
                id TEXT PRIMARY KEY,
                state TEXT NOT NULL CHECK(state IN ('created', 'processing', 'completed', 'error')),
                message TEXT NOT NULL,
                data TEXT NOT NULL,
                sent INTEGER NOT NULL DEFAULT 0,
                batch INTEGER NOT NULL DEFAULT 0,
                total INTEGER,
                error TEXT,
                failed_recipients TEXT NOT NULL DEFAULT '[]',
                created_at REAL NOT NULL DEFAULT (unixepoch()),
                updated_at REAL NOT NULL DEFAULT (unixepoch())
            )"""
        )
        columns = {
            row["name"]
            for row in connection.execute("PRAGMA table_info(email_jobs)").fetchall()
        }
        if "failed_recipients" not in columns:
            connection.execute(
                "ALTER TABLE email_jobs ADD COLUMN failed_recipients TEXT NOT NULL DEFAULT '[]'"
            )
        connection.execute(
            "CREATE INDEX IF NOT EXISTS email_jobs_state_created ON email_jobs(state, created_at)"
        )
        connection.execute(
            """CREATE TABLE IF NOT EXISTS email_job_recipients (
                job_id TEXT NOT NULL,
                recipient_index INTEGER NOT NULL,
                email TEXT NOT NULL,
                contact TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'pending',
                attempts INTEGER NOT NULL DEFAULT 0,
                last_error TEXT,
                PRIMARY KEY (job_id, recipient_index),
                FOREIGN KEY (job_id) REFERENCES email_jobs(id) ON DELETE CASCADE
            )"""
        )
        connection.execute(
            "CREATE INDEX IF NOT EXISTS email_job_recipients_status ON email_job_recipients(job_id, status)"
        )


def create_job(job_id, data, contacts):
    initialize_database()
    with _connection() as connection:
        connection.execute(
            "INSERT INTO email_jobs (id, state, message, data) VALUES (?, 'created', ?, ?)",
            (job_id, "Письма созданы, отправка находится в очереди, подождите.", json.dumps(data, ensure_ascii=False)),
        )
        connection.executemany(
            "INSERT INTO email_job_recipients (job_id, recipient_index, email, contact) VALUES (?, ?, ?, ?)",
            [
                (job_id, index, contact.get("email", ""), json.dumps(contact, ensure_ascii=False))
                for index, contact in enumerate(contacts)
            ],
        )


def get_job_recipients(job_id):
    initialize_database()
    with _connection() as connection:
        rows = connection.execute(
            "SELECT contact FROM email_job_recipients WHERE job_id = ? ORDER BY recipient_index",
            (job_id,),
        ).fetchall()
    return [json.loads(row["contact"]) for row in rows]


def get_job_recipient_statuses(job_id):
    initialize_database()
    with _connection() as connection:
        rows = connection.execute(
            "SELECT email, status, attempts, last_error FROM email_job_recipients WHERE job_id = ? ORDER BY recipient_index",
            (job_id,),
        ).fetchall()
    return [dict(row) for row in rows]


def get_job_report_snapshot(job_id):
    initialize_database()
    with _connection() as connection:
        job = connection.execute(
            "SELECT created_at FROM email_jobs WHERE id = ?",
            (job_id,),
        ).fetchone()
        recipients = connection.execute(
            "SELECT email, status, attempts, last_error FROM email_job_recipients WHERE job_id = ? ORDER BY recipient_index",
            (job_id,),
        ).fetchall()
    if job is None:
        return None
    return {
        "created_at": job["created_at"],
        "recipients": [dict(recipient) for recipient in recipients],
    }


def mark_recipients_sending(job_id, emails):
    with _connection() as connection:
        connection.executemany(
            "UPDATE email_job_recipients SET status = 'sending', attempts = attempts + 1, last_error = NULL WHERE job_id = ? AND email = ?",
            [(job_id, email) for email in set(emails) if email],
        )
        connection.execute(
            "UPDATE email_jobs SET updated_at = unixepoch() WHERE id = ? AND state = 'processing'",
            (job_id,),
        )


def update_recipient_statuses(job_id, *, sent=(), failed=(), retrying=(), unknown=()):
    updates = []
    for status, items in (
        ("sent", sent),
        ("failed", failed),
        ("retrying", retrying),
        ("unknown", unknown),
    ):
        for item in items:
            if isinstance(item, dict):
                email = item.get("email")
                reason = item.get("reason")
            else:
                email = item
                reason = None
            if email:
                updates.append((status, reason, job_id, email))
    with _connection() as connection:
        connection.executemany(
            "UPDATE email_job_recipients SET status = ?, last_error = ? WHERE job_id = ? AND email = ?",
            updates,
        )
        connection.execute(
            "UPDATE email_jobs SET updated_at = unixepoch() WHERE id = ? AND state = 'processing'",
            (job_id,),
        )


def get_job(job_id):
    initialize_database()
    with _connection() as connection:
        row = connection.execute(
            "SELECT id, state, message, sent, batch, total, error, failed_recipients FROM email_jobs WHERE id = ?",
            (job_id,),
        ).fetchone()
    if row is None:
        return None
    job = dict(row)
    job["failed_recipients"] = json.loads(job["failed_recipients"])
    job["done"] = job["state"] in {"completed", "error"}
    return job


def claim_next_job():
    initialize_database()
    with _connection() as connection:
        connection.execute("BEGIN IMMEDIATE")
        row = connection.execute(
            "SELECT id, data FROM email_jobs WHERE state = 'created' ORDER BY created_at LIMIT 1"
        ).fetchone()
        if row is None:
            return None
        updated = connection.execute(
            "UPDATE email_jobs SET state = 'processing', message = ?, updated_at = unixepoch() "
            "WHERE id = ? AND state = 'created'",
            ("Задача обрабатывается.", row["id"]),
        )
        if updated.rowcount != 1:
            return None
        return row["id"], json.loads(row["data"])


def update_job(job_id, *, message, sent=None, batch=None, total=None):
    fields = ["message = ?", "updated_at = unixepoch()"]
    values = [message]
    for field, value in (("sent", sent), ("batch", batch), ("total", total)):
        if value is not None:
            fields.append(f"{field} = ?")
            values.append(value)
    values.append(job_id)
    with _connection() as connection:
        connection.execute(
            f"UPDATE email_jobs SET {', '.join(fields)} WHERE id = ? AND state = 'processing'",
            values,
        )


def finish_job(
    job_id,
    *,
    state,
    message,
    error=None,
    sent=None,
    batch=None,
    total=None,
    failed_recipients=None,
):
    if state not in {"completed", "error"}:
        raise ValueError("Terminal state must be completed or error")
    with _connection() as connection:
        connection.execute(
            """UPDATE email_jobs SET state = ?, message = ?, error = ?,
                sent = COALESCE(?, sent), batch = COALESCE(?, batch),
                total = COALESCE(?, total), data = '{}',
                failed_recipients = COALESCE(?, failed_recipients), updated_at = unixepoch()
                WHERE id = ?""",
            (
                state,
                message,
                error,
                sent,
                batch,
                total,
                json.dumps(failed_recipients, ensure_ascii=False)
                if failed_recipients is not None
                else None,
                job_id,
            ),
        )
        connection.execute(
            "DELETE FROM email_job_recipients WHERE job_id = ?",
            (job_id,),
        )


def get_interrupted_jobs(stale_timeout_seconds):
    initialize_database()
    with _connection() as connection:
        jobs = connection.execute(
            "SELECT id, data, created_at, sent, batch, total FROM email_jobs WHERE state = 'processing' AND updated_at <= unixepoch() - ? ORDER BY created_at",
            (stale_timeout_seconds,),
        ).fetchall()
        snapshots = []
        for job in jobs:
            recipients = connection.execute(
                "SELECT email, status, attempts, last_error FROM email_job_recipients WHERE job_id = ? ORDER BY recipient_index",
                (job["id"],),
            ).fetchall()
            snapshots.append(
                {
                    "id": job["id"],
                    "data": json.loads(job["data"]),
                    "created_at": job["created_at"],
                    "sent": job["sent"],
                    "batch": job["batch"],
                    "total": job["total"],
                    "recipients": [dict(recipient) for recipient in recipients],
                }
            )
    return snapshots
