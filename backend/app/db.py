"""SQLite persistence: uploads, extraction snapshots, tasks, previews, audit log.

Design notes:
- Every proposal stores the FULL bundle JSON, so approvals are bound to the
  exact set of proposed operations (spec section 11).
- Every applied change is written to audit_log with a JSON patch; the audit
  log is append-only (no update/delete endpoints exist for it).
- Workbook fingerprint at preview time is stored; re-checked at execution.
"""
from __future__ import annotations

import json
import sqlite3
from pathlib import Path
from typing import Any, Optional

from app.config import settings
from app.core_schemas import utcnow

SCHEMA_VERSION = 3

_MIGRATIONS: list[str] = [
    # v1
    """
    CREATE TABLE IF NOT EXISTS documents (
        doc_id TEXT PRIMARY KEY,
        file_name TEXT NOT NULL,
        stored_path TEXT NOT NULL,
        mime TEXT,
        pages INTEGER DEFAULT 1,
        created_at TEXT
    );
    CREATE TABLE IF NOT EXISTS extractions (
        doc_id TEXT PRIMARY KEY,
        payload TEXT NOT NULL
    );
    CREATE TABLE IF NOT EXISTS tasks (
        task_id TEXT PRIMARY KEY,
        created_at TEXT,
        status TEXT,
        original_text TEXT,
        payload TEXT
    );
    CREATE TABLE IF NOT EXISTS previews (
        task_id TEXT PRIMARY KEY,
        bundle TEXT NOT NULL,
        status TEXT DEFAULT 'pending_approval'
    );
    CREATE TABLE IF NOT EXISTS audit_log (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        ts TEXT,
        task_id TEXT,
        actor TEXT,
        event TEXT,
        detail TEXT
    );
    """,
    # v2: media table for voice + images, plus preview status tracking
    """
    CREATE TABLE IF NOT EXISTS transcripts (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        ts TEXT,
        provider TEXT,
        detected_language TEXT,
        transcript TEXT,
        interpreted_json TEXT
    );
    ALTER TABLE previews ADD COLUMN outcome TEXT DEFAULT '';
    """,
    # v3: custom lists for the fill-handle feature + cell-edit history
    """
    CREATE TABLE IF NOT EXISTS custom_lists (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT NOT NULL,
        item TEXT NOT NULL
    );
    CREATE TABLE IF NOT EXISTS cell_edits (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        ts TEXT,
        sheet TEXT,
        ref TEXT,
        old_value TEXT,
        new_value TEXT,
        actor TEXT
    );
    """,
]


def _connect() -> sqlite3.Connection:
    conn = sqlite3.connect(settings.DATABASE_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db() -> None:
    conn = _connect()
    try:
        cur = conn.cursor()
        cur.execute("CREATE TABLE IF NOT EXISTS schema_migrations (version INTEGER, applied_at TEXT)")
        applied = {r["version"] for r in cur.execute("SELECT version FROM schema_migrations").fetchall()}
        for i, ddl in enumerate(_MIGRATIONS, start=1):
            if i not in applied:
                cur.executescript(ddl)
                cur.execute("INSERT INTO schema_migrations (version, applied_at) VALUES (?, ?)",
                            (i, utcnow().isoformat()))
        conn.commit()
    finally:
        conn.close()


def audit(event: str, task_id: Optional[str] = None, actor: str = "system", detail: Any = None) -> None:
    conn = _connect()
    try:
        conn.execute(
            "INSERT INTO audit_log (ts, task_id, actor, event, detail) VALUES (?,?,?,?,?)",
            (utcnow().isoformat(), task_id, actor, event, json.dumps(detail, ensure_ascii=False, default=str)),
        )
        conn.commit()
    finally:
        conn.close()


def save_document(doc_id: str, file_name: str, stored_path: str, mime: str, pages: int) -> None:
    conn = _connect()
    try:
        conn.execute(
            "INSERT OR REPLACE INTO documents (doc_id, file_name, stored_path, mime, pages, created_at) VALUES (?,?,?,?,?,?)",
            (doc_id, file_name, stored_path, mime, pages, utcnow().isoformat()),
        )
        conn.commit()
    finally:
        conn.close()


def save_extraction(doc_id: str, payload: dict) -> None:
    conn = _connect()
    try:
        conn.execute("INSERT OR REPLACE INTO extractions (doc_id, payload) VALUES (?, ?)",
                     (doc_id, json.dumps(payload, ensure_ascii=False, default=str)))
        conn.commit()
    finally:
        conn.close()


def load_extraction(doc_id: str) -> Optional[dict]:
    conn = _connect()
    try:
        row = conn.execute("SELECT payload FROM extractions WHERE doc_id=?", (doc_id,)).fetchone()
        return json.loads(row["payload"]) if row else None
    finally:
        conn.close()


def save_task(task_id: str, original_text: str, payload: dict, status: str) -> None:
    conn = _connect()
    try:
        conn.execute("INSERT OR REPLACE INTO tasks (task_id, created_at, status, original_text, payload) VALUES (?,?,?,?,?)",
                     (task_id, utcnow().isoformat(), status, original_text,
                      json.dumps(payload, ensure_ascii=False, default=str)))
        conn.commit()
    finally:
        conn.close()


def save_preview(task_id: str, bundle_dict: dict, status: str = "pending_approval") -> None:
    conn = _connect()
    try:
        conn.execute("INSERT OR REPLACE INTO previews (task_id, bundle, status, outcome) VALUES (?,?,?,?)",
                     (task_id, json.dumps(bundle_dict, ensure_ascii=False, default=str), status, ""))
        conn.commit()
    finally:
        conn.close()


def update_preview_status(task_id: str, status: str, outcome: str = "") -> None:
    conn = _connect()
    try:
        conn.execute("UPDATE previews SET status=?, outcome=? WHERE task_id=?", (status, outcome, task_id))
        conn.commit()
    finally:
        conn.close()


def load_preview(task_id: str) -> Optional[dict]:
    conn = _connect()
    try:
        row = conn.execute("SELECT bundle, status FROM previews WHERE task_id=?", (task_id,)).fetchone()
        if not row:
            return None
        return {"bundle": json.loads(row["bundle"]), "status": row["status"]}
    finally:
        conn.close()


def list_previews(limit: int = 100) -> list[dict]:
    conn = _connect()
    try:
        rows = conn.execute("SELECT task_id, bundle, status, outcome FROM previews ORDER BY rowid DESC LIMIT ?",
                             (limit,)).fetchall()
        out = []
        for r in rows:
            b = json.loads(r["bundle"])
            out.append({"task_id": r["task_id"], "status": r["status"], "outcome": r["outcome"],
                        "created_at": b.get("created_at"),
                        "summary": b.get("summary", {}),
                        "n_operations": len(b.get("operations", []))})
        return out
    finally:
        conn.close()


def save_transcript(provider: str, detected_language: Optional[str], transcript: str, interpreted_json: dict) -> int:
    conn = _connect()
    try:
        cur = conn.execute(
            "INSERT INTO transcripts (ts, provider, detected_language, transcript, interpreted_json) VALUES (?,?,?,?,?)",
            (utcnow().isoformat(), provider, detected_language, transcript,
             json.dumps(interpreted_json, ensure_ascii=False)),
        )
        conn.commit()
        return cur.lastrowid
    finally:
        conn.close()


def audit_log(limit: int = 200) -> list[dict]:
    conn = _connect()
    try:
        rows = conn.execute("SELECT id, ts, task_id, actor, event, detail FROM audit_log ORDER BY id DESC LIMIT ?",
                            (limit,)).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


def record_cell_edit(sheet: str, ref: str, old_value, new_value, actor: str = "user") -> None:
    conn = _connect()
    try:
        conn.execute(
            "INSERT INTO cell_edits (ts, sheet, ref, old_value, new_value, actor) VALUES (?,?,?,?,?,?)",
            (utcnow().isoformat(), sheet, ref, _ser(old_value), _ser(new_value), actor))
        conn.commit()
    finally:
        conn.close()


def _ser(v) -> str:
    if v is None:
        return ""
    return v.isoformat() if hasattr(v, "isoformat") else str(v)


init_db()
