"""
SQLite storage layer.

We use Python's stdlib sqlite3 (zero dependencies) and store extracted
charts/tables as JSON blobs. This is intentional for the prototype:
- Fast to build, easy to inspect (sqlite3 CLI just works)
- The data we store IS our canonical JSON shape, so no ORM mapping
- Trivially upgradable to Postgres later (same schema, same JSON columns)

SCHEMA:
  uploads:     one row per uploaded file
  extractions: one row per upload containing the JSON of everything extracted

The dashboards/canvas-layouts table will be added in the next slice.
"""

from __future__ import annotations
import sqlite3
import json
import uuid
from pathlib import Path
from datetime import datetime
from contextlib import contextmanager
from typing import Any

from app.extractors import ExtractionResult


DB_PATH = Path(__file__).resolve().parent.parent.parent / "data" / "app.db"


SCHEMA = """
CREATE TABLE IF NOT EXISTS uploads (
    id            TEXT PRIMARY KEY,
    filename      TEXT NOT NULL,
    stored_path   TEXT NOT NULL,
    uploaded_at   TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS extractions (
    upload_id     TEXT PRIMARY KEY REFERENCES uploads(id) ON DELETE CASCADE,
    payload_json  TEXT NOT NULL,
    extracted_at  TEXT NOT NULL
);
"""


def init_db() -> None:
    """Create tables if they don't exist. Safe to call on every startup."""
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    with _conn() as cx:
        cx.executescript(SCHEMA)


@contextmanager
def _conn():
    """Context-managed sqlite connection. Foreign keys enforced; rows as dicts."""
    cx = sqlite3.connect(DB_PATH)
    cx.row_factory = sqlite3.Row
    cx.execute("PRAGMA foreign_keys = ON")
    try:
        yield cx
        cx.commit()
    finally:
        cx.close()


# ---------------------------------------------------------------------------
# Uploads
# ---------------------------------------------------------------------------


def create_upload(filename: str, stored_path: Path) -> str:
    """Record a new upload. Returns the upload's unique id."""
    upload_id = uuid.uuid4().hex
    with _conn() as cx:
        cx.execute(
            "INSERT INTO uploads (id, filename, stored_path, uploaded_at) VALUES (?, ?, ?, ?)",
            (upload_id, filename, str(stored_path), datetime.utcnow().isoformat()),
        )
    return upload_id


def get_upload(upload_id: str) -> dict[str, Any] | None:
    with _conn() as cx:
        row = cx.execute("SELECT * FROM uploads WHERE id = ?", (upload_id,)).fetchone()
    return dict(row) if row else None


def list_uploads() -> list[dict[str, Any]]:
    with _conn() as cx:
        rows = cx.execute(
            "SELECT * FROM uploads ORDER BY uploaded_at DESC"
        ).fetchall()
    return [dict(r) for r in rows]


# ---------------------------------------------------------------------------
# Extractions
# ---------------------------------------------------------------------------


def save_extraction(upload_id: str, result: ExtractionResult) -> None:
    """Persist the extracted charts/tables as a JSON blob."""
    payload = json.dumps(result.to_dict())
    with _conn() as cx:
        cx.execute(
            """INSERT OR REPLACE INTO extractions (upload_id, payload_json, extracted_at)
               VALUES (?, ?, ?)""",
            (upload_id, payload, result.extracted_at.isoformat()),
        )


def get_extraction(upload_id: str) -> dict[str, Any] | None:
    """Return the extraction payload as a dict (or None if not found)."""
    with _conn() as cx:
        row = cx.execute(
            "SELECT payload_json FROM extractions WHERE upload_id = ?", (upload_id,)
        ).fetchone()
    return json.loads(row["payload_json"]) if row else None
