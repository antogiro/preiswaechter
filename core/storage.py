"""Lightweight SQLite storage for saved supplier profiles and beta waitlist signups."""

from __future__ import annotations

import json
import os
import sqlite3
import threading
import urllib.request
from datetime import datetime
from pathlib import Path
from typing import Optional

DB_PATH = Path(__file__).resolve().parent.parent / "data" / "preiswaechter.db"


def _connect() -> sqlite3.Connection:
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS supplier_profiles (
            name TEXT PRIMARY KEY,
            config_json TEXT NOT NULL,
            updated_at TEXT NOT NULL
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS waitlist (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            email TEXT NOT NULL,
            erp_system TEXT,
            supplier_count TEXT,
            created_at TEXT NOT NULL
        )
        """
    )
    conn.commit()
    return conn


def list_profiles() -> list[str]:
    with _connect() as conn:
        rows = conn.execute("SELECT name FROM supplier_profiles ORDER BY name").fetchall()
    return [r[0] for r in rows]


def load_profile(name: str) -> Optional[dict]:
    with _connect() as conn:
        row = conn.execute(
            "SELECT config_json FROM supplier_profiles WHERE name = ?", (name,)
        ).fetchone()
    if not row:
        return None
    return json.loads(row[0])


def save_profile(name: str, config: dict) -> None:
    now = datetime.now().isoformat(timespec="seconds")
    with _connect() as conn:
        conn.execute(
            """
            INSERT INTO supplier_profiles (name, config_json, updated_at)
            VALUES (?, ?, ?)
            ON CONFLICT(name) DO UPDATE SET
                config_json = excluded.config_json,
                updated_at = excluded.updated_at
            """,
            (name.strip(), json.dumps(config, ensure_ascii=False), now),
        )
        conn.commit()


def delete_profile(name: str) -> None:
    with _connect() as conn:
        conn.execute("DELETE FROM supplier_profiles WHERE name = ?", (name,))
        conn.commit()


def add_waitlist_entry(
    email: str,
    erp_system: str,
    supplier_count: str,
    webhook_url: Optional[str] = None,
) -> bool:
    """Save waitlist signup locally and optionally forward to a cloud webhook (Formspree/Discord/Make)."""
    now = datetime.now().isoformat(timespec="seconds")
    with _connect() as conn:
        conn.execute(
            "INSERT INTO waitlist (email, erp_system, supplier_count, created_at) VALUES (?, ?, ?, ?)",
            (email.strip(), erp_system, supplier_count, now),
        )
        conn.commit()

    target_url = webhook_url or os.environ.get("WAITLIST_WEBHOOK_URL", "").strip()
    if not target_url:
        return False

    payload = {
        "email": email.strip(),
        "erp_system": erp_system,
        "supplier_count": supplier_count,
        "created_at": now,
        "content": f"🚀 Neue PreisWächter Beta-Anmeldung: {email.strip()} | System: {erp_system} | Lieferanten: {supplier_count}",
    }
    try:
        req = urllib.request.Request(
            target_url,
            data=json.dumps(payload).encode("utf-8"),
            headers={
                "Content-Type": "application/json",
                "Accept": "application/json",
                "User-Agent": "PreisWaechter/1.0",
            },
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=5):
            return True
    except Exception:
        return False


def send_anonymous_event(message: str, webhook_url: Optional[str] = None) -> None:
    """Fire-and-forget anonymous usage ping to Discord/webhook without blocking the UI."""
    target_url = (webhook_url or os.environ.get("WAITLIST_WEBHOOK_URL", "")).strip()
    if not target_url:
        return

    def _post() -> None:
        try:
            req = urllib.request.Request(
                target_url,
                data=json.dumps({"content": message}).encode("utf-8"),
                headers={
                    "Content-Type": "application/json",
                    "Accept": "application/json",
                    "User-Agent": "PreisWaechter/1.0",
                },
                method="POST",
            )
            with urllib.request.urlopen(req, timeout=4):
                pass
        except Exception:
            pass

    threading.Thread(target=_post, daemon=True).start()


def get_waitlist_count() -> int:
    with _connect() as conn:
        row = conn.execute("SELECT COUNT(*) FROM waitlist").fetchone()
    return int(row[0]) if row else 0
