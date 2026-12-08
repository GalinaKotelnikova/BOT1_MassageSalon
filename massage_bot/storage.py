from __future__ import annotations

import sqlite3
from datetime import datetime, timedelta, timezone
from pathlib import Path
from threading import RLock
from typing import Any


def _utc_now() -> datetime:
    return datetime.now(timezone.utc)


class Storage:
    """SQLite для истории диалогов, лимитов, эскалаций и напоминаний."""

    def __init__(self, path: Path) -> None:
        self.path = Path(path)
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self._lock = RLock()
        self._conn = sqlite3.connect(self.path, check_same_thread=False)
        self._conn.row_factory = sqlite3.Row
        self._init()

    def _init(self) -> None:
        with self._lock, self._conn:
            self._conn.executescript(
                """
                PRAGMA journal_mode=WAL;
                PRAGMA foreign_keys=ON;

                CREATE TABLE IF NOT EXISTS messages (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    peer_id INTEGER NOT NULL,
                    role TEXT NOT NULL,
                    content TEXT NOT NULL,
                    created_at TEXT NOT NULL
                );
                CREATE INDEX IF NOT EXISTS idx_messages_peer
                    ON messages(peer_id, id);

                CREATE TABLE IF NOT EXISTS processed_events (
                    event_id TEXT PRIMARY KEY,
                    created_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS rate_limits (
                    peer_id INTEGER NOT NULL,
                    bucket TEXT NOT NULL,
                    count INTEGER NOT NULL,
                    updated_at TEXT NOT NULL,
                    PRIMARY KEY (peer_id, bucket)
                );
                CREATE INDEX IF NOT EXISTS idx_rate_updated
                    ON rate_limits(updated_at);

                CREATE TABLE IF NOT EXISTS escalations (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    created_at TEXT NOT NULL,
                    reason TEXT NOT NULL,
                    summary TEXT NOT NULL,
                    client_name TEXT NOT NULL,
                    phone TEXT NOT NULL,
                    urgency TEXT NOT NULL,
                    status TEXT NOT NULL DEFAULT 'new'
                );

                CREATE TABLE IF NOT EXISTS reminders (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    booking_id TEXT NOT NULL,
                    peer_id INTEGER NOT NULL,
                    text TEXT NOT NULL,
                    at_utc TEXT NOT NULL,
                    status TEXT NOT NULL DEFAULT 'pending',
                    attempts INTEGER NOT NULL DEFAULT 0,
                    created_at TEXT NOT NULL
                );
                CREATE INDEX IF NOT EXISTS idx_reminders_due
                    ON reminders(status, at_utc);

                CREATE TABLE IF NOT EXISTS consents (
                    peer_id INTEGER PRIMARY KEY,
                    granted_at TEXT NOT NULL
                );
                """
            )

    def close(self) -> None:
        with self._lock:
            self._conn.close()

    # ------------------------------------------------------------------ messages
    def add_message(self, peer_id: int, role: str, content: str) -> None:
        content = (content or "").strip()
        if not content:
            return
        if len(content) > 8000:
            content = content[:7999] + "…"
        with self._lock, self._conn:
            self._conn.execute(
                "INSERT INTO messages(peer_id, role, content, created_at) VALUES(?,?,?,?)",
                (int(peer_id), role, content, _utc_now().isoformat()),
            )

    def get_history(self, peer_id: int, limit: int = 20) -> list[dict[str, str]]:
        with self._lock:
            rows = self._conn.execute(
                "SELECT role, content FROM messages WHERE peer_id=? ORDER BY id DESC LIMIT ?",
                (int(peer_id), int(limit)),
            ).fetchall()
        return [{"role": row["role"], "content": row["content"]} for row in reversed(rows)]

    def clear_history(self, peer_id: int) -> None:
        with self._lock, self._conn:
            self._conn.execute("DELETE FROM messages WHERE peer_id=?", (int(peer_id),))

    # ------------------------------------------------------------------ events
    def mark_event(self, event_id: str) -> bool:
        """True — событие новое; False — уже обрабатывалось (защита от дублей)."""
        if not event_id:
            return True
        with self._lock, self._conn:
            cursor = self._conn.execute(
                "INSERT OR IGNORE INTO processed_events(event_id, created_at) VALUES(?,?)",
                (str(event_id), _utc_now().isoformat()),
            )
            return cursor.rowcount == 1

    # ------------------------------------------------------------------ rate limit
    def consume_rate(self, peer_id: int, per_minute: int, per_day: int) -> tuple[bool, str]:
        now = _utc_now()
        minute_bucket = "M:" + now.strftime("%Y%m%d%H%M")
        day_bucket = "D:" + now.strftime("%Y%m%d")
        cutoff = (now - timedelta(days=3)).isoformat()

        with self._lock, self._conn:
            self._conn.execute("DELETE FROM rate_limits WHERE updated_at < ?", (cutoff,))
            for bucket, limit in ((minute_bucket, per_minute), (day_bucket, per_day)):
                row = self._conn.execute(
                    "SELECT count FROM rate_limits WHERE peer_id=? AND bucket=?",
                    (int(peer_id), bucket),
                ).fetchone()
                if row and int(row["count"]) >= limit:
                    return False, "minute" if bucket.startswith("M:") else "day"
            for bucket, _ in ((minute_bucket, per_minute), (day_bucket, per_day)):
                self._conn.execute(
                    """
                    INSERT INTO rate_limits(peer_id, bucket, count, updated_at)
                    VALUES(?,?,1,?)
                    ON CONFLICT(peer_id, bucket) DO UPDATE SET
                        count = count + 1,
                        updated_at = excluded.updated_at
                    """,
                    (int(peer_id), bucket, now.isoformat()),
                )
        return True, ""

    # ------------------------------------------------------------------ escalations
    def add_escalation(
        self,
        *,
        reason: str,
        summary: str,
        client_name: str,
        phone: str,
        urgency: str,
    ) -> int:
        with self._lock, self._conn:
            cursor = self._conn.execute(
                """
                INSERT INTO escalations(created_at, reason, summary, client_name, phone, urgency)
                VALUES(?,?,?,?,?,?)
                """,
                (
                    _utc_now().isoformat(),
                    reason[:500],
                    summary[:4000],
                    client_name[:200],
                    phone[:40],
                    urgency[:40],
                ),
            )
            return int(cursor.lastrowid)

    # ------------------------------------------------------------------ reminders
    def add_reminder(self, booking_id: str, peer_id: int, text: str, at_utc: datetime) -> int:
        with self._lock, self._conn:
            cursor = self._conn.execute(
                """
                INSERT INTO reminders(booking_id, peer_id, text, at_utc, created_at)
                VALUES(?,?,?,?,?)
                """,
                (
                    str(booking_id),
                    int(peer_id),
                    text[:4000],
                    at_utc.astimezone(timezone.utc).isoformat(),
                    _utc_now().isoformat(),
                ),
            )
            return int(cursor.lastrowid)

    def due_reminders(self, now_utc: datetime | None = None) -> list[dict[str, Any]]:
        moment = (now_utc or _utc_now()).astimezone(timezone.utc).isoformat()
        with self._lock:
            rows = self._conn.execute(
                "SELECT * FROM reminders WHERE status='pending' AND at_utc<=? ORDER BY at_utc LIMIT 50",
                (moment,),
            ).fetchall()
        return [dict(row) for row in rows]

    def mark_reminder(self, reminder_id: int, status: str) -> None:
        with self._lock, self._conn:
            self._conn.execute(
                "UPDATE reminders SET status=?, attempts=attempts+1 WHERE id=?",
                (status[:30], int(reminder_id)),
            )

    def cancel_reminders(self, booking_id: str) -> None:
        with self._lock, self._conn:
            self._conn.execute(
                "UPDATE reminders SET status='cancelled' WHERE booking_id=? AND status='pending'",
                (str(booking_id),),
            )

    # ------------------------------------------------------------------ retention
    def prune_old_data(self, message_days: int = 90, event_days: int = 30) -> None:
        """Удаляет устаревшие истории и служебные события (минимизация данных)."""
        now = _utc_now()
        message_cutoff = (now - timedelta(days=message_days)).isoformat()
        event_cutoff = (now - timedelta(days=event_days)).isoformat()
        reminder_cutoff = (now - timedelta(days=message_days)).isoformat()
        escalation_cutoff = (now - timedelta(days=365)).isoformat()
        with self._lock, self._conn:
            self._conn.execute("DELETE FROM messages WHERE created_at < ?", (message_cutoff,))
            self._conn.execute("DELETE FROM processed_events WHERE created_at < ?", (event_cutoff,))
            self._conn.execute(
                "DELETE FROM reminders WHERE created_at < ? AND status IN ('sent','failed','expired','cancelled')",
                (reminder_cutoff,),
            )
            self._conn.execute("DELETE FROM consents WHERE granted_at < ?", (message_cutoff,))
            self._conn.execute("DELETE FROM escalations WHERE created_at < ?", (escalation_cutoff,))

    # ------------------------------------------------------------------ consent
    def grant_consent(self, peer_id: int) -> None:
        with self._lock, self._conn:
            self._conn.execute(
                """
                INSERT INTO consents(peer_id, granted_at) VALUES(?,?)
                ON CONFLICT(peer_id) DO UPDATE SET granted_at = excluded.granted_at
                """,
                (int(peer_id), _utc_now().isoformat()),
            )

    def revoke_consent(self, peer_id: int) -> None:
        with self._lock, self._conn:
            self._conn.execute("DELETE FROM consents WHERE peer_id=?", (int(peer_id),))

    def has_recent_consent(self, peer_id: int, minutes: int = 120) -> bool:
        with self._lock:
            row = self._conn.execute(
                "SELECT granted_at FROM consents WHERE peer_id=?",
                (int(peer_id),),
            ).fetchone()
        if not row:
            return False
        try:
            granted = datetime.fromisoformat(str(row["granted_at"]))
        except (TypeError, ValueError):
            return False
        if granted.tzinfo is None:
            granted = granted.replace(tzinfo=timezone.utc)
        return _utc_now() - granted <= timedelta(minutes=minutes)
