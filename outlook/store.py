"""Local SQLite state: collected messages, per-thread analyses, run bookkeeping."""
from __future__ import annotations

import json
import sqlite3

SCHEMA = """
CREATE TABLE IF NOT EXISTS messages (
  entry_id        TEXT PRIMARY KEY,
  conversation_id TEXT NOT NULL,
  topic           TEXT,
  folder          TEXT,
  mode            TEXT,      -- analyze | count_only | context
  weight          INTEGER,
  vip             INTEGER,
  received        TEXT,      -- local time, 'YYYY-MM-DD HH:MM:SS'
  sender_name     TEXT,
  sender_addr     TEXT,
  to_me           INTEGER,
  cc_me           INTEGER,
  from_me         INTEGER,
  importance      INTEGER,
  is_meeting      INTEGER,
  subject         TEXT,
  body            TEXT
);
CREATE INDEX IF NOT EXISTS idx_msg_conv     ON messages(conversation_id);
CREATE INDEX IF NOT EXISTS idx_msg_received ON messages(received);

CREATE TABLE IF NOT EXISTS threads (
  conversation_id  TEXT PRIMARY KEY,
  analyzed_through TEXT,     -- newest message time included in the last analysis
  analyzed_at      TEXT,
  analysis         TEXT      -- JSON from the model
);

CREATE TABLE IF NOT EXISTS meta (key TEXT PRIMARY KEY, value TEXT);
"""


class Store:
    def __init__(self, path: str) -> None:
        self.db = sqlite3.connect(path)
        self.db.row_factory = sqlite3.Row
        self.db.executescript(SCHEMA)

    def close(self) -> None:
        self.db.close()

    # ---------- meta ----------
    def get_meta(self, key: str, default: str | None = None) -> str | None:
        row = self.db.execute("SELECT value FROM meta WHERE key=?", (key,)).fetchone()
        return row["value"] if row else default

    def set_meta(self, key: str, value: str) -> None:
        self.db.execute("INSERT OR REPLACE INTO meta(key, value) VALUES (?, ?)", (key, value))
        self.db.commit()

    # ---------- messages ----------
    def add_message(self, rec: dict) -> bool:
        cols = ", ".join(rec)
        marks = ", ".join("?" for _ in rec)
        cur = self.db.execute(
            f"INSERT OR IGNORE INTO messages ({cols}) VALUES ({marks})", tuple(rec.values())
        )
        return cur.rowcount > 0

    def commit(self) -> None:
        self.db.commit()

    def thread_messages(self, conversation_id: str, limit: int) -> list[dict]:
        rows = self.db.execute(
            "SELECT * FROM messages WHERE conversation_id=? ORDER BY received DESC LIMIT ?",
            (conversation_id, limit),
        ).fetchall()
        return [dict(r) for r in reversed(rows)]

    # ---------- threads ----------
    def threads_needing_analysis(self, window_start: str) -> list[tuple[str, str]]:
        """Threads with a message in the window from someone else in an 'analyze'
        folder, whose newest message is newer than the last analysis."""
        rows = self.db.execute(
            """
            SELECT t.conversation_id, t.newest
            FROM (
              SELECT conversation_id, MAX(received) AS newest,
                     SUM(CASE WHEN mode='analyze' AND from_me=0 THEN 1 ELSE 0 END) AS inbound
              FROM messages WHERE received >= ?
              GROUP BY conversation_id
            ) t
            LEFT JOIN threads th ON th.conversation_id = t.conversation_id
            WHERE t.inbound > 0
              AND (th.analyzed_through IS NULL OR th.analyzed_through < t.newest)
            ORDER BY t.newest DESC
            """,
            (window_start,),
        ).fetchall()
        return [(r["conversation_id"], r["newest"]) for r in rows]

    def save_analysis(self, conversation_id: str, through: str, analyzed_at: str, analysis: dict) -> None:
        self.db.execute(
            "INSERT OR REPLACE INTO threads(conversation_id, analyzed_through, analyzed_at, analysis)"
            " VALUES (?, ?, ?, ?)",
            (conversation_id, through, analyzed_at, json.dumps(analysis)),
        )
        self.db.commit()

    def threads_for_digest(self, window_start: str) -> list[dict]:
        """Every analyzed thread with activity since window_start, plus thread facts."""
        rows = self.db.execute(
            """
            SELECT th.conversation_id, th.analysis, th.analyzed_at,
                   MAX(m.received)                         AS newest,
                   MAX(CASE WHEN m.mode='analyze' THEN m.weight ELSE 0 END) AS weight,
                   MAX(m.vip)                              AS vip,
                   MAX(m.to_me)                            AS to_me,
                   MAX(CASE WHEN m.importance=2 THEN 1 ELSE 0 END) AS high_importance,
                   GROUP_CONCAT(DISTINCT CASE WHEN m.mode='analyze' THEN m.folder END) AS folders
            FROM threads th JOIN messages m ON m.conversation_id = th.conversation_id
            GROUP BY th.conversation_id
            HAVING MAX(m.received) >= ?
            """,
            (window_start,),
        ).fetchall()
        out = []
        for r in rows:
            d = dict(r)
            d["analysis"] = json.loads(d["analysis"])
            last = self.db.execute(
                "SELECT topic, sender_name, from_me FROM messages WHERE conversation_id=?"
                " ORDER BY received DESC LIMIT 1",
                (d["conversation_id"],),
            ).fetchone()
            d["topic"] = last["topic"]
            d["last_sender"] = "you" if last["from_me"] else last["sender_name"]
            out.append(d)
        return out

    def count_only_counts(self, since: str) -> list[tuple[str, int, int]]:
        rows = self.db.execute(
            """
            SELECT folder, COUNT(*) AS n, SUM(CASE WHEN importance=2 THEN 1 ELSE 0 END) AS high
            FROM messages WHERE mode='count_only' AND received >= ?
            GROUP BY folder ORDER BY n DESC
            """,
            (since,),
        ).fetchall()
        return [(r["folder"], r["n"], r["high"]) for r in rows]

    def prune(self, before: str) -> None:
        """Drop message bodies older than the retention window to keep the DB small."""
        self.db.execute("UPDATE messages SET body='' WHERE received < ?", (before,))
        self.db.commit()
