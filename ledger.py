# -*- coding: utf-8 -*-
"""
ledger.py —— 本地台账（SQLite 单文件）

三张表，各管一件事：
- mail_log    这封邮件处理过没有（message_id 主键）
- attach_log  这个附件解析成没成（sha256 唯一）
- run_log     这一轮跑了多久、抓到多少

幂等靠两道判据：Message-ID 标识邮件、SHA256 标识附件内容，任一命中即视为已处理。
"""
from __future__ import annotations

import sqlite3
import threading
from datetime import datetime
from pathlib import Path

_SCHEMA = """
CREATE TABLE IF NOT EXISTS mail_log (
  message_id  TEXT PRIMARY KEY,
  subject     TEXT,
  sender      TEXT,
  received_at TEXT,
  attach_cnt  INTEGER,
  status      TEXT,
  created_at  TEXT DEFAULT (datetime('now','localtime'))
);

CREATE TABLE IF NOT EXISTS attach_log (
  id           INTEGER PRIMARY KEY AUTOINCREMENT,
  sha256       TEXT NOT NULL UNIQUE,
  message_id   TEXT NOT NULL,
  file_name    TEXT,
  local_path   TEXT,
  parse_status TEXT,
  error        TEXT,
  row_cnt      INTEGER,
  created_at   TEXT DEFAULT (datetime('now','localtime'))
);

CREATE TABLE IF NOT EXISTS run_log (
  run_id     INTEGER PRIMARY KEY AUTOINCREMENT,
  started_at TEXT,
  finished_at TEXT,
  mail_cnt   INTEGER,
  attach_cnt INTEGER,
  row_cnt    INTEGER,
  bad_cnt    INTEGER,
  result     TEXT,
  detail     TEXT
);

CREATE INDEX IF NOT EXISTS idx_attach_msg ON attach_log(message_id);
CREATE INDEX IF NOT EXISTS idx_run_time ON run_log(started_at);

CREATE TABLE IF NOT EXISTS reply_log (
  message_id TEXT PRIMARY KEY,
  to_addr    TEXT,
  subject    TEXT,
  status     TEXT,
  error      TEXT,
  created_at TEXT DEFAULT (datetime('now','localtime'))
);
"""


class Ledger:
    """台账读写。内部加锁，界面线程与采集线程共用一个实例也安全。"""

    def __init__(self, db_path: str | Path):
        self.db_path = Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self._lock = threading.Lock()
        self._init_schema()

    # ------------------------------------------------------------ 基础
    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(str(self.db_path), timeout=15)
        conn.row_factory = sqlite3.Row
        return conn

    def _init_schema(self) -> None:
        with self._lock, self._connect() as conn:
            conn.executescript(_SCHEMA)

    # ------------------------------------------------------------ 查询
    def is_message_done(self, message_id: str) -> bool:
        if not message_id:
            return False
        with self._lock, self._connect() as conn:
            row = conn.execute(
                "SELECT 1 FROM mail_log WHERE message_id = ? LIMIT 1", (message_id,)
            ).fetchone()
        return row is not None

    def is_attach_done(self, sha256: str) -> bool:
        if not sha256:
            return False
        with self._lock, self._connect() as conn:
            row = conn.execute(
                "SELECT 1 FROM attach_log WHERE sha256 = ? LIMIT 1", (sha256,)
            ).fetchone()
        return row is not None

    def count_attach(self) -> int:
        with self._lock, self._connect() as conn:
            row = conn.execute("SELECT COUNT(*) AS c FROM attach_log").fetchone()
        return int(row["c"]) if row else 0

    # ------------------------------------------------------------ 写入
    def add_mail(self, message_id: str, subject: str, sender: str,
                 received_at: str, attach_cnt: int, status: str) -> None:
        with self._lock, self._connect() as conn:
            conn.execute(
                """INSERT OR REPLACE INTO mail_log
                   (message_id, subject, sender, received_at, attach_cnt, status)
                   VALUES (?, ?, ?, ?, ?, ?)""",
                (message_id, subject, sender, received_at, attach_cnt, status),
            )

    def add_attach(self, sha256: str, message_id: str, file_name: str,
                   local_path: str, parse_status: str = "pending") -> None:
        with self._lock, self._connect() as conn:
            conn.execute(
                """INSERT OR IGNORE INTO attach_log
                   (sha256, message_id, file_name, local_path, parse_status)
                   VALUES (?, ?, ?, ?, ?)""",
                (sha256, message_id, file_name, local_path, parse_status),
            )

    def update_attach(self, sha256: str, parse_status: str,
                      error: str = "", row_cnt: int = 0) -> None:
        with self._lock, self._connect() as conn:
            conn.execute(
                """UPDATE attach_log
                   SET parse_status = ?, error = ?, row_cnt = ?
                   WHERE sha256 = ?""",
                (parse_status, error[:1000], row_cnt, sha256),
            )

    def add_run(self, started_at: str, mail_cnt: int, attach_cnt: int,
                row_cnt: int, bad_cnt: int, result: str, detail: str = "") -> int:
        with self._lock, self._connect() as conn:
            cur = conn.execute(
                """INSERT INTO run_log
                   (started_at, finished_at, mail_cnt, attach_cnt, row_cnt, bad_cnt, result, detail)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
                (started_at, datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                 mail_cnt, attach_cnt, row_cnt, bad_cnt, result, detail[:1000]),
            )
            return int(cur.lastrowid or 0)

    # ------------------------------------------------------------ 巡检用
    def recent_runs(self, limit: int = 30) -> list[dict]:
        with self._lock, self._connect() as conn:
            rows = conn.execute(
                """SELECT run_id, started_at, finished_at, mail_cnt, attach_cnt,
                          row_cnt, bad_cnt, result
                   FROM run_log ORDER BY run_id DESC LIMIT ?""", (limit,)
            ).fetchall()
        return [dict(r) for r in rows]

    def known_attach_paths(self) -> list[str]:
        """归档目录里已经登记过的附件路径，重建清单时用于判断来源。"""
        with self._lock, self._connect() as conn:
            rows = conn.execute(
                "SELECT local_path FROM attach_log WHERE parse_status = 'ok'"
            ).fetchall()
        return [r["local_path"] for r in rows if r["local_path"]]

    def is_replied(self, message_id: str) -> bool:
        """这封邮件是否已经自动回复过（成功过就不再发，避免对方收到两封）。"""
        if not message_id:
            return False
        with self._lock, self._connect() as conn:
            row = conn.execute(
                "SELECT status FROM reply_log WHERE message_id = ?", (message_id,)
            ).fetchone()
        return bool(row and row["status"] == "ok")

    def add_reply(self, message_id: str, to_addr: str, subject: str,
                  status: str, error: str = "") -> None:
        """记一笔回复。失败也记，方便事后查为什么没发出去。"""
        if not message_id:
            return
        with self._lock, self._connect() as conn:
            conn.execute(
                """INSERT OR REPLACE INTO reply_log
                   (message_id, to_addr, subject, status, error)
                   VALUES (?, ?, ?, ?, ?)""",
                (message_id, to_addr, subject, status, error),
            )

    def reply_count(self) -> int:
        with self._lock, self._connect() as conn:
            row = conn.execute(
                "SELECT COUNT(*) AS n FROM reply_log WHERE status = 'ok'"
            ).fetchone()
        return int(row["n"]) if row else 0

    def lookup_attach(self, local_path: str) -> dict | None:
        """按归档路径反查来源邮件信息。

        重建清单时没有邮件上下文，靠这条路把发件人、主题、收信时间还原回来，
        而不是拿「年 / 月」这种目录名冒充供应商。
        """
        if not local_path:
            return None
        with self._lock, self._connect() as conn:
            row = conn.execute(
                "SELECT a.file_name AS file_name, m.sender AS sender, "
                "       m.subject AS subject, m.received_at AS received_at "
                "  FROM attach_log a LEFT JOIN mail_log m ON m.message_id = a.message_id "
                " WHERE a.local_path = ?", (str(local_path),)
            ).fetchone()
        if not row:
            return None
        return {"file_name": row["file_name"] or "", "sender": row["sender"] or "",
                "subject": row["subject"] or "", "received_at": row["received_at"] or ""}

    def clear_all(self) -> None:
        """清空台账（界面需二次确认后调用）。"""
        with self._lock, self._connect() as conn:
            conn.execute("DELETE FROM attach_log")
            conn.execute("DELETE FROM mail_log")
            conn.execute("DELETE FROM run_log")
