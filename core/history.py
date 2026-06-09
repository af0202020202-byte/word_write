"""持久化模块：SQLite 记录工具调用历史与工作总结"""
import json
import sqlite3
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional


class HistoryManager:
    """历史记录管理器（SQLite）"""

    def __init__(self, db_path: str = ""):
        if db_path:
            self.db_path = Path(db_path)
        else:
            self.db_path = Path(__file__).resolve().parent.parent / "data" / "history.db"
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self.conn = sqlite3.connect(str(self.db_path), check_same_thread=False)
        self.conn.row_factory = sqlite3.Row
        self._init_db()

    # ── 建表 ──────────────────────────────────────────────

    def _init_db(self):
        self.conn.executescript("""
            CREATE TABLE IF NOT EXISTS tool_calls (
                id          INTEGER PRIMARY KEY AUTOINCREMENT,
                session_id  TEXT    NOT NULL,
                tool_name   TEXT    NOT NULL,
                tool_args   TEXT,
                result      TEXT,
                created_at  TEXT    NOT NULL DEFAULT (datetime('now','localtime'))
            );

            CREATE TABLE IF NOT EXISTS work_summaries (
                id              INTEGER PRIMARY KEY AUTOINCREMENT,
                session_id      TEXT    NOT NULL,
                document_title  TEXT,
                document_path   TEXT,
                section_count   INTEGER DEFAULT 0,
                plan_snapshot   TEXT,
                created_at      TEXT    NOT NULL DEFAULT (datetime('now','localtime'))
            );

            CREATE INDEX IF NOT EXISTS idx_tool_calls_session ON tool_calls(session_id);
            CREATE INDEX IF NOT EXISTS idx_work_summaries_session ON work_summaries(session_id);
        """)
        self.conn.commit()

    # ── 工具调用记录 ───────────────────────────────────────

    def add_tool_call(
        self,
        session_id: str,
        tool_name: str,
        tool_args: Optional[Dict[str, Any]] = None,
        result: Optional[str] = None,
    ):
        self.conn.execute(
            "INSERT INTO tool_calls (session_id, tool_name, tool_args, result) VALUES (?, ?, ?, ?)",
            (session_id, tool_name, json.dumps(tool_args, ensure_ascii=False) if tool_args else None, result),
        )
        self.conn.commit()

    def get_tool_calls(self, session_id: str, limit: int = 50) -> List[Dict]:
        cur = self.conn.execute(
            "SELECT * FROM tool_calls WHERE session_id = ? ORDER BY id DESC LIMIT ?",
            (session_id, limit),
        )
        return [dict(r) for r in cur.fetchall()]

    # ── 工作总结 ───────────────────────────────────────────

    def add_work_summary(
        self,
        session_id: str,
        document_title: str,
        document_path: str = "",
        section_count: int = 0,
        plan_snapshot: Optional[str] = None,
    ):
        self.conn.execute(
            """INSERT INTO work_summaries
               (session_id, document_title, document_path, section_count, plan_snapshot)
               VALUES (?, ?, ?, ?, ?)""",
            (session_id, document_title, document_path, section_count, plan_snapshot),
        )
        self.conn.commit()

    def get_recent_work(self, limit: int = 5) -> List[Dict]:
        cur = self.conn.execute(
            "SELECT * FROM work_summaries ORDER BY id DESC LIMIT ?",
            (limit,),
        )
        return [dict(r) for r in cur.fetchall()]

    def get_work_summary(self, work_id: int) -> Optional[Dict]:
        cur = self.conn.execute(
            "SELECT * FROM work_summaries WHERE id = ?", (work_id,)
        )
        row = cur.fetchone()
        return dict(row) if row else None

    # ── 工具 ───────────────────────────────────────────────

    def generate_session_id(self) -> str:
        return datetime.now().strftime("%Y%m%d_%H%M%S")

    def close(self):
        self.conn.close()
