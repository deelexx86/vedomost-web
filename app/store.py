# -*- coding: utf-8 -*-
"""
Хранилище данных приложения: SQLite.

Накапливает данные вызывных листов по месяцам. Каждый день/павильон хранится
одной записью (upsert при повторной загрузке файла за тот же день).
Ручные корректировки (overrides) хранятся отдельно и перекрывают автомат.
"""
from __future__ import annotations

import json
import os
import sqlite3
import threading
from datetime import datetime
from typing import Optional

_LOCK = threading.Lock()

_SCHEMA = """
CREATE TABLE IF NOT EXISTS days (
  month TEXT NOT NULL,            -- '2026-10'
  date TEXT NOT NULL,             -- '2026-10-01'
  pavilion INTEGER NOT NULL,      -- 1 или 2
  source_file TEXT,
  doc_desc TEXT,
  parsed_at TEXT,
  result_json TEXT,               -- DayResult.to_dict()
  events_json TEXT,               -- список событий расписания (для UI)
  PRIMARY KEY (month, date, pavilion)
);
CREATE TABLE IF NOT EXISTS overrides (
  month TEXT NOT NULL,
  sheet TEXT NOT NULL,            -- 'АСБ-1' или 'АСБ-2'
  row_name TEXT NOT NULL,
  date TEXT NOT NULL,             -- '2026-10-01' или '__shift__' для строки смены
  minutes INTEGER,
  note TEXT,
  updated_at TEXT,
  PRIMARY KEY (month, sheet, row_name, date)
);
CREATE TABLE IF NOT EXISTS row_order (
  month TEXT NOT NULL,
  sheet TEXT NOT NULL,
  row_name TEXT NOT NULL,
  pos INTEGER NOT NULL,
  PRIMARY KEY (month, sheet, row_name)
);
CREATE TABLE IF NOT EXISTS history (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  ts TEXT, month TEXT, date TEXT, pavilion INTEGER,
  source_file TEXT, action TEXT, detail TEXT
);
"""


class Store:
    def __init__(self, path: str):
        self.path = path
        os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
        self._conn = sqlite3.connect(path, check_same_thread=False)
        self._conn.row_factory = sqlite3.Row
        with _LOCK:
            self._conn.executescript(_SCHEMA)
            self._conn.commit()

    def close(self):
        self._conn.close()

    # ------------------------------------------------------------------ days
    def upsert_day(self, month: str, date_iso: str, pavilion: int, source_file: str,
                   doc_desc: Optional[str], result: dict, events: list):
        with _LOCK:
            self._conn.execute(
                """INSERT INTO days (month, date, pavilion, source_file, doc_desc, parsed_at, result_json, events_json)
                   VALUES (?,?,?,?,?,?,?,?)
                   ON CONFLICT(month, date, pavilion) DO UPDATE SET
                     source_file=excluded.source_file, doc_desc=excluded.doc_desc,
                     parsed_at=excluded.parsed_at, result_json=excluded.result_json,
                     events_json=excluded.events_json""",
                (month, date_iso, pavilion, source_file, doc_desc,
                 datetime.now().isoformat(timespec="seconds"),
                 json.dumps(result, ensure_ascii=False), json.dumps(events, ensure_ascii=False)))
            self._conn.execute(
                "INSERT INTO history (ts, month, date, pavilion, source_file, action, detail) VALUES (?,?,?,?,?,?,?)",
                (datetime.now().isoformat(timespec="seconds"), month, date_iso, pavilion,
                 source_file, "upsert", json.dumps(result.get("row_minutes", {}), ensure_ascii=False)))
            self._conn.commit()

    def delete_day(self, month: str, date_iso: str, pavilion: Optional[int] = None):
        with _LOCK:
            if pavilion is None:
                self._conn.execute("DELETE FROM days WHERE month=? AND date=?", (month, date_iso))
            else:
                self._conn.execute("DELETE FROM days WHERE month=? AND date=? AND pavilion=?",
                                   (month, date_iso, pavilion))
            self._conn.execute(
                "INSERT INTO history (ts, month, date, pavilion, source_file, action, detail) VALUES (?,?,?,?,?,?,?)",
                (datetime.now().isoformat(timespec="seconds"), month, date_iso, pavilion,
                 None, "delete", ""))
            self._conn.commit()

    def list_days(self, month: str) -> list[dict]:
        rows = self._conn.execute(
            "SELECT * FROM days WHERE month=? ORDER BY date, pavilion", (month,)).fetchall()
        out = []
        for r in rows:
            out.append({
                "date": r["date"], "pavilion": r["pavilion"], "source_file": r["source_file"],
                "doc_desc": r["doc_desc"], "parsed_at": r["parsed_at"],
                "result": json.loads(r["result_json"]) if r["result_json"] else None,
            })
        return out

    def list_months(self) -> list[dict]:
        rows = self._conn.execute(
            """SELECT month, COUNT(DISTINCT date) AS days, MIN(parsed_at) AS first_seen,
                      MAX(parsed_at) AS last_seen
               FROM days GROUP BY month ORDER BY month DESC""").fetchall()
        return [dict(r) for r in rows]

    def get_day(self, month: str, date_iso: str, pavilion: int) -> Optional[dict]:
        r = self._conn.execute("SELECT * FROM days WHERE month=? AND date=? AND pavilion=?",
                               (month, date_iso, pavilion)).fetchone()
        if r is None:
            return None
        return {"date": r["date"], "pavilion": r["pavilion"], "source_file": r["source_file"],
                "doc_desc": r["doc_desc"], "parsed_at": r["parsed_at"],
                "result": json.loads(r["result_json"]) if r["result_json"] else None,
                "events": json.loads(r["events_json"]) if r["events_json"] else []}

    # ------------------------------------------------------------- overrides
    def set_override(self, month: str, sheet: str, row_name: str, date_iso: str,
                     minutes: Optional[int], note: str = ""):
        with _LOCK:
            if minutes is None:
                self._conn.execute(
                    "DELETE FROM overrides WHERE month=? AND sheet=? AND row_name=? AND date=?",
                    (month, sheet, row_name, date_iso))
            else:
                self._conn.execute(
                    """INSERT INTO overrides (month, sheet, row_name, date, minutes, note, updated_at)
                       VALUES (?,?,?,?,?,?,?)
                       ON CONFLICT(month, sheet, row_name, date) DO UPDATE SET
                         minutes=excluded.minutes, note=excluded.note, updated_at=excluded.updated_at""",
                    (month, sheet, row_name, date_iso, minutes, note,
                     datetime.now().isoformat(timespec="seconds")))
            self._conn.commit()

    def list_overrides(self, month: str) -> list[dict]:
        rows = self._conn.execute("SELECT * FROM overrides WHERE month=?", (month,)).fetchall()
        return [dict(r) for r in rows]

    # ------------------------------------------------------------- row_order
    def get_row_order(self, month: str, sheet: str) -> list[str]:
        rows = self._conn.execute(
            "SELECT row_name FROM row_order WHERE month=? AND sheet=? ORDER BY pos", (month, sheet)).fetchall()
        return [r["row_name"] for r in rows]

    def set_row_order(self, month: str, sheet: str, names: list[str]):
        with _LOCK:
            self._conn.execute("DELETE FROM row_order WHERE month=? AND sheet=?", (month, sheet))
            self._conn.executemany(
                "INSERT INTO row_order (month, sheet, row_name, pos) VALUES (?,?,?,?)",
                [(month, sheet, n, i) for i, n in enumerate(names)])
            self._conn.commit()

    # ---------------------------------------------------------------- history
    def list_history(self, month: Optional[str] = None, limit: int = 200) -> list[dict]:
        if month:
            rows = self._conn.execute(
                "SELECT * FROM history WHERE month=? ORDER BY id DESC LIMIT ?", (month, limit)).fetchall()
        else:
            rows = self._conn.execute("SELECT * FROM history ORDER BY id DESC LIMIT ?", (limit,)).fetchall()
        return [dict(r) for r in rows]