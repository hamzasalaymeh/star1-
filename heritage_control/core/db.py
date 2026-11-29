# -*- coding: utf-8 -*-
"""قاعدة بيانات SQLite محلية لتتبع الجلسات وسجل كل مبنى عبر جميع الأتمتات."""
import os
import sqlite3
from datetime import datetime

DB_FILE = os.path.join(os.path.expanduser("~"), ".heritage_control_history.db")


def _conn():
    c = sqlite3.connect(DB_FILE)
    c.execute("""
        CREATE TABLE IF NOT EXISTS sessions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            plugin_id TEXT NOT NULL,
            plugin_title TEXT NOT NULL,
            started_at TEXT NOT NULL,
            finished_at TEXT NOT NULL,
            state TEXT NOT NULL,
            total INTEGER DEFAULT 0,
            done INTEGER DEFAULT 0,
            failed INTEGER DEFAULT 0,
            skipped INTEGER DEFAULT 0,
            duration_sec INTEGER DEFAULT 0
        )
    """)
    c.execute("""
        CREATE TABLE IF NOT EXISTS building_events (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            session_id INTEGER,
            plugin_id TEXT NOT NULL,
            plugin_title TEXT NOT NULL,
            code TEXT NOT NULL,
            status TEXT NOT NULL,
            detail TEXT,
            ts TEXT NOT NULL
        )
    """)
    c.execute("CREATE INDEX IF NOT EXISTS idx_b_code ON building_events(code)")
    c.commit()
    return c


def record_session(plugin_id, plugin_title, started_at, state, stats, building_rows=None):
    """يحفظ ملخص الجلسة وأحداث المباني (إن وُجدت) في SQLite."""
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    try:
        with _conn() as c:
            cur = c.execute(
                """INSERT INTO sessions
                   (plugin_id, plugin_title, started_at, finished_at, state,
                    total, done, failed, skipped, duration_sec)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                (
                    plugin_id, plugin_title, started_at, now, state,
                    int(stats.get("total", 0)), int(stats.get("done", 0)),
                    int(stats.get("failed", 0)), int(stats.get("skipped", 0)),
                    int(stats.get("elapsed", 0)),
                ),
            )
            sid = cur.lastrowid
            if building_rows:
                c.executemany(
                    """INSERT INTO building_events
                       (session_id, plugin_id, plugin_title, code, status, detail, ts)
                       VALUES (?, ?, ?, ?, ?, ?, ?)""",
                    [(sid, plugin_id, plugin_title, r["code"], r["status"], r.get("detail", ""), now)
                     for r in building_rows],
                )
            c.commit()
            return sid
    except Exception:
        return None


def get_last_runs():
    """يرجّع قاموس {plugin_id: {...}} لآخر تشغيل لكل أتمتة."""
    out = {}
    try:
        with _conn() as c:
            rows = c.execute(
                """SELECT plugin_id, finished_at, state, done, failed, total, duration_sec
                   FROM sessions ORDER BY id DESC LIMIT 200"""
            ).fetchall()
        for pid, fin, st, dn, fl, tot, dur in rows:
            if pid not in out:
                out[pid] = {
                    "finished_at": fin, "state": st, "done": dn,
                    "failed": fl, "total": tot, "duration_sec": dur,
                }
    except Exception:
        pass
    return out


def get_analytics():
    """إحصائيات عامة + آخر 30 جلسة."""
    res = {"sessions": 0, "done": 0, "failed": 0, "duration_sec": 0, "recent": []}
    try:
        with _conn() as c:
            row = c.execute(
                "SELECT COUNT(*), COALESCE(SUM(done),0), COALESCE(SUM(failed),0), COALESCE(SUM(duration_sec),0) FROM sessions"
            ).fetchone()
            if row:
                res["sessions"], res["done"], res["failed"], res["duration_sec"] = row
            recent = c.execute(
                """SELECT plugin_title, started_at, state, total, done, failed, duration_sec
                   FROM sessions ORDER BY id DESC LIMIT 30"""
            ).fetchall()
            res["recent"] = recent
    except Exception:
        pass
    return res


def search_building(code):
    """يبحث عن كل الأحداث المسجّلة لكود مبنى معيّن عبر كل الأتمتات."""
    code = str(code).strip()
    if not code:
        return []
    try:
        with _conn() as c:
            return c.execute(
                """SELECT ts, plugin_title, status, detail
                   FROM building_events
                   WHERE code LIKE ?
                   ORDER BY id DESC LIMIT 100""",
                (f"%{code}%",),
            ).fetchall()
    except Exception:
        return []
