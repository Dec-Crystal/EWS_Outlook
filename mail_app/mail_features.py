# -*- coding: utf-8 -*-
"""v1.1 效率功能核心：本地 SQLite 存储 + 后台调度 + 退订 + 行为统计。

参照 GitHub 成熟项目的功能设计并用 Python 复现：
- Mailspring (Foundry376/Mailspring, TypeScript/Electron)：Send Later 定时发送、
  Snooze 稍后处理、Templates 邮件模板。
- Inbox Zero (elie222/inbox-zero, TypeScript/Next.js)：Bulk Unsubscriber 批量退订、
  Email Analytics 邮件分析、Reply Zero 待回复跟进。
所有数据仅存本机 data/app.db，不上传任何外部服务（退订请求除外，需用户逐次确认）。
"""
from __future__ import annotations

import json
import logging
import re
import sqlite3
import threading
import uuid
from datetime import datetime, timedelta, timezone
from pathlib import Path
from urllib.parse import parse_qs, urlparse

import requests

import config as cfgmod

log = logging.getLogger("ews_terminal.features")

DB_PATH = cfgmod.DATA_DIR / "app.db"
_store_singleton = None
_store_lock = threading.Lock()


def now_iso() -> str:
    return datetime.now().astimezone().isoformat(timespec="seconds")


def parse_iso(text: str) -> datetime:
    dt = datetime.fromisoformat(str(text))
    if dt.tzinfo is None:
        dt = dt.astimezone()
    return dt


def get_store() -> "LocalStore":
    global _store_singleton
    with _store_lock:
        if _store_singleton is None:
            _store_singleton = LocalStore()
        return _store_singleton


class LocalStore:
    """线程安全的本地 SQLite 存储。"""

    def __init__(self, path: Path | None = None):
        cfgmod.DATA_DIR.mkdir(parents=True, exist_ok=True)
        self.path = path or DB_PATH
        self._lock = threading.RLock()
        self._db = sqlite3.connect(str(self.path), check_same_thread=False)
        self._db.row_factory = sqlite3.Row
        self._init_schema()

    def _init_schema(self):
        with self._lock:
            self._db.executescript("""
            CREATE TABLE IF NOT EXISTS templates(
                id TEXT PRIMARY KEY, name TEXT NOT NULL, subject TEXT DEFAULT '',
                body TEXT DEFAULT '', html INTEGER DEFAULT 0, created TEXT);
            CREATE TABLE IF NOT EXISTS scheduled(
                id TEXT PRIMARY KEY, payload TEXT NOT NULL, send_at TEXT NOT NULL,
                status TEXT DEFAULT 'pending', error TEXT DEFAULT '', created TEXT);
            CREATE TABLE IF NOT EXISTS snoozed(
                id TEXT PRIMARY KEY, item_id TEXT, change_key TEXT, subject TEXT,
                sender TEXT, from_folder_id TEXT, from_folder_name TEXT,
                return_at TEXT NOT NULL, status TEXT DEFAULT 'pending', created TEXT);
            CREATE TABLE IF NOT EXISTS followups(
                id TEXT PRIMARY KEY, item_id TEXT, change_key TEXT, subject TEXT,
                sender TEXT, note TEXT DEFAULT '', due TEXT DEFAULT '',
                status TEXT DEFAULT 'open', created TEXT);
            CREATE TABLE IF NOT EXISTS events(
                id INTEGER PRIMARY KEY AUTOINCREMENT, ts TEXT, kind TEXT, detail TEXT);
            CREATE INDEX IF NOT EXISTS idx_events_ts ON events(ts);
            CREATE INDEX IF NOT EXISTS idx_scheduled_status ON scheduled(status, send_at);
            CREATE INDEX IF NOT EXISTS idx_snoozed_status ON snoozed(status, return_at);
            CREATE TABLE IF NOT EXISTS processed(
                workflow_id TEXT NOT NULL, message_id TEXT NOT NULL,
                status TEXT DEFAULT 'ok', subject TEXT DEFAULT '', ts TEXT,
                PRIMARY KEY(workflow_id, message_id));
            CREATE INDEX IF NOT EXISTS idx_processed_ts ON processed(ts);
            """)
            self._db.commit()

    def _rows(self, sql, args=()) -> list:
        with self._lock:
            return [dict(r) for r in self._db.execute(sql, args).fetchall()]

    def _exec(self, sql, args=()):
        with self._lock:
            self._db.execute(sql, args)
            self._db.commit()

    def close(self):
        with self._lock:
            try:
                self._db.close()
            except Exception:
                pass

    # ---------- 事件 ----------
    def record(self, kind: str, detail: str = ""):
        self._exec("INSERT INTO events(ts, kind, detail) VALUES(?,?,?)",
                   (now_iso(), kind, detail[:500]))

    def event_stats(self, days: int = 30) -> dict:
        since = (datetime.now().astimezone() - timedelta(days=days)).isoformat()
        rows = self._rows("SELECT kind, COUNT(*) n FROM events WHERE ts>=? GROUP BY kind", (since,))
        by_day = self._rows(
            "SELECT substr(ts,1,10) d, COUNT(*) n FROM events WHERE ts>=? AND kind='send' GROUP BY d ORDER BY d",
            (since,))
        return {"by_kind": {r["kind"]: r["n"] for r in rows},
                "send_by_day": [{"date": r["d"], "count": r["n"]} for r in by_day],
                "days": days}

    # ---------- 模板 ----------
    def list_templates(self) -> list:
        return self._rows("SELECT * FROM templates ORDER BY created DESC")

    def save_template(self, data: dict) -> dict:
        tid = data.get("id") or uuid.uuid4().hex[:12]
        if not data.get("name"):
            raise ValueError("模板名称不能为空")
        existing = self._rows("SELECT id FROM templates WHERE id=?", (tid,))
        if existing:
            self._exec("UPDATE templates SET name=?, subject=?, body=?, html=? WHERE id=?",
                       (data["name"], data.get("subject", ""), data.get("body", ""),
                        int(bool(data.get("html"))), tid))
        else:
            self._exec("INSERT INTO templates(id,name,subject,body,html,created) VALUES(?,?,?,?,?,?)",
                       (tid, data["name"], data.get("subject", ""), data.get("body", ""),
                        int(bool(data.get("html"))), now_iso()))
        return {"id": tid}

    def delete_template(self, tid: str):
        self._exec("DELETE FROM templates WHERE id=?", (tid,))

    # ---------- 定时发送 ----------
    def schedule_mail(self, payload: dict, send_at: str) -> dict:
        when = parse_iso(send_at)
        if when <= datetime.now().astimezone():
            raise ValueError("定时发送时间必须晚于当前时间")
        sid = uuid.uuid4().hex[:12]
        self._exec("INSERT INTO scheduled(id,payload,send_at,status,created) VALUES(?,?,?,?,?)",
                   (sid, json.dumps(payload, ensure_ascii=False), when.isoformat(), "pending", now_iso()))
        self.record("schedule", payload.get("subject", ""))
        return {"id": sid, "send_at": when.isoformat()}

    def list_scheduled(self, include_done: bool = False) -> list:
        sql = "SELECT * FROM scheduled"
        if not include_done:
            sql += " WHERE status='pending'"
        rows = self._rows(sql + " ORDER BY send_at")
        for r in rows:
            r["payload"] = json.loads(r["payload"])
        return rows

    def cancel_scheduled(self, sid: str):
        self._exec("UPDATE scheduled SET status='cancelled' WHERE id=? AND status='pending'", (sid,))

    def due_scheduled(self) -> list:
        rows = self._rows("SELECT * FROM scheduled WHERE status='pending' AND send_at<=?", (now_iso(),))
        for r in rows:
            r["payload"] = json.loads(r["payload"])
        return rows

    def mark_scheduled(self, sid: str, status: str, error: str = ""):
        self._exec("UPDATE scheduled SET status=?, error=? WHERE id=?", (status, error[:500], sid))

    # ---------- 稍后处理（Snooze） ----------
    def add_snooze(self, item_id: str, change_key: str, subject: str, sender: str,
                   from_folder_id: str, from_folder_name: str, return_at: str) -> dict:
        when = parse_iso(return_at)
        if when <= datetime.now().astimezone():
            raise ValueError("提醒时间必须晚于当前时间")
        sid = uuid.uuid4().hex[:12]
        self._exec("INSERT INTO snoozed(id,item_id,change_key,subject,sender,from_folder_id,"
                   "from_folder_name,return_at,status,created) VALUES(?,?,?,?,?,?,?,?,?,?)",
                   (sid, item_id, change_key, subject, sender, from_folder_id,
                    from_folder_name, when.isoformat(), "pending", now_iso()))
        self.record("snooze", subject)
        return {"id": sid, "return_at": when.isoformat()}

    def list_snoozed(self, include_done: bool = False) -> list:
        sql = "SELECT * FROM snoozed"
        if not include_done:
            sql += " WHERE status='pending'"
        return self._rows(sql + " ORDER BY return_at")

    def due_snoozed(self) -> list:
        return self._rows("SELECT * FROM snoozed WHERE status='pending' AND return_at<=?", (now_iso(),))

    def mark_snooze(self, sid: str, status: str):
        self._exec("UPDATE snoozed SET status=? WHERE id=?", (status, sid))

    def cancel_snooze(self, sid: str):
        self._exec("UPDATE snoozed SET status='cancelled' WHERE id=? AND status='pending'", (sid,))

    # ---------- 待回复跟进（Reply Zero 思路） ----------
    def add_followup(self, item_id: str, change_key: str, subject: str, sender: str,
                     note: str = "", due: str = "") -> dict:
        fid = uuid.uuid4().hex[:12]
        self._exec("INSERT INTO followups(id,item_id,change_key,subject,sender,note,due,status,created)"
                   " VALUES(?,?,?,?,?,?,?,?,?)",
                   (fid, item_id, change_key, subject, sender, note, due, "open", now_iso()))
        self.record("followup", subject)
        return {"id": fid}

    def list_followups(self, include_done: bool = False) -> list:
        sql = "SELECT * FROM followups"
        if not include_done:
            sql += " WHERE status='open'"
        return self._rows(sql + " ORDER BY created DESC")

    def complete_followup(self, fid: str):
        self._exec("UPDATE followups SET status='done' WHERE id=?", (fid,))
        self.record("followup_done", fid)

    def delete_followup(self, fid: str):
        self._exec("DELETE FROM followups WHERE id=?", (fid,))

    # ---------- 自动化已处理记录（v2.1：持久化去重，重启不重放） ----------
    def is_processed(self, workflow_id: str, message_id: str) -> bool:
        rows = self._rows(
            "SELECT 1 FROM processed WHERE workflow_id=? AND message_id=? LIMIT 1",
            (workflow_id, message_id))
        return bool(rows)

    def mark_processed(self, workflow_id: str, message_id: str,
                       status: str = "ok", subject: str = ""):
        self._exec(
            "INSERT OR REPLACE INTO processed(workflow_id, message_id, status, subject, ts)"
            " VALUES(?,?,?,?,?)",
            (workflow_id, message_id, status, str(subject)[:300], now_iso()))

    def recent_processed(self, limit: int = 50) -> list:
        return self._rows(
            "SELECT * FROM processed ORDER BY ts DESC LIMIT ?", (max(1, int(limit)),))

    def processed_count(self) -> int:
        rows = self._rows("SELECT COUNT(*) n FROM processed")
        return int(rows[0]["n"]) if rows else 0

    def prune_processed(self, keep_days: int = 30) -> int:
        """清理超过保留期的处理记录（启动时调用，防表无限增长）。"""
        cutoff = (datetime.now().astimezone() - timedelta(days=keep_days)).isoformat()
        with self._lock:
            cur = self._db.execute("DELETE FROM processed WHERE ts < ?", (cutoff,))
            self._db.commit()
            return cur.rowcount


# ---------------------------------------------------------------- 退订
_MAILTO_RE = re.compile(r"<mailto:([^>]+)>", re.IGNORECASE)
_HTTP_RE = re.compile(r"<(https?://[^>]+)>", re.IGNORECASE)


def parse_unsubscribe(headers: list) -> dict:
    """从邮件头解析 List-Unsubscribe / List-Unsubscribe-Post（RFC 2369 / 8058）。"""
    lu, post = "", ""
    for h in headers or []:
        name = str(h.get("name", "")).lower()
        if name == "list-unsubscribe":
            lu = str(h.get("value", ""))
        elif name == "list-unsubscribe-post":
            post = str(h.get("value", ""))
    mailto = _MAILTO_RE.search(lu)
    http = _HTTP_RE.search(lu)
    mailto_addr, mailto_subject, mailto_body = "", "", ""
    if mailto:
        raw = mailto.group(1)
        addr, _, query = raw.partition("?")
        mailto_addr = addr.strip()
        params = parse_qs(query)
        mailto_subject = (params.get("subject") or [""])[0]
        mailto_body = (params.get("body") or [""])[0]
    return {
        "available": bool(mailto or http),
        "mailto": mailto_addr,
        "mailto_subject": mailto_subject,
        "mailto_body": mailto_body,
        "https": http.group(1) if http else "",
        "one_click": "one-click" in post.lower(),
    }


def execute_unsubscribe(info: dict, svc, method: str = "auto") -> dict:
    """执行退订。mailto 走本邮箱发信；https 一键退订按 RFC 8058 POST。"""
    if not info.get("available"):
        raise ValueError("该邮件没有退订信息（List-Unsubscribe 头）")
    use_https = info.get("https") and (method in ("auto", "https"))
    use_mailto = info.get("mailto") and (method == "mailto" or (method == "auto" and not use_https))
    if use_https:
        url = info["https"]
        if not url.lower().startswith(("http://", "https://")):
            raise ValueError("退订地址无效")
        if info.get("one_click"):
            resp = requests.post(url, data={"List-Unsubscribe": "One-Click"}, timeout=15,
                                 headers={"User-Agent": "EWS-Outlook-Terminal/1.1"})
        else:
            resp = requests.get(url, timeout=15,
                                headers={"User-Agent": "EWS-Outlook-Terminal/1.1"})
        resp.raise_for_status()
        get_store().record("unsubscribe", url)
        return {"method": "https", "status": resp.status_code}
    if use_mailto:
        svc.send_mail(to=[info["mailto"]],
                      subject=info.get("mailto_subject") or "unsubscribe",
                      body=info.get("mailto_body") or "unsubscribe")
        get_store().record("unsubscribe", info["mailto"])
        return {"method": "mailto", "to": info["mailto"]}
    raise ValueError("没有可执行的退订方式")


# ---------------------------------------------------------------- 后台调度
class FeatureScheduler:
    """处理到点的定时发送与稍后处理回归。随应用常驻，未连接时跳过。"""

    def __init__(self, svc):
        self.svc = svc
        self.store = get_store()
        self._stop = threading.Event()
        self._thread = None
        self.last_error = ""

    def start(self):
        if self._thread and self._thread.is_alive():
            return
        self._stop.clear()
        self._thread = threading.Thread(target=self._loop, name="ews-features", daemon=True)
        self._thread.start()
        log.info("效率功能调度线程已启动（定时发送 / 稍后处理）")

    def stop(self):
        self._stop.set()

    def _loop(self):
        while not self._stop.is_set():
            try:
                if self.svc.connected:
                    self.tick()
            except Exception as exc:
                self.last_error = str(exc)
                log.exception("效率调度周期异常")
            self._stop.wait(20)

    def tick(self) -> dict:
        sent = returned = 0
        for row in self.store.due_scheduled():
            try:
                p = row["payload"]
                self.svc.send_mail(to=p.get("to", []), subject=p.get("subject", ""),
                                   body=p.get("body", ""), cc=p.get("cc", []),
                                   bcc=p.get("bcc", []), html=bool(p.get("html")),
                                   attachments=p.get("attachments", []),
                                   importance=p.get("importance", "Normal"))
                self.store.mark_scheduled(row["id"], "sent")
                self.store.record("send", p.get("subject", ""))
                sent += 1
                log.info("定时邮件已发送：%s", p.get("subject"))
            except Exception as exc:
                self.store.mark_scheduled(row["id"], "failed", str(exc))
                log.warning("定时发送失败：%s", exc)
        for row in self.store.due_snoozed():
            try:
                target = row["from_folder_id"] or "inbox"
                try:
                    self.svc.move_message(row["item_id"], row["change_key"], target)
                except Exception:
                    self.svc.move_message(row["item_id"], row["change_key"], "inbox")
                self.store.mark_snooze(row["id"], "returned")
                self.store.record("snooze_return", row["subject"] or "")
                returned += 1
                log.info("稍后处理邮件已放回：%s", row["subject"])
            except Exception as exc:
                self.store.mark_snooze(row["id"], "failed")
                log.warning("稍后处理回归失败：%s", exc)
        return {"sent": sent, "returned": returned}
