# -*- coding: utf-8 -*-
"""通知中心（v2.1）：内存通知池，集中承接 toast / 自动化事件 / 浏览器结果。

设计边界（按需求约定）：
- 只做「基础入口」：本会话内的通知列表、未读数、查看与清空；
- 不做审计：不落盘、不入库、重启即清空；持久化日志请用 logs/ 与「调试日志」视图。
"""
from __future__ import annotations

import threading
from collections import deque
from datetime import datetime

_hub_singleton = None
_hub_lock = threading.Lock()

MAX_NOTIFICATIONS = 200


def get_hub() -> "NotificationHub":
    global _hub_singleton
    with _hub_lock:
        if _hub_singleton is None:
            _hub_singleton = NotificationHub()
        return _hub_singleton


class NotificationHub:
    """线程安全的会话级通知池。"""

    def __init__(self, capacity: int = MAX_NOTIFICATIONS):
        self._items: deque = deque(maxlen=capacity)
        self._seq = 0
        self._unread = 0
        self._lock = threading.Lock()

    def push(self, message: str, level: str = "info", source: str = "") -> dict:
        with self._lock:
            self._seq += 1
            item = {
                "id": self._seq,
                "message": str(message or "")[:500],
                "level": level if level in ("info", "success", "warning", "error") else "info",
                "source": str(source or "")[:80],
                "ts": datetime.now().strftime("%H:%M:%S"),
                "read": False,
            }
            self._items.append(item)
            self._unread += 1
            return dict(item)

    def list(self, limit: int = 100) -> dict:
        with self._lock:
            items = [dict(x) for x in reversed(self._items)][:max(1, int(limit))]
            return {"items": items, "unread": self._unread, "total": len(self._items)}

    def mark_all_read(self) -> dict:
        with self._lock:
            for x in self._items:
                x["read"] = True
            self._unread = 0
        return {"read": True}

    def clear(self) -> dict:
        with self._lock:
            self._items.clear()
            self._unread = 0
        return {"cleared": True}
