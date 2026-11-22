# -*- coding: utf-8 -*-
"""日志系统：控制台 + 滚动文件 + 调试文件 + 内存环形缓冲（供 UI 实时查看）。"""
from __future__ import annotations

import logging
import logging.handlers
import sys
import threading
import traceback
from collections import deque
from datetime import datetime

from config import LOG_DIR

LEVEL_ORDER = {"DEBUG": 10, "INFO": 20, "WARNING": 30, "ERROR": 40, "CRITICAL": 50}
_TAG = "_ews_terminal_handler"


class MemoryLogHandler(logging.Handler):
    """线程安全的内存日志缓冲，UI 通过自增 id 增量拉取。"""

    def __init__(self, capacity: int = 3000):
        super().__init__(level=logging.DEBUG)
        self.records: deque = deque(maxlen=capacity)
        self._seq = 0

    def emit(self, record: logging.LogRecord) -> None:
        try:
            self._seq += 1
            message = record.getMessage()
            if record.exc_info:
                message += "\n" + "".join(traceback.format_exception(*record.exc_info))
            dt = datetime.fromtimestamp(record.created)
            self.records.append({
                "id": self._seq,
                "ts": record.created,
                "time": dt.strftime("%H:%M:%S"),
                "date": dt.strftime("%Y-%m-%d"),
                "level": record.levelname,
                "logger": record.name.replace("ews_terminal.", ""),
                "message": message,
            })
        except Exception:
            self.handleError(record)

    def tail(self, since_id: int = 0, limit: int = 500, min_level: str = "DEBUG") -> list:
        threshold = LEVEL_ORDER.get(min_level.upper(), 10)
        out = [r for r in self.records
               if r["id"] > since_id and LEVEL_ORDER.get(r["level"], 10) >= threshold]
        return out[-limit:] if limit else out

    def clear(self) -> None:
        self.records.clear()


MEMORY_HANDLER: MemoryLogHandler | None = None


def setup_logging(debug: bool = False, console: bool = True,
                  max_bytes: int = 5 * 1024 * 1024, backup_count: int = 5,
                  memory_capacity: int = 3000) -> MemoryLogHandler:
    global MEMORY_HANDLER
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    root = logging.getLogger()
    root.setLevel(logging.DEBUG)

    # 移除本模块此前安装的 handler，避免重复初始化时叠加
    for handler in list(root.handlers):
        if getattr(handler, _TAG, False):
            root.removeHandler(handler)
            handler.close()

    fmt = logging.Formatter("%(asctime)s [%(levelname)s] %(name)s: %(message)s",
                            datefmt="%Y-%m-%d %H:%M:%S")

    if console:
        sh = logging.StreamHandler(sys.stdout)
        sh.setLevel(logging.DEBUG if debug else logging.INFO)
        sh.setFormatter(fmt)
        setattr(sh, _TAG, True)
        root.addHandler(sh)

    app_file = logging.handlers.RotatingFileHandler(
        LOG_DIR / "app.log", maxBytes=max_bytes, backupCount=backup_count, encoding="utf-8")
    app_file.setLevel(logging.DEBUG if debug else logging.INFO)
    app_file.setFormatter(fmt)
    setattr(app_file, _TAG, True)
    root.addHandler(app_file)

    debug_file = logging.handlers.RotatingFileHandler(
        LOG_DIR / "debug.log", maxBytes=max_bytes, backupCount=backup_count, encoding="utf-8")
    debug_file.setLevel(logging.DEBUG)
    debug_file.setFormatter(fmt)
    setattr(debug_file, _TAG, True)
    root.addHandler(debug_file)

    MEMORY_HANDLER = MemoryLogHandler(capacity=memory_capacity)
    MEMORY_HANDLER.setFormatter(fmt)
    setattr(MEMORY_HANDLER, _TAG, True)
    root.addHandler(MEMORY_HANDLER)

    # 第三方库降噪：exchangelib 在 DEBUG 下会输出完整 SOAP 报文，仅调试模式放开
    logging.getLogger("exchangelib").setLevel(logging.DEBUG if debug else logging.WARNING)
    logging.getLogger("urllib3").setLevel(logging.WARNING)
    logging.getLogger("requests").setLevel(logging.WARNING)
    logging.getLogger("oauthlib").setLevel(logging.WARNING)
    logging.getLogger("requests_oauthlib").setLevel(logging.WARNING)

    _install_excepthooks()
    return MEMORY_HANDLER


def _install_excepthooks() -> None:
    log = logging.getLogger("ews_terminal.uncaught")

    def _hook(exc_type, exc_value, exc_tb):
        if issubclass(exc_type, KeyboardInterrupt):
            sys.__excepthook__(exc_type, exc_value, exc_tb)
            return
        log.critical("未捕获异常", exc_info=(exc_type, exc_value, exc_tb))

    def _thread_hook(args):
        log.critical("线程未捕获异常: %s", args.thread.name if args.thread else "?",
                     exc_info=(args.exc_type, args.exc_value, args.exc_traceback))

    sys.excepthook = _hook
    threading.excepthook = _thread_hook
