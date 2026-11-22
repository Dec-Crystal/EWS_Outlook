"""自动化脚本库：data/scripts/ 目录下的 Python 脚本统一管理。

脚本在受控命名空间内执行，可用的全局对象：
    mail   — 当前命中邮件 dict（id/subject/sender/sender_email/ts/body/folder/...）
    mails  — 与 mail 相同，单元素列表（兼容批量脚本写法）
    ctx    — 邮件操作助手：
        ctx.forward(to_list)            转发当前邮件
        ctx.reply(body, html=False)     回复发件人
        ctx.mark_read(read=True)        标记已读/未读
        ctx.move_to_folder(folder)      移动文件夹
        ctx.save_attachments(folder)    保存附件
        ctx.log(msg)                    写日志
    print  — 输出会被捕获并写入执行结果

脚本必须定义 entry(ctx, mails) 或直接使用内置对象；推荐写法：
    def entry(ctx, mails):
        for m in mails:
            if m.get("subject") == "报表":
                ctx.forward(["me@example.com"])
"""
from __future__ import annotations

import csv
import io
import json
import logging
import os
import re
import threading
import traceback
from contextlib import redirect_stdout
from datetime import datetime
from pathlib import Path

import config as cfgmod

log = logging.getLogger("ews_terminal.scripts")

SCRIPTS_DIR = Path(cfgmod.APP_DIR) / "data" / "scripts"
MAX_RUNTIME = 60

_lock = threading.Lock()


def ensure_dir() -> Path:
    SCRIPTS_DIR.mkdir(parents=True, exist_ok=True)
    return SCRIPTS_DIR


def _safe_name(name: str) -> str:
    name = (name or "").strip()
    if not name.endswith(".py"):
        name += ".py"
    if "/" in name or "\\" in name or ".." in name or name.startswith("."):
        raise ValueError("脚本名称只能包含文件名，不允许路径符号")
    return name


def list_scripts() -> list:
    ensure_dir()
    items = []
    for p in sorted(SCRIPTS_DIR.glob("*.py")):
        try:
            head = p.read_text(encoding="utf-8", errors="replace").splitlines()
            desc = next((l.lstrip("# ").strip() for l in head
                         if l.strip().startswith("#") and not l.strip().startswith("#!")), "")
        except OSError:
            desc = ""
        items.append({"name": p.name, "size": p.stat().st_size,
                      "modified": datetime.fromtimestamp(p.stat().st_mtime).isoformat(timespec="seconds"),
                      "description": desc[:120]})
    return items


def read_script(name: str) -> dict:
    p = ensure_dir() / _safe_name(name)
    if not p.exists():
        raise FileNotFoundError(f"脚本不存在: {name}")
    return {"name": p.name, "content": p.read_text(encoding="utf-8")}


def save_script(name: str, content: str) -> dict:
    p = ensure_dir() / _safe_name(name)
    compile(content, p.name, "exec")  # 语法预检，不通过直接抛错
    p.write_text(content, encoding="utf-8")
    log.info("脚本已保存: %s", p.name)
    return {"name": p.name, "saved": True}


def delete_script(name: str) -> dict:
    p = ensure_dir() / _safe_name(name)
    if not p.exists():
        raise FileNotFoundError(f"脚本不存在: {name}")
    p.unlink()
    return {"deleted": True, "name": p.name}


def new_script(name: str) -> dict:
    path = ensure_dir() / _safe_name(name)
    if path.exists():
        raise ValueError(f"脚本 {path.name} 已存在")
    path.write_text(_TEMPLATE, encoding="utf-8")
    return {"name": path.name, "created": True}


def _runtime_dirs() -> dict:
    """脚本运行期注入的目录：OUTPUT_DIR（产出）/ ATTACH_DIR（附件）。"""
    cfg = cfgmod.load_config()
    out = Path(cfg["workflow"].get("script_output_dir") or (cfgmod.DATA_DIR / "outputs"))
    attach = Path(cfg["workflow"].get("attachment_dir") or (cfgmod.DATA_DIR / "attachments"))
    out.mkdir(parents=True, exist_ok=True)
    attach.mkdir(parents=True, exist_ok=True)
    return {"OUTPUT_DIR": str(out), "ATTACH_DIR": str(attach)}


def _runtime_browser():
    """注入 browser 助手（v2.0 浏览器自动化）。"""
    try:
        from browser import script_browser
        return script_browser()
    except Exception:
        return None


def run_script(name: str, ctx, mails: list, args: dict | None = None) -> dict:
    """执行脚本。ctx 为 workflow.MessageContext；mails 为命中的邮件列表。"""
    p = ensure_dir() / _safe_name(name)
    if not p.exists():
        raise FileNotFoundError(f"脚本不存在: {name}")
    source = p.read_text(encoding="utf-8")
    namespace: dict = {
        "__name__": "__mailscript__",
        "mail": mails[0] if mails else {},
        "mails": mails,
        "args": args or {},
        "me": getattr(getattr(ctx, "svc", None), "connected_email", "") or "",
        "ctx": ctx,
        "print": ctx.log if hasattr(ctx, "log") else print,
        # 常用标准库直接注入，脚本无需自行 import
        "datetime": datetime, "Path": Path, "json": json, "csv": csv, "re": re, "os": os,
        "browser": _runtime_browser(),
        **_runtime_dirs(),
    }
    if not hasattr(ctx, "log"):
        namespace["print"] = print
    buf = io.StringIO()
    error = None
    try:
        code = compile(source, p.name, "exec")
        with redirect_stdout(buf), _time_guard():
            exec(code, namespace)  # noqa: S102 - 受控脚本目录
        entry = namespace.get("entry")
        if callable(entry):
            with redirect_stdout(buf), _time_guard():
                entry(ctx, mails, args or {}) if entry.__code__.co_argcount >= 3 else entry(ctx, mails)
    except Exception:
        error = traceback.format_exc(limit=6)
        log.warning("脚本 %s 执行失败:\n%s", p.name, error)
    output = buf.getvalue().strip()
    return {"name": p.name, "output": output[:4000], "error": error, "ok": error is None}


_TEMPLATE = '''# -*- coding: utf-8 -*-
"""<脚本说明：文件顶部的第一行注释会显示在脚本列表里>"""

def entry(ctx, mails):
    """ctx 提供邮件操作：forward/reply/mark_read/move_to_folder/save_attachments。
    mails 为本次命中的邮件列表；可用全局 OUTPUT_DIR（产出目录）与 ATTACH_DIR（附件目录）。"""
    for m in mails:
        ctx.log(m.get("subject", ""))
'''


class _time_guard:
    """软性执行时限（线程无法强杀，仅记录超时告警）。"""

    def __enter__(self):
        self.start = datetime.now()
        return self

    def __exit__(self, exc_type, exc, tb):
        cost = (datetime.now() - self.start).total_seconds()
        if cost > MAX_RUNTIME:
            log.warning("脚本执行耗时 %.1fs，超过建议上限 %ss", cost, MAX_RUNTIME)
        return False
