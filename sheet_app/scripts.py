# -*- coding: utf-8 -*-
"""表格自动化脚本库：data/sheet_scripts/ 目录下的 Python 脚本统一管理。

脚本在受控命名空间内执行，可用的全局对象：
    wb      当前工作簿（Workbook）
    sheet   当前活动工作表（Worksheet）
    api     SheetApi 实例（进阶用法）
    ctx     面向小白的高层助手：
        ctx.cell("A1")             读单元格值
        ctx.set("A1", 值)          写单元格
        ctx.range("A1:B5")         读区域（返回二维列表）
        ctx.set_range("A1", 二维表) 写区域
        ctx.records(sheet=None)    整表转字典列表（首行为表头）
        ctx.sheets()               工作表名列表
        ctx.save(path=None)        保存（默认按工作簿当前路径/后缀）
        ctx.open(path) / ctx.new() 打开/新建
        ctx.notify()               通知界面刷新
        ctx.log(msg) / print(...)  输出，会显示在执行结果里
    args    可选参数 dict

推荐写法：定义 entry(ctx)；也可以直接写顶层代码。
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

from . import xlsx_io

log = logging.getLogger("sheet.scripts")

SCRIPTS_DIR = Path(__file__).resolve().parent.parent / "data" / "sheet_scripts"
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
    compile(content, p.name, "exec")  # 语法预检
    p.write_text(content, encoding="utf-8")
    log.info("表格脚本已保存: %s", p.name)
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


class SheetCtx:
    """面向小白的工作表操作助手。"""

    def __init__(self, api, dry_run: bool = False):
        self.api = api
        self.dry_run = dry_run

    @property
    def wb(self):
        return self.api.wb

    @property
    def name(self):
        return getattr(self.wb, "name", "")

    @property
    def path(self):
        return getattr(self.wb, "path", "") or ""

    def sheets(self):
        return self.wb.sheet_names()

    def sheet(self, name=None):
        return self.wb.get_sheet(name) if name else self.wb.active_sheet

    def cell(self, ref, sheet=None):
        return self.sheet(sheet).cell(ref).value

    def set(self, ref, value, sheet=None):
        self.sheet(sheet).cell(ref).value = value
        return value

    def range(self, ref, sheet=None):
        return self.sheet(sheet).range(ref).value

    def set_range(self, ref, values, sheet=None):
        self.sheet(sheet).range(ref).value = values
        return values

    def records(self, sheet=None, header_row=1):
        return self.sheet(sheet).to_records(int(header_row or 1))

    def save(self, path=None, fmt=None):
        if self.dry_run:
            raise RuntimeError("试运行模式下禁止保存文件")
        target = Path(str(path or self.path or "")).expanduser()
        if not str(target) or target.is_dir():
            raise ValueError("请先指定保存路径，例如 ctx.save(r'D:/报价/结果.xlsx')")
        fmt = (fmt or target.suffix.lower().lstrip(".") or "json")
        if fmt == "xlsx":
            return xlsx_io.save_xlsx(self.wb, target)
        if fmt == "csv":
            return xlsx_io.save_csv(self.wb.active_sheet, target)
        if fmt in ("json", "sheet"):
            return xlsx_io.save_json(self.wb, target)
        raise ValueError(f"不支持的格式: {fmt}")

    def open(self, path):
        return self.api.sheet_open(str(path))

    def new(self, name="工作簿1"):
        return self.api.sheet_new(name)

    def notify(self):
        try:
            self.api._sheet_notify()
        except Exception:
            pass

    def log(self, message=""):
        print(message)


def _runtime_dirs() -> dict:
    """脚本运行期注入：OUTPUT_DIR（产出目录，csv/xlsx 落盘）。"""
    from pathlib import Path as _P
    try:
        import config as cfgmod
        out = _P(cfgmod.load_config()["workflow"].get("script_output_dir")
                 or (cfgmod.DATA_DIR / "outputs"))
    except Exception:
        out = _P(__file__).resolve().parent.parent / "data" / "outputs"
    out.mkdir(parents=True, exist_ok=True)
    return {"OUTPUT_DIR": str(out)}


def _runtime_browser():
    """注入 browser 助手（v2.0 浏览器自动化）。"""
    try:
        from browser import script_browser
        return script_browser()
    except Exception:
        return None


def run_script(name: str, api, args: dict | None = None, dry_run: bool = False) -> dict:
    """执行脚本。api 需提供 .wb / .sheet_open / .sheet_save / .sheet_new / ._sheet_notify。"""
    p = ensure_dir() / _safe_name(name)
    if not p.exists():
        raise FileNotFoundError(f"脚本不存在: {name}")
    source = p.read_text(encoding="utf-8")
    ctx = SheetCtx(api, dry_run=dry_run)
    namespace: dict = {
        "__name__": "__sheetscript__",
        "api": api,
        "wb": api.wb,
        "sheet": api.wb.active_sheet,
        "ctx": ctx,
        "args": args or {},
        # 常用标准库直接注入，脚本无需自行 import
        "datetime": datetime, "Path": Path, "json": json, "csv": csv, "re": re, "os": os,
        "browser": _runtime_browser(),
        **_runtime_dirs(),
    }
    buf = io.StringIO()
    error = None
    try:
        code = compile(source, p.name, "exec")
        with redirect_stdout(buf):
            exec(code, namespace)  # noqa: S102 - 受控脚本目录
        entry = namespace.get("entry")
        if callable(entry):
            with redirect_stdout(buf):
                try:
                    entry(ctx)
                except TypeError:
                    entry(ctx, args or {})
    except Exception:
        error = traceback.format_exc(limit=6)
        log.warning("表格脚本 %s 执行失败:\n%s", p.name, error)
    output = buf.getvalue().strip()
    api._sheet_notify()
    return {"name": p.name, "output": output[:4000], "error": error, "ok": error is None}


_TEMPLATE = '''# -*- coding: utf-8 -*-
"""<脚本说明：文件顶部的第一行注释会显示在脚本列表里>"""

def entry(ctx):
    """ctx 提供对当前工作簿的读写：cell/set/range/set_range/records/save/open。
    也可以用全局对象 sheet（活动表）与 wb（工作簿）做更底层的操作。"""
    # 示例：读取 A1 并写入 B1
    value = ctx.cell("A1")
    ctx.set("B1", f"处理结果：{value}")
    ctx.log(f"A1 的内容是：{value}")
    # 需要落盘时取消下一行注释（试运行模式下保存会被拦截）：
    # ctx.save(r"D:/输出/结果.xlsx")
'''
