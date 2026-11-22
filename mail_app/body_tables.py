# -*- coding: utf-8 -*-
"""邮件正文表格识别与保存。

设计取舍（参考 pandas.read_html 的多表返回约定 / BeautifulSoup 的表格遍历语义）：
- 仅用标准库 html.parser + openpyxl，不引入 lxml/bs4 重依赖；
- 复用 workflow.safe_filename / unique_path，与附件保存的命名、冲突处理保持一致；
- 识别顺序：HTML <table> → Markdown 管道表 → TSV → 空格对齐表；
- 所有表格先清洗（去全空行/列、补齐列数、截断超大表）再落盘，避免脏数据。

对外入口：
    extract_tables(body_html, body_text) -> list[list[list[str]]]
    preview_tables(message)              -> list[dict]
    save_body_tables(message, dest, fmt, template) -> dict
"""
from __future__ import annotations

import csv
import logging
import re
from datetime import datetime
from html.parser import HTMLParser
from pathlib import Path

try:  # 扁平导入（现有入口把 mail_app 加入 sys.path）
    from workflow import safe_filename, unique_path
except ImportError:  # 包导入（测试/独立调用）
    from mail_app.workflow import safe_filename, unique_path

log = logging.getLogger("ews_terminal.body_tables")

MAX_TABLES = 20       # 单封邮件最多保存的表格数
MAX_ROWS = 5000       # 单表最大行数
MAX_COLS = 100        # 单表最大列数
MIN_ROWS = 2          # 少于该行数不视为有效表格
MIN_COLS = 2          # 少于该列数不视为有效表格

_SEP_ROW = re.compile(r"^\s*\|?[\s:\-=]{2,}(?:\|[\s:\-=]*)+\|?\s*$")
_SPACES = re.compile(r"\S(?: {2,}\S)+")


# ---------------------------------------------------------------- 解析器
class _TableParser(HTMLParser):
    """提取 HTML 中的 <table>，支持嵌套表格与 colspan。"""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.tables: list[list[list[str]]] = []
        self._stack: list[dict] = []
        self._skip = 0

    def handle_starttag(self, tag, attrs):
        if tag in ("script", "style"):
            self._skip += 1
            return
        if self._skip:
            return
        attr = dict(attrs or [])
        if tag == "table":
            self._stack.append({"rows": [], "row": None, "cell": None})
        elif tag == "tr" and self._stack:
            ctx = self._stack[-1]
            self._flush_row(ctx)
            ctx["row"] = []
        elif tag in ("td", "th") and self._stack:
            ctx = self._stack[-1]
            if ctx["row"] is None:
                ctx["row"] = []
            try:
                span = max(1, min(20, int(attr.get("colspan") or 1)))
            except (TypeError, ValueError):
                span = 1
            ctx["cell"] = {"parts": [], "span": span}
        elif tag == "br" and self._stack and self._stack[-1]["cell"] is not None:
            self._stack[-1]["cell"]["parts"].append(" ")

    def handle_data(self, data):
        if self._skip or not self._stack:
            return
        cell = self._stack[-1]["cell"]
        if cell is not None:
            cell["parts"].append(data)

    def handle_endtag(self, tag):
        if tag in ("script", "style"):
            self._skip = max(0, self._skip - 1)
            return
        if self._skip or not self._stack:
            return
        ctx = self._stack[-1]
        if tag in ("td", "th") and ctx["cell"] is not None:
            text = re.sub(r"\s+", " ", "".join(ctx["cell"]["parts"])).strip()
            if ctx["row"] is None:
                ctx["row"] = []
            ctx["row"].append(text)
            ctx["row"].extend([""] * (ctx["cell"]["span"] - 1))
            ctx["cell"] = None
        elif tag == "tr":
            self._flush_row(ctx)
        elif tag == "table":
            self._flush_row(ctx)
            if len(ctx["rows"]) >= MIN_ROWS:
                self.tables.append(ctx["rows"])
            self._stack.pop()

    @staticmethod
    def _flush_row(ctx):
        if ctx["row"] is not None:
            if any(str(c).strip() for c in ctx["row"]):
                ctx["rows"].append(ctx["row"])
            ctx["row"] = None


# ---------------------------------------------------------------- 清洗
def clean_matrix(rows: list[list[str]]) -> list[list[str]] | None:
    """去全空行列、统一列数、截断超限；返回 None 表示不是有效表格。"""
    matrix = [[str(c or "").strip() for c in row] for row in rows if row]
    if len(matrix) < MIN_ROWS:
        return None
    width = min(MAX_COLS, max((len(r) for r in matrix), default=0))
    if width < MIN_COLS:
        return None
    matrix = [(r + [""] * width)[:width] for r in matrix[:MAX_ROWS]]
    # 去掉尾部全空列
    while width > 0 and all(not r[width - 1] for r in matrix):
        width -= 1
        matrix = [r[:width] for r in matrix]
    if width < MIN_COLS or len(matrix) < MIN_ROWS:
        return None
    return matrix


def _delimited_tables(text: str, sep: str) -> list[list[list[str]]]:
    out: list[list[list[str]]] = []
    block: list[list[str]] = []
    for line in str(text or "").splitlines():
        line = line.rstrip()
        has_sep = (line.count(sep) >= 1) if sep == "|" else (sep in line)
        if not has_sep:
            if len(block) >= MIN_ROWS:
                cleaned = clean_matrix(block)
                if cleaned:
                    out.append(cleaned)
            block = []
            continue
        if _SEP_ROW.match(line):
            continue
        body = line.strip().strip("|") if sep == "|" else line
        cells = [c.strip() for c in body.split(sep)]
        if any(cells):
            block.append(cells)
    if len(block) >= MIN_ROWS:
        cleaned = clean_matrix(block)
        if cleaned:
            out.append(cleaned)
    return out


def _spacing_tables(text: str) -> list[list[list[str]]]:
    """识别纯文本中由 2+ 空格对齐的表格（保守策略：所有行列数一致）。"""
    out: list[list[list[str]]] = []
    block: list[list[str]] = []
    for line in str(text or "").splitlines():
        if _SPACES.search(line):
            cells = [c.strip() for c in re.split(r" {2,}", line.strip()) if c.strip()]
            if len(cells) >= MIN_COLS:
                block.append(cells)
                continue
        if len(block) >= MIN_ROWS:
            width = len(block[0])
            if all(len(r) == width for r in block):
                cleaned = clean_matrix(block)
                if cleaned:
                    out.append(cleaned)
        block = []
    if len(block) >= MIN_ROWS:
        width = len(block[0])
        if all(len(r) == width for r in block):
            cleaned = clean_matrix(block)
            if cleaned:
                out.append(cleaned)
    return out


def extract_tables(body_html: str = "", body_text: str = "") -> list[list[list[str]]]:
    """从邮件正文识别表格；优先 HTML，其次纯文本。"""
    tables: list[list[list[str]]] = []
    if body_html:
        try:
            parser = _TableParser()
            parser.feed(str(body_html))
            parser.close()
            tables = [m for m in (clean_matrix(t) for t in parser.tables) if m]
        except Exception as exc:  # 畸形 HTML 不应阻断整个操作
            log.warning("HTML 表格解析失败：%s", exc)
    if not tables and body_text:
        tables = _delimited_tables(body_text, "|")
        if not tables:
            tables = _delimited_tables(body_text, "\t")
        if not tables:
            tables = _spacing_tables(body_text)
    return tables[:MAX_TABLES]


# ---------------------------------------------------------------- 命名
def _parse_ts(ts: str) -> datetime:
    try:
        return datetime.fromisoformat(str(ts or "").replace("Z", "+00:00"))
    except (TypeError, ValueError):
        return datetime.now()


def make_table_name(subject: str, ts: str, index: int, total: int,
                    ext: str = ".xlsx", template: str = "{subject}_{date}") -> str:
    """按合理规则生成文件名：去 RE/FW 前缀、清洗非法字符、日期、多表序号。"""
    # fwd 必须排在 fw 前；前缀间的空白纳入重复组，确保 "Re: Fwd: 标题" 全部剥离
    clean = re.sub(r"^(?:(?:re|fwd|fw|回复|转发)\s*[:：]\s*)+", "",
                   str(subject or ""), flags=re.I).strip()
    clean = re.sub(r'[\\/:*?"<>|\x00-\x1f]', "_", clean)
    clean = re.sub(r"\s+", "_", clean).strip("._- ")
    clean = clean[:60] or "邮件表格"
    dt = _parse_ts(ts)
    try:
        name = str(template or "{subject}_{date}").format(
            subject=clean, date=dt.strftime("%Y%m%d"),
            time=dt.strftime("%H%M%S"), index=index,
        )
    except (KeyError, ValueError, IndexError):
        name = f"{clean}_{dt.strftime('%Y%m%d')}"
    if total > 1:
        name = f"{name}_{index}"
    return safe_filename(name) + ext


# ---------------------------------------------------------------- 预览与保存
def preview_tables(message: dict) -> list[dict]:
    """返回表格摘要，供前端确认对话框展示（不含全量数据）。"""
    tables = extract_tables(message.get("body_html") or "",
                            message.get("body_text") or message.get("body") or "")
    return [
        {"index": i, "rows": len(t), "cols": len(t[0]) if t else 0,
         "head": t[:3], "name": make_table_name(message.get("subject"), message.get("ts"),
                                                i, len(tables), ".xlsx")}
        for i, t in enumerate(tables, start=1)
    ]


def save_body_tables(message: dict, dest: str = "", fmt: str = "xlsx",
                     template: str = "{subject}_{date}") -> dict:
    """把邮件正文表格保存为 xlsx（多表合并工作簿）或 csv（每表一个文件）。"""
    tables = extract_tables(message.get("body_html") or "",
                            message.get("body_text") or message.get("body") or "")
    if not tables:
        return {"saved": [], "dir": dest, "count": 0, "reason": "未在邮件正文中识别到表格"}

    try:  # 延迟导入，保持模块可独立测试
        import config as cfgmod
    except ImportError:  # pragma: no cover
        from mail_app import config as cfgmod
    cfg = cfgmod.load_config()
    directory = Path(dest or cfg.get("workflow", {}).get("body_table_dir") or "data/body_tables")
    directory.mkdir(parents=True, exist_ok=True)

    fmt = (fmt or "xlsx").lower().lstrip(".")
    if fmt not in ("xlsx", "csv"):
        raise ValueError(f"不支持的表格格式: {fmt}")

    saved: list[str] = []
    subject, ts = message.get("subject", ""), message.get("ts", "")
    if fmt == "xlsx":
        from openpyxl import Workbook
        wb = Workbook()
        wb.remove(wb.active)
        for i, table in enumerate(tables, start=1):
            ws = wb.create_sheet(f"表格{i}"[:31])
            for row in table:
                ws.append(row)
        path = unique_path(directory, make_table_name(subject, ts, 1, len(tables), ".xlsx", template))
        wb.save(path)
        saved.append(str(path))
    else:
        for i, table in enumerate(tables, start=1):
            path = unique_path(directory, make_table_name(subject, ts, i, len(tables), ".csv", template))
            with path.open("w", encoding="utf-8-sig", newline="") as fh:
                csv.writer(fh).writerows(table)
            saved.append(str(path))

    log.info("正文表格保存完成：%d 个表格 → %s", len(tables), directory)
    return {"saved": saved, "dir": str(directory), "count": len(tables)}
