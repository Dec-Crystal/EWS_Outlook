# -*- coding: utf-8 -*-
"""Workbook / Worksheet / Range / Cell 对象模型。

- 单元格：raw（字面量）或 formula（不含 =）+ value（计算结果）+ style id。
- 样式池去重；合并/冻结/行列尺寸/工作表级元数据。
- 撤销重做：操作前快照（cells/styles/merges/结构），上限 60 步。
- 脚本 API：xlwings 风格 wb.sheets['x'].range('A1:B2').value 等。
"""
from __future__ import annotations

import copy
import re
import threading
from datetime import datetime

from .formula.engine import FormulaEngine
from .formula.errors import ExcelError, is_error, to_number, to_text, values_equal, compare_values
from .formula.parser import parse_a1, col_to_num, num_to_col
from .numfmt import format_value

MAX_ROW = 1048576
MAX_COL = 16384

DEFAULT_STYLE = {
    "font": "Segoe UI", "size": 11, "bold": False, "italic": False,
    "underline": False, "strike": False, "color": None,
    "bg": None, "halign": None, "valign": "center", "wrap": False,
    "numfmt": "General",
    "border": {},  # edge -> {"style": "thin|medium|thick|dashed|dotted|double", "color": "#000000"}
}


def _merge_style(base: dict, patch: dict) -> dict:
    out = copy.deepcopy(base)
    for k, v in patch.items():
        if k == "border" and isinstance(v, dict):
            out.setdefault("border", {}).update(v)
        else:
            out[k] = v
    return out


class Cell:
    __slots__ = ("sheet", "col", "row")

    def __init__(self, sheet, col, row):
        self.sheet, self.col, self.row = sheet, col, row

    @property
    def address(self):
        return f"{num_to_col(self.col)}{self.row}"

    @property
    def raw(self):
        c = self.sheet._cells.get((self.col, self.row))
        return c.get("raw") if c else None

    @property
    def formula(self):
        c = self.sheet._cells.get((self.col, self.row))
        return ("=" + c["formula"]) if c and c.get("formula") else None

    @property
    def value(self):
        c = self.sheet._cells.get((self.col, self.row))
        return c.get("value") if c else None

    @value.setter
    def value(self, v):
        self.sheet.set(self.col, self.row, v)

    @property
    def text(self):
        return self.sheet.display(self.col, self.row)

    @property
    def style(self):
        return self.sheet.get_style(self.col, self.row)

    def set_style(self, patch):
        self.sheet.set_style_range(self.col, self.row, self.col, self.row, patch)

    @property
    def number_format(self):
        return self.style.get("numfmt", "General")

    @number_format.setter
    def number_format(self, fmt):
        self.set_style({"numfmt": fmt})

    def clear(self):
        self.sheet.clear_range(self.col, self.row, self.col, self.row)

    def __repr__(self):
        return f"<Cell {self.sheet.name}!{self.address}={self.value!r}>"


class Range:
    def __init__(self, sheet, c1, r1, c2, r2):
        self.sheet = sheet
        self.c1, self.r1 = min(c1, c2), min(r1, r2)
        self.c2, self.r2 = max(c1, c2), max(r1, r2)

    @property
    def address(self):
        if (self.c1, self.r1) == (self.c2, self.r2):
            return f"{num_to_col(self.c1)}{self.r1}"
        return f"{num_to_col(self.c1)}{self.r1}:{num_to_col(self.c2)}{self.r2}"

    @property
    def shape(self):
        return (self.r2 - self.r1 + 1, self.c2 - self.c1 + 1)

    @property
    def cells(self):
        return [Cell(self.sheet, c, r)
                for r in range(self.r1, self.r2 + 1)
                for c in range(self.c1, self.c2 + 1)]

    @property
    def value(self):
        vals = [[self.sheet._value(c, r) for c in range(self.c1, self.c2 + 1)]
                for r in range(self.r1, self.r2 + 1)]
        if self.shape == (1, 1):
            return vals[0][0]
        return vals

    @value.setter
    def value(self, data):
        book = self.sheet.book
        coords = [(c, r) for r in range(self.r1, self.r2 + 1)
                  for c in range(self.c1, self.c2 + 1)]
        book._push_undo({self.sheet.name: coords})
        rows, cols = self.shape
        if isinstance(data, (list, tuple)):
            grid = data if (data and isinstance(data[0], (list, tuple))) else [list(data)]
            for i in range(rows):
                for j in range(cols):
                    v = grid[i][j] if i < len(grid) and j < len(grid[i]) else None
                    self.sheet._set_raw(self.c1 + j, self.r1 + i, v, recalc=False)
        else:
            for r in range(self.r1, self.r2 + 1):
                for c in range(self.c1, self.c2 + 1):
                    self.sheet._set_raw(c, r, data, recalc=False)
        # v2.1：批量写入改增量重算（不再全表重建），只重算受影响单元格及其下游
        book._recalc_keys([(self.sheet.name, c, r) for c, r in coords])

    @property
    def formula(self):
        c = self.sheet._cells.get((self.c1, self.r1))
        return ("=" + c["formula"]) if c and c.get("formula") else None

    @formula.setter
    def formula(self, f):
        self.sheet.set(self.c1, self.r1, f)

    @property
    def text(self):
        return [[self.sheet.display(c, r) for c in range(self.c1, self.c2 + 1)]
                for r in range(self.r1, self.r2 + 1)]

    def set_style(self, patch):
        self.sheet.set_style_range(self.c1, self.r1, self.c2, self.r2, patch)
        return self

    @property
    def number_format(self):
        return self.sheet.get_style(self.c1, self.r1).get("numfmt", "General")

    @number_format.setter
    def number_format(self, fmt):
        self.set_style({"numfmt": fmt})

    def clear(self, contents=True, formats=False):
        self.sheet.clear_range(self.c1, self.r1, self.c2, self.r2, contents, formats)
        return self

    def merge(self):
        self.sheet.merge(self.c1, self.r1, self.c2, self.r2)
        return self

    def unmerge(self):
        self.sheet.unmerge(self.c1, self.r1, self.c2, self.r2)
        return self

    def sort(self, key_col=1, ascending=True):
        self.sheet.sort_range(self.c1, self.r1, self.c2, self.r2, key_col, ascending)
        return self

    @property
    def rows(self):
        return [Range(self.sheet, self.c1, r, self.c2, r) for r in range(self.r1, self.r2 + 1)]

    @property
    def columns(self):
        return [Range(self.sheet, c, self.r1, c, self.r2) for c in range(self.c1, self.c2 + 1)]

    def __iter__(self):
        return iter(self.cells)

    def __repr__(self):
        return f"<Range {self.sheet.name}!{self.address}>"


class Worksheet:
    def __init__(self, book, name, index=0):
        self.book = book
        self.name = name
        self.index = index
        self._cells: dict = {}       # (col,row) -> {raw?, formula?, value, style}
        self.merges: list = []       # (c1,r1,c2,r2)
        self.col_widths: dict = {}   # col -> px
        self.row_heights: dict = {}  # row -> px
        self.freeze = None           # (col,row) 冻结分割点
        self.tab_color = None
        self.hidden = False
        self._used_max = (0, 0)
        self.cond_formats: list = []  # 条件格式规则（v2.1）

    # -------------------------------------------------- 引擎协议
    def _value(self, c, r):
        cell = self._cells.get((c, r))
        return cell.get("value") if cell else None

    def max_row(self):
        return self._used_max[1]

    def max_col(self):
        return self._used_max[0]

    def _touch(self, c, r):
        mc, mr = self._used_max
        self._used_max = (max(mc, c), max(mr, r))

    # -------------------------------------------------- 读写
    def cell(self, col, row=None):
        if isinstance(col, str):
            pos = parse_a1(col.replace("$", ""))
            if pos is None or pos[0] is None or pos[1] is None:
                raise ValueError(f"无效单元格地址: {col}")
            col, row = pos
        return Cell(self, col, row)

    def range(self, ref=None, c1=None, r1=None, c2=None, r2=None):
        # 兼容 range(c1, r1, c2, r2) 的直观位置调用（首参为整数时重映射）
        if (isinstance(ref, int) and not isinstance(ref, bool)
                and r1 is not None and r2 is None):
            ref, c1, r1, c2, r2 = None, ref, c1, r1, c2
        if isinstance(ref, str):
            if ":" in ref:
                a, b = ref.split(":", 1)
                p1, p2 = parse_a1(a.replace("$", "")), parse_a1(b.replace("$", ""))
                return Range(self, p1[0] or 1, p1[1] or 1,
                             p2[0] or self.max_col() or 1, p2[1] or self.max_row() or 1)
            p = parse_a1(ref.replace("$", ""))
            if p is None:
                raise ValueError(f"无效区域: {ref}")
            return Range(self, p[0] or 1, p[1] or 1, p[0] or 1, p[1] or 1)
        return Range(self, c1, r1, c2 if c2 is not None else c1, r2 if r2 is not None else r1)

    def __getitem__(self, key):
        if isinstance(key, str):
            return self.range(key) if ":" in key else self.cell(key)
        if isinstance(key, tuple):
            return self.cell(*key)
        raise KeyError(key)

    def _set_raw(self, c, r, value, recalc=True):
        """写入字面量或公式（内部，不推撤销）。"""
        if c < 1 or r < 1 or c > MAX_COL or r > MAX_ROW:
            raise ValueError("超出表格范围")
        key = (c, r)
        cell = self._cells.setdefault(key, {})
        self._touch(c, r)
        engine = self.book.engine
        if isinstance(value, str) and value.startswith("="):
            formula = value[1:]
            cell["formula"] = formula
            cell.pop("raw", None)
            engine.set_formula(self.name, c, r, formula)
            if recalc:
                engine.recalc(changed_keys=[engine.key(self.name, c, r)])
        else:
            if isinstance(value, str):
                n = to_number(value)
                if not is_error(n) and value.strip() and not value.startswith(" "):
                    value = n
            cell["raw"] = value
            cell["value"] = value
            cell.pop("formula", None)
            engine.remove_formula(self.name, c, r)
            if recalc:
                engine.recalc(changed_keys=[engine.key(self.name, c, r)])

    def set(self, c, r, value):
        self.book._push_undo({self.name: [(c, r)]})
        self._set_raw(c, r, value)
        self.book._notify_change()

    def set_formula(self, c, r, formula):
        if not formula.startswith("="):
            formula = "=" + formula
        self.set(c, r, formula)

    def display(self, c, r):
        cell = self._cells.get((c, r))
        if not cell:
            return ""
        v = cell.get("value")
        if v is None:
            return ""
        fmt = self.get_style(c, r).get("numfmt", "General")
        return format_value(v, fmt)

    def get_style(self, c, r):
        cell = self._cells.get((c, r))
        sid = cell.get("style") if cell else None
        if sid is None:
            return dict(DEFAULT_STYLE)
        return copy.deepcopy(self.book.styles[sid])

    def set_style_range(self, c1, r1, c2, r2, patch):
        self.book._push_undo({self.name: [(c, r)
                                          for r in range(r1, r2 + 1)
                                          for c in range(c1, c2 + 1)]})
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                cell = self._cells.setdefault((c, r), {})
                self._touch(c, r)
                base = self.book.styles[cell["style"]] if cell.get("style") is not None else DEFAULT_STYLE
                merged = _merge_style(base, patch)
                cell["style"] = self.book._intern_style(merged)
        self.book._notify_change()

    def clear_range(self, c1, r1, c2, r2, contents=True, formats=False):
        self.book._push_undo({self.name: [(c, r)
                                           for r in range(r1, r2 + 1)
                                           for c in range(c1, c2 + 1)]})
        engine = self.book.engine
        changed = []
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                cell = self._cells.get((c, r))
                if not cell:
                    continue
                if contents:
                    engine.remove_formula(self.name, c, r)
                    changed.append(engine.key(self.name, c, r))
                    if formats:
                        self._cells.pop((c, r), None)
                    else:
                        cell.pop("raw", None)
                        cell.pop("formula", None)
                        cell["value"] = None
                elif formats:
                    cell.pop("style", None)
        engine.recalc(changed_keys=changed)
        self.book._notify_change()

    # -------------------------------------------------- 合并/尺寸/冻结
    def merge(self, c1, r1, c2, r2):
        self.book._push_undo_meta(self.name)
        self.unmerge(c1, r1, c2, r2, push=False)
        self.merges.append((c1, r1, c2, r2))
        self.book._notify_change()

    def unmerge(self, c1, r1, c2, r2, push=True):
        if push:
            self.book._push_undo_meta(self.name)
        self.merges = [m for m in self.merges
                       if not (m[0] <= c2 and m[2] >= c1 and m[1] <= r2 and m[3] >= r1)]
        if push:
            self.book._notify_change()

    def merge_at(self, c, r):
        for m in self.merges:
            if m[0] <= c <= m[2] and m[1] <= r <= m[3]:
                return m
        return None

    def set_col_width(self, col, px):
        self.book._push_undo_meta(self.name)
        self.col_widths[col] = max(20, min(800, float(px)))
        self.book._notify_change()

    def set_row_height(self, row, px):
        self.book._push_undo_meta(self.name)
        self.row_heights[row] = max(14, min(600, float(px)))
        self.book._notify_change()

    def set_freeze(self, col, row):
        self.book._push_undo_meta(self.name)
        self.freeze = (col, row) if (col > 1 or row > 1) else None
        self.book._notify_change()

    # -------------------------------------------------- 行列操作
    def insert_rows(self, at, count=1):
        self.book._push_undo()
        self._shift_cells(axis="row", at=at, delta=count)
        self.book._notify_change()

    def delete_rows(self, at, count=1):
        self.book._push_undo()
        self._shift_cells(axis="row", at=at, delta=-count, delete=True)
        self.book._notify_change()

    def insert_cols(self, at, count=1):
        self.book._push_undo()
        self._shift_cells(axis="col", at=at, delta=count)
        self.book._notify_change()

    def delete_cols(self, at, count=1):
        self.book._push_undo()
        self._shift_cells(axis="col", at=at, delta=-count, delete=True)
        self.book._notify_change()

    def _shift_cells(self, axis, at, delta, delete=False):
        new_cells = {}
        for (c, r), cell in self._cells.items():
            pos = r if axis == "row" else c
            if delete and at <= pos < at + abs(delta):
                continue
            if pos >= at:
                pos += delta
            if axis == "row":
                new_cells[(c, pos)] = cell
            else:
                new_cells[(pos, r)] = cell
        self._cells = new_cells
        self._used_max = (max((c for c, _ in new_cells), default=0),
                          max((r for _, r in new_cells), default=0))
        self.merges = [(c1, r1 + (delta if axis == "row" and r1 >= at else 0),
                        c2, r2 + (delta if axis == "row" and r2 >= at else 0))
                       if axis == "row" else
                       (c1 + (delta if c1 >= at else 0), r1,
                        c2 + (delta if c2 >= at else 0), r2)
                       for (c1, r1, c2, r2) in self.merges]
        self.book.engine.rebuild_all()

    # -------------------------------------------------- 排序/查找
    def sort_range(self, c1, r1, c2, r2, key_col=1, ascending=True):
        self.book._push_undo({self.name: [(c, r)
                                          for r in range(r1, r2 + 1)
                                          for c in range(c1, c2 + 1)]})
        kc = c1 + key_col - 1
        rows = []
        for r in range(r1, r2 + 1):
            row_cells = {c: self._cells.get((c, r)) for c in range(c1, c2 + 1)}
            key_val = row_cells.get(kc, {}).get("value") if row_cells.get(kc) else None
            rows.append((key_val, row_cells))
        import functools

        def _cmp(a, b):
            av, bv = a[0], b[0]
            a_null = av is None or av == ""
            b_null = bv is None or bv == ""
            if a_null and b_null:
                return 0
            if a_null:
                return 1
            if b_null:
                return -1
            if is_error(av) and is_error(bv):
                return 0
            if is_error(av):
                return 1
            if is_error(bv):
                return -1
            return compare_values(av, bv)

        rows.sort(key=functools.cmp_to_key(_cmp), reverse=not ascending)
        for i, (_, row_cells) in enumerate(rows):
            r = r1 + i
            for c in range(c1, c2 + 1):
                cell = row_cells.get(c)
                if cell:
                    self._cells[(c, r)] = cell
                else:
                    self._cells.pop((c, r), None)
        self.book.engine.rebuild_all()
        self.book._notify_change()

    def find_all(self, query, match_case=False, whole_cell=False):
        results = []
        q = query if match_case else query.casefold()
        for (c, r), cell in self._cells.items():
            v = cell.get("value")
            text = to_text(v)
            hay = text if match_case else text.casefold()
            hit = (hay == q) if whole_cell else (q in hay)
            if hit:
                results.append({"col": c, "row": r, "address": f"{num_to_col(c)}{r}",
                                "value": v, "text": text})
        results.sort(key=lambda x: (x["row"], x["col"]))
        return results

    def replace_all(self, query, replacement, match_case=False):
        query_str = str(query or "")
        if not query_str:
            return 0
        # 先确定将要变更的单元格，再推差量撤销快照
        targets = []
        for (c, r), cell in self._cells.items():
            v = cell.get("value")
            if isinstance(v, str) and not cell.get("formula"):
                new = (v.replace(query_str, str(replacement or "")) if match_case
                       else re.sub(re.escape(query_str), str(replacement or ""), v, flags=re.IGNORECASE))
                if new != v:
                    targets.append((c, r))
        if not targets:
            return 0
        self.book._push_undo({self.name: targets})
        count = 0
        for c, r in targets:
            v = self._cells[(c, r)].get("value")
            if match_case:
                new = v.replace(query_str, str(replacement or ""))
            else:
                new = re.sub(re.escape(query_str), str(replacement or ""), v, flags=re.IGNORECASE)
            self._set_raw(c, r, new, recalc=False)
            count += 1
        self.book._recalc_keys([(self.name, c, r) for c, r in targets])
        self.book._notify_change()
        return count

    # -------------------------------------------------- 条件格式（v2.1）
    CF_OPERATORS = ("gt", "gte", "lt", "lte", "eq", "ne",
                    "between", "not_between", "contains", "not_contains",
                    "blank", "not_blank")

    def add_cond_format(self, rect, op, value=None, value2=None, style=None, rule_id=None):
        """新增条件格式规则。rect 为 (c1,r1,c2,r2)；style 为 {bg,color,bold,italic} 补丁。"""
        c1, r1, c2, r2 = rect
        rect = (min(c1, c2), min(r1, r2), max(c1, c2), max(r1, r2))
        op = str(op or "").lower()
        if op not in self.CF_OPERATORS:
            raise ValueError(f"不支持的条件操作符: {op}（可选：{'/'.join(self.CF_OPERATORS)}）")
        if op in ("gt", "gte", "lt", "lte", "eq", "ne", "contains", "not_contains",
                  "between", "not_between") and (value is None or value == ""):
            raise ValueError("请填写条件比较值")
        if op == "between" and (value2 is None or value2 == ""):
            raise ValueError("between 条件需要两个比较值")
        if op in ("blank", "not_blank"):
            value = None
        patch = {k: v for k, v in (style or {}).items() if k in ("bg", "color", "bold", "italic")}
        if not patch:
            patch = {"bg": "#FFF3CD"}  # 默认淡黄高亮
        rid = rule_id or f"cf{len(self.cond_formats) + 1}_{id(self) % 100000}"
        rule = {"id": rid, "range": rect, "op": op, "value": value,
                "value2": value2, "style": patch}
        self.cond_formats.append(rule)
        return rule

    def remove_cond_format(self, rule_id: str) -> int:
        before = len(self.cond_formats)
        self.cond_formats = [r for r in self.cond_formats if r.get("id") != rule_id]
        return before - len(self.cond_formats)

    @staticmethod
    def _cf_cmp(v, expected):
        """数值优先比较，失败退字符串比较；无法比较返回 None。"""
        try:
            a = float(str(v).strip()) if v is not None and str(v).strip() != "" else None
        except (TypeError, ValueError):
            a = None
        try:
            b = float(str(expected).strip())
        except (TypeError, ValueError):
            b = None
        if a is not None and b is not None:
            return (a > b) - (a < b)
        sv, se = str(v or ""), str(expected or "")
        if sv == se:
            return 0
        if not sv or not se:
            return None
        return (sv > se) - (sv < se)

    @classmethod
    def _cond_match(cls, v, op: str, expected, expected2=None) -> bool:
        if op == "blank":
            return v is None or v == ""
        if op == "not_blank":
            return not (v is None or v == "")
        if op == "contains":
            return str(expected or "").casefold() in str(v or "").casefold()
        if op == "not_contains":
            return str(expected or "").casefold() not in str(v or "").casefold()
        if op in ("between", "not_between"):
            cmp1 = cls._cf_cmp(v, expected)
            cmp2 = cls._cf_cmp(v, expected2)
            lo, hi = expected, expected2
            if cls._cf_cmp(expected, expected2) is not None and cls._cf_cmp(expected, expected2) > 0:
                lo, hi = expected2, expected
            inside = (cmp1 is not None and cmp1 >= 0) and (cmp2 is not None and cmp2 <= 0)
            # 顺序可能翻转，再按规范区间判一次
            inside = inside or (cls._cf_cmp(v, lo) is not None and cls._cf_cmp(v, lo) >= 0
                                and cls._cf_cmp(v, hi) is not None and cls._cf_cmp(v, hi) <= 0)
            return inside if op == "between" else not inside
        cmp = cls._cf_cmp(v, expected)
        if cmp is None:
            return False
        return {"gt": cmp > 0, "gte": cmp >= 0, "lt": cmp < 0,
                "lte": cmp <= 0, "eq": cmp == 0, "ne": cmp != 0}[op]

    def cond_style(self, c, r) -> dict:
        """命中所有条件规则时合并出的样式补丁（按登记顺序叠加）。"""
        patch: dict = {}
        for rule in self.cond_formats:
            c1, r1, c2, r2 = rule["range"]
            if not (c1 <= c <= c2 and r1 <= r <= r2):
                continue
            v = (self._cells.get((c, r)) or {}).get("value")
            if self._cond_match(v, rule["op"], rule.get("value"), rule.get("value2")):
                patch.update(rule.get("style") or {})
        return patch

    def display_style(self, c, r) -> dict:
        """基础样式 + 条件格式覆盖，供网格渲染使用（保存文件仍写基础样式）。"""
        st = self.get_style(c, r)
        patch = self.cond_style(c, r)
        if patch:
            st = _merge_style(st, patch)
        return st

    # -------------------------------------------------- 脚本辅助
    @property
    def used_range(self):
        mc, mr = self._used_max
        return Range(self, 1, 1, max(1, mc), max(1, mr))

    def to_records(self, header_row=1):
        """把工作表转为字典列表（首行为表头），供脚本/邮件数据交换。"""
        mc, mr = self._used_max
        if mr < header_row + 1 or mc < 1:
            return []
        headers = [to_text(self._value(c, header_row)) or f"列{c}" for c in range(1, mc + 1)]
        records = []
        for r in range(header_row + 1, mr + 1):
            rec = {headers[c - 1]: self._value(c, r) for c in range(1, mc + 1)}
            if any(v is not None for v in rec.values()):
                records.append(rec)
        return records

    def append_row(self, values):
        mr = self._used_max[1]
        self.range(1, mr + 1, len(values), mr + 1).value = list(values)

    def append_rows(self, rows):
        mr = self._used_max[1]
        coords = [(c, r) for i, row in enumerate(rows)
                  for c in range(1, len(row) + 1)
                  for r in [mr + 1 + i]]
        self.book._push_undo({self.name: coords})
        for i, row in enumerate(rows):
            for j, v in enumerate(row):
                self._set_raw(j + 1, mr + 1 + i, v, recalc=False)
        self.book._recalc_keys([(self.name, c, r) for c, r in coords])
        self.book._notify_change()

    def __repr__(self):
        return f"<Worksheet {self.name!r}>"


class Workbook:
    def __init__(self, name="未命名工作簿"):
        self.name = name
        self.path = None
        self.styles: list = [copy.deepcopy(DEFAULT_STYLE)]
        self._style_index: dict = {}
        self.sheets: list = []
        self.names: dict = {}        # 定义名称 -> (sheet,c,r) 或 (sheet,c1,r1,c2,r2)
        self.engine = FormulaEngine(self)
        self._undo: list = []
        self._redo: list = []
        self._dirty_keys: set = set()
        self._lock = threading.RLock()
        self._change_cb = None
        self.add_sheet("Sheet1")

    # -------------------------------------------------- 样式池
    def _intern_style(self, style: dict) -> int:
        key = repr(sorted(style.items(), key=lambda kv: kv[0]))
        if key in self._style_index:
            return self._style_index[key]
        sid = len(self.styles)
        self.styles.append(copy.deepcopy(style))
        self._style_index[key] = sid
        return sid

    # -------------------------------------------------- 工作表管理
    def add_sheet(self, name=None, index=None):
        if name is None:
            i = 1
            while f"Sheet{i}" in [s.name for s in self.sheets]:
                i += 1
            name = f"Sheet{i}"
        if any(s.name == name for s in self.sheets):
            raise ValueError(f"工作表已存在: {name}")
        ws = Worksheet(self, name)
        if index is None:
            self.sheets.append(ws)
        else:
            self.sheets.insert(index, ws)
        self._reindex()
        return ws

    def remove_sheet(self, name):
        if len(self.sheets) <= 1:
            raise ValueError("至少保留一个工作表")
        self._push_undo()
        self.sheets = [s for s in self.sheets if s.name != name]
        self._reindex()
        self.engine.rebuild_all()
        self._notify_change()

    def rename_sheet(self, old, new):
        ws = self.get_sheet(old)
        if any(s.name == new for s in self.sheets):
            raise ValueError(f"工作表已存在: {new}")
        self._push_undo()
        ws.name = new
        self.engine.rebuild_all()
        self._notify_change()

    def _reindex(self):
        for i, s in enumerate(self.sheets):
            s.index = i

    def get_sheet(self, name):
        for s in self.sheets:
            if s.name == name:
                return s
        raise KeyError(f"工作表不存在: {name}")

    @property
    def active_sheet(self):
        return self.sheets[self._active_index] if hasattr(self, "_active_index") else self.sheets[0]

    def set_active(self, name):
        self._active_index = self.get_sheet(name).index

    # -------------------------------------------------- 脚本访问
    def __getitem__(self, key):
        return self.get_sheet(key)

    def sheet_names(self):
        return [s.name for s in self.sheets]

    @property
    def workbook_name(self):
        return self.name

    # -------------------------------------------------- 引擎协议
    def get_cell(self, sheet, col, row):
        try:
            ws = self.get_sheet(sheet)
        except KeyError:
            return None
        return ws._cells.get((col, row))

    def set_value(self, sheet, col, row, value):
        ws = self.get_sheet(sheet)
        cell = ws._cells.setdefault((col, row), {})
        cell["value"] = value
        ws._touch(col, row)

    def resolve_name(self, name):
        return self.names.get(name) or self.names.get(name.upper())

    def max_row(self, sheet):
        try:
            return self.get_sheet(sheet).max_row()
        except KeyError:
            return 0

    def max_col(self, sheet):
        try:
            return self.get_sheet(sheet).max_col()
        except KeyError:
            return 0

    def iter_formulas(self):
        for ws in self.sheets:
            for (c, r), cell in ws._cells.items():
                if cell.get("formula"):
                    yield ws.name, c, r, cell["formula"]

    # -------------------------------------------------- 定义名称
    def define_name(self, name, sheet, ref):
        if ":" in ref:
            a, b = ref.split(":", 1)
            p1, p2 = parse_a1(a.replace("$", "")), parse_a1(b.replace("$", ""))
            self.names[name] = (sheet, p1[0], p1[1], p2[0], p2[1])
        else:
            p = parse_a1(ref.replace("$", ""))
            self.names[name] = (sheet, p[0], p[1])

    # -------------------------------------------------- 撤销重做
    def _snapshot(self):
        return {
            "sheets": [(ws.name, copy.deepcopy(ws._cells), list(ws.merges),
                        dict(ws.col_widths), dict(ws.row_heights), ws.freeze,
                        ws.tab_color, ws.hidden) for ws in self.sheets],
            "styles": copy.deepcopy(self.styles),
            "names": dict(self.names),
            "active": getattr(self, "_active_index", 0),
        }

    def _restore(self, snap):
        old_by_name = {s.name: s for s in self.sheets}
        restored = []
        for (name, cells, merges, cw, rh, freeze, tab, hidden) in snap["sheets"]:
            ws = old_by_name.get(name) or Worksheet(self, name)
            ws._cells = cells
            ws.merges = merges
            ws.col_widths = cw
            ws.row_heights = rh
            ws.freeze = freeze
            ws.tab_color = tab
            ws.hidden = hidden
            ws._used_max = (max((c for c, _ in cells), default=0),
                            max((r for _, r in cells), default=0))
            restored.append(ws)
        self.sheets = restored
        self._reindex()
        self.styles = snap["styles"]
        self._style_index = {repr(sorted(s.items(), key=lambda kv: kv[0])): i
                             for i, s in enumerate(self.styles)}
        self.names = snap["names"]
        self._active_index = snap["active"]
        self.engine.rebuild_all()

    # ---- v2.1 差量撤销：cells（受影响单元格）/ meta（合并·行列尺寸·冻结）/ full（结构操作）
    def _capture_cells(self, sheets: dict) -> dict:
        out = {}
        for name, coords in (sheets or {}).items():
            try:
                ws = self.get_sheet(name)
            except KeyError:
                continue
            out[name] = {(c, r): copy.deepcopy(ws._cells.get((c, r))) for c, r in coords}
        return out

    def _capture_meta(self, name: str) -> dict:
        try:
            ws = self.get_sheet(name)
        except KeyError:
            return {"sheet": name, "missing": True}
        return {"sheet": name, "merges": list(ws.merges),
                "col_widths": dict(ws.col_widths),
                "row_heights": dict(ws.row_heights),
                "freeze": ws.freeze}

    def _push_undo(self, coords: dict | None = None):
        """coords = {sheet_name: [(c,r),...]} 时记录差量条目；None 记录全量快照。"""
        if coords:
            entry = {"type": "cells",
                     "sheets": self._capture_cells(coords),
                     "names": dict(self.names),
                     "active": getattr(self, "_active_index", 0)}
        else:
            entry = {"type": "full", "snap": self._snapshot()}
        self._undo.append(entry)
        if len(self._undo) > 60:
            self._undo.pop(0)
        self._redo.clear()

    def _push_undo_meta(self, name: str):
        entry = {"type": "meta", **self._capture_meta(name)}
        self._undo.append(entry)
        if len(self._undo) > 60:
            self._undo.pop(0)
        self._redo.clear()

    def _capture_inverse(self, entry: dict) -> dict:
        kind = entry.get("type")
        if kind == "full":
            return {"type": "full", "snap": self._snapshot()}
        if kind == "meta":
            return {"type": "meta", **self._capture_meta(entry.get("sheet", ""))}
        return {"type": "cells", "sheets": self._capture_cells(entry.get("sheets", {})),
                "names": dict(self.names),
                "active": getattr(self, "_active_index", 0)}

    def _clamp_style_ids(self, rec: dict) -> dict:
        """全量还原可能回退样式池长度：越界的 style id 降级为默认样式。"""
        sid = rec.get("style")
        if sid is not None and sid >= len(self.styles):
            rec.pop("style", None)
        return rec

    def _apply_entry(self, entry: dict):
        kind = entry.get("type")
        if kind == "full":
            self._restore(entry["snap"])
            return
        if kind == "meta":
            if entry.get("missing"):
                return
            try:
                ws = self.get_sheet(entry["sheet"])
            except KeyError:
                return
            ws.merges = list(entry.get("merges") or [])
            ws.col_widths = dict(entry.get("col_widths") or {})
            ws.row_heights = dict(entry.get("row_heights") or {})
            ws.freeze = entry.get("freeze")
            return
        # cells 差量还原：撤销/重做均只恢复受影响单元格并增量重算
        engine = self.engine
        changed: list = []
        for name, cells in (entry.get("sheets") or {}).items():
            try:
                ws = self.get_sheet(name)
            except KeyError:
                continue
            for (c, r), saved in cells.items():
                key = engine.key(name, c, r)
                cur = ws._cells.get((c, r))
                if cur and cur.get("formula"):
                    engine.remove_formula(name, c, r)
                if saved is None:
                    ws._cells.pop((c, r), None)
                else:
                    rec = copy.deepcopy(saved)
                    self._clamp_style_ids(rec)
                    ws._cells[(c, r)] = rec
                    if rec.get("formula"):
                        engine.set_formula(name, c, r, rec["formula"])
                ws._touch(c, r)
                changed.append(key)
        self.names = dict(entry.get("names") or {})
        self._active_index = entry.get("active", 0)
        engine.recalc(changed_keys=changed)

    def undo(self):
        if not self._undo:
            return False
        entry = self._undo.pop()
        self._redo.append(self._capture_inverse(entry))
        self._apply_entry(entry)
        self._notify_change()
        return True

    def redo(self):
        if not self._redo:
            return False
        entry = self._redo.pop()
        self._undo.append(self._capture_inverse(entry))
        self._apply_entry(entry)
        self._notify_change()
        return True

    # -------------------------------------------------- 重算辅助
    def _recalc_dirty(self):
        self.engine.recalc(full=True)

    def _recalc_keys(self, keys):
        """按变更单元格增量重算（v2.1：批量写入/撤销/替换不再全表重建）。"""
        self.engine.recalc(changed_keys=keys)

    def _notify_change(self):
        if self._change_cb:
            try:
                self._change_cb()
            except Exception:
                pass

    def recalc_all(self):
        self.engine.recalc(full=True)
        self._notify_change()

    # -------------------------------------------------- 便捷写入
    def set_cell(self, sheet, address, value):
        self.get_sheet(sheet)[address].value = value

    def get_cell_value(self, sheet, address):
        return self.get_sheet(sheet)[address].value

    def __repr__(self):
        return f"<Workbook {self.name!r} sheets={self.sheet_names()}>"
