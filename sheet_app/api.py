# -*- coding: utf-8 -*-
"""PyExcel Studio 的 JS Bridge：所有方法返回 {ok, data} / {ok: False, error}。

与邮件端 Api 挂在同一 pywebview js_api 上，形成统一的“自定义协议”：
前端通过 pywebview.api.sheet_* 操作表格，通过其它方法操作邮件，
工作流动作在 Python 侧跨模块调用，避免前端拼接业务数据。
"""
from __future__ import annotations

import functools
import logging
import re
from pathlib import Path

from . import xlsx_io
from .model import MAX_COL, MAX_ROW, Workbook
from .formula.parser import col_to_num, parse_a1, num_to_col

log = logging.getLogger("sheet.api")

MAX_CELLS = 12000  # 单次网格请求上限，防止误传超大区域


def guard(fn):
    @functools.wraps(fn)
    def wrapper(*args, **kwargs):
        try:
            return {"ok": True, "data": fn(*args, **kwargs)}
        except Exception as exc:
            log.warning("表格接口 %s 失败: %s", fn.__name__, exc, exc_info=True)
            return {"ok": False, "error": str(exc) or exc.__class__.__name__}
    return wrapper


class SheetApi:
    """可混入 mail_app.api.Api，也可独立实例化。"""

    def __init__(self):
        self.wb = Workbook("工作簿1")
        self.sheet_change_cb = None
        self._clipboard = None  # 会话内剪贴板：由 sheet_copy/cut 写入

    # -------------------------------------------------------------- 内部
    def _ws(self, name=None):
        return self.wb.get_sheet(name) if name else self.wb.active_sheet

    def _sheet_notify(self):
        if self.sheet_change_cb:
            try:
                self.sheet_change_cb()
            except Exception:
                pass

    @staticmethod
    def _addr(ref):
        ref = str(ref or "A1").replace("$", "").upper()
        pos = parse_a1(ref)
        if not pos or pos[0] is None or pos[1] is None:
            raise ValueError(f"无效单元格地址: {ref}")
        return pos[0], pos[1]

    @staticmethod
    def _ref_range(ref):
        """解析 A1 / A1:B5（含 $ 绝对引用），返回规范化的 (c1,r1,c2,r2)。"""
        text = str(ref or "A1").replace("$", "").upper()
        left, _, right = text.partition(":")
        c1, r1 = SheetApi._addr(left or "A1")
        c2, r2 = SheetApi._addr(right or left or "A1")
        return min(c1, c2), min(r1, r2), max(c1, c2), max(r1, r2)

    @staticmethod
    def _check_area(c1, r1, c2, r2):
        if (c2 - c1 + 1) * (r2 - r1 + 1) > MAX_CELLS:
            raise ValueError("区域过大，请缩小范围")

    # -------------------------------------------------------------- 状态
    @guard
    def sheet_state(self):
        return {
            "name": self.wb.name,
            "path": self.wb.path,
            "sheets": self.wb.sheet_names(),
            "active": self.wb.active_sheet.name,
            "max_row": self.wb.active_sheet.max_row(),
            "max_col": self.wb.active_sheet.max_col(),
        }

    @guard
    def sheet_new(self, name="工作簿1"):
        self.wb = Workbook(name or "工作簿1")
        self._sheet_notify()
        return self.sheet_state()["data"]

    @guard
    def sheet_grid(self, sheet=None, c1=1, r1=1, c2=20, r2=60):
        """返回可见网格快照：值 / 显示文本 / 公式 / 样式，前端据此渲染。"""
        c1, r1 = max(1, int(c1)), max(1, int(r1))
        c2, r2 = max(c1, int(c2)), max(r1, int(r2))
        if (c2 - c1 + 1) * (r2 - r1 + 1) > MAX_CELLS:
            raise ValueError("请求区域过大")
        ws = self._ws(sheet)
        values, texts, formulas, styles = [], [], [], []
        for r in range(r1, r2 + 1):
            values.append([ws._value(c, r) for c in range(c1, c2 + 1)])
            texts.append([ws.display(c, r) for c in range(c1, c2 + 1)])
            formulas.append([(ws._cells.get((c, r), {}).get("formula") or "")
                             for c in range(c1, c2 + 1)])
            # v2.1：显示样式 = 基础样式 + 条件格式命中覆盖（保存文件仍写基础样式）
            styles.append([ws.display_style(c, r) for c in range(c1, c2 + 1)])
        return {
            "sheet": ws.name, "c1": c1, "r1": r1, "c2": c2, "r2": r2,
            "values": values, "texts": texts, "formulas": formulas, "styles": styles,
            "col_widths": {str(k): v for k, v in ws.col_widths.items()},
            "row_heights": {str(k): v for k, v in ws.row_heights.items()},
            "merges": list(ws.merges),
            "freeze": list(ws.freeze) if ws.freeze else None,
            "sheets": self.wb.sheet_names(),
            "max_row": ws.max_row(), "max_col": ws.max_col(),
        }

    # -------------------------------------------------------------- 编辑
    @guard
    def sheet_set(self, sheet, address, value):
        ws = self._ws(sheet)
        ws.set(*self._addr(address), value)
        self._sheet_notify()
        cell = ws._cells.get(self._addr(address), {})
        return {"value": cell.get("value"), "text": ws.display(*self._addr(address)),
                "formula": cell.get("formula")}

    @guard
    def sheet_set_range(self, sheet, address, values):
        ws = self._ws(sheet)
        c, r = self._addr(address)
        ws.range(c, r, c + max(0, len(values or []) - 1),
                 r + max(0, len(values[0]) - 1) if values and isinstance(values[0], list) else r).value = values
        self._sheet_notify()
        return {"ok": True}

    @guard
    def sheet_style(self, sheet, ref, patch):
        ws = self._ws(sheet)
        a, b = (str(ref).split(":", 1) + [str(ref)])[:2] if ":" in str(ref) else (str(ref), str(ref))
        c1, r1 = self._addr(a)
        c2, r2 = self._addr(b)
        ws.set_style_range(c1, r1, c2, r2, dict(patch or {}))
        self._sheet_notify()
        return ws.get_style(c1, r1)

    @guard
    def sheet_merge(self, sheet, ref, unmerge=False):
        ws = self._ws(sheet)
        a, b = (str(ref).split(":", 1) + [str(ref)])[:2] if ":" in str(ref) else (str(ref), str(ref))
        c1, r1 = self._addr(a)
        c2, r2 = self._addr(b)
        if unmerge:
            ws.unmerge(c1, r1, c2, r2)
        else:
            ws.merge(c1, r1, c2, r2)
        self._sheet_notify()
        return list(ws.merges)

    @guard
    def sheet_size(self, sheet, axis, index, px):
        ws = self._ws(sheet)
        if axis == "col":
            ws.set_col_width(int(index), float(px))
        elif axis == "row":
            ws.set_row_height(int(index), float(px))
        else:
            raise ValueError("axis 仅支持 col / row")
        self._sheet_notify()
        return True

    @guard
    def sheet_freeze(self, sheet, col, row):
        ws = self._ws(sheet)
        ws.set_freeze(int(col), int(row))
        self._sheet_notify()
        return list(ws.freeze) if ws.freeze else None

    @guard
    def sheet_undo(self):
        ok = self.wb.undo()
        self._sheet_notify()
        return ok

    @guard
    def sheet_redo(self):
        ok = self.wb.redo()
        self._sheet_notify()
        return ok

    @guard
    def sheet_recalc(self):
        self.wb.recalc_all()
        self._sheet_notify()
        return True

    @guard
    def sheet_find(self, sheet, query, match_case=False):
        return self._ws(sheet).find_all(str(query or ""), bool(match_case))

    # -------------------------------------------------------------- 高级操作
    @guard
    def sheet_copy(self, sheet=None, ref="A1", cut=False):
        """复制/剪切区域到工作簿会话内剪贴板。"""
        ws = self._ws(sheet)
        c1, r1, c2, r2 = self._ref_range(ref)
        self._check_area(c1, r1, c2, r2)
        payload = []
        for r in range(r1, r2 + 1):
            row = []
            for c in range(c1, c2 + 1):
                cell = ws._cells.get((c, r))
                row.append(None if not cell else {
                    "raw": cell.get("raw"), "value": cell.get("value"),
                    "formula": cell.get("formula"), "style": ws.get_style(c, r),
                })
            payload.append(row)
        self._clipboard = {"cells": payload, "cut": bool(cut),
                           "src": (ws.name, c1, r1, c2, r2)}
        return {"rows": len(payload), "cols": len(payload[0]) if payload else 0, "cut": bool(cut)}

    @guard
    def sheet_paste(self, sheet=None, address="A1", mode="all"):
        """粘贴剪贴板；mode: all（值+公式+样式）| values（仅值）。"""
        clip = getattr(self, "_clipboard", None)
        if not clip or not clip.get("cells"):
            raise ValueError("剪贴板为空，请先复制或剪切")
        if mode not in ("all", "values"):
            raise ValueError("mode 仅支持 all / values")
        ws = self._ws(sheet)
        c0, r0 = self._addr(address)
        data = clip["cells"]
        height = len(data)
        width = max((len(row) for row in data), default=0)
        if c0 + width - 1 > MAX_COL or r0 + height - 1 > MAX_ROW:
            raise ValueError("粘贴区域超出工作表边界")
        # v2.1：差量撤销（目标区域 + 剪切源区域）+ 增量重算，替代全表重建
        undo_coords = {ws.name: [(c, r) for r in range(r0, r0 + height)
                                  for c in range(c0, c0 + width)]}
        if clip.get("cut"):
            _cn, _cc1, _cr1, _cc2, _cr2 = clip["src"]
            src_coords = [(c, r) for r in range(_cr1, _cr2 + 1)
                          for c in range(_cc1, _cc2 + 1)]
            if _cn in undo_coords:
                undo_coords[_cn] = undo_coords[_cn] + src_coords
            else:
                undo_coords[_cn] = src_coords
        dest_keys = []
        self.wb._push_undo(undo_coords)
        for i, row in enumerate(data):
            for j, src in enumerate(row):
                if src is None:
                    continue
                c, r = c0 + j, r0 + i
                value = ("=" + src["formula"]) if src.get("formula") else src.get("raw")
                ws._set_raw(c, r, value, recalc=False)
                dest_keys.append((ws.name, c, r))
                if mode == "all" and src.get("style"):
                    ws._cells[(c, r)]["style"] = self.wb._intern_style(dict(src["style"]))
        if clip.get("cut"):
            name, sc1, sr1, sc2, sr2 = clip["src"]
            src_ws = self.wb.get_sheet(name) if name in self.wb.sheet_names() else None
            if src_ws:
                # 同一工作表内剪切时，跳过与目标区域重叠的单元格，避免清除刚粘贴的值
                tc1, tr1 = c0, r0
                tc2, tr2 = c0 + width - 1, r0 + height - 1
                same_sheet = src_ws is ws
                for rr in range(sr1, sr2 + 1):
                    for cc in range(sc1, sc2 + 1):
                        if same_sheet and tc1 <= cc <= tc2 and tr1 <= rr <= tr2:
                            continue
                        # 先注销公式登记再清除，避免残留公式被重算复活
                        if src_ws._cells.get((cc, rr), {}).get("formula"):
                            self.wb.engine.remove_formula(src_ws.name, cc, rr)
                        src_ws._cells.pop((cc, rr), None)
                        dest_keys.append((src_ws.name, cc, rr))
            self._clipboard = None
        self.wb._recalc_keys(dest_keys)
        self._sheet_notify()
        return {"rows": height, "cols": width, "mode": mode}

    @guard
    def sheet_clear(self, sheet=None, ref="A1", contents=True, formats=False):
        """清除区域内容 / 格式。"""
        ws = self._ws(sheet)
        c1, r1, c2, r2 = self._ref_range(ref)
        self._check_area(c1, r1, c2, r2)
        ws.clear_range(c1, r1, c2, r2, bool(contents), bool(formats))
        self._sheet_notify()
        return True

    @guard
    def sheet_insert(self, sheet=None, axis="row", at=1, count=1):
        """插入行或列。axis: row | col。"""
        ws = self._ws(sheet)
        n = max(1, min(100, int(count or 1)))
        pos = max(1, int(at or 1))
        if axis == "row":
            if pos > MAX_ROW:
                raise ValueError("插入位置超出范围")
            ws.insert_rows(pos, n)
        elif axis == "col":
            if pos > MAX_COL:
                raise ValueError("插入位置超出范围")
            ws.insert_cols(pos, n)
        else:
            raise ValueError("axis 仅支持 row / col")
        self._sheet_notify()
        return {"max_row": ws.max_row(), "max_col": ws.max_col()}

    @guard
    def sheet_delete_cells(self, sheet=None, axis="row", at=1, count=1):
        """删除行或列（整行/整列左移或上移）。"""
        ws = self._ws(sheet)
        n = max(1, min(100, int(count or 1)))
        pos = max(1, int(at or 1))
        if axis == "row":
            ws.delete_rows(pos, n)
        elif axis == "col":
            ws.delete_cols(pos, n)
        else:
            raise ValueError("axis 仅支持 row / col")
        self._sheet_notify()
        return {"max_row": ws.max_row(), "max_col": ws.max_col()}

    @guard
    def sheet_sort(self, sheet=None, ref="A1", key_col=1, descending=False):
        """按区域内相对列排序。key_col 从 1 开始，相对于选区首列。"""
        ws = self._ws(sheet)
        c1, r1, c2, r2 = self._ref_range(ref)
        self._check_area(c1, r1, c2, r2)
        key = key_col
        if isinstance(key, str):
            letters = re.match(r"[A-Za-z]+", key.strip().replace("$", ""))
            if not letters:
                raise ValueError("排序列无效，请使用列字母或数字")
            key = col_to_num(letters.group(0).upper())
        ws.sort_range(c1, r1, c2, r2, max(1, int(key or 1)), not bool(descending))
        self._sheet_notify()
        return True

    @guard
    def sheet_replace(self, sheet=None, query="", replacement="", match_case=False):
        """在当前工作表内全部替换（公式不参与替换）。"""
        query = str(query or "")
        if not query:
            raise ValueError("查找内容不能为空")
        n = self._ws(sheet).replace_all(query, str(replacement or ""), bool(match_case))
        self._sheet_notify()
        return {"replaced": n}

    @guard
    def sheet_stats(self, sheet=None, ref="A1"):
        """选区统计：非空数、数值个数、求和/均值/最值。"""
        ws = self._ws(sheet)
        c1, r1, c2, r2 = self._ref_range(ref)
        self._check_area(c1, r1, c2, r2)
        nums: list[float] = []
        nonempty = 0
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                v = ws._cells.get((c, r), {}).get("value")
                if v is None or v == "":
                    continue
                nonempty += 1
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    nums.append(float(v))
        return {
            "count": nonempty, "numeric": len(nums),
            "sum": round(sum(nums), 10) if nums else None,
            "avg": round(sum(nums) / len(nums), 10) if nums else None,
            "min": min(nums) if nums else None,
            "max": max(nums) if nums else None,
        }

    @guard
    def sheet_autofit(self, sheet=None, c1=1, c2=None):
        """按内容自动调整列宽。"""
        ws = self._ws(sheet)
        start = max(1, int(c1 or 1))
        end = min(MAX_COL, int(c2) if c2 else max(start, ws.max_col()))
        if end - start > 200:
            raise ValueError("列范围过大，请分批调整")
        for c in range(start, end + 1):
            width = 64
            for r in range(1, min(ws.max_row(), 500) + 1):
                text = str(ws.display(c, r) or "")
                width = max(width, min(400, len(text) * 9 + 24))
            ws.set_col_width(c, width)
        self._sheet_notify()
        return True

    # -------------------------------------------------------------- 工作表
    @guard
    def sheet_add(self, name=None):
        ws = self.wb.add_sheet(name)
        self.wb.set_active(ws.name)
        self._sheet_notify()
        return {"sheets": self.wb.sheet_names(), "active": ws.name}

    @guard
    def sheet_activate(self, name):
        self.wb.set_active(name)
        self._sheet_notify()
        return self.wb.active_sheet.name

    @guard
    def sheet_rename(self, old, new):
        self.wb.rename_sheet(old, new)
        self._sheet_notify()
        return self.wb.sheet_names()

    @guard
    def sheet_remove(self, name):
        self.wb.remove_sheet(name)
        self._sheet_notify()
        return self.wb.sheet_names()

    # -------------------------------------------------------------- 持久化
    @guard
    def sheet_open(self, path, fmt=None):
        fmt = (fmt or Path(path).suffix.lower().lstrip(".") or "json")
        if fmt == "xlsx":
            self.wb = xlsx_io.load_xlsx(path)
        elif fmt == "csv":
            self.wb = xlsx_io.load_csv(path)
        elif fmt in ("json", "sheet"):
            self.wb = xlsx_io.load_json(path)
        else:
            raise ValueError(f"不支持的格式: {fmt}")
        self._sheet_notify()
        return self.sheet_state()["data"]

    @guard
    def sheet_save(self, path, fmt=None):
        fmt = (fmt or Path(path).suffix.lower().lstrip(".") or "json")
        if fmt == "xlsx":
            result = xlsx_io.save_xlsx(self.wb, path)
        elif fmt == "csv":
            result = xlsx_io.save_csv(self.wb.active_sheet, path)
        elif fmt in ("json", "sheet"):
            result = xlsx_io.save_json(self.wb, path)
        else:
            raise ValueError(f"不支持的格式: {fmt}")
        return {"path": result}

    @guard
    def sheet_export_xlsx(self, path):
        return {"path": xlsx_io.save_xlsx(self.wb, path)}

    @guard
    def sheet_import_xlsx(self, path):
        self.wb = xlsx_io.load_xlsx(path)
        self._sheet_notify()
        return self.sheet_state()["data"]

    # -------------------------------------------------------------- 跨文件数据连接
    @guard
    def sheet_external_info(self, path):
        """读取外部 xlsx 的工作表清单与尺寸，供连接数据对话框使用。"""
        from openpyxl import load_workbook  # noqa: PLC0415

        p = Path(str(path or "")).expanduser().resolve()
        if not p.is_file():
            raise FileNotFoundError(f"数据文件不存在：{p}")
        wb = load_workbook(p, read_only=True, data_only=True)
        try:
            return {
                "path": str(p),
                "name": p.name,
                "sheets": [
                    {"name": ws.title, "rows": ws.max_row or 0, "cols": ws.max_column or 0}
                    for ws in wb.worksheets
                ],
            }
        finally:
            wb.close()

    @guard
    def sheet_external_preview(self, path, sheet=None, cell_range=None):
        """预览外部数据文件的指定区域；与 LINK 公式使用同一读取逻辑。"""
        from .formula.functions import f_link  # noqa: PLC0415

        values = f_link(str(path or ""), sheet, cell_range)
        return {
            "sheet": str(sheet or ""),
            "range": str(cell_range or ""),
            "rows": len(values),
            "cols": len(values[0]) if values else 0,
            "values": values[:20],
        }

    # -------------------------------------------------------------- 自动化脚本库
    @guard
    def sheet_script_list(self):
        from . import scripts as scriptlib
        return {"dir": str(scriptlib.ensure_dir()), "items": scriptlib.list_scripts()}

    @guard
    def sheet_script_read(self, name):
        from . import scripts as scriptlib
        return scriptlib.read_script(name)

    @guard
    def sheet_script_save(self, name, content):
        from . import scripts as scriptlib
        return scriptlib.save_script(name, content)

    @guard
    def sheet_script_delete(self, name):
        from . import scripts as scriptlib
        return scriptlib.delete_script(name)

    @guard
    def sheet_script_new(self, name):
        from . import scripts as scriptlib
        return scriptlib.new_script(name)

    @guard
    def sheet_script_run(self, name):
        """对当前打开的工作簿执行脚本，结果会立即反映在表格里。"""
        from . import scripts as scriptlib
        result = scriptlib.run_script(name, self)
        self.wb.recalc_all()
        self._sheet_notify()
        return result

    @guard
    def sheet_script_test(self, name):
        """试运行：在临时副本上执行，不污染当前数据，且禁止保存。"""
        import tempfile
        from . import scripts as scriptlib

        with tempfile.TemporaryDirectory() as td:
            tmp = Path(td) / "__copy.xlsx"
            xlsx_io.save_xlsx(self.wb, tmp)
            copy = SheetApi()
            copy.wb = xlsx_io.load_xlsx(tmp)
            return scriptlib.run_script(name, copy, dry_run=True)

    # -------------------------------------------------------------- 数据交换
    @guard
    def sheet_records(self, sheet=None, header_row=1):
        """工作表 → 字典列表（供邮件合并等跨应用工作流使用）。"""
        return self._ws(sheet).to_records(int(header_row or 1))

    @guard
    def sheet_from_records(self, records, sheet=None):
        """字典列表 → 工作表（邮件列表导出到表格的底层能力）。"""
        rows = list(records or [])
        ws = self._ws(sheet)
        if not rows:
            return {"rows": 0}
        keys = list(dict.fromkeys(k for row in rows for k in row.keys()))
        ws.range(1, 1, len(keys), 1).value = keys
        for i, row in enumerate(rows, start=2):
            ws.range(1, i, len(keys), i).value = [row.get(k) for k in keys]
        self._sheet_notify()
        return {"rows": len(rows), "cols": len(keys)}

    # -------------------------------------------------------------- 条件格式（v2.1）
    @guard
    def sheet_cond_formats(self, sheet=None):
        """列出当前工作表的条件格式规则。"""
        from .model import num_to_col
        ws = self._ws(sheet)
        out = []
        for r in ws.cond_formats:
            c1, r1, c2, r2 = r["range"]
            out.append({"id": r["id"],
                        "ref": f"{num_to_col(c1)}{r1}:{num_to_col(c2)}{r2}",
                        "op": r["op"], "value": r.get("value"),
                        "value2": r.get("value2"), "style": r.get("style") or {}})
        return {"sheet": ws.name, "rules": out,
                "ops": list(ws.CF_OPERATORS)}

    @guard
    def sheet_cond_format_add(self, sheet=None, ref="A1:A10", op="gt", value=None,
                              value2=None, style=None):
        """给区域添加条件格式。op 见 CF_OPERATORS；style 为 {bg,color,bold,italic}。"""
        ws = self._ws(sheet)
        c1, r1, c2, r2 = self._ref_range(ref)
        rule = ws.add_cond_format((c1, r1, c2, r2), op, value,
                                  value2=value2, style=dict(style or {}))
        self._sheet_notify()
        return {"id": rule["id"], "rules": len(ws.cond_formats)}

    @guard
    def sheet_cond_format_remove(self, sheet=None, rule_id=""):
        ws = self._ws(sheet)
        removed = ws.remove_cond_format(str(rule_id or ""))
        self._sheet_notify()
        return {"removed": removed}

    # -------------------------------------------------------------- 透视表（v2.1）
    @guard
    def sheet_pivot(self, sheet=None, ref=None, header_row=1,
                    rows=None, cols=None, values=None, totals=True):
        """按「行分组 × 可选列维度 × 值聚合」生成透视表，写入新工作表。

        rows: [列名...]；cols: 列名或空；values: [{col, agg}]，agg ∈ sum/count/avg/min/max。
        """
        from . import pivot as pivotlib
        return pivotlib.generate(self.wb, sheet, ref, header_row,
                                 rows, cols, values, bool(totals))
