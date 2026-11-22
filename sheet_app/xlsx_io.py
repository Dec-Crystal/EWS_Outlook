# -*- coding: utf-8 -*-
"""工作簿持久化：xlsx / csv / json 读写（含基础样式往返）。"""
from __future__ import annotations

import csv
import json
import re
from pathlib import Path

from .model import DEFAULT_STYLE, Workbook, Worksheet, _merge_style

_SIDE = {"thin": "thin", "medium": "medium", "thick": "thick",
         "dashed": "dash", "dotted": "dot", "double": "double"}
_SIDE_REV = {v: k for k, v in _SIDE.items()}


def _hex(color) -> str | None:
    if not color:
        return None
    s = str(color).strip().lstrip("#")
    if re.fullmatch(r"[0-9a-fA-F]{6}", s):
        return s.upper()
    if re.fullmatch(r"[0-9a-fA-F]{8}", s):
        return s[:6].upper()
    return None


def _rgb(color) -> str | None:
    if isinstance(color, str) and color.startswith("FF") and len(color) == 8:
        return "#" + color[2:]
    if isinstance(color, str) and len(color) == 6:
        return "#" + color
    return None


# ------------------------------------------------------------------ JSON
def to_dict(wb: Workbook) -> dict:
    """导出为可 JSON 序列化的字典（公式、值、样式、结构完整）。"""
    sheets = []
    for ws in wb.sheets:
        cells = {}
        for (c, r), cell in ws._cells.items():
            row = {"value": cell.get("value")}
            if cell.get("formula"):
                row["formula"] = cell["formula"]
            if cell.get("style") is not None:
                row["style"] = wb.styles[cell["style"]]
            cells[f"{c},{r}"] = row
        sheets.append({
            "name": ws.name,
            "cells": cells,
            "merges": list(ws.merges),
            "col_widths": {str(k): v for k, v in ws.col_widths.items()},
            "row_heights": {str(k): v for k, v in ws.row_heights.items()},
            "freeze": list(ws.freeze) if ws.freeze else None,
            "tab_color": ws.tab_color,
            "hidden": ws.hidden,
            "cond_formats": [
                {"id": r["id"], "range": list(r["range"]), "op": r["op"],
                 "value": r.get("value"), "value2": r.get("value2"),
                 "style": r.get("style") or {}}
                for r in getattr(ws, "cond_formats", [])
            ],
        })
    return {"name": wb.name, "sheets": sheets, "names": dict(wb.names)}


def from_dict(data: dict) -> Workbook:
    wb = Workbook(data.get("name") or "工作簿")
    wb.sheets = []
    names = {}
    for item in data.get("sheets") or []:
        ws = Worksheet(wb, item.get("name") or "Sheet1", len(wb.sheets))
        for key, cell in (item.get("cells") or {}).items():
            try:
                c, r = (int(x) for x in key.split(",")[:2])
            except (ValueError, TypeError):
                continue
            rec = {}
            if "formula" in cell and cell["formula"]:
                rec["formula"] = str(cell["formula"]).lstrip("=")
            else:
                rec["raw"] = cell.get("value")
                rec["value"] = cell.get("value")
            if "style" in cell and isinstance(cell["style"], dict):
                rec["style"] = wb._intern_style(_merge_style(DEFAULT_STYLE, cell["style"]))
            ws._cells[(c, r)] = rec
            ws._touch(c, r)
        ws.merges = [tuple(m) for m in (item.get("merges") or [])]
        for rule in (item.get("cond_formats") or []):
            try:
                rng = rule.get("range")
                if not rng or len(rng) != 4:
                    continue
                ws.cond_formats.append({
                    "id": rule.get("id"), "range": (int(rng[0]), int(rng[1]), int(rng[2]), int(rng[3])),
                    "op": rule.get("op"), "value": rule.get("value"),
                    "value2": rule.get("value2"),
                    "style": dict(rule.get("style") or {}),
                })
            except (TypeError, ValueError, KeyError):
                continue
        ws.col_widths = {int(k): float(v) for k, v in (item.get("col_widths") or {}).items()}
        ws.row_heights = {int(k): float(v) for k, v in (item.get("row_heights") or {}).items()}
        fz = item.get("freeze")
        ws.freeze = (int(fz[0]), int(fz[1])) if fz else None
        ws.tab_color = item.get("tab_color")
        ws.hidden = bool(item.get("hidden"))
        wb.sheets.append(ws)
    if not wb.sheets:
        wb.add_sheet("Sheet1")
    wb.names = dict(data.get("names") or {})
    wb._reindex()
    wb.engine.rebuild_all()
    return wb


def save_json(wb: Workbook, path: str | Path) -> str:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(to_dict(wb), ensure_ascii=False, indent=2), encoding="utf-8")
    wb.path = str(p)
    return str(p)


def load_json(path: str | Path) -> Workbook:
    p = Path(path)
    wb = from_dict(json.loads(p.read_text(encoding="utf-8")))
    wb.path = str(p)
    return wb


# ------------------------------------------------------------------ xlsx
def _apply_style(cell, st: dict) -> None:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    cell.font = Font(
        name=st.get("font") or "Calibri", size=float(st.get("size") or 11),
        bold=bool(st.get("bold")), italic=bool(st.get("italic")),
        underline="single" if st.get("underline") else None,
        strike=bool(st.get("strike")), color=_hex(st.get("color")),
    )
    bg = _hex(st.get("bg"))
    if bg:
        cell.fill = PatternFill(fill_type="solid", fgColor=bg)
    cell.alignment = Alignment(
        horizontal=st.get("halign") or None,
        vertical=st.get("valign") or "center",
        wrap_text=bool(st.get("wrap")),
    )
    specs = {}
    for edge, spec in (st.get("border") or {}).items():
        if isinstance(spec, dict) and spec.get("style"):
            specs[edge] = Side(style=_SIDE.get(spec["style"], "thin"),
                               color=_hex(spec.get("color")))
    if specs:
        cell.border = Border(**specs)
    fmt = st.get("numfmt")
    if fmt and fmt != "General":
        cell.number_format = fmt


def _read_style(cell) -> dict:
    st = dict(DEFAULT_STYLE)
    try:
        f = cell.font
        st.update(font=f.name, size=float(f.sz or 11), bold=bool(f.b), italic=bool(f.i),
                  underline=bool(f.u), strike=bool(f.strike))
        if f.color and f.color.rgb:
            st["color"] = _rgb(f.color.rgb)
        if cell.fill and cell.fill.fill_type == "solid" and cell.fill.fgColor:
            st["bg"] = _rgb(cell.fill.fgColor.rgb)
        if cell.alignment:
            st["halign"] = cell.alignment.horizontal
            st["valign"] = cell.alignment.vertical or "center"
            st["wrap"] = bool(cell.alignment.wrap_text)
        border = {}
        for edge in ("left", "right", "top", "bottom"):
            side = getattr(cell.border, edge, None)
            if side and side.style:
                border[edge] = {"style": _SIDE_REV.get(side.style, "thin"),
                                "color": _rgb(side.color.rgb) if side.color and side.color.rgb else None}
        st["border"] = border
        if cell.number_format and cell.number_format != "General":
            st["numfmt"] = cell.number_format
    except (AttributeError, TypeError, ValueError):
        pass
    return st


# ------------------------------------------------------------------ 条件格式（v2.1）
_XLSX_CF_OPS = {
    "gt": "greaterThan", "gte": "greaterThanOrEqual",
    "lt": "lessThan", "lte": "lessThanOrEqual",
    "eq": "equal", "ne": "notEqual",
    "between": "between", "not_between": "notBetween",
}
_XLSX_CF_OPS_REV = {v: k for k, v in _XLSX_CF_OPS.items()}


def _cf_formula_value(value) -> str:
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)):
        return str(value)
    return str(value if value is not None else "")


def _write_cond_formats(xws, ws) -> int:
    """把模型里的条件格式写为 xlsx 原生 cellIs 规则（Excel 打开可直接渲染）。

    contains / blank 等无 cellIs 对应操作符的规则只在应用内显示，不导出。
    """
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import Font as XlFont, PatternFill
    from .model import num_to_col

    count = 0
    for rule in getattr(ws, "cond_formats", []):
        op = _XLSX_CF_OPS.get(rule.get("op"))
        if not op:
            continue
        c1, r1, c2, r2 = rule["range"]
        ref = f"{num_to_col(c1)}{r1}:{num_to_col(c2)}{r2}"
        value, value2 = rule.get("value"), rule.get("value2")
        if op in ("between", "notBetween"):
            formula = [_cf_formula_value(value), _cf_formula_value(value2)]
        else:
            formula = [_cf_formula_value(value)]
        patch = rule.get("style") or {}
        kwargs: dict = {}
        color = _hex(patch.get("color"))
        if color or patch.get("bold"):
            kwargs["font"] = XlFont(color=color, bold=bool(patch.get("bold")))
        bg = _hex(patch.get("bg"))
        if bg:
            kwargs["fill"] = PatternFill(start_color=bg, end_color=bg, fill_type="solid")
        try:
            xws.conditional_formatting.add(
                ref, CellIsRule(operator=op, formula=formula, **kwargs))
            count += 1
        except Exception:  # noqa: BLE001 - 单条规则失败不影响保存
            pass
    return count


def _read_cond_formats(xws, ws) -> int:
    """从 xlsx 读回 cellIs 条件格式规则（其他类型如 colorScale 不导入）。"""
    count = 0
    try:
        blocks = list(xws.conditional_formatting)
    except Exception:
        return 0

    def _coerce(text):
        t = str(text).strip().strip('"')
        try:
            return float(t)
        except ValueError:
            return t

    for block in blocks:
        try:
            ranges = list(block.sqref.ranges)
        except Exception:
            continue
        rules = getattr(block, "rules", None) or []
        for rule in rules:
            if (getattr(rule, "type", "") or "") != "cellIs":
                continue
            op = _XLSX_CF_OPS_REV.get(str(getattr(rule, "operator", "") or ""))
            if not op:
                continue
            formulas = [f for f in (getattr(rule, "formula", None) or [])]
            if not formulas:
                continue
            value = _coerce(formulas[0])
            value2 = _coerce(formulas[1]) if len(formulas) > 1 else None
            patch: dict = {}
            try:
                dxf = rule.dxf
                if dxf is not None and dxf.font is not None:
                    if dxf.font.b:
                        patch["bold"] = True
                    rgbv = getattr(getattr(dxf.font, "color", None), "rgb", None)
                    if isinstance(rgbv, str) and len(rgbv) == 8:
                        patch["color"] = "#" + rgbv[2:]
                if dxf is not None and dxf.fill is not None:
                    rgbv = getattr(getattr(dxf.fill, "bgColor", None), "rgb", None)
                    if isinstance(rgbv, str) and len(rgbv) == 8:
                        patch["bg"] = "#" + rgbv[2:]
            except Exception:  # noqa: BLE001
                pass
            if not patch:
                patch = {"bg": "#FFF3CD"}
            for rng in ranges:
                rect = (rng.min_col, rng.min_row, rng.max_col, rng.max_row)
                ws.add_cond_format(rect, op, value, value2=value2, style=patch)
                count += 1
    return count


def save_xlsx(wb: Workbook, path: str | Path) -> str:
    from openpyxl import Workbook as XlWorkbook
    from openpyxl.utils import get_column_letter

    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    xl = XlWorkbook()
    xl.remove(xl.active)
    for ws in wb.sheets:
        xws = xl.create_sheet(title=ws.name[:31])
        for (c, r), cell in ws._cells.items():
            xc = xws.cell(row=r, column=c)
            if cell.get("formula"):
                xc.value = "=" + cell["formula"]
            else:
                v = cell.get("value")
                if isinstance(v, str) and v.startswith("="):
                    v = "'" + v  # 防止被误当作公式
                xc.value = v
            if cell.get("style") is not None:
                _apply_style(xc, wb.styles[cell["style"]])
        for c, px in ws.col_widths.items():
            xws.column_dimensions[get_column_letter(c)].width = max(4, px / 7)
        for r, px in ws.row_heights.items():
            xws.row_dimensions[r].height = max(8, px * 0.75)
        for m in ws.merges:
            xws.merge_cells(start_row=m[1], start_column=m[0], end_row=m[3], end_column=m[2])
        if ws.freeze:
            xws.freeze_panes = xws.cell(row=ws.freeze[1] + 1, column=ws.freeze[0] + 1)
        _write_cond_formats(xws, ws)
    xl.save(str(p))
    wb.path = str(p)
    return str(p)


def load_xlsx(path: str | Path) -> Workbook:
    from openpyxl import load_workbook

    p = Path(path)
    xl = load_workbook(str(p), data_only=False)
    wb = Workbook(p.stem)
    wb.sheets = []
    for xws in xl.worksheets:
        ws = Worksheet(wb, xws.title, len(wb.sheets))
        # v2.1 性能：相同样式的单元格共享同一次样式解析与登记
        # （openpyxl 中相同样式共享 StyleArray，以其为缓存键），
        # 大文件加载从「每格 deepcopy+repr」降为「每种样式一次」。
        style_ids: dict = {}
        for row in xws.iter_rows():
            for xc in row:
                if xc.value is None and not xc.has_style:
                    continue
                c, r = xc.column, xc.row
                rec = {}
                if xc.data_type == "f" and isinstance(xc.value, str):
                    rec["formula"] = xc.value.lstrip("=")
                    rec["value"] = None
                else:
                    rec["raw"] = xc.value
                    rec["value"] = xc.value
                if xc.has_style:
                    try:
                        skey = tuple(xc._style)
                    except Exception:
                        skey = None
                    if skey is not None and skey in style_ids:
                        rec["style"] = style_ids[skey]
                    else:
                        sid = wb._intern_style(_read_style(xc))
                        rec["style"] = sid
                        if skey is not None:
                            style_ids[skey] = sid
                ws._cells[(c, r)] = rec
                ws._touch(c, r)
        for key, dim in xws.column_dimensions.items():
            try:
                ws.col_widths[key] = float(dim.width) * 7 if dim.width else 80
            except (TypeError, ValueError):
                pass
        for key, dim in xws.row_dimensions.items():
            if dim.height:
                ws.row_heights[key] = float(dim.height) / 0.75
        for rng in xws.merged_cells.ranges:
            ws.merges.append((rng.min_col, rng.min_row, rng.max_col, rng.max_row))
        _read_cond_formats(xws, ws)
        if xws.freeze_panes and xws.freeze_panes != "A1":
            from openpyxl.utils.cell import coordinate_from_string
            col, row = coordinate_from_string(xws.freeze_panes)
            from openpyxl.utils import column_index_from_string
            ws.freeze = (column_index_from_string(col) - 1, row - 1)
        wb.sheets.append(ws)
    if not wb.sheets:
        wb.add_sheet("Sheet1")
    wb._reindex()
    wb.path = str(p)  # 先设置路径，公式中的相对外部引用才能在首次重算时解析
    wb.engine.rebuild_all()
    return wb


# ------------------------------------------------------------------ csv
def save_csv(ws: Worksheet, path: str | Path) -> str:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    mc, mr = ws.max_col(), ws.max_row()
    with p.open("w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.writer(fh)
        for r in range(1, mr + 1):
            writer.writerow([ws.display(c, r) for c in range(1, mc + 1)])
    return str(p)


def load_csv(path: str | Path, name: str = "Sheet1") -> Workbook:
    p = Path(path)
    with p.open("r", encoding="utf-8-sig", newline="") as fh:
        rows = list(csv.reader(fh))
    wb = Workbook(p.stem)
    ws = wb[wb.sheet_names()[0]]
    ws.name = name[:31] or "Sheet1"
    for r, row in enumerate(rows, start=1):
        for c, value in enumerate(row, start=1):
            ws._set_raw(c, r, value, recalc=False)
    wb.engine.recalc(full=True)
    wb.path = str(p)
    return wb
