# -*- coding: utf-8 -*-
"""透视表生成器（v2.1）：按「行分组 × 可选列维度 × 值聚合」汇总源区域，落到新工作表。

支持的聚合：sum / count / avg / min / max。
布局：首行为表头（行分组列 + 各「列维度 × 值列(聚合)」），
数据行按分组键稳定排序，末尾可选「总计」行。
"""
from __future__ import annotations

from .formula.errors import to_text

AGG_TYPES = ("sum", "count", "avg", "min", "max")
AGG_LABELS = {"sum": "求和", "count": "计数", "avg": "平均", "min": "最小", "max": "最大"}
BLANK_LABEL = "(空白)"
_HEADER_STYLE = {"bold": True, "bg": "#E8EDFF"}
_TOTAL_STYLE = {"bold": True, "bg": "#F2F4F8"}


def _display(v) -> str:
    if v is None or v == "":
        return BLANK_LABEL
    text = to_text(v)
    return text if text != "" else BLANK_LABEL


def _as_number(v):
    """能转数值则转；错误值/不可转返回 None。"""
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        s = v.strip().replace(",", "")
        if not s:
            return None
        try:
            return float(s)
        except ValueError:
            return None
    return None


def _agg(values: list, agg: str):
    nums = [x for x in (_as_number(v) for v in values) if x is not None]
    if agg == "count":
        return len([v for v in values if v is not None and v != ""])
    if not nums:
        return None
    if agg == "sum":
        return round(sum(nums), 10)
    if agg == "avg":
        return round(sum(nums) / len(nums), 10)
    if agg == "min":
        return min(nums)
    if agg == "max":
        return max(nums)
    raise ValueError(f"未知聚合方式: {agg}")


def _parse_ref(ws, ref: str):
    if not ref:
        return 1, 1, max(1, ws.max_col()), max(1, ws.max_row())
    from .formula.parser import parse_a1, col_to_num, num_to_col  # noqa: F401
    text = str(ref).replace("$", "").upper()
    left, _, right = text.partition(":")
    def _pos(t):
        p = parse_a1(t.strip())
        return (p[0] or 1, p[1] or 1) if p else (1, 1)
    c1, r1 = _pos(left)
    c2, r2 = _pos(right or left)
    return min(c1, c2), min(r1, r2), max(c1, c2), max(r1, r2)


def generate(wb, sheet_name=None, ref=None, header_row=1,
             rows=None, cols=None, values=None, totals=True):
    """生成透视表并写入新工作表，返回 {sheet, row_count, col_count, group_count}。"""
    if not values:
        raise ValueError("请至少选择一个值列与聚合方式")
    rows = [str(r) for r in (rows or []) if str(r).strip()]
    if not rows:
        raise ValueError("请至少选择一个行分组列")
    # 规范 values：[{col, agg}]；允许 ["金额"] 简写 → count
    specs = []
    for item in values:
        if isinstance(item, str):
            specs.append({"col": item, "agg": "count"})
        elif isinstance(item, dict):
            agg = str(item.get("agg") or "sum").lower()
            if agg not in AGG_TYPES:
                raise ValueError(f"聚合方式仅支持：{'/'.join(AGG_TYPES)}（收到 {agg}）")
            specs.append({"col": str(item.get("col") or ""), "agg": agg})
        else:
            raise ValueError("值列配置格式无效")
    for spec in specs:
        if not spec["col"]:
            raise ValueError("值列名称不能为空")
    col_dim = str(cols).strip() if cols and str(cols).strip() else None

    ws = wb.get_sheet(sheet_name) if sheet_name else wb.active_sheet
    c1, r1, c2, r2 = _parse_ref(ws, ref)
    header_row = max(1, int(header_row or 1))
    if r1 != header_row:
        r1 = header_row
    if r2 <= r1 or c2 < c1:
        raise ValueError("数据区域为空")
    headers = [to_text(ws._value(c, r1)) or f"列{c}" for c in range(c1, c2 + 1)]
    header_set = {h: c1 + i for i, h in enumerate(headers)}

    def _col_of(name: str) -> int:
        col = header_set.get(name, header_set.get(str(name).strip()))
        if col is None:
            raise ValueError(f"列「{name}」不在源数据表头中（表头：{'、'.join(headers)}）")
        return col

    row_cols = [_col_of(name) for name in rows]
    for spec in specs:
        spec["cc"] = _col_of(spec["col"])
    col_cc = _col_of(col_dim) if col_dim else None

    # 读取记录
    records = []
    for r in range(r1 + 1, r2 + 1):
        rec = {}
        for c in range(c1, c2 + 1):
            rec[c] = ws._value(c, r)
        if any(v is not None and v != "" for v in rec.values()):
            records.append(rec)
    if not records:
        raise ValueError("数据区域为空（表头以下没有数据行）")

    # 聚合：groups[(rowkey)][colkey][value_cc] = list of raw values
    groups: dict = {}
    col_keys: set = set()
    for rec in records:
        rowkey = tuple(_display(rec.get(cc)) for cc in row_cols)
        colkey = _display(rec.get(col_cc)) if col_cc is not None else ""
        col_keys.add(colkey)
        bucket = groups.setdefault(rowkey, {}).setdefault(colkey, {})
        for spec in specs:
            bucket.setdefault(spec["cc"], []).append(rec.get(spec["cc"]))

    sorted_col_keys = sorted(col_keys)
    sorted_rowkeys = sorted(groups.keys())

    # 输出布局
    header_cells = list(rows)
    for ck in sorted_col_keys:
        for spec in specs:
            title = f"{spec['col']}（{AGG_LABELS[spec['agg']]}）"
            header_cells.append(f"{ck} · {title}" if col_cc is not None else title)

    width = len(header_cells)
    # 生成新工作表
    base = f"透视_{ws.name}"[:28] or "透视表"
    name = base
    n = 1
    while name in wb.sheet_names():
        n += 1
        name = f"{base}_{n}"
    target = wb.add_sheet(name)

    def _row(vals, r):
        for j, v in enumerate(vals, start=1):
            target._set_raw(j, r, v, recalc=False)

    _row(header_cells, 1)
    target.set_style_range(1, 1, width, 1, dict(_HEADER_STYLE))
    out_r = 2
    for rowkey in sorted_rowkeys:
        cells = list(rowkey)
        for ck in sorted_col_keys:
            bucket = groups[rowkey].get(ck, {})
            for spec in specs:
                cells.append(_agg(bucket.get(spec["cc"], []), spec["agg"]))
        _row(cells, out_r)
        out_r += 1
    if totals:
        total_cells = ["" for _ in rows]
        for ck in sorted_col_keys:
            for spec in specs:
                all_vals = []
                for rowkey in sorted_rowkeys:
                    all_vals.extend(groups[rowkey].get(ck, {}).get(spec["cc"], []))
                total_cells.append(_agg(all_vals, spec["agg"]))
        total_cells[0] = "总计"
        _row(total_cells, out_r)
        target.set_style_range(1, out_r, width, out_r, dict(_TOTAL_STYLE))
        out_r += 1
    target._used_max = (max(width, 1), max(out_r - 1, 1))
    wb.set_active(target.name)
    wb.engine.rebuild_all()
    wb._notify_change()
    return {"sheet": target.name, "row_count": out_r - 1,
            "col_count": width, "group_count": len(sorted_rowkeys)}
