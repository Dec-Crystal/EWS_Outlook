# -*- coding: utf-8 -*-
"""示例：询价单规范化 + 报价合计（销售台常用）。

假设当前工作表第 1 行是表头，其中包含「金额」列（也可识别为 价格 / 报价 / amount / price）。
脚本会做三件事：
1. 清洗所有文本：去除首尾空格、全角空格，统一常见的报价单位符号；
2. 把金额列转为数字并按「千分位 + 两位小数」格式显示；
3. 在数据末尾追加一行「合计」，并对金额列求和。

用法：在「自动化处理」菜单里选中本脚本点「执行」；或修改下方的常量后直接运行。
"""

AMOUNT_HEADERS = ("金额", "价格", "报价", "成交价", "amount", "price", "px")
TOTAL_LABEL = "合计"


def entry(ctx):
    ws = ctx.sheet()  # 当前活动工作表
    if ws.max_row() < 2:
        ctx.log("表格没有数据行，无需处理。")
        return

    # 1) 读取表头（第 1 行），定位「金额」列
    grid = ws.range(1, 1, max(ws.max_col(), 1), 1).value
    if grid and isinstance(grid[0], (list, tuple)):
        headers = list(grid[0])
    else:
        headers = list(grid) if isinstance(grid, (list, tuple)) else [grid]
    headers = [str(h).strip() if h is not None else "" for h in headers]

    amount_col = None
    for i, h in enumerate(headers):
        if h.lower() in {x.lower() for x in AMOUNT_HEADERS}:
            amount_col = i + 1
            break

    if amount_col is None:
        ctx.log(f"未找到金额列（可识别：{' / '.join(AMOUNT_HEADERS)}），仅做文本清洗。")

    # 2) 逐行清洗文本 + 规范化金额
    total = 0.0
    for r in range(1, ws.max_row() + 1):
        for c in range(1, ws.max_col() + 1):
            v = ws.cell(c, r).value
            if isinstance(v, str):
                cleaned = v.replace("\u3000", " ").strip()
                cleaned = cleaned.replace("￥", "").replace("¥", "")
                if cleaned != v:
                    ws.cell(c, r).value = cleaned
            if amount_col and c == amount_col and r > 1:
                num = _to_number(ws.cell(c, r).value)
                if num is not None:
                    ws.cell(c, r).value = num
                    ws.cell(c, r).number_format = "#,##0.00"
                    total += num

    # 3) 追加合计行
    next_row = ws.max_row() + 1
    ws.cell(1, next_row).value = TOTAL_LABEL
    if amount_col:
        ws.cell(amount_col, next_row).value = round(total, 2)
        ws.cell(amount_col, next_row).number_format = "#,##0.00"

    ctx.log(f"完成：共 {ws.max_row()} 行，合计 {round(total, 2)}。")
    ctx.log("如要落盘，请在脚本末尾调用 ctx.save(r'D:/报价/结果.xlsx')。")


def _to_number(v):
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    if isinstance(v, str):
        s = v.replace(",", "").replace("，", "").replace("￥", "").replace("¥", "").strip()
        try:
            return float(s)
        except ValueError:
            return None
    return None
