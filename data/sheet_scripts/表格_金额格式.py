"""把工作表中所有数值单元格格式化为两位小数。"""
def entry(ctx):
    ws = ctx.sheet()
    n = 0
    for r in range(1, ws.max_row() + 1):
        for c in range(1, ws.max_col() + 1):
            v = ws.cell(c, r).value
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                ws.cell(c, r).number_format = "0.00"; n += 1
    ctx.log(f"已格式化 {n} 个数值单元格")
