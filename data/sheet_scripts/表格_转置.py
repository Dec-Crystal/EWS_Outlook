"""转置当前工作表，结果写入新工作表「转置」。"""
def entry(ctx):
    ws = ctx.sheet()
    grid = ws.range(1, 1, ws.max_col(), ws.max_row()).value
    if grid and isinstance(grid[0], list):
        data = grid
    else:
        data = [grid]
    name = "转置"
    if name in ctx.sheets():
        ctx.wb.remove_sheet(name)
    ctx.wb.add_sheet(name)
    out = ctx.sheet(name)
    rows = len(data); cols = len(data[0]) if data else 0
    for r in range(rows):
        for c in range(cols):
            out.cell(c + 1, r + 1).value = data[r][c]
    ctx.log(f"已转置（{rows}×{cols} → {cols}×{rows}）到「转置」")
