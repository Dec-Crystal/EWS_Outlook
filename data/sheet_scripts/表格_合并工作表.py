"""把工作簿所有工作表纵向合并到新工作表「合并」。"""
def entry(ctx):
    name = "合并"
    if name in ctx.sheets():
        ctx.wb.remove_sheet(name)
    ctx.wb.add_sheet(name)
    dest = ctx.sheet(name)
    dr = 1
    for sname in ctx.sheets():
        if sname == name: continue
        src = ctx.sheet(sname)
        for r in range(1, src.max_row() + 1):
            row = [src.cell(c, r).value for c in range(1, src.max_col() + 1)]
            dest.range(1, dr, len(row), dr).value = row
            dr += 1
    ctx.log(f"已合并到「{name}」，共 {dr - 1} 行")
