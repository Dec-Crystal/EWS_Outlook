"""在末列之后新增「合计」列：=第2列 × 第3列（数量×单价）。"""
def entry(ctx):
    ws = ctx.sheet()
    col = ws.max_col() + 1
    ws.cell(col, 1).value = "合计"
    for r in range(2, ws.max_row() + 1):
        ws.cell(col, r).value = f"=B{r}*C{r}"
    ctx.log(f"已新增「合计」公式列")
