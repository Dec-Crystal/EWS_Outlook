"""按第一列分组、对第二列求和，结果写入新工作表「汇总」。"""
def entry(ctx):
    ws = ctx.sheet()
    agg = {}
    for r in range(2, ws.max_row() + 1):
        k = ws.cell(1, r).value
        v = ws.cell(2, r).value
        try: agg[k] = agg.get(k, 0) + float(v)
        except (TypeError, ValueError): pass
    name = "汇总"
    if name not in ctx.sheets():
        ctx.wb.add_sheet(name)
    out = ctx.sheet(name)
    out.range("A1:B1").value = ["分组", "合计"]
    for i, (k, v) in enumerate(agg.items(), start=2):
        out.range(f"A{i}:B{i}").value = [k, round(v, 2)]
    ctx.log(f"透视汇总 {len(agg)} 组 → 工作表「汇总」")
