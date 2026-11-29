"""按整行去重当前工作表，保留首次出现。"""
def entry(ctx):
    ws = ctx.sheet()
    seen, kept = set(), 0
    for r in range(ws.max_row(), 0, -1):
        row = tuple(ws.cell(c, r).value for c in range(1, ws.max_col() + 1))
        key = repr(row)
        if key in seen:
            ws.delete_rows(r, 1)
        else:
            seen.add(key); kept += 1
    ctx.log(f"去重后保留 {kept} 行")
