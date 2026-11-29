"""清洗所有文本单元格：去首尾空格、统一全角空格、去货币符号。"""
def entry(ctx):
    ws = ctx.sheet(); n = 0
    for r in range(1, ws.max_row() + 1):
        for c in range(1, ws.max_col() + 1):
            v = ws.cell(c, r).value
            if isinstance(v, str):
                clean = v.replace("\u3000", " ").replace("￥", "").replace("¥", "").strip()
                if clean != v:
                    ws.cell(c, r).value = clean; n += 1
    ctx.log(f"已清洗 {n} 个文本单元格")
