"""把当前工作表导出为 CSV，保存到 OUTPUT_DIR。"""
import csv
from pathlib import Path

def entry(ctx):
    ws = ctx.sheet()
    out = Path(OUTPUT_DIR) / f"{ws.name}_{datetime.now():%Y%m%d_%H%M%S}.csv"
    with open(out, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        for r in range(1, ws.max_row() + 1):
            w.writerow([ws.cell(c, r).value for c in range(1, ws.max_col() + 1)])
    ctx.log(f"已导出 CSV：{out.name}")
