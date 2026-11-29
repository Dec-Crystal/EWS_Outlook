"""筛选出包含关键词的行，导出为 CSV 到 OUTPUT_DIR。"""
import csv
from pathlib import Path

def entry(ctx):
    ws = ctx.sheet()
    kw = (args.get("keyword") if isinstance(args, dict) else None) or "报价"
    hits = 0
    out = Path(OUTPUT_DIR) / f"筛选_{datetime.now():%Y%m%d_%H%M%S}.csv"
    with open(out, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        for r in range(1, ws.max_row() + 1):
            row = [ws.cell(c, r).value for c in range(1, ws.max_col() + 1)]
            if r == 1 or any(kw in str(v) for v in row):
                w.writerow(row); hits += 1
    ctx.log(f"按「{kw}」筛选出 {hits} 行 → {out.name}")
