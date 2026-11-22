"""把附件目录里所有 .xlsx/.csv 追加汇总成一个 汇总.xlsx，输出到 OUTPUT_DIR。"""
import glob, csv, os
from openpyxl import Workbook, load_workbook
from pathlib import Path

def entry(ctx, mails):
    out = Path(OUTPUT_DIR) / f"汇总_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    wb = Workbook(); ws = wb.active; ws.title = "汇总"
    n = 0
    for f in sorted(glob.glob(os.path.join(ATTACH_DIR, "*.xlsx")) +
                    glob.glob(os.path.join(ATTACH_DIR, "*.csv"))):
        if f.lower().endswith(".csv"):
            with open(f, newline="", encoding="utf-8-sig", errors="replace") as fh:
                for row in csv.reader(fh):
                    ws.append(row); n += 1
        else:
            src = load_workbook(f, data_only=True)
            for sh in src.worksheets:
                for row in sh.iter_rows(values_only=True):
                    ws.append(list(row)); n += 1
    wb.save(out)
    ctx.log(f"汇总 {n} 行 → {out.name}")
