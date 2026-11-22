"""把附件目录里的 .csv 逐个转成 .xlsx，输出到 OUTPUT_DIR。"""
import glob, csv, os
from openpyxl import Workbook
from pathlib import Path

def entry(ctx, mails):
    files = sorted(glob.glob(os.path.join(ATTACH_DIR, "*.csv")))
    made = []
    for f in files:
        out = Path(OUTPUT_DIR) / (Path(f).stem + ".xlsx")
        wb = Workbook(); ws = wb.active
        with open(f, newline="", encoding="utf-8-sig", errors="replace") as fh:
            for row in csv.reader(fh):
                ws.append(row)
        wb.save(out)
        made.append(out.name)
    ctx.log(f"转换 {len(made)} 个 CSV → XLSX：" + ", ".join(made))
