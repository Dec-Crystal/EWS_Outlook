"""扫描正文中的金额（¥/￥/$ 后跟数字），求和后写 CSV 到 OUTPUT_DIR。"""
import re, csv
from pathlib import Path

def entry(ctx, mails):
    total = 0.0; rows = []
    for m in mails:
        body = m.get("body") or ""
        for amount in re.findall(r"[¥￥$]\s*(\d+(?:,\d{3})*(?:\.\d+)?)", body):
            val = float(amount.replace(",", ""))
            total += val
            rows.append([m.get("subject"), amount, val])
    if rows:
        out = Path(OUTPUT_DIR) / f"金额汇总_{datetime.now():%Y%m%d_%H%M%S}.csv"
        with open(out, "w", newline="", encoding="utf-8-sig") as fh:
            w = csv.writer(fh); w.writerow(["主题", "原始金额", "数值"])
            w.writerows(rows); w.writerow(["合计", "", round(total, 2)])
        ctx.log(f"金额合计 {round(total,2)} → {out.name}")
    else:
        ctx.log("正文中未发现金额")
