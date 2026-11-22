"""把命中邮件的主题/发件人/时间汇总成日报 CSV 到 OUTPUT_DIR。"""
import csv
from pathlib import Path

def entry(ctx, mails):
    out = Path(OUTPUT_DIR) / f"日报_{datetime.now():%Y%m%d}.csv"
    with open(out, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh); w.writerow(["时间", "发件人", "主题"])
        for m in mails:
            w.writerow([str(m.get("ts") or "")[:19], m.get("sender_email") or "", m.get("subject") or ""])
    ctx.log(f"日报已生成：{out.name}（{len(mails)} 封）")
