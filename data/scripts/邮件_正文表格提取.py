"""从正文中提取 Markdown 管道表格，转成 CSV 输出到 OUTPUT_DIR。"""
import re, csv, os
from pathlib import Path

def entry(ctx, mails):
    total = 0
    for m in mails:
        body = m.get("body") or ""
        # 匹配形如 | a | b | 的行，跳过 |---|---| 分隔行
        rows = []
        for line in body.splitlines():
            if line.strip().startswith("|") and "|" in line:
                cells = [c.strip() for c in line.strip().strip("|").split("|")]
                if all(re.fullmatch(r":?-{2,}:?", c) for c in cells if c):
                    continue
                rows.append(cells)
        if not rows:
            continue
        out = Path(OUTPUT_DIR) / f"正文表格_{m.get('subject','') or '无主题'}_{datetime.now():%H%M%S}.csv"
        with open(out, "w", newline="", encoding="utf-8-sig") as fh:
            csv.writer(fh).writerows(rows)
        total += len(rows)
        ctx.log(f"提取 {len(rows)} 行 → {out.name}")
    if not total:
        ctx.log("未在正文中发现表格")
