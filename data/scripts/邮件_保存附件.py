"""保存命中邮件的全部附件到附件目录，并把清单写入 OUTPUT_DIR。"""
import os, json
from pathlib import Path

def entry(ctx, mails):
    saved = []
    for m in mails:
        # ctx.save_attachments() 会把附件落到 ATTACH_DIR
        ctx.save_attachments()
        saved.append(m.get("subject", ""))
    out = Path(OUTPUT_DIR) / f"附件清单_{datetime.now():%Y%m%d_%H%M%S}.json"
    out.write_text(json.dumps({"mails": saved, "attach_dir": ATTACH_DIR}, ensure_ascii=False, indent=2), encoding="utf-8")
    ctx.log(f"已保存附件，清单写入 {out.name}")
