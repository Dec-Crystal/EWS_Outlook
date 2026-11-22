"""按主题关键词把邮件移动到归档文件夹（归档/发票、归档/报价…），文件夹不存在时自动创建。"""
def entry(ctx, mails):
    for m in mails:
        subj = m.get("subject") or ""
        if "发票" in subj:
            folder = "归档/发票"
        elif "报价" in subj or "询价" in subj:
            folder = "归档/报价"
        else:
            folder = "归档/其他"
        ctx.ensure_folder(folder)
        ctx.move_to_folder(folder)
        ctx.log(f"「{subj}」→ {folder}")
