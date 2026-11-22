"""向每封命中邮件的发件人自动回复一封处理回执。"""
def entry(ctx, mails):
    for m in mails:
        sender = m.get("sender") or m.get("sender_email") or "发件人"
        subj = m.get("subject") or "(无主题)"
        ctx.reply(f"已收到您的邮件「{subj}」，销售台正在处理中，稍后回复。", html=False)
        ctx.log(f"已回执：{sender}")
