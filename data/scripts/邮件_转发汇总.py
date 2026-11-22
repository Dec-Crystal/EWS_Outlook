"""把命中邮件合并成一份汇总正文，转发给指定收件人（默认发给自己）。"""
def entry(ctx, mails):
    lines = [f"- {m.get('subject') or '(无主题)'}（来自 {m.get('sender_email') or '未知'}）" for m in mails]
    body = "今日命中邮件汇总：\n\n" + "\n".join(lines)
    to = [me] if me else []
    if to:
        ctx.forward(to)
        ctx.log(f"已转发汇总给 {me}（{len(mails)} 封）")
    else:
        ctx.log("未配置收件人，跳过转发")
