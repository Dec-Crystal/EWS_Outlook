# -*- coding: utf-8 -*-
"""示例：把指定主题（可选限定日期）的收件箱邮件转发给自己。

使用方法（小白友好）：
1. 修改下面两个常量，或直接在工作流的「触发条件」里设置主题和收件时间：
   - TARGET_SUBJECT：要转发的邮件标题（精确匹配，留空 = 不限标题）
   - TARGET_DATE  ：只转发某一天收到的邮件，如 "2026-11-22"（留空 = 不限日期）
2. 在「自动化工作流」中新建工作流：
   触发条件选择「主题 等于 …」和「收件时间 是某一天 / 是今天」，执行动作选择
   「执行本地命令/脚本 → Python 脚本 → 本脚本」，保存后启动引擎即可。
3. 也可以不设条件，把所有过滤逻辑写在下方 entry() 中，由脚本自行判断。

脚本运行时可用变量：
    mails  本次命中的邮件列表（每项含 subject / sender_email / ts / body 等）
    ctx    邮件操作助手（forward / reply / mark_read / move_to_folder / log）
    me     当前登录账号的邮箱地址
"""

TARGET_SUBJECT = ""    # 例如 "月度报表"；留空表示不过滤标题
TARGET_DATE = ""       # 例如 "2026-11-22"；留空表示不过滤日期


def entry(ctx, mails):
    # 支持通过 args 临时覆盖：args = {"subject": "标题", "date": "2026-11-22"}
    _args = globals().get("args") or {}
    subject_filter = TARGET_SUBJECT or _args.get("subject", "")
    date_filter = TARGET_DATE or _args.get("date", "")
    forwarded = 0
    for m in mails:
        subject = (m.get("subject") or "").strip()
        received = str(m.get("ts") or "")[:10]   # 收件时间 YYYY-MM-DD
        if subject_filter and subject != subject_filter:
            ctx.log(f"跳过（标题不匹配）：{subject}")
            continue
        if date_filter and received and received != date_filter[:10]:
            ctx.log(f"跳过（日期不匹配）：{subject} 收于 {received}")
            continue
        to = [me] if me else []
        if not to:
            ctx.log("无法确定本机账号邮箱，跳过转发")
            continue
        ctx.forward(to)
        forwarded += 1
        ctx.log(f"已转发「{subject}」给 {me}")
    print(f"共转发 {forwarded} 封邮件")
