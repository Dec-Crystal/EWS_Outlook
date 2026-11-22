"""按主题关键词给邮件打分类标签（发票/报价/合同/其他）。"""
RULES = {"发票": "发票", "报价": "报价", "合同": "合同", "询价": "询价"}

def entry(ctx, mails):
    for m in mails:
        subj = m.get("subject") or ""
        cat = next((v for k, v in RULES.items() if k in subj), "其他")
        ctx.categorize([cat], mode="append")
        ctx.log(f"「{subj}」→ 分类 {cat}")
