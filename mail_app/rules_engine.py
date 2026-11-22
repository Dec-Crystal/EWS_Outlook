# -*- coding: utf-8 -*-
"""规则引擎：条件 DSL 求值 + 动作编排。纯逻辑，不依赖 exchangelib，便于单元测试。

条件结构：
    {"type": "all" | "any" | "not", "conditions": [ ...嵌套或叶子... ]}
叶子条件：
    {"field": "subject", "operator": "contains", "value": "发票"}
动作结构：
    {"type": "move", "folder": "归档/发票"} 等，见 ACTION_TYPES。
"""
from __future__ import annotations

import logging
import re
from datetime import datetime, timedelta, timezone

log = logging.getLogger("ews_terminal.rules")

FIELD_ALIASES = {
    "subject": "subject", "主题": "subject",
    "sender": "sender", "from": "sender", "发件人": "sender",
    "sender_email": "sender_email",
    "to": "to", "收件人": "to",
    "cc": "cc", "抄送": "cc",
    "body": "body", "正文": "body",
    "has_attachment": "has_attachment", "attachment": "has_attachment", "附件": "has_attachment",
    "is_read": "is_read", "read": "is_read", "已读": "is_read",
    "importance": "importance", "重要性": "importance",
    "size": "size", "大小": "size",
    "folder": "folder", "文件夹": "folder",
    "categories": "categories", "分类": "categories",
    "age_days": "age_days", "邮件年龄": "age_days",
    "received_date": "received_date", "收件时间": "received_date", "发件时间": "received_date",
}

TEXT_OPERATORS = ["contains", "not_contains", "equals", "not_equals",
                  "starts_with", "ends_with", "regex", "in", "not_in"]
NUM_OPERATORS = ["equals", "not_equals", "gt", "gte", "lt", "lte"]
BOOL_OPERATORS = ["is_true", "is_false"]
DATE_OPERATORS = ["date_today", "date_on", "date_before", "date_after",
                  "date_between", "date_last_n_days"]
ALL_OPERATORS = sorted(set(TEXT_OPERATORS + NUM_OPERATORS + BOOL_OPERATORS + DATE_OPERATORS + ["exists"]))

ACTION_TYPES = [
    "move", "copy", "delete", "mark_read", "flag", "categorize",
    "forward", "reply", "save_attachments", "webhook", "run_command", "stop",
]

FIELD_LABELS = {
    "subject": "主题", "sender": "发件人", "sender_email": "发件人邮箱",
    "to": "收件人", "cc": "抄送", "body": "正文",
    "has_attachment": "有附件", "is_read": "已读", "importance": "重要性",
    "size": "大小(字节)", "folder": "所在文件夹", "categories": "分类",
    "age_days": "邮件年龄(天)", "received_date": "收件时间(日期)",
}
OPERATOR_LABELS = {    "contains": "包含", "not_contains": "不包含", "equals": "等于", "not_equals": "不等于",
    "starts_with": "开头是", "ends_with": "结尾是", "regex": "正则匹配",
    "in": "属于列表", "not_in": "不属于列表",
    "gt": "大于", "gte": "大于等于", "lt": "小于", "lte": "小于等于",
    "is_true": "为真", "is_false": "为假", "exists": "非空",
    "date_today": "是今天", "date_on": "是某一天", "date_before": "早于某天",
    "date_after": "晚于某天", "date_between": "介于两日期之间", "date_last_n_days": "最近 N 天内",
}
ACTION_LABELS = {
    "move": "移动到文件夹", "copy": "复制到文件夹", "delete": "删除",
    "mark_read": "标记已读/未读", "flag": "标记旗标", "categorize": "设置分类",
    "forward": "转发", "reply": "自动回复", "save_attachments": "保存附件",
    "webhook": "调用 Webhook", "run_command": "执行本地命令/脚本", "stop": "停止后续规则",
}


class StopProcessing(Exception):
    """动作 stop 触发的哨兵异常，用于中断后续规则。"""


def _norm(value) -> str:
    return str(value if value is not None else "").casefold()


def _as_list(value) -> list:
    if value is None:
        return []
    if isinstance(value, (list, tuple, set)):
        return list(value)
    return [value]


def _field_value(msg: dict, field: str):
    field = FIELD_ALIASES.get(field, field)
    if field == "sender":
        return msg.get("sender") or msg.get("sender_email") or ""
    if field == "age_days":
        ts = msg.get("ts")
        if not ts:
            return 0
        try:
            dt = datetime.fromisoformat(str(ts))
            if dt.tzinfo is None:
                dt = dt.replace(tzinfo=timezone.utc)
            return max(0.0, (datetime.now(timezone.utc) - dt).total_seconds() / 86400)
        except (ValueError, TypeError):
            return 0
    if field == "received_date":
        ts = msg.get("ts")
        if not ts:
            return None
        try:
            dt = datetime.fromisoformat(str(ts))
            if dt.tzinfo is not None:
                dt = dt.astimezone().replace(tzinfo=None)
            return dt.date().isoformat()
        except (ValueError, TypeError):
            return None
    return msg.get(field)


def _to_number(value):
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def _to_date(value):
    """把任意输入解析为 date；支持 date/datetime、'2026-11-22'、'2026/11/22'、'今天/昨日' 等。"""
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if hasattr(value, "year") and hasattr(value, "month") and hasattr(value, "day"):
        return value
    s = str(value).strip().lower()
    today = datetime.now().date()
    if s in ("today", "今天", "今日"):
        return today
    if s in ("yesterday", "昨天", "昨日"):
        return today - timedelta(days=1)
    if s in ("tomorrow", "明天", "明日"):
        return today + timedelta(days=1)
    s = s.replace("/", "-").replace(".", "-")
    try:
        return datetime.strptime(s[:10], "%Y-%m-%d").date()
    except ValueError:
        return None


def _eval_date_operator(op: str, actual, expected) -> bool:
    """收件时间类判断。actual 是 'YYYY-MM-DD'，expected 可含 {date, date2, days}。"""
    d = _to_date(actual)
    if d is None:
        return False
    if op == "date_today":
        return d == datetime.now().date()
    if op == "date_on":
        return d == _to_date((expected or {}).get("date") if isinstance(expected, dict) else expected)
    if op == "date_before":
        target = _to_date((expected or {}).get("date") if isinstance(expected, dict) else expected)
        return target is not None and d < target
    if op == "date_after":
        target = _to_date((expected or {}).get("date") if isinstance(expected, dict) else expected)
        return target is not None and d > target
    if op == "date_between":
        exp = expected or {}
        start = _to_date(exp.get("date"))
        end = _to_date(exp.get("date2"))
        if start is None or end is None:
            return False
        if start > end:
            start, end = end, start
        return start <= d <= end
    if op == "date_last_n_days":
        exp = expected or {}
        try:
            n = int(exp.get("days") if isinstance(exp, dict) else exp)
        except (TypeError, ValueError):
            return False
        if n <= 0:
            return False
        start = datetime.now().date() - timedelta(days=n - 1)
        return start <= d <= datetime.now().date()
    return False


def eval_operator(operator: str, actual, expected) -> bool:
    op = (operator or "contains").lower()
    try:
        if op == "is_true":
            return bool(actual)
        if op == "is_false":
            return not bool(actual)
        if op == "exists":
            return actual not in (None, "", [], {})
        if op in ("gt", "gte", "lt", "lte"):
            a, b = _to_number(actual), _to_number(expected)
            if a is None or b is None:
                return False
            return {"gt": a > b, "gte": a >= b, "lt": a < b, "lte": a <= b}[op]
        if op in DATE_OPERATORS:
            return _eval_date_operator(op, actual, expected)
        if op == "regex":
            return re.search(str(expected), str(actual or ""), re.IGNORECASE) is not None
        if op in ("in", "not_in"):
            options = [_norm(x) for x in _as_list(expected)]
            values = [_norm(x) for x in _as_list(actual)] or [_norm(actual)]
            hit = any(v in options for v in values)
            return hit if op == "in" else not hit
        if op in ("equals", "not_equals"):
            values = [_norm(x) for x in _as_list(actual)] or [_norm(actual)]
            hit = _norm(expected) in values
            return hit if op == "equals" else not hit
        # 文本类
        haystacks = [_norm(x) for x in _as_list(actual)] or [_norm(actual)]
        needle = _norm(expected)
        if op == "contains":
            return any(needle in h for h in haystacks)
        if op == "not_contains":
            return all(needle not in h for h in haystacks)
        if op == "starts_with":
            return any(h.startswith(needle) for h in haystacks)
        if op == "ends_with":
            return any(h.endswith(needle) for h in haystacks)
        log.warning("未知操作符：%s", operator)
        return False
    except re.error as exc:
        log.warning("正则表达式无效 %r: %s", expected, exc)
        return False


def eval_condition(cond: dict, msg: dict) -> bool:
    if not isinstance(cond, dict):
        return False
    ctype = (cond.get("type") or "all").lower()
    children = cond.get("conditions")
    if children is not None:
        results = [eval_condition(c, msg) for c in children]
        if ctype == "any":
            return any(results)
        if ctype == "not":
            return not any(results)
        return all(results)  # all（空条件视为匹配）
    # 叶子
    field = cond.get("field", "")
    operator = cond.get("operator", "contains")
    return eval_operator(operator, _field_value(msg, field), cond.get("value"))


def rule_matches(rule: dict, msg: dict) -> bool:
    if not rule.get("enabled", True):
        return False
    return eval_condition(rule.get("condition") or {"type": "all", "conditions": []}, msg)


def render_template(template: str, msg: dict) -> str:
    """简单模板替换：{{subject}} {{sender}} {{sender_email}} {{date}} {{body}} {{folder}}"""
    out = str(template or "")
    mapping = {
        "subject": msg.get("subject", ""),
        "sender": msg.get("sender", ""),
        "sender_email": msg.get("sender_email", ""),
        "date": str(msg.get("ts", "")),
        "body": msg.get("body", ""),
        "folder": msg.get("folder", ""),
    }
    for key, value in mapping.items():
        out = out.replace("{{" + key + "}}", str(value))
    return out


def execute_actions(rule: dict, msg: dict, ctx) -> list:
    """依次执行规则动作。ctx 需提供与 ACTION_TYPES 对应的方法。"""
    results = []
    for action in rule.get("actions", []):
        atype = (action.get("type") or "").lower()
        if atype not in ACTION_TYPES:
            results.append({"action": atype, "ok": False, "detail": f"未知动作类型: {atype}"})
            continue
        try:
            if atype == "stop":
                results.append({"action": atype, "ok": True, "detail": "停止后续规则"})
                raise StopProcessing()
            detail = _dispatch(atype, action, msg, ctx)
            results.append({"action": atype, "ok": True, "detail": detail or "完成"})
        except StopProcessing:
            raise
        except Exception as exc:
            log.warning("规则 %s 动作 %s 执行失败: %s", rule.get("name", "?"), atype, exc)
            results.append({"action": atype, "ok": False, "detail": str(exc)})
    return results


def _dispatch(atype: str, action: dict, msg: dict, ctx):
    if atype == "move":
        return ctx.move_to_folder(action.get("folder", ""))
    if atype == "copy":
        return ctx.copy_to_folder(action.get("folder", ""))
    if atype == "delete":
        return ctx.delete(hard=bool(action.get("hard", False)))
    if atype == "mark_read":
        return ctx.mark_read(bool(action.get("value", True)))
    if atype == "flag":
        return ctx.flag(action.get("value", "Flagged"))
    if atype == "categorize":
        cats = action.get("categories", [])
        if isinstance(cats, str):
            cats = [c.strip() for c in cats.split(",") if c.strip()]
        return ctx.categorize(cats, mode=action.get("mode", "set"))
    if atype == "forward":
        to = action.get("to", [])
        if isinstance(to, str):
            to = [t.strip() for t in to.split(",") if t.strip()]
        return ctx.forward(to)
    if atype == "reply":
        return ctx.reply(render_template(action.get("body", ""), msg),
                         html=bool(action.get("html", False)))
    if atype == "save_attachments":
        return ctx.save_attachments(action.get("folder") or None)
    if atype == "webhook":
        return ctx.webhook(action.get("url", ""), action.get("method", "POST"))
    if atype == "run_command":
        command = action.get("command", "")
        if command.startswith("@script:"):
            # 脚本库脚本：无需启用本地命令开关
            return ctx.run_script(command[8:].strip(), action.get("args") or {})
        return ctx.run_command(command)
    raise ValueError(f"未实现的动作: {atype}")
