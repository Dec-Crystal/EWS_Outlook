# -*- coding: utf-8 -*-
"""规则引擎 + 工作流单元测试（不依赖真实 Exchange 服务器）。"""
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "mail_app"))

import rules_engine as rules  # noqa: E402
from workflow import WorkflowRunner, safe_filename, unique_path  # noqa: E402


def msg(**kw):
    base = {
        "id": "x", "subject": "发票报销申请", "sender": "财务小王",
        "sender_email": "finance@contoso.com", "to": [], "cc": [],
        "body": "请查收本月发票附件", "ts": "2026-11-20T10:00:00+00:00",
        "is_read": False, "importance": "Normal", "has_attachment": True,
        "size": 2048, "categories": [], "folder": "inbox", "flag": "",
    }
    base.update(kw)
    return base


class TestOperators(unittest.TestCase):
    def test_contains(self):
        self.assertTrue(rules.eval_operator("contains", "发票报销", "发票"))
        self.assertFalse(rules.eval_operator("contains", "会议通知", "发票"))

    def test_case_insensitive(self):
        self.assertTrue(rules.eval_operator("contains", "URGENT Report", "urgent"))

    def test_regex(self):
        self.assertTrue(rules.eval_operator("regex", "INV-2026-001", r"INV-\d{4}-\d+"))
        self.assertFalse(rules.eval_operator("regex", "hello", r"^\d+$"))

    def test_invalid_regex(self):
        self.assertFalse(rules.eval_operator("regex", "abc", "["))

    def test_numeric(self):
        self.assertTrue(rules.eval_operator("gt", 2048, 1024))
        self.assertTrue(rules.eval_operator("lte", 100, 100))
        self.assertFalse(rules.eval_operator("gt", "abc", 1))

    def test_bool(self):
        self.assertTrue(rules.eval_operator("is_true", True, None))
        self.assertTrue(rules.eval_operator("is_false", False, None))

    def test_in_list(self):
        self.assertTrue(rules.eval_operator("in", "finance@contoso.com", ["a@x.com", "finance@contoso.com"]))
        self.assertTrue(rules.eval_operator("not_in", "other@x.com", ["a@x.com"]))

    def test_equals_list_field(self):
        self.assertTrue(rules.eval_operator("equals", ["工作", "发票"], "发票"))


class TestConditions(unittest.TestCase):
    def test_all(self):
        cond = {"type": "all", "conditions": [
            {"field": "subject", "operator": "contains", "value": "发票"},
            {"field": "has_attachment", "operator": "is_true", "value": None},
        ]}
        self.assertTrue(rules.eval_condition(cond, msg()))
        self.assertFalse(rules.eval_condition(cond, msg(has_attachment=False)))

    def test_any(self):
        cond = {"type": "any", "conditions": [
            {"field": "subject", "operator": "contains", "value": "会议"},
            {"field": "subject", "operator": "contains", "value": "发票"},
        ]}
        self.assertTrue(rules.eval_condition(cond, msg()))

    def test_not(self):
        cond = {"type": "not", "conditions": [
            {"field": "sender_email", "operator": "equals", "value": "spam@x.com"},
        ]}
        self.assertTrue(rules.eval_condition(cond, msg()))

    def test_nested(self):
        cond = {"type": "all", "conditions": [
            {"field": "has_attachment", "operator": "is_true"},
            {"type": "any", "conditions": [
                {"field": "subject", "operator": "contains", "value": "发票"},
                {"field": "subject", "operator": "contains", "value": "报销"},
            ]},
        ]}
        self.assertTrue(rules.eval_condition(cond, msg()))

    def test_empty_all_matches(self):
        self.assertTrue(rules.eval_condition({"type": "all", "conditions": []}, msg()))

    def test_alias_field(self):
        cond = {"type": "all", "conditions": [{"field": "主题", "operator": "contains", "value": "发票"}]}
        self.assertTrue(rules.eval_condition(cond, msg()))


class TestRuleMatching(unittest.TestCase):
    def test_disabled_rule(self):
        rule = {"enabled": False, "condition": {"type": "all", "conditions": []}, "actions": []}
        self.assertFalse(rules.rule_matches(rule, msg()))

    def test_template_render(self):
        out = rules.render_template("回复：{{subject}} 来自 {{sender_email}}", msg())
        self.assertIn("发票报销申请", out)
        self.assertIn("finance@contoso.com", out)


class FakeContext:
    def __init__(self):
        self.calls = []

    def move_to_folder(self, folder):
        self.calls.append(("move", folder)); return "moved"

    def categorize(self, cats, mode="set"):
        self.calls.append(("categorize", cats)); return "cat"

    def mark_read(self, value=True):
        self.calls.append(("read", value)); return "read"

    def reply(self, body, html=False):
        self.calls.append(("reply", body)); return "replied"

    def webhook(self, url, method="POST"):
        self.calls.append(("webhook", url)); return "hook"

    def run_command(self, command):
        self.calls.append(("command", command)); return "cmd"

    def save_attachments(self, folder=None):
        self.calls.append(("save", folder)); return "saved"

    def forward(self, to):
        self.calls.append(("forward", to)); return "fwd"

    def copy_to_folder(self, folder):
        self.calls.append(("copy", folder)); return "copied"

    def delete(self, hard=False):
        self.calls.append(("delete", hard)); return "deleted"

    def flag(self, value="Flagged"):
        self.calls.append(("flag", value)); return "flagged"


class TestExecuteActions(unittest.TestCase):
    def test_sequence(self):
        rule = {"name": "r", "actions": [
            {"type": "categorize", "categories": "发票,财务"},
            {"type": "move", "folder": "归档/发票"},
            {"type": "mark_read", "value": True},
        ]}
        ctx = FakeContext()
        results = rules.execute_actions(rule, msg(), ctx)
        self.assertEqual(len(results), 3)
        self.assertTrue(all(r["ok"] for r in results))
        self.assertEqual(ctx.calls[0], ("categorize", ["发票", "财务"]))
        self.assertEqual(ctx.calls[1], ("move", "归档/发票"))

    def test_stop(self):
        rule = {"name": "r", "actions": [{"type": "stop"}, {"type": "move", "folder": "x"}]}
        ctx = FakeContext()
        with self.assertRaises(rules.StopProcessing):
            rules.execute_actions(rule, msg(), ctx)
        self.assertEqual(len(ctx.calls), 0)

    def test_unknown_action(self):
        rule = {"name": "r", "actions": [{"type": "bogus"}]}
        results = rules.execute_actions(rule, msg(), FakeContext())
        self.assertFalse(results[0]["ok"])

    def test_reply_template(self):
        rule = {"name": "r", "actions": [{"type": "reply", "body": "已收到{{subject}}"}]}
        ctx = FakeContext()
        rules.execute_actions(rule, msg(), ctx)
        self.assertEqual(ctx.calls[0], ("reply", "已收到发票报销申请"))


class TestWorkflowRunner(unittest.TestCase):
    def test_dry_run(self):
        runner = WorkflowRunner(svc=None)
        rule = {"id": "1", "name": "测试", "enabled": True, "priority": 1,
                "condition": {"type": "all", "conditions": [
                    {"field": "subject", "operator": "contains", "value": "发票"}]},
                "actions": [{"type": "move", "folder": "归档"}]}
        out = runner.run_rules(msg(), item=None, rule_list=[rule], dry_run=True)
        self.assertEqual(out["matched"], ["测试"])
        self.assertTrue(out["dry_run"])

    def test_priority_order_and_stop(self):
        runner = WorkflowRunner(svc=None)
        r1 = {"id": "1", "name": "先", "enabled": True, "priority": 1,
              "condition": {"type": "all", "conditions": []},
              "actions": [{"type": "stop"}]}
        r2 = {"id": "2", "name": "后", "enabled": True, "priority": 2,
              "condition": {"type": "all", "conditions": []},
              "actions": [{"type": "mark_read", "value": True}]}
        out = runner.run_rules(msg(), item=None, rule_list=[r2, r1], dry_run=False)
        self.assertTrue(out["stopped"])
        self.assertEqual(out["matched"], ["先"])

    def test_command_disabled(self):
        runner = WorkflowRunner(svc=None)
        runner.cfg["workflow"]["allow_command_action"] = False
        with self.assertRaises(PermissionError):
            runner.run_command("echo hi", msg())

    def test_webhook_invalid_url(self):
        runner = WorkflowRunner(svc=None)
        with self.assertRaises(ValueError):
            runner.webhook("ftp://x", "POST", msg())


class TestFileUtils(unittest.TestCase):
    def test_safe_filename(self):
        self.assertEqual(safe_filename('a/b\\c:d*e?f"g<h>i|j.txt'), "a_b_c_d_e_f_g_h_i_j.txt")
        self.assertEqual(safe_filename(""), "attachment")

    def test_unique_path(self):
        import tempfile
        with tempfile.TemporaryDirectory() as d:
            p = Path(d)
            first = unique_path(p, "x.txt")
            first.write_text("1")
            second = unique_path(p, "x.txt")
            self.assertNotEqual(first, second)
            self.assertTrue(second.name.startswith("x_"))


if __name__ == "__main__":
    unittest.main(verbosity=2)
