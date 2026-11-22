# -*- coding: utf-8 -*-
"""v1.8 测试：收件时间条件与自动化脚本库。"""
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "mail_app"))

import rules_engine as rules  # noqa: E402
import scripts as scriptlib  # noqa: E402


def make_msg(day="22"):
    ts = "2026-11-22T09:30:00+08:00" if day == "today" else f"2026-11-{day}T09:30:00+08:00"
    return {"subject": "月度报表", "sender_email": "a@b.c", "ts": ts, "folder": "inbox"}


class TestDateConditions(unittest.TestCase):
    def test_received_date_field(self):
        self.assertEqual(rules._field_value(make_msg(), "received_date"), "2026-11-22")

    def test_today_operator(self):
        cond = {"type": "all", "conditions": [{"field": "received_date", "operator": "date_today", "value": ""}]}
        self.assertTrue(rules.eval_condition(cond, make_msg("today")))
        self.assertFalse(rules.eval_condition(cond, make_msg("21")))

    def test_on_before_after(self):
        ts = make_msg("22")["ts"]
        self.assertTrue(rules.eval_operator("date_on", ts, {"date": "2026-11-22"}))
        self.assertFalse(rules.eval_operator("date_on", ts, {"date": "2026-11-21"}))
        self.assertTrue(rules.eval_operator("date_before", ts, {"date": "2026-11-23"}))
        self.assertFalse(rules.eval_operator("date_before", ts, {"date": "2026-11-22"}))
        self.assertTrue(rules.eval_operator("date_after", ts, {"date": "2026-11-21"}))

    def test_between_and_last_n(self):
        ts = make_msg("22")["ts"]
        self.assertTrue(rules.eval_operator("date_between", ts, {"date": "2026-11-01", "date2": "2026-11-30"}))
        self.assertTrue(rules.eval_operator("date_between", ts, {"date": "2026-11-30", "date2": "2026-11-01"}))
        self.assertTrue(rules.eval_operator("date_last_n_days", ts, {"days": 3}))
        self.assertTrue(rules.eval_operator("date_last_n_days", ts, {"days": 1}))  # 11-22 就是今天
        self.assertFalse(rules.eval_operator("date_last_n_days", make_msg("01")["ts"], {"days": 3}))
        self.assertFalse(rules.eval_operator("date_last_n_days", ts, {"days": 0}))

    def test_alias_and_labels(self):
        self.assertEqual(rules.FIELD_ALIASES["收件时间"], "received_date")
        for op in rules.DATE_OPERATORS:
            self.assertIn(op, rules.OPERATOR_LABELS)


class DryCtx:
    svc = type("S", (), {"connected_email": "me@x.com"})()

    def __init__(self):
        self.forwarded = []

    def forward(self, to):
        self.forwarded.append(to)
        return "ok"

    def log(self, m=""):
        print(m)


class TestScriptLibrary(unittest.TestCase):
    def test_example_script_forwards_subject_match(self):
        ctx = DryCtx()
        result = scriptlib.run_script("示例_转发指定主题邮件.py", ctx,
                                      [{"subject": "月度报表", "ts": "2026-11-22T08:00:00+08:00"}],
                                      {"subject": "月度报表"})
        self.assertTrue(result["ok"], result.get("error"))
        self.assertEqual(ctx.forwarded, [["me@x.com"]])

    def test_example_script_skips_other_subject(self):
        ctx = DryCtx()
        result = scriptlib.run_script("示例_转发指定主题邮件.py", ctx,
                                      [{"subject": "其他", "ts": "2026-11-22T08:00:00+08:00"}],
                                      {"subject": "月度报表"})
        self.assertTrue(result["ok"])
        self.assertEqual(ctx.forwarded, [])

    def test_save_rejects_bad_syntax(self):
        with self.assertRaises(SyntaxError):
            scriptlib.save_script("test_bad_syntax.py", "def broken(:\n")

    def test_script_name_guard(self):
        with self.assertRaises(ValueError):
            scriptlib._safe_name("../evil.py")

    def test_dispatch_run_script(self):
        """run_command 动作带 @script: 前缀时走脚本库。"""
        executed = []

        class Ctx:
            svc = DryCtx.svc

            def run_script(self, script, args=None):
                executed.append(script)
                return "ok"

        action = {"type": "run_command", "command": "@script:示例_转发指定主题邮件.py", "args": {}}
        detail = rules._dispatch("run_command", action, make_msg(), Ctx())
        self.assertEqual(detail, "ok")
        self.assertEqual(executed, ["示例_转发指定主题邮件.py"])


if __name__ == "__main__":
    unittest.main()
