# -*- coding: utf-8 -*-
"""v1.10 测试：销售台自动化演示包（20 份脚本 + 测试数据 + 工作流）。"""
import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "mail_app"))

import config as cfgmod  # noqa: E402
import scripts as mail_lib  # noqa: E402
import sheet_app.scripts as sheet_lib  # noqa: E402
from seed_automation import (  # noqa: E402
    MAIL_SCRIPTS, SHEET_SCRIPTS, build_workflows, make_test_emails, make_test_data)


class FakeMailCtx:
    def __init__(self, attach_dir: Path):
        self.svc = SimpleNamespace(connected_email="me@contoso.com")
        self.attach_dir = attach_dir
        self.forwarded, self.replied, self.categorized, self.moved = [], [], [], []

    def forward(self, to): self.forwarded.append(to); return "ok"
    def reply(self, body, html=False): self.replied.append(body); return "ok"
    def mark_read(self, v=True): return "ok"
    def move_to_folder(self, f): self.moved.append(f); return "ok"
    def ensure_folder(self, path): self.moved.append("__ensure:" + path); return path
    def categorize(self, cats, mode="set"): self.categorized.append(cats); return "ok"
    def save_attachments(self, folder=None):
        data = make_test_data()
        for p in (Path(data["xlsx"]), Path(data["csv"])):
            shutil.copy(p, self.attach_dir / p.name)
        return "已保存"
    def log(self, msg=""): print(msg)


class TestSeedAutomation(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())
        self.attach_dir = self.tmp / "attach"
        self.out_dir = self.tmp / "out"
        self.attach_dir.mkdir()
        self.cfg_path = self.tmp / "config.json"
        cfg = cfgmod.DEFAULT_CONFIG
        cfg["workflow"]["attachment_dir"] = str(self.attach_dir)
        cfg["workflow"]["script_output_dir"] = str(self.out_dir)
        cfgmod.CONFIG_PATH = self.cfg_path
        cfgmod.save_config(cfg)

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)
        cfgmod.CONFIG_PATH = ROOT / "data" / "config.json"

    def test_all_scripts_compile(self):
        for name, content in list(MAIL_SCRIPTS.items()) + list(SHEET_SCRIPTS.items()):
            compile(content, name, "exec")
        self.assertEqual(len(MAIL_SCRIPTS), 11)   # 含端到端浏览器上传脚本
        self.assertEqual(len(SHEET_SCRIPTS), 10)

    def test_mail_scripts_run_without_error(self):
        mails = make_test_emails()
        for name in MAIL_SCRIPTS:
            if name == "邮件_处理并上传.py":
                continue  # 需真实浏览器 + 测试网页，见 test_v21_browser 集成测试
            ctx = FakeMailCtx(self.attach_dir)
            r = mail_lib.run_script(name, ctx, mails)
            self.assertTrue(r["ok"], f"{name} 失败: {r.get('error')}")

    def test_mail_scripts_produce_outputs(self):
        mails = make_test_emails()
        ctx = FakeMailCtx(self.attach_dir)
        self.assertTrue(mail_lib.run_script("邮件_CSV转Excel.py", ctx, mails)["ok"])
        self.assertTrue(mail_lib.run_script("邮件_XLSX汇总.py", ctx, mails)["ok"])
        self.assertTrue(mail_lib.run_script("邮件_正文表格提取.py", ctx, mails)["ok"])
        self.assertTrue(mail_lib.run_script("邮件_金额汇总.py", ctx, mails)["ok"])
        self.assertTrue(mail_lib.run_script("邮件_日报汇总.py", ctx, mails)["ok"])
        produced = [p.name for p in self.out_dir.iterdir()]
        self.assertTrue(any(n.endswith(".xlsx") for n in produced), produced)
        self.assertTrue(any(n.endswith(".csv") for n in produced), produced)

    def test_sheet_scripts_run_and_export(self):
        from sheet_app.api import SheetApi
        api = SheetApi()
        ws = api.wb.active_sheet
        ws.range("A1:C1").value = [["产品", "金额", "备注"]]
        ws.range("A2:C5").value = [["EURUSD", 1.08, "即期"], ["XAUUSD", 2345.6, "黄金"],
                                   ["GBPUSD", 1.27, "即期"], ["EURUSD", 1.09, "重复"]]
        for name in SHEET_SCRIPTS:
            r = sheet_lib.run_script(name, api)
            self.assertTrue(r["ok"], f"{name} 失败: {r.get('error')}")
        # 导出类脚本应产出文件
        self.assertTrue(any(p.name.endswith(".csv") for p in self.out_dir.iterdir()))
        self.assertTrue(any(p.name.endswith(".xlsx") for p in self.out_dir.iterdir()))

    def test_workflows_installed_and_match(self):
        import rules_engine as rules
        wfs = build_workflows()
        self.assertGreaterEqual(len(wfs), 6)
        mails = make_test_emails()
        # 每封测试邮件至少被一套工作流命中
        hits = [any(rules.rule_matches(w, m) for w in wfs) for m in mails]
        self.assertTrue(all(hits), hits)

    def test_run_command_script_dispatches_to_runner(self):
        """回归：@script: 动作须路由到 MessageContext.run_script → runner.run_script_action。"""
        from workflow import MessageContext, WorkflowRunner
        import rules_engine as rules

        svc = SimpleNamespace()
        runner = WorkflowRunner(svc)
        calls = []
        runner.run_script_action = lambda ctx, script, args=None: (calls.append(script) or "done")
        ctx = MessageContext(svc, None, {"id": "m1", "subject": "s"}, runner)
        result = rules.execute_actions(
            {"actions": [{"type": "run_command", "command": "@script:邮件_保存附件.py"}]},
            {"id": "m1"}, ctx)
        self.assertEqual(calls, ["邮件_保存附件.py"])
        self.assertTrue(result[0]["ok"], result)


if __name__ == "__main__":
    unittest.main()
