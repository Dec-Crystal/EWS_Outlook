# -*- coding: utf-8 -*-
"""v2.3 测试：命令注入修复（参数化执行）与浏览器自动化加固。"""
import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "mail_app"))

import config as cfgmod  # noqa: E402
from browser import BrowserAutomation, ScriptBrowser, _StubBrowser, script_browser  # noqa: E402
from workflow import WorkflowRunner  # noqa: E402


def _patched_config(**workflow):
    tmp = tempfile.TemporaryDirectory()
    cfg_file = Path(tmp.name) / "config.json"
    wf = {"allow_command_action": True, "command_timeout": 30}
    wf.update(workflow)
    cfg_file.write_text(json.dumps({"workflow": wf}, ensure_ascii=False), encoding="utf-8")
    return tmp, cfg_file


class TestCommandInjectionFix(unittest.TestCase):
    def _runner(self, tmp, cfg_file):
        with patch.object(cfgmod, "CONFIG_PATH", cfg_file):
            return WorkflowRunner(None)

    def test_injection_metacharacters_neutralized(self):
        """主题中的 shell 元字符必须原样作为参数传递，绝不被解释执行。"""
        tmp, cfg_file = _patched_config()
        self.addCleanup(tmp.cleanup)
        runner = self._runner(tmp, cfg_file)
        import sys as _sys
        py = _sys.executable
        template = f'"{py}" -c "import sys; print(sys.argv[1])" {{{{subject}}}}'
        msg = {"subject": "x & calc && echo hacked | del /q *", "sender": "a"}
        with patch.object(cfgmod, "CONFIG_PATH", cfg_file):
            detail = runner.run_command(template, msg)
        # 输出必须是主题原文本身（参数化执行），不含任何额外执行痕迹
        self.assertIn("命令执行成功", detail)
        self.assertIn("x & calc && echo hacked | del /q *", detail)

    def test_command_requires_explicit_switch(self):
        tmp, cfg_file = _patched_config(allow_command_action=False)
        self.addCleanup(tmp.cleanup)
        runner = self._runner(tmp, cfg_file)
        with patch.object(cfgmod, "CONFIG_PATH", cfg_file):
            with self.assertRaises(PermissionError):
                runner.run_command("echo hi", {"subject": "s"})

    def test_malformed_quotes_rejected(self):
        tmp, cfg_file = _patched_config()
        self.addCleanup(tmp.cleanup)
        runner = self._runner(tmp, cfg_file)
        with patch.object(cfgmod, "CONFIG_PATH", cfg_file):
            with self.assertRaises(ValueError):
                runner.run_command('echo "unclosed', {"subject": "s"})

    def test_empty_command_rejected(self):
        tmp, cfg_file = _patched_config()
        self.addCleanup(tmp.cleanup)
        runner = self._runner(tmp, cfg_file)
        with patch.object(cfgmod, "CONFIG_PATH", cfg_file):
            with self.assertRaises(ValueError):
                runner.run_command("", {})
            with self.assertRaises(ValueError):
                runner.run_command("   ", {})


class TestBrowserHardening(unittest.TestCase):
    def test_fail_result_contract(self):
        r = BrowserAutomation({}).upload_file("", "#f", "a.csv")
        self.assertFalse(r["ok"])
        self.assertIn("attempts", r)
        self.assertIn("warnings", r)
        self.assertEqual(r["attempts"], [])

    def test_multifile_missing_file_rejected(self):
        with tempfile.TemporaryDirectory() as td:
            good = Path(td) / "a.csv"
            good.write_text("x", encoding="utf-8")
            # 列表中混入不存在的文件 → 直接拒绝
            r = BrowserAutomation({}).upload_file("http://x", "#f", [str(good), str(Path(td) / "no.csv")])
            self.assertFalse(r["ok"])
            self.assertIn("不存在", r["message"])

    def test_attempts_preserved_across_retries(self):
        """核心缺陷回归：重试不再丢弃前 N-1 次的失败现场。"""
        from browser import BrowserError

        target = str(Path(__file__))  # 用本测试文件作为存在的待上传文件
        with tempfile.TemporaryDirectory() as td:
            good = Path(td) / "上传样本.csv"
            good.write_text("a,b\n1,2", encoding="utf-8")
            target = str(good)

            def boom(self, channel, headless):
                raise BrowserError("浏览器启动失败（模拟）")

            with patch.object(BrowserAutomation, "_launch", boom):
                r = BrowserAutomation({"retries": 2}).upload_file("http://x", "#f", target)
        # 共 3 次尝试，全部保留在 attempts 现场
        self.assertFalse(r["ok"])
        self.assertEqual(len(r["attempts"]), 3)
        self.assertTrue(all(a["error"] for a in r["attempts"]))
        self.assertEqual(r["attempt"], 3)
        self.assertEqual(r["steps"], r["attempts"][-1]["steps"])

    def test_download_validation(self):
        ba = BrowserAutomation({})
        r = ba.download_file("", "#btn")
        self.assertFalse(r["ok"])
        self.assertIn("URL", r["message"])

    def test_stub_browser_has_download(self):
        stub = _StubBrowser()
        self.assertFalse(stub.download("http://x")["ok"])

    def test_script_browser_exposes_download(self):
        sb = ScriptBrowser()
        self.assertTrue(hasattr(sb, "upload"))
        self.assertTrue(hasattr(sb, "verify"))
        self.assertTrue(hasattr(sb, "download"))

    def test_script_browser_still_returns_helper(self):
        self.assertTrue(hasattr(script_browser(), "upload"))


if __name__ == "__main__":
    unittest.main()
