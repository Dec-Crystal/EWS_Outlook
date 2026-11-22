# -*- coding: utf-8 -*-
"""v2.0 测试：浏览器自动化（Playwright + Chromium 内核）。"""
import csv
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "mail_app"))

import config as cfgmod  # noqa: E402
from browser import (  # noqa: E402
    BrowserAutomation, BrowserError, ScriptBrowser, _fmt, _is_file_input, script_browser)


class TestBrowserConfig(unittest.TestCase):
    def test_default_config_section(self):
        b = cfgmod.DEFAULT_CONFIG["browser"]
        self.assertEqual(b["channel"], "msedge")
        self.assertTrue(b["headless"])
        self.assertIn("timeout_seconds", b)
        self.assertIn("retries", b)

    def test_config_parsing(self):
        ba = BrowserAutomation({"timeout_seconds": 60, "retries": 2, "headless": False, "channel": "chrome"})
        self.assertEqual(ba._timeout(), 60)
        self.assertEqual(ba._retries(), 2)
        self.assertFalse(ba._headless())
        self.assertEqual(ba._channel(), "chrome")

    def test_bad_config_falls_back(self):
        ba = BrowserAutomation({"timeout_seconds": "abc", "retries": "x"})
        self.assertEqual(ba._timeout(), 30)
        self.assertEqual(ba._retries(), 1)


class TestBrowserValidation(unittest.TestCase):
    def test_missing_url(self):
        r = BrowserAutomation({}).upload_file("", "#f", "a.csv")
        self.assertFalse(r["ok"])
        self.assertIn("URL", r["message"])

    def test_missing_selector(self):
        r = BrowserAutomation({}).upload_file("http://x", "", "a.csv")
        self.assertFalse(r["ok"])
        self.assertIn("选择器", r["message"])

    def test_missing_file(self):
        r = BrowserAutomation({}).upload_file("http://x", "#f", "/no/such/file.csv")
        self.assertFalse(r["ok"])
        self.assertIn("不存在", r["message"])

    def test_verify_missing_args(self):
        self.assertFalse(BrowserAutomation({}).verify_selector("", "#f")["ok"])
        self.assertFalse(BrowserAutomation({}).verify_selector("http://x", "")["ok"])


class TestBrowserFormat(unittest.TestCase):
    def test_timeout_fmt(self):
        self.assertIn("超时", _fmt(TimeoutError("boom")))

    def test_not_found_fmt(self):
        class _Err(Exception):
            pass
        e = _Err("strict mode violation: locator not found")
        self.assertIn("未找到", _fmt(e))

    def test_browser_error_passthrough(self):
        self.assertEqual(_fmt(BrowserError("浏览器启动失败")), "浏览器启动失败")


class TestScriptBrowser(unittest.TestCase):
    def test_script_browser_returns_helper(self):
        sb = script_browser()
        self.assertTrue(hasattr(sb, "upload") and hasattr(sb, "verify"))

    def test_script_browser_upload_validation(self):
        sb = ScriptBrowser()
        r = sb.upload("http://x", "#f", "/no/file.csv")
        self.assertFalse(r["ok"])


def _edge_available():
    try:
        return BrowserAutomation({}).check_available().get("ok") is True
    except Exception:
        return False


@unittest.skipUnless(_edge_available(), "未检测到 Chromium 内核浏览器（Edge/Chrome），跳过真实浏览器集成测试")
class TestBrowserIntegration(unittest.TestCase):
    def test_real_upload_to_local_page(self):
        tmp = Path(tempfile.mkdtemp())
        try:
            csv_path = tmp / "样例.csv"
            with open(csv_path, "w", newline="", encoding="utf-8-sig") as fh:
                csv.writer(fh).writerows([["产品", "金额"], ["EURUSD", 1.08]])

            html = tmp / "upload.html"
            html.write_text("""<!DOCTYPE html><html><body>
<input type="file" id="f" style="display:none">
<button id="submit">提交</button>
<div id="status" data-state="idle">尚未选择</div>
<script>
var i=document.getElementById('f'),s=document.getElementById('submit'),t=document.getElementById('status');
i.addEventListener('change',function(){var f=i.files[0];if(f){t.textContent='已选择 '+f.name;t.dataset.state='ready';}});
s.addEventListener('click',function(){t.textContent='上传成功: '+i.files[0].name;t.dataset.state='done';});
</script></body></html>""", encoding="utf-8")

            url = "file:///" + html.as_posix()
            r = BrowserAutomation({"headless": True, "channel": "msedge",
                                   "timeout_seconds": 20, "retries": 0}).upload_file(
                url, "#f", str(csv_path), confirm_selector="#submit",
                wait_selector='#status[data-state="ready"]', result_selector="#status")
            self.assertTrue(r["ok"], r)
            self.assertIn("上传成功", r["message"])
        finally:
            import shutil
            shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    unittest.main()
