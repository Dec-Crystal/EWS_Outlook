# -*- coding: utf-8 -*-
"""保存路径与正文表格 Bridge API 测试（配置隔离，不污染真实 config.json）。"""
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "mail_app"))

import config as cfgmod  # noqa: E402
from api import Api  # noqa: E402

HTML = ("<table><tr><th>A</th><th>B</th></tr>"
        "<tr><td>1</td><td>2</td></tr></table>")
MSG = {"subject": "路径测试", "ts": "2026-11-22", "body_html": HTML, "body_text": ""}


class StubSvc:
    def get_message(self, item_id, change_key=None):
        return MSG


class TestSavePathsApi(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.tmpdir = Path(tmp.name)
        patcher = patch.object(cfgmod, "CONFIG_PATH", self.tmpdir / "config.json")
        patcher.start()
        self.addCleanup(patcher.stop)
        self.api = Api.__new__(Api)  # 绕过 __init__，不初始化真实 EWS/COM 服务
        self.api.svc = StubSvc()

    def test_get_save_paths(self):
        r = self.api.get_save_paths()
        self.assertTrue(r["ok"])
        self.assertIn("attachment", r["data"])
        self.assertTrue(r["data"]["attachment"]["writable"])

    def test_set_save_path(self):
        target = self.tmpdir / "my_attach"
        r = self.api.set_save_path("attachment", str(target))
        self.assertTrue(r["ok"])
        self.assertEqual(r["data"]["attachment"]["path"], str(target.resolve()))
        self.assertTrue(target.is_dir())

    def test_set_save_path_bad_kind(self):
        r = self.api.set_save_path("unknown", "x")
        self.assertFalse(r["ok"])

    def test_set_save_path_empty(self):
        self.assertFalse(self.api.set_save_path("attachment", "  ")["ok"])

    def test_set_save_path_rejects_file(self):
        f = self.tmpdir / "afile.txt"
        f.write_text("x", encoding="utf-8")
        self.assertFalse(self.api.set_save_path("attachment", str(f))["ok"])

    def test_set_table_options(self):
        r = self.api.set_table_options("csv", "{date}-{subject}")
        self.assertTrue(r["ok"])
        self.assertEqual(r["data"]["table_format"], "csv")
        self.assertEqual(r["data"]["table_name_template"], "{date}-{subject}")

    def test_set_table_options_bad(self):
        self.assertFalse(self.api.set_table_options("pdf", "x")["ok"])
        self.assertFalse(self.api.set_table_options("xlsx", "")["ok"])

    def test_preview(self):
        r = self.api.preview_body_tables("id1")
        self.assertTrue(r["ok"])
        self.assertEqual(r["data"][0]["rows"], 2)
        self.assertEqual(r["data"][0]["cols"], 2)

    def test_extract_requires_confirm(self):
        r = self.api.extract_body_tables("id1", dest=str(self.tmpdir))
        self.assertFalse(r["ok"])
        self.assertIn("确认", r["error"])

    def test_extract_saves(self):
        r = self.api.extract_body_tables("id1", "", str(self.tmpdir), "xlsx", "", True)
        self.assertTrue(r["ok"])
        self.assertEqual(r["data"]["count"], 1)
        self.assertTrue(Path(r["data"]["saved"][0]).is_file())

    def test_extract_uses_configured_path(self):
        self.api.set_save_path("body_table", str(self.tmpdir / "tables"))
        r = self.api.extract_body_tables("id1", "", "", "", "", True)
        self.assertTrue(r["ok"])
        self.assertTrue((self.tmpdir / "tables").is_dir())


if __name__ == "__main__":
    unittest.main()
