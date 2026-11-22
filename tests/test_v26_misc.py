# -*- coding: utf-8 -*-
"""v2.6 测试：日志查看/保存/导出、通知中心 API、搜索子文件夹参数透传。"""
import json
import logging
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "mail_app"))

import config as cfgmod  # noqa: E402
import logging_setup  # noqa: E402
from api import Api  # noqa: E402


class CaptureService:
    connected = True

    def __init__(self):
        self.criteria = None

    def advanced_search(self, criteria):
        self.criteria = dict(criteria or {})
        return []


def _bare_api():
    api = Api.__new__(Api)
    api._window = None
    return api


class TestLogsSaveExport(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        logging_setup.setup_logging(console=False)

    def test_logs_save(self):
        logging.getLogger("test.logs").info("日志保存测试条目")
        logging.getLogger("test.logs").warning("警告级别条目")
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        path = Path(tmp.name) / "out.log"
        api = _bare_api()
        r = api.logs_save(str(path), "DEBUG")["data"]
        self.assertTrue(Path(r["path"]).exists())
        self.assertGreaterEqual(r["count"], 2)
        content = Path(r["path"]).read_text(encoding="utf-8")
        self.assertIn("日志保存测试条目", content)
        self.assertIn("WARNING", content)

    def test_logs_save_level_filter(self):
        logging.getLogger("test.logs").info("INFO 级别应被过滤")
        logging.getLogger("test.logs").error("ERROR 级别应保留")
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        path = Path(tmp.name) / "err.log"
        api = _bare_api()
        r = api.logs_save(str(path), "ERROR")["data"]
        content = Path(r["path"]).read_text(encoding="utf-8")
        self.assertNotIn("INFO 级别应被过滤", content)
        self.assertIn("ERROR 级别应保留", content)

    def test_logs_export_uses_configured_dir(self):
        logging.getLogger("test.logs").info("导出测试条目")
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        export_dir = Path(tmp.name) / "exports"
        cfg_file = Path(tmp.name) / "config.json"
        cfg_file.write_text(json.dumps(
            {"workflow": {"export_dir": str(export_dir)}}, ensure_ascii=False), encoding="utf-8")
        api = _bare_api()
        with patch.object(cfgmod, "CONFIG_PATH", cfg_file):
            r = api.logs_export("INFO")["data"]
        self.assertTrue(r["path"].startswith(str(export_dir)))
        self.assertTrue(Path(r["path"]).exists())

    def test_logs_save_appends_log_suffix(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        api = _bare_api()
        r = api.logs_save(str(Path(tmp.name) / "plain"), "INFO")["data"]
        self.assertTrue(r["path"].endswith(".log"))


class TestNotificationsApi(unittest.TestCase):
    def test_list_mark_read_clear(self):
        api = _bare_api()
        api.notifications_clear()
        api._notify("来自 _notify 的通知", "success")
        data = api.notifications_list(50)["data"]
        self.assertEqual(data["unread"], 1)
        self.assertIn("来自 _notify 的通知", data["items"][0]["message"])
        api.notifications_read_all()
        data = api.notifications_list(50)["data"]
        self.assertEqual(data["unread"], 0)
        api.notifications_clear()
        self.assertEqual(api.notifications_list(50)["data"]["total"], 0)


class TestSearchSubfoldersPassthrough(unittest.TestCase):
    def test_include_subfolders_forwarded(self):
        api = _bare_api()
        svc = CaptureService()
        api.svc = svc
        api.search_messages_advanced({"folder": "inbox", "include_subfolders": True,
                                      "subject": "报表", "limit": 100})
        self.assertTrue(svc.criteria["include_subfolders"])
        self.assertEqual(svc.criteria["limit"], 50)  # 上限收敛不变
        self.assertEqual(svc.criteria["subject"], "报表")

    def test_default_no_subfolders(self):
        api = _bare_api()
        svc = CaptureService()
        api.svc = svc
        api.search_messages_advanced({"folder": "inbox"})
        self.assertNotIn("include_subfolders", svc.criteria)


if __name__ == "__main__":
    unittest.main()
