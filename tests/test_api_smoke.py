# -*- coding: utf-8 -*-
"""后端 API 冒烟测试：无服务器环境下验证接口契约与错误路径。"""
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "mail_app"))

import config as cfgmod  # noqa: E402
import logging_setup  # noqa: E402
from api import Api  # noqa: E402


class TestApiSmoke(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        import tempfile
        cls._tmp = tempfile.TemporaryDirectory()
        cfgmod.CONFIG_PATH = Path(cls._tmp.name) / "config.json"
        logging_setup.setup_logging(debug=False, console=False)
        cls.api = Api()

    @classmethod
    def tearDownClass(cls):
        cls._tmp.cleanup()

    def test_get_state(self):
        r = self.api.get_state()
        self.assertTrue(r["ok"])
        self.assertIn("config", r["data"])
        self.assertIn("meta", r["data"])
        self.assertFalse(r["data"]["connected"])
        # 密码不外泄
        self.assertEqual(r["data"]["config"]["server"]["password"], "")

    def test_connect_without_email_fails_gracefully(self):
        r = self.api.connect()
        self.assertFalse(r["ok"])
        self.assertTrue(r["error"])

    def test_messages_require_connection(self):
        r = self.api.get_messages("inbox")
        self.assertFalse(r["ok"])
        self.assertIn("连接", r["error"])

    def test_stats_require_connection(self):
        r = self.api.get_stats()
        self.assertFalse(r["ok"])

    def test_rule_crud(self):
        rule = {"name": "冒烟规则", "enabled": True,
                "condition": {"type": "all", "conditions": [
                    {"field": "subject", "operator": "contains", "value": "测试"}]},
                "actions": [{"type": "mark_read", "value": True}]}
        r = self.api.save_rule(rule)
        self.assertTrue(r["ok"])
        rid = r["data"]["id"]
        self.assertTrue(rid)
        lst = self.api.list_rules()
        self.assertTrue(any(x["id"] == rid for x in lst["data"]))
        # 测试 dry-run
        t = self.api.test_rule(r["data"], {"subject": "测试邮件", "has_attachment": False})
        self.assertTrue(t["ok"])
        self.assertTrue(t["data"]["matched"])
        # 删除
        d = self.api.delete_rule(rid)
        self.assertTrue(d["ok"])
        self.assertFalse(any(x["id"] == rid for x in self.api.list_rules()["data"]))

    def test_rule_validation(self):
        r = self.api.save_rule({"name": "", "actions": []})
        self.assertFalse(r["ok"])

    def test_logs(self):
        r = self.api.get_logs(0, 100, "DEBUG")
        self.assertTrue(r["ok"])
        self.assertIsInstance(r["data"], list)

    def test_automation_requires_connection(self):
        r = self.api.start_automation()
        self.assertFalse(r["ok"])

    def test_export_import_rules(self):
        content = '[{"name":"导入规则","enabled":true,"condition":{"type":"all","conditions":[]},"actions":[{"type":"stop"}]}]'
        r = self.api.import_rules(content)
        self.assertTrue(r["ok"])
        self.assertEqual(r["data"]["imported"], 1)
        # 清理
        for x in self.api.list_rules()["data"]:
            if x["name"] == "导入规则":
                self.api.delete_rule(x["id"])

    def test_send_requires_connection(self):
        r = self.api.send_mail({"to": ["a@b.com"], "subject": "x", "body": "y"})
        self.assertFalse(r["ok"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
