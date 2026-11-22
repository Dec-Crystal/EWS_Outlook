# -*- coding: utf-8 -*-
"""v1.7 测试：自动化工作流统一模块的独立运行设置。"""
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
from automation import AutomationScheduler  # noqa: E402


class FakeService:
    connected = True

    def __init__(self, message=None):
        self.message = message or {
            "id": "m1", "change_key": "ck1", "subject": "发票",
            "is_read": False, "folder": "inbox",
        }
        self.calls = []

    def get_messages(self, folder_ref, page=1, page_size=25, unread_only=False, search=""):
        self.calls.append(("get_messages", folder_ref, page_size, unread_only))
        return {"items": [self.message], "total": 1, "page": page,
                "page_size": page_size, "folder": folder_ref}

    def _fetch(self, item_id, change_key=None):
        return {"id": item_id}


class FakeRunner:
    def __init__(self):
        self.calls = []

    def run_rules(self, msg, item=None, rule_list=None):
        self.calls.append(rule_list)
        return {"matched": ["测试工作流"], "actions": []}


class TestWorkflowDefaults(unittest.TestCase):
    def test_nav_visibility_uses_unified_workflow(self):
        visibility = cfgmod.DEFAULT_CONFIG["ui"]["nav_visibility"]
        self.assertIn("workflow", visibility)
        self.assertNotIn("rules", visibility)
        self.assertNotIn("automation", visibility)

    def test_save_rule_adds_workflow_settings(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        with patch.object(cfgmod, "CONFIG_PATH", Path(tmp.name) / "config.json"):
            api = Api.__new__(Api)
            saved = api.save_rule({"name": "发票归档", "actions": [{"type": "mark_read"}]})
        self.assertTrue(saved["ok"])
        wf = saved["data"]["workflow"]
        self.assertEqual(wf["folder"], "")
        self.assertEqual(wf["interval_seconds"], 120)
        self.assertEqual(wf["batch_size"], 50)
        self.assertTrue(wf["unread_only"])


class TestPerWorkflowScheduling(unittest.TestCase):
    def setUp(self):
        self.rule = {
            "id": "wf1", "name": "归档工作流", "enabled": True,
            "condition": {"type": "all", "conditions": []},
            "actions": [{"type": "mark_read"}],
            "workflow": {
                "folder": "归档", "interval_seconds": 999, "batch_size": 10,
                "unread_only": False, "mark_read_after": False,
            },
        }
        self.cfg = {
            "automation": {"folder": "inbox", "interval_seconds": 60,
                           "batch_size": 50, "unread_only": True},
            "rules": [self.rule],
        }
        self.svc = FakeService()
        self.runner = FakeRunner()
        # v2.1：处理记录持久化，测试必须用临时存储隔离，不污染真实 data/app.db
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        from mail_features import LocalStore  # noqa: E402
        self.store = LocalStore(Path(tmp.name) / "app.db")
        self.addCleanup(self.store.close)
        self.scheduler = AutomationScheduler(self.svc, self.runner, store=self.store)

    def test_rule_settings_override_defaults(self):
        with patch.object(cfgmod, "load_config", return_value=self.cfg):
            result = self.scheduler.run_once(force=True)
        self.assertEqual(result["folders"], ["归档"])
        self.assertIn(("get_messages", "归档", 10, False), self.svc.calls)
        self.assertEqual(len(self.runner.calls), 1)
        self.assertEqual(self.runner.calls[0][0]["id"], "wf1")

    def test_interval_is_respected_unless_forced(self):
        with patch.object(cfgmod, "load_config", return_value=self.cfg):
            self.scheduler.run_once(force=True)
            self.svc.calls.clear()
            result = self.scheduler.run_once(force=False)
        self.assertEqual(result["scanned"], 0)
        self.assertEqual(self.svc.calls, [])


if __name__ == "__main__":
    unittest.main()
