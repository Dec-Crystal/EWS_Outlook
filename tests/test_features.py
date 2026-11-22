# -*- coding: utf-8 -*-
"""v1.1 效率功能单元测试：本地存储、退订解析、调度、新 API 契约。"""
import sys
import tempfile
import unittest
from datetime import datetime, timedelta
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "mail_app"))

import config as cfgmod  # noqa: E402
import logging_setup  # noqa: E402
import mail_features as mf  # noqa: E402


def future_iso(minutes=60):
    return (datetime.now().astimezone() + timedelta(minutes=minutes)).isoformat(timespec="seconds")


def past_iso(minutes=1):
    return (datetime.now().astimezone() - timedelta(minutes=minutes)).isoformat(timespec="seconds")


class TestLocalStore(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.store = mf.LocalStore(Path(self._tmp.name) / "test.db")

    def tearDown(self):
        self.store.close()
        self._tmp.cleanup()

    def test_template_crud(self):
        r = self.store.save_template({"name": "会议确认", "subject": "RE: 会议", "body": "收到"})
        self.assertTrue(r["id"])
        self.assertEqual(len(self.store.list_templates()), 1)
        self.store.save_template({"id": r["id"], "name": "会议确认v2", "subject": "x", "body": "y"})
        self.assertEqual(self.store.list_templates()[0]["name"], "会议确认v2")
        self.store.delete_template(r["id"])
        self.assertEqual(len(self.store.list_templates()), 0)

    def test_template_requires_name(self):
        with self.assertRaises(ValueError):
            self.store.save_template({"name": "", "body": "x"})

    def test_schedule_lifecycle(self):
        payload = {"to": ["a@b.com"], "subject": "定时", "body": "hi"}
        r = self.store.schedule_mail(payload, future_iso(120))
        self.assertEqual(len(self.store.list_scheduled()), 1)
        self.assertEqual(self.store.due_scheduled(), [])
        self.store.cancel_scheduled(r["id"])
        self.assertEqual(len(self.store.list_scheduled()), 0)

    def test_schedule_past_rejected(self):
        with self.assertRaises(ValueError):
            self.store.schedule_mail({"to": ["a@b.com"]}, past_iso(10))

    def test_snooze_due(self):
        r = self.store.add_snooze("id1", "ck1", "主题", "s@x.com", "fid", "收件箱", future_iso(60))
        self.store._exec("UPDATE snoozed SET return_at=? WHERE id=?", (past_iso(1), r["id"]))
        due = self.store.due_snoozed()
        self.assertEqual(len(due), 1)
        self.store.mark_snooze(r["id"], "returned")
        self.assertEqual(self.store.due_snoozed(), [])
        self.assertEqual(len(self.store.list_snoozed()), 0)
        self.assertEqual(len(self.store.list_snoozed(include_done=True)), 1)

    def test_followup_lifecycle(self):
        r = self.store.add_followup("id1", "ck1", "需回复", "s@x.com", "备注")
        self.assertEqual(len(self.store.list_followups()), 1)
        self.store.complete_followup(r["id"])
        self.assertEqual(len(self.store.list_followups()), 0)
        self.assertEqual(len(self.store.list_followups(include_done=True)), 1)

    def test_event_stats(self):
        self.store.record("send", "a")
        self.store.record("send", "b")
        self.store.record("unsubscribe", "c")
        stats = self.store.event_stats(30)
        self.assertEqual(stats["by_kind"]["send"], 2)
        self.assertEqual(stats["by_kind"]["unsubscribe"], 1)
        self.assertTrue(stats["send_by_day"])


class TestUnsubscribe(unittest.TestCase):
    def test_parse_both(self):
        headers = [
            {"name": "List-Unsubscribe", "value": "<mailto:unsub@x.com?subject=unsubscribe>, <https://x.com/unsub?id=1>"},
            {"name": "List-Unsubscribe-Post", "value": "List-Unsubscribe=One-Click"},
        ]
        u = mf.parse_unsubscribe(headers)
        self.assertTrue(u["available"])
        self.assertEqual(u["mailto"], "unsub@x.com")
        self.assertEqual(u["mailto_subject"], "unsubscribe")
        self.assertEqual(u["https"], "https://x.com/unsub?id=1")
        self.assertTrue(u["one_click"])

    def test_parse_none(self):
        u = mf.parse_unsubscribe([{"name": "Subject", "value": "hi"}])
        self.assertFalse(u["available"])

    def test_parse_mailto_body(self):
        u = mf.parse_unsubscribe([{"name": "list-unsubscribe", "value": "<mailto:u@x.com?body=remove%20me>"}])
        self.assertEqual(u["mailto"], "u@x.com")
        self.assertEqual(u["mailto_body"], "remove me")

    def test_execute_requires_info(self):
        with self.assertRaises(ValueError):
            mf.execute_unsubscribe({"available": False}, None)


class FakeSvc:
    connected = True

    def __init__(self):
        self.sent = []
        self.moved = []

    def send_mail(self, **kw):
        self.sent.append(kw)
        return {"sent": True}

    def move_message(self, item_id, ck, folder):
        self.moved.append((item_id, folder))
        return {"id": item_id, "change_key": ck}


class TestFeatureScheduler(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.store = mf.LocalStore(Path(self._tmp.name) / "sched.db")
        self.svc = FakeSvc()
        self.sched = mf.FeatureScheduler(self.svc)
        self.sched.store = self.store

    def tearDown(self):
        self.store.close()
        self._tmp.cleanup()

    def test_due_send(self):
        r = self.store.schedule_mail({"to": ["a@b.com"], "subject": "到点", "body": "x"}, future_iso(60))
        self.store._exec("UPDATE scheduled SET send_at=? WHERE id=?", (past_iso(1), r["id"]))
        result = self.sched.tick()
        self.assertEqual(result["sent"], 1)
        self.assertEqual(len(self.svc.sent), 1)
        self.assertEqual(self.store.list_scheduled(), [])
        self.assertEqual(self.store.list_scheduled(include_done=True)[0]["status"], "sent")

    def test_due_snooze_return(self):
        r = self.store.add_snooze("id9", "ck9", "回归", "s@x.com", "orig-folder", "归档", future_iso(60))
        self.store._exec("UPDATE snoozed SET return_at=? WHERE id=?", (past_iso(1), r["id"]))
        result = self.sched.tick()
        self.assertEqual(result["returned"], 1)
        self.assertEqual(self.svc.moved, [("id9", "orig-folder")])

    def test_send_failure_marked(self):
        class FailSvc(FakeSvc):
            def send_mail(self, **kw):
                raise RuntimeError("模拟失败")
        self.sched.svc = FailSvc()
        r = self.store.schedule_mail({"to": ["a@b.com"], "subject": "失败", "body": "x"}, future_iso(60))
        self.store._exec("UPDATE scheduled SET send_at=? WHERE id=?", (past_iso(1), r["id"]))
        self.sched.tick()
        row = self.store.list_scheduled(include_done=True)[0]
        self.assertEqual(row["status"], "failed")
        self.assertIn("模拟失败", row["error"])


class TestZFeaturesApi(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        logging_setup.setup_logging(debug=False, console=False)
        cls._tmp = tempfile.TemporaryDirectory()
        cfgmod.CONFIG_PATH = Path(cls._tmp.name) / "config.json"
        mf._store_singleton = mf.LocalStore(Path(cls._tmp.name) / "api.db")
        from api import Api
        cls.api = Api()

    @classmethod
    def tearDownClass(cls):
        if mf._store_singleton is not None:
            mf._store_singleton.close()
        mf._store_singleton = None
        cls._tmp.cleanup()

    def test_template_api(self):
        r = self.api.save_template({"name": "API模板", "subject": "s", "body": "b"})
        self.assertTrue(r["ok"])
        lst = self.api.list_templates()
        self.assertTrue(any(t["name"] == "API模板" for t in lst["data"]))
        self.api.delete_template(r["data"]["id"])

    def test_schedule_api(self):
        r = self.api.schedule_mail({"to": ["a@b.com"], "subject": "t", "body": "b"}, future_iso(60))
        self.assertTrue(r["ok"])
        self.assertEqual(len(self.api.list_scheduled()["data"]), 1)
        self.api.cancel_scheduled(r["data"]["id"])
        bad = self.api.schedule_mail({"to": []}, future_iso(60))
        self.assertFalse(bad["ok"])

    def test_followup_api(self):
        r = self.api.add_followup("id1", "ck1", "note")
        self.assertTrue(r["ok"])
        self.assertEqual(len(self.api.list_followups()["data"]), 1)
        self.api.complete_followup(r["data"]["id"])
        self.assertEqual(len(self.api.list_followups()["data"]), 0)

    def test_server_dependent_errors(self):
        for r in (self.api.get_oof(), self.api.get_sender_stats(),
                  self.api.snooze_message("x", "y", future_iso()),
                  self.api.get_unsubscribe_info("x", "y")):
            self.assertFalse(r["ok"])
            self.assertTrue(r["error"])

    def test_activity_stats(self):
        r = self.api.get_activity_stats(30)
        self.assertTrue(r["ok"])
        self.assertIn("by_kind", r["data"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
