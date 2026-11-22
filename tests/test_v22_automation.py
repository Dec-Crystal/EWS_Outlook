# -*- coding: utf-8 -*-
"""v2.2 测试：自动化引擎可靠性重构（持久去重 / 毒丸修复 / 积压翻页 / 退避重连 / 独立调度）。"""
import sys
import tempfile
import time
import unittest
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "mail_app"))

import config as cfgmod  # noqa: E402
from automation import MAX_RETRIES, RECONNECT_DELAYS, _Backoff, AutomationScheduler  # noqa: E402
from mail_features import LocalStore  # noqa: E402
from notifications import get_hub  # noqa: E402


def make_msg(mid, subject="测试邮件", is_read=False):
    return {"id": mid, "change_key": "ck-" + mid, "subject": subject,
            "is_read": is_read, "folder": "inbox"}


class FakeService:
    connected = True

    def __init__(self, message=None, pages=None):
        self.message = message or make_msg("m1", "发票")
        self.pages = pages  # 可选：{页码: [邮件,...]}，未命中时退回单封
        self.calls = []

    def get_messages(self, folder_ref, page=1, page_size=25, unread_only=False, search=""):
        self.calls.append((folder_ref, page, page_size, unread_only))
        items = self.pages.get(page, [self.message]) if self.pages else [self.message]
        return {"items": list(items), "total": len(items), "page": page,
                "page_size": page_size, "folder": folder_ref}

    def _fetch(self, item_id, change_key=None):
        return {"id": item_id}

    def mark_read(self, mid, ck, value=True):
        self.calls.append(("mark_read", mid))


class FakeRunner:
    def __init__(self, result=None, exc=None):
        self.calls = []
        self.result = result if result is not None else {"matched": ["测试工作流"], "actions": []}
        self.exc = exc

    def run_rules(self, msg, item=None, rule_list=None):
        self.calls.append((msg, rule_list))
        if self.exc:
            raise self.exc
        return self.result

    def snapshot_stats(self):
        return {"processed": len(self.calls)}


def make_rule(rid="wf1", interval=None, batch=None):
    wf = {"folder": "inbox", "unread_only": False, "mark_read_after": False}
    if interval:
        wf["interval_seconds"] = interval
    if batch:
        wf["batch_size"] = batch
    return {"id": rid, "name": "工作流-" + rid, "enabled": True,
            "condition": {"type": "all", "conditions": []},
            "actions": [{"type": "mark_read"}], "workflow": wf}


class SchedulerTestBase(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.store = LocalStore(Path(tmp.name) / "app.db")
        self.addCleanup(self.store.close)
        self.cfg = {
            "automation": {"folder": "inbox", "interval_seconds": 60,
                           "batch_size": 50, "unread_only": True},
            "rules": [make_rule()],
        }

    def make_scheduler(self, svc, runner):
        return AutomationScheduler(svc, runner, store=self.store)


class TestProcessedPersistence(SchedulerTestBase):
    def test_matched_message_persisted(self):
        svc, runner = FakeService(), FakeRunner()
        sched = self.make_scheduler(svc, runner)
        with patch.object(cfgmod, "load_config", return_value=self.cfg):
            sched.run_once(force=True)
        self.assertTrue(self.store.is_processed("wf1", "m1"))
        self.assertEqual(self.store.processed_count(), 1)

    def test_no_replay_after_restart(self):
        """核心缺陷回归：处理记录持久化，重启后同一封邮件不再重复执行。"""
        svc, runner = FakeService(), FakeRunner()
        with patch.object(cfgmod, "load_config", return_value=self.cfg):
            sched = self.make_scheduler(svc, runner)
            r1 = sched.run_once(force=True)
        # 模拟进程重启：全新调度器实例 + 同一个本地库
        svc2, runner2 = FakeService(), FakeRunner()
        with patch.object(cfgmod, "load_config", return_value=self.cfg):
            sched2 = AutomationScheduler(svc2, runner2, store=self.store)
            r2 = sched2.run_once(force=True)
        self.assertEqual(r1["matched"], 1)
        self.assertEqual(r2["scanned"], 0)
        self.assertEqual(r2["matched"], 0)
        self.assertEqual(len(runner2.calls), 0)

    def test_unmatched_message_also_marked(self):
        svc, runner = FakeService(), FakeRunner(result={"matched": [], "actions": []})
        sched = self.make_scheduler(svc, runner)
        with patch.object(cfgmod, "load_config", return_value=self.cfg):
            sched.run_once(force=True)
        self.assertTrue(self.store.is_processed("wf1", "m1"))


class TestPoisonPillFix(SchedulerTestBase):
    def test_failure_not_marked_until_retry_cap(self):
        """核心缺陷回归：处理异常不再提前标记；连续失败 MAX_RETRIES 次才标记 failed。"""
        svc = FakeService()
        runner = FakeRunner(exc=RuntimeError("网络抖动"))
        sched = self.make_scheduler(svc, runner)
        with patch.object(cfgmod, "load_config", return_value=self.cfg):
            for i in range(MAX_RETRIES - 1):
                sched.run_once(force=True)
                self.assertFalse(self.store.is_processed("wf1", "m1"),
                                 f"第 {i + 1} 次失败不应标记已处理")
            self.assertEqual(sched._fail_counts.get(("wf1", "m1")), MAX_RETRIES - 1)
            # 第 MAX_RETRIES 次：标记 failed，避免无限重试
            result = sched.run_once(force=True)
        self.assertTrue(self.store.is_processed("wf1", "m1"))
        rows = self.store.recent_processed(10)
        self.assertEqual(rows[0]["status"], "failed")
        self.assertEqual(result["failed"], 1)

    def test_success_clears_fail_count(self):
        svc = FakeService()
        flaky = FakeRunner(exc=RuntimeError("偶发失败"))
        sched = self.make_scheduler(svc, flaky)
        with patch.object(cfgmod, "load_config", return_value=self.cfg):
            sched.run_once(force=True)
        self.assertFalse(self.store.is_processed("wf1", "m1"))
        # 之后恢复正常的执行器：处理成功
        good = FakeRunner()
        sched.runner = good
        with patch.object(cfgmod, "load_config", return_value=self.cfg):
            sched.run_once(force=True)
        self.assertTrue(self.store.is_processed("wf1", "m1"))
        self.assertNotIn(("wf1", "m1"), sched._fail_counts)


class TestBacklogPagination(SchedulerTestBase):
    def test_backlog_beyond_one_batch_is_processed(self):
        """核心缺陷回归：未读积压超过单批时，翻页处理更老的邮件。"""
        pages = {1: [make_msg(f"m{i}") for i in range(1, 6)],    # 5 封 = batch
                 2: [make_msg(f"m{i}") for i in range(6, 11)],   # 5 封 = batch
                 3: [make_msg("m11"), make_msg("m12")]}           # 2 封 < batch → 停止
        svc = FakeService(pages=pages)
        runner = FakeRunner()
        self.cfg["rules"][0]["workflow"]["batch_size"] = 5
        sched = self.make_scheduler(svc, runner)
        with patch.object(cfgmod, "load_config", return_value=self.cfg):
            result = sched.run_once(force=True)
        self.assertEqual(result["scanned"], 12)
        self.assertEqual(result["matched"], 12)
        self.assertEqual(len(runner.calls), 12)
        page_numbers = [p for (_, p, _, _) in svc.calls]
        self.assertEqual(page_numbers, [1, 2, 3])

    def test_no_state_change_loop_protection(self):
        """所有页都已处理时不应无限翻页（上限保护）。"""
        pages = {p: [make_msg(f"m{p}-{i}") for i in range(5)] for p in range(1, 30)}
        svc = FakeService(pages=pages)
        runner = FakeRunner()
        self.cfg["rules"][0]["workflow"]["batch_size"] = 5
        sched = self.make_scheduler(svc, runner)
        from automation import MAX_PAGES_PER_ROUND
        with patch.object(cfgmod, "load_config", return_value=self.cfg):
            sched.run_once(force=True)
        self.assertEqual(len(svc.calls), MAX_PAGES_PER_ROUND)  # 硬上限生效


class TestPerWorkflowScheduling(SchedulerTestBase):
    def test_short_interval_runs_when_due(self):
        """每工作流间隔真实生效：到期即跑，不受全局间隔压制。"""
        self.cfg["rules"][0]["workflow"]["interval_seconds"] = 15
        self.cfg["automation"]["interval_seconds"] = 3600  # 全局很大也不压制
        svc, runner = FakeService(), FakeRunner()
        sched = self.make_scheduler(svc, runner)
        with patch.object(cfgmod, "load_config", return_value=self.cfg):
            sched.run_once(force=True)
            # 换一封新邮件（m1 已持久标记），并伪造 20 秒前已运行：15 秒间隔已到期 → 应再次运行
            svc.message = make_msg("m2")
            rid = self.cfg["rules"][0]["id"]
            sched._rule_last[rid] = time.time() - 20
            svc.calls.clear()
            result = sched.run_once(force=False)
        self.assertEqual(result["scanned"], 1)
        self.assertEqual(len(svc.calls), 1)

    def test_not_due_skipped(self):
        self.cfg["rules"][0]["workflow"]["interval_seconds"] = 999
        svc, runner = FakeService(), FakeRunner()
        sched = self.make_scheduler(svc, runner)
        with patch.object(cfgmod, "load_config", return_value=self.cfg):
            sched.run_once(force=True)
            svc.calls.clear()
            result = sched.run_once(force=False)
        self.assertEqual(result["scanned"], 0)
        self.assertEqual(svc.calls, [])

    def test_status_contains_processed_total(self):
        svc, runner = FakeService(), FakeRunner()
        sched = self.make_scheduler(svc, runner)
        with patch.object(cfgmod, "load_config", return_value=self.cfg):
            sched.run_once(force=True)
            status = sched.status()
        self.assertEqual(status["processed_total"], 1)


class TestReconnectBackoff(unittest.TestCase):
    def test_backoff_sequence(self):
        b = _Backoff()
        self.assertEqual(b.current_delay(), 0)  # 从未失败
        b.record_failure(); self.assertEqual(b.current_delay(), 30)
        b.record_failure(); self.assertEqual(b.current_delay(), 60)
        b.record_failure(); self.assertEqual(b.current_delay(), 120)
        b.record_failure(); self.assertEqual(b.current_delay(), 300)
        b.record_failure(); self.assertEqual(b.current_delay(), 300)  # 封顶
        b.reset(); self.assertEqual(b.current_delay(), 0)
        self.assertEqual(RECONNECT_DELAYS, (30, 60, 120, 300))

    def test_reconnect_success_resets(self):
        class ReconnectService(FakeService):
            def __init__(self):
                super().__init__()
                self.connect_calls = 0
                self.connected = False

            def connect(self):
                self.connect_calls += 1
                self.connected = True
        svc = ReconnectService()
        sched = AutomationScheduler(svc, FakeRunner(), store=self._tmp_store())
        self.assertTrue(sched._try_reconnect())
        self.assertEqual(svc.connect_calls, 1)

    def _tmp_store(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        store = LocalStore(Path(tmp.name) / "app.db")
        self.addCleanup(store.close)
        return store


class TestNotificationHub(unittest.TestCase):
    def setUp(self):
        get_hub().clear()

    def test_push_list_unread_clear(self):
        hub = get_hub()
        hub.push("第一条", "success", source="test")
        hub.push("第二条", "warning")
        data = hub.list(10)
        self.assertEqual(data["unread"], 2)
        self.assertEqual(len(data["items"]), 2)
        self.assertEqual(data["items"][0]["message"], "第二条")  # 新的在前
        hub.mark_all_read()
        data = hub.list(10)
        self.assertEqual(data["unread"], 0)
        hub.clear()
        data = hub.list(10)
        self.assertEqual(data["total"], 0)

    def test_invalid_level_falls_back(self):
        hub = get_hub()
        item = hub.push("x", "nonsense")
        self.assertEqual(item["level"], "info")


if __name__ == "__main__":
    unittest.main()
