# -*- coding: utf-8 -*-
"""自动化调度：后台线程按各工作流自己的间隔拉取邮件并执行规则。

v2.1 可靠性设计（逐项对应已知缺陷）：
- **持久去重**：处理记录写入 data/app.db 的 processed 表（键 = 工作流ID × 邮件ID），
  进程重启后不会重复执行副作用；启动时自动清理超过 30 天的旧记录。
- **先执行后标记**：邮件处理成功后才写「已处理」；处理异常不标记，
  下一轮自动重试，连续失败 MAX_RETRIES 次后标记 failed 并通知（不再无限重试）。
- **积压翻页**：每轮按批次分页向后翻（单轮最多 MAX_PAGES_PER_ROUND 页），
  未读积压超过单批 50 封时老邮件也能被处理到。
- **断线重连**：连接断开后按 30s→60s→120s→300s 指数退避自动重连，
  成功后复位；引擎不空转报错、无需人工重启。
- **独立调度**：引擎以 15 秒为基准 tick 检查各工作流自己的到期时间，
  每套工作流的 interval_seconds 是真实生效的（不再被全局间隔压制）；
  全局默认间隔仅作为未单独设置的工作流的继承值。
"""
from __future__ import annotations

import logging
import threading
import time
from datetime import datetime

import config as cfgmod
import mail_features
from notifications import get_hub

log = logging.getLogger("ews_terminal.automation")

ENGINE_TICK = 15                  # 引擎基准检查间隔（秒）
MAX_PAGES_PER_ROUND = 10          # 单轮单工作流最多翻页数（上限 10×batch 封）
MAX_RETRIES = 3                   # 同一封邮件连续处理失败多少次后标记 failed
RECONNECT_DELAYS = (30, 60, 120, 300)  # 断线重连的指数退避序列（秒）
PROC_PERSIST_DAYS = 30            # 处理记录保留天数


class _Backoff:
    """指数退避：next_due() 给出下次允许尝试的时间戳。"""

    def __init__(self, delays=RECONNECT_DELAYS):
        self.delays = tuple(delays) or (30,)
        self._attempt = -1  # -1 表示从未失败

    def reset(self):
        self._attempt = -1

    def record_failure(self):
        self._attempt = min(self._attempt + 1, len(self.delays) - 1)

    def current_delay(self) -> int:
        if self._attempt < 0:
            return 0
        return self.delays[self._attempt]

    def next_due(self) -> float:
        return time.time() + self.current_delay()


def _clamp_batch(value, default=50) -> int:
    try:
        return max(1, min(50, int(value or default)))
    except (TypeError, ValueError):
        return default


def _clamp_interval(value, default=120) -> int:
    try:
        return max(15, int(value or default))
    except (TypeError, ValueError):
        return default


class AutomationScheduler:
    def __init__(self, svc, runner, store=None):
        self.svc = svc
        self.runner = runner
        self._store = store           # 可注入测试存储；None 时惰性取全局单例
        self._thread: threading.Thread | None = None
        self._stop = threading.Event()
        self._wake = threading.Event()
        self._seen: set = set()       # 内存缓存（工作流ID, 邮件ID），加速重复检查
        self._rule_last: dict = {}    # 每套工作流的上次运行时间
        self._fail_counts: dict = {}   # 处理失败计数（成功即清除）
        self.state = {
            "running": False, "last_run": None, "last_result": None,
            "last_error": None, "next_run": None, "cycles": 0,
        }
        self._lock = threading.Lock()

    # ------------------------------------------------------------ 存储
    @property
    def store(self):
        if self._store is None:
            self._store = mail_features.get_store()
        return self._store

    def _is_processed(self, rid: str, mid: str) -> bool:
        key = (rid, mid)
        if key in self._seen:
            return True
        try:
            if self.store.is_processed(rid, mid):
                self._seen.add(key)
                return True
        except Exception as exc:
            # 存储异常不应阻断处理；按未处理继续，但写日志
            log.warning("查询处理记录失败（按未处理继续）：%s", exc)
        return False

    def _mark_processed(self, rid: str, mid: str, status: str = "ok", subject: str = ""):
        self._seen.add((rid, mid))
        try:
            self.store.mark_processed(rid, mid, status, subject)
        except Exception as exc:
            log.warning("写入处理记录失败：%s", exc)

    # ------------------------------------------------------------ 控制
    def start(self) -> dict:
        cfg = cfgmod.load_config()
        if self._thread and self._thread.is_alive():
            return self.status()
        self._stop.clear()
        self._wake.clear()
        try:
            pruned = self.store.prune_processed(PROC_PERSIST_DAYS)
            if pruned:
                log.info("已清理 %d 条超过 %d 天的处理记录", pruned, PROC_PERSIST_DAYS)
        except Exception as exc:
            log.debug("清理处理记录失败（忽略）：%s", exc)
        self._thread = threading.Thread(target=self._loop, name="ews-automation", daemon=True)
        self._thread.start()
        with self._lock:
            self.state["running"] = True
            self.state["last_error"] = None
        log.info("自动化引擎已启动（基准 tick %s 秒，全局默认间隔 %s 秒，文件夹 %s）",
                 ENGINE_TICK, cfg["automation"]["interval_seconds"], cfg["automation"]["folder"])
        return self.status()

    def stop(self) -> dict:
        self._stop.set()
        self._wake.set()
        if self._thread:
            self._thread.join(timeout=5)
        with self._lock:
            self.state["running"] = False
            self.state["next_run"] = None
        log.info("自动化引擎已停止")
        return self.status()

    def trigger_now(self) -> None:
        self._wake.set()

    def status(self) -> dict:
        with self._lock:
            out = dict(self.state)
        out["stats"] = self.runner.snapshot_stats()
        out["config"] = cfgmod.load_config()["automation"]
        try:
            out["processed_total"] = self.store.processed_count()
        except Exception:
            out["processed_total"] = None
        return out

    # ------------------------------------------------------------ 重连
    def _try_reconnect(self) -> bool:
        try:
            self.svc.connect()
            if getattr(self.svc, "connected", False):
                log.info("自动化引擎断线重连成功：%s", getattr(self.svc, "connected_email", ""))
                get_hub().push("自动化引擎已重新连接服务器", "success", source="automation")
                return True
        except Exception as exc:
            log.warning("自动化引擎重连失败：%s", exc)
        return False

    # ------------------------------------------------------------ 主循环
    def _loop(self):
        backoff = _Backoff()
        reconnect_due: float = 0.0
        while not self._stop.is_set():
            if getattr(self.svc, "connected", False):
                backoff.reset()
                with self._lock:
                    self.state["next_run"] = datetime.now().isoformat(timespec="seconds")
                try:
                    result = self.run_once()
                    with self._lock:
                        self.state["last_run"] = datetime.now().isoformat(timespec="seconds")
                        self.state["last_result"] = result
                        self.state["last_error"] = None
                        self.state["cycles"] += 1
                except ConnectionError as exc:
                    with self._lock:
                        self.state["last_error"] = str(exc)
                        self.state["last_run"] = datetime.now().isoformat(timespec="seconds")
                    log.warning("自动化未连接：%s（将按退避策略自动重连）", exc)
                except Exception as exc:
                    log.exception("自动化周期执行失败")
                    with self._lock:
                        self.state["last_error"] = str(exc)
                        self.state["last_run"] = datetime.now().isoformat(timespec="seconds")
            else:
                now = time.time()
                if now >= reconnect_due:
                    if self._try_reconnect():
                        backoff.reset()
                        reconnect_due = 0.0
                    else:
                        backoff.record_failure()
                        reconnect_due = backoff.next_due()
                        log.info("将在 %.0f 秒后再次尝试重连", backoff.current_delay())
                        with self._lock:
                            self.state["last_error"] = "与服务器断开，正在自动重连…"
                            self.state["next_run"] = datetime.fromtimestamp(
                                reconnect_due).isoformat(timespec="seconds")
            self._wake.wait(timeout=ENGINE_TICK)
            self._wake.clear()
        with self._lock:
            self.state["running"] = False

    # ------------------------------------------------------------ 单轮执行
    def run_once(self, force: bool = False) -> dict:
        """按每套工作流的独立到期时间执行；force=True（立即运行）忽略间隔。"""
        cfg = cfgmod.load_config()
        acfg = cfg["automation"]
        if not getattr(self.svc, "connected", False):
            raise ConnectionError("尚未连接服务器，自动化无法执行")
        rules = [r for r in cfg.get("rules", []) if r.get("enabled", True)]
        if not rules:
            return {"scanned": 0, "matched": 0, "note": "没有启用的工作流"}
        default_folder = acfg.get("folder", "inbox")
        scanned = matched = failed = 0
        details = []
        folders = set()
        now_ts = time.time()
        for rule in rules:
            wf = rule.get("workflow") or {}
            rid = rule.get("id") or rule.get("name") or ""
            interval = _clamp_interval(wf.get("interval_seconds")
                                       or acfg.get("interval_seconds", 120))
            last = self._rule_last.get(rid)
            if not force and last is not None and now_ts - last < interval:
                continue
            folder_ref = wf.get("folder") or default_folder
            batch = _clamp_batch(wf.get("batch_size") or acfg.get("batch_size", 50))
            unread_only = bool(wf.get("unread_only", acfg.get("unread_only", True)))
            mark_read = bool(wf.get("mark_read_after", acfg.get("mark_read_after", False)))
            # 分页翻越积压：单轮最多 MAX_PAGES_PER_ROUND 页；已处理邮件由持久记录去重
            page = 1
            while page <= MAX_PAGES_PER_ROUND:
                try:
                    data = self.svc.get_messages(folder_ref, page=page, page_size=batch,
                                                 unread_only=unread_only)
                except Exception as exc:
                    log.warning("工作流「%s」扫描失败（下一轮自动重试）：%s", rule.get("name"), exc)
                    break
                self._rule_last[rid] = time.time()
                folders.add(data.get("folder", folder_ref))
                items = data.get("items", [])
                for msg in items:
                    mid = str(msg.get("id") or "")
                    if not mid:
                        continue
                    if self._is_processed(rid, mid):
                        continue
                    scanned += 1
                    outcome_state = self._process_one(rule, rid, msg, mark_read, details)
                    if outcome_state == "matched":
                        matched += 1
                    elif outcome_state == "error":
                        failed += 1
                page += 1
                if len(items) < batch:
                    break
        result = {"scanned": scanned, "matched": matched, "failed": failed,
                  "details": details[:20], "folders": sorted(folders)}
        if scanned:
            log.info("自动化本轮：扫描 %s 封，命中 %s 封，失败 %s 封", scanned, matched, failed)
        if matched:
            get_hub().push(f"自动化本轮命中 {matched} 封邮件", "success", source="automation")
        if failed:
            get_hub().push(f"自动化本轮有 {failed} 封邮件处理失败，详见调试日志",
                           "warning", source="automation")
        return result

    def _process_one(self, rule: dict, rid: str, msg: dict,
                     mark_read: bool, details: list) -> str:
        """处理单封邮件，返回 matched / unmatched / error。
        成功 → 持久标记；失败 → 计数重试，超限标记 failed。"""
        mid = str(msg.get("id"))
        key = (rid, mid)
        try:
            if hasattr(self.svc, "_fetch"):
                item = self.svc._fetch(mid, msg.get("change_key"))
            else:
                item = self.svc._worker.call(lambda: self.svc._get_item(mid))
            outcome = self.runner.run_rules(msg, item=item, rule_list=[rule])
            if not outcome.get("matched"):
                # 未命中条件：同样标记已处理（该工作流对此邮件的判断已给出结论）
                self._fail_counts.pop(key, None)
                self._mark_processed(rid, mid, "scanned", msg.get("subject", ""))
                return "unmatched"
            details.append({"subject": msg.get("subject"), "rules": outcome["matched"],
                            "workflow": rule.get("name")})
            if mark_read and not msg.get("is_read"):
                try:
                    self.svc.mark_read(mid, msg.get("change_key"), True)
                except Exception as exc:
                    log.warning("处理后标记已读失败: %s", exc)
            self._fail_counts.pop(key, None)
            self._mark_processed(rid, mid, "ok", msg.get("subject", ""))
            return "matched"
        except Exception as exc:
            count = self._fail_counts.get(key, 0) + 1
            self._fail_counts[key] = count
            log.warning("处理邮件失败（第 %d 次）%s: %s",
                        count, msg.get("subject"), exc)
            if count >= MAX_RETRIES:
                self._fail_counts.pop(key, None)
                self._mark_processed(rid, mid, "failed", msg.get("subject", ""))
                details.append({"subject": msg.get("subject"),
                                "error": f"连续 {MAX_RETRIES} 次处理失败：{exc}",
                                "workflow": rule.get("name")})
                get_hub().push(f"邮件「{msg.get('subject', '')[:40]}」连续处理失败已跳过",
                               "error", source="automation")
            return "error"
