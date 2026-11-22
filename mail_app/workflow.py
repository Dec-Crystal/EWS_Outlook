# -*- coding: utf-8 -*-
"""工作流执行器：把规则动作落到真实邮件操作上，含 Webhook、本地命令、附件落盘。"""
from __future__ import annotations

import json
import logging
import re
import shlex
import subprocess
import threading
from datetime import datetime, timezone
from pathlib import Path

import requests
from exchangelib import FileAttachment, HTMLBody, Mailbox
from exchangelib.extended_properties import Flag

import config as cfgmod
import rules_engine as rules

log = logging.getLogger("ews_terminal.workflow")


def safe_filename(name: str) -> str:
    name = re.sub(r'[\\/:*?"<>|\x00-\x1f]', "_", str(name or "attachment")).strip(" .")
    return name or "attachment"


def unique_path(directory: Path, filename: str) -> Path:
    directory.mkdir(parents=True, exist_ok=True)
    target = directory / filename
    if not target.exists():
        return target
    stem, suffix = target.stem, target.suffix
    for i in range(1, 10000):
        candidate = directory / f"{stem}_{i}{suffix}"
        if not candidate.exists():
            return candidate
    raise OSError("无法生成不重名的文件名")


class MessageContext:
    """单封邮件的动作执行上下文，供规则引擎回调。

    v1.2 起统一经服务层接口执行（EWS / Outlook 桥接同构），
    不再直接操作 exchangelib 对象，保证双模式行为一致。
    """

    def __init__(self, svc, item, msg: dict, runner: "WorkflowRunner"):
        self.svc = svc
        self.item = item          # 原始邮件对象（可能为 None：dry-run）
        self.msg = msg            # 序列化后的字典
        self.runner = runner
        self._id = msg.get("id", "")
        self._ck = msg.get("change_key", "")

    def _require_item(self):
        if self.item is None:
            raise RuntimeError("预览模式不执行真实操作")
        return self.item

    def move_to_folder(self, folder_ref: str) -> str:
        self._require_item()
        self.svc.move_message(self._id, self._ck, folder_ref)
        return f"已移动到 {folder_ref}"

    def ensure_folder(self, path: str) -> str:
        """按路径逐级创建文件夹（父级不存在时自动创建），返回规范化路径。"""
        parts = [p for p in str(path or "").strip().replace("\\", "/").split("/") if p]
        if not parts:
            return ""
        parent, cur = "root", ""
        for p in parts:
            cur = (cur + "/" + p).strip("/")
            try:
                self.svc.resolve_folder(cur)
            except Exception:
                self.svc.create_folder(parent, p)
            parent = cur
        return cur

    def copy_to_folder(self, folder_ref: str) -> str:
        self._require_item()
        self.svc.copy_message(self._id, self._ck, folder_ref)
        return f"已复制到 {folder_ref}"

    def delete(self, hard: bool = False) -> str:
        self._require_item()
        self.svc.delete_message(self._id, self._ck, hard=hard)
        return "已删除（进入可恢复项）" if hard else "已删除（进入已删除邮件）"

    def mark_read(self, value: bool = True) -> str:
        self._require_item()
        self.svc.mark_read(self._id, self._ck, value)
        return "已标记为" + ("已读" if value else "未读")

    def flag(self, value: str = "Flagged") -> str:
        self._require_item()
        self.svc.set_flag(self._id, self._ck, value)
        return f"旗标已设为 {value}"

    def categorize(self, categories: list, mode: str = "set") -> str:
        self._require_item()
        current = list(self.msg.get("categories") or [])
        if mode == "append":
            merged = list(dict.fromkeys(current + list(categories)))
        elif mode == "remove":
            merged = [c for c in current if c not in categories]
        else:
            merged = list(categories)
        self.svc.set_categories(self._id, self._ck, merged)
        return "分类已设为 " + (", ".join(merged) or "(空)")

    def forward(self, to: list) -> str:
        if not to:
            raise ValueError("转发缺少收件人")
        self._require_item()
        self.svc.forward_mail(self._id, self._ck, to)
        return "已转发给 " + ", ".join(to)

    def reply(self, body: str, html: bool = False) -> str:
        self._require_item()
        self.svc.reply_mail(self._id, self._ck, body, html=html)
        return "已自动回复发件人"

    def save_attachments(self, folder: str | None = None) -> str:
        self._require_item()
        result = self.svc.save_attachments(self._id, self._ck, folder or None)
        saved = result.get("saved", [])
        if not saved:
            return "没有可保存的文件附件"
        return f"已保存 {len(saved)} 个附件到 {result.get('dir', '')}"

    def webhook(self, url: str, method: str = "POST") -> str:
        return self.runner.webhook(url, method, self.msg)

    def run_command(self, command: str) -> str:
        return self.runner.run_command(command, self.msg)

    def run_script(self, script: str, args: dict | None = None) -> str:
        """执行脚本库脚本（保留真实 item）。"""
        return self.runner.run_script_action(self, script, args)

    # ---------------------------------------------------------- 脚本库支持
    def log(self, message="") -> None:
        log.info("脚本输出[%s]: %s", self.msg.get("subject", "?"), message)

    @property
    def mail(self) -> dict:
        return self.msg


class WorkflowRunner:
    """规则执行 + 工作流副作用（Webhook / 命令 / 统计）。线程安全计数。"""

    def __init__(self, svc):
        self.svc = svc
        self.cfg = cfgmod.load_config()
        self._lock = threading.Lock()
        self.stats = {"processed": 0, "matched": 0, "actions_ok": 0, "actions_failed": 0,
                      "errors": 0, "started_at": None}

    def reload_config(self):
        self.cfg = cfgmod.load_config()

    # ------------------------------------------------------------ 规则执行
    def run_rules(self, msg: dict, item=None, rule_list: list | None = None,
                  dry_run: bool = False) -> dict:
        self.reload_config()
        rule_list = rule_list if rule_list is not None else self.cfg.get("rules", [])
        ordered = sorted(rule_list, key=lambda r: r.get("priority", 100))
        matched, action_results = [], []
        ctx = MessageContext(self.svc, item, msg, self)
        stopped = False
        for rule in ordered:
            if not rules.rule_matches(rule, msg):
                continue
            matched.append(rule.get("name") or rule.get("id", "?"))
            if dry_run:
                action_results.append({
                    "rule": rule.get("name"), "dry_run": True,
                    "actions": [a.get("type") for a in rule.get("actions", [])],
                })
                continue
            try:
                results = rules.execute_actions(rule, msg, ctx)
                action_results.append({"rule": rule.get("name"), "results": results})
                with self._lock:
                    self.stats["actions_ok"] += sum(1 for r in results if r["ok"])
                    self.stats["actions_failed"] += sum(1 for r in results if not r["ok"])
            except rules.StopProcessing:
                stopped = True
                break
            except Exception as exc:
                log.exception("规则 %s 执行异常", rule.get("name"))
                action_results.append({"rule": rule.get("name"),
                                       "results": [{"action": "*", "ok": False, "detail": str(exc)}]})
                with self._lock:
                    self.stats["errors"] += 1
        with self._lock:
            self.stats["processed"] += 1
            if matched:
                self.stats["matched"] += 1
        return {"subject": msg.get("subject", ""), "matched": matched,
                "actions": action_results, "stopped": stopped, "dry_run": dry_run}

    # ------------------------------------------------------------ 副作用
    def webhook(self, url: str, method: str, msg: dict) -> str:
        if not url or not url.lower().startswith(("http://", "https://")):
            raise ValueError("Webhook 地址无效（需 http/https）")
        timeout = self.cfg["workflow"].get("webhook_timeout", 10)
        payload = {
            "event": "ews_terminal.rule_matched",
            "time": datetime.now(timezone.utc).isoformat(),
            "message": {k: msg.get(k) for k in
                        ("id", "subject", "sender", "sender_email", "ts", "folder",
                         "has_attachment", "importance", "categories")},
        }
        resp = requests.request(method.upper() or "POST", url, json=payload, timeout=timeout)
        resp.raise_for_status()
        return f"Webhook 已调用（HTTP {resp.status_code}）"

    def run_command(self, command: str, msg: dict) -> str:
        if not command:
            raise ValueError("命令为空")
        # 原生命令行（需显式启用）。脚本库脚本在 rules_engine._dispatch 中走 ctx.run_script。
        if not self.cfg["workflow"].get("allow_command_action", False):
            raise PermissionError("本地命令动作未启用（自动化工作流 → 设置 → 允许执行本地命令）")
        timeout = self.cfg["workflow"].get("command_timeout", 60)
        # v2.1 安全加固：先按 shell 语法把命令模板切分为参数，再逐参数做占位符替换，
        # 最后以参数列表 + shell=False 执行。邮件主题等不可信内容整体落在单个参数内，
        # 无法注入 & | > 等 shell 元字符。注意：管道/重定向等 shell 特性不再支持。
        try:
            parts = shlex.split(str(command))
        except ValueError as exc:
            raise ValueError(f"命令格式无效（引号不匹配等）：{exc}") from exc
        if not parts:
            raise ValueError("命令为空")
        rendered = [rules.render_template(p, msg) for p in parts]
        rendered = [p for p in rendered if p != ""]
        if not rendered:
            raise ValueError("命令模板替换后为空")
        log.info("执行本地命令（参数化执行）: %s", rendered)
        proc = subprocess.run(rendered, shell=False, capture_output=True, text=True,
                              timeout=timeout, cwd=str(cfgmod.APP_DIR))
        if proc.returncode != 0:
            raise RuntimeError(f"命令退出码 {proc.returncode}: {(proc.stderr or proc.stdout)[:500]}")
        return f"命令执行成功（退出码 0）{(proc.stdout or '')[:200]}"

    def run_script_action(self, ctx, script: str, args: dict | None = None) -> str:
        """执行脚本库中的 Python 脚本，保留真实 item 上下文。"""
        import scripts as scriptlib
        result = scriptlib.run_script(script, ctx, [ctx.msg], args)
        if result.get("error"):
            raise RuntimeError(f"脚本 {script} 执行失败:\n{result['error'][:600]}")
        out = result.get("output", "")
        return f"脚本 {script} 执行完成" + (f"：{out[:300]}" if out else "")

    def snapshot_stats(self) -> dict:
        with self._lock:
            return dict(self.stats)
