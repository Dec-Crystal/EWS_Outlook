# -*- coding: utf-8 -*-
"""JS Bridge API：pywebview 暴露给前端的唯一入口。

约定：所有方法返回 {"ok": bool, "data": ...} 或 {"ok": False, "error": str}，
前端统一处理；业务异常在此收敛为友好中文提示，调试细节进日志。
"""
from __future__ import annotations

import copy
import functools
import json
import logging
import os
import re
import sys
import uuid
from datetime import datetime
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from sheet_app.api import SheetApi  # noqa: E402

import body_tables
import config as cfgmod
import logging_setup
import rules_engine as rules
from automation import AutomationScheduler
import ews_service
import mail_features
import net_setup
from notifications import get_hub
from ews_service import EwsService, friendly_error
from outlook_bridge import OutlookBridge
from workflow import WorkflowRunner

log = logging.getLogger("ews_terminal.api")

APP_VERSION = "2.1.0"
MAX_MAIL_BATCH = 50  # 每次列表/搜索最多读取的邮件数，避免一次性拉取过多


def guard(fn):
    @functools.wraps(fn)
    def wrapper(*args, **kwargs):
        try:
            return {"ok": True, "data": fn(*args, **kwargs)}
        except Exception as exc:
            log.debug("API %s 调用失败", fn.__name__, exc_info=True)
            log.error("操作失败 [%s]: %s", fn.__name__, exc)
            return {"ok": False, "error": friendly_error(exc)}
    return wrapper


class Api(SheetApi):
    def __init__(self):
        super().__init__()  # 表格工作簿：邮件与表格共用同一 JS Bridge
        self.ews = EwsService()
        self.bridge = OutlookBridge()
        mode = cfgmod.load_config().get("connection", {}).get("mode", "ews")
        self._mode = mode if mode in ("ews", "outlook") else "ews"
        self.svc = self.ews if self._mode == "ews" else self.bridge
        self.runner = WorkflowRunner(self.svc)
        self.scheduler = AutomationScheduler(self.svc, self.runner)
        self.store = mail_features.get_store()
        self.features = mail_features.FeatureScheduler(self.svc)
        self._window = None
        self._sheet_windows = []  # 独立数据表窗口引用，防止被 GC
        self._script_editors = []  # 独立脚本编辑器窗口引用，防止被 GC
        cfgmod.ensure_dirs()

    def _reroute(self, svc):
        """切换活动服务时同步更新规则执行器与两个调度器。"""
        self.svc = svc
        self.runner.svc = svc
        self.runner.reload_config()
        self.scheduler.svc = svc
        self.features.svc = svc

    def bind_window(self, window):
        self._window = window

    def _notify(self, message: str, level: str = "info"):
        """向前端推送 toast（窗口可用时），并写入通知中心（v2.1）。"""
        get_hub().push(message, level, source="app")
        if self._window is None:
            return
        try:
            payload = json.dumps({"message": message, "level": level}, ensure_ascii=False)
            self._window.evaluate_js(f"window.__onBackendEvent && window.__onBackendEvent({payload})")
        except Exception:
            pass

    def _broadcast_theme(self, ui: dict | None = None):
        """把主应用外观同步到所有独立表格窗口。"""
        ui = ui or cfgmod.load_config().get("ui", {})
        payload = {
            "theme": ui.get("theme", "dark"),
            "accent": ui.get("accent", "indigo"),
            "animations": ui.get("animations", True),
        }
        script = ("window.__onThemeChange && window.__onThemeChange("
                  + json.dumps(payload, ensure_ascii=False) + ")")
        for window, _api in list(self._sheet_windows) + list(self._script_editors):
            try:
                window.evaluate_js(script)
            except Exception as exc:
                log.debug("同步窗口主题失败：%s", exc)

    # ------------------------------------------------------------ 状态/配置
    @guard
    def get_state(self):
        cfg = cfgmod.load_config()
        scfg = dict(cfg["server"])
        has_password = bool(cfgmod.get_password(scfg.get("email", "")))
        scfg["password"] = ""
        scfg["client_secret"] = ""
        return {
            "version": APP_VERSION,
            "mode": self._mode,
            "setup_done": cfg.get("connection", {}).get("setup_done", False),
            "windows_user": net_setup.current_windows_user(),
            "proxy_info": net_setup.probe_proxy(),
            "connected": self.svc.connected,
            "email": self.svc.connected_email,
            "server": self.svc.connected_server,
            "has_password": has_password,
            "config": {**cfg, "server": scfg},
            "automation": self.scheduler.status(),
            "rules_count": len(cfg.get("rules", [])),
            "meta": {
                "fields": rules.FIELD_LABELS,
                "operators": rules.OPERATOR_LABELS,
                "actions": rules.ACTION_LABELS,
                "action_types": rules.ACTION_TYPES,
                "versions": sorted(ews_service.VERSION_MAP),
            },
        }

    @guard
    def save_settings(self, server: dict, ui: dict | None = None,
                      workflow: dict | None = None, logging_cfg: dict | None = None):
        cfg = cfgmod.load_config()
        server = dict(server or {})
        password = server.pop("password", "")
        client_secret = server.pop("client_secret", "")
        cfg["server"].update({k: v for k, v in server.items() if v is not None})
        if ui:
            cfg["ui"].update(ui)
        if workflow:
            cfg["workflow"].update(workflow)
        if logging_cfg:
            cfg["logging"].update(logging_cfg)
            lcfg = cfg["logging"]
            logging_setup.setup_logging(debug=lcfg["debug"], console=lcfg["console"],
                                        max_bytes=lcfg["max_bytes"], backup_count=lcfg["backup_count"],
                                        memory_capacity=lcfg["memory_capacity"])
            log.info("日志配置已更新（debug=%s）", lcfg["debug"])
        cfgmod.save_config(cfg)
        cfgmod.ensure_dirs(cfg)
        if password:
            where = cfgmod.store_password(cfg["server"].get("email", ""), password,
                                          cfg["server"].get("use_keyring", True))
            log.info("密码已保存（存储位置：%s）", where)
            if where == "config":
                cfg["server"]["password"] = password
                cfgmod.save_config(cfg)
                # v2.1：明文回退必须让用户知情，不能静默落盘
                self._notify("Windows 凭据库不可用，密码已明文保存到 config.json，"
                            "请注意该文件的访问权限", "warning")
        if client_secret:
            cfg["server"]["client_secret"] = client_secret
            cfgmod.save_config(cfg)
        self.runner.reload_config()
        if ui and any(k in ui for k in ("theme", "accent", "animations")):
            self._broadcast_theme(cfg["ui"])
        return {"saved": True, "password_stored": bool(password)}

    @guard
    def clear_password(self):
        cfgmod.delete_password(cfgmod.load_config()["server"].get("email", ""))
        return {"cleared": True}

    # ------------------------------------------------------------ 连接
    @guard
    def connect(self):
        if self._mode == "outlook":
            info = self.bridge.connect()
        else:
            info = self.ews.connect()
        self._notify(f"已连接 {info['email']}", "success")
        return info

    @guard
    def disconnect(self):
        self.scheduler.stop()
        self.svc.disconnect()
        return {"disconnected": True}

    # ------------------------------------------------------------ v1.2 模式 / 欢迎页
    @guard
    def set_mode(self, mode: str):
        if mode not in ("ews", "outlook"):
            raise ValueError("连接模式无效（ews / outlook）")
        if mode == self._mode:
            return {"mode": mode, "changed": False}
        self.scheduler.stop()
        try:
            self.svc.disconnect()
        except Exception:
            pass
        self._mode = mode
        self._reroute(self.ews if mode == "ews" else self.bridge)
        cfgmod.update_config({"connection": {"mode": mode}})
        log.info("连接模式已切换：%s", mode)
        return {"mode": mode, "changed": True}

    @guard
    def complete_setup(self):
        cfgmod.update_config({"connection": {"setup_done": True}})
        return {"setup_done": True}

    @guard
    def reopen_welcome(self):
        cfgmod.update_config({"connection": {"setup_done": False}})
        return {"setup_done": False}

    @guard
    def detect_outlook(self):
        """探测已打开的 Outlook Classic 会话与邮箱存储列表。"""
        return self.bridge.detect_stores()

    @guard
    def connect_outlook(self, store_id: str = "", profile: str = ""):
        info = self.bridge.connect(store_id, profile)
        if self._mode != "outlook":
            self._mode = "outlook"
            self._reroute(self.bridge)
            cfgmod.update_config({"connection": {"mode": "outlook"}})
        self._notify(f"已桥接 Outlook 邮箱：{info['email']}", "success")
        return info

    @guard
    def get_proxy_info(self):
        info = net_setup.probe_proxy()
        info["config"] = cfgmod.load_config().get("proxy", {})
        return info

    @guard
    def save_proxy_settings(self, proxy: dict):
        proxy = dict(proxy or {})
        if proxy.get("mode") not in ("system", "manual", "none"):
            raise ValueError("代理模式无效")
        if proxy.get("mode") == "manual" and not (proxy.get("url") or "").strip():
            raise ValueError("手动代理模式需要填写代理地址")
        cfg = cfgmod.update_config({"proxy": proxy})
        return cfg["proxy"]

    @guard
    def apply_proxy(self):
        return net_setup.apply_network()

    @guard
    def get_stats(self):
        return self.svc.stats()

    # ------------------------------------------------------------ 文件夹/邮件
    @guard
    def get_folders(self):
        return {"tree": self.svc.folder_tree(), "quick": self.svc.quick_folders()}

    @guard
    def create_folder(self, parent_ref: str, name: str):
        return self.svc.create_folder(parent_ref, name)

    @guard
    def get_messages(self, folder_ref: str = "inbox", page: int = 1, page_size: int = 25,
                     unread_only: bool = False, search: str = ""):
        size = max(1, min(MAX_MAIL_BATCH, int(page_size or 25)))
        return self.svc.get_messages(folder_ref, page, size, unread_only, search)

    @guard
    def get_message(self, item_id: str, change_key: str = ""):
        return self.svc.get_message(item_id, change_key or None)

    @guard
    def search_messages(self, query: str, folder_ref: str = "inbox", limit: int = 50):
        return self.svc.search(query, folder_ref, max(1, min(MAX_MAIL_BATCH, int(limit or 50))))

    @guard
    def search_messages_advanced(self, criteria: dict | None = None):
        """按文件夹 / 标题关键字 / 收件或发件日期范围智能查找（最多 50 封）。"""
        criteria = dict(criteria or {})
        limit = max(1, min(MAX_MAIL_BATCH, int(criteria.get("limit") or 50)))
        criteria["limit"] = limit
        return self.svc.advanced_search(criteria)

    @guard
    def send_mail(self, payload: dict):
        result = self.svc.send_mail(
            to=payload.get("to", []), subject=payload.get("subject", ""),
            body=payload.get("body", ""), cc=payload.get("cc", []),
            bcc=payload.get("bcc", []), html=bool(payload.get("html", False)),
            attachments=payload.get("attachments", []),
            importance=payload.get("importance", "Normal"))
        self.store.record("send", payload.get("subject", ""))
        return result

    @guard
    def reply_mail(self, item_id: str, change_key: str, body: str,
                   html: bool = False, reply_all: bool = False):
        return self.svc.reply_mail(item_id, change_key, body, html, reply_all)

    @guard
    def forward_mail(self, item_id: str, change_key: str, to: list, body: str = ""):
        return self.svc.forward_mail(item_id, change_key, to, body)

    @guard
    def message_action(self, item_id: str, change_key: str, action: str, value=None):
        if action == "read":
            return self.svc.mark_read(item_id, change_key, True)
        if action == "unread":
            return self.svc.mark_read(item_id, change_key, False)
        if action == "flag":
            return self.svc.set_flag(item_id, change_key, value or "Flagged")
        if action == "unflag":
            return self.svc.set_flag(item_id, change_key, "NotFlagged")
        if action == "categorize":
            return self.svc.set_categories(item_id, change_key, value or [])
        if action == "move":
            return self.svc.move_message(item_id, change_key, value)
        if action == "copy":
            return self.svc.copy_message(item_id, change_key, value)
        if action == "delete":
            return self.svc.delete_message(item_id, change_key, hard=False)
        if action == "hard_delete":
            return self.svc.delete_message(item_id, change_key, hard=True)
        raise ValueError(f"未知邮件动作: {action}")

    @guard
    def bulk_action(self, folder_ref: str, ids: list, action: str, value=None):
        kw = {}
        if action == "move":
            kw["folder"] = value
        elif action == "categorize":
            kw["categories"] = value or []
        elif action == "flag":
            kw["status"] = value or "Flagged"
        return self.svc.bulk_action(folder_ref, ids, action, **kw)

    @guard
    def save_attachments(self, item_id: str, change_key: str = "", dest: str = ""):
        result = self.svc.save_attachments(item_id, change_key, dest or None) or {}
        count = len(result.get("saved") or [])
        result["message"] = f"已保存 {count} 个附件到 {result.get('dir', '')}" if count else "该邮件没有可保存的附件"
        return result

    # ------------------------------------------------------------ 保存路径 / 正文表格
    @staticmethod
    def _path_status(raw: str) -> dict:
        """校验保存目录（自动创建），返回状态而不抛异常。"""
        try:
            p = Path(str(raw or "").strip()).expanduser()
            if not str(p):
                return {"path": "", "exists": False, "writable": False, "error": "路径为空"}
            p.mkdir(parents=True, exist_ok=True)
            exists, writable = p.is_dir(), os.access(str(p), os.W_OK)
            return {
                "path": str(p.resolve()), "exists": exists, "writable": writable,
                "error": "" if writable else "目录不可写或不存在",
            }
        except Exception as exc:
            return {"path": str(raw or ""), "exists": False, "writable": False, "error": str(exc)}

    def _save_paths_payload(self) -> dict:
        cfg = cfgmod.load_config().get("workflow", {})
        return {
            "attachment": self._path_status(cfg.get("attachment_dir", "")),
            "export": self._path_status(cfg.get("export_dir", "")),
            "body_table": self._path_status(cfg.get("body_table_dir", "")),
            "table_format": cfg.get("table_format", "xlsx"),
            "table_name_template": cfg.get("table_name_template", "{subject}_{date}"),
        }

    @guard
    def open_sheet_window(self):
        """打开独立数据表窗口；每个窗口拥有独立工作簿/撤销栈/剪贴板。"""
        import webview  # noqa: PLC0415
        from sheet_window import SheetWindowApi  # noqa: PLC0415

        index_html = cfgmod.WEB_DIR / "index.html"
        if not index_html.is_file():
            raise FileNotFoundError(f"找不到前端页面：{index_html}")

        parent = self

        def spawn_next():
            return parent.open_sheet_window()["data"]

        idx = len(self._sheet_windows) + 1
        title = f"数据表 {idx}"
        child_api = SheetWindowApi(title)
        child_api.set_open_window_callback(spawn_next)
        cfg = cfgmod.load_config()
        bg = "#0b1020" if cfg.get("ui", {}).get("theme") == "dark" else "#f4f6fb"
        child = webview.create_window(
            title=f"{title} — PyExcel Studio",
            url=str(index_html) + "#sheet-window",
            js_api=child_api,
            width=1180, height=800,
            min_size=(900, 600),
            background_color=bg,
            text_select=True,
        )
        child_api.bind_window(child)
        self._sheet_windows.append((child, child_api))
        log.info("打开独立数据表窗口 #%d", idx)
        return {"index": idx, "title": title, "total": len(self._sheet_windows)}

    @guard
    def open_script_editor(self, kind: str = "mail", name: str = ""):
        """打开独立脚本编辑器窗口（kind: mail | sheet）。"""
        import webview  # noqa: PLC0415
        from script_editor import ScriptEditorApi  # noqa: PLC0415

        kind = kind if kind in ("mail", "sheet") else "mail"
        editor_html = cfgmod.WEB_DIR / "script_editor.html"
        if not editor_html.is_file():
            raise FileNotFoundError(f"找不到编辑器页面：{editor_html}")

        label = "表格脚本" if kind == "sheet" else "邮件脚本"
        title = f"{name or ('新建' + label)} — 脚本编辑器"
        child_api = ScriptEditorApi(kind)
        cfg = cfgmod.load_config()
        bg = "#0b1020" if cfg.get("ui", {}).get("theme") == "dark" else "#f4f6fb"
        url = str(editor_html)
        if name:
            url += "#" + __import__("urllib.parse", fromlist=["quote"]).quote(str(name))
        child = webview.create_window(
            title=title, url=url, js_api=child_api,
            width=1000, height=760, min_size=(720, 520),
            background_color=bg, text_select=True,
        )
        child_api.bind_window(child)
        self._script_editors.append((child, child_api))
        log.info("打开脚本编辑器窗口：%s（%s）", name or "(新建)", kind)
        return {"kind": kind, "name": name}

    @guard
    def get_save_paths(self):
        return self._save_paths_payload()

    @guard
    def set_save_path(self, kind: str, path: str):
        """设置自定义保存目录。kind: attachment | export | body_table。"""
        key_map = {"attachment": "attachment_dir", "export": "export_dir", "body_table": "body_table_dir"}
        key = key_map.get(str(kind or ""))
        if not key:
            raise ValueError("未知路径类型，仅支持 attachment / export / body_table")
        raw = str(path or "").strip()
        if not raw:
            raise ValueError("路径不能为空")
        target = Path(raw).expanduser()
        if target.exists() and not target.is_dir():
            raise ValueError("目标路径不是文件夹")
        try:
            target.mkdir(parents=True, exist_ok=True)
            probe = target / ".ews_write_test"
            probe.write_text("", encoding="utf-8")
            probe.unlink()
        except OSError as exc:
            raise ValueError(f"目录不可写：{exc}") from exc
        cfgmod.update_config({"workflow": {key: str(target.resolve())}})
        return self._save_paths_payload()

    # ------------------------------------------------------------ 设置导入/导出
    SENSITIVE_FIELDS = (("server", "password"), ("server", "client_secret"))
    KEEP_MARKER = "__KEEP_EXISTING__"

    @guard
    def export_settings(self):
        """导出全部设置；敏感凭据以占位符标记，导入时保留本机原值。"""
        safe = copy.deepcopy(cfgmod.load_config())
        for section, key in self.SENSITIVE_FIELDS:
            if safe.get(section, {}).get(key):
                safe[section][key] = self.KEEP_MARKER
        return {
            "config": safe,
            "meta": {"version": APP_VERSION,
                     "exported_at": datetime.now().isoformat(timespec="seconds")},
        }

    @guard
    def save_settings_file(self, path: str):
        data = self.export_settings()["data"]
        target = Path(str(path or "").strip())
        if not str(target):
            raise ValueError("请指定保存路径")
        if target.suffix.lower() != ".json":
            target = target.with_suffix(".json")
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        log.info("设置已导出：%s", target)
        return str(target)

    def _backup_current(self) -> str:
        """导入前自动备份当前设置到 data/settings_backups/。"""
        backup_dir = cfgmod.DATA_DIR / "settings_backups"
        backup_dir.mkdir(parents=True, exist_ok=True)
        path = backup_dir / f"settings_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json"
        payload = {"config": cfgmod.load_config(),
                   "meta": {"version": APP_VERSION, "backup": True,
                            "created_at": datetime.now().isoformat(timespec="seconds")}}
        path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        return str(path)

    def _apply_import(self, raw) -> dict:
        cfg = raw.get("config") if isinstance(raw, dict) and "config" in raw else raw
        if not isinstance(cfg, dict):
            raise ValueError("设置文件格式无效：缺少 config 对象")
        known_sections = {"connection", "server", "proxy", "outlook", "rules",
                          "automation", "workflow", "ui", "logging"}
        if not any(key in cfg for key in known_sections):
            raise ValueError("设置文件格式无效：未找到任何已知配置段")
        current = cfgmod.load_config()
        incoming = copy.deepcopy(cfg)
        for section, key in self.SENSITIVE_FIELDS:
            value = incoming.get(section, {}).get(key) if isinstance(incoming.get(section), dict) else None
            if value == self.KEEP_MARKER:
                incoming[section][key] = current.get(section, {}).get(key, "")
        merged = cfgmod._deep_merge(current, incoming)
        backup = self._backup_current()
        cfgmod.save_config(merged)
        log.info("设置已导入（备份：%s），覆盖 %d 个配置段", backup, len(merged))
        return {"sections": sorted(merged.keys()),
                "mode": merged.get("connection", {}).get("mode", "ews"),
                "backup": backup}

    @guard
    def import_settings(self, payload, confirm: bool = False):
        if not confirm:
            raise ValueError("导入设置会覆盖当前配置，请先确认")
        return self._apply_import(payload)

    @guard
    def load_settings_file(self, path: str, confirm: bool = False):
        if not confirm:
            raise ValueError("导入设置会覆盖当前配置，请先确认")
        target = Path(str(path or "").strip())
        if not target.is_file():
            raise FileNotFoundError(f"设置文件不存在：{target}")
        try:
            raw = json.loads(target.read_text(encoding="utf-8"))
        except (OSError, ValueError) as exc:
            raise ValueError(f"设置文件解析失败：{exc}") from exc
        return self._apply_import(raw)

    @guard
    def get_folder_prefs(self):
        """文件夹树外观偏好：钉住 + 背景色（仅视觉，不影响邮件数据）。"""
        return cfgmod.load_config().get("ui", {}).get("folder_prefs", {})

    @guard
    def set_folder_pref(self, folder_id: str, pinned=None, color=None):
        fid = str(folder_id or "").strip()
        if not fid:
            raise ValueError("文件夹 ID 不能为空")
        cfg = cfgmod.load_config()
        prefs = cfg.setdefault("ui", {}).setdefault("folder_prefs", {})
        entry = dict(prefs.get(fid) or {})
        if pinned is not None:
            entry["pinned"] = bool(pinned)
        if color is not None:
            value = str(color or "").strip()
            if value and not re.fullmatch(r"#[0-9a-fA-F]{6}", value):
                raise ValueError("颜色需为 #RRGGBB 格式，例如 #6366f1")
            if value:
                entry["color"] = value
            else:
                entry.pop("color", None)
        prefs[fid] = entry
        cfgmod.save_config(cfg)
        return prefs

    @guard
    def reset_folder_pref(self, folder_id: str):
        fid = str(folder_id or "").strip()
        cfg = cfgmod.load_config()
        prefs = cfg.setdefault("ui", {}).setdefault("folder_prefs", {})
        prefs.pop(fid, None)
        cfgmod.save_config(cfg)
        return prefs

    @guard
    def set_table_options(self, fmt: str = "xlsx", template: str = "{subject}_{date}"):
        """设置正文表格保存格式与命名模板。"""
        fmt = str(fmt or "xlsx").lower().lstrip(".")
        if fmt not in ("xlsx", "csv"):
            raise ValueError("格式仅支持 xlsx / csv")
        if not str(template or "").strip():
            raise ValueError("命名模板不能为空")
        cfgmod.update_config({"workflow": {"table_format": fmt, "table_name_template": template}})
        return self._save_paths_payload()

    @guard
    def pick_save_dir(self):
        """弹出系统目录选择框，供右键菜单快捷修改路径。"""
        if self._window is None:
            raise RuntimeError("窗口未就绪")
        import webview
        result = self._window.create_file_dialog(webview.FOLDER_DIALOG)
        if result:
            return result[0] if isinstance(result, (list, tuple)) else str(result)
        return ""

    @guard
    def preview_body_tables(self, item_id: str, change_key: str = ""):
        """预览邮件正文中识别到的表格（不落盘）。"""
        msg = self.svc.get_message(item_id, change_key or None)
        return body_tables.preview_tables(msg)

    @guard
    def extract_body_tables(self, item_id: str, change_key: str = "", dest: str = "",
                            fmt: str = "", template: str = "", confirmed: bool = False):
        """识别并保存正文表格；confirmed 必须由前端预览后显式传入。"""
        if not confirmed:
            raise ValueError("请先预览表格并确认保存")
        msg = self.svc.get_message(item_id, change_key or None)
        cfg = cfgmod.load_config().get("workflow", {})
        return body_tables.save_body_tables(
            msg, dest or "",
            fmt or cfg.get("table_format", "xlsx"),
            template or cfg.get("table_name_template", "{subject}_{date}"),
        )

    # ------------------------------------------------------------ 规则
    @guard
    def list_rules(self):
        return cfgmod.load_config().get("rules", [])

    @guard
    def save_rule(self, rule: dict):
        cfg = cfgmod.load_config()
        rule = dict(rule or {})
        if not rule.get("name"):
            raise ValueError("规则名称不能为空")
        if not rule.get("actions"):
            raise ValueError("规则至少需要一个动作")
        workflow_cfg = dict(rule.get("workflow") or {})
        workflow_cfg.setdefault("description", "")
        workflow_cfg.setdefault("folder", "")
        workflow_cfg.setdefault("interval_seconds", cfg.get("automation", {}).get("interval_seconds", 120))
        workflow_cfg.setdefault("batch_size", cfg.get("automation", {}).get("batch_size", 50))
        workflow_cfg.setdefault("unread_only", cfg.get("automation", {}).get("unread_only", True))
        workflow_cfg.setdefault("mark_read_after", cfg.get("automation", {}).get("mark_read_after", False))
        rule["workflow"] = workflow_cfg
        rules_list = cfg.get("rules", [])
        if rule.get("id"):
            for i, r in enumerate(rules_list):
                if r.get("id") == rule["id"]:
                    rules_list[i] = rule
                    break
            else:
                rules_list.append(rule)
        else:
            rule["id"] = uuid.uuid4().hex[:12]
            rule.setdefault("priority", (max([r.get("priority", 100) for r in rules_list],
                                           default=90) + 10))
            rules_list.append(rule)
        cfg["rules"] = rules_list
        cfgmod.save_config(cfg)
        log.info("规则已保存：%s", rule.get("name"))
        return rule

    @guard
    def delete_rule(self, rule_id: str):
        cfg = cfgmod.load_config()
        cfg["rules"] = [r for r in cfg.get("rules", []) if r.get("id") != rule_id]
        cfgmod.save_config(cfg)
        return {"deleted": rule_id}

    @guard
    def reorder_rules(self, ids: list):
        cfg = cfgmod.load_config()
        by_id = {r.get("id"): r for r in cfg.get("rules", [])}
        ordered = []
        for i, rid in enumerate(ids):
            if rid in by_id:
                by_id[rid]["priority"] = (i + 1) * 10
                ordered.append(by_id.pop(rid))
        ordered.extend(by_id.values())
        cfg["rules"] = ordered
        cfgmod.save_config(cfg)
        return {"count": len(ordered)}

    @guard
    def test_rule(self, rule: dict, msg: dict):
        """用样例邮件做 dry-run：只判断匹配与动作清单，不执行真实操作。"""
        matched = rules.rule_matches({**rule, "enabled": True}, msg)
        outcome = self.runner.run_rules(msg, item=None, rule_list=[{**rule, "enabled": True}],
                                        dry_run=True)
        return {"matched": matched, "outcome": outcome}

    @guard
    def run_rules_on_message(self, item_id: str, change_key: str):
        msg = self.svc.get_message(item_id, change_key or None)
        if self._mode == "outlook":
            item = self.bridge._worker.call(lambda: self.bridge._get_item(item_id))
        else:
            item = self.svc._fetch(item_id, change_key or None)
        outcome = self.runner.run_rules(msg, item=item)
        if outcome["matched"]:
            self._notify(f"规则命中：{', '.join(outcome['matched'])}", "success")
        return outcome

    # ------------------------------------------------------------ 自动化
    @guard
    def get_automation(self):
        return self.scheduler.status()

    @guard
    def save_automation(self, settings: dict):
        cfg = cfgmod.update_config({"automation": settings or {}})
        return cfg["automation"]

    @guard
    def start_automation(self):
        cfg = cfgmod.load_config()
        if not self.svc.connected:
            raise ConnectionError("请先连接服务器再启动自动化")
        if not [r for r in cfg.get("rules", []) if r.get("enabled", True)]:
            raise ValueError("没有启用的规则，请先创建规则")
        cfgmod.update_config({"automation": {"enabled": True}})
        return self.scheduler.start()

    @guard
    def stop_automation(self):
        cfgmod.update_config({"automation": {"enabled": False}})
        return self.scheduler.stop()

    @guard
    def run_automation_now(self):
        result = self.scheduler.run_once(force=True)
        self._notify(f"自动化完成：扫描 {result.get('scanned', 0)} 封，命中 {result.get('matched', 0)} 封",
                     "success")
        return result

    # ------------------------------------------------------------ 浏览器自动化（v2.0）
    @guard
    def browser_config(self):
        from browser import BrowserAutomation
        cfg = cfgmod.load_config().get("browser", {})
        ba = BrowserAutomation(cfg)
        avail = ba.check_available()
        return {"config": cfg, "available": avail.get("ok"), "available_msg": avail.get("message"),
                "available_channel": avail.get("channel")}

    @guard
    def save_browser_config(self, settings: dict):
        cfg = cfgmod.update_config({"browser": settings or {}})
        return cfg["browser"]

    @guard
    def browser_check(self):
        from browser import BrowserAutomation
        return BrowserAutomation(cfgmod.load_config().get("browser", {})).check_available()

    @guard
    def browser_verify_selector(self, url: str, upload_selector: str,
                                confirm_selector: str = "", timeout: int = 15,
                                headless: bool = None):
        """一次会话内同时验证 上传按钮 + 确认提交按钮 选择器。"""
        from browser import BrowserAutomation
        selectors = [upload_selector, confirm_selector]
        return BrowserAutomation(cfgmod.load_config().get("browser", {})).verify_selectors(
            url, selectors, timeout=timeout, headless=headless)

    @guard
    def browser_upload(self, payload: dict):
        from browser import BrowserAutomation
        p = dict(payload or {})
        result = BrowserAutomation(cfgmod.load_config().get("browser", {})).upload_file(
            url=p.get("url", ""), upload_selector=p.get("upload_selector", ""),
            file_path=p.get("file_path", ""), confirm_selector=p.get("confirm_selector", ""),
            wait_selector=p.get("wait_selector", ""), result_selector=p.get("result_selector", ""),
            timeout=p.get("timeout"), retries=p.get("retries"),
            headless=p.get("headless"), channel=p.get("channel"),
            upload_wait_seconds=p.get("upload_wait_seconds"))
        if result.get("ok"):
            self._notify(result.get("message", "上传完成"), "success")
        else:
            self._notify(result.get("message", "上传失败"), "error")
        return result

    # ------------------------------------------------------------ 日志
    @guard
    def get_logs(self, since_id: int = 0, limit: int = 500, level: str = "DEBUG"):
        handler = logging_setup.MEMORY_HANDLER
        if handler is None:
            return []
        return handler.tail(since_id=since_id, limit=limit, min_level=level)

    @guard
    def clear_logs(self):
        if logging_setup.MEMORY_HANDLER:
            logging_setup.MEMORY_HANDLER.clear()
        return {"cleared": True}

    @guard
    def log_js_error(self, message: str):
        log.error("前端 JS 错误: %s", message)
        return {"logged": True}

    @guard
    def logs_save(self, path: str, level: str = "DEBUG"):
        """把当前内存日志缓冲保存为文本文件（v2.1）。"""
        handler = logging_setup.MEMORY_HANDLER
        if handler is None:
            raise RuntimeError("日志系统尚未初始化")
        rows = handler.tail(since_id=0, limit=0, min_level=level)
        p = Path(str(path or "")).expanduser()
        if not p.suffix:
            p = p.with_suffix(".log")
        p.parent.mkdir(parents=True, exist_ok=True)
        lines = [f"{r['date']} {r['time']} [{r['level']}] {r['logger']}: {r['message']}"
                 for r in rows]
        p.write_text("\n".join(lines), encoding="utf-8")
        return {"path": str(p), "count": len(lines)}

    @guard
    def logs_export(self, level: str = "DEBUG"):
        """把当前内存日志导出到「文件保存路径 → 导出目录」（v2.1）。"""
        cfg = cfgmod.load_config()
        out_dir = Path(cfg["workflow"].get("export_dir") or (cfgmod.DATA_DIR / "exports"))
        out_dir.mkdir(parents=True, exist_ok=True)
        name = f"运行日志_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"
        result = self.logs_save(str(out_dir / name), level)
        self._notify(f"日志已导出到 {result['data']['path']}", "success")
        return result["data"]

    # ------------------------------------------------------------ 通知中心（v2.1）
    @guard
    def notifications_list(self, limit: int = 100):
        return get_hub().list(limit)

    @guard
    def notifications_read_all(self):
        return get_hub().mark_all_read()

    @guard
    def notifications_clear(self):
        return get_hub().clear()

    # ------------------------------------------------------------ v1.1 模板
    @guard
    def list_templates(self):
        return self.store.list_templates()

    @guard
    def save_template(self, data: dict):
        return self.store.save_template(data)

    @guard
    def delete_template(self, tid: str):
        self.store.delete_template(tid)
        return {"deleted": tid}

    # ------------------------------------------------------------ v1.1 定时发送
    @guard
    def schedule_mail(self, payload: dict, send_at: str):
        if not payload.get("to"):
            raise ValueError("收件人不能为空")
        return self.store.schedule_mail(payload, send_at)

    @guard
    def list_scheduled(self, include_done: bool = False):
        return self.store.list_scheduled(include_done)

    @guard
    def cancel_scheduled(self, sid: str):
        self.store.cancel_scheduled(sid)
        return {"cancelled": sid}

    # ------------------------------------------------------------ v1.1 稍后处理
    @guard
    def snooze_message(self, item_id: str, change_key: str, return_at: str,
                       folder_id: str = "", folder_name: str = ""):
        msg = self.svc.get_message(item_id, change_key or None)
        row = self.store.add_snooze(item_id, change_key, msg.get("subject", ""),
                                    msg.get("sender_email", ""),
                                    folder_id or msg.get("folder_id", ""),
                                    folder_name or msg.get("folder", ""), return_at)
        current_folder = msg.get("folder_id", "")
        if current_folder and current_folder != self.svc.require().inbox.id:
            moved = self.svc.move_message(item_id, change_key, "inbox")
            self.svc.mark_read(moved.get("id", item_id), moved.get("change_key", change_key), True)
        else:
            self.svc.mark_read(item_id, change_key, True)
        self._notify(f"已稍后处理：{msg.get('subject', '')}", "info")
        return row

    @guard
    def list_snoozed(self, include_done: bool = False):
        return self.store.list_snoozed(include_done)

    @guard
    def cancel_snooze(self, sid: str):
        self.store.cancel_snooze(sid)
        return {"cancelled": sid}

    # ------------------------------------------------------------ v1.1 待回复跟进
    @guard
    def add_followup(self, item_id: str, change_key: str, note: str = "", due: str = ""):
        subject, sender = "(未知主题)", ""
        if item_id and self.svc.connected:
            try:
                msg = self.svc.get_message(item_id, change_key or None)
                subject, sender = msg.get("subject", ""), msg.get("sender_email", "")
            except Exception as exc:
                log.debug("跟进取邮件信息失败（不影响本地记录）：%s", exc)
        return self.store.add_followup(item_id, change_key, subject, sender, note, due)

    @guard
    def list_followups(self, include_done: bool = False):
        return self.store.list_followups(include_done)

    @guard
    def complete_followup(self, fid: str):
        self.store.complete_followup(fid)
        return {"done": fid}

    @guard
    def delete_followup(self, fid: str):
        self.store.delete_followup(fid)
        return {"deleted": fid}

    # ------------------------------------------------------------ v1.1 退订
    @guard
    def get_unsubscribe_info(self, item_id: str, change_key: str):
        return self.svc.message_headers(item_id, change_key or None)

    @guard
    def unsubscribe(self, item_id: str, change_key: str, method: str = "auto"):
        data = self.svc.message_headers(item_id, change_key or None)
        result = mail_features.execute_unsubscribe(data["unsubscribe"], self.svc, method)
        self._notify("退订请求已发出", "success")
        return result

    # ------------------------------------------------------------ v1.1 分析统计
    @guard
    def get_sender_stats(self, folder_ref: str = "inbox", limit: int = 300,
                         unread_only: bool = False):
        return self.svc.sender_stats(folder_ref, limit, unread_only)

    @guard
    def get_activity_stats(self, days: int = 30):
        return self.store.event_stats(days)

    # ------------------------------------------------------------ v1.1 自动答复
    @guard
    def get_oof(self):
        return self.svc.get_oof()

    @guard
    def set_oof(self, state: str, internal: str, external: str,
                start: str = "", end: str = "", audience: str = "All"):
        return self.svc.set_oof(state, internal, external, start, end, audience)

    # ------------------------------------------------------------ v1.1 导出 / 垃圾邮件
    @guard
    def export_eml(self, item_id: str, change_key: str):
        return self.svc.export_eml(item_id, change_key or None)

    @guard
    def mark_junk(self, item_id: str, change_key: str):
        return self.svc.mark_junk(item_id, change_key or None, is_junk=True)

    # ------------------------------------------------------------ 工具
    @guard
    def pick_files(self):
        if self._window is None:
            raise RuntimeError("窗口未就绪")
        import webview
        result = self._window.create_file_dialog(webview.OPEN_DIALOG, allow_multiple=True)
        return list(result or [])

    @guard
    def pick_save_file(self, default_name: str = "工作簿.xlsx"):
        if self._window is None:
            raise RuntimeError("窗口未就绪")
        import webview
        result = self._window.create_file_dialog(
            webview.SAVE_DIALOG, save_filename=default_name or "工作簿.xlsx")
        if isinstance(result, (list, tuple)):
            return result[0] if result else ""
        return str(result or "")

    @guard
    def pick_folder(self):
        if self._window is None:
            raise RuntimeError("窗口未就绪")
        import webview
        result = self._window.create_file_dialog(webview.FOLDER_DIALOG)
        if result:
            return result[0] if isinstance(result, (list, tuple)) else str(result)
        return ""

    @guard
    def export_data(self, kind: str, content: str):
        cfg = cfgmod.load_config()
        directory = Path(cfg["workflow"]["export_dir"])
        directory.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        path = directory / f"{kind}_{stamp}.json"
        path.write_text(content, encoding="utf-8")
        return {"path": str(path)}

    @guard
    def import_rules(self, content: str):
        data = json.loads(content)
        items = data if isinstance(data, list) else data.get("rules", [])
        cfg = cfgmod.load_config()
        existing_ids = {r.get("id") for r in cfg.get("rules", [])}
        added = 0
        for rule in items:
            if not isinstance(rule, dict) or not rule.get("name"):
                continue
            if not rule.get("id") or rule.get("id") in existing_ids:
                rule["id"] = uuid.uuid4().hex[:12]
            rule.setdefault("enabled", True)
            rule.setdefault("priority", 100)
            cfg.setdefault("rules", []).append(rule)
            added += 1
        cfgmod.save_config(cfg)
        return {"imported": added}

    # ------------------------------------------------------------ 自动化脚本库
    @guard
    def script_list(self):
        import scripts as scriptlib
        return {"dir": str(scriptlib.ensure_dir()), "items": scriptlib.list_scripts()}

    @guard
    def script_read(self, name: str):
        import scripts as scriptlib
        return scriptlib.read_script(name)

    @guard
    def script_save(self, name: str, content: str):
        import scripts as scriptlib
        return scriptlib.save_script(name, content)

    @guard
    def script_delete(self, name: str):
        import scripts as scriptlib
        return scriptlib.delete_script(name)

    @guard
    def script_new(self, name: str):
        """新建脚本：按内置模板生成入门代码。"""
        import scripts as scriptlib
        path = scriptlib.ensure_dir() / scriptlib._safe_name(name)
        if path.exists():
            raise ValueError(f"脚本 {path.name} 已存在")
        template = '''# -*- coding: utf-8 -*-
"""<脚本说明：写在文件顶部的注释会显示在脚本列表>"""

def entry(ctx, mails):
    """ctx 提供邮件操作：forward/reply/mark_read/move_to_folder/save_attachments。
    mails 为本次命中的邮件列表，每项含 subject/sender_email/ts 等字段。"""
    for m in mails:
        ctx.log(m.get("subject", ""))
'''
        path.write_text(template, encoding="utf-8")
        return {"name": path.name, "created": True}

    @guard
    def script_test_run(self, name: str):
        """试运行脚本：用一封样例邮件，操作类调用只记录不执行。"""
        import scripts as scriptlib

        class _DryCtx:
            svc = self.svc

            def __getattr__(self, item):
                if item.startswith("_"):
                    raise AttributeError(item)
                def _noop(*args, **kwargs):
                    return f"[试运行] {item}({', '.join(str(a) for a in args)})"
                return _noop

            def log(self, message=""):
                print(f"[log] {message}")

        sample = {"id": "dry-run", "subject": "（样例邮件）月度报表",
                  "sender": "样例发件人", "sender_email": "sample@contoso.com",
                  "ts": datetime.now().isoformat(), "body": "这是一封用于试运行脚本的样例邮件。",
                  "folder": "inbox", "has_attachment": False, "is_read": False,
                  "importance": "Normal", "categories": []}
        return scriptlib.run_script(name, _DryCtx(), [sample], {})

    # ------------------------------------------------------------ 邮件 × 表格 工作流
    @guard
    def messages_to_sheet(self, folder_ref: str = "inbox", limit: int = 100,
                          sheet: str | None = None):
        """工作流 A：邮件 → 表格。把指定文件夹的邮件列表写入电子表格。"""
        limit = max(1, min(200, int(limit or 50)))
        result = self.get_messages(folder_ref, 1, limit)
        if not result.get("ok"):
            raise RuntimeError(result.get("error") or "读取邮件失败")
        items = (result.get("data") or {}).get("items") or []
        records = [{
            "主题": m.get("subject") or "",
            "发件人": m.get("sender_email") or m.get("sender") or "",
            "收件时间": m.get("ts") or "",
            "已读": "是" if m.get("is_read") else "否",
            "附件": "是" if m.get("has_attachment") else "否",
            "预览": (m.get("preview") or "")[:200],
            "邮件ID": m.get("id") or "",
        } for m in items]
        out = self.sheet_from_records(records, sheet)
        if not out.get("ok"):
            raise RuntimeError(out.get("error") or "写入表格失败")
        return {"rows": out["data"]["rows"], "cols": out["data"]["cols"],
                "folder": (result.get("data") or {}).get("folder") or folder_ref}

    @guard
    def sheet_mail_merge(self, sheet: str | None = None, to_col: str = "收件人",
                         subject_col: str = "主题", body_col: str = "正文",
                         limit: int = 20, confirm: bool = False):
        """工作流 B：表格 → 邮件。按列批量发信（须显式确认，单次上限 20）。"""
        if not confirm:
            raise ValueError("批量发信需要显式确认（confirm=true）")
        if not self.svc.connected:
            raise RuntimeError("尚未连接邮箱，无法批量发信")
        limit = max(1, min(20, int(limit or 20)))
        result = self.sheet_records(sheet, 1)
        if not result.get("ok"):
            raise RuntimeError(result.get("error") or "读取表格失败")
        sent, failed, details = 0, 0, []
        for row in (result.get("data") or [])[:limit]:
            addr = str(row.get(to_col) or "").strip()
            if not addr:
                continue
            payload = {
                "to": [x.strip() for x in addr.replace("；", ";").replace(",", ";").split(";") if x.strip()],
                "subject": str(row.get(subject_col) or ""),
                "body": str(row.get(body_col) or ""),
            }
            r = self.send_mail(payload)
            if r.get("ok"):
                sent += 1
            else:
                failed += 1
            details.append({"to": addr, "ok": bool(r.get("ok")), "error": r.get("error") or ""})
        return {"sent": sent, "failed": failed, "details": details}
