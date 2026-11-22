# -*- coding: utf-8 -*-
"""配置管理：默认值、深合并、读写 data/config.json，凭据优先存入系统凭据库。"""
from __future__ import annotations

import copy
import json
import logging
import threading
from pathlib import Path

log = logging.getLogger("ews_terminal.config")

APP_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = APP_DIR / "data"
LOG_DIR = APP_DIR / "logs"


def _resolve_web_dir() -> Path:
    """定位前端目录，兼容 mail_web / web 两种布局；优先取实际含 index.html 的目录。"""
    for candidate in (APP_DIR / "mail_web", APP_DIR / "web", APP_DIR.parent / "mail_web"):
        if (candidate / "index.html").is_file():
            return candidate
    return APP_DIR / "mail_web"  # 兜底：让启动自检给出明确报错，而非白屏


WEB_DIR = _resolve_web_dir()
CONFIG_PATH = DATA_DIR / "config.json"

KEYRING_SERVICE = "EWS_Outlook_Terminal"

DEFAULT_CONFIG: dict = {
    # v1.2 连接模式：ews = 直连 Exchange 服务器；outlook = 本地 Outlook Classic COM 桥接
    "connection": {
        "mode": "ews",
        "setup_done": False,         # 欢迎页完成标记
    },
    "server": {
        "email": "",
        "server": "",                # 例如 mail.contoso.com；留空则尝试自动发现
        "auth_type": "windows",      # windows(SSPI 集成认证) | ntlm | basic | digest | oauth_client_credentials
        "username": "",              # 传统认证：DOMAIN\\user 或 user@domain
        "password": "",              # 仅在系统凭据库不可用时回退明文存储（不推荐）
        "use_keyring": True,
        "version": "",               # 例如 Exchange2016；留空自动协商
        "access_type": "delegate",   # delegate | impersonation
        "verify_ssl": True,
        "max_retries": 3,
        "request_timeout": 60,
        # OAuth（Exchange Online / 混合现代认证）
        "tenant_id": "",
        "client_id": "",
        "client_secret": "",
        "oauth_scope": "https://outlook.office365.com/.default",
    },
    # v1.2 代理：优先系统默认；手动 HTTP 代理认证与邮箱认证方式联动
    "proxy": {
        "mode": "system",            # system | manual | none
        "url": "",                   # 手动代理，如 http://proxy.contoso.com:8080
        "bypass_local": True,        # 内网地址直连（绕过代理）
        "auth_follow": True,         # 代理认证跟随邮箱认证（windows→SSPI / 用户名密码→同凭据）
    },
    # v1.2 Outlook Classic 本地桥接
    "outlook": {
        "profile": "",               # 选定的 Outlook 配置文件（空=默认）
        "store_id": "",              # 选定的邮箱存储 EntryID
        "store_name": "",
    },
    "rules": [],
    "automation": {
        "enabled": False,
        "interval_seconds": 120,
        "folder": "inbox",
        "batch_size": 50,
        "unread_only": True,
        "mark_read_after": False,    # 处理后是否标记已读（规则动作亦可单独控制）
    },
    # v2.0 浏览器自动化（Chromium 内核：Edge/Chrome）
    "browser": {
        "headless": True,            # 无头运行（后台）；False = 显示浏览器窗口
        "channel": "msedge",         # msedge | chrome | chromium（Playwright channel）
        "timeout_seconds": 30,       # 单步操作超时
        "retries": 1,                # 失败重试次数（0=不重试）
        "upload_wait_seconds": 5,    # 上传完成后默认等待秒数（无 wait_selector 时）
        # 「浏览器网页上传」表单记忆（保存配置后下次自动带出）
        "last_url": "",
        "last_upload_selector": "",
        "last_confirm_selector": "",
        "last_wait_selector": "",
        "last_result_selector": "",
        "last_file_path": "",
    },
    "workflow": {
        "attachment_dir": str(DATA_DIR / "attachments"),
        "export_dir": str(DATA_DIR / "exports"),
        "body_table_dir": str(DATA_DIR / "body_tables"),  # 正文表格识别结果
        "table_format": "xlsx",             # xlsx（多表合并工作簿）| csv（每表单文件）
        "table_name_template": "{subject}_{date}",  # 可用 {subject}/{date}/{time}/{index}
        "webhook_timeout": 10,
        "allow_command_action": False,   # 危险动作总开关：规则中执行本地命令
        "command_timeout": 60,
        "script_output_dir": str(DATA_DIR / "outputs"),  # 自动化脚本产出目录（csv/xlsx 落盘）
    },
    "ui": {
        "theme": "dark",             # dark | light
        "accent": "indigo",          # indigo | cyan | violet | emerald | rose | amber
        "animations": True,
        "page_size": 25,
        "language": "zh-CN",
        "density": "comfortable",   # comfortable | compact —— 列表密度
        "font_size": 13,            # 基础字号（px）
        "default_view": "dashboard",  # 启动后默认视图
        "show_preview": True,       # 邮件列表是否显示正文预览
        # 左侧应用导航显示/隐藏；邮件与设置始终保留，避免无法恢复
        "nav_visibility": {
            "dashboard": True, "compose": True, "productivity": True,
            "analytics": True, "workflow": True,
            "sheet": True, "search": True, "browser": True, "logs": True,
        },
        # 文件夹树外观：{folder_id: {"pinned": bool, "color": "#RRGGBB"}}，仅用于视觉区分
        "folder_prefs": {},
    },
    "logging": {
        "debug": False,
        "console": True,
        "max_bytes": 5 * 1024 * 1024,
        "backup_count": 5,
        "memory_capacity": 3000,
    },
}

_lock = threading.RLock()


def ensure_dirs(cfg: dict | None = None) -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    cfg = cfg or load_config()
    for key in ("attachment_dir", "export_dir", "body_table_dir", "script_output_dir"):
        try:
            Path(cfg["workflow"][key]).mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            log.warning("创建目录失败 %s: %s", key, exc)


def _deep_merge(base: dict, override: dict) -> dict:
    out = copy.deepcopy(base)
    for key, value in (override or {}).items():
        if isinstance(value, dict) and isinstance(out.get(key), dict):
            out[key] = _deep_merge(out[key], value)
        else:
            out[key] = copy.deepcopy(value)
    return out


def load_config() -> dict:
    with _lock:
        if CONFIG_PATH.exists():
            try:
                raw = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
                return _deep_merge(DEFAULT_CONFIG, raw)
            except (OSError, ValueError) as exc:
                log.error("配置文件损坏，使用默认配置：%s", exc)
        return copy.deepcopy(DEFAULT_CONFIG)


def save_config(cfg: dict) -> None:
    with _lock:
        ensure_dirs(cfg)
        tmp = CONFIG_PATH.with_suffix(".json.tmp")
        tmp.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
        tmp.replace(CONFIG_PATH)


def update_config(patch: dict) -> dict:
    with _lock:
        cfg = _deep_merge(load_config(), patch)
        save_config(cfg)
        return cfg


# ---------------------------------------------------------------- 凭据管理
def _keyring():
    try:
        import keyring  # noqa: PLC0415

        return keyring
    except Exception as exc:  # pragma: no cover - 环境相关
        log.warning("系统凭据库不可用：%s", exc)
        return None


def store_password(email: str, password: str, use_keyring: bool = True) -> str:
    """保存密码。返回实际存储位置：keyring | config。"""
    if not password:
        return "none"
    if use_keyring:
        kr = _keyring()
        if kr is not None:
            try:
                kr.set_password(KEYRING_SERVICE, email or "default", password)
                return "keyring"
            except Exception as exc:
                log.warning("写入系统凭据库失败，回退到配置文件：%s", exc)
    cfg = load_config()
    cfg["server"]["password"] = password
    save_config(cfg)
    log.warning("密码以明文保存在配置文件中，建议启用系统凭据库。")
    return "config"


def get_password(email: str) -> str:
    cfg = load_config()
    if cfg["server"].get("use_keyring", True):
        kr = _keyring()
        if kr is not None:
            try:
                secret = kr.get_password(KEYRING_SERVICE, email or "default")
                if secret:
                    return secret
            except Exception as exc:
                log.warning("读取系统凭据库失败：%s", exc)
    return cfg["server"].get("password", "") or ""


def delete_password(email: str) -> None:
    kr = _keyring()
    if kr is not None:
        try:
            kr.delete_password(KEYRING_SERVICE, email or "default")
        except Exception:
            pass
    cfg = load_config()
    if cfg["server"].get("password"):
        cfg["server"]["password"] = ""
        save_config(cfg)
