# -*- coding: utf-8 -*-
"""v1.2 网络层：Windows 集成认证凭据 + 代理配置（系统/手动/无）。

代理认证策略（与邮箱认证联动）：
- 邮箱用 Windows 登录（SSPI）→ 代理也用当前 Windows 凭据做 Negotiate 认证；
- 邮箱用用户名/密码（NTLM/Basic/Digest）→ 代理用同一组凭据（HTTPBasicAuth，
  多数企业代理兼容；如代理要求 NTLM 可后续扩展）。
所有设置通过环境变量作用于 requests（exchangelib 底层），trust_env 默认生效。
"""
from __future__ import annotations

import logging
import os
import urllib.request
from urllib.parse import quote, urlparse

from exchangelib.credentials import BaseCredentials

import config as cfgmod

log = logging.getLogger("ews_terminal.net")


class WindowsCredentials(BaseCredentials):
    """Windows 集成认证（SSPI/Negotiate）：不需要用户名密码，
    使用当前 Windows 登录会话的凭据。配合 Configuration(auth_type=SSPI)。"""

    def __init__(self):
        super().__init__()
        self.type = "windows"
        self.username = current_windows_user()
        self.password = ""

    def __repr__(self):
        return f"WindowsCredentials({self.username!r})"


def current_windows_user() -> str:
    domain = os.environ.get("USERDOMAIN", "")
    user = os.environ.get("USERNAME", "")
    return f"{domain}\\{user}" if domain and user else (user or "(unknown)")


def system_proxies() -> dict:
    """读取系统（WinINET/IE）代理配置。"""
    try:
        return {k: v for k, v in urllib.request.getproxies().items() if k in ("http", "https")}
    except Exception as exc:
        log.warning("读取系统代理失败：%s", exc)
        return {}


def _insert_proxy_auth(url: str, username: str, password: str) -> str:
    """把凭据嵌入代理 URL（http://user:pass@host:port）。"""
    if not username:
        return url
    parsed = urlparse(url if "://" in url else "http://" + url)
    host = parsed.hostname or ""
    if not host:
        return url
    port = f":{parsed.port}" if parsed.port else ""
    cred = quote(username, safe="\\")
    if password:
        cred += ":" + quote(password, safe="")
    scheme = parsed.scheme or "http"
    return f"{scheme}://{cred}@{host}{port}"


def apply_network(cfg: dict | None = None) -> dict:
    """按配置设置进程级代理环境变量。返回生效摘要（供 UI 展示）。"""
    cfg = cfg or cfgmod.load_config()
    pcfg = cfg.get("proxy", {})
    scfg = cfg.get("server", {})
    mode = pcfg.get("mode", "system")
    summary = {"mode": mode, "effective": "", "auth": "none"}

    # 先清空旧值
    for var in ("HTTP_PROXY", "HTTPS_PROXY", "ALL_PROXY", "NO_PROXY",
                "http_proxy", "https_proxy", "all_proxy", "no_proxy"):
        os.environ.pop(var, None)

    if mode == "none":
        os.environ["NO_PROXY"] = "*"
        summary["effective"] = "直连（不使用代理）"
        log.info("网络模式：直连（无代理）")
        return summary

    if mode == "system":
        proxies = system_proxies()
        if proxies:
            os.environ["HTTP_PROXY"] = proxies.get("http", "")
            os.environ["HTTPS_PROXY"] = proxies.get("https", proxies.get("http", ""))
            summary["effective"] = proxies.get("https") or proxies.get("http", "")
            summary["auth"] = "system"
            log.info("网络模式：系统代理 %s", summary["effective"])
        else:
            summary["effective"] = "系统未配置代理（直连）"
            log.info("网络模式：系统代理未配置，按直连处理")
        return summary

    # manual
    url = (pcfg.get("url") or "").strip()
    if not url:
        raise ValueError("手动代理模式需要填写代理地址（如 http://proxy.contoso.com:8080）")
    if "://" not in url:
        url = "http://" + url
    auth_kind = "none"
    if pcfg.get("auth_follow", True):
        auth_type = (scfg.get("auth_type") or "windows").lower()
        if auth_type == "windows":
            # SSPI 代理认证无法经 URL 传递；此处提示由 Windows 会话处理，
            # 若代理返回 407 且不支持 Negotiate，请改用用户名密码模式。
            auth_kind = "windows-session"
            log.info("代理认证跟随 Windows 登录（Negotiate 由会话处理；若代理不支持请改手动凭据）")
        elif auth_type in ("ntlm", "basic", "digest"):
            username = scfg.get("username") or scfg.get("email", "")
            password = cfgmod.get_password(scfg.get("email", ""))
            if username and password:
                url = _insert_proxy_auth(url, username, password)
                auth_kind = "credentials"
            else:
                log.warning("代理认证跟随邮箱凭据，但用户名/密码未配置，代理将不带认证")
    os.environ["HTTP_PROXY"] = url
    os.environ["HTTPS_PROXY"] = url
    if pcfg.get("bypass_local", True):
        os.environ["NO_PROXY"] = "localhost,127.0.0.1,::1,<local>"
    parsed = urlparse(url)
    summary["effective"] = f"{parsed.scheme}://{parsed.hostname}" + (f":{parsed.port}" if parsed.port else "")
    summary["auth"] = auth_kind
    log.info("网络模式：手动代理 %s（认证：%s）", summary["effective"], auth_kind)
    return summary


def probe_proxy() -> dict:
    """欢迎页展示用：当前系统代理 + 当前 Windows 用户。"""
    return {"system_proxies": system_proxies(), "windows_user": current_windows_user()}
