# -*- coding: utf-8 -*-
"""EWS 服务层：连接管理、文件夹树、邮件读写、附件、搜索、批量操作。

针对 exchangelib 5.6.0 的真实接口实现：
- 认证：Credentials + auth_type(NTLM/basic/digest)；OAuth 用 OAuth2Credentials。
- 旗标：Flag 为整数型扩展属性（0 未标记 / 1 完成 / 2 已标记），需 register 到 Message。
- 删除：move_to_trash=移入已删除邮件；soft_delete=可恢复项；delete=永久删除。
- 批量：queryset 无 update，逐项 save/move/delete 实现。
"""
from __future__ import annotations

import logging
import re
import threading
from datetime import datetime
from pathlib import Path

from exchangelib import (
    Account, Build, Configuration, Credentials, DELEGATE, IMPERSONATION,
    EWSDateTime, FileAttachment, Folder, HTMLBody, Mailbox, Message, Q, Version,
)
from exchangelib.credentials import OAuth2Credentials
from exchangelib.errors import ErrorItemNotFound
from exchangelib.extended_properties import Flag
from exchangelib.protocol import BaseProtocol, FaultTolerance, NoVerifyHTTPAdapter
from exchangelib.settings import OofSettings
from exchangelib.transport import NTLM, BASIC, DIGEST, SSPI

import config as cfgmod
import net_setup
from workflow import safe_filename, unique_path

log = logging.getLogger("ews_terminal.ews")

# 注册旗标扩展属性（幂等）
try:
    Message.register("flag", Flag)
except ValueError:
    pass

FLAG_MAP = {"NotFlagged": 0, "Complete": 1, "Flagged": 2}
FLAG_REVERSE = {v: k for k, v in FLAG_MAP.items()}

LIST_FIELDS = (
    "item_id", "change_key", "subject", "sender", "to_recipients", "cc_recipients",
    "datetime_received", "is_read", "importance", "has_attachments", "size",
    "categories", "body", "flag",
)

# 版本名 -> (Build, api_version)
VERSION_MAP = {
    "Exchange2007": (Build(8, 0), "Exchange2007"),
    "Exchange2007_SP1": (Build(8, 1), "Exchange2007_SP1"),
    "Exchange2010": (Build(14, 0), "Exchange2010"),
    "Exchange2010_SP1": (Build(14, 1), "Exchange2010_SP1"),
    "Exchange2010_SP2": (Build(14, 2), "Exchange2010_SP2"),
    "Exchange2010_SP3": (Build(14, 3), "Exchange2010_SP2"),
    "Exchange2013": (Build(15, 0), "Exchange2013"),
    "Exchange2013_SP1": (Build(15, 0), "Exchange2013_SP1"),
    "Exchange2015": (Build(15, 0), "Exchange2015"),
    "Exchange2016": (Build(15, 1), "Exchange2016"),
    "Exchange2019": (Build(15, 2), "Exchange2016"),
}

AUTH_MAP = {"ntlm": NTLM, "basic": BASIC, "digest": DIGEST}

_TAG_RE = re.compile(r"<[^>]+>")
_SCRIPT_RE = re.compile(r"<\s*(script|style|iframe|object|embed|link|meta)[^>]*>.*?<\s*/\s*\1\s*>",
                        re.IGNORECASE | re.DOTALL)
_EVENT_RE = re.compile(r"\son\w+\s*=\s*(\"[^\"]*\"|'[^']*'|[^\s>]+)", re.IGNORECASE)
_JSURL_RE = re.compile(r"(href|src)\s*=\s*(\"javascript:[^\"]*\"|'javascript:[^']*')", re.IGNORECASE)


def sanitize_html(raw: str) -> str:
    if not raw:
        return ""
    out = _SCRIPT_RE.sub("", raw)
    out = re.sub(r"<\s*(script|iframe|object|embed|link|meta)[^>]*/?\s*>", "", out, flags=re.I)
    out = _EVENT_RE.sub("", out)
    out = _JSURL_RE.sub(r'\1="#"', out)
    return out


def strip_html(raw: str) -> str:
    return re.sub(r"\s+", " ", _TAG_RE.sub(" ", str(raw or ""))).strip()


def friendly_error(exc: Exception) -> str:
    name = type(exc).__name__
    text = str(exc)
    hints = {
        "UnauthorizedError": "认证失败：请检查用户名/密码或域前缀（DOMAIN\\user）。",
        "ErrorAccessDenied": "访问被拒绝：账号可能缺少 EWS 访问权限或应用权限不足。",
        "ErrorNonExistentMailbox": "邮箱不存在：请确认邮箱地址。",
        "AutoDiscoverFailed": "自动发现失败：请直接填写 EWS 服务器地址（如 mail.contoso.com）。",
        "TransportError": "网络/传输错误：请检查服务器地址、端口、代理与 TLS 证书。",
        "ErrorServerBusy": "服务器繁忙（节流）：已内置退避重试，请稍后再试。",
        "ErrorInvalidServerVersion": "服务器版本不匹配：请在设置中手动指定 Exchange 版本。",
        "CASError": "客户端访问服务器错误：请检查服务器地址与认证方式。",
        "ConnectionError": "连接错误：请先在设置中保存配置并点击“连接”。",
    }
    for key, hint in hints.items():
        if key in name:
            return f"{hint}（{name}: {text[:300]}）"
    return f"{name}: {text[:500]}"


class EwsService:
    def __init__(self):
        self.account: Account | None = None
        self._lock = threading.RLock()
        self._folders: dict = {}
        self.connected_email = ""
        self.connected_server = ""

    @property
    def connected(self) -> bool:
        return self.account is not None

    # ------------------------------------------------------------ 连接
    def _build_credentials(self, scfg: dict):
        auth = (scfg.get("auth_type") or "windows").lower()
        email = scfg.get("email", "")
        if auth == "windows":
            log.info("使用 Windows 集成认证（SSPI），当前登录用户：%s", net_setup.current_windows_user())
            return net_setup.WindowsCredentials(), SSPI
        if auth == "oauth_client_credentials":
            if not (scfg.get("tenant_id") and scfg.get("client_id") and scfg.get("client_secret")):
                raise ValueError("OAuth 客户端凭据流需要填写租户 ID、客户端 ID 与客户端密钥")
            return OAuth2Credentials(client_id=scfg["client_id"],
                                     client_secret=scfg["client_secret"],
                                     tenant_id=scfg["tenant_id"]), None
        password = cfgmod.get_password(email)
        username = scfg.get("username") or email
        if not password:
            raise ValueError("未设置密码：请在设置中填写并保存密码")
        if auth == "ntlm" and "\\" not in username and "@" not in username:
            log.warning("NTLM 认证建议使用 DOMAIN\\user 格式，当前用户名：%s", username)
        return Credentials(username, password), AUTH_MAP.get(auth, NTLM)

    def connect(self) -> dict:
        with self._lock:
            cfg = cfgmod.load_config()
            scfg = cfg["server"]
            email = (scfg.get("email") or "").strip()
            if not email:
                raise ValueError("请先在设置中填写邮箱地址")
            server = (scfg.get("server") or "").strip()
            credentials, auth_type = self._build_credentials(scfg)
            access = IMPERSONATION if scfg.get("access_type") == "impersonation" else DELEGATE
            retry = FaultTolerance(max_wait=60)
            proxy_summary = net_setup.apply_network(cfg)

            # TLS 证书校验开关（全局适配器）
            if not scfg.get("verify_ssl", True):
                BaseProtocol.HTTP_ADAPTER_CLS = NoVerifyHTTPAdapter
                log.warning("已关闭 TLS 证书校验（仅限内网自签证书场景）")
            else:
                import requests.adapters
                BaseProtocol.HTTP_ADAPTER_CLS = requests.adapters.HTTPAdapter

            version = None
            vname = (scfg.get("version") or "").strip()
            if vname and vname in VERSION_MAP:
                build, api = VERSION_MAP[vname]
                version = Version(build=build, api_version=api)
            elif vname:
                log.warning("未知 Exchange 版本 %s，改为自动协商", vname)

            if server:
                kwargs = dict(credentials=credentials, server=server, retry_policy=retry)
                if auth_type:
                    kwargs["auth_type"] = auth_type
                if version:
                    kwargs["version"] = version
                configuration = Configuration(**kwargs)
                account = Account(primary_smtp_address=email, config=configuration,
                                  autodiscover=False, access_type=access)
            else:
                log.info("未填写服务器地址，尝试 Autodiscover 自动发现…")
                account = Account(primary_smtp_address=email, credentials=credentials,
                                  autodiscover=True, access_type=access)

            total = account.inbox.total_count
            unread = account.inbox.unread_count
            self.account = account
            self.connected_email = email
            self.connected_server = server or "(autodiscover)"
            self._folders = {}
            log.info("EWS 连接成功：%s @ %s（收件箱 %s 封 / 未读 %s）",
                     email, self.connected_server, total, unread)
            return {"email": email, "server": self.connected_server,
                    "inbox_total": total, "inbox_unread": unread,
                    "version": str(account.version.api_version) if account.version else "",
                    "proxy": proxy_summary}

    def disconnect(self) -> None:
        with self._lock:
            if self.account is not None:
                try:
                    self.account.protocol.close()
                except Exception:
                    pass
            self.account = None
            self._folders = {}
            log.info("已断开 EWS 连接")

    def require(self) -> Account:
        if self.account is None:
            raise ConnectionError("尚未连接服务器：请先在设置中保存配置并点击“连接”")
        return self.account

    # ------------------------------------------------------------ 文件夹
    def folder_tree(self) -> list:
        account = self.require()

        def walk(folder, depth=0):
            node = {"id": folder.id, "name": folder.name,
                    "total": folder.total_count or 0, "unread": folder.unread_count or 0,
                    "children": []}
            self._folders[folder.id] = folder
            if depth < 5:
                try:
                    for child in folder.children:
                        node["children"].append(walk(child, depth + 1))
                except Exception as exc:
                    log.debug("枚举子文件夹失败 %s: %s", folder.name, exc)
            return node

        with self._lock:
            self._folders = {}
            return [walk(child) for child in account.root.children]

    def quick_folders(self) -> dict:
        account = self.require()
        out = {}
        for key in ("inbox", "sent", "drafts", "trash", "junk", "outbox"):
            try:
                folder = getattr(account, key)
                out[key] = {"id": folder.id, "name": folder.name,
                            "total": folder.total_count or 0, "unread": folder.unread_count or 0}
            except Exception as exc:
                log.debug("快捷文件夹 %s 不可用: %s", key, exc)
        return out

    def _find_by_name(self, name: str):
        account = self.require()
        stack = [(account.root, 0)]
        while stack:
            folder, depth = stack.pop()
            if folder.name == name:
                return folder
            if depth < 6:
                try:
                    stack.extend((c, depth + 1) for c in folder.children)
                except Exception:
                    pass
        return None

    def resolve_folder(self, ref: str) -> Folder:
        account = self.require()
        if not ref:
            raise ValueError("未指定文件夹")
        ref = str(ref).strip()
        dist = {"inbox": account.inbox, "sent": account.sent, "drafts": account.drafts,
                "trash": account.trash, "deleted": account.trash, "junk": account.junk,
                "outbox": account.outbox, "root": account.root}
        if ref.lower() in dist:
            return dist[ref.lower()]
        if ref in self._folders:
            return self._folders[ref]
        if "/" in ref:
            cur = account.root
            for part in [p for p in ref.split("/") if p]:
                nxt = None
                try:
                    for child in cur.children:
                        if child.name == part:
                            nxt = child
                            break
                except Exception as exc:
                    raise ValueError(f"无法枚举文件夹 {cur.name}: {exc}") from exc
                if nxt is None:
                    raise ValueError(f"文件夹不存在: {ref}")
                cur = nxt
            return cur
        found = self._find_by_name(ref)
        if found is None:
            self.folder_tree()
            found = self._folders.get(ref) or self._find_by_name(ref)
        if found is None:
            raise ValueError(f"文件夹不存在: {ref}")
        return found

    def create_folder(self, parent_ref: str, name: str) -> dict:
        with self._lock:
            parent = self.resolve_folder(parent_ref or "root")
            folder = Folder(parent=parent, name=name)
            folder.save()
            self._folders[folder.id] = folder
            log.info("已创建文件夹 %s（父级 %s）", name, parent.name)
            return {"id": folder.id, "name": folder.name}

    # ------------------------------------------------------------ 序列化
    @staticmethod
    def _mailbox(m) -> dict:
        return {"name": getattr(m, "name", "") or "", "email": getattr(m, "email_address", "") or ""}

    def serialize_message(self, item, with_body: bool = False) -> dict:
        sender = item.sender
        received = item.datetime_received or item.datetime_created
        body_raw = str(item.body) if item.body else ""
        is_html = isinstance(item.body, HTMLBody)
        plain = strip_html(body_raw) if is_html else body_raw
        flag_val = getattr(item, "flag", None)
        flag_int = getattr(flag_val, "value", flag_val)
        data = {
            "id": item.id, "change_key": item.changekey,
            "subject": item.subject or "(无主题)",
            "sender": sender.name if sender else "",
            "sender_email": sender.email_address if sender else "",
            "to": [self._mailbox(m) for m in (item.to_recipients or [])],
            "cc": [self._mailbox(m) for m in (item.cc_recipients or [])],
            "ts": received.isoformat() if received else "",
            "is_read": bool(item.is_read),
            "importance": item.importance or "Normal",
            "has_attachment": bool(item.has_attachments),
            "size": item.size or 0,
            "categories": list(item.categories or []),
            "flag": FLAG_REVERSE.get(flag_int, "") if flag_int else "",
            "folder": item.folder.name if item.folder else "",
            "folder_id": item.folder.id if item.folder else "",
            "preview": plain[:160],
            "body": plain[:20000],
        }
        if with_body:
            if is_html:
                data["body_html"] = sanitize_html(body_raw)[:400000]
            else:
                data["body_text"] = body_raw[:200000]
            data["attachments"] = [
                {"name": a.name, "size": getattr(a, "size", 0) or 0,
                 "is_inline": bool(getattr(a, "is_inline", False)),
                 "is_file": isinstance(a, FileAttachment)}
                for a in (item.attachments or [])
            ]
        return data

    # ------------------------------------------------------------ 读取
    def get_messages(self, folder_ref: str, page: int = 1, page_size: int = 25,
                     unread_only: bool = False, search: str = "") -> dict:
        with self._lock:
            folder = self.resolve_folder(folder_ref)
            qs = folder.all()
            if unread_only:
                qs = qs.filter(is_read=False)
            if search:
                qs = qs.filter(Q(subject__icontains=search) | Q(body__icontains=search))
            total = qs.count()
            page = max(1, int(page))
            page_size = max(1, min(50, int(page_size)))
            start = (page - 1) * page_size
            try:
                items = list(qs.only(*LIST_FIELDS).order_by("-datetime_received")[start:start + page_size])
            except Exception as exc:
                log.warning("字段裁剪查询失败，回退完整字段：%s", exc)
                items = list(qs.order_by("-datetime_received")[start:start + page_size])
            return {"items": [self.serialize_message(i) for i in items],
                    "total": total, "page": page, "page_size": page_size,
                    "folder": folder.name, "folder_id": folder.id}

    def _fetch(self, item_id: str, change_key: str | None = None):
        account = self.require()
        try:
            return next(account.fetch([(item_id, change_key)]))
        except StopIteration:
            raise ErrorItemNotFound(f"邮件不存在: {item_id}")

    def get_message(self, item_id: str, change_key: str | None = None) -> dict:
        with self._lock:
            return self.serialize_message(self._fetch(item_id, change_key), with_body=True)

    def search(self, query: str, folder_ref: str = "inbox", limit: int = 50) -> list:
        with self._lock:
            folder = self.resolve_folder(folder_ref)
            qs = folder.filter(Q(subject__icontains=query) | Q(body__icontains=query))
            items = list(qs.only(*LIST_FIELDS).order_by("-datetime_received")[:limit])
            return [self.serialize_message(i) for i in items]

    def advanced_search(self, criteria: dict) -> list:
        """智能查找：文件夹 + 标题关键字 + 收件/发件日期范围，最多 50 封。

        v2.1：criteria["include_subfolders"] 为真时递归搜索该文件夹及其全部子文件夹
        （广度优先合并结果，仍受 50 封上限约束）。
        """
        def bound(text, end=False):
            if not text:
                return None
            raw = str(text).strip()
            dt = datetime.fromisoformat(raw[:10] if len(raw) <= 10 else raw)
            if len(raw) <= 10 and end:
                dt = dt.replace(hour=23, minute=59, second=59)
            return dt

        with self._lock:
            account = self.require()
            base = self.resolve_folder(criteria.get("folder") or "inbox")
            folders = [base]
            if criteria.get("include_subfolders"):
                folders = self._collect_folder_tree(base)
            subject = str(criteria.get("subject") or "").strip()
            date_field = "datetime_sent" if criteria.get("date_field") == "sent" else "datetime_received"
            start = bound(criteria.get("date_from"), False)
            end = bound(criteria.get("date_to"), True)
            limit = max(1, min(50, int(criteria.get("limit") or 50)))
            found: list = []
            for folder in folders:
                try:
                    qs = folder.all()
                    if subject:
                        qs = qs.filter(Q(subject__icontains=subject))
                    if criteria.get("unread_only"):
                        qs = qs.filter(Q(is_read=False))
                    if start:
                        qs = qs.filter(Q(**{f"{date_field}__gte": EWSDateTime.from_datetime(
                            start.replace(tzinfo=account.timezone))}))
                    if end:
                        qs = qs.filter(Q(**{f"{date_field}__lte": EWSDateTime.from_datetime(
                            end.replace(tzinfo=account.timezone))}))
                    items = list(qs.only(*LIST_FIELDS).order_by("-datetime_received")[:limit])
                    found.extend(self.serialize_message(i) for i in items)
                except Exception as exc:
                    log.warning("子文件夹「%s」搜索失败（跳过）：%s", folder.name, exc)
                if len(found) >= limit:
                    break
            # 合并去重后按时间倒序取前 limit 封
            seen_ids: set = set()
            unique = []
            for msg in sorted(found, key=lambda m: str(m.get("ts") or ""), reverse=True):
                if msg.get("id") in seen_ids:
                    continue
                seen_ids.add(msg.get("id"))
                unique.append(msg)
                if len(unique) >= limit:
                    break
            return unique

    def _collect_folder_tree(self, folder, max_depth: int = 5) -> list:
        """收集文件夹及其子文件夹（含自身），广度优先，失败时只保留自身。"""
        out = [folder]
        queue = [(folder, 1)]
        while queue:
            cur, depth = queue.pop(0)
            if depth >= max_depth:
                continue
            try:
                for child in cur.children:
                    out.append(child)
                    queue.append((child, depth + 1))
            except Exception as exc:
                log.debug("枚举子文件夹失败 %s：%s", getattr(cur, "name", "?"), exc)
        return out

    # ------------------------------------------------------------ 写操作
    def send_mail(self, to: list, subject: str, body: str, cc: list | None = None,
                  bcc: list | None = None, html: bool = False,
                  attachments: list | None = None, importance: str = "Normal") -> dict:
        with self._lock:
            account = self.require()
            if not to:
                raise ValueError("收件人不能为空")
            msg = Message(
                account=account, subject=subject or "(无主题)",
                body=HTMLBody(body) if html else (body or ""),
                to_recipients=[Mailbox(email_address=a) for a in to],
                cc_recipients=[Mailbox(email_address=a) for a in (cc or [])],
                bcc_recipients=[Mailbox(email_address=a) for a in (bcc or [])],
                importance=importance or "Normal",
            )
            for path in attachments or []:
                p = Path(path)
                if not p.is_file():
                    raise ValueError(f"附件不存在: {path}")
                msg.attach(FileAttachment(name=p.name, content=p.read_bytes()))
            msg.send()
            log.info("邮件已发送：%s → %s", subject, ", ".join(to))
            return {"sent": True, "to": to, "subject": subject}

    def reply_mail(self, item_id: str, change_key: str, body: str,
                   html: bool = False, reply_all: bool = False) -> dict:
        with self._lock:
            item = self._fetch(item_id, change_key)
            subject = item.subject or ""
            if not subject.lower().startswith("re:"):
                subject = f"RE: {subject}"
            payload = HTMLBody(body) if html else (body or " ")
            if reply_all:
                item.reply_all(subject=subject, body=payload)
            else:
                item.reply(subject=subject, body=payload)
            log.info("已回复邮件 %s（全部答复=%s）", item_id, reply_all)
            return {"replied": True}

    def forward_mail(self, item_id: str, change_key: str, to: list, body: str = "") -> dict:
        with self._lock:
            item = self._fetch(item_id, change_key)
            if not to:
                raise ValueError("转发收件人不能为空")
            item.forward(subject=f"FW: {item.subject or ''}", body=body or " ",
                         to_recipients=[Mailbox(email_address=a) for a in to])
            log.info("已转发邮件 %s → %s", item_id, ", ".join(to))
            return {"forwarded": True}

    def _update_item(self, item_id, change_key, **fields):
        with self._lock:
            item = self._fetch(item_id, change_key)
            for key, value in fields.items():
                setattr(item, key, value)
            item.save(update_fields=list(fields.keys()))
            return self.serialize_message(item)

    def mark_read(self, item_id, change_key, value=True):
        return self._update_item(item_id, change_key, is_read=bool(value))

    def set_flag(self, item_id, change_key, status="Flagged"):
        return self._update_item(item_id, change_key, flag=Flag(value=FLAG_MAP.get(status, 2)))

    def set_categories(self, item_id, change_key, categories):
        return self._update_item(item_id, change_key, categories=list(categories))

    def move_message(self, item_id, change_key, folder_ref):
        with self._lock:
            item = self._fetch(item_id, change_key)
            item.move(self.resolve_folder(folder_ref))
            return {"id": item.id, "change_key": item.changekey}

    def copy_message(self, item_id, change_key, folder_ref):
        with self._lock:
            item = self._fetch(item_id, change_key)
            res = item.copy(self.resolve_folder(folder_ref))
            if isinstance(res, tuple) and len(res) == 2:
                return {"id": res[0], "change_key": res[1]}
            return {"copied": True}

    def delete_message(self, item_id, change_key, hard=False):
        with self._lock:
            item = self._fetch(item_id, change_key)
            if hard:
                item.soft_delete()   # 进入可恢复项
            else:
                item.move_to_trash()  # 进入已删除邮件
            return {"deleted": True}

    def bulk_action(self, folder_ref: str, ids: list, action: str, **kw) -> dict:
        """逐项批量操作（exchangelib 5.6 queryset 无 update）。"""
        with self._lock:
            self.require()
            affected = 0
            errors = []
            for mid in ids:
                try:
                    item = self._fetch(mid)
                    if action in ("read", "unread"):
                        item.is_read = (action == "read")
                        item.save(update_fields=["is_read"])
                    elif action == "flag":
                        item.flag = Flag(value=FLAG_MAP.get(kw.get("status", "Flagged"), 2))
                        item.save(update_fields=["flag"])
                    elif action == "categorize":
                        item.categories = list(kw.get("categories", []))
                        item.save(update_fields=["categories"])
                    elif action == "move":
                        item.move(self.resolve_folder(kw["folder"]))
                    elif action == "delete":
                        item.move_to_trash()
                    else:
                        raise ValueError(f"未知批量动作: {action}")
                    affected += 1
                except Exception as exc:
                    errors.append(str(exc))
            log.info("批量操作 %s 完成，影响 %s 封，失败 %s", action, affected, len(errors))
            return {"affected": affected, "errors": errors[:10]}

    # ------------------------------------------------------------ 附件
    def save_attachments(self, item_id: str, change_key: str, dest: str | None = None) -> dict:
        with self._lock:
            item = self._fetch(item_id, change_key)
            cfg = cfgmod.load_config()
            directory = Path(dest) if dest else Path(cfg["workflow"]["attachment_dir"])
            saved = []
            for att in item.attachments:
                if not isinstance(att, FileAttachment):
                    continue
                path = unique_path(directory, safe_filename(att.name))
                path.write_bytes(att.content)
                saved.append(str(path))
            log.info("附件保存完成：%s 个 → %s", len(saved), directory)
            return {"saved": saved, "dir": str(directory)}

    # ------------------------------------------------------------ 统计
    def stats(self) -> dict:
        with self._lock:
            account = self.require()
            tz = account.default_timezone
            today = EWSDateTime.now(tz=tz).replace(hour=0, minute=0, second=0, microsecond=0)
            inbox = account.inbox
            received_today = inbox.filter(datetime_received__gte=today).count()
            try:
                sent_today = account.sent.filter(datetime_sent__gte=today).count()
            except Exception:
                sent_today = 0
            try:
                unread_attach = inbox.filter(is_read=False, has_attachments=True).count()
            except Exception:
                unread_attach = 0
            return {
                "inbox_total": inbox.total_count or 0,
                "inbox_unread": inbox.unread_count or 0,
                "received_today": received_today,
                "sent_today": sent_today,
                "unread_with_attachment": unread_attach,
                "email": self.connected_email,
                "server": self.connected_server,
                "time": datetime.now().isoformat(timespec="seconds"),
            }

    # ------------------------------------------------------------ v1.1 自动答复（OOF）
    def get_oof(self) -> dict:
        with self._lock:
            account = self.require()
            s = account.oof_settings
            return {
                "state": s.state, "external_audience": s.external_audience,
                "start": s.start.isoformat() if s.start else "",
                "end": s.end.isoformat() if s.end else "",
                "internal_reply": str(s.internal_reply or ""),
                "external_reply": str(s.external_reply or ""),
            }

    def set_oof(self, state: str, internal: str, external: str,
                start: str = "", end: str = "", audience: str = "All") -> dict:
        with self._lock:
            account = self.require()
            if state not in ("Enabled", "Scheduled", "Disabled"):
                raise ValueError("自动答复状态无效")
            kwargs = dict(state=state, external_audience=audience or "All")
            if state != "Disabled":
                kwargs["internal_reply"] = internal or " "
                kwargs["external_reply"] = external or internal or " "
            if state == "Scheduled":
                if not start or not end:
                    raise ValueError("定时自动答复需要开始与结束时间")
                tz = account.default_timezone
                start_dt = datetime.fromisoformat(start)
                end_dt = datetime.fromisoformat(end)
                if start_dt.tzinfo is None:
                    start_dt = start_dt.replace(tzinfo=tz)
                if end_dt.tzinfo is None:
                    end_dt = end_dt.replace(tzinfo=tz)
                kwargs["start"] = EWSDateTime.from_datetime(start_dt)
                kwargs["end"] = EWSDateTime.from_datetime(end_dt)
            account.oof_settings = OofSettings(**kwargs)
            log.info("自动答复已设置：%s", state)
            return {"state": state}

    # ------------------------------------------------------------ v1.1 邮件头 / 退订
    def message_headers(self, item_id: str, change_key: str | None = None) -> dict:
        from mail_features import parse_unsubscribe
        with self._lock:
            account = self.require()
            item = next(account.fetch([(item_id, change_key)], only_fields=["headers"]))
            headers = [{"name": h.name, "value": str(h.value or "")} for h in (item.headers or [])]
            return {"headers": headers, "unsubscribe": parse_unsubscribe(headers)}

    # ------------------------------------------------------------ v1.1 EML 导出
    def export_eml(self, item_id: str, change_key: str | None = None,
                   dest: str | None = None) -> dict:
        with self._lock:
            account = self.require()
            item = next(account.fetch([(item_id, change_key)],
                                      only_fields=["mime_content", "subject"]))
            raw = item.mime_content
            if not raw:
                raise ValueError("服务器未返回邮件 MIME 原文，无法导出 EML")
            cfg = cfgmod.load_config()
            directory = Path(dest) if dest else Path(cfg["workflow"]["export_dir"])
            path = unique_path(directory, safe_filename((item.subject or "message")[:80]) + ".eml")
            path.write_bytes(bytes(raw))
            log.info("EML 已导出：%s", path)
            return {"path": str(path)}

    # ------------------------------------------------------------ v1.1 发件人统计
    def sender_stats(self, folder_ref: str = "inbox", limit: int = 300,
                     unread_only: bool = False) -> dict:
        with self._lock:
            folder = self.resolve_folder(folder_ref)
            qs = folder.all()
            if unread_only:
                qs = qs.filter(is_read=False)
            items = list(qs.only("sender", "datetime_received", "is_read", "has_attachments")
                         .order_by("-datetime_received")[:max(1, min(1000, int(limit)))])
            agg: dict = {}
            for it in items:
                s = it.sender
                key = (s.email_address if s else "") or "(未知)"
                a = agg.setdefault(key, {"email": key, "name": s.name if s else "",
                                         "count": 0, "unread": 0, "attachments": 0, "last": ""})
                a["count"] += 1
                if not it.is_read:
                    a["unread"] += 1
                if it.has_attachments:
                    a["attachments"] += 1
                ts = it.datetime_received.isoformat() if it.datetime_received else ""
                if ts > a["last"]:
                    a["last"] = ts
            senders = sorted(agg.values(), key=lambda x: -x["count"])
            return {"senders": senders, "sampled": len(items), "folder": folder.name}

    # ------------------------------------------------------------ v1.1 垃圾邮件
    def mark_junk(self, item_id: str, change_key: str | None = None,
                  is_junk: bool = True) -> dict:
        with self._lock:
            item = self._fetch(item_id, change_key)
            item.mark_as_junk(is_junk=is_junk, move_item=True)
            log.info("已标记垃圾邮件：%s", item_id)
            return {"junk": is_junk}
