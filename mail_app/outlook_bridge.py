# -*- coding: utf-8 -*-
"""v1.2 Outlook Classic 本地桥接（COM / MAPI）。

- 通过 GetActiveObject 附着到已打开的 Outlook 会话（不自动启动 Outlook）。
- 所有 COM 调用集中在单个 STA 工作线程，避免跨单元访问问题。
- 对外暴露与 EwsService 同构的接口，API 层按模式路由。
- 能力差异：无 OOF 设置、无服务器端搜索语法（用 Outlook 过滤）、
  导出为 .msg（Outlook 不支持直接导出 EML）、垃圾邮件=移入垃圾文件夹。
"""
from __future__ import annotations

import logging
import queue
import threading
from datetime import datetime
from pathlib import Path

import config as cfgmod
from workflow import safe_filename, unique_path

log = logging.getLogger("ews_terminal.outlook")

# Outlook OlDefaultFolders
OL_INBOX, OL_OUTBOX, OL_DELETED, OL_SENT, OL_JUNK, OL_DRAFTS = 6, 4, 3, 5, 23, 16
OL_MAIL_ITEM = 0
PR_TRANSPORT_HEADERS = "http://schemas.microsoft.com/mapi/proptag/0x007D001F"
FLAG_MAP = {"NotFlagged": 0, "Complete": 1, "Flagged": 2}
FLAG_REVERSE = {v: k for k, v in FLAG_MAP.items()}
IMPORTANCE_MAP = {0: "Low", 1: "Normal", 2: "High"}
IMPORTANCE_REVERSE = {"Low": 0, "Normal": 1, "High": 2}


def _date_bound(text, end=False):
    """把 YYYY-MM-DD / ISO 时间转为用于 DASL 过滤的 datetime。"""
    if not text:
        return None
    raw = str(text).strip()
    dt = datetime.fromisoformat(raw[:10] if len(raw) <= 10 else raw)
    if len(raw) <= 10 and end:
        dt = dt.replace(hour=23, minute=59, second=59)
    return dt


class ComWorker:
    """单线程 COM 单元：所有 Outlook 调用在此线程执行。"""

    def __init__(self):
        self._q: queue.Queue = queue.Queue()
        self._thread = None
        self._ready = threading.Event()
        self._init_error = ""

    def ensure_started(self):
        if self._thread and self._thread.is_alive():
            return
        self._ready.clear()
        self._thread = threading.Thread(target=self._loop, name="outlook-com", daemon=True)
        self._thread.start()
        if not self._ready.wait(15):
            raise RuntimeError("COM 工作线程启动超时")
        if self._init_error:
            raise RuntimeError(self._init_error)

    def _loop(self):
        import pythoncom
        try:
            pythoncom.CoInitialize()
        except Exception as exc:
            self._init_error = str(exc)
            self._ready.set()
            return
        self._ready.set()
        while True:
            task = self._q.get()
            if task is None:
                break
            fn, box, done = task
            try:
                box["result"] = fn()
            except Exception as exc:
                box["error"] = exc
            finally:
                done.set()
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass

    def call(self, fn, timeout: float = 90):
        self.ensure_started()
        box: dict = {}
        done = threading.Event()
        self._q.put((fn, box, done))
        if not done.wait(timeout):
            raise TimeoutError("Outlook COM 调用超时（Outlook 可能弹出了对话框，请检查 Outlook 窗口）")
        if "error" in box:
            raise box["error"]
        return box.get("result")


def _friendly_com_error(exc: Exception) -> str:
    text = str(exc)
    if "Invalid class string" in text or "0x800401f3" in text.lower():
        return "未检测到 Outlook Classic（COM 类未注册）。请确认安装的是经典版 Outlook，而非新版 Outlook（new Outlook 不支持 COM）。"
    if "0x800401e3" in text.lower() or "operation unavailable" in text.lower():
        return "Outlook 尚未运行：请先打开 Outlook Classic 并登录邮箱，再回到本程序探测会话。"
    if "0x80080005" in text.lower():
        return "无法连接 Outlook 进程：请确认 Outlook 已完全启动（非挂起/弹窗状态）。"
    return f"Outlook COM 错误：{text[:400]}"


class OutlookBridge:
    """与 EwsService 同构的本地桥接服务。"""

    def __init__(self):
        self._worker = ComWorker()
        self._app = None
        self._ns = None
        self._store = None
        self._folders: dict = {}
        self.connected_email = ""
        self.connected_server = "Outlook Classic (COM 本地桥接)"
        self._lock = threading.RLock()

    @property
    def connected(self) -> bool:
        return self._store is not None

    def require(self):
        if self._store is None:
            raise ConnectionError("尚未连接 Outlook：请在欢迎页/设置中探测并选择邮箱")
        return self._ns

    # ------------------------------------------------------------ 会话探测
    def detect_stores(self) -> dict:
        """附着已打开的 Outlook，枚举邮箱存储供用户选择。"""
        def _impl():
            import win32com.client
            try:
                app = win32com.client.GetActiveObject("Outlook.Application")
            except Exception as exc:
                raise ConnectionError(_friendly_com_error(exc)) from exc
            ns = app.GetNamespace("MAPI")
            stores = []
            default_name = ""
            try:
                default_name = ns.DefaultStore.DisplayName
            except Exception:
                pass
            # 账户 → SMTP 映射
            acct_by_store = {}
            try:
                for i in range(1, ns.Accounts.Count + 1):
                    acc = ns.Accounts.Item(i)
                    try:
                        delivery = acc.DeliveryStore.DisplayName
                        acct_by_store[delivery] = acc.SmtpAddress
                    except Exception:
                        pass
            except Exception:
                pass
            for i in range(1, ns.Stores.Count + 1):
                st = ns.Stores.Item(i)
                try:
                    name = st.DisplayName
                    # GetStoreFromID 需要存储级 StoreID，而非根文件夹 EntryID
                    try:
                        sid = st.StoreID
                    except Exception:
                        sid = st.GetRootFolder().EntryID
                    stores.append({
                        "store_id": sid, "name": name,
                        "email": acct_by_store.get(name, ""),
                        "is_default": name == default_name,
                        "is_open": bool(getattr(st, "IsOpen", True)),
                    })
                except Exception as exc:
                    log.debug("枚举存储失败：%s", exc)
            self._app, self._ns = app, ns
            return {"stores": stores, "outlook_running": True}
        try:
            return self._worker.call(_impl)
        except ConnectionError:
            raise
        except Exception as exc:
            raise ConnectionError(_friendly_com_error(exc)) from exc

    # ------------------------------------------------------------ 连接
    def connect(self, store_id: str = "", profile: str = "") -> dict:
        cfg = cfgmod.load_config()
        store_id = store_id or cfg["outlook"].get("store_id", "")
        profile = profile or cfg["outlook"].get("profile", "")

        def _impl():
            import win32com.client
            if self._app is None:
                try:
                    self._app = win32com.client.GetActiveObject("Outlook.Application")
                except Exception as exc:
                    raise ConnectionError(_friendly_com_error(exc)) from exc
            ns = self._app.GetNamespace("MAPI")
            if profile:
                try:
                    ns.Logon(profile, "", False, False)
                except Exception as exc:
                    log.warning("登录 Outlook 配置文件 %s 失败（使用当前会话）：%s", profile, exc)
            self._ns = ns
            self._store = None
            if store_id:
                try:
                    self._store = ns.GetStoreFromID(store_id)
                except Exception as exc:
                    log.warning("按 StoreID 取存储失败，尝试按名称回退：%s", exc)
            if self._store is None:
                wanted = cfg["outlook"].get("store_name", "")
                if wanted:
                    for i in range(1, ns.Stores.Count + 1):
                        st = ns.Stores.Item(i)
                        try:
                            if st.DisplayName == wanted:
                                self._store = st
                                break
                        except Exception:
                            pass
            if self._store is None:
                if store_id:
                    raise ValueError("找不到指定邮箱存储（可能 Outlook 已重启），请重新探测并选择邮箱")
                self._store = ns.DefaultStore
            name = self._store.DisplayName
            try:
                real_sid = self._store.StoreID
            except Exception:
                real_sid = self._store.GetRootFolder().EntryID
            email = ""
            try:
                for i in range(1, ns.Accounts.Count + 1):
                    acc = ns.Accounts.Item(i)
                    try:
                        if acc.DeliveryStore.DisplayName == name:
                            email = acc.SmtpAddress
                            break
                    except Exception:
                        pass
            except Exception:
                pass
            self.connected_email = email or name
            self._folders = {}
            inbox = self._store.GetDefaultFolder(OL_INBOX)
            return {"email": self.connected_email, "server": self.connected_server,
                    "store_name": name, "store_id": real_sid,
                    "inbox_total": inbox.Items.Count, "inbox_unread": inbox.UnReadItemCount,
                    "version": "Outlook COM"}
        try:
            result = self._worker.call(_impl)
        except (ConnectionError, ValueError):
            raise
        except Exception as exc:
            raise ConnectionError(_friendly_com_error(exc)) from exc
        cfgmod.update_config({"outlook": {"store_id": result["store_id"],
                                          "store_name": result["store_name"], "profile": profile}})
        log.info("Outlook 桥接已连接：%s（%s）", result["email"], result["store_name"])
        return result

    def disconnect(self):
        with self._lock:
            self._store = None
            self._folders = {}
            log.info("Outlook 桥接已断开")

    # ------------------------------------------------------------ 文件夹
    def _folder_node(self, folder, depth=0):
        node = {"id": folder.EntryID, "name": folder.Name,
                "total": folder.Items.Count, "unread": folder.UnReadItemCount,
                "children": []}
        self._folders[folder.EntryID] = folder
        if depth < 5:
            try:
                for i in range(1, folder.Folders.Count + 1):
                    node["children"].append(self._folder_node(folder.Folders.Item(i), depth + 1))
            except Exception as exc:
                log.debug("枚举子文件夹失败 %s: %s", folder.Name, exc)
        return node

    def folder_tree(self) -> list:
        self.require()
        def _impl():
            self._folders = {}
            root = self._store.GetRootFolder()
            return [self._folder_node(root.Folders.Item(i))
                    for i in range(1, root.Folders.Count + 1)]
        return self._worker.call(_impl)

    def quick_folders(self) -> dict:
        self.require()
        def _impl():
            out = {}
            for key, ol in (("inbox", OL_INBOX), ("sent", OL_SENT), ("drafts", OL_DRAFTS),
                            ("trash", OL_DELETED), ("junk", OL_JUNK), ("outbox", OL_OUTBOX)):
                try:
                    f = self._store.GetDefaultFolder(ol)
                    out[key] = {"id": f.EntryID, "name": f.Name,
                                "total": f.Items.Count, "unread": f.UnReadItemCount}
                except Exception as exc:
                    log.debug("快捷文件夹 %s 不可用: %s", key, exc)
            return out
        return self._worker.call(_impl)

    def resolve_folder(self, ref: str):
        self.require()
        if not ref:
            raise ValueError("未指定文件夹")
        ref = str(ref).strip()
        dist = {"inbox": OL_INBOX, "sent": OL_SENT, "drafts": OL_DRAFTS,
                "trash": OL_DELETED, "deleted": OL_DELETED, "junk": OL_JUNK, "outbox": OL_OUTBOX}
        if ref.lower() in dist:
            return self._store.GetDefaultFolder(dist[ref.lower()])
        if ref in self._folders:
            return self._folders[ref]
        try:
            return self._ns.GetFolderFromID(ref)
        except Exception:
            pass
        # 按名称/路径查找
        root = self._store.GetRootFolder()
        if "/" in ref:
            cur = root
            for part in [p for p in ref.split("/") if p]:
                nxt = None
                for i in range(1, cur.Folders.Count + 1):
                    if cur.Folders.Item(i).Name == part:
                        nxt = cur.Folders.Item(i)
                        break
                if nxt is None:
                    raise ValueError(f"文件夹不存在: {ref}")
                cur = nxt
            return cur
        stack = [root]
        while stack:
            cur = stack.pop()
            if cur.Name == ref:
                return cur
            try:
                for i in range(1, cur.Folders.Count + 1):
                    stack.append(cur.Folders.Item(i))
            except Exception:
                pass
        raise ValueError(f"文件夹不存在: {ref}")

    def create_folder(self, parent_ref: str, name: str) -> dict:
        self.require()
        def _impl():
            parent = self.resolve_folder(parent_ref) if parent_ref and parent_ref != "root" \
                else self._store.GetRootFolder()
            folder = parent.Folders.Add(name)
            self._folders[folder.EntryID] = folder
            return {"id": folder.EntryID, "name": folder.Name}
        return self._worker.call(_impl)

    # ------------------------------------------------------------ 序列化
    @staticmethod
    def _serialize(item, with_body=False) -> dict:
        received = getattr(item, "ReceivedTime", None)
        try:
            ts = received.isoformat() if received else ""
        except Exception:
            ts = str(received or "")
        cats = [c.strip() for c in str(getattr(item, "Categories", "") or "").split(",") if c.strip()]
        body = str(getattr(item, "Body", "") or "")
        data = {
            "id": item.EntryID, "change_key": "",
            "subject": item.Subject or "(无主题)",
            "sender": getattr(item, "SenderName", "") or "",
            "sender_email": getattr(item, "SenderEmailAddress", "") or "",
            "to": [{"name": "", "email": str(getattr(item, "To", "") or "")}],
            "cc": [{"name": "", "email": str(getattr(item, "CC", "") or "")}],
            "ts": ts,
            "is_read": not bool(getattr(item, "UnRead", False)),
            "importance": IMPORTANCE_MAP.get(getattr(item, "Importance", 1), "Normal"),
            "has_attachment": (getattr(item, "Attachments", None) and item.Attachments.Count > 0),
            "size": getattr(item, "Size", 0) or 0,
            "categories": cats,
            "flag": FLAG_REVERSE.get(getattr(item, "FlagStatus", 0), ""),
            "folder": item.Parent.Name if getattr(item, "Parent", None) else "",
            "folder_id": item.Parent.EntryID if getattr(item, "Parent", None) else "",
            "preview": body[:160].replace("\r", " ").replace("\n", " "),
            "body": body[:20000],
        }
        if with_body:
            html = ""
            try:
                html = str(item.HTMLBody or "")
            except Exception:
                pass
            if html:
                from ews_service import sanitize_html
                data["body_html"] = sanitize_html(html)[:400000]
            else:
                data["body_text"] = body[:200000]
            atts = []
            try:
                for i in range(1, item.Attachments.Count + 1):
                    a = item.Attachments.Item(i)
                    atts.append({"name": a.FileName, "size": getattr(a, "Size", 0) or 0,
                                 "is_inline": False, "is_file": True})
            except Exception:
                pass
            data["attachments"] = atts
        return data

    def _get_item(self, item_id: str):
        self.require()
        try:
            return self._ns.GetItemFromID(item_id)
        except Exception as exc:
            raise ValueError(f"邮件不存在或 Outlook 会话已变化：{exc}") from exc

    # ------------------------------------------------------------ 读取
    def get_messages(self, folder_ref="inbox", page=1, page_size=25,
                     unread_only=False, search="") -> dict:
        self.require()
        def _impl():
            folder = self.resolve_folder(folder_ref)
            try:
                items = folder.Items.Restrict("[MessageClass] = 'IPM.Note'")
            except Exception:
                items = folder.Items
            try:
                items.Sort("[ReceivedTime]", True)
            except Exception:
                pass
            client_search = ""
            if search:
                q = search.replace("'", "''")
                jet = f"@SQL=\"urn:schemas:httpmail:subject\" LIKE '%{q}%'"
                filtered = None
                try:
                    filtered = items.Restrict(jet)
                    _ = filtered.Count
                except Exception:
                    filtered = None
                if filtered is None:
                    dasl = f"\"urn:schemas:httpmail:subject\" LIKE '%{q}%'"
                    try:
                        filtered = items.Restrict(dasl)
                        _ = filtered.Count
                    except Exception as exc:
                        log.warning("Outlook 服务端过滤不可用，改为客户端筛选：%s", exc)
                        client_search = search.casefold()
                if filtered is not None:
                    items = filtered
            total = items.Count
            pg = max(1, int(page))
            psize = max(1, min(50, int(page_size)))
            out = []
            start = (pg - 1) * psize
            idx = 0
            for i in range(1, total + 1):
                if len(out) >= psize:
                    break
                try:
                    item = items.Item(i)
                    # 集合已按 MessageClass='IPM.Note' 过滤；不再按 Class 判断
                    # （报告类邮件 Class=43 但 MessageClass 仍为 IPM.Note）
                    if unread_only and not getattr(item, "UnRead", False):
                        continue
                    if client_search and client_search not in str(item.Subject or "").casefold():
                        continue
                    if idx < start:
                        idx += 1
                        continue
                    idx += 1
                    out.append(self._serialize(item))
                except Exception as exc:
                    log.debug("读取邮件失败 #%s: %s", i, exc)
            return {"items": out, "total": total, "page": pg, "page_size": psize,
                    "folder": folder.Name, "folder_id": folder.EntryID}
        return self._worker.call(_impl, timeout=120)

    def get_message(self, item_id, change_key=None) -> dict:
        def _impl():
            return self._serialize(self._get_item(item_id), with_body=True)
        return self._worker.call(_impl)

    def search(self, query, folder_ref="inbox", limit=50) -> list:
        data = self.get_messages(folder_ref, 1, limit, False, query)
        return data["items"]

    def advanced_search(self, criteria) -> list:
        """与 EWS 同构的智能查找，使用 DASL 过滤并限制 50 封。

        v2.1：criteria["include_subfolders"] 为真时递归搜索子文件夹（BFS，去重合并）。
        """
        self.require()
        criteria = criteria or {}

        def _impl():
            base = self.resolve_folder(criteria.get("folder") or "inbox")
            folders = [base]
            if criteria.get("include_subfolders"):
                folders = self._collect_outlook_folders(base)
            subject = str(criteria.get("subject") or "").strip()
            date_prop = "[SentOn]" if criteria.get("date_field") == "sent" else "[ReceivedTime]"
            start = _date_bound(criteria.get("date_from"))
            end = _date_bound(criteria.get("date_to"), True)
            limit = max(1, min(50, int(criteria.get("limit") or 50)))
            found: list = []
            for folder in folders:
                try:
                    items = folder.Items.Restrict("[MessageClass] = 'IPM.Note'")
                except Exception:
                    items = folder.Items
                clauses = []
                if subject:
                    escaped = subject.replace("'", "''")
                    clauses.append(f"[Subject] LIKE '%{escaped}%'")
                if criteria.get("unread_only"):
                    clauses.append("[UnRead] = True")
                if start:
                    clauses.append(f"{date_prop} >= '{start.strftime('%Y-%m-%d %H:%M:%S')}'")
                if end:
                    clauses.append(f"{date_prop} <= '{end.strftime('%Y-%m-%d %H:%M:%S')}'")
                if clauses:
                    try:
                        items = items.Restrict(" AND ".join(clauses))
                    except Exception as exc:
                        log.warning("Outlook 高级搜索过滤失败，改用列表筛选：%s", exc)
                try:
                    items.Sort(date_prop, True)
                except Exception:
                    pass
                try:
                    total = items.Count
                    for i in range(1, min(total, limit) + 1):
                        found.append(self._serialize(items.Item(i)))
                except Exception as exc:
                    log.warning("子文件夹「%s」搜索失败（跳过）：%s",
                                getattr(folder, "Name", "?"), exc)
                if len(found) >= limit:
                    break
            seen_ids: set = set()
            out = []
            for msg in sorted(found, key=lambda m: str(m.get("ts") or ""), reverse=True):
                if msg.get("id") in seen_ids:
                    continue
                seen_ids.add(msg.get("id"))
                out.append(msg)
                if len(out) >= limit:
                    break
            return out

        return self._worker.call(_impl, timeout=120)

    def _collect_outlook_folders(self, folder, max_depth: int = 5) -> list:
        """收集 Outlook 文件夹及其子文件夹（BFS，限制深度），在 STA 线程内调用。"""
        out = [folder]
        queue = [(folder, 1)]
        while queue:
            cur, depth = queue.pop(0)
            if depth >= max_depth:
                continue
            try:
                for i in range(1, cur.Folders.Count + 1):
                    child = cur.Folders.Item(i)
                    out.append(child)
                    queue.append((child, depth + 1))
            except Exception as exc:
                log.debug("枚举 Outlook 子文件夹失败 %s：%s",
                          getattr(cur, "Name", "?"), exc)
        return out

    # ------------------------------------------------------------ 写操作
    def send_mail(self, to, subject, body, cc=None, bcc=None, html=False,
                  attachments=None, importance="Normal") -> dict:
        def _impl():
            if not to:
                raise ValueError("收件人不能为空")
            mail = self._app.CreateItem(OL_MAIL_ITEM)
            mail.To = ";".join(to)
            if cc:
                mail.CC = ";".join(cc)
            if bcc:
                mail.BCC = ";".join(bcc)
            mail.Subject = subject or "(无主题)"
            if html:
                mail.HTMLBody = body
            else:
                mail.Body = body or ""
            mail.Importance = IMPORTANCE_REVERSE.get(importance, 1)
            for path in attachments or []:
                p = Path(path)
                if not p.is_file():
                    raise ValueError(f"附件不存在: {path}")
                mail.Attachments.Add(str(p))
            mail.Send()
            log.info("邮件已通过 Outlook 发送：%s", subject)
            return {"sent": True, "to": to, "subject": subject}
        return self._worker.call(_impl)

    def reply_mail(self, item_id, change_key, body, html=False, reply_all=False) -> dict:
        def _impl():
            item = self._get_item(item_id)
            reply = item.ReplyAll() if reply_all else item.Reply()
            if html:
                reply.HTMLBody = body + (reply.HTMLBody or "")
            else:
                reply.Body = (body or "") + "\r\n\r\n" + (reply.Body or "")
            reply.Send()
            return {"replied": True}
        return self._worker.call(_impl)

    def forward_mail(self, item_id, change_key, to, body="") -> dict:
        def _impl():
            if not to:
                raise ValueError("转发收件人不能为空")
            item = self._get_item(item_id)
            fwd = item.Forward()
            fwd.To = ";".join(to)
            if body:
                fwd.Body = body + "\r\n\r\n" + (fwd.Body or "")
            fwd.Send()
            return {"forwarded": True}
        return self._worker.call(_impl)

    def mark_read(self, item_id, change_key, value=True):
        def _impl():
            item = self._get_item(item_id)
            item.UnRead = not bool(value)
            item.Save()
            return self._serialize(item)
        return self._worker.call(_impl)

    def set_flag(self, item_id, change_key, status="Flagged"):
        def _impl():
            item = self._get_item(item_id)
            item.FlagStatus = FLAG_MAP.get(status, 2)
            item.Save()
            return self._serialize(item)
        return self._worker.call(_impl)

    def set_categories(self, item_id, change_key, categories):
        def _impl():
            item = self._get_item(item_id)
            item.Categories = ",".join(categories)
            item.Save()
            return self._serialize(item)
        return self._worker.call(_impl)

    def move_message(self, item_id, change_key, folder_ref):
        def _impl():
            item = self._get_item(item_id)
            moved = item.Move(self.resolve_folder(folder_ref))
            return {"id": moved.EntryID, "change_key": ""}
        return self._worker.call(_impl)

    def copy_message(self, item_id, change_key, folder_ref):
        def _impl():
            item = self._get_item(item_id)
            copy = item.Copy()
            moved = copy.Move(self.resolve_folder(folder_ref))
            return {"id": moved.EntryID, "change_key": ""}
        return self._worker.call(_impl)

    def delete_message(self, item_id, change_key, hard=False):
        def _impl():
            item = self._get_item(item_id)
            item.Delete()  # Outlook 语义：移入已删除邮件
            return {"deleted": True}
        return self._worker.call(_impl)

    def bulk_action(self, folder_ref, ids, action, **kw) -> dict:
        def _impl():
            affected, errors = 0, []
            for mid in ids:
                try:
                    item = self._get_item(mid)
                    if action in ("read", "unread"):
                        item.UnRead = (action == "unread")
                        item.Save()
                    elif action == "flag":
                        item.FlagStatus = FLAG_MAP.get(kw.get("status", "Flagged"), 2)
                        item.Save()
                    elif action == "categorize":
                        item.Categories = ",".join(kw.get("categories", []))
                        item.Save()
                    elif action == "move":
                        item.Move(self.resolve_folder(kw["folder"]))
                    elif action == "delete":
                        item.Delete()
                    else:
                        raise ValueError(f"未知批量动作: {action}")
                    affected += 1
                except Exception as exc:
                    errors.append(str(exc))
            return {"affected": affected, "errors": errors[:10]}
        return self._worker.call(_impl, timeout=180)

    # ------------------------------------------------------------ 附件 / 导出
    def save_attachments(self, item_id, change_key, dest=None) -> dict:
        def _impl():
            item = self._get_item(item_id)
            cfg = cfgmod.load_config()
            directory = Path(dest) if dest else Path(cfg["workflow"]["attachment_dir"])
            saved = []
            for i in range(1, item.Attachments.Count + 1):
                a = item.Attachments.Item(i)
                path = unique_path(directory, safe_filename(a.FileName))
                a.SaveAsFile(str(path))
                saved.append(str(path))
            return {"saved": saved, "dir": str(directory)}
        return self._worker.call(_impl)

    def export_eml(self, item_id, change_key=None, dest=None) -> dict:
        """Outlook COM 不支持 EML，导出为 .msg（Outlook 原生格式）。"""
        def _impl():
            item = self._get_item(item_id)
            cfg = cfgmod.load_config()
            directory = Path(dest) if dest else Path(cfg["workflow"]["export_dir"])
            path = unique_path(directory, safe_filename((item.Subject or "message")[:80]) + ".msg")
            item.SaveAs(str(path), 9)  # olMSGUnicode
            return {"path": str(path), "format": "msg"}
        return self._worker.call(_impl)

    # ------------------------------------------------------------ 邮件头 / 统计
    def message_headers(self, item_id, change_key=None) -> dict:
        from mail_features import parse_unsubscribe
        def _impl():
            item = self._get_item(item_id)
            raw = ""
            try:
                raw = str(item.PropertyAccessor.GetProperty(PR_TRANSPORT_HEADERS) or "")
            except Exception as exc:
                log.debug("读取传输头失败：%s", exc)
            headers = []
            for line in raw.splitlines():
                if ":" in line and not line.startswith((" ", "\t")):
                    name, _, value = line.partition(":")
                    headers.append({"name": name.strip(), "value": value.strip()})
            return {"headers": headers, "unsubscribe": parse_unsubscribe(headers)}
        return self._worker.call(_impl)

    def sender_stats(self, folder_ref="inbox", limit=300, unread_only=False) -> dict:
        def _impl():
            folder = self.resolve_folder(folder_ref)
            try:
                items = folder.Items.Restrict("[MessageClass] = 'IPM.Note'")
            except Exception:
                items = folder.Items
            try:
                items.Sort("[ReceivedTime]", True)
            except Exception:
                pass
            agg, sampled = {}, 0
            total = items.Count
            for i in range(1, min(total, max(1, min(1000, int(limit)))) + 1):
                try:
                    item = items.Item(i)
                    if unread_only and not getattr(item, "UnRead", False):
                        continue
                    sampled += 1
                    key = getattr(item, "SenderEmailAddress", "") or "(未知)"
                    a = agg.setdefault(key, {"email": key, "name": getattr(item, "SenderName", ""),
                                             "count": 0, "unread": 0, "attachments": 0, "last": ""})
                    a["count"] += 1
                    if getattr(item, "UnRead", False):
                        a["unread"] += 1
                    if item.Attachments.Count > 0:
                        a["attachments"] += 1
                    rt = getattr(item, "ReceivedTime", None)
                    ts = rt.isoformat() if rt else ""
                    if ts > a["last"]:
                        a["last"] = ts
                except Exception:
                    pass
            return {"senders": sorted(agg.values(), key=lambda x: -x["count"]),
                    "sampled": sampled, "folder": folder.Name}
        return self._worker.call(_impl, timeout=180)

    def stats(self) -> dict:
        def _impl():
            inbox = self._store.GetDefaultFolder(OL_INBOX)
            today = datetime.now().date()
            received_today = sent_today = unread_attach = 0
            try:
                items = inbox.Items
                items.Sort("[ReceivedTime]", True)
                for i in range(1, min(items.Count, 400) + 1):
                    try:
                        item = items.Item(i)
                        rt = getattr(item, "ReceivedTime", None)
                        if rt and rt.date() == today:
                            received_today += 1
                        elif rt and rt.date() < today:
                            break
                        if getattr(item, "UnRead", False) and item.Attachments.Count > 0:
                            unread_attach += 1
                    except Exception:
                        pass
            except Exception:
                pass
            try:
                sent = self._store.GetDefaultFolder(OL_SENT)
                sitems = sent.Items
                sitems.Sort("[SentOn]", True)
                for i in range(1, min(sitems.Count, 200) + 1):
                    try:
                        item = sitems.Item(i)
                        so = getattr(item, "SentOn", None)
                        if so and so.date() == today:
                            sent_today += 1
                        elif so and so.date() < today:
                            break
                    except Exception:
                        pass
            except Exception:
                pass
            return {"inbox_total": inbox.Items.Count, "inbox_unread": inbox.UnReadItemCount,
                    "received_today": received_today, "sent_today": sent_today,
                    "unread_with_attachment": unread_attach,
                    "email": self.connected_email, "server": self.connected_server,
                    "time": datetime.now().isoformat(timespec="seconds")}
        return self._worker.call(_impl, timeout=120)

    def mark_junk(self, item_id, change_key=None, is_junk=True) -> dict:
        """COM 无 MarkAsJunk：移入垃圾邮件文件夹（不修改阻止列表）。"""
        def _impl():
            item = self._get_item(item_id)
            item.Move(self._store.GetDefaultFolder(OL_JUNK))
            return {"junk": is_junk, "note": "桥接模式仅移动文件夹，不修改服务器阻止列表"}
        return self._worker.call(_impl)

    # ------------------------------------------------------------ 不支持项
    def get_oof(self) -> dict:
        raise ValueError("本地桥接模式不支持读取自动答复（OOF）设置，请切换到 EWS 模式")

    def set_oof(self, *args, **kwargs) -> dict:
        raise ValueError("本地桥接模式不支持设置自动答复（OOF），请切换到 EWS 模式")
