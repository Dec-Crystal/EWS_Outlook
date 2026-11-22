# PROJECT_GUIDE.md — AI 智能体 / 开发者技术手册

> **受众**：接手本项目的 AI 助手、二次开发者、调试人员。
> **人类用户**：请阅读 `README.md`（操作导向）。
> **对应版本**：v2.1.0（`mail_app/api.py: APP_VERSION`）
> **文档原则**：所有接口、字段、路径均来自源码实测；示例可直接复制调试。修改代码后请同步更新本文档。

---

## 0. 30 秒速览

| 项 | 内容 |
|---|---|
| 产品 | 企业内网邮件自动化桌面端 + 类 Excel 电子表格，二者通过统一 JS Bridge 互通 |
| 技术栈 | Python 3.10+ / pywebview（Edge WebView2）/ exchangelib / openpyxl / 原生 JS+CSS（无前端框架） |
| 运行 | `.venv\Scripts\python.exe mail_app\main.py`（欢迎页向导）；`--smoke` 冒烟；`--debug` 调试日志 |
| 测试 | `.venv\Scripts\python.exe -m unittest discover -s tests`（256 项，全通过） |
| 配置 | `data/config.json`（自动生成，深合并默认值） |
| 数据 | `data/app.db`（SQLite：模板/定时/稍后/跟进/统计/自动化已处理记录）、`data/attachments/`、`data/body_tables/`、`data/exports/`、`data/settings_backups/`、`data/scripts/`（邮件自动化脚本）、`data/sheet_scripts/`（表格自动化脚本）、`data/examples/`（跨文件公式示例）、`data/browser_artifacts/`（浏览器失败截图与下载文件） |
| 日志 | `logs/app.log`（运行）、`logs/debug.log`（含 EWS SOAP 细节） |

**三个必须记住的不变量**：

1. **所有前后端交互只走 JS Bridge**，返回统一为 `{"ok": bool, "data": ...}` 或 `{"ok": False, "error": str}`。前端不要直接读 Python 对象。
2. **两种邮件后端同构**：`EwsService`（EWS 直连）与 `OutlookBridge`（本地 COM）暴露同名方法；新增邮件能力必须两边同时实现。
3. **每个数据表窗口有独立 `SheetWindowApi` 实例**，工作簿/撤销栈/剪贴板互不共享。主窗口的 `Api` 继承 `SheetApi`，额外混入邮件能力。

---

## 1. 架构与启动链路

```
┌──────────────────────────────────────────────────────────────┐
│  mail_web/  index.html + app.js + style.css                  │
│  欢迎页 · 10 视图 · #ctx-menu 右键 · #sheet-window hash 模式 │
└────────────────────────┬─────────────────────────────────────┘
                         │ window.pywebview.api.<method>(...)
                         ▼
┌──────────────────────────────────────────────────────────────┐
│  mail_app/api.py  class Api(SheetApi)   ← 唯一 JS Bridge     │
│  @guard 统一异常 → {ok, error}；_reroute 切换活动服务         │
└───────┬────────────────┬────────────────┬────────────────────┘
        │                │                │
        ▼                ▼                ▼
  EwsService      OutlookBridge     SheetApi（继承）
  (exchangelib)   (STA COM 线程)    sheet_app/*
        │                │                │
        └── 同构服务层 ───┘                ├─ model.py    工作簿/公式/样式/撤销
                                          ├─ formula/    223 个 Excel 函数
        ├─ workflow.py     MessageContext / WorkflowRunner（规则动作执行）
        ├─ rules_engine.py 条件 DSL 求值（纯逻辑，可单测）
        ├─ mail_features.py SQLite + FeatureScheduler（定时/稍后/退订）
        ├─ automation.py   AutomationScheduler（轮询扫描 + 规则）
        ├─ body_tables.py  正文表格识别 + 自动命名 + xlsx/csv
        ├─ net_setup.py    Windows 凭据 / 系统代理 / 认证联动
        ├─ config.py       DEFAULT_CONFIG / 深合并 / keyring
        └─ sheet_window.py 独立窗口 Bridge（每窗独立工作簿）
```

**启动序列**（`mail_app/main.py`）：

1. `parse_args()` → `--smoke` / `--smoke-wait` / `--debug` / `--no-window`
2. `load_config()` + `ensure_dirs()` + `setup_logging()`
3. `api = Api()` → 构造 `EwsService` + `OutlookBridge`，按 `connection.mode` 选 `self.svc`
4. `build_window()` → `webview.create_window(url=.../index.html#，js_api=api)`，`api.bind_window(window)`
5. 后台线程 `startup()` → 等 1s → `on_loaded()`：应用代理、`features.start()`、按模式自动重连、自动启动自动化
6. `webview.start(debug, private_mode=False)` 阻塞直到所有窗口关闭

**前端启动**：`pywebviewready` 或 `DOMContentLoaded`（300ms 兜底）→ `boot()`。
- 普通模式：等桥接（≤10s）→ `refreshState()` → 欢迎页或主界面 → `bindSheetEvents()`
- `#sheet-window` 模式：`bootStandaloneSheet()` → 隐藏侧栏/欢迎页/邮件视图 → 只加载表格

**关键对象生命周期**：
- `Api._window`：主窗口引用，用于 `evaluate_js` 推送 toast 与文件对话框
- `Api.bind_window(window)` / `SheetWindowApi.bind_window(window)`：保存窗口引用，供文件对话框与 `evaluate_js` 使用
- `SheetWindowApi.set_open_window_callback(cb)`：注入"再开一个窗口"回调，指向主 `Api.open_sheet_window`
- `Api._sheet_windows`：`list[(window, SheetWindowApi)]`，**必须保留引用防 GC**
- `Api.svc`：当前活动邮件服务；`_reroute(svc)` 同步更新 `runner.svc` / `scheduler.svc` / `features.svc`
- `SheetApi._clipboard`：工作簿会话内剪贴板（复制/剪切/粘贴），不跨窗口

---

## 2. JS Bridge 协议（最重要）

**前端调用**（`mail_web/app.js`）：

```js
async function call(method, ...args) {
  const fn = window.pywebview.api[method];
  const r = await fn(...args);
  if (!r || typeof r.ok !== 'boolean') throw new Error('无效响应');
  if (!r.ok) throw new Error(r.error || '操作失败');
  return r.data;
}
async function tryCall(method, ...args) {  // 自动 toast 错误
  try { return await call(method, ...args); }
  catch (e) { toast(e.message, 'error'); return null; }
}
```

**后端保护**（`mail_app/api.py` / `sheet_app/api.py` 各有一份 `guard`）：

```python
def guard(fn):
    @functools.wraps(fn)
    def wrapper(*args, **kwargs):
        try:
            return {"ok": True, "data": fn(*args, **kwargs)}
        except Exception as exc:
            log.error("操作失败 [%s]: %s", fn.__name__, exc)
            return {"ok": False, "error": friendly_error(exc)}  # 邮件端
            # 表格端直接 str(exc)
    return wrapper
```

**命名约定**：
- 邮件端：动词开头（`get_*` / `set_*` / `save_*` / `list_*` / `run_*` / `pick_*`）
- 表格端：统一 `sheet_` 前缀
- 危险动作：必须带显式 `confirm: bool = True` 参数，前端需二次确认后才传 `true`

**错误文案**：邮件端经 `ews_service.friendly_error(exc)` 映射为友好中文（认证失败、访问被拒绝、自动发现失败、服务器繁忙等），调试细节写入 `logs/debug.log`。

**已踩过的坑（勿重犯）**：
- `Api` 继承 `SheetApi` 时**不要覆盖 `_notify`**。邮件端 `_notify(message, level)` 曾导致表格侧 25 处 `self._notify()` 无参调用全部报错。表格侧现统一为 `_sheet_notify()`。
- 不要在被 `@guard` 装饰的方法里调用另一个被装饰的方法后直接返回——会得到嵌套的 `{"ok":True,"data":{"ok":True,...}}`。`pick_save_dir` 曾因此返回对象而非字符串。
- 表格侧回调名是 `_sheet_notify` → `SheetApi.sheet_change_cb`；邮件端 `_notify` → 前端 `window.__onBackendEvent`。

---

## 3. 后端接口全清单

> 表中"前端调用点"指 `mail_web/app.js` 中的 `tryCall("...")` 位置，便于反向追踪。
> 所有方法均已 `@guard`，返回 `{ok, data}` / `{ok: False, error}`（下表只列 `data` 内容）。

### 3.1 状态与配置

| 方法 | 参数 | data | 说明 |
|---|---|---|---|
| `get_state()` | — | `{version, mode, setup_done, windows_user, proxy_info, connected, email, server, has_password, config, automation, rules_count, meta}` | 启动核心；`config.server.password` 与 `client_secret` 强制清空；`meta` 携带规则字段/操作符/动作标签与 Exchange 版本列表 |
| `save_settings(server, ui=None, workflow=None, logging_cfg=None)` | dict | 保存结果 | 空密码/密钥表示不修改；写盘前 `ensure_dirs` |
| `clear_password()` | — | — | 删除 keyring 与配置中的密码 |
| `export_settings()` | — | `{config, meta}` | 全量导出；密码/密钥替换为 `__KEEP_EXISTING__` |
| `save_settings_file(path)` | str | 文件路径 | 写 JSON；自动补 `.json` 后缀 |
| `import_settings(payload, confirm=False)` | dict / JSON 文本, bool | `{sections, mode, backup}` | 需显式确认；校验至少含一个已知配置段；先自动备份 |
| `load_settings_file(path, confirm=False)` | str, bool | 同上 | 从 JSON 文件导入 |
| `set_mode(mode)` | `"ews"` / `"outlook"` | 新状态 | 切换并断开当前连接，同步四个组件引用 |
| `complete_setup()` / `reopen_welcome()` | — | — | 欢迎页完成标记 / 重开向导 |

### 3.2 连接与网络

| 方法 | 参数 | 说明 |
|---|---|---|
| `connect()` | — | 按当前模式连接；EWS 支持 Windows/NTLM/Basic/Digest/OAuth；成功后推送 toast |
| `disconnect()` | — | 断开当前服务 |
| `detect_outlook()` | — | 探测已运行的 Outlook Classic，返回邮箱存储列表 |
| `connect_outlook(store_id="", profile="")` | str, str | 附着指定存储/配置文件（EntryID） |
| `get_proxy_info()` | — | 系统代理探测结果（供欢迎页显示） |
| `save_proxy_settings(proxy)` | dict | `mode: system/manual/none`、`url`、`bypass_local`、`auth_follow` |
| `apply_proxy()` | — | 立即应用代理到进程环境 |

### 3.3 邮件读取

| 方法 | 参数 | data | 说明 |
|---|---|---|---|
| `get_folders()` | — | `{tree, quick, ...}` | 文件夹树 + 快捷文件夹计数 |
| `create_folder(parent_ref, name)` | str, str | 新文件夹 | 在指定父节点下创建 |
| `get_messages(folder_ref="inbox", page=1, page_size=25, unread_only=False, search="")` | str,int,int,bool,str | `{items, total, page, page_size, folder}` | 服务端/Outlook 端过滤与分页；**单次最多 50 封**，超限自动收敛 |
| `get_message(item_id, change_key="")` | str, str | 邮件详情 | `with_body=True`：含 `body_html`（清洗后，≤400k）/ `body_text`（≤200k）/ `attachments` |
| `search_messages(query, folder_ref="inbox", limit=50)` | str,str,int | 邮件列表 | 简化搜索；上限 50 |
| `search_messages_advanced(criteria)` | dict | 邮件列表 | 智能查找：`folder / subject / date_field(received\|sent) / date_from / date_to / unread_only / limit`，上限 50；两种邮件后端均已实现 `advanced_search` |
| `get_stats()` | — | `{inbox_total, inbox_unread, received_today, sent_today, unread_with_attachment, email, server, time}` | 仪表盘数据源 |

**`serialize_message()` 字段（两种模式同构）**：
`id`, `change_key`, `subject`, `sender`, `sender_email`, `to[]`, `cc[]`, `ts`, `is_read`, `importance`, `has_attachment`, `size`, `categories[]`, `flag`, `folder`, `folder_id`, `preview`, `body`；`with_body=True` 额外有 `body_html` 或 `body_text`、`attachments[]`（含 `name/size/is_inline/is_file`）。

### 3.4 邮件写入

| 方法 | 参数 | 说明 |
|---|---|---|
| `send_mail(payload)` | `{to[], subject, body, cc[], bcc[], html, attachments[], importance}` | 发送并记录本地统计 |
| `reply_mail(item_id, change_key, body, html=False, reply_all=False)` | — | 回复 / 全部回复 |
| `forward_mail(item_id, change_key, to[], body="")` | — | 转发 |
| `message_action(item_id, change_key, action, value=None)` | — | `read` / `unread` / `flag` / `unflag` / `categorize` / `move` / `copy` / `delete` / `hard_delete`；未知动作抛错 |
| `bulk_action(folder_ref, ids[], action, value=None)` | — | 同上动作的批量版本，返回 `affected` |

### 3.5 附件与正文表格

| 方法 | 参数 | data | 说明 |
|---|---|---|---|
| `save_attachments(item_id, change_key="", dest="")` | str,str,str | `{saved[], dir, message}` | `dest` 为空时用 `workflow.attachment_dir`；文件名冲突自动加后缀 |
| `get_save_paths()` | — | `{attachment, export, body_table, table_format, table_name_template}` | 每项含 `{path, exists, writable, error}`；自动建目录 |
| `set_save_path(kind, path)` | `"attachment"/"export"/"body_table"`, str | 新 paths | 自动建目录 + 写探针校验可写性 |
| `set_table_options(fmt, template)` | `"xlsx"/"csv"`, str | 新 paths | 模板变量 `{subject} {date} {time} {index}` |
| `pick_save_dir()` | — | 目录字符串 | 系统目录选择框 |
| `preview_body_tables(item_id, change_key="")` | str,str | `[{index, rows, cols, head, name}]` | 仅预览不落盘；前端必须先调用并展示 |
| `extract_body_tables(item_id, change_key="", dest="", fmt="", template="", confirmed=False)` | — | `{saved[], dir, count}` | **`confirmed=False` 直接拒绝**；xlsx 多表合并工作簿，csv 每表一文件 |

**正文表格识别规则**（`mail_app/body_tables.py`）：
- 优先级：HTML `<table>` → Markdown 管道表 → TSV → 2+ 空格对齐表
- HTML 支持 `colspan`、跳过 `script/style`；清洗去全空行列、统一列数
- 上限：单邮件 20 表、单表 5000 行 × 100 列
- 命名：剥离 `Re:/Fwd:/回复:/转发:`（含前缀间空格）、替换 Windows 非法字符、`{subject}_{date}`，多表追加 `_序号`，重名加 `_1/_2`
- csv 使用 UTF-8 BOM，Excel 直接打开不乱码

### 3.6 规则与自动化

| 方法 | 参数 | 说明 |
|---|---|---|
| `list_rules()` / `save_rule(rule)` / `delete_rule(id)` / `reorder_rules(ids[])` | — | 规则 CRUD；`save_rule` 要求 `name` 和 `actions` 非空 |
| `test_rule(rule, msg)` | dict, dict | 用给定邮件试跑条件匹配（不执行动作） |
| `run_rules_on_message(item_id, change_key)` | str, str | 对真实邮件执行规则链 |
| `get_automation()` / `save_automation(settings)` | dict | 全局默认参数：`enabled, interval_seconds, folder, batch_size, unread_only, mark_read_after` |
| `start_automation()` / `stop_automation()` / `run_automation_now()` | — | 调度器控制；立即执行一次（忽略间隔） |

**v2.1 自动化引擎行为（重要变更，见 `automation.py` 模块注释）**：
- **处理记录持久化**：`data/app.db` 的 `processed` 表（主键 = 工作流ID × 邮件ID，状态 ok/scanned/failed）。进程重启后同一封邮件不会重复执行副作用；启动时自动清理超过 30 天的记录。`status()` 返回 `processed_total`。
- **先执行后标记**：处理成功才写记录；异常不标记，下一轮自动重试；连续失败 3 次标记 `failed` 并推送通知（不再无限重试）。
- **积压翻页**：单轮内按批次向后翻页（上限 10 页），未读积压超过 50 封时老邮件也能被处理到。
- **断线自动重连**：引擎以 15 秒为基准 tick；连接断开后按 30s→60s→120s→300s 指数退避自动 `svc.connect()`，成功后复位，不再空转报错。
- **每工作流间隔真实生效**：tick 逐工作流检查各自的到期时间；全局 `interval_seconds` 仅作为未单独设置工作流的继承默认值。
- `run_rules_on_message` / 手动规则执行不经过持久去重（用户显式操作）。

### 3.6b 浏览器自动化（v2.0 引入，v2.1 加固：`mail_app/browser.py`）

| 方法 | 参数 | data | 约束 |
|---|---|---|---|
| `browser_config()` | — | `{config, available, available_msg, available_channel}` | 返回配置 + 内核可用性探测 |
| `save_browser_config(settings)` | dict | 配置 | `{headless, channel, timeout_seconds, retries, upload_wait_seconds}` |
| `browser_check()` | — | `{ok, message, channel}` | 启动一次浏览器内核验证可用 |
| `browser_verify_selector(url, selector, timeout, headless)` | str,str,int,bool | `{ok, message}` | 打开网页并等待选择器 |
| `browser_upload(payload)` | dict | `{ok, message, attempt, steps, attempts, warnings}` | 完整「打开→上传→确认→读结果」；payload 含 url/upload_selector/file_path/confirm_selector/wait_selector/result_selector/timeout/retries/headless/channel |

**v2.1 加固要点**：
- **多文件上传**：`file_path` 接受字符串或列表（逐个校验存在性）。
- **失败留痕**：每次尝试失败自动截图到 `data/browser_artifacts/attempt{N}_时间戳.png`；全流程逐步写日志。
- **跨尝试保留现场**：返回值 `attempts` 数组保留每一次尝试的 steps / error / 截图路径（`steps` 为最后一次，兼容旧调用方）。
- **读结果不再静默**：`result_selector` 读取失败时流程仍判成功，但以 `warnings` 数组透出「页面回执读取失败」，消息与日志同步提示。
- **下载能力**：`download_file(url, selector, save_dir, ...)`——点击触发下载或直接访问 URL，保存到 `save_dir`（默认 `data/browser_artifacts/downloads/`），文件名用服务端建议名、重名自动加后缀；脚本命名空间的 `browser.download(...)` 同签名。
- 仍为一次性会话（启动→用完即关）；**不支持登录态复用**（明确排除项）。

**规则 DSL**（详见第 6 节）：条件树 `all/any/not` + 叶子 `{field, operator, value}`；动作见 `ACTION_TYPES`。

### 3.7 效率中心

| 方法 | 说明 |
|---|---|
| `list_templates()` / `save_template(data)` / `delete_template(tid)` | 邮件模板 CRUD |
| `schedule_mail(payload, send_at)` / `list_scheduled(include_done=False)` / `cancel_scheduled(sid)` | 定时发送 |
| `snooze_message(item_id, change_key, return_at, folder_id="", folder_name="")` | 稍后处理：标记已读、必要时移回收件箱 |
| `list_snoozed(include_done=False)` / `cancel_snooze(sid)` | 稍后处理列表 |
| `add_followup(item_id, change_key, note="", due="")` / `list_followups(include_done=False)` / `complete_followup(fid)` / `delete_followup(fid)` | 待回复跟踪 |

### 3.8 分析、OOF 与其他邮件操作

| 方法 | 说明 |
|---|---|
| `get_sender_stats(folder_ref="inbox", limit=300, unread_only=False)` | 发件人排行 |
| `get_activity_stats(days=30)` | 活动趋势 |
| `get_unsubscribe_info(item_id, change_key)` / `unsubscribe(item_id, change_key, method="auto")` | 退订信息解析与投递（逐次确认） |
| `get_oof()` / `set_oof(state, internal, external, ...)` | 自动答复；Outlook 桥接模式不支持，给提示 |
| `export_eml(item_id, change_key)` | EWS 导出 `.eml`；桥接模式导出 `.msg` |
| `mark_junk(item_id, change_key)` | 垃圾邮件；桥接模式仅移动文件夹 |

### 3.9 文件对话框与数据交换

| 方法 | 说明 |
|---|---|
| `pick_files()` | 多选打开对话框，返回路径数组 |
| `pick_save_file(default_name="工作簿.xlsx")` | 保存对话框，返回路径字符串 |
| `pick_folder()` | 目录选择 |
| `export_data(kind, content)` | 导出到 `workflow.export_dir` |
| `import_rules(content)` | 从文本导入规则 |

### 3.10b 自动化脚本库（data/scripts/）

| 方法 | 参数 | 说明 |
|---|---|---|
| `script_list()` | — | `{dir, items:[{name, size, modified, description}]}`；description 取脚本首行注释 |
| `script_read(name)` / `script_save(name, content)` | str, str | 保存前 `compile()` 语法预检 |
| `script_new(name)` | str | 按内置模板创建入门脚本 |
| `script_delete(name)` | str | 删除脚本 |
| `script_test_run(name)` | str | 试运行：注入一封样例邮件，操作类调用仅记录不执行 |

脚本执行环境（`scripts.run_script`）：`mails`（命中邮件列表）、`mail`（首封）、`ctx`（`forward/reply/mark_read/move_to_folder/save_attachments/log`）、`me`（当前账号邮箱）、`args`（动作传入）。脚本可定义 `entry(ctx, mails[, args])`，`print` 输出会写入执行结果。脚本动作在 `run_command` 中以 `@script:文件名.py` 表示，**不受** `allow_command_action` 开关限制。

### 3.10 文件夹树外观（仅视觉）

| 方法 | 参数 | 说明 |
|---|---|---|
| `get_folder_prefs()` | — | `{folder_id: {pinned, color}}` |
| `set_folder_pref(folder_id, pinned=None, color=None)` | str, bool, str | 颜色严格 `#RRGGBB`；不修改邮件数据 |
| `reset_folder_pref(folder_id)` | str | 删除该项偏好 |

### 3.11 跨应用工作流与多窗口

| 方法 | 参数 | data | 约束 |
|---|---|---|---|
| `messages_to_sheet(folder_ref="inbox", limit=100, sheet=None)` | — | `{rows, cols, folder}` | 上限 200；列：主题/发件人/收件时间/已读/附件/预览/邮件ID |
| `sheet_mail_merge(sheet=None, to_col="收件人", subject_col="主题", body_col="正文", limit=20, confirm=False)` | — | `{sent, failed, details}` | **必须 `confirm=True`**；单次上限 20；跳过空收件人 |
| `open_sheet_window()` | — | `{index, title, total}` | 每窗独立 `SheetWindowApi`；窗口引用存入 `_sheet_windows` |
| `open_script_editor(kind="mail", name="")` | str,str | `{kind, name}` | 打开独立脚本编辑器窗口（`script_editor.html` + `ScriptEditorApi`）；`kind: mail\|sheet`；窗口引用存入 `_script_editors` |

### 3.12 日志与通知

| 方法 | 说明 |
|---|---|
| `get_logs(since_id=0, limit=500, level="DEBUG")` | 从 MemoryLogHandler 读取，供「调试日志」视图轮询 |
| `clear_logs()` | 清空内存日志 |
| `log_js_error(message)` | 前端异常回传后端日志 |
| `logs_save(path, level="DEBUG")` | v2.1：当前内存日志缓冲保存为文本文件（自动补 `.log` 后缀） |
| `logs_export(level="DEBUG")` | v2.1：导出到「文件保存路径 → 导出目录」，文件名 `运行日志_日期时间.log`，返回 `{path, count}` |
| `notifications_list(limit=100)` | v2.1：通知中心（会话级内存池，`_notify` 与自动化引擎统一汇入） |
| `notifications_read_all()` / `notifications_clear()` | 全部标记已读 / 清空 |

**通知中心边界**：只做基础入口——会话内有效、不落盘、重启即清空（持久化需求走日志导出）。

### 3.13 表格 API（`sheet_app/api.py`，均由 `SheetApi` 提供）

| 组 | 方法 | 说明 |
|---|---|---|
| 状态 | `sheet_state()` | `{name, path, sheets[], active, max_row, max_col}` |
| | `sheet_new(name="工作簿1")` | 新建空工作簿，替换当前内容（前端有二次确认） |
| 网格 | `sheet_grid(sheet=None, c1=1, r1=1, c2=20, r2=60)` | `{sheet, c1,r1,c2,r2, values[][], texts[][], formulas[][], styles[][], col_widths, row_heights, merges, freeze, sheets, max_row, max_col}`；单次上限 12000 单元格 |
| 编辑 | `sheet_set(sheet, address, value)` | 值或以 `=` 开头的公式 |
| | `sheet_set_range(sheet, address, values)` | 二维区域批量写入 |
| | `sheet_style(sheet, ref, patch)` | `ref` 支持 `A1` / `A1:B5`；patch 含 `bold/italic/underline/strike/color/bg/halign/wrap/numfmt/border` |
| | `sheet_merge(sheet, ref, unmerge=False)` / `sheet_clear(sheet, ref, contents=True, formats=False)` | 合并/清除 |
| | `sheet_size(sheet, axis, index, px)` | `axis: col/row`；列宽 20–800，行高 14–600 |
| | `sheet_freeze(sheet, col, row)` / `sheet_autofit(sheet, c1=1, c2=None)` | 冻结 / 按内容自动列宽 |
| 剪贴板 | `sheet_copy(sheet=None, ref="A1", cut=False)` | 会话内剪贴板，保留值/公式/样式 |
| | `sheet_paste(sheet=None, address="A1", mode="all")` | `mode: all/values`；同表剪切跳过目标重叠区 |
| 结构 | `sheet_insert(sheet, axis, at, count=1)` / `sheet_delete_cells(...)` | 整行/整列增删，上限 100 |
| | `sheet_add(name=None)` / `sheet_activate(name)` / `sheet_rename(old,new)` / `sheet_remove(name)` | 工作表管理；`sheet_add` 会切换为活动表 |
| 数据 | `sheet_sort(sheet, ref, key_col=1, descending=False)` | `key_col` 可传相对序号或列字母（`A`） |
| | `sheet_find(sheet, query, match_case=False)` / `sheet_replace(sheet, query, replacement, match_case=False)` | 查找 / 全表替换（公式不参与替换） |
| | `sheet_stats(sheet, ref)` | `{count, numeric, sum, avg, min, max}` |
| | `sheet_records(sheet, header_row=1)` / `sheet_from_records(records, sheet=None)` | 与邮件工作流的数据交换格式 |
| 历史 | `sheet_undo()` / `sheet_redo()` / `sheet_recalc()` | 60 步撤销栈 |
| 文件 | `sheet_open(path, fmt=None)` / `sheet_save(path, fmt=None)` | `fmt: xlsx/csv/json`；省略时按后缀推断 |
| | `sheet_export_xlsx(path)` / `sheet_import_xlsx(path)` | 显式 xlsx 通道 |
| 外部数据 | `sheet_external_info(path)` | `{path, name, sheets[{name, rows, cols}]}`；连接数据对话框用 |
| | `sheet_external_preview(path, sheet, cell_range)` | 按指定区域预览前 20 行，与 `LINK` 共用读取逻辑 |
| 自动化 | `sheet_script_list()` / `sheet_script_read(name)` / `sheet_script_save(name, content)` / `sheet_script_delete(name)` / `sheet_script_new(name)` | 表格脚本库 `data/sheet_scripts/`；保存前 `compile()` 预检 |
| | `sheet_script_run(name)` / `sheet_script_test(name)` | 对当前工作簿执行脚本 / 在临时副本上试运行（隔离 + 禁止保存） |
| 条件格式 | `sheet_cond_formats(sheet)` | v2.1：列出规则 `{id, ref, op, value, value2, style}` + 可用操作符表 |
| | `sheet_cond_format_add(sheet, ref, op, value, value2=None, style=None)` | op ∈ gt/gte/lt/lte/eq/ne/between/not_between/contains/not_contains/blank/not_blank；style ∈ {bg,color,bold,italic} |
| | `sheet_cond_format_remove(sheet, rule_id)` | 删除规则 |
| 透视表 | `sheet_pivot(sheet, ref, header_row, rows, cols, values, totals)` | v2.1：`rows=[分组列]`、`cols=列维度或空`、`values=[{col, agg}]`（agg ∈ sum/count/avg/min/max），结果写入新工作表「透视_源表名」并激活 |

**条件格式求值时机**：`Worksheet.cond_style(c,r)` 在显示时求值；`sheet_grid` 的 styles 数组返回 `display_style`（基础样式 + 条件覆盖），而 `save_xlsx` 写基础样式 + 把可映射规则导出为 Excel 原生 cellIs 规则（contains/blank 类只在应用内显示）；`load_xlsx` 读回 cellIs 规则；`.sheet.json` 往返完整保留。

### 3.14 独立窗口 API（`mail_app/sheet_window.py`）

| 方法 | 说明 |
|---|---|
| `window_info()` | `{title, workbook, sheets[]}` |
| `sheet_theme()` | 读取主应用主题/强调色/动效，独立表格窗口启动时同步；主窗口保存外观后由 `_broadcast_theme()` 实时推送 |
| `rename_workbook(name)` | 重命名当前窗口工作簿 |
| `open_sheet_window()` | 从独立窗口再开一个（回调到主 `Api.open_sheet_window`） |
| `pick_files()` / `pick_save_file(default_name)` / `pick_save_dir()` | 该窗口自己的文件对话框 |

### 3.14b 脚本编辑器独立窗口 API（`mail_app/script_editor.py`）

| 方法 | 说明 |
|---|---|
| `editor_info()` | `{kind, dir}`；kind 为 mail/sheet，dir 为脚本库目录 |
| `editor_theme()` | 读取主应用主题/强调色/动效/字号，编辑器启动时同步；主窗口切换后由 `_broadcast_theme()` 推送 `__onThemeChange` |
| `script_list()` / `script_read(name)` / `script_save(name, content)` / `script_new(name)` | 对应脚本库的增删改查（按 kind 路由到 mail 或 sheet 脚本库） |

---

## 4. 双模式服务层同构契约

`EwsService`（`mail_app/ews_service.py`）与 `OutlookBridge`（`mail_app/outlook_bridge.py`）必须保持以下同名方法：

`connected`, `connect`, `disconnect`, `folder_tree`, `quick_folders`, `resolve_folder`, `create_folder`, `get_messages`, `get_message`, `search`, `advanced_search`, `send_mail`, `reply_mail`, `forward_mail`, `mark_read`, `set_flag`, `set_categories`, `move_message`, `copy_message`, `delete_message`, `bulk_action`, `save_attachments`, `export_eml`, `message_headers`, `sender_stats`, `stats`, `mark_junk`, `get_oof`, `set_oof`

**能力差异（必须在 UI 上提示）**：

| 能力 | EWS 直连 | Outlook COM 桥接 |
|---|---|---|
| 搜索 | 服务端过滤 | DASL/Restrict 过滤 |
| OOF | 完整读写 | 不支持，给中文提示 |
| 邮件导出 | `.eml` 原文 | `.msg`（Outlook 原生） |
| 垃圾邮件 | `MarkAsJunk` | 仅移动文件夹 |
| 依赖 | 服务器可达 + 凭据 | Outlook Classic 必须保持运行 |

**COM 线程模型**：`ComWorker` 单线程 STA，所有 COM 调用经 `queue.Queue` 投递（`call(fn, timeout=90)`），避免跨单元错误。`GetActiveObject` 附着已运行会话，不自动启动 Outlook；新版 Outlook 不支持 COM，会给明确提示。`_friendly_com_error()` 映射常见 HRESULT。

---

## 5. 配置结构（`mail_app/config.py: DEFAULT_CONFIG`）

| 段 | 关键字段 | 取值 / 说明 |
|---|---|---|
| `connection` | `mode`, `setup_done` | `ews` / `outlook`；欢迎页完成标记 |
| `server` | `email`, `server`, `auth_type`, `username`, `password`, `use_keyring`, `version`, `access_type`, `verify_ssl`, `max_retries`, `request_timeout`, `tenant_id`, `client_id`, `client_secret`, `oauth_scope` | `auth_type`: `windows`(SSPI) / `ntlm` / `basic` / `digest` / `oauth_client_credentials`；`access_type`: `delegate` / `impersonation` |
| `proxy` | `mode`, `url`, `bypass_local`, `auth_follow` | `system` / `manual` / `none`；认证与邮箱身份联动 |
| `outlook` | `profile`, `store_id`, `store_name` | COM 配置文件与存储 EntryID |
| `rules` | 数组 | 规则定义，见第 6 节 |
| `automation` | `enabled`, `interval_seconds`, `folder`, `batch_size`, `unread_only`, `mark_read_after` | 默认 120 秒轮询 |
| `browser` | `headless`, `channel`, `timeout_seconds`, `retries`, `upload_wait_seconds` | v2.0 浏览器自动化；`channel: msedge/chrome/chromium` |
| `workflow` | `attachment_dir`, `export_dir`, `body_table_dir`, `table_format`, `table_name_template`, `webhook_timeout`, `allow_command_action`, `command_timeout`, `script_output_dir` | `allow_command_action` 默认 `False`（危险动作总开关）；`script_output_dir` 为自动化脚本产出目录（csv/xlsx 落盘） |
| `ui` | `theme`, `accent`, `animations`, `page_size`, `language`, `density`, `font_size`, `default_view`, `show_preview`, `nav_visibility`, `folder_prefs` | 主题 `dark/light`；强调色 6 套；`nav_visibility` 控制左侧应用显示（邮件/设置强制保留）；`folder_prefs: {id: {pinned, color}}` |
| `logging` | `debug`, `console`, `max_bytes`, `backup_count`, `memory_capacity` | 内存日志容量 3000 条 |

**配置机制**：
- `load_config()` = `_deep_merge(DEFAULT_CONFIG, config.json)`，新增默认值自动补齐
- `save_config()` 写临时文件后 `replace()`，避免半写损坏
- 密码优先存 Windows keyring（`KEYRING_SERVICE = "EWS_Outlook_Terminal"`），失败才回退明文
- `get_state()` 与 `export_settings()` 均对敏感字段脱敏

---

## 6. 规则 DSL

```json
{
  "name": "发票自动归档", "enabled": true, "priority": 10,
  "condition": { "type": "all", "conditions": [
    { "field": "subject", "operator": "regex", "value": "发票|报销|INV-" },
    { "field": "has_attachment", "operator": "is_true" }
  ]},
  "actions": [
    { "type": "save_attachments" },
    { "type": "move", "folder": "归档/发票" },
    { "type": "mark_read", "value": true },
    { "type": "stop" }
  ]
}
```

**条件节点**：`{"type": "all"|"any"|"not", "conditions":[...]}` 可嵌套；叶子 `{"field","operator","value"}`。

**字段**（含中文别名）：`subject/主题`, `sender|from|发件人`, `sender_email`, `to|收件人`, `cc|抄送`, `body|正文`, `has_attachment|attachment|附件`, `is_read|read|已读`, `importance|重要性`, `size|大小`, `folder|文件夹`, `categories|分类`, `age_days|邮件年龄`, `received_date|收件时间/发件时间`（值为本地日期 `YYYY-MM-DD`）。

**操作符**：`contains`, `not_contains`, `equals`, `not_equals`, `starts_with`, `ends_with`, `regex`, `in`, `not_in`, `gt`, `gte`, `lt`, `lte`, `is_true`, `is_false`, `exists`, `date_today`, `date_on`, `date_before`, `date_after`, `date_between`, `date_last_n_days`（日期操作符的 `value` 为 `{date, date2?, days?}`，`date_today` 无需值；前端在「触发条件」选择「收件时间」字段时自动切换日期输入控件）。

**动作类型**（`ACTION_TYPES`）：
`move`, `copy`, `delete`, `mark_read`, `flag`, `categorize`, `forward`, `reply`, `save_attachments`, `webhook`, `run_command`, `stop`。
`run_command` 支持两种形态：原生命令行（受 `workflow.allow_command_action` 总开关控制，默认禁用）与 `@script:脚本名.py`（脚本库执行，无需启用开关）。

**v2.1 原生命令执行方式（安全加固，破坏性变更）**：命令模板先用 `shlex.split` 切分为参数、再逐参数做占位符替换、最后以**参数列表 + `shell=False`** 执行——邮件主题等不可信内容整体落在单个参数内，无法注入 `&` `|` `>` 等 shell 元字符。代价：管道/重定向等 shell 特性不再支持；如需组合命令请改写为脚本。

**模板占位符**（`render_template`）：`{{subject}}`, `{{sender}}`, `{{sender_email}}`, `{{date}}`, `{{body}}`, `{{folder}}`。

**执行链**：`Api.run_rules_on_message` / `AutomationScheduler` → `rules_engine.rule_matches` → `execute_actions` → `WorkflowRunner.MessageContext.*` → `Api.svc.*`（双模式同构）→ `stop` 抛 `StopProcessing` 终止后续规则。

---

## 7. 数据表引擎（`sheet_app/`）

| 文件 | 职责 |
|---|---|
| `model.py` | `Workbook` / `Worksheet` / `Range` / `Cell`；条件格式模型与显示时求值；**v2.1 差量撤销**（cells/meta/full 三态条目）；批量写入与撤销走增量重算 |
| `formula/tokenizer.py` + `parser.py` + `engine.py` | 词法/A1 解析/依赖图与重算；循环引用检测；`&` 文本连接（v2.1 修复） |
| `formula/functions.py` | **223 个注册函数**（`@register`）+ **v2.1 LINK 多级缓存**（已打开工作簿 LRU×4 + 区间值 LRU×32，按 mtime 失效；文件缺失/竞态统一 `#REF!`） |
| `pivot.py` | v2.1 透视表生成器：行分组 × 列维度 × 值聚合（sum/count/avg/min/max），含总计行，结果落新工作表 |
| `numfmt.py` | `format_value(value, fmt)`，支持常规/整数/小数/百分比/千分位/日期与条件段 |
| `xlsx_io.py` | xlsx / csv / json 读写；样式与列宽行高往返；**v2.1 样式缓存**（相同样式共享登记）；条件格式 cellIs 往返 |
| `api.py` | `SheetApi` JS Bridge；`MAX_CELLS = 12000` 单次网格上限；粘贴剪切注销公式 + 差量撤销 |

**单元格内部结构**：`Worksheet._cells[(col,row)] = {"raw", "value", "formula"?, "style": <style_id>}`；样式 intern 到 `Workbook.styles`（样式池只增不减）。读取显示值用 `ws.display(c,r)`；显示样式用 `ws.display_style(c,r)`（含条件格式）。

**v2.1 性能要点**：
- 加载 xlsx：以 openpyxl `StyleArray` 为键缓存样式登记结果，相同样式只解析一次（万行级文件从「每格 deepcopy+repr」降为「每样式一次」）。
- 撤销重做：单格编辑/批量写入/样式/排序/粘贴为 **cells 差量条目**（只存受影响坐标）；合并/行高列宽/冻结为 meta 条目；插删行列/增删工作表仍为 full 快照。应用 cells 条目走增量重算（不再全表 rebuild）。
- 批量写入（`Range.value` / `append_rows` / `replace_all` / 粘贴）：收集变更键 → `engine.recalc(changed_keys)` 增量重算。
- 前端：表格网格为 20×60 可见窗口渲染（滚动驱动翻页 + `Ctrl+G`/名称框跳转），大文件第 61 行以后仍可达。

**扩展函数**：在 `functions.py` 中用 `@register("NAME")` 装饰函数即可；易失函数用 `@register("RAND", volatile=True)`。

**公式调用方式**：单元格值以 `=` 开头即视为公式，如 `=SUM(A1:A5)`、`=IF(B2>100,"高","低")`。

**跨文件数据连接**：`LINK(file, sheet, range)`，返回外部 xlsx 指定区域的二维表格，可直接作为 `VLOOKUP/MATCH/SUM/AVERAGE` 的参数；相对路径按当前工作簿目录解析；缓存以文件修改时间失效，多个 LINK 区间共享一次文件打开。示例：`=VLOOKUP(A2,LINK("示例_数据.xlsx","商品数据","A2:D6"),3,FALSE)`。示例文件：`data/examples/示例_数据.xlsx` 与 `data/examples/示例_测试.xlsx`。

---

## 8. 前端结构（`mail_web/`）

| 文件 | 规模 | 职责 |
|---|---|---|
| `index.html` | ~760 行 | 欢迎页 + `#app`（`#sidebar` 导航 + `#topbar` + `#views` 10 视图）+ 阅读抽屉 + `#ctx-menu` + `#modal-root` + `#toasts` |
| `app.js` | ~2500 行 | 全部交互逻辑；`VIEW_TITLES`、`S` 全局状态、`SH` 表格状态、`call/tryCall`、`toast`、`confirmModal`、`showCtxMenu` |
| `style.css` | ~900 行 | 双主题（dark/light）× 6 强调色；CSS 变量；动效；`[data-motion="off"]` 全局禁用；响应式图标尺寸 |

**视图（10）**：`dashboard`, `mail`, `search`, `compose`, `productivity`, `analytics`, `workflow`, `sheet`, `settings`, `logs`。规则引擎、工作流与自动化已合并为单一 `workflow`（自动化工作流）视图。

**自动化工作流统一模块**：`workflow` 视图以「一套自定义规则 = 一个工作流 = 一个自动化」为单一概念，取代原 `rules` / `automation` 两个导航与视图。核心界面包括：概念说明条、工作流列表（新增/编辑/删除/启停/测试/导入导出）、四步图形化编辑器（基本信息 → 触发条件 → 执行动作 → 自动运行）、引擎状态与最近一轮结果、全局默认运行参数、执行资源与动作目录。每套规则保存时都会写入 `workflow` 字段（`description / folder / interval_seconds / batch_size / unread_only / mark_read_after`）；`AutomationScheduler.run_once()` 按该字段覆盖全局默认值并逐工作流调度，`force=True`（立即运行）忽略间隔。

**全局状态 `S`**：`config/meta/connected/view/folder/folderName/page/pageSize/unreadOnly/search/messages/total/selected(Set)/reader/folderPrefs/compose/rules/logSince/logPaused/logTimer/autoTimer`。
**表格状态 `SH`**：`sheet/c/r/cols(20)/rows(60)/data/anchor`。

**关键前端函数**：`boot()`, `bootStandaloneSheet()`, `switchView()`, `refreshState()`, `loadFolders()`, `renderTree()`, `loadMessages()`, `runMailSearch()`, `loadSearchFolders()`, `applyNavVisibility()`, `loadWorkflowHub()`, `loadRules()`, `openRuleEditor()`, `loadAutomation()`, `loadWorkflow()`, `openReader()`, `showCtxMenu()`, `openPathsModal()`, `extractTablesFlow()`, `saveAttachmentsFlow()`, `loadSheet()`, `renderSheetGrid()`, `selectSheetCell()`, `startCellEdit()`, `commitSheetValue()`, `openExternalDataModal()`, `sheetClip()`, `updateSheetStatus()`。

**键盘快捷键**：
- 全局：`Esc` 关闭菜单/模态/阅读抽屉；邮件搜索框 `Enter` 搜索
- 数据表：方向键 / `Tab` 移动，`Shift+方向键` 扩展选区，双击 / `F2` / `Enter` 单元格内编辑（Enter 提交并下移、Tab 提交并右移、Esc 取消），`Delete`/`Backspace` 清除，`Ctrl+C/X/V` 复制/剪切/粘贴，`Ctrl+H` 查找替换，`Ctrl+Z/Y` 撤销/重做
- 邮件搜索：`Enter` 执行查找；可组合文件夹、标题关键字、收件/发件日期范围

**右键菜单**（共用 `#ctx-menu`）：
- 邮件行：打开 / 保存附件到指定地址 / 识别正文表格并保存 / 已读 / 未读 / 旗标 / 修改保存路径
- 文件夹行：钉住 / 取消钉住 / 6 预设背景色 / 自定义颜色 / 重置外观
- 表格单元格：复制 / 剪切 / 粘贴 / 清除 / 插入行列 / 删除行列 / 升降序 / 列宽自适应

**独立窗口模式**：URL 加 `#sheet-window` → `STANDALONE_SHEET` 为 true → `bootStandaloneSheet()` 隐藏侧栏与邮件视图、只渲染表格；该窗口 `js_api` 为 `SheetWindowApi`，**没有邮件接口**，前端不要在此模式调用邮件 API。启动时会调用 `sheet_theme()` 读取主应用外观；主窗口保存主题/强调色/动效后通过 `__onThemeChange` 实时同步到所有表格窗口。

---

## 9. 关键数据流

**A. 邮件 → 表格**
`$("#sheet-from-mail")` → `messages_to_sheet(folder, limit)` → 内部调 `get_messages` → 组装 dict 列表 → `sheet_from_records` → 前端 `loadSheet()` 刷新网格。

**B. 表格 → 邮件（批量发信）**
`$("#sheet-to-mail")` → `confirmModal` → `sheet_mail_merge(sheet, to_col, subject_col, body_col, limit, true)` → `sheet_records(header_row=1)` → 逐行 `send_mail()` → 返回 `{sent, failed, details}`。

**C. 正文表格保存**
右键 → `preview_body_tables(id, ck)` → 前端展示表格数/行列/前 3 行 → 用户确认 → `extract_body_tables(id, ck, dest, fmt, tpl, true)` → `svc.get_message(with_body=True)` → `body_tables.extract_tables` → `save_body_tables` → 结果清单模态。

**D. 设置导入导出**
导出：`pick_save_file` → `export_settings`（脱敏）→ `save_settings_file`。
导入：`pick_files` → `confirmModal` → `load_settings_file(path, true)` → `_backup_current()` → `_apply_import()`（占位符还原为当前凭据）→ `_deep_merge` → `save_config`。

**E. 自动化轮询（v2.1）**
`AutomationScheduler` 线程（15 秒基准 tick）→ 按各工作流到期时间逐个执行：分页拉取（单轮上限 10 页）→ 持久去重检查（内存缓存 + `app.db.processed` 表）→ `rule_matches` → `WorkflowRunner` 执行动作 → **成功后**写入处理记录（失败计数重试，3 次后标记 failed）→ 命中/失败推送通知中心与结果状态；断线时按指数退避自动 `svc.connect()`。

---

## 10. 测试地图（193 项）

| 文件 | 覆盖 |
|---|---|
| `test_api_smoke.py` | API 基础契约、状态结构 |
| `test_v12.py` | v1.2 连接/代理/欢迎页字段 |
| `test_features.py` | SQLite 存储、定时、稍后、跟进、退订解析 |
| `test_rules_engine.py` | 条件求值、操作符、模板、动作分派 |
| `test_body_tables.py` | 4 种表格识别、清洗、命名、xlsx/csv 保存、预览 |
| `test_sheet_api.py` | 表格 Bridge 基础：网格/编辑/样式/文件/数据交换 |
| `test_sheet_advanced.py` | 剪贴板、行列增删、排序、替换、统计、自动列宽 |
| `test_save_paths_api.py` | 路径配置、表格 Bridge（配置隔离） |
| `test_v15_features.py` | 独立窗口工作簿隔离、文件夹偏好、设置导入导出与脱敏备份 |
| `test_v16_features.py` | 主题读取、导航开关默认值、邮件批量上限、跨文件 VLOOKUP 示例与外部数据预览 |
| `test_v17_features.py` | 统一工作流导航配置、每套规则独立运行默认值、按工作流调度与间隔控制 |
| `test_v18_features.py` | 收件时间条件（今天/某天/区间/最近N天）、脚本库保存/删除/名称守卫、示例脚本转发与 `@script:` 动作分派 |
| `test_v19_features.py` | 表格脚本库：示例脚本规范化+合计、保存语法预检、名称守卫、试运行副本隔离、执行改实时工作簿、dry-run 禁止保存、ctx 读写 |
| `test_v20_features.py` | 销售台演示包：20 脚本可编译、邮件脚本运行与产出 csv/xlsx、表格脚本运行与导出、工作流命中合成邮件 |
| `test_v21_browser.py` | 浏览器自动化：配置默认值/解析、参数校验、错误格式化、脚本助手；含真实 Edge 上传集成测试（无内核时跳过） |
| `test_v22_automation.py` | v2.1 自动化可靠性：处理记录持久化与重启不重放、毒丸修复（失败不标记+重试上限）、积压分页、每工作流独立调度、断线退避、通知池 |
| `test_v23_security.py` | v2.1 命令注入修复（参数化执行/开关/引号校验）、浏览器多文件校验、跨尝试现场保留、下载校验 |
| `test_v24_sheet_perf.py` | v2.1 表格性能：差量撤销（cells/meta）、撤销增量重算、剪切公式不复活、批量写入增量重算、xlsx 样式缓存、LINK 多区间一次打开 |
| `test_v25_sheet_features.py` | v2.1 条件格式（12 种操作符/显示样式/API/xlsx 与 JSON 往返）与透视表（分组/交叉/聚合/总计/文本金额/校验） |
| `test_v26_misc.py` | v2.1 日志保存导出（含级别过滤）、通知中心 API、搜索子文件夹参数透传 |

**测试约定**：所有涉及 `config` 的测试用 `patch.object(cfgmod, "CONFIG_PATH", tmp_path)` 隔离，**不要污染真实 `data/config.json`**。

---

## 11. 调试手册

**日志**：`logs/app.log`（INFO 以上）、`logs/debug.log`（DEBUG，含 EWS SOAP 报文）；前端 `console.error` 经 `log_js_error` 回传。

**冒烟自检**：
```bash
.venv\Scripts\python.exe mail_app\main.py --smoke --smoke-wait 10
```
预期日志：
```
前端页面：...\mail_web\index.html
独立数据表窗口自检: {'ok': True, 'data': {'index': 1, ...}}
子窗口工作簿隔离: True / 主窗口A1=''
子窗口界面自检: {"standalone":true,"grid":true,"sidebarHidden":true,"stage":"standalone-done"}
界面自检: {"views":10,"navItems":10,"workflowHub":true,"conceptNodes":3,"bridge":true,"appVisible":true}
```

**首次桥接耗时**：pywebview 首次 `get_state` 约需 8–10 秒，期间停在启动画面属正常，非死锁。

**常见错误速查**：

| 现象 | 根因 / 处理 |
|---|---|
| `Api._notify() missing ... 'message'` | 表格侧误调用邮件版 `_notify`；改用 `_sheet_notify` |
| `module 'body_tables' not found` | 导入方式不符；入口把 `mail_app` 加入 `sys.path`，扁平 `import body_tables` |
| 表格写入无反应但无报错 | 检查 `@guard` 是否吞异常；看 `logs/app.log` 的「操作失败 [xxx]」 |
| 返回 `{"ok":True,"data":{"ok":True,...}}` | 在 guard 方法内调用了另一个 guard 方法，取 `["data"]` 或直接复制实现 |
| 路径按钮过宽/输入框过窄 | `.path-row` 被重复定义；必须用 flex + `input{flex:1;min-width:0}` + `btn{flex:0 0 auto}` |
| 找不到 `index.html` | `config.WEB_DIR` 用 `_resolve_web_dir()` 探测 `mail_web`/`web`；启动自检会明确报错 |
| Outlook COM 报错 | 必须 Outlook Classic 且已运行；新版 Outlook 不支持 COM；EntryID 重启后可能失效需重新探测 |

---

## 12. 扩展指南

**新增邮件 API**：在 `mail_app/api.py` 加 `@guard` 方法 → 若涉及邮件操作，同时在 `EwsService` 与 `OutlookBridge` 实现同名方法 → 前端 `tryCall("method", ...)` → 更新本文档第 3 节与测试。

**新增表格 API**：在 `sheet_app/api.py` 的 `SheetApi` 加 `@guard` 方法；如需文件对话框，只在 `SheetWindowApi` / `Api` 层实现（保持 `SheetApi` 可独立单测）。

**新增视图**：`index.html` 加 `<div class="view" id="view-xxx">` + `<button class="nav-item" data-view="xxx">` → `app.js` 的 `VIEW_TITLES` 注册 → `switchView()` 加加载钩子 → 更新 README 视图清单。

**新增规则动作**：`rules_engine.ACTION_TYPES` + `ACTION_LABELS` + `_dispatch()` 分支 → `WorkflowRunner.MessageContext` 实现 → 双模式服务层支持。

**新增公式**：`sheet_app/formula/functions.py` 用 `@register("NAME")` 装饰。

**新增表格自动化脚本**：脚本统一放 `data/sheet_scripts/`；在 `sheet_app/scripts.py` 维护 `run_script/list_scripts/...`，脚本命名空间注入 `wb` / `sheet` / `api` / `ctx`（`SheetCtx`）/ `args`，`entry(ctx)` 为入口，`print` 输出进执行结果；新增 `SheetApi.sheet_script_*` 桥接方法；前端在 `#sheet-scripts-body` 面板维护列表与编辑器。

**浏览器自动化（v2.0）**：核心在 `mail_app/browser.py`（`BrowserAutomation` 封装 Playwright 同步 API，`ScriptBrowser` 供脚本调用）；配置在 `config.browser`；`Api` 暴露 `browser_*` 桥接；脚本命名空间注入 `browser`；侧栏视图 `#view-browser`。选择器用 Playwright 语法（CSS / `xpath=` / `text=`）。

**新增设置项**：`config.DEFAULT_CONFIG` 加默认值 → `get_state()` 自动带出 → 设置页表单 + 保存调用 `save_settings` → 若需导入导出，确认其位于已知配置段内。

**修改后必做**：`node --check mail_web/app.js` → `compileall` → `unittest discover -s tests` → `--smoke` 真实窗口 → 同步更新本文档与 `README.md`。

---

## 13. 约定与历史坑（务必遵守）

1. **不要覆盖继承链上的同名方法**：`Api(SheetApi)` 曾因 `_notify` 覆盖导致全表写入失败。
2. **`@guard` 方法之间不要嵌套调用后直接返回**，避免双层包装。
3. **COM 调用只在 `ComWorker` 的 STA 线程执行**，不要在主线程直接访问 `win32com` 对象。
4. **危险动作必须显式确认**：`extract_body_tables(confirmed=True)`、`sheet_mail_merge(confirm=True)`、`import_settings(confirm=True)`、`run_command` 受总开关控制。
5. **配置深合并**：新增默认值放 `DEFAULT_CONFIG`，不要假设用户 `config.json` 已有该字段。
6. **测试隔离配置路径**，不要写真实 `data/config.json`。
7. **多窗口引用必须保存在 `Api._sheet_windows`**，否则窗口对象被 GC。
8. **CSS 类名复用要检查重复定义**：`.path-row` 曾被定义两次造成布局 bug。
9. **所有用户可见错误用中文**，技术细节进 `logs/debug.log`。
10. **文档与代码同步**：本文件是 AI 接手项目的唯一技术真相源，改代码后必须更新。
