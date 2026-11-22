# -*- coding: utf-8 -*-
"""销售台自动化演示包：20 份脚本 + 测试数据 + 测试邮件 + 工作流。

用法：
    python -m mail_app.seed_automation            # 安装脚本 + 测试数据 + 工作流
    python -m mail_app.seed_automation --send     # 额外真实发送测试邮件（需已连接）

脚本分两类：
  - 邮件脚本（data/scripts/）：入口 entry(ctx, mails)，处理附件与正文。
  - 表格脚本（data/sheet_scripts/）：入口 entry(ctx)，处理当前工作簿。
脚本运行期注入 OUTPUT_DIR（产出目录）与 ATTACH_DIR（附件目录，仅邮件）。
"""
from __future__ import annotations

import csv
import json
import sys
import textwrap
from datetime import datetime
from pathlib import Path

APP_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = APP_DIR / "data"
TEST_DATA_DIR = DATA_DIR / "test_data"
OUTPUT_DIR = DATA_DIR / "outputs"


# ============================================================ 邮件脚本（10）
MAIL_SCRIPTS = {
"邮件_保存附件.py": '''
"""保存命中邮件的全部附件到附件目录，并把清单写入 OUTPUT_DIR。"""
import os, json
from pathlib import Path

def entry(ctx, mails):
    saved = []
    for m in mails:
        # ctx.save_attachments() 会把附件落到 ATTACH_DIR
        ctx.save_attachments()
        saved.append(m.get("subject", ""))
    out = Path(OUTPUT_DIR) / f"附件清单_{datetime.now():%Y%m%d_%H%M%S}.json"
    out.write_text(json.dumps({"mails": saved, "attach_dir": ATTACH_DIR}, ensure_ascii=False, indent=2), encoding="utf-8")
    ctx.log(f"已保存附件，清单写入 {out.name}")
''',
"邮件_CSV转Excel.py": '''
"""把附件目录里的 .csv 逐个转成 .xlsx，输出到 OUTPUT_DIR。"""
import glob, csv, os
from openpyxl import Workbook
from pathlib import Path

def entry(ctx, mails):
    files = sorted(glob.glob(os.path.join(ATTACH_DIR, "*.csv")))
    made = []
    for f in files:
        out = Path(OUTPUT_DIR) / (Path(f).stem + ".xlsx")
        wb = Workbook(); ws = wb.active
        with open(f, newline="", encoding="utf-8-sig", errors="replace") as fh:
            for row in csv.reader(fh):
                ws.append(row)
        wb.save(out)
        made.append(out.name)
    ctx.log(f"转换 {len(made)} 个 CSV → XLSX：" + ", ".join(made))
''',
"邮件_XLSX汇总.py": '''
"""把附件目录里所有 .xlsx/.csv 追加汇总成一个 汇总.xlsx，输出到 OUTPUT_DIR。"""
import glob, csv, os
from openpyxl import Workbook, load_workbook
from pathlib import Path

def entry(ctx, mails):
    out = Path(OUTPUT_DIR) / f"汇总_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    wb = Workbook(); ws = wb.active; ws.title = "汇总"
    n = 0
    for f in sorted(glob.glob(os.path.join(ATTACH_DIR, "*.xlsx")) +
                    glob.glob(os.path.join(ATTACH_DIR, "*.csv"))):
        if f.lower().endswith(".csv"):
            with open(f, newline="", encoding="utf-8-sig", errors="replace") as fh:
                for row in csv.reader(fh):
                    ws.append(row); n += 1
        else:
            src = load_workbook(f, data_only=True)
            for sh in src.worksheets:
                for row in sh.iter_rows(values_only=True):
                    ws.append(list(row)); n += 1
    wb.save(out)
    ctx.log(f"汇总 {n} 行 → {out.name}")
''',
"邮件_正文表格提取.py": '''
"""从正文中提取 Markdown 管道表格，转成 CSV 输出到 OUTPUT_DIR。"""
import re, csv, os
from pathlib import Path

def entry(ctx, mails):
    total = 0
    for m in mails:
        body = m.get("body") or ""
        # 匹配形如 | a | b | 的行，跳过 |---|---| 分隔行
        rows = []
        for line in body.splitlines():
            if line.strip().startswith("|") and "|" in line:
                cells = [c.strip() for c in line.strip().strip("|").split("|")]
                if all(re.fullmatch(r":?-{2,}:?", c) for c in cells if c):
                    continue
                rows.append(cells)
        if not rows:
            continue
        out = Path(OUTPUT_DIR) / f"正文表格_{m.get('subject','') or '无主题'}_{datetime.now():%H%M%S}.csv"
        with open(out, "w", newline="", encoding="utf-8-sig") as fh:
            csv.writer(fh).writerows(rows)
        total += len(rows)
        ctx.log(f"提取 {len(rows)} 行 → {out.name}")
    if not total:
        ctx.log("未在正文中发现表格")
''',
"邮件_自动回执.py": '''
"""向每封命中邮件的发件人自动回复一封处理回执。"""
def entry(ctx, mails):
    for m in mails:
        sender = m.get("sender") or m.get("sender_email") or "发件人"
        subj = m.get("subject") or "(无主题)"
        ctx.reply(f"已收到您的邮件「{subj}」，销售台正在处理中，稍后回复。", html=False)
        ctx.log(f"已回执：{sender}")
''',
"邮件_关键词分类.py": '''
"""按主题关键词给邮件打分类标签（发票/报价/合同/其他）。"""
RULES = {"发票": "发票", "报价": "报价", "合同": "合同", "询价": "询价"}

def entry(ctx, mails):
    for m in mails:
        subj = m.get("subject") or ""
        cat = next((v for k, v in RULES.items() if k in subj), "其他")
        ctx.categorize([cat], mode="append")
        ctx.log(f"「{subj}」→ 分类 {cat}")
''',
"邮件_金额汇总.py": '''
"""扫描正文中的金额（¥/￥/$ 后跟数字），求和后写 CSV 到 OUTPUT_DIR。"""
import re, csv
from pathlib import Path

def entry(ctx, mails):
    total = 0.0; rows = []
    for m in mails:
        body = m.get("body") or ""
        for amount in re.findall(r"[¥￥$]\\s*(\\d+(?:,\\d{3})*(?:\\.\\d+)?)", body):
            val = float(amount.replace(",", ""))
            total += val
            rows.append([m.get("subject"), amount, val])
    if rows:
        out = Path(OUTPUT_DIR) / f"金额汇总_{datetime.now():%Y%m%d_%H%M%S}.csv"
        with open(out, "w", newline="", encoding="utf-8-sig") as fh:
            w = csv.writer(fh); w.writerow(["主题", "原始金额", "数值"])
            w.writerows(rows); w.writerow(["合计", "", round(total, 2)])
        ctx.log(f"金额合计 {round(total,2)} → {out.name}")
    else:
        ctx.log("正文中未发现金额")
''',
"邮件_日报汇总.py": '''
"""把命中邮件的主题/发件人/时间汇总成日报 CSV 到 OUTPUT_DIR。"""
import csv
from pathlib import Path

def entry(ctx, mails):
    out = Path(OUTPUT_DIR) / f"日报_{datetime.now():%Y%m%d}.csv"
    with open(out, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh); w.writerow(["时间", "发件人", "主题"])
        for m in mails:
            w.writerow([str(m.get("ts") or "")[:19], m.get("sender_email") or "", m.get("subject") or ""])
    ctx.log(f"日报已生成：{out.name}（{len(mails)} 封）")
''',
"邮件_移动归档.py": '''
"""按主题关键词把邮件移动到归档文件夹（归档/发票、归档/报价…），文件夹不存在时自动创建。"""
def entry(ctx, mails):
    for m in mails:
        subj = m.get("subject") or ""
        if "发票" in subj:
            folder = "归档/发票"
        elif "报价" in subj or "询价" in subj:
            folder = "归档/报价"
        else:
            folder = "归档/其他"
        ctx.ensure_folder(folder)
        ctx.move_to_folder(folder)
        ctx.log(f"「{subj}」→ {folder}")
''',
"邮件_转发汇总.py": '''
"""把命中邮件合并成一份汇总正文，转发给指定收件人（默认发给自己）。"""
def entry(ctx, mails):
    lines = [f"- {m.get('subject') or '(无主题)'}（来自 {m.get('sender_email') or '未知'}）" for m in mails]
    body = "今日命中邮件汇总：\\n\\n" + "\\n".join(lines)
    to = [me] if me else []
    if to:
        ctx.forward(to)
        ctx.log(f"已转发汇总给 {me}（{len(mails)} 封）")
    else:
        ctx.log("未配置收件人，跳过转发")
''',
"邮件_处理并上传.py": '''
"""端到端示例：收邮件 → 保存附件 → 处理 xlsx → 生成 CSV → 浏览器上传 → 提交。

依赖全局：ATTACH_DIR（附件目录）、OUTPUT_DIR（产出目录）、browser（浏览器助手）。
选择器可用 CSS / xpath= / text= 等 Playwright 语法；下面默认指向 data/test_web/upload.html。
"""
import glob, os, csv
from openpyxl import load_workbook
from pathlib import Path

# —— 目标网页与选择器（改成你自己的网站即可）——
TARGET_URL = ""                 # 留空则用内置测试页 data/test_web/upload.html
UPLOAD_SELECTOR = "#fileInput"  # 上传文件按钮（input[type=file] 或点击弹出选择框的元素）
CONFIRM_SELECTOR = "#submitBtn" # 确认提交按钮
WAIT_SELECTOR = '#status[data-state="ready"]'  # 上传完成后的等待标志（可选）
RESULT_SELECTOR = "#status"     # 提交后读取结果文本的元素（可选）

def entry(ctx, mails):
    # 1) 保存附件到 ATTACH_DIR
    for m in mails:
        ctx.save_attachments()

    # 2) 读取最近一个 xlsx，生成 CSV
    xlsx_files = sorted(glob.glob(os.path.join(ATTACH_DIR, "*.xlsx")))
    if not xlsx_files:
        ctx.log("未找到 xlsx 附件，跳过上传"); return
    src = xlsx_files[-1]
    wb = load_workbook(src, data_only=True)
    ws = wb.active
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    csv_path = Path(OUTPUT_DIR) / f"上传_{datetime.now():%Y%m%d_%H%M%S}.csv"
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as fh:
        csv.writer(fh).writerows(rows)
    ctx.log(f"已处理 xlsx 并生成 CSV：{csv_path.name}")

    # 3) 打开网页 → 上传 → 提交
    if browser is None:
        ctx.log("浏览器自动化不可用（未安装 Playwright / 浏览器内核）"); return
    url = TARGET_URL or ("file:///" + (Path(OUTPUT_DIR).parent / "test_web" / "upload.html").as_posix())
    r = browser.upload(url, UPLOAD_SELECTOR, str(csv_path),
                       confirm_selector=CONFIRM_SELECTOR,
                       wait_selector=WAIT_SELECTOR, result_selector=RESULT_SELECTOR)
    ctx.log(r.get("message", "上传完成") if r.get("ok") else "上传失败")
    if not r.get("ok"):
        raise RuntimeError(r.get("message", "浏览器上传失败"))
''',
}

# ============================================================ 表格脚本（10）
SHEET_SCRIPTS = {
"表格_去重.py": '''
"""按整行去重当前工作表，保留首次出现。"""
def entry(ctx):
    ws = ctx.sheet()
    seen, kept = set(), 0
    for r in range(ws.max_row(), 0, -1):
        row = tuple(ws.cell(c, r).value for c in range(1, ws.max_col() + 1))
        key = repr(row)
        if key in seen:
            ws.delete_rows(r, 1)
        else:
            seen.add(key); kept += 1
    ctx.log(f"去重后保留 {kept} 行")
''',
"表格_金额格式.py": '''
"""把工作表中所有数值单元格格式化为两位小数。"""
def entry(ctx):
    ws = ctx.sheet()
    n = 0
    for r in range(1, ws.max_row() + 1):
        for c in range(1, ws.max_col() + 1):
            v = ws.cell(c, r).value
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                ws.cell(c, r).number_format = "0.00"; n += 1
    ctx.log(f"已格式化 {n} 个数值单元格")
''',
"表格_透视汇总.py": '''
"""按第一列分组、对第二列求和，结果写入新工作表「汇总」。"""
def entry(ctx):
    ws = ctx.sheet()
    agg = {}
    for r in range(2, ws.max_row() + 1):
        k = ws.cell(1, r).value
        v = ws.cell(2, r).value
        try: agg[k] = agg.get(k, 0) + float(v)
        except (TypeError, ValueError): pass
    name = "汇总"
    if name not in ctx.sheets():
        ctx.wb.add_sheet(name)
    out = ctx.sheet(name)
    out.range("A1:B1").value = ["分组", "合计"]
    for i, (k, v) in enumerate(agg.items(), start=2):
        out.range(f"A{i}:B{i}").value = [k, round(v, 2)]
    ctx.log(f"透视汇总 {len(agg)} 组 → 工作表「汇总」")
''',
"表格_导出CSV.py": '''
"""把当前工作表导出为 CSV，保存到 OUTPUT_DIR。"""
import csv
from pathlib import Path

def entry(ctx):
    ws = ctx.sheet()
    out = Path(OUTPUT_DIR) / f"{ws.name}_{datetime.now():%Y%m%d_%H%M%S}.csv"
    with open(out, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        for r in range(1, ws.max_row() + 1):
            w.writerow([ws.cell(c, r).value for c in range(1, ws.max_col() + 1)])
    ctx.log(f"已导出 CSV：{out.name}")
''',
"表格_导出XLSX.py": '''
"""把整个工作簿导出为 XLSX，保存到 OUTPUT_DIR。"""
from pathlib import Path

def entry(ctx):
    name = ctx.wb.name or "工作簿"
    out = Path(OUTPUT_DIR) / f"{name}_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    ctx.save(str(out))
    ctx.log(f"已导出 XLSX：{out.name}")
''',
"表格_清洗文本.py": '''
"""清洗所有文本单元格：去首尾空格、统一全角空格、去货币符号。"""
def entry(ctx):
    ws = ctx.sheet(); n = 0
    for r in range(1, ws.max_row() + 1):
        for c in range(1, ws.max_col() + 1):
            v = ws.cell(c, r).value
            if isinstance(v, str):
                clean = v.replace("\\u3000", " ").replace("￥", "").replace("¥", "").strip()
                if clean != v:
                    ws.cell(c, r).value = clean; n += 1
    ctx.log(f"已清洗 {n} 个文本单元格")
''',
"表格_合并工作表.py": '''
"""把工作簿所有工作表纵向合并到新工作表「合并」。"""
def entry(ctx):
    name = "合并"
    if name in ctx.sheets():
        ctx.wb.remove_sheet(name)
    ctx.wb.add_sheet(name)
    dest = ctx.sheet(name)
    dr = 1
    for sname in ctx.sheets():
        if sname == name: continue
        src = ctx.sheet(sname)
        for r in range(1, src.max_row() + 1):
            row = [src.cell(c, r).value for c in range(1, src.max_col() + 1)]
            dest.range(1, dr, len(row), dr).value = row
            dr += 1
    ctx.log(f"已合并到「{name}」，共 {dr - 1} 行")
''',
"表格_新增计算列.py": '''
"""在末列之后新增「合计」列：=第2列 × 第3列（数量×单价）。"""
def entry(ctx):
    ws = ctx.sheet()
    col = ws.max_col() + 1
    ws.cell(col, 1).value = "合计"
    for r in range(2, ws.max_row() + 1):
        ws.cell(col, r).value = f"=B{r}*C{r}"
    ctx.log(f"已新增「合计」公式列")
''',
"表格_筛选导出.py": '''
"""筛选出包含关键词的行，导出为 CSV 到 OUTPUT_DIR。"""
import csv
from pathlib import Path

def entry(ctx):
    ws = ctx.sheet()
    kw = (args.get("keyword") if isinstance(args, dict) else None) or "报价"
    hits = 0
    out = Path(OUTPUT_DIR) / f"筛选_{datetime.now():%Y%m%d_%H%M%S}.csv"
    with open(out, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        for r in range(1, ws.max_row() + 1):
            row = [ws.cell(c, r).value for c in range(1, ws.max_col() + 1)]
            if r == 1 or any(kw in str(v) for v in row):
                w.writerow(row); hits += 1
    ctx.log(f"按「{kw}」筛选出 {hits} 行 → {out.name}")
''',
"表格_转置.py": '''
"""转置当前工作表，结果写入新工作表「转置」。"""
def entry(ctx):
    ws = ctx.sheet()
    grid = ws.range(1, 1, ws.max_col(), ws.max_row()).value
    if grid and isinstance(grid[0], list):
        data = grid
    else:
        data = [grid]
    name = "转置"
    if name in ctx.sheets():
        ctx.wb.remove_sheet(name)
    ctx.wb.add_sheet(name)
    out = ctx.sheet(name)
    rows = len(data); cols = len(data[0]) if data else 0
    for r in range(rows):
        for c in range(cols):
            out.cell(c + 1, r + 1).value = data[r][c]
    ctx.log(f"已转置（{rows}×{cols} → {cols}×{rows}）到「转置」")
''',
}


# ============================================================ 工作流
def _mk_rule(name, priority, field, op, value, actions, desc):
    import uuid
    return {
        "id": uuid.uuid4().hex[:12], "name": name, "enabled": True, "priority": priority,
        "condition": {"type": "all", "conditions": [{"field": field, "operator": op, "value": value}]},
        "actions": actions,
        "workflow": {"description": desc, "folder": "inbox", "interval_seconds": 120,
                     "batch_size": 50, "unread_only": True, "mark_read_after": False},
    }


def build_workflows():
    return [
        _mk_rule("测试_保存所有附件", 10, "has_attachment", "is_true", True,
                 [{"type": "save_attachments"}, {"type": "run_command", "command": "@script:邮件_保存附件.py"}],
                 "命中带附件的邮件：保存附件并生成清单"),
        _mk_rule("测试_CSV转Excel", 11, "subject", "contains", "csv",
                 [{"type": "save_attachments"}, {"type": "run_command", "command": "@script:邮件_CSV转Excel.py"}],
                 "主题含 csv：把 csv 附件转成 xlsx"),
        _mk_rule("测试_XLSX汇总", 12, "subject", "contains", "xlsx",
                 [{"type": "save_attachments"}, {"type": "run_command", "command": "@script:邮件_XLSX汇总.py"}],
                 "主题含 xlsx：汇总附件为一张表"),
        _mk_rule("测试_正文表格提取", 13, "subject", "contains", "表格",
                 [{"type": "run_command", "command": "@script:邮件_正文表格提取.py"}],
                 "主题含 表格：从正文提取表格并转 csv"),
        _mk_rule("测试_金额汇总", 14, "subject", "contains", "报价",
                 [{"type": "run_command", "command": "@script:邮件_金额汇总.py"}],
                 "主题含 报价：汇总正文金额"),
        _mk_rule("测试_关键词分类归档", 15, "subject", "contains", "询价",
                 [{"type": "run_command", "command": "@script:邮件_关键词分类.py"},
                  {"type": "run_command", "command": "@script:邮件_移动归档.py"}],
                 "主题含 询价：打分类并归档"),
        _mk_rule("测试_生成CSV并上传", 16, "subject", "contains", "上传测试",
                 [{"type": "run_command", "command": "@script:邮件_处理并上传.py"}],
                 "主题含 上传测试：处理附件生成 CSV 并上传网页提交"),
    ]


# ============================================================ 测试数据 / 邮件
def make_test_data() -> dict:
    """生成测试 xlsx / csv，返回其路径。"""
    from openpyxl import Workbook
    TEST_DATA_DIR.mkdir(parents=True, exist_ok=True)

    xlsx_path = TEST_DATA_DIR / "询价单.xlsx"
    wb = Workbook(); ws = wb.active; ws.title = "询价"
    ws.append(["产品", "金额", "备注"])
    for row in [["EURUSD", 1.085, "即期"], ["XAUUSD", 2345.6, "黄金"], ["GBPUSD", 1.2705, "即期"]]:
        ws.append(row)
    wb.save(xlsx_path)

    csv_path = TEST_DATA_DIR / "客户名单.csv"
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        w.writerow(["客户", "金额"])
        for row in [["客户A", 12000], ["客户B", 8800], ["客户C", 15600]]:
            w.writerow(row)
    return {"xlsx": str(xlsx_path), "csv": str(csv_path)}


def make_test_emails() -> list:
    """返回 4 封合成测试邮件（离线测试用）。"""
    from openpyxl import Workbook
    now = datetime.now().isoformat()
    return [
        {"id": "t1", "subject": "报价 请审核", "sender": "客户A", "sender_email": "custA@contoso.com",
         "ts": now, "body": "报价如下：\\n| 产品 | 金额 |\\n| --- | --- |\\n| EURUSD | 1.08 |\\n合计 ¥12345.67",
         "folder": "inbox", "has_attachment": False, "is_read": False, "importance": "Normal", "categories": []},
        {"id": "t2", "subject": "询价单 xlsx 附件", "sender": "客户B", "sender_email": "custB@contoso.com",
         "ts": now, "body": "见附件。", "folder": "inbox", "has_attachment": True,
         "is_read": False, "importance": "Normal", "categories": []},
        {"id": "t3", "subject": "客户名单 csv 附件", "sender": "客户C", "sender_email": "custC@contoso.com",
         "ts": now, "body": "见附件。", "folder": "inbox", "has_attachment": True,
         "is_read": False, "importance": "Normal", "categories": []},
        {"id": "t4", "subject": "数据表格 汇总", "sender": "客户D", "sender_email": "custD@contoso.com",
         "ts": now, "body": "| 列A | 列B |\\n| --- | --- |\\n| 1 | 2 |\\n| 3 | 4 |",
         "folder": "inbox", "has_attachment": False, "is_read": False, "importance": "Normal", "categories": []},
    ]


def send_test_emails(api) -> list:
    """真实发送测试邮件给自己（需已连接）。附件取自 data/test_data。"""
    make_test_data()
    me = getattr(getattr(api, "svc", None), "connected_email", "") or ""
    if not me:
        raise RuntimeError("尚未连接服务器，无法发送测试邮件")
    items = make_test_emails()
    payloads = [
        {"to": [me], "subject": items[0]["subject"], "body": items[0]["body"]},
        {"to": [me], "subject": items[1]["subject"], "body": items[1]["body"],
         "attachments": [str(TEST_DATA_DIR / "询价单.xlsx")]},
        {"to": [me], "subject": items[2]["subject"], "body": items[2]["body"],
         "attachments": [str(TEST_DATA_DIR / "客户名单.csv")]},
        {"to": [me], "subject": items[3]["subject"], "body": items[3]["body"]},
    ]
    results = []
    for p in payloads:
        results.append(api.send_mail(p))
    return results


def send_upload_test_email(api) -> dict:
    """发送 1 封「上传测试」邮件给自己，附询价单.xlsx，供端到端浏览器上传验证。"""
    make_test_data()
    me = getattr(getattr(api, "svc", None), "connected_email", "") or ""
    if not me:
        raise RuntimeError("尚未连接服务器，无法发送测试邮件")
    payload = {
        "to": [me], "subject": "上传测试 xlsx 附件",
        "body": "请处理附件中的询价单，生成 CSV 并上传到指定网页。",
        "attachments": [str(TEST_DATA_DIR / "询价单.xlsx")],
    }
    return api.send_mail(payload)


# ============================================================ 安装
def install_scripts() -> dict:
    import scripts as mail_lib
    import sheet_app.scripts as sheet_lib
    mail_lib.ensure_dir(); sheet_lib.ensure_dir()
    for name, content in MAIL_SCRIPTS.items():
        (mail_lib.SCRIPTS_DIR / name).write_text(textwrap.dedent(content).strip() + "\n", encoding="utf-8")
    for name, content in SHEET_SCRIPTS.items():
        (sheet_lib.SCRIPTS_DIR / name).write_text(textwrap.dedent(content).strip() + "\n", encoding="utf-8")
    return {"mail": len(MAIL_SCRIPTS), "sheet": len(SHEET_SCRIPTS)}


def install_workflows() -> int:
    import config as cfgmod
    cfg = cfgmod.load_config()
    rules = cfg.setdefault("rules", [])
    by_name = {r.get("name"): r for r in rules}
    added = 0
    for rule in build_workflows():
        if rule["name"] in by_name:
            # 自愈：确保演示工作流处于启用状态且结构最新
            by_name[rule["name"]].update(rule)
        else:
            rules.append(rule)
            added += 1
    cfgmod.save_config(cfg)
    return added


def run():
    import config as cfgmod
    cfgmod.ensure_dirs()
    data = make_test_data()
    counts = install_scripts()
    n_wf = install_workflows()
    print(f"脚本已安装：邮件 {counts['mail']} 份，表格 {counts['sheet']} 份")
    print(f"测试数据：{data['xlsx']}\n          {data['csv']}")
    print(f"工作流新增 {n_wf} 套；产出目录 {OUTPUT_DIR}")


if __name__ == "__main__":
    sys.path.insert(0, str(APP_DIR))
    sys.path.insert(0, str(APP_DIR / "mail_app"))
    run()
    if "--send" in sys.argv:
        from api import Api
        print("发送结果：", send_test_emails(Api()))
