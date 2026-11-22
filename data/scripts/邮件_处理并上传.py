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
