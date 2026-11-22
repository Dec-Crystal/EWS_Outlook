# -*- coding: utf-8 -*-
"""销售台自动化端到端演示：连接 Outlook → 真实发测试邮件给自己 → 跑工作流 → 校验产出。

用法：python -m mail_app.e2e_demo
"""
from __future__ import annotations

import sys
import time
from pathlib import Path

APP_DIR = Path(__file__).resolve().parent.parent
for _p in (str(APP_DIR), str(APP_DIR / "mail_app")):
    if _p not in sys.path:
        sys.path.insert(0, _p)

import config as cfgmod  # noqa: E402
import seed_automation as seed  # noqa: E402


def main():
    from api import Api  # noqa: PLC0415
    cfgmod.ensure_dirs()
    api = Api()

    print("=" * 60)
    print("[1/4] 连接 Outlook …")
    info = api.connect()  # @guard 包装，返回 {ok, data}
    info = info.get("data", info) if isinstance(info, dict) else info
    print(f"    已连接：{info.get('email')}（{info.get('store_name')}）")
    print(f"    收件箱：总数 {info.get('inbox_total')}，未读 {info.get('inbox_unread')}")

    print("[2/4] 发送 4 封测试邮件给自己 …")
    results = seed.send_test_emails(api)
    for i, r in enumerate(results, 1):
        d = r.get("data", r) if isinstance(r, dict) else r
        print(f"    邮件 {i}：{'✓' if d.get('sent') else '✗'} {d.get('subject')}")
    print("    等待邮件投递到收件箱（5s）…")
    time.sleep(5)

    print("[3/4] 运行自动化工作流（立即扫描一次）…")
    res = api.run_automation_now()
    data = res.get("data", res) if isinstance(res, dict) else res
    print(f"    扫描 {data.get('scanned', 0)} 封，命中 {data.get('matched', 0)} 封")
    for d in data.get("details", []):
        print(f"    - 命中工作流「{d.get('workflow')}」→ 邮件「{d.get('subject')}」")

    print("[4/4] 校验产出文件 …")
    out = Path(cfgmod.load_config()["workflow"].get("script_output_dir") or (APP_DIR / "data" / "outputs"))
    files = sorted(out.glob("*")) if out.is_dir() else []
    if files:
        print(f"    产出目录 {out}：")
        for f in files:
            print(f"      - {f.name}（{f.stat().st_size} 字节）")
    else:
        print(f"    产出目录 {out} 暂无文件（可能脚本未命中/未落盘）")

    api.disconnect()
    print("=" * 60)
    print("完成。")
    return data


if __name__ == "__main__":
    main()
