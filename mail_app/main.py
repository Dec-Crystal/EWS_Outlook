# -*- coding: utf-8 -*-
"""EWS Outlook 智能邮件终端 — 程序入口。

用法：
    python app/main.py            正常启动（pywebview 桌面窗口）
    python app/main.py --smoke    启动冒烟测试：加载窗口数秒后自动退出
    python app/main.py --debug    强制开启调试日志
"""
from __future__ import annotations

import argparse
import logging
import sys
import threading
import time
from pathlib import Path

APP_DIR = Path(__file__).resolve().parent
ROOT_DIR = APP_DIR.parent  # 供 sheet_app 等兄弟模块导入
for _p in (str(ROOT_DIR), str(APP_DIR)):
    if _p not in sys.path:
        sys.path.insert(0, _p)

import config as cfgmod            # noqa: E402
import logging_setup               # noqa: E402
from api import Api                # noqa: E402

log = logging.getLogger("ews_terminal.main")


def parse_args():
    parser = argparse.ArgumentParser(description="EWS Outlook 智能邮件终端")
    parser.add_argument("--smoke", action="store_true", help="冒烟测试：启动后自动退出")
    parser.add_argument("--smoke-wait", type=float, default=4.0, help="冒烟测试窗口保持秒数")
    parser.add_argument("--debug", action="store_true", help="开启调试日志")
    parser.add_argument("--no-window", action="store_true", help="仅初始化后端（测试用）")
    return parser.parse_args()


def build_window(api: Api, cfg: dict):
    import webview

    ui = cfg["ui"]
    index_html = cfgmod.WEB_DIR / "index.html"
    if not index_html.is_file():
        raise FileNotFoundError(
            f"找不到前端页面：{index_html}（请确认 mail_web/index.html 存在）")
    log.info("前端页面：%s", index_html)
    window = webview.create_window(
        title="EWS Outlook 智能邮件终端",
        url=str(index_html),
        js_api=api,
        width=1440, height=900,
        min_size=(1100, 720),
        background_color="#0b1020" if ui.get("theme") == "dark" else "#f4f6fb",
        text_select=True,
    )
    api.bind_window(window)
    return window


def on_loaded(api: Api, cfg: dict):
    """页面加载完成后的初始化：应用网络配置、按模式自动恢复连接/自动化。"""
    api.features.start()
    try:
        import net_setup
        net_setup.apply_network(cfg)
    except Exception as exc:
        log.warning("应用代理配置失败：%s", exc)
    mode = cfg.get("connection", {}).get("mode", "ews")
    if mode == "outlook":
        if cfg.get("outlook", {}).get("store_id"):
            try:
                api.connect()
            except Exception as exc:
                log.warning("启动自动桥接 Outlook 失败（请确认 Outlook 已打开）：%s", exc)
    else:
        scfg = cfg["server"]
        ready = scfg.get("email") and (
            scfg.get("auth_type") == "windows" or scfg.get("server")
            or scfg.get("auth_type", "").startswith("oauth"))
        if ready:
            try:
                api.connect()
            except Exception as exc:
                log.warning("启动自动连接失败（可在设置中手动连接）：%s", exc)
    if cfg["automation"].get("enabled") and api.svc.connected:
        try:
            api.scheduler.start()
        except Exception as exc:
            log.warning("启动自动恢复自动化失败：%s", exc)


def main():
    args = parse_args()
    cfg = cfgmod.load_config()
    cfgmod.ensure_dirs(cfg)
    lcfg = cfg["logging"]
    logging_setup.setup_logging(debug=args.debug or lcfg["debug"], console=lcfg["console"],
                                max_bytes=lcfg["max_bytes"], backup_count=lcfg["backup_count"],
                                memory_capacity=lcfg["memory_capacity"])
    log.info("=" * 60)
    log.info("EWS Outlook 智能邮件终端启动 | Python %s", sys.version.split()[0])
    log.info("工作目录: %s", cfgmod.APP_DIR)

    api = Api()

    if args.no_window:
        log.info("--no-window 模式：后端初始化完成，退出")
        return

    window = build_window(api, cfg)

    def startup():
        # 等待前端就绪后执行初始化
        time.sleep(1.0)
        try:
            on_loaded(api, cfgmod.load_config())
        except Exception:
            log.exception("启动初始化异常")
        if args.smoke:
            time.sleep(max(1.0, args.smoke_wait))
            # v1.5 冒烟：真实创建独立数据表窗口并验证工作簿隔离
            try:
                child = api.open_sheet_window()
                log.info("独立数据表窗口自检: %s", child)
                time.sleep(1.5)
                if child.get("ok") and api._sheet_windows:
                    child_api = api._sheet_windows[-1][1]
                    child_api.sheet_set(None, "A1", "独立窗口测试")
                    log.info("子窗口工作簿隔离: %s / 主窗口A1=%r",
                             child_api.wb is not api.wb,
                             api.wb.active_sheet.display(1, 1))
                    try:
                        child_window = api._sheet_windows[-1][0]
                        probe_child = child_window.evaluate_js(
                            "(function(){return JSON.stringify({"
                            "standalone:document.body.classList.contains('standalone-sheet'),"
                            "grid:!!document.getElementById('sheet-grid'),"
                            "sidebarHidden:getComputedStyle(document.getElementById('sidebar')).display==='none',"
                            "theme:document.documentElement.dataset.theme,"
                            "ribbon:!!document.getElementById('sheet-options-toggle'),"
                            "stage:window.__bootStage||''});})()")
                        log.info("子窗口界面自检: %s", probe_child)
                    except Exception as exc:
                        log.warning("子窗口界面自检失败: %s", exc)
            except Exception as exc:
                log.warning("独立窗口自检失败: %s", exc)
            # v1.9 冒烟：脚本编辑器独立窗口 + 主题同步
            try:
                editor = api.open_script_editor("mail", "")
                log.info("脚本编辑器窗口自检: %s", editor)
                time.sleep(1.2)
                if editor.get("ok") and api._script_editors:
                    ed_window = api._script_editors[-1][0]
                    probe_editor = ed_window.evaluate_js(
                        "(function(){return JSON.stringify({"
                        "input:!!document.getElementById('input'),"
                        "code:!!document.getElementById('code'),"
                        "theme:document.documentElement.dataset.theme,"
                        "hasApi:!!(window.pywebview&&window.pywebview.api)});})()")
                    log.info("脚本编辑器界面自检: %s", probe_editor)
            except Exception as exc:
                log.warning("脚本编辑器窗口自检失败: %s", exc)
            try:
                probe = window.evaluate_js(
                    "(function(){ try {"
                    " var w = document.getElementById('welcome');"
                    " var welcomeVisible = w && !w.classList.contains('hidden');"
                    " if (welcomeVisible) { closeWelcome(); }"
                    " switchView('productivity'); switchView('analytics'); switchView('settings'); switchView('dashboard');"
                    " return JSON.stringify({views: document.querySelectorAll('.view').length,"
                    " navItems: document.querySelectorAll('.nav-item').length,"
                    " welcomeShown: welcomeVisible,"
                    " modeCards: document.querySelectorAll('.mode-card').length,"
                    " searchView: !!document.getElementById('view-search'),"
                    " workflowHub: !!document.getElementById('view-workflow'),"
                    " conceptNodes: document.querySelectorAll('.concept-node').length,"
                    " scriptLib: !!document.getElementById('script-lib-list'),"
                    " navSettings: !!document.getElementById('nav-visibility-list'),"
                    " ribbon: !!document.getElementById('sheet-options-toggle'),"
                    " sheetScripts: !!document.getElementById('sheet-script-list'),"
                    " sheetScriptTabs: document.querySelectorAll('[data-sheet-tab]').length,"
                    " browserView: !!document.getElementById('view-browser'),"
                    " formulaButtons: document.querySelectorAll('[id^=sheet-fn-]').length,"
                    " bridge: !!(window.pywebview && window.pywebview.api),"
                    " appVisible: !document.getElementById('app').classList.contains('hidden')});"
                    " } catch(e) { return 'ERR:' + e.message; } })()")
                log.info("界面自检: %s", probe)
            except Exception as exc:
                log.warning("界面自检失败: %s", exc)
            log.info("冒烟测试完成，自动退出窗口")
            for child_window, _ in getattr(api, "_sheet_windows", []):
                try:
                    child_window.destroy()
                except Exception:
                    pass
            for ed_window, _ in getattr(api, "_script_editors", []):
                try:
                    ed_window.destroy()
                except Exception:
                    pass
            try:
                window.destroy()
            except Exception:
                pass

    threading.Thread(target=startup, name="ews-startup", daemon=True).start()

    import webview
    webview.start(debug=args.debug, private_mode=False)
    log.info("应用已退出")


if __name__ == "__main__":
    main()
