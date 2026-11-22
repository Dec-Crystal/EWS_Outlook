# -*- coding: utf-8 -*-
"""浏览器自动化（v2.0 核心能力，v2.1 加固）：基于 Playwright 驱动 Chromium 内核浏览器
（默认 Edge，也可用 Chrome / 自装 Chromium）完成「打开网页 → 点上传按钮 →
选文件 → 等待上传完成 → 点确认提交」的完整流程，以及「打开网页 → 点击触发下载 → 保存文件」。

v2.1 加固（逐项对应已知缺陷）：
- 全流程逐步写日志（log.info / log.warning），失败现场可追溯；
- 失败自动截图到 data/browser_artifacts/，供事后排查；
- 重试保留每一次尝试的 steps / error / 截图路径（不再只留最后一次）；
- 「读取结果」失败不再静默吞掉：作为 warning 透出到返回值与日志（流程仍算成功，
  但用户能看到页面回执不可用）；
- 支持多文件上传（file_path 传字符串或列表）；
- ScriptBrowser 新增 download(...)：点击触发下载并保存到指定目录。
"""
from __future__ import annotations

import logging
import time
from datetime import datetime
from pathlib import Path

log = logging.getLogger("ews_terminal.browser")


class BrowserError(Exception):
    """浏览器自动化错误：message 为面向用户的中文描述。"""


def _selector_desc(sel: str) -> str:
    return str(sel or "").strip() or "(未配置)"


def _artifacts_dir() -> Path:
    """失败截图 / 下载文件的落盘目录。"""
    import config as cfgmod  # 延迟导入，保持模块可独立测试

    d = Path(cfgmod.DATA_DIR) / "browser_artifacts"
    d.mkdir(parents=True, exist_ok=True)
    return d


def _normalize_files(file_path) -> list[Path]:
    """把 str / list[str] 统一为已校验存在的文件列表。"""
    raw = file_path if isinstance(file_path, (list, tuple)) else [file_path]
    out = []
    for item in raw:
        fp = Path(str(item or "")).expanduser()
        if not fp.is_file():
            raise BrowserError(f"待上传文件不存在：{item}")
        out.append(fp)
    if not out:
        raise BrowserError("未提供待上传文件")
    return out


class _Attempt:
    """单次尝试的现场记录（steps / 错误 / 截图路径），跨重试保留。"""

    def __init__(self, index: int):
        self.index = index
        self.steps: list[str] = []
        self.error = ""
        self.screenshot = ""

    def step(self, text: str) -> None:
        self.steps.append(text)
        log.info("[browser] 第 %d 次尝试：%s", self.index, text)

    def fail(self, message: str) -> None:
        self.error = message
        self.steps.append(f"失败：{message}")

    def to_dict(self) -> dict:
        return {"attempt": self.index, "steps": self.steps,
                "error": self.error, "screenshot": self.screenshot}


class BrowserAutomation:
    """封装一次性的上传 / 下载 / 选择器校验会话。"""

    def __init__(self, config: dict | None = None):
        self.cfg = config or {}

    # ------------------------------------------------------------ 配置
    def _channel(self, channel=None):
        return channel or self.cfg.get("channel", "msedge")

    def _headless(self, headless=None):
        return self.cfg.get("headless", True) if headless is None else bool(headless)

    def _timeout(self, timeout=None):
        try:
            return max(5, int(timeout or self.cfg.get("timeout_seconds", 30)))
        except (TypeError, ValueError):
            return 30

    def _retries(self, retries=None):
        try:
            return max(0, int(retries if retries is not None else self.cfg.get("retries", 1)))
        except (TypeError, ValueError):
            return 1

    def _upload_wait(self, upload_wait_seconds=None):
        try:
            return max(0, float(upload_wait_seconds if upload_wait_seconds is not None
                                 else self.cfg.get("upload_wait_seconds", 5)))
        except (TypeError, ValueError):
            return 5.0

    # ------------------------------------------------------------ 内部
    def _launch(self, channel, headless):
        from playwright.sync_api import sync_playwright

        try:
            self._pw = sync_playwright().start()
            self._browser = self._pw.chromium.launch(
                channel=channel, headless=headless, args=["--disable-gpu"])
            return self._browser
        except Exception as exc:
            raise BrowserError(
                f"浏览器启动失败（channel={channel}，headless={headless}）：{_fmt(exc)}\n"
                f"请确认已安装 {channel} 或 Chrome 内核浏览器。") from exc

    def _close(self):
        try:
            if getattr(self, "_browser", None):
                self._browser.close()
        except Exception:
            pass
        try:
            if getattr(self, "_pw", None):
                self._pw.stop()
        except Exception:
            pass
        self._browser = None
        self._pw = None

    def _save_failure_screenshot(self, page, attempt: _Attempt) -> None:
        """失败现场截图（尽力而为，失败不影响主流程）。"""
        try:
            name = f"attempt{attempt.index}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.png"
            path = _artifacts_dir() / name
            page.screenshot(path=str(path), full_page=True)
            attempt.screenshot = str(path)
            log.warning("[browser] 失败现场已截图：%s", path)
        except Exception as exc:
            log.debug("[browser] 截图失败（忽略）：%s", exc)

    # ------------------------------------------------------------ 上传
    def upload_file(self, url: str, upload_selector: str, file_path,
                    confirm_selector: str = "", wait_selector: str = "",
                    result_selector: str = "", timeout=None, retries=None,
                    headless=None, channel=None, upload_wait_seconds=None,
                    wait_until: str = "domcontentloaded") -> dict:
        """执行一次「打开→上传→确认」流程，支持单文件或多文件。

        返回 {ok, message, attempt, steps, attempts, warnings}：
        - steps / attempt：最后一次尝试（兼容旧调用方）；
        - attempts：全部尝试的现场（含每次的失败原因与截图路径）；
        - warnings：流程成功但页面回执不可用等提示。
        """
        url = (url or "").strip()
        if not url:
            return _fail("未配置目标网页地址（URL）")
        if not (upload_selector or "").strip():
            return _fail("未配置「上传文件按钮」选择器")
        try:
            files = _normalize_files(file_path)
        except BrowserError as exc:
            return _fail(str(exc))
        up_sel = _selector_desc(upload_selector)

        attempts = self._retries(retries) + 1
        attempt_records: list[dict] = []
        last_err = ""
        log.info("[browser] 上传任务开始：%s（%d 个文件，最多 %d 次尝试）",
                 url, len(files), attempts)
        for n in range(1, attempts + 1):
            att = _Attempt(n)
            page = None
            try:
                self._launch(self._channel(channel), self._headless(headless))
                page = self._browser.new_page()
                timeout_ms = self._timeout(timeout) * 1000
                page.set_default_timeout(timeout_ms)

                att.step(f"打开页面 {url}")
                page.goto(url, wait_until=wait_until, timeout=timeout_ms)

                att.step(f"定位上传按钮「{up_sel}」")
                up_loc = page.locator(upload_selector)
                if _is_file_input(up_loc):
                    att.step(f"设置文件输入（{len(files)} 个文件）")
                    up_loc.set_input_files([str(f) for f in files])
                    # 部分页面（尤其隐藏 input）依赖 change 事件，显式触发一次
                    _dispatch_change(page, upload_selector)
                else:
                    att.step("等待上传按钮可见")
                    up_loc.wait_for(state="visible", timeout=timeout_ms)
                    att.step(f"点击上传按钮并选择文件（{len(files)} 个）")
                    with page.expect_file_chooser(timeout=timeout_ms) as fc:
                        up_loc.click()
                    fc.value.set_files([str(f) for f in files])

                if wait_selector and wait_selector.strip():
                    att.step(f"等待上传完成「{wait_selector}」")
                    page.wait_for_selector(wait_selector, timeout=timeout_ms)
                elif self._upload_wait(upload_wait_seconds) > 0:
                    time.sleep(self._upload_wait(upload_wait_seconds))
                    att.step("等待上传完成")

                cf_sel = _selector_desc(confirm_selector)
                if cf_sel:
                    att.step(f"点击确认提交按钮「{cf_sel}」")
                    cf_loc = page.locator(confirm_selector)
                    cf_loc.wait_for(state="visible", timeout=timeout_ms)
                    cf_loc.click()

                # 读取结果（可选）：读取失败不再静默吞掉，作为 warning 透出
                message = "上传并提交成功"
                warnings: list[str] = []
                if result_selector and result_selector.strip():
                    att.step(f"读取结果「{result_selector}」")
                    try:
                        text = page.locator(result_selector).inner_text(timeout=timeout_ms)
                        message = f"上传并提交成功：{text.strip()[:200]}"
                    except Exception as exc:
                        reason = _fmt(exc)
                        att.step(f"⚠ 读取结果失败：{reason}")
                        warnings.append(f"页面回执元素读取失败（流程按成功处理）：{reason}")
                        log.warning("[browser] 读取结果失败：%s", reason)

                self._close()
                att.step("上传流程完成")
                attempt_records.append(att.to_dict())
                log.info("[browser] 上传成功（第 %d 次尝试）", n)
                return {"ok": True, "message": message, "attempt": n,
                        "steps": att.steps, "attempts": attempt_records,
                        "warnings": warnings}
            except Exception as exc:
                last_err = _fmt(exc)
                att.fail(last_err)
                if page is not None:
                    self._save_failure_screenshot(page, att)
                self._close()
                attempt_records.append(att.to_dict())
                log.warning("[browser] 第 %d 次上传尝试失败：%s", n, last_err)
        log.error("[browser] 上传失败（重试 %d 次后仍失败）：%s", attempts, last_err)
        return {"ok": False, "message": f"上传失败（重试 {attempts} 次后仍失败）：{last_err}",
                "attempt": attempts, "steps": attempt_records[-1]["steps"],
                "attempts": attempt_records, "warnings": []}

    # ------------------------------------------------------------ 下载
    def download_file(self, url: str, selector: str = "", save_dir: str = "",
                      timeout=None, retries=None, headless=None, channel=None,
                      wait_until: str = "domcontentloaded") -> dict:
        """打开网页并触发下载：有 selector 则点击它触发；无 selector 则直接访问 URL 触发。

        文件保存到 save_dir（默认 data/browser_artifacts/downloads/），
        文件名使用服务端建议名。返回 {ok, message, path, attempt, steps, attempts}。
        """
        url = (url or "").strip()
        if not url:
            return _fail("未配置目标网页地址（URL）")
        try:
            out_dir = Path(str(save_dir or "")).expanduser() if save_dir else None
        except Exception:
            out_dir = None
        if out_dir is None:
            out_dir = _artifacts_dir() / "downloads"
        out_dir.mkdir(parents=True, exist_ok=True)

        attempts = self._retries(retries) + 1
        attempt_records: list[dict] = []
        last_err = ""
        log.info("[browser] 下载任务开始：%s（最多 %d 次尝试）", url, attempts)
        for n in range(1, attempts + 1):
            att = _Attempt(n)
            page = None
            try:
                self._launch(self._channel(channel), self._headless(headless))
                page = self._browser.new_page()
                timeout_ms = self._timeout(timeout) * 1000
                page.set_default_timeout(timeout_ms)
                if (selector or "").strip():
                    att.step(f"打开页面 {url}")
                    page.goto(url, wait_until=wait_until, timeout=timeout_ms)
                    att.step(f"点击下载按钮「{selector.strip()}」")
                    loc = page.locator(selector.strip())
                    loc.wait_for(state="visible", timeout=timeout_ms)
                    with page.expect_download(timeout=timeout_ms) as dl:
                        loc.click()
                else:
                    att.step(f"直接访问下载地址 {url}")
                    with page.expect_download(timeout=timeout_ms) as dl:
                        page.goto(url, wait_until=wait_until, timeout=timeout_ms)
                att.step("等待下载完成")
                download = dl.value
                filename = download.suggested_filename or "download.bin"
                target = out_dir / filename
                # 重名自动加后缀，避免覆盖
                stem, suffix = target.stem, target.suffix
                i = 1
                while target.exists():
                    target = out_dir / f"{stem}_{i}{suffix}"
                    i += 1
                download.save_as(str(target))
                att.step(f"已保存到 {target}")
                self._close()
                attempt_records.append(att.to_dict())
                log.info("[browser] 下载成功（第 %d 次尝试）：%s", n, target)
                return {"ok": True, "message": f"下载成功：{target}", "path": str(target),
                        "attempt": n, "steps": att.steps, "attempts": attempt_records}
            except Exception as exc:
                last_err = _fmt(exc)
                att.fail(last_err)
                if page is not None:
                    self._save_failure_screenshot(page, att)
                self._close()
                attempt_records.append(att.to_dict())
                log.warning("[browser] 第 %d 次下载尝试失败：%s", n, last_err)
        log.error("[browser] 下载失败（重试 %d 次后仍失败）：%s", attempts, last_err)
        return {"ok": False, "message": f"下载失败（重试 {attempts} 次后仍失败）：{last_err}",
                "attempt": attempts, "steps": attempt_records[-1]["steps"],
                "attempts": attempt_records, "path": ""}

    # ------------------------------------------------------------ 选择器校验
    def verify_selector(self, url: str, selector: str, timeout=None,
                        headless=None, channel=None) -> dict:
        """打开网页并校验选择器是否存在，用于「验证选择器」按钮。"""
        return self.verify_selectors(url, [selector], timeout=timeout,
                                     headless=headless, channel=channel)

    def verify_selectors(self, url: str, selectors, timeout=None,
                         headless=None, channel=None) -> dict:
        """一次会话内逐个校验多个选择器（如 上传按钮 + 确认提交按钮）。"""
        url = (url or "").strip()
        if not url:
            return _fail("未配置目标网页地址（URL）")
        items = [str(s or "").strip() for s in (selectors or []) if str(s or "").strip()]
        if not items:
            return _fail("未配置要验证的选择器")
        results = []
        try:
            self._launch(self._channel(channel), self._headless(headless))
            page = self._browser.new_page()
            timeout_ms = self._timeout(timeout) * 1000
            page.set_default_timeout(timeout_ms)
            log.info("[browser] 选择器校验：%s（%d 个）", url, len(items))
            page.goto(url, wait_until="domcontentloaded", timeout=timeout_ms)
            for sel in items:
                try:
                    # 校验「能否定位到该元素」：用 attached（存在）而非 visible，
                    # 因为隐藏的 <input type=file> 也是合法上传目标
                    page.wait_for_selector(sel, state="attached", timeout=timeout_ms)
                    results.append({"selector": sel, "ok": True, "message": f"✓「{sel}」存在"})
                except Exception as exc:
                    results.append({"selector": sel, "ok": False, "message": f"✗「{sel}」未找到（{_fmt(exc)}）"})
            self._close()
        except Exception as exc:
            self._close()
            return _fail(f"页面加载失败：{_fmt(exc)}")
        ok = bool(results) and all(r["ok"] for r in results)
        return {"ok": ok, "message": "\n".join(r["message"] for r in results), "results": results}

    # ------------------------------------------------------------ 可用性探测
    def check_available(self, channel=None, headless=None) -> dict:
        try:
            self._launch(self._channel(channel), self._headless(headless))
            self._close()
            return {"ok": True, "message": f"浏览器内核可用（{self._channel(channel)}）",
                    "channel": self._channel(channel)}
        except Exception as exc:
            self._close()
            return _fail(_fmt(exc))


def _is_file_input(loc) -> bool:
    try:
        info = loc.evaluate("el => ({t: el.tagName.toUpperCase(), ty: (el.type||'').toLowerCase()})")
        return info and info.get("t") == "INPUT" and info.get("ty") == "file"
    except Exception:
        return False


def _dispatch_change(page, selector: str):
    """对目标元素显式触发 input/change 事件（隐藏 file input 常不自动触发）。"""
    try:
        page.evaluate(
            "(sel) => { const el = document.querySelector(sel);"
            " if (el) { el.dispatchEvent(new Event('input', {bubbles:true}));"
            " el.dispatchEvent(new Event('change', {bubbles:true})); } }",
            selector)
    except Exception:
        pass


class ScriptBrowser:
    """注入到自动化脚本命名空间的浏览器助手（upload / verify / download）。"""

    def __init__(self):
        self._cfg = None

    def _config(self):
        if self._cfg is None:
            import config as cfgmod
            self._cfg = cfgmod.load_config().get("browser", {})
        return self._cfg

    def upload(self, url, upload_selector, file_path, confirm_selector="",
               wait_selector="", result_selector="", timeout=None, retries=None,
               headless=None, channel=None, upload_wait_seconds=None) -> dict:
        return BrowserAutomation(self._config()).upload_file(
            url, upload_selector, file_path, confirm_selector=confirm_selector,
            wait_selector=wait_selector, result_selector=result_selector,
            timeout=timeout, retries=retries, headless=headless, channel=channel,
            upload_wait_seconds=upload_wait_seconds)

    def verify(self, url, selector, timeout=None, headless=None) -> dict:
        return BrowserAutomation(self._config()).verify_selector(url, selector, timeout=timeout, headless=headless)

    def download(self, url, selector="", save_dir="", timeout=None, retries=None,
                 headless=None, channel=None) -> dict:
        """打开网页触发下载并保存文件；selector 为空则直接访问 URL。

        示例：browser.download("https://example.com/report.pdf")
        """
        return BrowserAutomation(self._config()).download_file(
            url, selector=selector, save_dir=save_dir, timeout=timeout,
            retries=retries, headless=headless, channel=channel)


class _StubBrowser:
    """浏览器不可用时的兜底，保证脚本调用不抛异常。"""

    def upload(self, *a, **kw):
        return {"ok": False, "message": "浏览器自动化不可用（未安装 Playwright 或浏览器内核）",
                "steps": [], "attempts": []}

    def verify(self, *a, **kw):
        return {"ok": False, "message": "浏览器自动化不可用（未安装 Playwright 或浏览器内核）"}

    def download(self, *a, **kw):
        return {"ok": False, "message": "浏览器自动化不可用（未安装 Playwright 或浏览器内核）",
                "steps": [], "attempts": [], "path": ""}


def script_browser():
    """返回注入脚本命名空间的 browser 助手；失败时返回可安全调用的 stub。"""
    try:
        return ScriptBrowser()
    except Exception:
        return _StubBrowser()


def _fail(message: str) -> dict:
    return {"ok": False, "message": message, "attempt": 0, "steps": [message],
            "attempts": [], "warnings": []}


def _fmt(exc: Exception) -> str:
    name = type(exc).__name__
    msg = str(exc).strip() or "未知错误"
    if isinstance(exc, BrowserError):
        return msg
    if name == "TimeoutError":
        return f"操作超时（{msg}）"
    if "not found" in msg.lower():
        return f"元素未找到（{msg}）"
    return f"{name}: {msg[:400]}"
