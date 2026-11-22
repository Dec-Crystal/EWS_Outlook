# -*- coding: utf-8 -*-
"""独立数据表窗口的 JS Bridge。

每个 pywebview 窗口持有自己的 SheetWindowApi 实例，因此工作簿、
撤销栈、剪贴板完全隔离；可同时打开任意多个数据表窗口。
"""
from __future__ import annotations

import logging

import config as cfgmod
from sheet_app.api import SheetApi, guard

log = logging.getLogger("ews_terminal.sheet_window")


class SheetWindowApi(SheetApi):
    """与 SheetApi 同构，额外提供文件对话框与「再开一个窗口」能力。"""

    def __init__(self, title: str = "数据表"):
        super().__init__()
        self.title = title
        self._window = None
        self._open_window_cb = None

    def bind_window(self, window) -> None:
        self._window = window

    def set_open_window_callback(self, cb) -> None:
        self._open_window_cb = cb

    def _require_window(self):
        if self._window is None:
            raise RuntimeError("窗口尚未就绪，请稍后重试")
        return self._window

    @guard
    def pick_files(self):
        import webview  # noqa: PLC0415
        result = self._require_window().create_file_dialog(webview.OPEN_DIALOG, allow_multiple=True)
        return list(result or [])

    @guard
    def pick_save_file(self, default_name: str = "工作簿.xlsx"):
        import webview  # noqa: PLC0415
        result = self._require_window().create_file_dialog(
            webview.SAVE_DIALOG, save_filename=default_name or "工作簿.xlsx")
        if isinstance(result, (list, tuple)):
            return result[0] if result else ""
        return str(result or "")

    @guard
    def pick_save_dir(self):
        import webview  # noqa: PLC0415
        result = self._require_window().create_file_dialog(webview.FOLDER_DIALOG)
        if result:
            return result[0] if isinstance(result, (list, tuple)) else str(result)
        return ""

    @guard
    def window_info(self):
        return {"title": self.title, "workbook": self.wb.name,
                "sheets": self.wb.sheet_names()}

    @guard
    def sheet_theme(self):
        """独立表格窗口启动时读取主应用外观设置，保证两套界面主题一致。"""
        ui = cfgmod.load_config().get("ui", {})
        return {
            "theme": ui.get("theme", "dark"),
            "accent": ui.get("accent", "indigo"),
            "animations": ui.get("animations", True),
        }

    @guard
    def open_sheet_window(self):
        """从独立窗口再开一个数据表窗口。"""
        if self._open_window_cb is None:
            raise RuntimeError("当前窗口不支持新建数据表窗口")
        return self._open_window_cb()

    @guard
    def rename_workbook(self, name: str):
        name = str(name or "").strip()
        if not name:
            raise ValueError("工作簿名称不能为空")
        self.wb.name = name[:80]
        self._sheet_notify()
        return self.wb.name
