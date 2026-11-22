# -*- coding: utf-8 -*-
"""脚本编辑器独立窗口的 JS Bridge。

提供邮件脚本库（data/scripts/）与表格脚本库（data/sheet_scripts/）的
读取 / 保存 / 列表，以及外观同步（明暗模式与主 App 一致）。
"""
from __future__ import annotations

import logging

import config as cfgmod
from sheet_app.api import guard

log = logging.getLogger("ews_terminal.script_editor")


class ScriptEditorApi:
    """独立脚本编辑器窗口；kind: mail | sheet。"""

    def __init__(self, kind: str = "mail"):
        self.kind = kind if kind in ("mail", "sheet") else "mail"
        self._window = None

    def bind_window(self, window) -> None:
        self._window = window

    def _lib(self):
        if self.kind == "sheet":
            import sheet_app.scripts as scriptlib
        else:
            import scripts as scriptlib
        return scriptlib

    @guard
    def editor_info(self):
        lib = self._lib()
        return {"kind": self.kind, "dir": str(lib.ensure_dir())}

    @guard
    def editor_theme(self):
        ui = cfgmod.load_config().get("ui", {})
        return {
            "theme": ui.get("theme", "dark"),
            "accent": ui.get("accent", "indigo"),
            "animations": ui.get("animations", True),
            "font_size": ui.get("font_size", 13),
        }

    @guard
    def script_list(self):
        return {"items": self._lib().list_scripts()}

    @guard
    def script_read(self, name: str):
        return self._lib().read_script(name)

    @guard
    def script_save(self, name: str, content: str):
        return self._lib().save_script(name, content)

    @guard
    def script_new(self, name: str):
        return self._lib().new_script(name)
