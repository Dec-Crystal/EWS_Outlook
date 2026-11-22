# -*- coding: utf-8 -*-
"""v1.5 新功能单元测试：独立窗口工作簿、文件夹偏好、设置导入导出。"""
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "mail_app"))

import config as cfgmod  # noqa: E402
from api import Api  # noqa: E402
from sheet_window import SheetWindowApi  # noqa: E402


class TestSheetWindows(unittest.TestCase):
    def test_windows_have_independent_workbooks(self):
        a, b = SheetWindowApi("数据表 1"), SheetWindowApi("数据表 2")
        a.sheet_set(None, "A1", "窗口1")
        self.assertEqual(a.wb.active_sheet.display(1, 1), "窗口1")
        self.assertEqual(b.wb.active_sheet.display(1, 1), "")
        self.assertIsNot(a.wb, b.wb)

    def test_rename_workbook(self):
        api = SheetWindowApi()
        r = api.rename_workbook("销售报表")
        self.assertTrue(r["ok"])
        self.assertEqual(r["data"], "销售报表")

    def test_rename_empty_rejected(self):
        self.assertFalse(SheetWindowApi().rename_workbook("")["ok"])

    def test_window_info(self):
        info = SheetWindowApi("数据表 X").window_info()
        self.assertEqual(info["data"]["title"], "数据表 X")

    def test_no_window_callback(self):
        self.assertFalse(SheetWindowApi().open_sheet_window()["ok"])


class ConfigIsolatedTest(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.tmpdir = Path(tmp.name)
        patcher = patch.object(cfgmod, "CONFIG_PATH", self.tmpdir / "config.json")
        patcher.start()
        self.addCleanup(patcher.stop)
        self.api = Api.__new__(Api)

    def test_folder_pref_pin_and_color(self):
        r = self.api.set_folder_pref("inbox", True, "#6366f1")
        self.assertTrue(r["ok"])
        self.assertEqual(r["data"]["inbox"], {"pinned": True, "color": "#6366f1"})

    def test_folder_pref_color_validation(self):
        r = self.api.set_folder_pref("inbox", color="red")
        self.assertFalse(r["ok"])
        self.assertIn("#RRGGBB", r["error"])

    def test_folder_pref_reset(self):
        self.api.set_folder_pref("inbox", True, "#6366f1")
        r = self.api.reset_folder_pref("inbox")
        self.assertEqual(r["data"], {})

    def test_export_masks_secrets(self):
        cfg = cfgmod.load_config()
        cfg["server"]["password"] = "secret123"
        cfg["server"]["client_secret"] = "secret456"
        cfgmod.save_config(cfg)
        data = self.api.export_settings()["data"]
        self.assertEqual(data["config"]["server"]["password"], self.api.KEEP_MARKER)
        self.assertEqual(data["config"]["server"]["client_secret"], self.api.KEEP_MARKER)
        self.assertIn("version", data["meta"])

    def test_save_settings_file(self):
        path = self.api.save_settings_file(str(self.tmpdir / "backup"))
        self.assertTrue(Path(path["data"]).is_file())

    def test_import_requires_confirm(self):
        r = self.api.import_settings({"config": {}})
        self.assertFalse(r["ok"])

    def test_import_rejects_bad_format(self):
        r = self.api.import_settings({"bad": 1}, True)
        self.assertFalse(r["ok"])

    def test_import_creates_backup_and_preserves_secrets(self):
        cfg = cfgmod.load_config()
        cfg["server"]["password"] = "keepme"
        cfg["ui"]["density"] = "comfortable"
        cfgmod.save_config(cfg)
        exported = self.api.export_settings()["data"]
        exported["config"]["ui"]["density"] = "compact"
        r = self.api.import_settings(exported, True)
        self.assertTrue(r["ok"])
        self.assertTrue(Path(r["data"]["backup"]).is_file())
        after = cfgmod.load_config()
        self.assertEqual(after["ui"]["density"], "compact")
        self.assertEqual(after["server"]["password"], "keepme")

    def test_load_settings_file(self):
        path = self.api.save_settings_file(str(self.tmpdir / "s.json"))["data"]
        r = self.api.load_settings_file(path, True)
        self.assertTrue(r["ok"])
        self.assertIn("backup", r["data"])

    def test_personal_defaults(self):
        ui = cfgmod.load_config()["ui"]
        for key in ("density", "font_size", "default_view", "show_preview", "folder_prefs"):
            self.assertIn(key, ui)


if __name__ == "__main__":
    unittest.main()
