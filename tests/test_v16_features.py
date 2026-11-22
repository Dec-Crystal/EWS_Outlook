# -*- coding: utf-8 -*-
"""v1.6 新功能测试：主题同步、导航开关、邮件分页、跨文件公式。"""
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "mail_app"))

import config as cfgmod  # noqa: E402
from api import Api, MAX_MAIL_BATCH  # noqa: E402
from sheet_window import SheetWindowApi  # noqa: E402
from sheet_app.api import SheetApi  # noqa: E402
from sheet_app.formula.functions import FUNCS  # noqa: E402
from sheet_app.xlsx_io import load_xlsx  # noqa: E402

EXAMPLE_DIR = ROOT / "data" / "examples"


class FakeMailService:
    def __init__(self):
        self.calls = []

    def get_messages(self, folder_ref, page, page_size, unread_only, search):
        self.calls.append(("get_messages", page_size))
        return {"items": [], "total": 0, "page": page, "page_size": page_size}

    def advanced_search(self, criteria):
        self.calls.append(("advanced_search", criteria["limit"]))
        return []


class TestNavigationAndTheme(unittest.TestCase):
    def test_nav_visibility_defaults(self):
        visibility = cfgmod.DEFAULT_CONFIG["ui"]["nav_visibility"]
        self.assertTrue(all(visibility.values()))
        self.assertIn("sheet", visibility)
        self.assertIn("search", visibility)
        self.assertNotIn("mail", visibility)
        self.assertNotIn("settings", visibility)

    def test_sheet_theme_reads_main_config(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        with patch.object(cfgmod, "CONFIG_PATH", Path(tmp.name) / "config.json"):
            cfgmod.save_config({**cfgmod.DEFAULT_CONFIG, "ui": {
                **cfgmod.DEFAULT_CONFIG["ui"], "theme": "light", "accent": "emerald",
                "animations": False,
            }})
            result = SheetWindowApi().sheet_theme()
        self.assertTrue(result["ok"])
        self.assertEqual(result["data"], {
            "theme": "light", "accent": "emerald", "animations": False,
        })


class TestMailBatchLimits(unittest.TestCase):
    def setUp(self):
        self.api = Api.__new__(Api)
        self.svc = FakeMailService()
        self.api.svc = self.svc

    def test_get_messages_capped_at_50(self):
        result = self.api.get_messages("inbox", 1, 500)
        self.assertTrue(result["ok"])
        self.assertEqual(self.svc.calls[0], ("get_messages", MAX_MAIL_BATCH))

    def test_advanced_search_capped_at_50(self):
        result = self.api.search_messages_advanced({"subject": "报告", "limit": 999})
        self.assertTrue(result["ok"])
        self.assertEqual(self.svc.calls[0], ("advanced_search", MAX_MAIL_BATCH))


class TestCrossFileFormulas(unittest.TestCase):
    def test_base_formulas_registered(self):
        for name in ("MIN", "MAX", "MATCH", "VLOOKUP", "SUM", "AVERAGE", "LINK"):
            self.assertIn(name, FUNCS)

    def test_example_vlookup_and_formulas(self):
        test_file = EXAMPLE_DIR / "示例_测试.xlsx"
        data_file = EXAMPLE_DIR / "示例_数据.xlsx"
        self.assertTrue(test_file.is_file())
        self.assertTrue(data_file.is_file())
        wb = load_xlsx(test_file)
        ws = wb.active_sheet
        self.assertEqual(ws.display(2, 2), "机械键盘")
        self.assertEqual(ws.display(3, 2), "499")
        self.assertEqual(ws.display(4, 2), "35")
        self.assertEqual(ws.display(4, 5), "60")
        self.assertEqual(ws.display(1, 6), "20")
        self.assertEqual(ws.display(1, 9), "4")

    def test_external_info_and_preview(self):
        api = SheetApi()
        path = EXAMPLE_DIR / "示例_数据.xlsx"
        info = api.sheet_external_info(path)
        self.assertTrue(info["ok"])
        self.assertEqual(info["data"]["sheets"][0]["name"], "商品数据")
        preview = api.sheet_external_preview(path, "商品数据", "A2:D6")
        self.assertTrue(preview["ok"])
        self.assertEqual(preview["data"]["rows"], 5)
        self.assertEqual(preview["data"]["values"][1][1], "无线鼠标")


if __name__ == "__main__":
    unittest.main()
