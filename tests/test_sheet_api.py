# -*- coding: utf-8 -*-
"""表格引擎 / JS Bridge / 邮件×表格 工作流 契约测试。"""
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "mail_app"))

from sheet_app.api import SheetApi  # noqa: E402
from sheet_app import xlsx_io  # noqa: E402
from api import Api  # noqa: E402


class TestSheetApi(unittest.TestCase):
    def setUp(self):
        self.api = SheetApi()

    def test_formula_and_grid(self):
        self.assertTrue(self.api.sheet_set("Sheet1", "A1", 10)["ok"])
        self.assertTrue(self.api.sheet_set("Sheet1", "A2", 15)["ok"])
        self.assertTrue(self.api.sheet_set("Sheet1", "B1", "=SUM(A1:A2)")["ok"])
        r = self.api.sheet_grid("Sheet1", 1, 1, 2, 2)
        self.assertTrue(r["ok"])
        self.assertEqual(r["data"]["values"][0][0], 10)
        self.assertEqual(r["data"]["values"][0][1], 25)
        self.assertEqual(r["data"]["formulas"][0][1], "SUM(A1:A2)")
        self.assertEqual(r["data"]["texts"][0][1], "25")

    def test_style_and_undo(self):
        self.api.sheet_set("Sheet1", "A1", "hi")
        self.api.sheet_style("Sheet1", "A1", {"bold": True, "bg": "#FF0000"})
        g1 = self.api.sheet_grid("Sheet1", 1, 1, 1, 1)["data"]
        self.assertTrue(g1["styles"][0][0]["bold"])
        self.assertEqual(g1["styles"][0][0]["bg"], "#FF0000")
        self.assertTrue(self.api.sheet_undo()["data"])
        g2 = self.api.sheet_grid("Sheet1", 1, 1, 1, 1)["data"]
        self.assertFalse(g2["styles"][0][0]["bold"])

    def test_sheet_crud(self):
        r = self.api.sheet_add("数据")
        self.assertIn("数据", r["data"]["sheets"])
        self.api.sheet_set("数据", "A1", "x")
        self.assertEqual(self.api.sheet_state()["data"]["active"], "数据")
        self.assertIn("Sheet1", self.api.sheet_rename("数据", "报表")["data"])
        self.assertNotIn("报表", self.api.sheet_remove("报表")["data"])

    def test_records_roundtrip(self):
        self.api.sheet_from_records([{"姓名": "张三", "金额": 100},
                                     {"姓名": "李四", "金额": 200}])
        rec = self.api.sheet_records()["data"]
        self.assertEqual(len(rec), 2)
        self.assertEqual(rec[0]["姓名"], "张三")

    def test_xlsx_roundtrip(self):
        with tempfile.TemporaryDirectory() as d:
            wb = self.api.wb
            wb["Sheet1"]["A1"].value = "=1+2"
            wb["Sheet1"]["B1"].value = "测试"
            wb["Sheet1"]["B1"].set_style({"bold": True, "bg": "#00FF00"})
            path = Path(d) / "t.xlsx"
            xlsx_io.save_xlsx(wb, path)
            restored = xlsx_io.load_xlsx(path)
            self.assertEqual(restored["Sheet1"]["A1"].value, 3)
            self.assertEqual(restored["Sheet1"]["B1"].text, "测试")
            self.assertTrue(restored["Sheet1"]["B1"].style["bold"])

    def test_json_roundtrip(self):
        with tempfile.TemporaryDirectory() as d:
            self.api.sheet_set("Sheet1", "A1", "=SUM(1,2)")
            path = Path(d) / "t.sheet.json"
            self.api.sheet_save(str(path), "json")
            self.api.sheet_new()
            self.api.sheet_open(str(path), "json")
            self.assertEqual(self.api.sheet_grid("Sheet1", 1, 1, 1, 1)["data"]["values"][0][0], 3)


class TestMailSheetWorkflow(unittest.TestCase):
    def setUp(self):
        self.api = Api()

    def test_messages_to_sheet_requires_connection(self):
        r = self.api.messages_to_sheet()
        self.assertFalse(r["ok"])
        self.assertIn("连接", r["error"])

    def test_merge_requires_confirm(self):
        self.api.sheet_from_records([{"收件人": "a@b.com", "主题": "x", "正文": "y"}])
        r = self.api.sheet_mail_merge()
        self.assertFalse(r["ok"])
        self.assertIn("确认", r["error"])

    def test_sheet_methods_exposed_on_mail_bridge(self):
        for name in ("sheet_new", "sheet_grid", "sheet_set", "sheet_style",
                     "sheet_save", "sheet_open", "sheet_records", "messages_to_sheet"):
            self.assertTrue(callable(getattr(self.api, name, None)), name)


if __name__ == "__main__":
    unittest.main(verbosity=2)
