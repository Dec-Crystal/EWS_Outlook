# -*- coding: utf-8 -*-
"""v1.9 测试：表格自动化脚本库。"""
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "sheet_app"))

from sheet_app.api import SheetApi  # noqa: E402
import sheet_app.scripts as scriptlib  # noqa: E402


class TestSheetScriptLibrary(unittest.TestCase):
    def setUp(self):
        self.api = SheetApi()
        ws = self.api.wb.active_sheet
        ws.range("A1:C1").value = [["产品", "金额", "备注"]]
        ws.range("A2:C4").value = [["EURUSD", "1.0850", " 即期 "],
                                   ["XAUUSD", "2,345.60", "黄金"],
                                   ["GBPUSD", " 1.2705 ", "即期"]]

    def test_example_script_normalizes_and_totals(self):
        r = scriptlib.run_script("示例_询价单规范化.py", self.api)
        self.assertTrue(r["ok"], r.get("error"))
        ws = self.api.wb.active_sheet
        self.assertEqual(ws.max_row(), 5)  # 3 数据 + 表头 + 合计
        self.assertEqual(ws.cell(1, 5).value, "合计")
        self.assertAlmostEqual(float(ws.cell(2, 5).value), 2347.96, places=2)

    def test_save_rejects_bad_syntax(self):
        with self.assertRaises(SyntaxError):
            scriptlib.save_script("test_bad_syntax.py", "def broken(:\n")

    def test_script_name_guard(self):
        with self.assertRaises(ValueError):
            scriptlib._safe_name("../evil.py")

    def test_sheet_script_test_is_isolated(self):
        """试运行在副本上执行，不污染当前工作簿，且禁止保存。"""
        before_rows = self.api.wb.active_sheet.max_row()
        r = self.api.sheet_script_test("示例_询价单规范化.py")
        self.assertTrue(r["ok"], r.get("error"))
        self.assertEqual(self.api.wb.active_sheet.max_row(), before_rows)

    def test_sheet_script_run_mutates_live(self):
        r = self.api.sheet_script_run("示例_询价单规范化.py")
        self.assertTrue(r["ok"], r.get("error"))
        self.assertEqual(self.api.wb.active_sheet.max_row(), 5)

    def test_ctx_dry_run_blocks_save(self):
        class _Api:
            wb = SheetApi().wb
            def sheet_open(self, p): pass
            def sheet_save(self, p, fmt=None): return {"path": p}
            def sheet_new(self, n): pass
            def _sheet_notify(self): pass

        ctx = scriptlib.SheetCtx(_Api(), dry_run=True)
        with self.assertRaises(RuntimeError):
            ctx.save("D:/out.xlsx")

    def test_ctx_cell_and_range(self):
        ctx = scriptlib.SheetCtx(self.api)
        self.assertEqual(ctx.cell("A2"), "EURUSD")
        ctx.set("A2", "USDJPY")
        self.assertEqual(ctx.cell("A2"), "USDJPY")
        rows = ctx.range("A1:B2")
        self.assertEqual(rows[0], ["产品", "金额"])


if __name__ == "__main__":
    unittest.main()
