# -*- coding: utf-8 -*-
"""表格高级操作（剪贴板 / 行列 / 排序 / 替换 / 统计 / 列宽）单元测试。"""
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from sheet_app.api import SheetApi  # noqa: E402


class TestSheetAdvanced(unittest.TestCase):
    def setUp(self):
        self.api = SheetApi()
        for ref, value in (("A1", 10), ("B1", "x"), ("A2", 5), ("B2", "y")):
            self.api.sheet_set(None, ref, value)

    def sheet(self):
        return self.api.wb.active_sheet

    def test_copy_and_paste(self):
        self.assertEqual(self.api.sheet_copy(None, "A1:B2")["data"]["rows"], 2)
        r = self.api.sheet_paste(None, "D1", "all")
        self.assertTrue(r["ok"])
        self.assertEqual(self.sheet().display(4, 1), "10")
        self.assertEqual(self.sheet().display(5, 1), "x")

    def test_cut_clears_source(self):
        self.api.sheet_copy(None, "A1:B1", cut=True)
        self.api.sheet_paste(None, "D1", "all")
        self.assertEqual(self.sheet().display(1, 1), "")
        self.assertEqual(self.sheet().display(4, 1), "10")

    def test_paste_values_only(self):
        self.api.sheet_copy(None, "A1:B2")
        self.api.sheet_paste(None, "D1", "values")
        self.assertEqual(self.sheet().display(4, 1), "10")

    def test_paste_empty_clipboard(self):
        fresh = SheetApi()
        r = fresh.sheet_paste(None, "A1")
        self.assertFalse(r["ok"])
        self.assertIn("剪贴板", r["error"])

    def test_paste_invalid_mode(self):
        self.api.sheet_copy(None, "A1")
        r = self.api.sheet_paste(None, "D1", "bad")
        self.assertFalse(r["ok"])

    def test_clear(self):
        self.assertTrue(self.api.sheet_clear(None, "A1:B1")["ok"])
        self.assertEqual(self.sheet().display(1, 1), "")

    def test_insert_row(self):
        r = self.api.sheet_insert(None, "row", 1, 1)
        self.assertTrue(r["ok"])
        self.assertEqual(self.sheet().max_row(), 3)

    def test_insert_col(self):
        r = self.api.sheet_insert(None, "col", 1, 1)
        self.assertTrue(r["ok"])
        self.assertEqual(self.sheet().display(2, 1), "10")

    def test_delete_row(self):
        r = self.api.sheet_delete_cells(None, "row", 1, 1)
        self.assertTrue(r["ok"])
        self.assertEqual(self.sheet().max_row(), 1)

    def test_bad_axis(self):
        self.assertFalse(self.api.sheet_insert(None, "diag", 1)["ok"])
        self.assertFalse(self.api.sheet_delete_cells(None, "diag", 1)["ok"])

    def test_sort_by_letter(self):
        r = self.api.sheet_sort(None, "A1:B2", "A", False)
        self.assertTrue(r["ok"])
        self.assertEqual(self.sheet().display(1, 1), "5")

    def test_sort_by_number_desc(self):
        r = self.api.sheet_sort(None, "A1:B2", 1, True)
        self.assertTrue(r["ok"])
        self.assertEqual(self.sheet().display(1, 1), "10")

    def test_replace(self):
        r = self.api.sheet_replace(None, "x", "z")
        self.assertEqual(r["data"]["replaced"], 1)
        self.assertEqual(self.sheet().display(2, 1), "z")

    def test_replace_empty_query(self):
        self.assertFalse(self.api.sheet_replace(None, "", "z")["ok"])

    def test_stats(self):
        st = self.api.sheet_stats(None, "A1:B2")["data"]
        self.assertEqual(st["count"], 4)
        self.assertEqual(st["numeric"], 2)
        self.assertEqual(st["sum"], 15.0)
        self.assertEqual(st["avg"], 7.5)

    def test_autofit(self):
        r = self.api.sheet_autofit(None, 1, 2)
        self.assertTrue(r["ok"])
        self.assertGreaterEqual(self.sheet().col_widths.get(1, 0), 64)

    def test_copy_paste_style(self):
        self.api.sheet_style(None, "A1", {"bold": True})
        self.api.sheet_copy(None, "A1")
        self.api.sheet_paste(None, "D1", "all")
        self.assertTrue(self.sheet().get_style(4, 1).get("bold"))

    def test_undo_after_paste(self):
        self.api.sheet_copy(None, "A1:B2")
        self.api.sheet_paste(None, "D1", "all")
        self.api.sheet_undo()
        self.assertEqual(self.sheet().display(4, 1), "")


if __name__ == "__main__":
    unittest.main()
