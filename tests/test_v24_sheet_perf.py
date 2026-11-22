# -*- coding: utf-8 -*-
"""v2.4 测试：表格性能优化（差量撤销 / 增量重算 / 样式缓存 / LINK 缓存 / 剪切公式修复）。"""
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from sheet_app import xlsx_io  # noqa: E402
from sheet_app.api import SheetApi  # noqa: E402
from sheet_app.formula import functions as F  # noqa: E402
from sheet_app.formula.errors import ExcelError  # noqa: E402
from sheet_app.model import Workbook  # noqa: E402


class TestDifferentialUndo(unittest.TestCase):
    def test_undo_entry_is_incremental(self):
        """单格编辑的撤销条目不应包含全表快照（cells 差量类型）。"""
        wb = Workbook("t")
        ws = wb.sheets[0]
        ws.set(1, 1, 10)
        entry = wb._undo[-1]
        self.assertEqual(entry["type"], "cells")
        self.assertIn("Sheet1", entry["sheets"])
        self.assertEqual(len(entry["sheets"]["Sheet1"]), 1)  # 只有 A1
        self.assertNotIn("snap", entry)

    def test_undo_restores_value(self):
        wb = Workbook("t")
        ws = wb.sheets[0]
        ws.set(1, 1, 10)
        ws.set(1, 1, 20)
        self.assertEqual(ws._value(1, 1), 20)
        wb.undo()
        self.assertEqual(ws._value(1, 1), 10)
        wb.undo()
        self.assertIsNone(ws._value(1, 1))
        self.assertTrue(wb.redo())
        self.assertEqual(ws._value(1, 1), 10)

    def test_undo_range_write(self):
        wb = Workbook("t")
        ws = wb.sheets[0]
        ws.range(1, 1, 3, 3).value = [[i * 3 + j for j in range(3)] for i in range(3)]
        ws.range(1, 1, 2, 2).value = [[9, 9], [9, 9]]
        self.assertEqual(ws._value(1, 1), 9)
        wb.undo()
        self.assertEqual(ws._value(1, 1), 0)
        self.assertEqual(ws._value(3, 3), 8)
        self.assertEqual(ws._value(2, 2), 4)

    def test_undo_style_change(self):
        wb = Workbook("t")
        ws = wb.sheets[0]
        ws.set_style_range(1, 1, 2, 2, {"bold": True})
        wb.undo()
        self.assertFalse(ws.get_style(1, 1)["bold"])

    def test_undo_sort(self):
        wb = Workbook("t")
        ws = wb.sheets[0]
        ws.range(1, 1, 2, 3).value = [[3, "c"], [1, "a"], [2, "b"]]
        ws.sort_range(1, 1, 2, 3, key_col=1)
        self.assertEqual(ws._value(1, 1), 1)
        wb.undo()
        self.assertEqual(ws._value(1, 1), 3)
        self.assertEqual(ws._value(2, 3), "b")

    def test_undo_meta_operations(self):
        wb = Workbook("t")
        ws = wb.sheets[0]
        ws.merge(1, 1, 2, 2)
        self.assertEqual(len(ws.merges), 1)
        wb.undo()
        self.assertEqual(len(ws.merges), 0)
        ws.set_col_width(1, 300)
        wb.undo()
        self.assertEqual(ws.col_widths.get(1), None)

    def test_undo_updates_formulas_incrementally(self):
        wb = Workbook("t")
        ws = wb.sheets[0]
        ws.set(1, 1, 5)
        ws.set(2, 1, "=A1*2")
        self.assertEqual(ws._value(2, 1), 10)
        ws.set(1, 1, 7)
        self.assertEqual(ws._value(2, 1), 14)
        wb.undo()
        self.assertEqual(ws._value(1, 1), 5)
        self.assertEqual(ws._value(2, 1), 10)


class TestPasteCutFormulaFix(unittest.TestCase):
    """核心缺陷回归：剪切的公式源单元格清除后不再被重算复活。"""

    def _make_api(self):
        api = SheetApi()
        return api

    def test_cut_paste_formula_not_resurrected(self):
        api = self._make_api()
        wb = api.wb
        ws = wb.sheets[0]
        ws.set(1, 1, "=1+1")          # A1 公式 → 2
        ws.set(2, 1, "=A1*3")         # B1 = 6
        self.assertEqual(ws._value(1, 1), 2)
        self.assertEqual(ws._value(2, 1), 6)
        api.sheet_copy("Sheet1", "A1", cut=True)
        api.sheet_paste("Sheet1", "C5", "all")
        self.assertEqual(ws._value(3, 5), 2)      # C5 公式随迁
        self.assertIsNone(ws._cells.get((1, 1)))  # A1 清除且未被复活
        self.assertNotIn(("Sheet1", 1, 1), wb.engine.asts)
        self.assertNotEqual(ws._value(2, 1), 6)   # B1 不再引用旧值
        # 撤销后一切复原
        wb.undo()
        self.assertEqual(ws._value(1, 1), 2)
        self.assertEqual(ws._value(2, 1), 6)
        self.assertIsNone(ws._cells.get((3, 5)))


class TestIncrementalRecalc(unittest.TestCase):
    def test_range_write_recalc_downstream(self):
        wb = Workbook("t")
        ws = wb.sheets[0]
        ws.range(1, 1, 1, 3).value = [[1], [2], [3]]
        ws.set(4, 1, "=SUM(A1:A3)")
        self.assertEqual(ws._value(4, 1), 6)
        ws.range(1, 1, 1, 3).value = [[10], [20], [30]]  # 批量写入 → 增量重算
        self.assertEqual(ws._value(4, 1), 60)

    def test_replace_all_recalc_downstream(self):
        wb = Workbook("t")
        ws = wb.sheets[0]
        # 用文本值（不被数值化），替换后下游公式必须增量重算
        ws.range(1, 1, 1, 2).value = [["a1"], ["b1"]]
        ws.set(3, 1, '=A1&"!"')
        self.assertEqual(ws._value(3, 1), "a1!")
        n = ws.replace_all("1", "5")
        self.assertGreaterEqual(n, 2)
        self.assertEqual(ws._value(3, 1), "a5!")
        wb.undo()
        self.assertEqual(ws._value(3, 1), "a1!")


class TestXlsxStyleCache(unittest.TestCase):
    def test_shared_styles_interned_once(self):
        """500 个相同样式的单元格只登记一种样式（此前每格 deepcopy+repr）。"""
        from openpyxl import Workbook as XlWorkbook
        from openpyxl.styles import Font

        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        p = Path(tmp.name) / "styled.xlsx"
        xl = XlWorkbook()
        xws = xl.active
        bold = Font(bold=True, color="FF9C0006")
        for r in range(1, 501):
            for c in (1, 2, 3):
                cell = xws.cell(row=r, column=c)
                cell.value = r * c
                cell.font = bold
        xl.save(str(p))
        wb = xlsx_io.load_xlsx(p)
        self.assertLessEqual(len(wb.styles), 4)  # 默认 1 种 + 导入 1~3 种


class TestLinkCache(unittest.TestCase):
    def setUp(self):
        F._EXTERNAL_CACHE.clear()
        F._EXTERNAL_BOOKS.clear()
        F._EXTERNAL_BOOK_ORDER.clear()

    def tearDown(self):
        for wb in list(F._EXTERNAL_BOOKS.values()):
            try:
                wb.close()
            except Exception:
                pass
        F._EXTERNAL_BOOKS.clear()
        F._EXTERNAL_BOOK_ORDER.clear()

    def _make_data_file(self):
        from openpyxl import Workbook as XlWorkbook

        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        p = Path(tmp.name) / "外部数据.xlsx"
        xl = XlWorkbook()
        ws = xl.active
        for r in range(1, 11):
            ws.cell(row=r, column=1, value=f"k{r}")
            ws.cell(row=r, column=2, value=r * 100)
        xl.save(str(p))
        return p

    def test_same_file_multiple_ranges_opened_once(self):
        """核心缺陷回归：同一文件多个 LINK 区间不再反复打开文件。"""
        import openpyxl

        p = self._make_data_file()
        orig = openpyxl.load_workbook
        calls = []

        def counting(*a, **k):
            calls.append(1)
            return orig(*a, **k)

        with patch("openpyxl.load_workbook", side_effect=counting):
            v1 = F.f_link(str(p), "Sheet", "A1:B2")
            v2 = F.f_link(str(p), "Sheet", "A1:B2")   # 命中范围缓存
            v3 = F.f_link(str(p), "Sheet", "C1:C2")   # 新范围，但文件已打开
            v4 = F.f_link(str(p), "Sheet", None)      # 整表读取
        self.assertEqual(len(calls), 1)
        self.assertEqual(v1[0][0], "k1")
        self.assertEqual(v2, v1)
        self.assertEqual(v3[0][0], None)  # C 列为空
        self.assertEqual(len(v4), 10)

    def test_missing_file_raises_ref(self):
        with self.assertRaises(ExcelError) as ctx:
            F.f_link("Z:/不存在_的文件.xlsx", "Sheet", "A1:B2")
        self.assertEqual(str(ctx.exception), "#REF!")


if __name__ == "__main__":
    unittest.main()
