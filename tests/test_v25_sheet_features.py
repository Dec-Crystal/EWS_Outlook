# -*- coding: utf-8 -*-
"""v2.5 测试：条件格式（模型/渲染/xlsx与JSON往返）与透视表生成器。"""
import json
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from sheet_app import pivot as pivotlib  # noqa: E402
from sheet_app import xlsx_io  # noqa: E402
from sheet_app.api import SheetApi  # noqa: E402
from sheet_app.model import Workbook  # noqa: E402


class TestCondFormatModel(unittest.TestCase):
    def _ws(self):
        wb = Workbook("t")
        ws = wb.sheets[0]
        ws.range(1, 1, 5, 3).value = [[50, 120, "", "文本x", 80],
                                      [30, 200, None, "abc", 5],
                                      [99, 100, 0, "y", 150]]
        return wb, ws

    def test_gt_rule(self):
        wb, ws = self._ws()
        ws.add_cond_format((2, 1, 2, 5), "gt", 100, style={"bg": "#FFC7CE"})
        self.assertEqual(ws.cond_style(2, 1), {"bg": "#FFC7CE"})   # B1=120 > 100
        self.assertEqual(ws.cond_style(2, 2), {"bg": "#FFC7CE"})   # B2=200 > 100
        self.assertEqual(ws.cond_style(2, 3), {})                  # B3=100 不大于 100
        self.assertEqual(ws.cond_style(1, 1), {})                  # A 列不在规则范围内

    def test_between_rule(self):
        wb, ws = self._ws()
        ws.add_cond_format((1, 1, 5, 5), "between", 60, 120)
        self.assertTrue(ws.cond_style(2, 1))   # B1=120 边界命中
        self.assertTrue(ws.cond_style(5, 1))   # E1=80 命中
        self.assertFalse(ws.cond_style(1, 1))  # A1=50 不命中
        self.assertFalse(ws.cond_style(5, 3))  # E3=150 不命中

    def test_blank_and_not_blank(self):
        wb, ws = self._ws()
        ws.add_cond_format((3, 1, 3, 5), "blank")
        self.assertTrue(ws.cond_style(3, 1))   # C1="" 命中
        self.assertTrue(ws.cond_style(3, 2))   # C2=None 命中
        self.assertFalse(ws.cond_style(3, 3))  # C3=0 非空
        ws.add_cond_format((1, 1, 1, 5), "not_blank")
        self.assertTrue(ws.cond_style(1, 1))   # A1=50 非空

    def test_contains_rule(self):
        wb, ws = self._ws()
        ws.add_cond_format((4, 1, 4, 5), "contains", "x")
        self.assertTrue(ws.cond_style(4, 1))   # 文本x
        self.assertFalse(ws.cond_style(4, 2))

    def test_display_style_merges_patch(self):
        wb, ws = self._ws()
        ws.add_cond_format((1, 1, 1, 5), "lt", 60, style={"bg": "#FFD700", "bold": True})
        st = ws.display_style(1, 1)  # 50 < 60
        self.assertEqual(st["bg"], "#FFD700")
        self.assertTrue(st["bold"])
        st2 = ws.display_style(2, 1)  # 120 不命中 → 基础样式
        self.assertIsNone(st2["bg"])

    def test_remove_and_default_style(self):
        wb, ws = self._ws()
        rule = ws.add_cond_format((1, 1, 1, 5), "gt", 0)  # 不传 style → 默认淡黄
        self.assertEqual(rule["style"], {"bg": "#FFF3CD"})
        self.assertEqual(ws.remove_cond_format(rule["id"]), 1)
        self.assertEqual(ws.cond_formats, [])
        self.assertEqual(ws.remove_cond_format("不存在"), 0)

    def test_invalid_op_rejected(self):
        wb, ws = self._ws()
        with self.assertRaises(ValueError):
            ws.add_cond_format((1, 1, 2, 2), ">", 1)

    def test_missing_value_rejected(self):
        wb, ws = self._ws()
        with self.assertRaises(ValueError):
            ws.add_cond_format((1, 1, 2, 2), "gt", None)
        with self.assertRaises(ValueError):
            ws.add_cond_format((1, 1, 2, 2), "between", 1, value2=None)


class TestCondFormatApiAndRoundtrip(unittest.TestCase):
    def test_api_add_list_remove_and_grid_render(self):
        api = SheetApi()
        ws = api.wb.sheets[0]
        ws.set(1, 1, 150)
        r = api.sheet_cond_format_add("Sheet1", "A1:B5", "gt", 100,
                                      style={"bg": "#FF0000"})["data"]
        self.assertIn("id", r)
        listing = api.sheet_cond_formats("Sheet1")["data"]
        self.assertEqual(len(listing["rules"]), 1)
        self.assertEqual(listing["rules"][0]["ref"], "A1:B5")
        # 网格渲染使用显示样式（含条件格式覆盖）
        grid = api.sheet_grid("Sheet1", 1, 1, 2, 2)["data"]
        self.assertEqual(grid["styles"][0][0]["bg"], "#FF0000")
        removed = api.sheet_cond_format_remove("Sheet1", listing["rules"][0]["id"])["data"]
        self.assertEqual(removed["removed"], 1)

    def test_xlsx_roundtrip_cellis(self):
        api = SheetApi()
        ws = api.wb.sheets[0]
        ws.range(1, 1, 1, 5).value = [[10, 200, 30, 400, 50]]
        api.sheet_cond_format_add("Sheet1", "A1:E1", "gt", 100, style={"bg": "#FFC7CE", "bold": True})
        api.sheet_cond_format_add("Sheet1", "A1:E1", "between", 20, 60, style={"bg": "#C6EFCE"})
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        p = Path(tmp.name) / "cf.xlsx"
        xlsx_io.save_xlsx(api.wb, p)
        loaded = xlsx_io.load_xlsx(p)
        rules = loaded.sheets[0].cond_formats
        self.assertEqual(len(rules), 2)
        ops = {r["op"] for r in rules}
        self.assertEqual(ops, {"gt", "between"})
        bg_found = {r.get("style", {}).get("bg") for r in rules}
        self.assertIn("#FFC7CE", bg_found)

    def test_json_roundtrip(self):
        api = SheetApi()
        ws = api.wb.sheets[0]
        ws.set(1, 1, 5)
        api.sheet_cond_format_add("Sheet1", "A1:A9", "lt", 10, style={"bg": "#ABCDEF"})
        data = xlsx_io.to_dict(api.wb)
        text = json.dumps(data, ensure_ascii=False)
        loaded = xlsx_io.from_dict(json.loads(text))
        rules = loaded.sheets[0].cond_formats
        self.assertEqual(len(rules), 1)
        self.assertEqual(rules[0]["range"], (1, 1, 1, 9))
        self.assertEqual(rules[0]["style"]["bg"], "#ABCDEF")


class TestPivot(unittest.TestCase):
    def _seed(self, wb=None):
        wb = wb or Workbook("t")
        ws = wb.sheets[0]
        ws.range(1, 1, 6, 6).value = [
            ["部门", "产品", "金额", "数量", "城市", "日期"],
            ["交易", "债券", 100, 2, "北京", "2026-01-05"],
            ["交易", "股票", 200, 1, "上海", "2026-01-06"],
            ["研究", "债券", 50, 5, "北京", "2026-01-07"],
            ["交易", "债券", 30, 1, "上海", "2026-01-08"],
            ["研究", "股票", 70, 3, "上海", "2026-01-09"],
        ]
        return ws

    def test_group_sum_with_totals(self):
        ws = self._seed()
        result = pivotlib.generate(ws.book, "Sheet1", None, 1,
                                   rows=["部门"], cols=None,
                                   values=[{"col": "金额", "agg": "sum"}], totals=True)
        self.assertTrue(result["sheet"].startswith("透视_"))
        target = ws.book.get_sheet(result["sheet"])
        # 表头：部门 | 金额（求和）
        self.assertEqual(target._value(1, 1), "部门")
        self.assertEqual(target._value(2, 1), "金额（求和）")
        # 交易 = 100+200+30 = 330；研究 = 50+70 = 120
        self.assertEqual(target._value(1, 2), "交易")
        self.assertEqual(target._value(2, 2), 330)
        self.assertEqual(target._value(1, 3), "研究")
        self.assertEqual(target._value(2, 3), 120)
        # 总计行
        self.assertEqual(target._value(1, 4), "总计")
        self.assertEqual(target._value(2, 4), 450)
        self.assertEqual(result["group_count"], 2)

    def test_crosstab(self):
        ws = self._seed()
        result = pivotlib.generate(ws.book, "Sheet1", None, 1,
                                   rows=["部门"], cols="产品",
                                   values=[{"col": "金额", "agg": "sum"}], totals=True)
        target = ws.book.get_sheet(result["sheet"])
        # 表头：部门 | 债券 · 金额（求和） | 股票 · 金额（求和）
        self.assertEqual(target._value(2, 1), "债券 · 金额（求和）")
        self.assertEqual(target._value(3, 1), "股票 · 金额（求和）")
        # 交易行：债券 130（100+30）、股票 200
        row_trade = 2
        self.assertEqual(target._value(2, row_trade), 130)
        self.assertEqual(target._value(3, row_trade), 200)
        # 研究行：债券 50、股票 70
        self.assertEqual(target._value(2, 3), 50)
        self.assertEqual(target._value(3, 3), 70)

    def test_count_and_avg_agg(self):
        ws = self._seed()
        result = pivotlib.generate(ws.book, "Sheet1", None, 1,
                                   rows=["部门"], cols=None,
                                   values=[{"col": "数量", "agg": "count"},
                                           {"col": "金额", "agg": "avg"}], totals=False)
        target = ws.book.get_sheet(result["sheet"])
        self.assertEqual(target._value(2, 1), "数量（计数）")
        self.assertEqual(target._value(3, 1), "金额（平均）")
        # 交易 3 行；均值 (100+200+30)/3 = 110
        self.assertEqual(target._value(2, 2), 3)
        self.assertEqual(target._value(3, 2), 110)

    def test_multi_group_keys(self):
        ws = self._seed()
        result = pivotlib.generate(ws.book, "Sheet1", None, 1,
                                   rows=["部门", "城市"], cols=None,
                                   values=[{"col": "金额", "agg": "sum"}], totals=False)
        target = ws.book.get_sheet(result["sheet"])
        # 组合分组（按字符串排序）：交易/上海、交易/北京、研究/上海、研究/北京
        self.assertEqual(result["group_count"], 4)
        self.assertEqual(target._value(1, 2), "交易")
        self.assertEqual(target._value(2, 2), "上海")
        self.assertEqual(target._value(3, 2), 230)
        self.assertEqual(target._value(1, 3), "交易")
        self.assertEqual(target._value(2, 3), "北京")
        self.assertEqual(target._value(3, 3), 100)

    def test_api_entry_and_validation(self):
        ws = self._seed()
        api = SheetApi()
        api.wb = ws.book  # 复用种子数据
        r = api.sheet_pivot("Sheet1", None, 1, ["部门"], None,
                            [{"col": "金额", "agg": "sum"}], True)["data"]
        self.assertIn("sheet", r)
        # 校验错误路径
        for kwargs, msg in [
            (dict(rows=[], cols=None, values=[{"col": "金额", "agg": "sum"}]), "分组列"),
            (dict(rows=["部门"], cols=None, values=[]), "值列"),
            (dict(rows=["不存在列"], cols=None, values=[{"col": "金额", "agg": "sum"}]), "表头"),
            (dict(rows=["部门"], cols=None, values=[{"col": "金额", "agg": "median"}]), "聚合"),
        ]:
            result = api.sheet_pivot("Sheet1", None, 1, kwargs["rows"], kwargs["cols"],
                                     kwargs["values"], True)
            self.assertFalse(result["ok"], msg)
            self.assertIn(msg, result["error"])

    def test_string_numbers_coerced(self):
        """金额以文本形式（含千分位逗号）写入也应参与求和。"""
        wb = Workbook("t")
        ws = wb.sheets[0]
        ws.range(1, 1, 2, 3).value = [["部门", "金额"], ["A", "1,050.5"], ["B", 100]]
        result = pivotlib.generate(wb, "Sheet1", None, 1, ["部门"], None,
                                  values=[{"col": "金额", "agg": "sum"}], totals=True)
        target = wb.get_sheet(result["sheet"])
        self.assertEqual(target._value(2, 2), 1050.5)
        self.assertEqual(target._value(2, 3), 100)
        self.assertEqual(target._value(2, 4), 1150.5)

    def test_empty_region_rejected(self):
        wb = Workbook("t")
        result = SheetApi().sheet_pivot("Sheet1", None, 1, ["部门"], None,
                                        [{"col": "金额", "agg": "sum"}], True)
        self.assertFalse(result["ok"])


if __name__ == "__main__":
    unittest.main()
