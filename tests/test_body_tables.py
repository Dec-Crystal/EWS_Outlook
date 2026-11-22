# -*- coding: utf-8 -*-
"""邮件正文表格识别 / 命名 / 保存 的单元测试。"""
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "mail_app"))

import body_tables as bt  # noqa: E402


HTML_TABLE = (
    "<html><body><p>报表</p>"
    "<table><tr><th>名称</th><th>数量</th></tr>"
    "<tr><td>苹果</td><td>10</td></tr>"
    "<tr><td>香蕉</td><td>20</td></tr></table></body></html>"
)


class TestExtract(unittest.TestCase):
    def test_html_table(self):
        tables = bt.extract_tables(HTML_TABLE, "")
        self.assertEqual(len(tables), 1)
        self.assertEqual(tables[0][0], ["名称", "数量"])
        self.assertEqual(tables[0][2], ["香蕉", "20"])

    def test_html_colspan(self):
        html = "<table><tr><td colspan='2'>合计</td></tr><tr><td>a</td><td>b</td></tr></table>"
        tables = bt.extract_tables(html, "")
        self.assertEqual(tables[0][0], ["合计", ""])

    def test_html_ignores_script(self):
        html = ("<table><tr><td>a</td><td>b</td></tr><tr><td>1</td><td>2</td></tr></table>"
                "<script><table><tr><td>x</td><td>y</td></tr></table></script>")
        self.assertEqual(len(bt.extract_tables(html, "")), 1)

    def test_markdown_table(self):
        tables = bt.extract_tables("", "项目|金额\n---|---\nA|100\nB|200")
        self.assertEqual(tables[0], [["项目", "金额"], ["A", "100"], ["B", "200"]])

    def test_tsv_table(self):
        tables = bt.extract_tables("", "名称\t单价\n甲\t1.5\n乙\t2.5")
        self.assertEqual(tables[0][1], ["甲", "1.5"])

    def test_spacing_table(self):
        tables = bt.extract_tables("", "名称    数量\n苹果    10\n香蕉    20")
        self.assertEqual(tables[0][0], ["名称", "数量"])

    def test_html_precedes_text(self):
        tables = bt.extract_tables(HTML_TABLE, "a\tb\n1\t2")
        self.assertEqual(tables[0][0], ["名称", "数量"])

    def test_no_table(self):
        self.assertEqual(bt.extract_tables("<p>Hello</p>", "普通正文\n第二行"), [])

    def test_clean_drops_empty_columns(self):
        rows = [["a", "b", ""], ["1", "2", ""]]
        self.assertEqual(bt.clean_matrix(rows), [["a", "b"], ["1", "2"]])

    def test_max_tables(self):
        html = "".join(
            f"<table><tr><td>a{i}</td><td>b</td></tr><tr><td>1</td><td>2</td></tr></table>"
            for i in range(bt.MAX_TABLES + 5)
        )
        self.assertEqual(len(bt.extract_tables(html, "")), bt.MAX_TABLES)


class TestNaming(unittest.TestCase):
    def test_strip_re_fw_prefix(self):
        name = bt.make_table_name("Re: Fwd: 周报", "2026-11-22T10:30:00", 1, 1)
        self.assertTrue(name.startswith("周报_20261122"))

    def test_illegal_chars(self):
        name = bt.make_table_name("a/b\\c:d?e*f", "2026-11-22T10:30:00", 1, 1)
        self.assertNotIn("/", name)
        self.assertTrue(name.endswith(".xlsx"))

    def test_multi_table_suffix(self):
        name = bt.make_table_name("报表", "2026-11-22T10:30:00", 3, 5)
        self.assertTrue(name.endswith("_3.xlsx"))

    def test_custom_template(self):
        name = bt.make_table_name("报表", "2026-11-22T10:30:00", 2, 1,
                                  ".csv", "{subject}-{date}-{time}")
        self.assertIn("103000", name)

    def test_empty_subject(self):
        name = bt.make_table_name("", "bad-ts", 1, 1)
        self.assertTrue(name.startswith("邮件表格_"))


class TestSave(unittest.TestCase):
    def test_save_xlsx(self):
        with tempfile.TemporaryDirectory() as d:
            msg = {"subject": "测试报表", "ts": "2026-11-22T10:30:00", "body_html": HTML_TABLE}
            r = bt.save_body_tables(msg, d, "xlsx")
            self.assertEqual(r["count"], 1)
            self.assertEqual(len(r["saved"]), 1)
            self.assertTrue(Path(r["saved"][0]).is_file())

    def test_save_csv_multiple(self):
        html = (HTML_TABLE +
                "<table><tr><td>A</td><td>B</td></tr><tr><td>1</td><td>2</td></tr></table>")
        with tempfile.TemporaryDirectory() as d:
            r = bt.save_body_tables({"subject": "双表", "ts": "2026-11-22", "body_html": html}, d, "csv")
            self.assertEqual(r["count"], 2)
            self.assertEqual(len(r["saved"]), 2)
            for f in r["saved"]:
                self.assertTrue(Path(f).is_file())

    def test_no_table_returns_reason(self):
        with tempfile.TemporaryDirectory() as d:
            r = bt.save_body_tables({"subject": "无表格", "body_html": "<p>hi</p>"}, d)
            self.assertEqual(r["saved"], [])
            self.assertIn("识别到表格", r["reason"])

    def test_preview(self):
        msg = {"subject": "预览", "ts": "2026-11-22", "body_html": HTML_TABLE}
        p = bt.preview_tables(msg)
        self.assertEqual(len(p), 1)
        self.assertEqual(p[0]["rows"], 3)
        self.assertEqual(p[0]["cols"], 2)
        self.assertEqual(len(p[0]["head"]), 3)

    def test_invalid_format(self):
        with tempfile.TemporaryDirectory() as d:
            with self.assertRaises(ValueError):
                bt.save_body_tables({"subject": "x", "body_html": HTML_TABLE}, d, "pdf")


if __name__ == "__main__":
    unittest.main()
