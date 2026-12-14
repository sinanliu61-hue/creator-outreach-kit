import tempfile
import unittest
from pathlib import Path

from creator_outreach_kit.cli import main
from creator_outreach_kit.core import EXPORT_HEADERS, clean_creators, export_rows, load_creators
from creator_outreach_kit.core import export_headers
from creator_outreach_kit.xlsx_io import read_xlsx_rows, read_xlsx_sheets, write_workbook, write_xlsx

HEADERS = ["达人昵称", "平台", "账号", "粉丝数", "平均播放", "互动率", "类目", "联系方式"]
ROWS = [
    ["示例达人A", "抖音", "sample_a", "1.7万", "8万", "4.5%", "美食", ""],
    ["示例达人B", "小红书", "sample_b", 3200, 5000, 6, "早餐", "wechat-b"],
]


class XlsxRoundTripTest(unittest.TestCase):
    def test_write_then_read(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "creators.xlsx"
            write_xlsx(path, HEADERS, ROWS)
            rows = read_xlsx_rows(path)
        self.assertEqual(len(rows), 2)
        self.assertEqual(rows[0]["达人昵称"], "示例达人A")
        self.assertEqual(rows[1]["粉丝数"], "3200")

    def test_load_creators_from_xlsx(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "creators.xlsx"
            write_xlsx(path, HEADERS, ROWS)
            creators = clean_creators(load_creators(path))
        self.assertEqual(len(creators), 2)
        self.assertEqual(creators[0].name, "示例达人A")
        self.assertEqual(creators[0].followers, 17000)
        self.assertGreater(creators[0].score, 0)

    def test_cli_exports_xlsx_that_loads_back(self):
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "in.xlsx"
            out = Path(tmp) / "out.xlsx"
            write_xlsx(src, HEADERS, ROWS)
            code = main([str(src), "--brand", "示例品牌", "--product", "示例产品",
                         "-o", str(out)])
            self.assertEqual(code, 0)
            rows = read_xlsx_rows(out)
        self.assertEqual(list(rows[0].keys())[:len(EXPORT_HEADERS)], EXPORT_HEADERS)
        self.assertEqual(rows[0]["达人昵称"], "示例达人A")
        self.assertIn("示例品牌", rows[0]["建联话术"])

    def test_multi_sheet_curated_list_merges_and_preserves_columns(self):
        # A curated workbook: 说明 sheet first, then per-product sheets
        # with a 达人 header and extra columns that must survive.
        sheets = {
            "说明": (["项目", "内容"], [["表名", "示例建联表"]]),
            "核桃露建联表": (
                ["优先级", "达人", "粉丝", "来源", "备注"],
                [["P0", "示例达人A", "1.7w", "示例核桃露", "抖音号123"],
                 ["P1", "示例达人B", "3200", "竞品核桃露", ""]],
            ),
            "巴旦木奶建联表": (
                ["优先级", "达人", "粉丝", "来源", "备注"],
                [["P0", "示例达人A", "1.7w", "竞品巴旦木奶", ""],
                 ["P1", "示例达人C", "25w", "竞品巴旦木奶", ""]],
            ),
        }
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "curated.xlsx"
            write_workbook(path, sheets)
            self.assertEqual(
                list(read_xlsx_sheets(path)),
                ["说明", "核桃露建联表", "巴旦木奶建联表"],
            )
            creators = clean_creators(load_creators(path))
        # 示例达人A appears in both product sheets -> de-duplicated,
        # with both sources preserved.
        self.assertEqual(len(creators), 3)
        a = next(c for c in creators if c.name == "示例达人A")
        self.assertEqual(a.followers, 17000)
        self.assertIn("示例核桃露", a.extra["来源"])
        self.assertIn("竞品巴旦木奶", a.extra["来源"])
        self.assertIn("核桃露建联表", a.extra["来源表"])
        self.assertEqual(a.extra["优先级"], "P0")
        headers = export_headers(creators)
        for key in ("优先级", "来源", "备注", "来源表"):
            self.assertIn(key, headers)
        rows = export_rows(creators)
        self.assertTrue(all(len(r) == len(headers) for r in rows))

    def test_export_rows_shape(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "creators.xlsx"
            write_xlsx(path, HEADERS, ROWS)
            creators = clean_creators(load_creators(path))
        rows = export_rows(creators)
        self.assertEqual(len(rows[0]), len(export_headers(creators)))
        self.assertEqual(rows[0][0], 1)


if __name__ == "__main__":
    unittest.main()
