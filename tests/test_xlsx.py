import tempfile
import unittest
from pathlib import Path

from creator_outreach_kit.cli import main
from creator_outreach_kit.core import EXPORT_HEADERS, clean_creators, export_rows, load_creators
from creator_outreach_kit.xlsx_io import read_xlsx_rows, write_xlsx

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
        self.assertEqual(list(rows[0].keys()), EXPORT_HEADERS)
        self.assertEqual(rows[0]["达人昵称"], "示例达人A")
        self.assertIn("示例品牌", rows[0]["建联话术"])

    def test_export_rows_shape(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "creators.xlsx"
            write_xlsx(path, HEADERS, ROWS)
            creators = clean_creators(load_creators(path))
        rows = export_rows(creators)
        self.assertEqual(len(rows[0]), len(EXPORT_HEADERS))
        self.assertEqual(rows[0][0], 1)


if __name__ == "__main__":
    unittest.main()
