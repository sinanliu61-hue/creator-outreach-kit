import tempfile
import unittest
from pathlib import Path

from creator_outreach_kit.core import (
    Creator,
    clean_creators,
    load_creators,
    parse_number,
    score_creator,
)


class ParseNumberTest(unittest.TestCase):
    def test_chinese_units(self):
        self.assertEqual(parse_number("1.2万"), 12000)
        self.assertEqual(parse_number("3.5w"), 35000)
        self.assertEqual(parse_number("12,000"), 12000)
        self.assertEqual(parse_number("3.2%"), 3.2)
        self.assertEqual(parse_number("暂无"), 0.0)
        self.assertEqual(parse_number(""), 0.0)


class CleanCreatorsTest(unittest.TestCase):
    def test_dedup_keeps_most_complete_record(self):
        sparse = Creator(name="小明", platform="抖音", handle="xm")
        rich = Creator(
            name="小明", platform="抖音", handle="xm",
            followers=50000, avg_views=20000, engagement_rate=4.0,
            category="美食", contact="wechat-xm",
        )
        result = clean_creators([sparse, rich])
        self.assertEqual(len(result), 1)
        self.assertEqual(result[0].contact, "wechat-xm")

    def test_ranked_by_score(self):
        small = Creator(name="小", followers=1000, avg_views=500, engagement_rate=1)
        big = Creator(name="大", followers=500000, avg_views=200000, engagement_rate=5)
        result = clean_creators([small, big])
        self.assertEqual(result[0].name, "大")
        self.assertGreater(score_creator(big), score_creator(small))
        self.assertLessEqual(score_creator(big), 100)


class LoadCreatorsTest(unittest.TestCase):
    def test_chinese_headers(self):
        csv_text = (
            "达人昵称,平台,粉丝数,平均播放,互动率,类目\n"
            "示例达人A,抖音,1.7万,8万,4.5%,美食\n"
            "示例达人B,小红书,3200,5000,6%,早餐\n"
        )
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "creators.csv"
            path.write_text(csv_text, encoding="utf-8")
            creators = load_creators(path)
        self.assertEqual(len(creators), 2)
        self.assertEqual(creators[0].followers, 17000)
        self.assertEqual(creators[1].platform, "小红书")

    def test_missing_name_column_raises(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "bad.csv"
            path.write_text("平台,粉丝数\n抖音,1000\n", encoding="utf-8")
            with self.assertRaises(ValueError):
                load_creators(path)


if __name__ == "__main__":
    unittest.main()
