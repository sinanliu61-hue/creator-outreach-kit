"""Command line entry point.

Example:
    python -m creator_outreach_kit creators.csv --brand 示例品牌 --product 示例产品 -o 清单.md
"""

from __future__ import annotations

import argparse
import sys

from .core import clean_creators, load_creators, to_markdown


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="creator-outreach-kit",
        description="清洗、去重、评分达人名单，生成建联清单和话术。",
    )
    parser.add_argument("csv", help="达人名单 CSV（表头中英文均可）")
    parser.add_argument("--brand", default="", help="品牌名（生成话术时用）")
    parser.add_argument("--product", default="", help="产品名（生成话术时用）")
    parser.add_argument("--top", type=int, default=0, help="只保留评分前 N 位")
    parser.add_argument("-o", "--output", default="", help="输出 Markdown 文件，不填则打印")
    args = parser.parse_args(argv)

    try:
        creators = clean_creators(load_creators(args.csv))
    except (OSError, ValueError) as exc:
        print(f"读取失败：{exc}", file=sys.stderr)
        return 1
    if args.top > 0:
        creators = creators[: args.top]

    text = to_markdown(creators, brand=args.brand, product=args.product)
    if args.output:
        with open(args.output, "w", encoding="utf-8") as fh:
            fh.write(text)
        print(f"已生成 {args.output}，共 {len(creators)} 位达人。")
    else:
        print(text)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
