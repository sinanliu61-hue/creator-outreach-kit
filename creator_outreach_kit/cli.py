"""Command line entry point.

Example:
    python -m creator_outreach_kit creators.csv --brand 示例品牌 --product 示例产品 -o 清单.md
"""

from __future__ import annotations

import argparse
import sys

from pathlib import Path

from .core import clean_creators, export_headers, export_rows, load_creators, to_markdown
from .xlsx_io import write_xlsx


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="creator-outreach-kit",
        description="清洗、去重、评分达人名单，生成建联清单和话术。",
    )
    parser.add_argument("input", help="达人名单 CSV 或 Excel .xlsx（表头中英文均可）")
    parser.add_argument("--brand", default="", help="品牌名（生成话术时用）")
    parser.add_argument("--product", default="", help="产品名（生成话术时用）")
    parser.add_argument("--top", type=int, default=0, help="只保留评分前 N 位")
    parser.add_argument("--platform", default="", help="名单没写平台时默认填的平台，如 抖音")
    parser.add_argument(
        "-o", "--output", default="",
        help="输出文件：.xlsx 导出 Excel，.md 导出 Markdown，不填则打印 Markdown",
    )
    args = parser.parse_args(argv)

    try:
        loaded = load_creators(args.input)
        if args.platform:
            for creator in loaded:
                creator.platform = creator.platform or args.platform
        creators = clean_creators(loaded)
    except (OSError, ValueError) as exc:
        print(f"读取失败：{exc}", file=sys.stderr)
        return 1
    if args.top > 0:
        creators = creators[: args.top]

    if args.output and Path(args.output).suffix.lower() == ".xlsx":
        write_xlsx(
            args.output,
            export_headers(creators),
            export_rows(creators, brand=args.brand, product=args.product),
        )
        print(f"已生成 {args.output}，共 {len(creators)} 位达人。")
        return 0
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
