"""Core logic for cleaning and scoring creator (达人/KOL) lists.

The input is a CSV exported from wherever a team keeps its creator
database. Column names may be English or Chinese; both are recognised.
Everything here uses only the Python standard library.
"""

from __future__ import annotations

import csv
import math
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterable

# Canonical field -> accepted column names (English and Chinese).
ALIASES: dict[str, tuple[str, ...]] = {
    "name": ("name", "creator", "nickname", "达人昵称", "昵称", "达人名称", "名称", "达人"),
    "platform": ("platform", "平台"),
    "handle": ("handle", "account", "账号", "达人账号", "主页"),
    "followers": ("followers", "fans", "粉丝数", "粉丝量", "粉丝"),
    "avg_views": ("avg_views", "average_views", "平均播放", "平均播放量", "均播"),
    "engagement_rate": ("engagement_rate", "互动率", "赞藏率"),
    "category": ("category", "类目", "品类", "赛道"),
    "contact": ("contact", "联系方式", "微信", "邮箱"),
}


@dataclass
class Creator:
    name: str
    platform: str = ""
    handle: str = ""
    followers: float = 0.0
    avg_views: float = 0.0
    engagement_rate: float = 0.0  # percent, e.g. 3.2 means 3.2%
    category: str = ""
    contact: str = ""
    score: float = field(default=0.0)
    # Any other columns from the source table (优先级、来源、备注、销量区间…),
    # preserved verbatim so a curated list loses nothing in processing.
    extra: dict[str, str] = field(default_factory=dict)

    @property
    def key(self) -> str:
        """Identity used for de-duplication: platform + handle (or name)."""
        ident = self.handle or self.name
        return f"{self.platform.strip().lower()}::{ident.strip().lower()}"


def parse_number(raw: str | None) -> float:
    """Parse numbers like ``1.2万``, ``3.5w``, ``12,000`` or ``3.2%``."""
    if raw is None:
        return 0.0
    text = str(raw).strip().replace(",", "").replace("，", "")
    if not text or text in {"-", "—", "暂无", "未知"}:
        return 0.0
    multiplier = 1.0
    if text.endswith("%"):
        text = text[:-1]
    elif text[-1:] in {"万", "w", "W"}:
        multiplier, text = 10_000.0, text[:-1]
    elif text[-1:] in {"亿"}:
        multiplier, text = 100_000_000.0, text[:-1]
    elif text[-1:] in {"k", "K", "千"}:
        multiplier, text = 1_000.0, text[:-1]
    match = re.search(r"-?\d+(?:\.\d+)?", text)
    return float(match.group()) * multiplier if match else 0.0


def _field_map(fieldnames: Iterable[str]) -> dict[str, str]:
    """Map canonical field name -> actual CSV header."""
    headers = {h.strip(): h for h in fieldnames if h}
    mapping: dict[str, str] = {}
    for canonical, aliases in ALIASES.items():
        for alias in aliases:
            if alias in headers:
                mapping[canonical] = headers[alias]
                break
    return mapping


def creators_from_rows(rows: list[dict[str, str]]) -> list[Creator]:
    """Build creators from row dicts keyed by the original headers."""
    if not rows:
        return []
    mapping = _field_map(rows[0].keys())
    if "name" not in mapping:
        raise ValueError("表里找不到达人昵称列（name / 达人昵称），请检查表头。")
    creators = []
    for row in rows:
        def get(field_name: str) -> str:
            header = mapping.get(field_name)
            return (row.get(header) or "").strip() if header else ""

        name = get("name")
        if not name:
            continue
        mapped_headers = set(mapping.values())
        # Keep every unmapped column, even when empty in this row, so
        # working columns like 建联状态 survive into the export.
        extra = {
            header: (value or "").strip()
            for header, value in row.items()
            if header not in mapped_headers
        }
        creators.append(
            Creator(
                name=name,
                platform=get("platform"),
                handle=get("handle"),
                followers=parse_number(get("followers")),
                avg_views=parse_number(get("avg_views")),
                engagement_rate=parse_number(get("engagement_rate")),
                category=get("category"),
                contact=get("contact"),
                extra=extra,
            )
        )
    return creators


def load_creators(path: str | Path) -> list[Creator]:
    """Load creators from a CSV (UTF-8, BOM ok) or Excel .xlsx file."""
    path = Path(path)
    if path.suffix.lower() == ".xlsx":
        from .xlsx_io import read_xlsx_sheets

        creators: list[Creator] = []
        for sheet_name, rows in read_xlsx_sheets(path).items():
            if not rows or "name" not in _field_map(rows[0].keys()):
                continue  # 说明/口径这类非名单表跳过
            for creator in creators_from_rows(rows):
                creator.extra.setdefault("来源表", sheet_name)
                creators.append(creator)
        if not creators:
            raise ValueError("这个 Excel 里找不到达人名单表（需要达人昵称/达人列）。")
        return creators
    with open(path, newline="", encoding="utf-8-sig") as fh:
        reader = csv.DictReader(fh)
        if not reader.fieldnames:
            return []
        return creators_from_rows(list(reader))


EXPORT_HEADERS = [
    "排名", "达人昵称", "平台", "账号", "类目",
    "粉丝数", "平均播放", "互动率(%)", "评分", "联系方式", "建联话术",
]


def export_headers(creators: list[Creator]) -> list[str]:
    """Base export headers plus any preserved source columns, in order seen."""
    headers = list(EXPORT_HEADERS)
    for creator in creators:
        for key in creator.extra:
            if key not in headers:
                headers.append(key)
    return headers


def export_rows(
    creators: list[Creator], brand: str = "", product: str = ""
) -> list[list]:
    """Rows for Excel export, in export_headers(creators) order."""
    extra_keys = export_headers(creators)[len(EXPORT_HEADERS):]
    rows = []
    for i, c in enumerate(creators, 1):
        message = outreach_message(c, brand, product) if brand and product else ""
        rows.append([
            i, c.name, c.platform, c.handle, c.category,
            int(c.followers), int(c.avg_views), c.engagement_rate,
            c.score, c.contact, message,
            *[c.extra.get(key, "") for key in extra_keys],
        ])
    return rows


def score_creator(creator: Creator) -> float:
    """Transparent 0-100 score: reach 40, playback 40, engagement 20.

    Reach and playback use a log scale so a 10x bigger account is not
    automatically 10x "better" — small creators with strong playback
    can still rank well, which is the point for pure-commission tests.
    """
    reach = min(math.log10(creator.followers + 1) / 7, 1.0) * 40 if creator.followers else 0
    playback = min(math.log10(creator.avg_views + 1) / 7, 1.0) * 40 if creator.avg_views else 0
    engagement = min(creator.engagement_rate / 10, 1.0) * 20 if creator.engagement_rate else 0
    return round(reach + playback + engagement, 1)


def _merge_extra(target: Creator, source: Creator) -> None:
    """Fold source's preserved columns into target, keeping distinct values."""
    for key, value in source.extra.items():
        if not value:
            target.extra.setdefault(key, "")
            continue
        current = target.extra.get(key, "")
        if not current:
            target.extra[key] = value
        elif value not in current.split(" / "):
            target.extra[key] = f"{current} / {value}"


def clean_creators(creators: Iterable[Creator]) -> list[Creator]:
    """De-duplicate (keeping the record with most data) and rank by score."""
    best: dict[str, Creator] = {}
    for creator in creators:
        creator.score = score_creator(creator)
        existing = best.get(creator.key)
        if existing is None:
            best[creator.key] = creator
        elif _completeness(creator) > _completeness(existing):
            _merge_extra(creator, existing)
            best[creator.key] = creator
        else:
            _merge_extra(existing, creator)
    return sorted(best.values(), key=lambda c: c.score, reverse=True)


def _completeness(creator: Creator) -> int:
    return sum(
        bool(v)
        for v in (
            creator.handle,
            creator.followers,
            creator.avg_views,
            creator.engagement_rate,
            creator.category,
            creator.contact,
        )
    )


def outreach_message(creator: Creator, brand: str, product: str) -> str:
    """A short, editable first-contact message (建联话术)."""
    return (
        f"您好，我是{brand}的达人商务。看到您在{creator.platform or '平台'}"
        f"分享的{creator.category or '日常'}内容，和我们正在推广的{product}很契合。"
        "想邀请您做一期纯佣挂车测品：我们寄样、给专属佣金链接，您按自己的风格拍就行，"
        "不强制脚本。方便的话我把产品手卡和佣金政策发您看看？"
    )


def to_markdown(creators: list[Creator], brand: str = "", product: str = "") -> str:
    lines = [
        "# 达人建联清单",
        "",
        "| 排名 | 达人 | 平台 | 类目 | 粉丝 | 平均播放 | 互动率 | 评分 | 联系方式 |",
        "| --- | --- | --- | --- | ---: | ---: | ---: | ---: | --- |",
    ]
    for i, c in enumerate(creators, 1):
        lines.append(
            f"| {i} | {c.name} | {c.platform} | {c.category} | "
            f"{c.followers:,.0f} | {c.avg_views:,.0f} | {c.engagement_rate:.1f}% | "
            f"{c.score} | {c.contact} |"
        )
    if brand and product:
        lines += ["", "## 建联话术（逐条改好再发）", ""]
        for c in creators:
            lines.append(f"- **{c.name}**：{outreach_message(c, brand, product)}")
    return "\n".join(lines) + "\n"
