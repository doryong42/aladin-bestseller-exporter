"""Load Aladin category metadata from bundled CSV."""

from __future__ import annotations

import csv
from dataclasses import dataclass
from pathlib import Path

CSV_PATH = Path(__file__).resolve().parent / "aladin_categories.csv"

MALL_LABELS = {
    "국내도서": "Book",
    "외국도서": "Foreign",
    "전자책": "eBook",
    "음반": "Music",
    "DVD/블루레이": "DVD",
}

SEARCH_TARGETS = {
    "국내도서": "Book",
    "외국도서": "Foreign",
    "전자책": "eBook",
}


@dataclass(frozen=True)
class Category:
    cid: int
    name: str
    mall: str
    depth1: str
    depth2: str
    depth3: str
    depth4: str
    depth5: str

    @property
    def path(self) -> str:
        parts = [
            self.depth1,
            self.depth2,
            self.depth3,
            self.depth4,
            self.depth5,
        ]
        return " > ".join(p for p in parts if p)

    @property
    def search_target(self) -> str:
        return SEARCH_TARGETS.get(self.mall, "Book")


def load_categories() -> list[Category]:
    categories: list[Category] = []
    with CSV_PATH.open(encoding="utf-8", newline="") as f:
        reader = csv.DictReader(f)
        for row in reader:
            cid_raw = (row.get("CID") or "").strip()
            if not cid_raw.isdigit():
                continue
            categories.append(
                Category(
                    cid=int(cid_raw),
                    name=(row.get("카테고리명") or "").strip(),
                    mall=(row.get("몰") or "").strip(),
                    depth1=(row.get("1Depth") or "").strip(),
                    depth2=(row.get("2Depth") or "").strip(),
                    depth3=(row.get("3Depth") or "").strip(),
                    depth4=(row.get("4Depth") or "").strip(),
                    depth5=(row.get("5Depth") or "").strip(),
                )
            )
    return categories


def categories_for_mall(categories: list[Category], mall: str) -> list[Category]:
    return [c for c in categories if c.mall == mall]


def build_category_options(categories: list[Category], mall: str) -> list[tuple[str, int]]:
    """Return (display label, cid) sorted by path."""
    filtered = categories_for_mall(categories, mall)
    options: list[tuple[str, int]] = [("전체 (종합)", 0)]
    for cat in sorted(filtered, key=lambda c: c.path):
        label = f"{cat.path} [{cat.cid}]"
        options.append((label, cat.cid))
    return options


def filter_options(
    options: list[tuple[str, int]], query: str, limit: int = 200
) -> list[tuple[str, int]]:
    q = query.strip().casefold()
    if not q:
        return options[:limit]
    matched = [opt for opt in options if q in opt[0].casefold()]
    return matched[:limit]
