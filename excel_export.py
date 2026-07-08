"""Export bestseller rows to Excel."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

COLUMNS = [
    ("rank", "순위"),
    ("title", "도서명"),
    ("author", "저자"),
    ("publisher", "출판사"),
    ("pubDate", "출간일"),
    ("priceStandard", "정가"),
    ("priceSales", "판매가"),
    ("salesPoint", "세일즈포인트"),
    ("customerReviewRank", "평점"),
    ("isbn13", "ISBN13"),
    ("categoryName", "카테고리"),
    ("link", "알라딘 링크"),
]

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(color="FFFFFF", bold=True)
HEADER_ALIGNMENT = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _cell_value(item: dict[str, Any], key: str) -> Any:
    if key == "rank":
        return item.get("_rank")
    if key == "author":
        return item.get("author") or item.get("authorName") or ""
    return item.get(key, "")


def _write_sheet(
    ws,
    items: list[dict[str, Any]],
    *,
    meta: dict[str, Any] | None,
    extra_info: list[str] | None = None,
) -> None:
    if meta:
        ws["A1"] = "조회 정보"
        ws["A1"].font = Font(bold=True)
        info_lines = [
            f"조회 시각: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
            f"API 제목: {meta.get('title', '')}",
            f"카테고리: {meta.get('search_category_name') or meta.get('query', '')}",
            f"총 결과 수: {meta.get('total_results', len(items))}",
            f"저장 건수: {len(items)}",
        ]
        if extra_info:
            info_lines.extend(extra_info)
        for idx, line in enumerate(info_lines, start=2):
            ws[f"A{idx}"] = line
        start_row = len(info_lines) + 2
    else:
        start_row = 1

    for col_idx, (_, header) in enumerate(COLUMNS, start=1):
        cell = ws.cell(row=start_row, column=col_idx, value=header)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = HEADER_ALIGNMENT

    for row_idx, item in enumerate(items, start=start_row + 1):
        for col_idx, (key, _) in enumerate(COLUMNS, start=1):
            value = _cell_value(item, key)
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            if key == "link":
                cell.hyperlink = str(value)
                cell.style = "Hyperlink"
            elif key in {"priceStandard", "priceSales", "salesPoint"}:
                cell.number_format = "#,##0"
            elif key == "customerReviewRank":
                cell.number_format = "0.0"

    ws.freeze_panes = ws.cell(row=start_row + 1, column=1).coordinate
    if items:
        ws.auto_filter.ref = (
            f"A{start_row}:{get_column_letter(len(COLUMNS))}{start_row + len(items)}"
        )

    widths = {
        "rank": 8,
        "title": 42,
        "author": 18,
        "publisher": 16,
        "pubDate": 12,
        "priceStandard": 12,
        "priceSales": 12,
        "salesPoint": 14,
        "customerReviewRank": 8,
        "isbn13": 18,
        "categoryName": 20,
        "link": 36,
    }
    for col_idx, (key, _) in enumerate(COLUMNS, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = widths.get(key, 14)


def export_bestsellers_to_excel(
    items: list[dict[str, Any]],
    *,
    output_path: Path,
    sheet_title: str,
    meta: dict[str, Any] | None = None,
) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_title[:31]
    _write_sheet(ws, items, meta=meta)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path


def export_grouped_to_excel(
    groups: list[tuple[str, list[dict[str, Any]], list[str] | None]],
    *,
    output_path: Path,
    meta: dict[str, Any] | None = None,
) -> Path:
    """Save multiple sheets in one workbook.

    groups: list of (sheet_title, items, extra_info_lines).
    """
    wb = Workbook()
    default_ws = wb.active
    wb.remove(default_ws)

    for sheet_title, items, extra_info in groups:
        ws = wb.create_sheet(title=sheet_title[:31])
        _write_sheet(ws, items, meta=meta, extra_info=extra_info)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path


def default_output_path(category_label: str) -> Path:
    safe = "".join(ch if ch.isalnum() or ch in "._-" else "_" for ch in category_label)
    safe = safe.strip("_") or "bestseller"
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return Path.cwd() / f"aladin_bestseller_{safe}_{timestamp}.xlsx"
