"""Aladin Open API client for bestseller lists."""

from __future__ import annotations

from typing import Any

import requests

API_URL = "http://www.aladin.co.kr/ttb/api/ItemList.aspx"
API_VERSION = "20131101"
DEFAULT_TIMEOUT = 30
PAGE_SIZE = 50          # 알라딘 API 실제 응답 상한
DEFAULT_BESTSELLER_COUNT = 200


class AladinApiError(Exception):
    """Raised when the Aladin API returns an error response."""


def _normalize_items(payload: dict[str, Any]) -> list[dict[str, Any]]:
    items = payload.get("item")
    if items is None:
        return []
    if isinstance(items, dict):
        return [items]
    return list(items)


def fetch_bestsellers(
    ttb_key: str,
    *,
    category_id: int = 0,
    search_target: str = "Book",
    max_results: int = 100,
    start: int = 1,
) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    """Fetch bestseller books from Aladin Open API."""
    params = {
        "ttbkey": ttb_key.strip(),
        "QueryType": "Bestseller",
        "MaxResults": max(1, min(max_results, 100)),
        "start": max(1, start),
        "SearchTarget": search_target,
        "CategoryId": category_id,
        "output": "js",
        "Version": API_VERSION,
        "outofStockfilter": 0,
        "OptResult": "customerReviewRank",
    }

    response = requests.get(API_URL, params=params, timeout=DEFAULT_TIMEOUT)
    response.raise_for_status()
    payload = response.json()

    if payload.get("errorCode"):
        message = payload.get("errorMessage") or "알 수 없는 API 오류"
        raise AladinApiError(f"[{payload['errorCode']}] {message}")

    items = _normalize_items(payload)
    meta = {
        "title": payload.get("title", ""),
        "total_results": int(payload.get("totalResults") or 0),
        "start_index": int(payload.get("startIndex") or start),
        "items_per_page": int(payload.get("itemsPerPage") or len(items)),
        "query": payload.get("query", ""),
        "search_category_name": payload.get("searchCategoryName", ""),
        "search_category_id": payload.get("searchCategoryId", category_id),
    }
    return items, meta


def fetch_bestsellers_top(
    ttb_key: str,
    *,
    category_id: int = 0,
    search_target: str = "Book",
    count: int = DEFAULT_BESTSELLER_COUNT,
) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    """Fetch up to `count` bestsellers, paging through API results.

    The Aladin API caps each response at PAGE_SIZE items regardless of
    MaxResults, so we increment the page number until we have enough items
    or the API returns an empty page.
    """
    all_items: list[dict[str, Any]] = []
    meta: dict[str, Any] = {}
    page = 1

    while len(all_items) < count:
        batch_size = min(count - len(all_items), PAGE_SIZE)
        items, meta = fetch_bestsellers(
            ttb_key,
            category_id=category_id,
            search_target=search_target,
            max_results=batch_size,
            start=page,
        )
        if not items:
            break
        all_items.extend(items)

        # totalResults 기준으로 더 가져올 항목이 없으면 종료
        total_available = int(meta.get("total_results") or 0)
        if total_available and len(all_items) >= min(count, total_available):
            break

        page += 1

    return all_items[:count], meta
