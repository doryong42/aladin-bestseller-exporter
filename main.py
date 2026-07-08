"""Aladin bestseller exporter GUI."""

from __future__ import annotations

import threading
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, ttk

from aladin_client import (
    DEFAULT_BESTSELLER_COUNT,
    AladinApiError,
    fetch_bestsellers_top,
)
from categories import build_category_options, filter_options, load_categories
from config import load_config, save_config
from excel_export import (
    default_output_path,
    export_grouped_to_excel,
)

APP_TITLE = f"알라딘 베스트셀러 {DEFAULT_BESTSELLER_COUNT}권 → 엑셀"
MALLS = ["국내도서", "외국도서", "전자책"]
DEFAULT_STEADY_YEARS = 3


def _parse_pub_year(pub_date: str) -> int | None:
    if not pub_date:
        return None
    text = str(pub_date).strip()[:4]
    try:
        return int(text)
    except ValueError:
        return None


def split_by_pubdate(
    items: list[dict], threshold_years: int
) -> tuple[list[dict], list[dict]]:
    """Split items into (bestseller_recent, steadyseller_old).

    Books whose publication year is <= (current_year - threshold_years)
    are treated as steady sellers.
    """
    current_year = datetime.now().year
    cutoff = current_year - threshold_years
    recent: list[dict] = []
    steady: list[dict] = []
    for item in items:
        year = _parse_pub_year(item.get("pubDate", ""))
        if year is not None and year <= cutoff:
            steady.append(item)
        else:
            recent.append(item)
    return recent, steady


class AladinBestsellerApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("980x720")
        self.minsize(860, 620)

        self.categories = load_categories()
        self.current_items: list[dict] = []
        self.current_bestsellers: list[dict] = []
        self.current_steadysellers: list[dict] = []
        self.current_meta: dict = {}
        self.current_category_label = "전체 (종합)"
        self._category_options: list[tuple[str, int]] = []
        self.steady_years_var = tk.IntVar(value=DEFAULT_STEADY_YEARS)

        self._build_ui()
        self._load_saved_settings()
        self._refresh_category_list()

    def _build_ui(self) -> None:
        root = ttk.Frame(self, padding=12)
        root.pack(fill=tk.BOTH, expand=True)

        api_frame = ttk.LabelFrame(root, text="알라딘 Open API 설정", padding=10)
        api_frame.pack(fill=tk.X)

        ttk.Label(
            api_frame,
            text="TTBKey (알라딘 OpenAPI 발급 키)",
        ).grid(row=0, column=0, sticky=tk.W)
        self.api_key_var = tk.StringVar()
        api_entry = ttk.Entry(api_frame, textvariable=self.api_key_var, show="*")
        api_entry.grid(row=0, column=1, sticky=tk.EW, padx=(8, 8))
        self.show_key_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            api_frame,
            text="키 표시",
            variable=self.show_key_var,
            command=lambda: api_entry.configure(
                show="" if self.show_key_var.get() else "*"
            ),
        ).grid(row=0, column=2, sticky=tk.W)
        ttk.Button(api_frame, text="키 저장", command=self._save_api_key).grid(
            row=0, column=3, padx=(8, 0)
        )
        api_frame.columnconfigure(1, weight=1)

        ttk.Label(
            api_frame,
            text="키 발급: 알라딘 → 마이페이지 → OpenAPI 신청 (1~2일 소요)",
            foreground="#555555",
        ).grid(row=1, column=0, columnspan=4, sticky=tk.W, pady=(6, 0))

        select_frame = ttk.LabelFrame(root, text="항목 선택", padding=10)
        select_frame.pack(fill=tk.BOTH, expand=False, pady=(12, 0))

        ttk.Label(select_frame, text="몰").grid(row=0, column=0, sticky=tk.W)
        self.mall_var = tk.StringVar(value=MALLS[0])
        mall_combo = ttk.Combobox(
            select_frame,
            textvariable=self.mall_var,
            values=MALLS,
            state="readonly",
            width=16,
        )
        mall_combo.grid(row=0, column=1, sticky=tk.W, padx=(8, 16))
        mall_combo.bind("<<ComboboxSelected>>", lambda _e: self._refresh_category_list())

        ttk.Label(select_frame, text="카테고리 검색").grid(row=0, column=2, sticky=tk.W)
        self.search_var = tk.StringVar()
        search_entry = ttk.Entry(select_frame, textvariable=self.search_var)
        search_entry.grid(row=0, column=3, sticky=tk.EW, padx=(8, 0))
        self.search_var.trace_add("write", lambda *_: self._refresh_category_list())
        select_frame.columnconfigure(3, weight=1)

        list_frame = ttk.Frame(select_frame)
        list_frame.grid(row=1, column=0, columnspan=4, sticky=tk.NSEW, pady=(10, 0))
        select_frame.rowconfigure(1, weight=1)

        self.category_list = tk.Listbox(
            list_frame,
            height=10,
            exportselection=False,
            activestyle="dotbox",
        )
        scrollbar = ttk.Scrollbar(
            list_frame, orient=tk.VERTICAL, command=self.category_list.yview
        )
        self.category_list.configure(yscrollcommand=scrollbar.set)
        self.category_list.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.category_list.bind("<<ListboxSelect>>", self._on_category_select)

        action_frame = ttk.Frame(root)
        action_frame.pack(fill=tk.X, pady=(12, 0))

        ttk.Button(
            action_frame,
            text=f"베스트셀러 {DEFAULT_BESTSELLER_COUNT}권 조회",
            command=self._fetch_bestsellers,
        ).pack(side=tk.LEFT)
        ttk.Button(
            action_frame,
            text="엑셀로 저장",
            command=self._export_excel,
        ).pack(side=tk.LEFT, padx=(8, 0))

        ttk.Label(action_frame, text="스테디셀러 기준 (출간 후 N년 이상):").pack(
            side=tk.LEFT, padx=(16, 4)
        )
        steady_spin = ttk.Spinbox(
            action_frame,
            from_=1,
            to=30,
            width=4,
            textvariable=self.steady_years_var,
            command=self._resplit_and_render,
        )
        steady_spin.pack(side=tk.LEFT)

        self.status_var = tk.StringVar(value="카테고리를 선택한 뒤 조회를 눌러주세요.")
        ttk.Label(action_frame, textvariable=self.status_var).pack(
            side=tk.LEFT, padx=(16, 0)
        )

        preview_frame = ttk.LabelFrame(root, text="미리보기", padding=10)
        preview_frame.pack(fill=tk.BOTH, expand=True, pady=(12, 0))

        self.preview_notebook = ttk.Notebook(preview_frame)
        self.preview_notebook.pack(fill=tk.BOTH, expand=True)

        self.tree_best = self._build_preview_tree(self.preview_notebook, "베스트셀러")
        self.tree_steady = self._build_preview_tree(self.preview_notebook, "스테디셀러")

    def _build_preview_tree(self, parent: ttk.Notebook, tab_title: str) -> ttk.Treeview:
        frame = ttk.Frame(parent)
        parent.add(frame, text=tab_title)

        columns = (
            "rank",
            "title",
            "author",
            "publisher",
            "pubDate",
            "priceSales",
            "salesPoint",
            "customerReviewRank",
        )
        tree = ttk.Treeview(frame, columns=columns, show="headings", height=16)
        headings = {
            "rank": ("순위", 50),
            "title": ("도서명", 280),
            "author": ("저자", 110),
            "publisher": ("출판사", 100),
            "pubDate": ("출간일", 90),
            "priceSales": ("판매가", 80),
            "salesPoint": ("세일즈포인트", 100),
            "customerReviewRank": ("별점", 60),
        }
        center_cols = {
            "rank",
            "pubDate",
            "priceSales",
            "salesPoint",
            "customerReviewRank",
        }
        for col, (text, width) in headings.items():
            tree.heading(col, text=text)
            tree.column(
                col, width=width, anchor=tk.CENTER if col in center_cols else tk.W
            )

        scroll = ttk.Scrollbar(frame, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscrollcommand=scroll.set)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll.pack(side=tk.RIGHT, fill=tk.Y)
        return tree

        footer = ttk.Label(
            root,
            text="출처 표기: 도서 DB 제공 - 알라딘 인터넷서점(www.aladin.co.kr)",
            foreground="#666666",
        )
        footer.pack(anchor=tk.W, pady=(8, 0))

    def _load_saved_settings(self) -> None:
        config = load_config()
        saved_key = config.get("ttb_key", "")
        saved_mall = config.get("mall", MALLS[0])
        if saved_key:
            self.api_key_var.set(saved_key)
        if saved_mall in MALLS:
            self.mall_var.set(saved_mall)

    def _save_api_key(self) -> None:
        key = self.api_key_var.get().strip()
        if not key:
            messagebox.showwarning("저장", "TTBKey를 입력해주세요.")
            return
        save_config({"ttb_key": key, "mall": self.mall_var.get()})
        messagebox.showinfo("저장", "API 키를 저장했습니다.")

    def _refresh_category_list(self) -> None:
        mall = self.mall_var.get()
        self._category_options = build_category_options(self.categories, mall)
        filtered = filter_options(self._category_options, self.search_var.get())

        self.category_list.delete(0, tk.END)
        for label, _cid in filtered:
            self.category_list.insert(tk.END, label)

        if filtered:
            self.category_list.selection_set(0)
            self.current_category_label = filtered[0][0]
        self.status_var.set(f"{mall} 카테고리 {len(filtered)}개 표시")

    def _on_category_select(self, _event=None) -> None:
        selection = self.category_list.curselection()
        if not selection:
            return
        label = self.category_list.get(selection[0])
        self.current_category_label = label

    def _selected_category(self) -> tuple[str, int]:
        selection = self.category_list.curselection()
        if not selection:
            return "전체 (종합)", 0
        label = self.category_list.get(selection[0])
        filtered = filter_options(
            self._category_options, self.search_var.get(), limit=10000
        )
        for opt_label, cid in filtered:
            if opt_label == label:
                return opt_label, cid
        return label, 0

    def _search_target(self) -> str:
        from categories import SEARCH_TARGETS

        return SEARCH_TARGETS.get(self.mall_var.get(), "Book")

    def _fetch_bestsellers(self) -> None:
        key = self.api_key_var.get().strip()
        if not key:
            messagebox.showwarning("조회", "알라딘 TTBKey를 입력해주세요.")
            return

        label, category_id = self._selected_category()
        self.current_category_label = label
        self.status_var.set("조회 중...")
        self.update_idletasks()

        thread = threading.Thread(
            target=self._fetch_worker,
            args=(key, category_id, self._search_target(), label),
            daemon=True,
        )
        thread.start()

    def _fetch_worker(
        self, key: str, category_id: int, search_target: str, label: str
    ) -> None:
        try:
            from aladin_client import PAGE_SIZE

            collected: list[dict] = []
            page = 1
            while len(collected) < DEFAULT_BESTSELLER_COUNT:
                self.after(
                    0,
                    lambda n=len(collected): self.status_var.set(
                        f"조회 중... {n}건 수집 완료"
                    ),
                )
                batch_size = min(DEFAULT_BESTSELLER_COUNT - len(collected), PAGE_SIZE)
                from aladin_client import fetch_bestsellers

                items, meta = fetch_bestsellers(
                    key,
                    category_id=category_id,
                    search_target=search_target,
                    max_results=batch_size,
                    start=page,
                )
                if not items:
                    break
                collected.extend(items)
                total_available = int(meta.get("total_results") or 0)
                if total_available and len(collected) >= min(
                    DEFAULT_BESTSELLER_COUNT, total_available
                ):
                    break
                page += 1

            collected = collected[:DEFAULT_BESTSELLER_COUNT]
            for idx, item in enumerate(collected, start=1):
                item["_rank"] = idx
            self.after(0, lambda: self._on_fetch_success(collected, meta, label))
        except AladinApiError as exc:
            self.after(0, lambda: self._on_fetch_error(str(exc)))
        except Exception as exc:  # noqa: BLE001 - show user-friendly message
            self.after(0, lambda: self._on_fetch_error(f"조회 실패: {exc}"))

    def _on_fetch_success(self, items: list[dict], meta: dict, label: str) -> None:
        self.current_items = items
        self.current_meta = meta
        self._resplit_and_render()
        category_name = meta.get("search_category_name") or label
        self.status_var.set(
            f"{category_name} · 베스트셀러 {len(self.current_bestsellers)}권 / "
            f"스테디셀러 {len(self.current_steadysellers)}권 (총 {len(items)}권 조회)"
        )

    def _on_fetch_error(self, message: str) -> None:
        self.status_var.set(message)
        messagebox.showerror("조회 오류", message)

    def _resplit_and_render(self) -> None:
        if not self.current_items:
            return
        try:
            years = int(self.steady_years_var.get())
        except (TypeError, tk.TclError):
            years = DEFAULT_STEADY_YEARS
        recent, steady = split_by_pubdate(self.current_items, years)
        self.current_bestsellers = recent
        self.current_steadysellers = steady
        self._render_preview(self.tree_best, recent)
        self._render_preview(self.tree_steady, steady)

    def _render_preview(self, tree: ttk.Treeview, items: list[dict]) -> None:
        tree.delete(*tree.get_children())
        for item in items:
            rating = item.get("customerReviewRank", "")
            tree.insert(
                "",
                tk.END,
                values=(
                    item.get("_rank"),
                    item.get("title", ""),
                    item.get("author", ""),
                    item.get("publisher", ""),
                    item.get("pubDate", ""),
                    item.get("priceSales", ""),
                    item.get("salesPoint", ""),
                    f"{rating:.1f}"
                    if isinstance(rating, (int, float)) and rating
                    else rating,
                ),
            )

    def _export_excel(self) -> None:
        if not self.current_items:
            messagebox.showwarning("저장", "먼저 베스트셀러를 조회해주세요.")
            return

        default_path = default_output_path(self.current_category_label)
        path = filedialog.asksaveasfilename(
            title="엑셀 파일 저장",
            defaultextension=".xlsx",
            initialfile=default_path.name,
            filetypes=[("Excel 파일", "*.xlsx")],
        )
        if not path:
            return

        from pathlib import Path as _Path

        try:
            years = int(self.steady_years_var.get())
        except (TypeError, tk.TclError):
            years = DEFAULT_STEADY_YEARS

        cutoff_year = datetime.now().year - years
        groups = [
            (
                "베스트셀러",
                self.current_bestsellers,
                [f"분류 기준: 출간연도 > {cutoff_year} (최근 {years}년 이내)"],
            ),
            (
                "스테디셀러",
                self.current_steadysellers,
                [f"분류 기준: 출간연도 ≤ {cutoff_year} (출간 {years}년 이상 경과)"],
            ),
        ]

        try:
            export_grouped_to_excel(
                groups,
                output_path=_Path(path),
                meta=self.current_meta,
            )
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("저장 오류", str(exc))
            return

        self.status_var.set(f"엑셀 저장 완료: {path}")
        messagebox.showinfo(
            "저장 완료",
            f"엑셀 파일을 저장했습니다.\n\n{path}\n\n"
            f"- 베스트셀러 시트: {len(self.current_bestsellers)}권\n"
            f"- 스테디셀러 시트: {len(self.current_steadysellers)}권",
        )


def main() -> None:
    app = AladinBestsellerApp()
    app.mainloop()


if __name__ == "__main__":
    main()
