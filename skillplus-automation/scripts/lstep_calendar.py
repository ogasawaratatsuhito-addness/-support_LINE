"""Lステップ管理画面からカレンダー予約データを取得する。

ログイン済みの Playwright Page を受け取り:
1. カレンダー予約管理画面に遷移
2. 予約一覧のCSVエクスポート（あれば）、なければ画面スクレイピング
3. 取得データを辞書リストとして返す
"""

from __future__ import annotations

import sys
import time
from pathlib import Path
from typing import Any

from playwright.sync_api import Page

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from config.settings import DOWNLOAD_DIR
from utils.browser import launch_browser, retry, wait_and_click
from utils.logger import get_logger
from scripts.lstep_export import login

log = get_logger(__name__)

_CALENDAR_PATH = "/line/reserve/salon"
_BASE_URL = "https://manager.linestep.net"


def navigate_to_calendar(page: Page) -> None:
    """カレンダー予約管理画面に遷移する。"""
    log.info("カレンダー予約管理画面に遷移")

    try:
        link = page.query_selector(
            'a:has-text("カレンダー予約"), '
            'a:has-text("予約管理"), '
            'a[href*="reserve"]'
        )
        if link:
            link.click()
            page.wait_for_load_state("networkidle", timeout=30_000)
            return
    except Exception:
        pass

    page.goto(f"{_BASE_URL}{_CALENDAR_PATH}", wait_until="domcontentloaded")
    page.wait_for_load_state("networkidle", timeout=30_000)


def try_csv_export(page: Page) -> Path | None:
    """カレンダー予約画面にCSVエクスポート機能がある場合、CSVをダウンロードして返す。"""
    csv_selectors = [
        'button:has-text("CSV")',
        'a:has-text("CSV")',
        'button:has-text("エクスポート")',
        'a:has-text("エクスポート")',
    ]

    for sel in csv_selectors:
        try:
            wait_and_click(page, sel, timeout=3_000)
            log.info("カレンダー予約CSVエクスポートボタンを検出: %s", sel)
            time.sleep(1)

            confirm_selectors = [
                'button:has-text("CSVエクスポート")',
                'button:has-text("エクスポート")',
                'button:has-text("ダウンロード")',
            ]
            for csn in confirm_selectors:
                try:
                    wait_and_click(page, csn, timeout=3_000)
                    break
                except Exception:
                    continue

            with page.expect_download(timeout=60_000) as dl_info:
                pass
            download = dl_info.value
            dest = DOWNLOAD_DIR / download.suggested_filename
            download.save_as(str(dest))
            log.info("カレンダー予約CSVダウンロード完了: %s", dest)
            return dest
        except Exception:
            continue

    log.info("CSVエクスポート機能なし — 画面スクレイピングにフォールバック")
    return None


def scrape_reservations(page: Page) -> list[dict[str, str]]:
    """カレンダー予約画面のテーブルからデータをスクレイピングする。"""
    log.info("予約テーブルをスクレイピング中")

    # テーブルが存在するか確認
    table_selectors = ["table", '[class*="reservation"]', '[class*="calendar"]']
    table = None
    for sel in table_selectors:
        try:
            table = page.wait_for_selector(sel, state="visible", timeout=10_000)
            if table:
                break
        except Exception:
            continue

    if not table:
        log.warning("予約テーブルが見つかりません")
        return []

    # テーブルヘッダーを取得
    headers = page.eval_on_selector_all(
        "table thead th, table tr:first-child th, table tr:first-child td",
        "els => els.map(e => e.textContent.trim())",
    )

    if not headers:
        log.warning("テーブルヘッダーが見つかりません")
        return []

    # テーブル行を取得
    rows_data = page.eval_on_selector_all(
        "table tbody tr",
        """rows => rows.map(row => {
            const cells = row.querySelectorAll('td');
            return Array.from(cells).map(c => c.textContent.trim());
        })""",
    )

    results: list[dict[str, str]] = []
    for row_cells in rows_data:
        if not row_cells or all(c == "" for c in row_cells):
            continue
        record: dict[str, str] = {}
        for i, header in enumerate(headers):
            if i < len(row_cells):
                record[header] = row_cells[i]
        results.append(record)

    log.info("予約データ %d 件を取得", len(results))
    return results


def get_calendar_reservations(page: Page) -> tuple[Path | None, list[dict[str, str]]]:
    """カレンダー予約データを取得する。

    Returns:
        (csv_path, records):
            csv_path — CSVエクスポートに成功した場合のファイルパス (なければ None)
            records  — スクレイピングで取得した辞書リスト (CSV がある場合は空)
    """
    navigate_to_calendar(page)

    csv_path = try_csv_export(page)
    if csv_path:
        return csv_path, []

    records = scrape_reservations(page)
    return None, records


# ──────────────────────────────────────────────
# エントリポイント（単体テスト用）
# ──────────────────────────────────────────────


def run() -> tuple[Path | None, list[dict[str, str]]]:
    with launch_browser() as (ctx, page):
        retry(login, page, description="Lステップ ログイン")
        csv_path, records = get_calendar_reservations(page)
        return csv_path, records


if __name__ == "__main__":
    csv_path, records = run()
    if csv_path:
        print(f"Calendar CSV exported: {csv_path}")
    elif records:
        print(f"Scraped {len(records)} reservation records")
        for r in records[:5]:
            print(r)
    else:
        print("No calendar data found")
        sys.exit(1)
