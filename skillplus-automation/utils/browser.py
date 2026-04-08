"""Playwright ブラウザの初期化・共通操作。"""

from __future__ import annotations

import time
from contextlib import contextmanager
from pathlib import Path
from typing import Generator

from playwright.sync_api import Browser, BrowserContext, Page, sync_playwright

from config.settings import DOWNLOAD_DIR, HEADLESS, MAX_RETRIES, RETRY_DELAY_SEC
from utils.logger import get_logger

log = get_logger(__name__)

STATE_FILE = Path(__file__).resolve().parent.parent / "data" / "browser_state.json"


@contextmanager
def launch_browser() -> Generator[tuple[BrowserContext, Page], None, None]:
    """Chromium を起動し (context, page) を返すコンテキストマネージャ。

    - ダウンロード先を DOWNLOAD_DIR に固定
    - browser_state.json があれば Cookie/ストレージを復元
    - 終了時に状態を保存
    """
    DOWNLOAD_DIR.mkdir(parents=True, exist_ok=True)

    with sync_playwright() as pw:
        browser: Browser = pw.chromium.launch(headless=HEADLESS)

        context_kwargs: dict = {
            "accept_downloads": True,
            "locale": "ja-JP",
            "ignore_https_errors": True,
        }
        if STATE_FILE.exists():
            context_kwargs["storage_state"] = str(STATE_FILE)
            log.info("保存済みブラウザ状態を復元")

        ctx: BrowserContext = browser.new_context(**context_kwargs)
        page: Page = ctx.new_page()

        try:
            yield ctx, page
        finally:
            try:
                ctx.storage_state(path=str(STATE_FILE))
                log.debug("ブラウザ状態を保存: %s", STATE_FILE)
            except Exception as exc:
                log.warning("ブラウザ状態の保存に失敗: %s", exc)
            ctx.close()
            browser.close()


def wait_and_click(page: Page, selector: str, *, timeout: int = 30_000) -> None:
    """要素が表示されるまで待ち、クリックする。"""
    page.wait_for_selector(selector, state="visible", timeout=timeout)
    page.click(selector)


def retry(func, *args, description: str = "", **kwargs):
    """MAX_RETRIES 回までリトライして実行する。"""
    last_exc = None
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            return func(*args, **kwargs)
        except Exception as exc:
            last_exc = exc
            log.warning(
                "%s 失敗 (試行 %d/%d): %s",
                description or func.__name__,
                attempt,
                MAX_RETRIES,
                exc,
            )
            if attempt < MAX_RETRIES:
                time.sleep(RETRY_DELAY_SEC)
    raise RuntimeError(
        f"{description or 'operation'} が {MAX_RETRIES} 回失敗: {last_exc}"
    ) from last_exc
