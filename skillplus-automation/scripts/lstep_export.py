"""Lステップ管理画面にログインし、友だち一覧CSVをエクスポートする。

ブラウザ自動操作（Playwright）で以下を実行:
1. ID + パスワードでログイン（Cookie 再利用で 2 回目以降は高速）
2. 友だちリスト画面に遷移
3. CSV エクスポートを実行（非同期2ステップ方式）
4. ダウンロードした CSV ファイルのパスを返す
"""

from __future__ import annotations

import sys
import time
from pathlib import Path

from playwright.sync_api import Page, BrowserContext, Download

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from config.settings import (
    DOWNLOAD_DIR,
    HEADLESS,
    LSTEP_ID,
    LSTEP_LOGIN_URL,
    LSTEP_PASSWORD,
)
from utils.browser import launch_browser, retry, wait_and_click
from utils.logger import get_logger

log = get_logger(__name__)

_FRIENDS_LIST_PATH = "/line/show"
_BASE_URL = "https://manager.linestep.net"

# エクスポートで選択する基本項目（input[type="checkbox"] の value/id）
_EXPORT_BASE_FIELDS = [
    "name",                 # LINE登録名
    "short_name",           # 本名
    "created_at",           # 友だち追加日時
    "memo",                 # 個別メモ
    "mail_primary_address", # メールアドレス
]

# 友だち情報セクション（個人情報カテゴリ）から追加する項目ラベル
_EXPORT_FRIEND_INFO_LABELS = [
    "電話番号",
    "生年月日",
]


# ──────────────────────────────────────────────
# ログイン
# ──────────────────────────────────────────────


def _is_logged_in(page: Page) -> bool:
    """ページがログイン後の画面かどうかを判定する。"""
    url = page.url
    if "/account/login" not in url and "linestep" in url:
        return True
    try:
        page.wait_for_selector(
            'nav, [class*="sidebar"], [class*="menu"], [class*="dashboard"]',
            timeout=5_000,
        )
        return True
    except Exception:
        return False


def login(page: Page) -> None:
    """Lステップ管理画面にログインする。"""
    log.info("Lステップ管理画面にアクセス: %s", LSTEP_LOGIN_URL)
    page.goto(LSTEP_LOGIN_URL, wait_until="domcontentloaded")
    try:
        page.wait_for_load_state("networkidle", timeout=10_000)
    except Exception:
        log.debug("networkidle タイムアウト — 続行します")

    if _is_logged_in(page):
        log.info("Cookie によるログイン済み — スキップ")
        return

    log.info("ログイン実行中 (ID: %s)", LSTEP_ID)

    id_selectors = [
        'input[name="login_id"]',
        'input[name="userId"]',
        'input[name="id"]',
        'input[type="text"][name*="id" i]',
        'input[type="text"]',
    ]
    id_field = None
    for sel in id_selectors:
        try:
            id_field = page.wait_for_selector(sel, state="visible", timeout=5_000)
            if id_field:
                break
        except Exception:
            continue

    if not id_field:
        raise RuntimeError("ログインIDの入力欄が見つかりません")

    id_field.fill(LSTEP_ID)

    pw_field = page.wait_for_selector(
        'input[type="password"]', state="visible", timeout=5_000
    )
    pw_field.fill(LSTEP_PASSWORD)

    recaptcha_selectors = [
        'iframe[src*="recaptcha"]',
        '.g-recaptcha',
        '#recaptcha',
        '[class*="recaptcha"]',
    ]
    has_recaptcha = False
    for sel in recaptcha_selectors:
        try:
            if page.query_selector(sel):
                has_recaptcha = True
                break
        except Exception:
            continue

    if has_recaptcha:
        if not HEADLESS:
            log.info("reCAPTCHA を検出 — 手動で解決してください（最大120秒待機）")
            try:
                page.wait_for_selector(
                    'button[type="submit"]:not([disabled])',
                    state="visible",
                    timeout=120_000,
                )
                log.info("reCAPTCHA 解決済み")
            except Exception:
                log.warning("reCAPTCHA 解決タイムアウト")
        else:
            raise RuntimeError(
                "reCAPTCHA が表示されています。初回は HEADLESS=false で手動ログインしてください。"
            )

    login_btn_selectors = [
        'button[type="submit"]',
        'input[type="submit"]',
        'button:has-text("ログイン")',
    ]
    for sel in login_btn_selectors:
        try:
            page.click(sel, timeout=5_000)
            break
        except Exception:
            continue

    try:
        page.wait_for_url("**/line/**", timeout=30_000)
        log.info("ログイン後のページ遷移を検出: %s", page.url)
    except Exception:
        log.debug("URL遷移の待機タイムアウト — 現在のURL: %s", page.url)
    time.sleep(2)

    if not _is_logged_in(page):
        log.error("ログイン失敗 — URL: %s, Title: %s", page.url, page.title())
        try:
            page.screenshot(path="data/login_failed.png", full_page=True)
        except Exception:
            pass
        raise RuntimeError(f"ログインに失敗しました。URL={page.url}")

    log.info("ログイン成功")


# ──────────────────────────────────────────────
# 友だちCSVエクスポート（非同期2ステップ方式）
# ──────────────────────────────────────────────


def navigate_to_friends_list(page: Page) -> None:
    """友だちリスト画面に遷移する。"""
    log.info("友だちリスト画面に遷移")

    if "/account" in page.url and "/line/" not in page.url:
        try:
            main_link = page.query_selector('a:has-text("メイン画面")')
            if main_link:
                main_link.click()
                time.sleep(3)
        except Exception:
            page.goto(f"{_BASE_URL}/", wait_until="domcontentloaded")
            time.sleep(3)

    page.goto(f"{_BASE_URL}{_FRIENDS_LIST_PATH}", wait_until="domcontentloaded")
    try:
        page.wait_for_load_state("networkidle", timeout=15_000)
    except Exception:
        pass
    time.sleep(2)
    log.info("友だちリスト画面: %s", page.url)


def _add_friend_info_fields(page: Page) -> None:
    """友だち情報セクション（個人情報カテゴリ）から必要項目を追加する。

    Lステップのエクスポート設定画面にはタグ/友だち情報用のカスタム
    item-selector コンポーネントがある。2 番目の item-selector が
    友だち情報セクションに対応する。
    """
    selectors = page.query_selector_all('.item-selector')
    if len(selectors) < 2:
        log.debug("友だち情報セクションの item-selector が見つかりません")
        return

    fi_selector = selectors[1]

    # 個人情報カテゴリを選択して項目を表示
    categories = fi_selector.query_selector_all('.group_selector li')
    for cat in categories:
        if "個人情報" in (cat.text_content() or ""):
            cat.click()
            time.sleep(1)
            break

    for label in _EXPORT_FRIEND_INFO_LABELS:
        items = fi_selector.query_selector_all('.li-itemname')
        clicked = False
        for item in items:
            text = (item.text_content() or "").strip()
            if text.startswith(label) and "一括追加" not in text:
                item.click()
                log.debug("友だち情報項目を追加: %s", text)
                time.sleep(0.5)
                clicked = True
                break
        if not clicked:
            log.debug("友だち情報項目が見つかりません: %s", label)


def _check_export_fields(page: Page) -> None:
    """エクスポート設定画面で必要な全項目にチェックを入れる。"""
    log.info("エクスポート項目を選択中")

    for field_id in _EXPORT_BASE_FIELDS:
        try:
            cb = page.query_selector(f'input[type="checkbox"]#{field_id}')
            if not cb:
                cb = page.query_selector(
                    f'input[type="checkbox"][value="{field_id}"]'
                )
            if cb and not cb.is_checked():
                cb.check()
                log.debug("基本項目をチェック: %s", field_id)
        except Exception as exc:
            log.warning("基本項目のチェック失敗: %s — %s", field_id, exc)

    try:
        _add_friend_info_fields(page)
    except Exception as exc:
        log.warning("友だち情報項目の追加処理でエラー: %s", exc)

    log.info("エクスポート項目の選択完了")


def export_friends_csv(page: Page) -> Path:
    """友だちリスト画面でCSVエクスポートを実行し、ダウンロードファイルのパスを返す。

    Lステップの CSV エクスポートは非同期 2 ステップ方式:
    1. エクスポートリクエストを送信（設定画面で項目選択 → ダウンロード実行）
    2. 準備完了を待ってダウンロードリンクをクリック
    """
    navigate_to_friends_list(page)
    log.info("CSVエクスポートを開始")

    # Step 1: 「CSV操作」ボタンをクリック
    csv_opener = page.wait_for_selector('#e_csv_opener', state="visible", timeout=10_000)
    if not csv_opener:
        csv_opener = page.query_selector('button:has-text("CSV"), a:has-text("CSV"), span:has-text("CSV操作")')
    if not csv_opener:
        raise RuntimeError("CSV操作ボタンが見つかりません")
    csv_opener.click()
    time.sleep(1)

    # Step 2: 「CSVエクスポート」をクリック（span要素の場合あり）
    export_btn = page.query_selector('#csv_export_mover')
    if not export_btn:
        export_btn = page.query_selector('span:has-text("CSVエクスポート"), a:has-text("CSVエクスポート"), button:has-text("CSVエクスポート")')
    if not export_btn:
        raise RuntimeError("CSVエクスポートボタンが見つかりません")
    export_btn.click()
    time.sleep(3)

    # Step 3: エクスポート設定画面で必要項目を選択してから「この条件でダウンロード」をクリック
    log.info("エクスポート設定画面: %s", page.url)
    try:
        page.wait_for_selector('#submit_button', state="visible", timeout=10_000)
    except Exception:
        pass

    _check_export_fields(page)

    submit_btn = page.query_selector('#submit_button')
    if not submit_btn:
        submit_btn = page.query_selector('button:has-text("ダウンロード"), input[type="submit"], button[type="submit"]')
    if not submit_btn:
        raise RuntimeError("ダウンロードボタンが見つかりません")
    submit_btn.click()
    log.info("エクスポートリクエスト送信")

    # Step 4: エクスポート準備完了を待つ（ページリロードしてダウンロードリンクを探す）
    time.sleep(3)
    log.info("CSVエクスポート準備中... リロードしてダウンロードリンクを待機")

    download_link = None
    for attempt in range(20):
        page.reload(wait_until="domcontentloaded")
        try:
            page.wait_for_load_state("networkidle", timeout=10_000)
        except Exception:
            pass
        time.sleep(1)

        download_link = page.query_selector('a[href*="exporter/result"]')
        if download_link:
            log.info("ダウンロードリンクを検出（試行 %d）", attempt + 1)
            break
        log.debug("ダウンロードリンク未検出（試行 %d/20）", attempt + 1)
        time.sleep(2)

    if not download_link:
        raise RuntimeError("CSVエクスポートのダウンロードリンクが表示されません（タイムアウト）")

    # Step 5: ダウンロードリンクをクリック
    DOWNLOAD_DIR.mkdir(parents=True, exist_ok=True)

    with page.expect_download(timeout=60_000) as dl_info:
        download_link.click()

    download = dl_info.value
    dest = DOWNLOAD_DIR / download.suggested_filename
    download.save_as(str(dest))
    log.info("CSVダウンロード完了: %s", dest)
    return dest


# ──────────────────────────────────────────────
# エントリポイント（単体テスト用）
# ──────────────────────────────────────────────


def run() -> Path | None:
    """Lステップにログインし友だちCSVをエクスポートする。成功時はCSVパスを返す。"""
    with launch_browser() as (ctx, page):
        retry(login, page, description="Lステップ ログイン")
        csv_path = retry(export_friends_csv, page, description="友だちCSVエクスポート")
        return csv_path


if __name__ == "__main__":
    path = run()
    if path:
        print(f"CSV exported: {path}")
    else:
        print("Export failed")
        sys.exit(1)
