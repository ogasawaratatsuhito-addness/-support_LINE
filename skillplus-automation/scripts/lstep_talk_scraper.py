"""Lステップ個別トーク画面から会話履歴をスクレイピングする。

Cookie保存済みであればログイン不要で高速に取得できる。
初回のみ HEADLESS=false で手動ログインが必要。

使い方:
    # registerId指定
    python scripts/lstep_talk_scraper.py --member 215917109

    # トークURL直接指定
    python scripts/lstep_talk_scraper.py --url "https://manager.linestep.net/line/visual?member=215917109"

    # 取得件数制限
    python scripts/lstep_talk_scraper.py --member 215917109 --limit 30
"""

from __future__ import annotations

import argparse
import json
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from playwright.sync_api import sync_playwright, Page
from config.settings import DOWNLOAD_DIR, HEADLESS
from utils.logger import get_logger

log = get_logger(__name__)

_BASE_URL = "https://manager.linestep.net"
_TALK_URL = _BASE_URL + "/line/visual?member={member_id}"
_STATE_FILE = Path(__file__).resolve().parent.parent / "data" / "browser_state.json"

JS_EXTRACT_MESSAGES = """
(() => {
    const messages = [];

    // tw-my-2 = 各メッセージブロックのコンテナ
    const containers = document.querySelectorAll('div.tw-my-2');

    for (const container of containers) {
        const msg = {sender: '', text: '', timestamp: '', staffName: '', raw: ''};

        // 送信方向の判定
        const endDiv = container.querySelector('.tw-items-end');
        const startDiv = container.querySelector('.tw-items-start');

        if (endDiv) {
            msg.sender = 'staff';
        } else if (startDiv) {
            msg.sender = 'customer';
        } else {
            continue;
        }

        // スタッフ名を取得（"XXX from 'YYY'" パターン）
        const fullText = container.textContent || '';
        const staffMatch = fullText.match(/^\\s*(.+?)\\s+from\\s+'(.+?)'/);
        if (staffMatch) {
            msg.staffName = staffMatch[1].trim();
        }

        // メッセージ本文を取得
        const textContent = container.querySelector('p.text-content');
        if (textContent) {
            msg.text = textContent.textContent.trim();
        } else {
            // text-content がない場合、バルーン内のテキストを取得
            const balloon = container.querySelector('.tw-break-words.tw-rounded');
            if (balloon) {
                msg.text = balloon.textContent.trim();
            }
        }

        // 画像メッセージの検出
        if (!msg.text) {
            const img = container.querySelector('img');
            if (img) {
                msg.text = '[画像]';
            }
        }

        // タイムスタンプを取得（HH:MM パターン）
        const timeMatch = fullText.match(/(\\d{1,2}:\\d{2})\\s*$/);
        if (timeMatch) {
            msg.timestamp = timeMatch[1];
        }

        // 日付区切りの検出
        const dateHeader = container.querySelector('.tw-text-center');
        if (dateHeader) {
            const dateText = dateHeader.textContent.trim();
            if (/\\d{4}年/.test(dateText)) {
                messages.push({sender: 'system', text: dateText, timestamp: '', staffName: '', raw: ''});
                continue;
            }
        }

        if (msg.text || msg.sender) {
            msg.raw = fullText.trim().substring(0, 300);
            messages.push(msg);
        }
    }

    // 日付区切り要素も取得（tw-my-2 外にある場合）
    const dateHeaders = document.querySelectorAll('[class*="tw-text-center"]');
    const dateEntries = [];
    for (const dh of dateHeaders) {
        const t = (dh.textContent || '').trim();
        if (/^\\d{4}年\\d{1,2}月\\d{1,2}日/.test(t)) {
            const rect = dh.getBoundingClientRect();
            dateEntries.push({text: t, y: rect.y});
        }
    }

    return {messages: messages, dates: dateEntries};
})()
"""


def scrape_talk_history(
    page: Page,
    member_id: str | None = None,
    url: str | None = None,
    limit: int = 50,
    scroll_loads: int = 3,
) -> list[dict]:
    """Lステップトーク画面から会話履歴を取得する。

    Args:
        page: Playwright Page（ログイン済み）
        member_id: Lステップ登録ID
        url: トークURL（member_idの代わりに直接指定可）
        limit: 取得する最大メッセージ数
        scroll_loads: 過去メッセージ読み込みのためのスクロール回数

    Returns:
        タイムスタンプ付きの双方向メッセージリスト
    """
    talk_url = url or _TALK_URL.format(member_id=member_id)
    log.info("トーク画面に遷移: %s", talk_url)

    page.goto(talk_url, wait_until="domcontentloaded")
    try:
        page.wait_for_load_state("networkidle", timeout=15000)
    except Exception:
        pass
    time.sleep(3)

    if "/account/login" in page.url:
        raise RuntimeError(
            "ログインが必要です。HEADLESS=false で手動ログインし、Cookieを保存してください。"
        )

    # 過去メッセージを読み込むためにスクロールアップ
    for i in range(scroll_loads):
        try:
            chat_area = page.query_selector('[class*="overflow-y-scroll"]')
            if chat_area:
                chat_area.evaluate("el => el.scrollTop = 0")
                time.sleep(1)
        except Exception:
            break

    time.sleep(2)

    data = page.evaluate(JS_EXTRACT_MESSAGES)
    messages = data.get("messages", [])
    dates = data.get("dates", [])

    log.info("取得メッセージ数: %d, 日付区切り: %d", len(messages), len(dates))

    # 空メッセージを除外し、件数制限
    result = [m for m in messages if m.get("text")]
    if limit and len(result) > limit:
        result = result[-limit:]

    return result


def format_history(messages: list[dict]) -> str:
    """メッセージリストを人間が読みやすい形式にフォーマットする。"""
    lines = []
    for msg in messages:
        sender = msg.get("sender", "")
        text = msg.get("text", "")
        ts = msg.get("timestamp", "")
        staff = msg.get("staffName", "")

        if sender == "system":
            lines.append(f"\n--- {text} ---\n")
        elif sender == "staff":
            name = staff or "スタッフ"
            lines.append(f"[{ts}] {name}: {text}")
        elif sender == "customer":
            lines.append(f"[{ts}] 客: {text}")

    return "\n".join(lines)


def main():
    parser = argparse.ArgumentParser(description="Lステップトーク画面から会話履歴を取得")
    parser.add_argument("--member", help="Lステップ登録ID")
    parser.add_argument("--url", help="トークURL（直接指定）")
    parser.add_argument("--limit", type=int, default=50, help="最大取得件数")
    parser.add_argument("--json", action="store_true", help="JSON出力")
    parser.add_argument("--scroll", type=int, default=3, help="スクロール回数")
    args = parser.parse_args()

    if not args.member and not args.url:
        parser.error("--member または --url のいずれかを指定してください")

    DOWNLOAD_DIR.mkdir(parents=True, exist_ok=True)

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=HEADLESS)
        ctx_kwargs = {
            "accept_downloads": True,
            "locale": "ja-JP",
            "ignore_https_errors": True,
        }
        if _STATE_FILE.exists():
            ctx_kwargs["storage_state"] = str(_STATE_FILE)
            log.info("Cookie復元済み")

        ctx = browser.new_context(**ctx_kwargs)
        page = ctx.new_page()

        try:
            messages = scrape_talk_history(
                page,
                member_id=args.member,
                url=args.url,
                limit=args.limit,
                scroll_loads=args.scroll,
            )

            if args.json:
                print(json.dumps(messages, ensure_ascii=False, indent=2))
            else:
                print(format_history(messages))

        finally:
            ctx.storage_state(path=str(_STATE_FILE))
            ctx.close()
            browser.close()


if __name__ == "__main__":
    main()
