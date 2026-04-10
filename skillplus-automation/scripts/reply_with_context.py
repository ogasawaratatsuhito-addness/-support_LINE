"""会話履歴を踏まえた返信ワークフロー。

1. 日別シートから顧客の未返信メッセージを検索
2. 顧客DBからLステップ登録IDを取得
3. Lステップトーク画面から双方向の会話履歴をスクレイプ
4. 会話履歴+メッセージを表示
5. (オプション) Lステップ API で返信送信 + シートに書き込み

使い方:
    # 顧客検索 → 会話履歴表示
    python scripts/reply_with_context.py PHAM

    # 返信テキスト指定 → 送信
    python scripts/reply_with_context.py PHAM --reply "返信テキスト" --send

    # 返信テキストをファイルから読む
    python scripts/reply_with_context.py PHAM --reply-file reply.txt --send

    # スタッフ名指定
    python scripts/reply_with_context.py PHAM --staff 小笠原

    # 履歴のみ表示（送信しない）
    python scripts/reply_with_context.py PHAM --history-only
"""

from __future__ import annotations

import argparse
import json
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from playwright.sync_api import sync_playwright
from config.settings import DOWNLOAD_DIR, HEADLESS
from utils.google_sheets import (
    search_daily_sheet,
    get_register_id,
    write_reply_to_sheet,
    sync_talk_history,
)
from utils.logger import get_logger
from scripts.lstep_talk_scraper import scrape_talk_history, format_history

log = get_logger(__name__)

_STATE_FILE = Path(__file__).resolve().parent.parent / "data" / "browser_state.json"
_LSTEP_API_URL = "https://api.lineml.jp/v1/api-codes/{code}/triggers/{trigger}"


def main():
    parser = argparse.ArgumentParser(description="会話履歴を踏まえた返信ワークフロー")
    parser.add_argument("customer", help="顧客名（部分一致）")
    parser.add_argument("--date", help="日別シートの日付 (yyyy/MM/dd)")
    parser.add_argument("--staff", default="小笠原", help="送信スタッフ名")
    parser.add_argument("--reply", help="返信テキスト")
    parser.add_argument("--reply-file", help="返信テキストファイル")
    parser.add_argument("--send", action="store_true", help="実際にLINE送信する")
    parser.add_argument("--history-only", action="store_true", help="会話履歴のみ表示")
    parser.add_argument("--history-limit", type=int, default=30, help="会話履歴の最大取得件数")
    parser.add_argument("--json", action="store_true", help="JSON出力")
    parser.add_argument("--no-sync", action="store_true", help="会話履歴SSへの同期をスキップ")
    args = parser.parse_args()

    # --- Step 1: 日別シートから未返信メッセージを検索 ---
    print(f"\n{'='*60}", flush=True)
    print(f"  顧客検索: {args.customer}", flush=True)
    print(f"{'='*60}", flush=True)

    items = search_daily_sheet(args.customer, date=args.date)
    unreplied = [i for i in items if i["replied"] != "TRUE" and not i["humanReply"]]

    if not items:
        print(f"\n  {args.customer} のメッセージが見つかりません。", flush=True)
        return

    latest = items[0]
    plan = latest["plan"]
    name = latest["name"]
    user_id = latest["userId"]

    print(f"\n  顧客名: {name}", flush=True)
    print(f"  プラン: {plan}", flush=True)
    print(f"  未返信: {len(unreplied)}件 / 全{len(items)}件", flush=True)

    if unreplied:
        print(f"\n  --- 未返信メッセージ ---", flush=True)
        for item in unreplied:
            print(f"  [{item['timestamp']}] (行{item['row']}@{item['sheet']})", flush=True)
            print(f"    {item['message'][:200]}", flush=True)
            if item["intent"]:
                print(f"    意図: {item['intent'][:100]}", flush=True)
            print(flush=True)

    # --- Step 2: Lステップ登録IDを取得 ---
    register_id = get_register_id(args.customer, plan)
    if not register_id:
        print(f"\n  警告: 登録IDが見つかりません（{name} / {plan}）", flush=True)
        print("  会話履歴の取得をスキップします。", flush=True)
        return

    print(f"  登録ID: {register_id}", flush=True)

    # --- Step 3: Lステップトーク画面から会話履歴をスクレイプ ---
    print(f"\n{'='*60}", flush=True)
    print(f"  会話履歴を取得中...", flush=True)
    print(f"{'='*60}", flush=True)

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

        ctx = browser.new_context(**ctx_kwargs)
        page = ctx.new_page()

        try:
            messages = scrape_talk_history(
                page,
                member_id=register_id,
                limit=args.history_limit,
            )
        except RuntimeError as e:
            print(f"\n  エラー: {e}", flush=True)
            ctx.close()
            browser.close()
            return

        ctx.storage_state(path=str(_STATE_FILE))
        ctx.close()
        browser.close()

    if args.json:
        print(json.dumps(messages, ensure_ascii=False, indent=2))
        return

    print(f"\n  取得メッセージ: {len(messages)}件", flush=True)

    # --- Step 3.5: 会話履歴SSに同期 ---
    if not args.no_sync:
        print(f"\n  会話履歴SSに同期中...", flush=True)
        sync_result = sync_talk_history(
            customer_name=name,
            plan=plan,
            scraped_messages=messages,
            user_id=user_id,
        )
        status = sync_result["status"]
        added = sync_result["added"]
        total = sync_result["total"]
        if status == "created":
            print(f"  → 新規作成: {added}件のメッセージを登録", flush=True)
        elif added > 0:
            print(f"  → {added}件の新規メッセージを追記 (合計{total}行)", flush=True)
        else:
            print(f"  → 同期済み（新規メッセージなし）", flush=True)

    print(f"\n{'='*60}", flush=True)
    print(f"  会話履歴（直近）", flush=True)
    print(f"{'='*60}", flush=True)
    print(format_history(messages), flush=True)

    if args.history_only:
        return

    # --- Step 4: 返信内容の確認 ---
    reply_text = args.reply
    if args.reply_file:
        reply_text = Path(args.reply_file).read_text(encoding="utf-8").strip()

    if not reply_text:
        print(f"\n{'='*60}", flush=True)
        print("  返信テキストが指定されていません。", flush=True)
        print("  --reply または --reply-file で指定してください。", flush=True)
        print(f"{'='*60}", flush=True)
        return

    print(f"\n{'='*60}", flush=True)
    print(f"  返信内容（送信者: {args.staff}）", flush=True)
    print(f"{'='*60}", flush=True)
    print(reply_text, flush=True)

    if not args.send:
        print(f"\n  ※ --send を付けると実際にLINE送信します。", flush=True)
        return

    # --- Step 5: 送信 + シート書き込み ---
    print(f"\n  送信中...", flush=True)

    # 未返信行すべてにシート書き込み
    for item in unreplied:
        write_reply_to_sheet(
            sheet_name=item["sheet"],
            row=item["row"],
            reply_text=reply_text,
            staff_name=args.staff,
        )
        print(f"  シート書き込み完了: {item['sheet']} 行{item['row']}", flush=True)

    print(f"\n  完了！", flush=True)


if __name__ == "__main__":
    main()
