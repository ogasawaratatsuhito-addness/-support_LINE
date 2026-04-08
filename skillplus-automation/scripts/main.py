"""SkillPlus 業務自動化 — メインエントリポイント。

Lステップにログインし、同一ブラウザセッションで以下を連続実行する:
1. 友だちCSVエクスポート → 顧客DBシートに反映
2. カレンダー予約データ取得 → カレンダー予約シートに反映

Windows タスクスケジューラから毎朝 07:00 に呼び出す想定。
"""

from __future__ import annotations

import sys
import traceback
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from config.settings import PLAN_SHEET_MAP
from utils.browser import launch_browser, retry
from utils.logger import get_logger

log = get_logger("main")

# まず STD で動作確認 → 後から全プラン拡張
TARGET_PLANS = ["STD"]


def main() -> None:
    log.info("=" * 60)
    log.info("SkillPlus 業務自動化 開始")
    log.info("=" * 60)

    from scripts.lstep_export import login, export_friends_csv
    from scripts.lstep_calendar import get_calendar_reservations
    from scripts.spreadsheet_update import (
        import_friends_csv,
        import_calendar_csv,
        import_calendar_records,
    )

    results: dict[str, dict] = {}

    try:
        with launch_browser() as (ctx, page):
            # ── ログイン ──
            retry(login, page, description="Lステップ ログイン")

            # ── 友だちCSVエクスポート ──
            csv_path = None
            try:
                csv_path = retry(
                    export_friends_csv, page,
                    description="友だちCSVエクスポート",
                )
            except Exception as exc:
                log.error("友だちCSVエクスポート失敗: %s", exc)
                results["friends_csv"] = {"error": str(exc)}

            # ── 友だちCSV → スプレッドシート反映 ──
            if csv_path:
                for plan in TARGET_PLANS:
                    try:
                        stats = import_friends_csv(csv_path, plan, update_existing=True)
                        results[f"friends_{plan}"] = stats
                    except Exception as exc:
                        log.error("友だちCSV → %s インポート失敗: %s", plan, exc)
                        results[f"friends_{plan}"] = {"error": str(exc)}

            # ── カレンダー予約取得 ──
            try:
                cal_csv_path, cal_records = get_calendar_reservations(page)
            except Exception as exc:
                log.error("カレンダー予約取得失敗: %s", exc)
                cal_csv_path, cal_records = None, []
                results["calendar"] = {"error": str(exc)}

            # ── カレンダー予約 → スプレッドシート反映 ──
            if cal_csv_path:
                try:
                    stats = import_calendar_csv(cal_csv_path)
                    results["calendar"] = stats
                except Exception as exc:
                    log.error("カレンダー予約CSVインポート失敗: %s", exc)
                    results["calendar"] = {"error": str(exc)}
            elif cal_records:
                try:
                    stats = import_calendar_records(cal_records)
                    results["calendar"] = stats
                except Exception as exc:
                    log.error("カレンダー予約レコードインポート失敗: %s", exc)
                    results["calendar"] = {"error": str(exc)}

    except Exception as exc:
        log.critical("致命的エラー: %s\n%s", exc, traceback.format_exc())
        results["fatal"] = {"error": str(exc)}

    # ── カレンダー予約 3層データ処理 ──
    try:
        from scripts.calendar_filter import run as run_calendar_filter
        filter_stats = run_calendar_filter()
        results["calendar_3layer"] = filter_stats
    except Exception as exc:
        log.error("カレンダー予約3層処理失敗: %s", exc)
        results["calendar_3layer"] = {"error": str(exc)}

    # ── 結果サマリ ──
    log.info("-" * 60)
    log.info("実行結果サマリ:")
    for task, result in results.items():
        if "error" in result:
            log.error("  %s: エラー — %s", task, result["error"])
        else:
            log.info("  %s: %s", task, result)
    log.info("=" * 60)
    log.info("SkillPlus 業務自動化 完了")
    log.info("=" * 60)

    has_errors = any("error" in v for v in results.values())
    if has_errors:
        sys.exit(1)


if __name__ == "__main__":
    main()
