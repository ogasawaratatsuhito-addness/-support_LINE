"""今日分の日別シートを作成する。

GASの createDailySheet と同等の処理をPythonで実行:
1. 過去7日分の日別シートから未返信行を引き継ぎ
2. サポート対応シートから当日分のメッセージを抽出
3. 新レイアウト（14列）でシートを作成
4. チェックボックス・列幅・ヘッダー書式を設定

Usage:
    cd skillplus-automation
    python scripts/create_daily_sheet_today.py
    python scripts/create_daily_sheet_today.py --date 2026/04/11  # 日付指定
"""

from __future__ import annotations

import argparse
import sys
from datetime import datetime, timedelta
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import gspread
from google.oauth2.service_account import Credentials
from config.settings import GOOGLE_CREDENTIALS_PATH, SPREADSHEET_ID

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

DAILY_HEADER = [
    "担当者", "引き継ぎ", "プロダクト", "userId", "時間",
    "本名", "LINE名", "問い合わせ", "意図/緊急度",
    "AI案", "返信入力", "一時返信", "済み", "メモ",
]
DAILY_TOTAL_COLS = 14
COL = {
    "STAFF": 0, "HANDOFF": 1, "PLAN": 2, "USER_ID": 3,
    "TIMESTAMP": 4, "NAME": 5, "LINE_NAME": 6, "MESSAGE": 7,
    "INTENT": 8, "AI_REPLY": 9, "HUMAN_REPLY": 10,
    "TEMP_REPLY": 11, "REPLIED": 12, "NOTES": 13,
}

SUPPORT_COL = {
    "PLAN": 0, "TIMESTAMP": 1, "NAME": 2, "LINE_NAME": 3,
    "MESSAGE": 4, "STATUS": 5, "INTENT": 6, "DRAFT": 7,
    "URGENCY": 8, "ACTION": 9, "STAFF": 10, "NOTES": 11,
    "USER_ID": 12,
}


def get_client() -> gspread.Client:
    creds = Credentials.from_service_account_file(
        str(GOOGLE_CREDENTIALS_PATH), scopes=SCOPES
    )
    return gspread.authorize(creds)


def is_new_layout(ws) -> bool:
    header = ws.row_values(1)
    return "一時返信" in header


def read_normalized(ws) -> list[list]:
    """日別シートを14列に正規化して読む。"""
    data = ws.get_all_values()
    if len(data) <= 1:
        return []

    rows = data[1:]
    header = data[0]
    new_layout = "一時返信" in header

    if new_layout:
        result = []
        for row in rows:
            while len(row) < DAILY_TOTAL_COLS:
                row.append("")
            result.append(row[:DAILY_TOTAL_COLS])
        return result

    result = []
    for row in rows:
        while len(row) < 13:
            row.append("")
        new_row = row[:11]
        new_row.append(False)
        replied_val = row[11] if len(row) > 11 else ""
        new_row.append(replied_val == "TRUE" or replied_val is True)
        new_row.append(row[12] if len(row) > 12 else "")
        result.append(new_row)
    return result


def collect_unreplied(ss, prev_date: str) -> list[list]:
    """指定日の日別シートから未返信行のみ収集。"""
    carry = []

    try:
        ws = ss.worksheet(prev_date)
    except gspread.exceptions.WorksheetNotFound:
        print(f"  ⚠ シート「{prev_date}」が見つかりません", flush=True)
        return []

    data = read_normalized(ws)
    for row in data:
        replied = row[COL["REPLIED"]]
        msg = str(row[COL["MESSAGE"]] or "").strip()
        if replied is True or replied == "TRUE" or not msg:
            continue

        orig_notes = str(row[COL["NOTES"]] or "").strip()
        carry_notes = f"[引継] {orig_notes}" if orig_notes else "[引継]"

        carry.append([
            row[COL["STAFF"]] or "",
            row[COL["HANDOFF"]] or "",
            row[COL["PLAN"]] or "",
            row[COL["USER_ID"]] or "",
            row[COL["TIMESTAMP"]] or "",
            row[COL["NAME"]] or "",
            row[COL["LINE_NAME"]] or "",
            row[COL["MESSAGE"]] or "",
            row[COL["INTENT"]] or "",
            row[COL["AI_REPLY"]] or "",
            row[COL["HUMAN_REPLY"]] or "",
            False,
            False,
            carry_notes,
        ])

    return carry


def collect_from_support(ss, cutoff: datetime) -> list[list]:
    """サポート対応シートからカットオフ以降のメッセージを抽出。"""
    try:
        support = ss.worksheet("サポート対応")
    except gspread.exceptions.WorksheetNotFound:
        print("  ⚠ サポート対応シートが見つかりません", flush=True)
        return []

    data = support.get_all_values()
    if len(data) <= 1:
        return []

    rows = []
    seen = set()

    for row in data[1:]:
        ts_str = row[SUPPORT_COL["TIMESTAMP"]] if len(row) > SUPPORT_COL["TIMESTAMP"] else ""
        if not ts_str:
            continue

        ts = None
        if isinstance(ts_str, str):
            for fmt in ["%Y/%m/%d %H:%M:%S", "%Y-%m-%d %H:%M:%S", "%m/%d/%Y %H:%M:%S"]:
                try:
                    ts = datetime.strptime(ts_str, fmt)
                    break
                except ValueError:
                    continue
        if ts is None:
            continue
        if ts < cutoff:
            continue

        name = str(row[SUPPORT_COL["NAME"]] if len(row) > SUPPORT_COL["NAME"] else "").strip()
        msg = str(row[SUPPORT_COL["MESSAGE"]] if len(row) > SUPPORT_COL["MESSAGE"] else "").strip()
        uid = str(row[SUPPORT_COL["USER_ID"]] if len(row) > SUPPORT_COL["USER_ID"] else "").strip()

        dedup = f"{uid or name}|{msg[:80]}"
        if dedup in seen:
            continue
        seen.add(dedup)

        plan = row[SUPPORT_COL["PLAN"]] if len(row) > SUPPORT_COL["PLAN"] else ""
        line_name = row[SUPPORT_COL["LINE_NAME"]] if len(row) > SUPPORT_COL["LINE_NAME"] else ""
        intent = row[SUPPORT_COL["INTENT"]] if len(row) > SUPPORT_COL["INTENT"] else ""
        draft = row[SUPPORT_COL["DRAFT"]] if len(row) > SUPPORT_COL["DRAFT"] else ""
        urgency = row[SUPPORT_COL["URGENCY"]] if len(row) > SUPPORT_COL["URGENCY"] else ""
        action = row[SUPPORT_COL["ACTION"]] if len(row) > SUPPORT_COL["ACTION"] else ""
        staff = row[SUPPORT_COL["STAFF"]] if len(row) > SUPPORT_COL["STAFF"] else ""
        notes = row[SUPPORT_COL["NOTES"]] if len(row) > SUPPORT_COL["NOTES"] else ""

        intent_display = intent
        if urgency == "高":
            intent_display = "🔴 " + intent
        if action:
            intent_display += "\n→ " + action

        rows.append([
            staff, "", plan, uid, ts_str, name, line_name,
            msg, intent_display, draft, "", False, False, notes
        ])

    return rows


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--date", help="作成するシートの日付 (yyyy/MM/dd)")
    args = parser.parse_args()

    if args.date:
        target_date = args.date
    else:
        target_date = datetime.now().strftime("%Y/%m/%d")

    print(f"\n{'='*60}", flush=True)
    print(f"  日別シート作成: {target_date}", flush=True)
    print(f"{'='*60}", flush=True)

    client = get_client()
    ss = client.open_by_key(SPREADSHEET_ID)

    import time
    try:
        existing = ss.worksheet(target_date)
        print(f"\n  ⚠ シート「{target_date}」は既に存在します。", flush=True)
        print("  既存シートを削除して作り直しますか？ (y/n): ", end="", flush=True)
        choice = input().strip().lower()
        if choice != "y":
            print("  キャンセルしました。", flush=True)
            return
        ss.del_worksheet(existing)
        print("  既存シートを削除しました。", flush=True)
        time.sleep(3)
        ss = client.open_by_key(SPREADSHEET_ID)
    except gspread.exceptions.WorksheetNotFound:
        pass

    # 前日の日付を算出
    target_dt = datetime.strptime(target_date, "%Y/%m/%d")
    prev_dt = target_dt - timedelta(days=1)
    prev_date = prev_dt.strftime("%Y/%m/%d")

    # 前日の未返信を引き継ぎ
    print(f"\n  {prev_date} の未返信を収集中...", flush=True)
    carry_rows = collect_unreplied(ss, prev_date)
    print(f"  → 未返信引き継ぎ: {len(carry_rows)}件", flush=True)

    # 前日20時以降のメッセージをサポート対応シートから抽出
    cutoff = prev_dt.replace(hour=20, minute=0, second=0)
    print(f"  サポート対応シートから {prev_date} 20:00以降のメッセージを抽出中...", flush=True)
    support_rows = collect_from_support(ss, cutoff)

    # 引き継ぎ分と重複排除
    carry_keys = set()
    for cr in carry_rows:
        key = f"{str(cr[COL['NAME']]).strip()}|{str(cr[COL['MESSAGE']]).strip()[:50]}"
        carry_keys.add(key)

    filtered = []
    for sr in support_rows:
        key = f"{str(sr[COL['NAME']]).strip()}|{str(sr[COL['MESSAGE']]).strip()[:50]}"
        if key not in carry_keys:
            filtered.append(sr)

    print(f"  → 当日分メッセージ: {len(filtered)}件", flush=True)

    all_rows = carry_rows + filtered
    if not all_rows:
        print("\n  対象のメッセージがありません。空シートを作成します。", flush=True)

    # シート作成
    ws = ss.add_worksheet(title=target_date, rows=max(len(all_rows) + 10, 100), cols=20)
    sheet_id = ws.id
    print(f"\n  シート「{target_date}」を作成しました (id={sheet_id})", flush=True)

    # ヘッダー
    header_with_elapsed = DAILY_HEADER + ["経過"]
    ws.update(values=[header_with_elapsed], range_name="A1", value_input_option="RAW")

    # データ書き込み
    if all_rows:
        from gspread.utils import rowcol_to_a1
        end = rowcol_to_a1(len(all_rows) + 1, DAILY_TOTAL_COLS)
        ws.update(values=all_rows, range_name=f"A2:{end}", value_input_option="USER_ENTERED")
        print(f"  {len(all_rows)}行のデータを書き込みました", flush=True)

    # 書式設定（バッチ）
    requests = []

    # ヘッダー書式
    requests.append({
        "repeatCell": {
            "range": {"sheetId": sheet_id, "startRowIndex": 0, "endRowIndex": 1,
                      "startColumnIndex": 0, "endColumnIndex": len(header_with_elapsed)},
            "cell": {"userEnteredFormat": {
                "backgroundColor": {"red": 0.1, "green": 0.14, "blue": 0.49},
                "textFormat": {"foregroundColor": {"red": 1, "green": 1, "blue": 1},
                               "bold": True, "fontSize": 10}
            }},
            "fields": "userEnteredFormat(backgroundColor,textFormat)",
        }
    })

    # ヘッダー固定
    requests.append({
        "updateSheetProperties": {
            "properties": {"sheetId": sheet_id, "gridProperties": {"frozenRowCount": 1}},
            "fields": "gridProperties.frozenRowCount",
        }
    })

    # タブ色
    requests.append({
        "updateSheetProperties": {
            "properties": {"sheetId": sheet_id, "tabColor": {"red": 0.26, "green": 0.52, "blue": 0.96}},
            "fields": "tabColor",
        }
    })

    # 列幅
    col_widths = [70, 70, 35, 10, 85, 85, 85, 250, 110, 250, 250, 45, 45, 100, 45]
    for i, w in enumerate(col_widths):
        requests.append({
            "updateDimensionProperties": {
                "range": {"sheetId": sheet_id, "dimension": "COLUMNS",
                          "startIndex": i, "endIndex": i + 1},
                "properties": {"pixelSize": w},
                "fields": "pixelSize",
            }
        })

    # D列（userId）を非表示
    requests.append({
        "updateDimensionProperties": {
            "range": {"sheetId": sheet_id, "dimension": "COLUMNS",
                      "startIndex": 3, "endIndex": 4},
            "properties": {"hiddenByUser": True},
            "fields": "hiddenByUser",
        }
    })

    if all_rows:
        n = len(all_rows)

        # L列（一時返信）チェックボックス
        requests.append({
            "repeatCell": {
                "range": {"sheetId": sheet_id, "startRowIndex": 1, "endRowIndex": n + 1,
                          "startColumnIndex": 11, "endColumnIndex": 12},
                "cell": {"dataValidation": {
                    "condition": {"type": "BOOLEAN"}, "strict": True
                }},
                "fields": "dataValidation",
            }
        })

        # M列（済み）チェックボックス
        requests.append({
            "repeatCell": {
                "range": {"sheetId": sheet_id, "startRowIndex": 1, "endRowIndex": n + 1,
                          "startColumnIndex": 12, "endColumnIndex": 13},
                "cell": {"dataValidation": {
                    "condition": {"type": "BOOLEAN"}, "strict": True
                }},
                "fields": "dataValidation",
            }
        })

        # 行高さ
        requests.append({
            "updateDimensionProperties": {
                "range": {"sheetId": sheet_id, "dimension": "ROWS",
                          "startIndex": 1, "endIndex": n + 1},
                "properties": {"pixelSize": 72},
                "fields": "pixelSize",
            }
        })

        # テキスト折り返し CLIP
        requests.append({
            "repeatCell": {
                "range": {"sheetId": sheet_id, "startRowIndex": 1, "endRowIndex": n + 1,
                          "startColumnIndex": 0, "endColumnIndex": DAILY_TOTAL_COLS},
                "cell": {"userEnteredFormat": {"wrapStrategy": "CLIP"}},
                "fields": "userEnteredFormat.wrapStrategy",
            }
        })

        # E列 日時フォーマット
        requests.append({
            "repeatCell": {
                "range": {"sheetId": sheet_id, "startRowIndex": 1, "endRowIndex": n + 1,
                          "startColumnIndex": 4, "endColumnIndex": 5},
                "cell": {"userEnteredFormat": {
                    "numberFormat": {"type": "DATE_TIME", "pattern": "MM/dd HH:mm"}
                }},
                "fields": "userEnteredFormat.numberFormat",
            }
        })

    # 条件付き書式: M列=TRUE → 濃グレー
    requests.append({
        "addConditionalFormatRule": {
            "rule": {
                "ranges": [{"sheetId": sheet_id, "startRowIndex": 1, "startColumnIndex": 0,
                            "endColumnIndex": DAILY_TOTAL_COLS}],
                "booleanRule": {
                    "condition": {"type": "CUSTOM_FORMULA",
                                  "values": [{"userEnteredValue": "=$M2=TRUE"}]},
                    "format": {
                        "backgroundColor": {"red": 0.85, "green": 0.85, "blue": 0.85},
                        "textFormat": {"foregroundColor": {"red": 0.6, "green": 0.6, "blue": 0.6}}
                    }
                }
            },
            "index": 0,
        }
    })

    # 条件付き書式: L列=TRUE → 薄グレー
    requests.append({
        "addConditionalFormatRule": {
            "rule": {
                "ranges": [{"sheetId": sheet_id, "startRowIndex": 1, "startColumnIndex": 0,
                            "endColumnIndex": DAILY_TOTAL_COLS}],
                "booleanRule": {
                    "condition": {"type": "CUSTOM_FORMULA",
                                  "values": [{"userEnteredValue": "=$L2=TRUE"}]},
                    "format": {
                        "backgroundColor": {"red": 0.94, "green": 0.94, "blue": 0.94},
                        "textFormat": {"foregroundColor": {"red": 0.53, "green": 0.53, "blue": 0.53}}
                    }
                }
            },
            "index": 1,
        }
    })

    ss.batch_update({"requests": requests})
    print(f"  書式設定を適用しました", flush=True)

    # 経過時間数式（O列=15列目）
    if all_rows:
        formulas = []
        for i in range(len(all_rows)):
            r = i + 2
            formulas.append([
                f'=IF(M{r}=TRUE,"済",IF(E{r}="","",IF(INT((NOW()-E{r})*24)>=1,INT((NOW()-E{r})*24)&"h"&TEXT(MOD(INT((NOW()-E{r})*1440),60),"00")&"m",INT((NOW()-E{r})*1440)&"m")))'
            ])
        from gspread.utils import rowcol_to_a1
        end = rowcol_to_a1(len(all_rows) + 1, 15)
        ws.update(values=formulas, range_name=f"O2:{end}", value_input_option="USER_ENTERED")
        print(f"  経過時間数式を設定しました", flush=True)

    print(f"\n{'='*60}", flush=True)
    print(f"  ✅ 完了！ 「{target_date}」シートを作成しました", flush=True)
    print(f"     未返信引き継ぎ: {len(carry_rows)}件", flush=True)
    print(f"     当日分: {len(filtered) if all_rows else 0}件", flush=True)
    print(f"     合計: {len(all_rows)}件", flush=True)
    print(f"{'='*60}", flush=True)
    print(f"\n  💡 GASメニューから以下を実行すると完璧になります：", flush=True)
    print(f"     「⚡ サポート」→「🔄 シートをリフレッシュ」→ リンク埋込＋色付け", flush=True)
    print(f"     「サポート対応」→「📋 AI回答を一括生成」→ AI案を生成", flush=True)


if __name__ == "__main__":
    main()
