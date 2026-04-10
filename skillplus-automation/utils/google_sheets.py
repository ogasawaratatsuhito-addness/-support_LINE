"""Google Sheets API ラッパー。gspread + サービスアカウント認証。"""

from __future__ import annotations

import re
from datetime import datetime, timedelta
from typing import Any

import gspread
from google.oauth2.service_account import Credentials

from config.settings import (
    GOOGLE_CREDENTIALS_PATH,
    SPREADSHEET_ID,
    HISTORY_SPREADSHEET_ID,
    HISTORY_SHEET_NAMES,
)
from utils.logger import get_logger

log = get_logger(__name__)

_SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

_client: gspread.Client | None = None


def _get_client() -> gspread.Client:
    global _client
    if _client is None:
        creds = Credentials.from_service_account_file(
            str(GOOGLE_CREDENTIALS_PATH), scopes=_SCOPES
        )
        _client = gspread.authorize(creds)
        log.info("Google Sheets API に認証完了")
    return _client


def get_spreadsheet() -> gspread.Spreadsheet:
    return _get_client().open_by_key(SPREADSHEET_ID)


def get_worksheet(sheet_name: str) -> gspread.Worksheet:
    ss = get_spreadsheet()
    return ss.worksheet(sheet_name)


def get_all_values(sheet_name: str) -> list[list[str]]:
    ws = get_worksheet(sheet_name)
    return ws.get_all_values()


def append_rows(sheet_name: str, rows: list[list[Any]]) -> int:
    """シート末尾に複数行を追加し、追加した行数を返す。"""
    if not rows:
        return 0
    ws = get_worksheet(sheet_name)
    ws.append_rows(rows, value_input_option="USER_ENTERED")
    log.info("%s に %d 行を追加", sheet_name, len(rows))
    return len(rows)


def update_row(sheet_name: str, row_index: int, values: list[Any]) -> None:
    """1行を丸ごと上書き更新する。row_index は 1 始まり。"""
    ws = get_worksheet(sheet_name)
    cell_range = f"A{row_index}:{gspread.utils.rowcol_to_a1(row_index, len(values))}"
    ws.update(cell_range, [values], value_input_option="USER_ENTERED")


def get_or_create_worksheet(sheet_name: str, rows: int = 1000, cols: int = 20) -> gspread.Worksheet:
    """シートを取得。存在しなければ新規作成する。"""
    ss = get_spreadsheet()
    try:
        return ss.worksheet(sheet_name)
    except gspread.exceptions.WorksheetNotFound:
        ws = ss.add_worksheet(title=sheet_name, rows=rows, cols=cols)
        log.info("シートを新規作成: %s", sheet_name)
        return ws


def clear_and_write(sheet_name: str, header: list[str], rows: list[list[Any]]) -> int:
    """シートをクリアし、ヘッダー + データ行を書き込む（全件洗い替え）。"""
    ws = get_or_create_worksheet(sheet_name)
    ws.clear()
    all_data = [header] + rows
    if all_data:
        ws.update(
            f"A1:{gspread.utils.rowcol_to_a1(len(all_data), len(header))}",
            all_data,
            value_input_option="USER_ENTERED",
        )
    log.info("%s を洗い替え: ヘッダー + %d 行", sheet_name, len(rows))
    return len(rows)


def find_existing_names(sheet_name: str, name_col: int = 4) -> dict[str, int]:
    """顧客名 → 行番号(1始まり) のマップを返す。name_col は 1 始まりの列番号。"""
    data = get_all_values(sheet_name)
    result: dict[str, int] = {}
    for i, row in enumerate(data):
        if i == 0:
            continue
        col_idx = name_col - 1
        if col_idx < len(row) and row[col_idx].strip():
            result[row[col_idx].strip()] = i + 1
    return result


# ─── 日別シート向けユーティリティ ─────────────────────

DAILY_COL = {
    "STAFF": 0,        # A: 担当者
    "HANDOFF": 1,      # B: 引き継ぎ
    "PLAN": 2,         # C: プロダクト
    "USER_ID": 3,      # D: userId
    "TIMESTAMP": 4,    # E: 時間
    "NAME": 5,         # F: 本名
    "LINE_NAME": 6,    # G: LINE名（LステップトークURLをハイパーリンク埋込）
    "MESSAGE": 7,      # H: 問い合わせ
    "INTENT": 8,       # I: 意図/緊急度
    "AI_REPLY": 9,     # J: AI案
    "HUMAN_REPLY": 10, # K: 返信入力
    "TEMP_REPLY": 11,  # L: 一時返信
    "REPLIED": 12,     # M: 済み
    "NOTES": 13,       # N: メモ
}

DB_COL = {
    "LSTEP_ID": 0,     # A: LINE userId
    "REGISTER_ID": 1,  # B: 登録ID
    "PLAN": 2,         # C: プラン名
    "NAME": 3,         # D: 顧客名
    "LINE_NAME": 4,    # E: LINE表示名
}

PLAN_SHEET_MAP = {
    "SPS": "顧客DB_SPS",
    "STD": "顧客DB_STD",
    "ELT": "顧客DB_ELT",
    "PRM": "顧客DB_PRM",
}


def get_today_sheet_name() -> str:
    """今日の日別シート名を返す（yyyy/MM/dd形式）。"""
    return datetime.now().strftime("%Y/%m/%d")


def search_daily_sheet(
    customer_name: str,
    date: str | None = None,
    days_back: int = 7,
) -> list[dict]:
    """日別シートから顧客名でメッセージを検索する。

    Returns:
        マッチした行のリスト。各要素は行番号・メッセージ・返信状況等を含むdict。
    """
    ss = get_spreadsheet()
    target = customer_name.upper()
    results = []

    dates_to_try = []
    if date:
        dates_to_try.append(date)
    else:
        today = datetime.now()
        for i in range(days_back):
            d = today - timedelta(days=i)
            dates_to_try.append(d.strftime("%Y/%m/%d"))

    for date_str in dates_to_try:
        try:
            ws = ss.worksheet(date_str)
        except gspread.exceptions.WorksheetNotFound:
            continue

        data = ws.get_all_values()
        if len(data) <= 1:
            continue

        for row_idx, row in enumerate(data[1:], start=2):
            name = row[DAILY_COL["NAME"]] if len(row) > DAILY_COL["NAME"] else ""
            line_name = row[DAILY_COL["LINE_NAME"]] if len(row) > DAILY_COL["LINE_NAME"] else ""

            if target in name.upper() or target in line_name.upper():
                results.append({
                    "sheet": date_str,
                    "row": row_idx,
                    "staff": row[DAILY_COL["STAFF"]] if len(row) > DAILY_COL["STAFF"] else "",
                    "plan": row[DAILY_COL["PLAN"]] if len(row) > DAILY_COL["PLAN"] else "",
                    "userId": row[DAILY_COL["USER_ID"]] if len(row) > DAILY_COL["USER_ID"] else "",
                    "timestamp": row[DAILY_COL["TIMESTAMP"]] if len(row) > DAILY_COL["TIMESTAMP"] else "",
                    "name": name,
                    "lineName": line_name,
                    "message": row[DAILY_COL["MESSAGE"]] if len(row) > DAILY_COL["MESSAGE"] else "",
                    "intent": row[DAILY_COL["INTENT"]] if len(row) > DAILY_COL["INTENT"] else "",
                    "aiReply": row[DAILY_COL["AI_REPLY"]] if len(row) > DAILY_COL["AI_REPLY"] else "",
                    "humanReply": row[DAILY_COL["HUMAN_REPLY"]] if len(row) > DAILY_COL["HUMAN_REPLY"] else "",
                    "replied": row[DAILY_COL["REPLIED"]] if len(row) > DAILY_COL["REPLIED"] else "",
                    "notes": row[DAILY_COL["NOTES"]] if len(row) > DAILY_COL["NOTES"] else "",
                })

    return results


def get_register_id(customer_name: str, plan: str) -> str | None:
    """顧客DBから登録ID（Lステップ member ID）を取得する。"""
    sheet_name = PLAN_SHEET_MAP.get(plan)
    if not sheet_name:
        return None

    try:
        ws = get_worksheet(sheet_name)
        data = ws.get_all_values()
    except Exception:
        return None

    target = customer_name.upper()
    for row in data[1:]:
        name = row[DB_COL["NAME"]] if len(row) > DB_COL["NAME"] else ""
        line_name = row[DB_COL["LINE_NAME"]] if len(row) > DB_COL["LINE_NAME"] else ""
        if target in name.upper() or target in line_name.upper():
            reg_id = row[DB_COL["REGISTER_ID"]] if len(row) > DB_COL["REGISTER_ID"] else ""
            if reg_id:
                return reg_id
    return None


def write_reply_to_sheet(
    sheet_name: str,
    row: int,
    reply_text: str,
    staff_name: str,
) -> None:
    """日別シートに返信内容を書き込む。"""
    ws = get_spreadsheet().worksheet(sheet_name)
    ws.update_cell(row, DAILY_COL["HUMAN_REPLY"] + 1, reply_text)
    ws.update_cell(row, DAILY_COL["STAFF"] + 1, staff_name)
    ws.update_cell(row, DAILY_COL["REPLIED"] + 1, True)
    ts = datetime.now().strftime("%m/%d %H:%M")
    existing_notes = ws.cell(row, DAILY_COL["NOTES"] + 1).value or ""
    note = f"{existing_notes}\n[{ts}] Cursorから送信" if existing_notes else f"[{ts}] Cursorから送信"
    ws.update_cell(row, DAILY_COL["NOTES"] + 1, note)
    log.info("シート %s 行%d に返信書き込み完了", sheet_name, row)


# ─── 会話履歴SS 同期 ─────────────────────────────

HIST_COL = {
    "NAME": 0,          # A: 顧客名
    "USER_ID": 1,       # B: LINE userId
    "PLAN": 2,          # C: プラン名
    "LAST_CONTACT": 3,  # D: 最終連絡日
    "MSG_COUNT": 4,     # E: 問い合わせ回数
    "CONV_LOG": 5,      # F: 会話ログ
    "ACTION_LOG": 6,    # G: アクションログ
}

CONV_LOG_MAX_LINES = 200


def _get_history_spreadsheet() -> gspread.Spreadsheet:
    return _get_client().open_by_key(HISTORY_SPREADSHEET_ID)


def sync_talk_history(
    customer_name: str,
    plan: str,
    scraped_messages: list[dict],
    user_id: str = "",
) -> dict:
    """スクレイプした双方向会話履歴を会話履歴SSに同期する。

    既存ログと比較し、新規メッセージのみ追記する。
    スタッフ返信も含めた完全な双方向履歴を蓄積。

    Args:
        customer_name: 顧客名
        plan: プラン名 (SPS/STD/ELT/PRM)
        scraped_messages: lstep_talk_scraper の出力
        user_id: LINE userId (あれば)

    Returns:
        {"added": 追加件数, "total": 総行数, "status": "ok"|"created"|"error"}
    """
    sheet_name = HISTORY_SHEET_NAMES.get(plan)
    if not sheet_name:
        return {"added": 0, "total": 0, "status": "error", "reason": f"不明なプラン: {plan}"}

    try:
        hist_ss = _get_history_spreadsheet()
        ws = hist_ss.worksheet(sheet_name)
    except Exception as e:
        return {"added": 0, "total": 0, "status": "error", "reason": str(e)}

    # スクレイプデータをログ形式に変換
    new_lines = _scraped_to_log_lines(scraped_messages)
    if not new_lines:
        return {"added": 0, "total": 0, "status": "ok"}

    # 顧客行を検索
    data = ws.get_all_values()
    target = customer_name.strip()
    row_idx = -1
    for i, row in enumerate(data):
        if i == 0:
            continue
        name = row[HIST_COL["NAME"]] if len(row) > HIST_COL["NAME"] else ""
        if name.strip() == target:
            row_idx = i + 1  # 1-based
            break

    if row_idx == -1:
        # 新規行を作成
        today = datetime.now().strftime("%Y/%m/%d")
        customer_msgs = sum(1 for m in scraped_messages if m.get("sender") == "customer")
        merged_log = "\n".join(new_lines[-CONV_LOG_MAX_LINES:])
        ws.append_row(
            [customer_name, user_id, plan, today, customer_msgs, merged_log, ""],
            value_input_option="USER_ENTERED",
        )
        log.info("会話履歴SS: %s を新規作成 (%d行)", customer_name, len(new_lines))
        return {"added": len(new_lines), "total": len(new_lines), "status": "created"}

    # 既存ログを取得してマージ
    existing_log = data[row_idx - 1][HIST_COL["CONV_LOG"]] if len(data[row_idx - 1]) > HIST_COL["CONV_LOG"] else ""
    existing_lines = existing_log.split("\n") if existing_log else []

    # 重複排除: 既存ログの末尾テキストをセットにして比較
    existing_set = set()
    for line in existing_lines[-50:]:
        clean = _normalize_log_line(line)
        if clean:
            existing_set.add(clean)

    added = []
    for line in new_lines:
        clean = _normalize_log_line(line)
        if clean and clean not in existing_set:
            added.append(line)
            existing_set.add(clean)

    if not added:
        log.info("会話履歴SS: %s — 新規メッセージなし", customer_name)
        return {"added": 0, "total": len(existing_lines), "status": "ok"}

    merged = existing_lines + added
    merged = merged[-CONV_LOG_MAX_LINES:]
    merged_log = "\n".join(merged)

    # 書き込み
    ws.update_cell(row_idx, HIST_COL["CONV_LOG"] + 1, merged_log)
    ws.update_cell(row_idx, HIST_COL["LAST_CONTACT"] + 1, datetime.now().strftime("%Y/%m/%d"))

    if user_id:
        existing_uid = data[row_idx - 1][HIST_COL["USER_ID"]] if len(data[row_idx - 1]) > HIST_COL["USER_ID"] else ""
        if not existing_uid:
            ws.update_cell(row_idx, HIST_COL["USER_ID"] + 1, user_id)

    log.info("会話履歴SS: %s に %d件追記 (合計%d行)", customer_name, len(added), len(merged))
    return {"added": len(added), "total": len(merged), "status": "ok"}


def _scraped_to_log_lines(messages: list[dict]) -> list[str]:
    """スクレイプしたメッセージをログ行形式に変換する。"""
    lines = []
    current_date = ""

    for msg in messages:
        sender = msg.get("sender", "")
        text = msg.get("text", "")
        ts = msg.get("timestamp", "")
        staff_name = msg.get("staffName", "")

        if not text:
            continue

        if sender == "system":
            date_match = re.search(r"(\d{4})年(\d{1,2})月(\d{1,2})日", text)
            if date_match:
                current_date = f"{date_match.group(1)}/{int(date_match.group(2)):02d}/{int(date_match.group(3)):02d}"
            continue

        timestamp = f"{current_date} {ts}" if current_date and ts else ts

        if sender == "customer":
            lines.append(f"[{timestamp}] 客: {text}")
        elif sender == "staff":
            name = staff_name.replace("【スキルプラス運営】", "").strip() if staff_name else "SP"
            lines.append(f"[{timestamp}] SP({name}): {text}")

    return lines


def _normalize_log_line(line: str) -> str:
    """ログ行を正規化して重複比較用のキーにする。"""
    line = line.strip()
    if not line:
        return ""
    match = re.match(r"\[.*?\]\s*(客|SP[^:]*?):\s*(.+)", line)
    if match:
        return match.group(2).strip()[:80]
    return line[:80]
