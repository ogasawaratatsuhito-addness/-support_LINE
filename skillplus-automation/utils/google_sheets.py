"""Google Sheets API ラッパー。gspread + サービスアカウント認証。"""

from __future__ import annotations

from typing import Any

import gspread
from google.oauth2.service_account import Credentials

from config.settings import GOOGLE_CREDENTIALS_PATH, SPREADSHEET_ID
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
