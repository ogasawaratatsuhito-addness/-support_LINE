"""ダウンロードしたCSV / スクレイピングデータをスプレッドシートに反映する。

既存 GAS (customerImporter.gs) と同じカラム構造・重複判定ロジックを再現:
- 顧客名をキーに新規追加 or 既存更新を判定
- 会話履歴・学習進捗などスクリプト外で管理する列は上書きしない
"""

from __future__ import annotations

import sys
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from config.settings import CALENDAR_SHEET_NAME, PLAN_SHEET_MAP
from utils.google_sheets import append_rows, find_existing_names, get_all_values, update_row
from utils.logger import get_logger

log = get_logger(__name__)

# 顧客DB のカラム順（A〜Q, 1-indexed と一致）
_DB_COLUMNS = [
    "lstep_id",       # A: LINE userId
    "register_id",    # B: Lステップ登録ID
    "plan",           # C: プラン名
    "name",           # D: 顧客名
    "line_name",      # E: LINE表示名
    "join_date",      # F: 入会日
    "course",         # G: コース
    "progress",       # H: 学習進捗
    "payment",        # I: 支払い
    "staff",          # J: 担当者
    "flag",           # K: 要注意
    "last_contact",   # L: 最終対応日
    "memo",           # M: メモ
    "email",          # N: メールアドレス
    "phone",          # O: 電話番号
    "birthday",       # P: 生年月日
    "learning_stage", # Q: 学習ステージ
]

# CSV 由来の列のみ更新（会話履歴・学習進捗等は保持）
_CSV_UPDATE_KEYS = [
    "register_id", "line_name", "join_date", "course",
    "payment", "flag", "memo", "email", "phone", "birthday",
]


# ──────────────────────────────────────────────
# Lステップ友だちCSV → 顧客DB
# ──────────────────────────────────────────────

# CSVヘッダー → 内部キー のマッピング
_HEADER_MAP: dict[str, str] = {
    "ID": "register_id",
    "表示名": "line_name",
    "本名": "real_name",
    "姓": "last_name",
    "名": "first_name",
    "入会日": "join_date",
    "生年月日": "birthday",
    "メールアドレス": "email",
    "電話番号": "phone",
    "個別メモ": "memo",
    "ゴール（コース名）": "course",
    "?要注意?": "caution",
    "対応マーク": "mark",
    "退会者": "retired",
}

_PAYMENT_TAGS = [
    "自社分割", "一括", "アップセル", "京都信販",
    "日本プラム", "CBS", "クレカ一括", "銀振一括",
]


def _parse_friends_csv(csv_path: Path) -> pd.DataFrame:
    """Lステップの友だちCSV を読み込み、正規化した DataFrame を返す。"""
    for encoding in ["cp932", "utf-8-sig", "utf-8"]:
        try:
            df = pd.read_csv(csv_path, dtype=str, encoding=encoding, skiprows=1)
            df.columns = df.columns.str.strip()
            log.info("CSV読み込み成功 (encoding=%s, rows=%d, cols=%d)", encoding, len(df), len(df.columns))
            return df
        except (UnicodeDecodeError, UnicodeError):
            continue
    raise RuntimeError(f"CSVファイルの読み込みに失敗: {csv_path}")


def _extract_record(row: pd.Series, columns: list[str]) -> dict[str, str]:
    """CSV の 1 行から顧客レコードを構築する。"""

    def _get(key: str) -> str:
        for header, mapped in _HEADER_MAP.items():
            if mapped == key and header in columns:
                val = row.get(header, "")
                return str(val).strip() if pd.notna(val) else ""
        return ""

    real_name = _get("real_name")
    last_name = _get("last_name")
    first_name = _get("first_name")
    display_name = _get("line_name")

    if real_name:
        customer_name = real_name
    elif last_name or first_name:
        customer_name = f"{last_name}{first_name}".strip()
    else:
        customer_name = display_name

    payment_parts = [tag for tag in _PAYMENT_TAGS if tag in columns and str(row.get(tag, "")).strip() == "1"]
    caution = "要注意" if _get("caution") == "1" else ""

    return {
        "lstep_id": "",
        "register_id": _get("register_id"),
        "name": customer_name,
        "line_name": display_name,
        "join_date": _get("join_date"),
        "course": _get("course"),
        "payment": ", ".join(payment_parts),
        "flag": caution,
        "memo": _get("memo"),
        "email": _get("email"),
        "phone": _get("phone"),
        "birthday": _get("birthday"),
    }


def _build_db_row(record: dict[str, str], plan: str) -> list[str]:
    """レコードから顧客DB の 1 行（A〜Q）を構築する。"""
    row = [""] * len(_DB_COLUMNS)
    row[0] = record.get("lstep_id", "")
    row[1] = record.get("register_id", "")
    row[2] = plan
    row[3] = record.get("name", "")
    row[4] = record.get("line_name", "")
    row[5] = record.get("join_date", "")
    row[6] = record.get("course", "")
    row[7] = ""  # 学習進捗
    row[8] = record.get("payment", "")
    row[9] = ""  # 担当者
    row[10] = record.get("flag", "")
    row[11] = ""  # 最終対応日
    row[12] = record.get("memo", "")
    row[13] = record.get("email", "")
    row[14] = record.get("phone", "")
    row[15] = record.get("birthday", "")
    row[16] = ""  # 学習ステージ
    return row


def import_friends_csv(
    csv_path: Path,
    plan: str,
    update_existing: bool = True,
) -> dict[str, int]:
    """友だちCSVを顧客DBシートにインポートする。

    Returns:
        {"added": n, "updated": n, "skipped": n, "errors": n}
    """
    sheet_name = PLAN_SHEET_MAP.get(plan)
    if not sheet_name:
        raise ValueError(f"不明なプラン: {plan}")

    log.info("友だちCSVインポート開始: %s → %s", csv_path.name, sheet_name)

    df = _parse_friends_csv(csv_path)
    columns = df.columns.tolist()
    existing = find_existing_names(sheet_name, name_col=4)

    stats = {"added": 0, "updated": 0, "skipped": 0, "errors": 0}
    rows_to_add: list[list[str]] = []

    for idx, csv_row in df.iterrows():
        try:
            record = _extract_record(csv_row, columns)
            if not record["name"]:
                stats["skipped"] += 1
                continue

            existing_row = existing.get(record["name"])
            if existing_row:
                if update_existing:
                    current = get_all_values(sheet_name)
                    if existing_row - 1 < len(current):
                        current_row = current[existing_row - 1]
                        for key in _CSV_UPDATE_KEYS:
                            col_idx = _DB_COLUMNS.index(key)
                            val = record.get(key, "")
                            if val:
                                current_row[col_idx] = val
                        update_row(sheet_name, existing_row, current_row)
                    stats["updated"] += 1
                else:
                    stats["skipped"] += 1
            else:
                new_row = _build_db_row(record, plan)
                rows_to_add.append(new_row)
                existing[record["name"]] = -1  # 重複防止
                stats["added"] += 1
        except Exception as exc:
            log.warning("行 %d の処理エラー: %s", idx + 3, exc)
            stats["errors"] += 1

    if rows_to_add:
        append_rows(sheet_name, rows_to_add)

    log.info(
        "友だちCSVインポート完了: 追加=%d, 更新=%d, スキップ=%d, エラー=%d",
        stats["added"], stats["updated"], stats["skipped"], stats["errors"],
    )
    return stats


# ──────────────────────────────────────────────
# カレンダー予約 → カレンダー予約シート
# ──────────────────────────────────────────────

# カレンダー予約シートのカラム順（A〜M）
_RES_COLUMNS = [
    "received_at",    # A: 取得日時
    "event_name",     # B: イベント名
    "booked_at",      # C: 予約日時
    "session_date",   # D: 面談日時
    "status",         # E: ステータス
    "cancelled_at",   # F: キャンセル日時
    "line_name",      # G: LINE表示名
    "lstep_id",       # H: LSTEP登録ID
    "customer_name",  # I: 顧客名
    "plan",           # J: プラン
    "staff",          # K: 担当者
    "memo",           # L: メモ
    "source",         # M: データソース
]

_RES_CSV_HEADER_MAP: dict[str, str] = {
    "イベント名": "event_name",
    "コース名": "event_name",
    "メニュー名": "event_name",
    "予約コース": "event_name",
    "予約日時": "booked_at",
    "予約日": "booked_at",
    "日時": "booked_at",
    "開始日時": "session_date",
    "ID": "lstep_id",
    "LSTEP登録ID": "lstep_id",
    "登録ID": "lstep_id",
    "ユーザーID": "lstep_id",
    "表示名": "line_name",
    "LINE表示名": "line_name",
    "ユーザー名": "line_name",
    "名前": "customer_name",
    "本名": "customer_name",
    "メモ": "memo",
    "備考": "memo",
}


def import_calendar_csv(csv_path: Path) -> dict[str, int]:
    """カレンダー予約CSVをスプレッドシートにインポートする。"""
    log.info("カレンダー予約CSVインポート開始: %s", csv_path.name)

    df = pd.read_csv(csv_path, dtype=str, encoding="utf-8-sig")
    df.columns = df.columns.str.strip()

    # 2 行ヘッダーの場合（Lステップ形式）
    if df.shape[0] > 0:
        first_row = df.iloc[0].tolist()
        known_headers = set(_RES_CSV_HEADER_MAP.keys())
        if any(str(v).strip() in known_headers for v in first_row if pd.notna(v)):
            df.columns = [str(v).strip() for v in first_row]
            df = df.iloc[1:].reset_index(drop=True)

    existing_data = get_all_values(CALENDAR_SHEET_NAME)
    existing_keys: set[str] = set()
    for row in existing_data[1:]:
        if len(row) >= 8:
            key = f"{row[1]}|{row[2]}|{row[7]}"
            existing_keys.add(key)

    now = datetime.now().strftime("%Y/%m/%d %H:%M:%S")
    stats = {"added": 0, "skipped": 0, "errors": 0}
    rows_to_add: list[list[str]] = []

    for _, csv_row in df.iterrows():
        try:
            record = _map_reservation_record(csv_row, df.columns.tolist())
            dedup_key = f"{record.get('event_name', '')}|{record.get('booked_at', '')}|{record.get('lstep_id', '')}"
            if dedup_key in existing_keys:
                stats["skipped"] += 1
                continue

            row = [
                now,
                record.get("event_name", ""),
                record.get("booked_at", ""),
                record.get("session_date", ""),
                "",  # ステータス
                "",  # キャンセル日時
                record.get("line_name", ""),
                record.get("lstep_id", ""),
                record.get("customer_name", ""),
                "",  # プラン
                "",  # 担当者
                record.get("memo", ""),
                "Python自動インポート",
            ]
            rows_to_add.append(row)
            existing_keys.add(dedup_key)
            stats["added"] += 1
        except Exception as exc:
            log.warning("予約レコード処理エラー: %s", exc)
            stats["errors"] += 1

    if rows_to_add:
        append_rows(CALENDAR_SHEET_NAME, rows_to_add)

    log.info(
        "カレンダー予約インポート完了: 追加=%d, スキップ=%d, エラー=%d",
        stats["added"], stats["skipped"], stats["errors"],
    )
    return stats


def import_calendar_records(records: list[dict[str, str]]) -> dict[str, int]:
    """スクレイピングで取得した予約レコードをスプレッドシートに書き込む。"""
    log.info("カレンダー予約レコード（スクレイピング）インポート開始: %d 件", len(records))

    existing_data = get_all_values(CALENDAR_SHEET_NAME)
    existing_keys: set[str] = set()
    for row in existing_data[1:]:
        if len(row) >= 8:
            key = f"{row[1]}|{row[2]}|{row[7]}"
            existing_keys.add(key)

    now = datetime.now().strftime("%Y/%m/%d %H:%M:%S")
    stats = {"added": 0, "skipped": 0, "errors": 0}
    rows_to_add: list[list[str]] = []

    for record in records:
        try:
            event_name = record.get("イベント名", record.get("コース名", record.get("メニュー名", "")))
            booked_at = record.get("予約日時", record.get("予約日", ""))
            lstep_id = record.get("ID", record.get("登録ID", ""))
            line_name = record.get("表示名", record.get("LINE表示名", ""))
            customer_name = record.get("名前", record.get("本名", ""))
            memo = record.get("メモ", record.get("備考", ""))

            dedup_key = f"{event_name}|{booked_at}|{lstep_id}"
            if dedup_key in existing_keys:
                stats["skipped"] += 1
                continue

            row = [
                now,
                event_name,
                booked_at,
                "",  # 面談日時
                "",  # ステータス
                "",  # キャンセル日時
                line_name,
                lstep_id,
                customer_name,
                "",  # プラン
                "",  # 担当者
                memo,
                "Python自動インポート",
            ]
            rows_to_add.append(row)
            existing_keys.add(dedup_key)
            stats["added"] += 1
        except Exception as exc:
            log.warning("予約レコード処理エラー: %s", exc)
            stats["errors"] += 1

    if rows_to_add:
        append_rows(CALENDAR_SHEET_NAME, rows_to_add)

    log.info(
        "カレンダー予約インポート完了: 追加=%d, スキップ=%d, エラー=%d",
        stats["added"], stats["skipped"], stats["errors"],
    )
    return stats


def _map_reservation_record(row: pd.Series, columns: list[str]) -> dict[str, str]:
    """CSV行をカレンダー予約レコードに変換する。"""
    record: dict[str, str] = {}
    for col in columns:
        mapped_key = _RES_CSV_HEADER_MAP.get(col.strip())
        if mapped_key:
            val = row.get(col, "")
            if pd.notna(val) and str(val).strip():
                record.setdefault(mapped_key, str(val).strip())
    return record
