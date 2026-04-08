"""カレンダー予約を3層データアーキテクチャで処理する。

Layer 1: カレンダー予約 → RAW_予約_STD / RAW_予約_PRM / RAW_予約_その他（加工なし分割）
Layer 2: 面談管理（全プラン合算 + VLOOKUP顧客DB結合）
         オリエンテーション（オリエンテーションのみ + VLOOKUP顧客DB結合）
"""

from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from config.settings import (
    CALENDAR_SHEET_NAME,
    INTERVIEW_SHEET,
    ORIENTATION_SHEET,
    RAW_RESERVATION_SHEETS,
)
from utils.google_sheets import clear_and_write, get_all_values
from utils.logger import get_logger

log = get_logger(__name__)

# ── カレンダー予約のカラム構造 ──
# [0]取得日時  [1]イベント名  [2]予約日時   [3]面談日時
# [4]ステータス [5]キャンセル日時 [6]LINE表示名 [7]LSTEP登録ID
# [8]顧客名   [9]プラン      [10]担当者    [11]メモ  [12]データソース

_PRIME_KEYWORD = "【プライム】"

# 面談種別の判定マップ（先にマッチしたものが優先）
_EVENT_TYPE_MAP = [
    ("オリエンテーション", "オリエンテーション"),
    ("ゴール設定", "ゴール設定1on1"),
    ("個別相談サポート", "個別相談サポート"),
]

# VLOOKUP: 顧客DB の B列(Lステップ登録ID)をキーに各列を参照
# B=1, F=5(入会日), G=6(コース), I=8(支払い), K=10(要注意), L=11(最終対応日), M=12(メモ)
_VLOOKUP_ITEMS = [
    ("入会日", 5),
    ("受講コース", 6),
    ("支払い状況", 8),
    ("要注意フラグ", 10),
    ("最終対応日", 11),
    ("顧客メモ", 12),
]

# ── ビューシートのヘッダー ──
_VIEW_HEADER = [
    "取得日時", "イベント名", "予約日時", "面談日時", "ステータス",
    "キャンセル日時", "LINE表示名", "LSTEP登録ID", "顧客名", "プラン",
    "担当者", "メモ", "データソース", "面談種別",
    "入会日", "受講コース", "支払い状況", "要注意フラグ", "最終対応日", "顧客メモ",
]


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# プラン分類
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━


def _classify_plan(plan: str, event_name: str) -> str:
    """プラン列 + イベント名からRAW振り分けキーを返す。"""
    p = plan.strip().upper()
    if p in ("STD",):
        return "STD"
    if p in ("PRM",):
        return "PRM"
    if p in ("ELT", "SPS"):
        return "OTHER"
    # プラン空欄: イベント名で判定
    if _PRIME_KEYWORD in event_name:
        return "PRM"
    return "OTHER"


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# イベント種別判定
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━


def _classify_event_type(event_name: str) -> str:
    """イベント名から面談種別ラベルを返す。"""
    for keyword, label in _EVENT_TYPE_MAP:
        if keyword in event_name:
            return label
    return "その他"


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# VLOOKUP 数式生成
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━


def _vlookup(row_num: int, col_offset: int) -> str:
    """LSTEP登録ID(H列)をキーに顧客DBを参照するVLOOKUP数式を生成。

    プラン列(J列)に応じて適切な顧客DBシートを自動選択する。
    プラン空欄時はSTDをデフォルトとする。
    """
    return (
        f'=IFERROR(VLOOKUP($H{row_num},'
        f'INDIRECT("顧客DB_"&IF($J{row_num}="","STD",$J{row_num})&"!$B:$Q"),'
        f'{col_offset},FALSE),"")'
    )


def _attach_formulas(
    base_rows: list[list[str]],
    event_types: list[str],
) -> list[list[str]]:
    """ソート済みデータ行に面談種別 + VLOOKUP数式を付与する。"""
    result: list[list[str]] = []
    for i, (row, etype) in enumerate(zip(base_rows, event_types)):
        row_num = i + 2  # スプレッドシートの行番号（ヘッダーが1行目）
        new_row = list(row[:13])
        while len(new_row) < 13:
            new_row.append("")
        new_row.append(etype)
        for _, offset in _VLOOKUP_ITEMS:
            new_row.append(_vlookup(row_num, offset))
        result.append(new_row)
    return result


def _sort_paired(
    rows: list[list[str]], types: list[str]
) -> tuple[list[list[str]], list[str]]:
    """面談日時(index 3)で降順ソートし、行とイベント種別を同期して返す。"""
    paired = sorted(
        zip(rows, types),
        key=lambda x: x[0][3] if len(x[0]) > 3 else "",
        reverse=True,
    )
    if not paired:
        return [], []
    sorted_rows, sorted_types = zip(*paired)
    return list(sorted_rows), list(sorted_types)


# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
# メイン処理
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━


def run() -> dict[str, int]:
    """カレンダー予約を3層に分割して書き込む。

    Returns:
        各シートの書き込み件数を含む辞書。
    """
    log.info("=" * 50)
    log.info("カレンダー予約 3層データ処理 開始")
    log.info("=" * 50)

    all_data = get_all_values(CALENDAR_SHEET_NAME)
    if not all_data:
        log.warning("カレンダー予約シートが空です")
        return {}

    header = all_data[0]
    data_rows = all_data[1:]
    log.info("カレンダー予約: %d 件読み取り", len(data_rows))

    # ━━━ Layer 1: RAW分割（加工なし） ━━━
    log.info("--- Layer 1: RAW分割 ---")

    raw_buckets: dict[str, list[list[str]]] = {"STD": [], "PRM": [], "OTHER": []}

    for row in data_rows:
        event_name = row[1] if len(row) > 1 else ""
        plan = row[9] if len(row) > 9 else ""
        bucket = _classify_plan(plan, event_name)
        raw_buckets[bucket].append(row)

    results: dict[str, int] = {}
    for plan_key, sheet_name in RAW_RESERVATION_SHEETS.items():
        rows = raw_buckets.get(plan_key, [])
        rows.sort(key=lambda r: r[3] if len(r) > 3 else "", reverse=True)
        n = clear_and_write(sheet_name, header, rows)
        results[f"raw_{plan_key.lower()}"] = n
        log.info("  %s: %d 件", sheet_name, n)

    # ━━━ Layer 2: ビューシート生成 ━━━
    log.info("--- Layer 2: ビューシート ---")

    # 面談管理: 全プラン合算（全イベント）
    interview_base: list[list[str]] = []
    interview_types: list[str] = []

    # オリエンテーション: オリエンテーションのみ
    orientation_base: list[list[str]] = []
    orientation_types: list[str] = []

    for row in data_rows:
        event_name = row[1] if len(row) > 1 else ""
        etype = _classify_event_type(event_name)

        # 面談管理には全イベントを入れる
        interview_base.append(row)
        interview_types.append(etype)

        # オリエンテーションのみ別シート
        if "オリエンテーション" in event_name:
            orientation_base.append(row)
            orientation_types.append(etype)

    # 面談日時降順でソート
    interview_base, interview_types = _sort_paired(interview_base, interview_types)
    orientation_base, orientation_types = _sort_paired(
        orientation_base, orientation_types
    )

    # VLOOKUP数式を付与して書き込み
    interview_rows = _attach_formulas(interview_base, interview_types)
    orientation_rows = _attach_formulas(orientation_base, orientation_types)

    n_interview = clear_and_write(INTERVIEW_SHEET, _VIEW_HEADER, interview_rows)
    n_orientation = clear_and_write(ORIENTATION_SHEET, _VIEW_HEADER, orientation_rows)

    results["interview"] = n_interview
    results["orientation"] = n_orientation
    log.info("  %s: %d 件", INTERVIEW_SHEET, n_interview)
    log.info("  %s: %d 件", ORIENTATION_SHEET, n_orientation)

    log.info("=" * 50)
    log.info("カレンダー予約 3層データ処理 完了")
    log.info("=" * 50)

    return results


if __name__ == "__main__":
    result = run()
    for key, count in result.items():
        print(f"  {key}: {count}")
