"""日別シート作成スクリプト
GAS の createDailySheet と同等の日付シートを Python/gspread で生成する。

Usage:
    python -m scripts.create_daily_sheet
    python -m scripts.create_daily_sheet --date 2026/04/10
    python -m scripts.create_daily_sheet --date 2026/04/10 --force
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
from utils.logger import get_logger

log = get_logger(__name__)

_SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

DAILY_HEADER = [
    "担当者", "引き継ぎ", "プロダクト", "userId", "時間",
    "本名", "LINE名", "問い合わせ", "意図/緊急度",
    "AI案", "返信入力", "一時返信", "済み", "メモ",
]
HEADER_WITH_ELAPSED = DAILY_HEADER + ["経過"]

COL_WIDTHS = [70, 70, 35, 10, 85, 85, 85, 250, 110, 250, 250, 45, 45, 100, 45]

PLAN_COLORS = {
    "STD": {"red": 0.733, "green": 0.871, "blue": 0.984},
    "PRM": {"red": 1.0, "green": 0.878, "blue": 0.698},
    "ELT": {"red": 0.784, "green": 0.902, "blue": 0.788},
    "SPS": {"red": 1.0, "green": 0.804, "blue": 0.824},
}

# サポート対応シートのカラムインデックス
_S_PLAN, _S_TS, _S_NAME, _S_LINE, _S_MSG = 0, 1, 2, 3, 4
_S_INTENT, _S_AI, _S_URG, _S_ACTION = 5, 6, 7, 8
_S_STATUS, _S_STAFF, _S_NOTES, _S_UID = 9, 10, 11, 12


def _get_client() -> gspread.Client:
    creds = Credentials.from_service_account_file(
        str(GOOGLE_CREDENTIALS_PATH), scopes=_SCOPES,
    )
    return gspread.authorize(creds)


# ───────────────────────────────────────────────
# userIdマスタ
# ───────────────────────────────────────────────
def load_master(ss: gspread.Spreadsheet) -> dict[str, dict]:
    """userIdマスタ → { userId: {name, line_name, plan, reg_id, lstep_link} }"""
    master: dict[str, dict] = {}
    try:
        ws = ss.worksheet("userIdマスタ")
        data = ws.get_all_values()
        for row in data[1:]:
            if len(row) < 6:
                continue
            uid = str(row[0]).strip()
            if not uid:
                continue
            master[uid] = {
                "name": str(row[1]).strip(),
                "line_name": str(row[2]).strip(),
                "plan": str(row[3]).strip(),
                "reg_id": str(row[4]).strip(),
                "lstep_link": str(row[5]).strip(),
            }
        log.info("userIdマスタ: %d 件ロード", len(master))
    except Exception as e:
        log.warning("userIdマスタ読み込み失敗: %s", e)
    return master


# ───────────────────────────────────────────────
# 担当者一覧
# ───────────────────────────────────────────────
def load_staff_list(ss: gspread.Spreadsheet) -> list[str]:
    """担当者一覧シートからスタッフ名を取得"""
    try:
        ws = ss.worksheet("担当者一覧")
        data = ws.get_all_values()
        staff = [row[0] for row in data[1:] if row and row[0].strip()]
        log.info("担当者一覧: %d 名", len(staff))
        return staff
    except Exception as e:
        log.warning("担当者一覧の読み込み失敗: %s", e)
        return []


# ───────────────────────────────────────────────
# サポート対応シートからデータ取得
# ───────────────────────────────────────────────
def read_support_for_date(ss: gspread.Spreadsheet, target_date: str) -> list[list]:
    """サポート対応シートから target_date に該当する行を返す。"""
    try:
        ws = ss.worksheet("サポート対応")
        data = ws.get_all_values()
    except Exception as e:
        log.warning("サポート対応シート読み込み失敗: %s", e)
        return []

    if len(data) <= 1:
        return []

    prefix_slash = target_date
    prefix_dash = target_date.replace("/", "-")

    rows = []
    for row in data[1:]:
        if len(row) < 5:
            continue
        ts = str(row[_S_TS]).strip()
        if not ts:
            continue
        if ts.startswith(prefix_slash) or ts.startswith(prefix_dash):
            rows.append(row)

    log.info("サポート対応: %s のデータ %d 件", target_date, len(rows))
    return rows


def build_daily_row(support_row: list, master_map: dict) -> dict:
    """サポート対応の行 → 日別シートの行に変換。"""

    def _s(idx: int) -> str:
        return str(support_row[idx]).strip() if len(support_row) > idx else ""

    plan = _s(_S_PLAN)
    timestamp = _s(_S_TS)
    name = _s(_S_NAME)
    line_name = _s(_S_LINE)
    message = _s(_S_MSG)
    intent = _s(_S_INTENT)
    ai_reply = _s(_S_AI)
    urgency = _s(_S_URG)
    action = _s(_S_ACTION)
    staff = _s(_S_STAFF)
    notes = _s(_S_NOTES)
    user_id = _s(_S_UID)

    intent_display = intent
    if urgency == "高":
        intent_display = "🔴 " + intent
    if action:
        intent_display += "\n→ " + action

    lstep_link = ""
    if user_id and user_id in master_map:
        entry = master_map[user_id]
        if entry.get("name"):
            name = entry["name"]
        if entry.get("line_name"):
            line_name = entry["line_name"]
        if entry.get("plan"):
            plan = entry["plan"]
        lstep_link = entry.get("lstep_link", "")

    return {
        "row": [
            staff, "", plan, user_id, timestamp,
            name, line_name, message, intent_display,
            ai_reply, "", False, False, notes,
        ],
        "lstep_link": lstep_link,
    }


# ───────────────────────────────────────────────
# 未返信引き継ぎ
# ───────────────────────────────────────────────
def collect_unreplied(ss: gspread.Spreadsheet, today_name: str) -> list[dict]:
    """過去7日分の日付シートから未返信行を収集。

    ヘッダー名でカラムを特定するため、レイアウト違いに対応。
    ヘッダー行がない旧GASシートも固定マッピングで処理する。
    """
    unreplied: list[dict] = []
    today = datetime.strptime(today_name, "%Y/%m/%d")

    TARGET_COLS = {
        "担当者": 0, "引き継ぎ": 1, "プロダクト": 2, "userId": 3,
        "時間": 4, "本名": 5, "LINE名": 6, "問い合わせ": 7,
        "意図/緊急度": 8, "AI案": 9, "返信入力": 10,
        "一時返信": 11, "済み": 12, "メモ": 13,
    }

    NAME_ALIASES: dict[str, str] = {
        "返信担当者": "担当者",
        "引き継ぎ者": "引き継ぎ",
        "受信日時": "時間",
        "問い合わせ内容": "問い合わせ",
        "返信文[AI]": "AI案",
        "AI回答案": "AI案",
        "返信内容[人間]": "返信入力",
        "一次返信": "一時返信",
        "返信ずみ": "済み",
        "対応済み": "済み",
        "対応中メモ": "メモ",
    }

    # ヘッダー行がない旧GASレイアウト用 (Lステップ列=index7 をスキップ)
    _OLD_GAS_MAP: dict[str, int] = {
        "担当者": 0, "引き継ぎ": 1, "プロダクト": 2, "userId": 3,
        "時間": 4, "本名": 5, "LINE名": 6,
        "問い合わせ": 8, "意図/緊急度": 9, "AI案": 10,
        "返信入力": 11, "一時返信": 12, "済み": 13,
    }

    known_names = set(TARGET_COLS.keys()) | set(NAME_ALIASES.keys())

    for d in range(1, 8):
        past = today - timedelta(days=d)
        sheet_name = past.strftime("%Y/%m/%d")
        try:
            ws = ss.worksheet(sheet_name)
        except Exception:
            continue

        data = ws.get_all_values()
        if len(data) < 2:
            continue

        header = data[0]
        header_matches = sum(1 for h in header if h.strip() in known_names)

        if header_matches >= 3:
            src_map: dict[str, int] = {}
            for i, h in enumerate(header):
                h_clean = h.strip()
                if h_clean in TARGET_COLS:
                    src_map[h_clean] = i
                elif h_clean in NAME_ALIASES:
                    src_map[NAME_ALIASES[h_clean]] = i
            data_rows = data[1:]
        else:
            log.info("%s: ヘッダー行なし → 旧GASレイアウトで処理", sheet_name)
            src_map = dict(_OLD_GAS_MAP)
            data_rows = data

        replied_idx = src_map.get("済み")
        msg_idx = src_map.get("問い合わせ")

        if replied_idx is None or msg_idx is None:
            log.warning("%s: 「済み」または「問い合わせ」列が見つかりません (map=%s)",
                        sheet_name, src_map)
            continue

        count = 0
        for row in data_rows:
            if replied_idx >= len(row) or msg_idx >= len(row):
                continue

            replied = str(row[replied_idx]).strip()
            message = str(row[msg_idx]).strip()

            if replied.upper() in ("TRUE", "はい") or not message:
                continue

            carry_row: list = [""] * 14
            for col_name, target_idx in TARGET_COLS.items():
                src_idx = src_map.get(col_name)
                if src_idx is not None and src_idx < len(row):
                    carry_row[target_idx] = row[src_idx]

            carry_row[11] = False
            carry_row[12] = False

            note = str(carry_row[13])
            if "[引継]" not in note:
                carry_row[13] = f"[引継]{sheet_name} " + note

            unreplied.append({"row": carry_row, "lstep_link": ""})
            count += 1

        if count:
            log.info("%s: 未返信 %d 件", sheet_name, count)

    log.info("未返信引き継ぎ合計: %d 件", len(unreplied))
    return unreplied


# ───────────────────────────────────────────────
# 重複排除 / ソート
# ───────────────────────────────────────────────
def _dedup_key(row: list) -> str:
    user_id = str(row[3]).strip()
    name = str(row[5]).strip()
    msg = str(row[7]).strip()[:80]
    return (user_id or name) + "|" + msg


def deduplicate(items: list[dict]) -> list[dict]:
    seen: set[str] = set()
    result: list[dict] = []
    for item in items:
        key = _dedup_key(item["row"])
        if key not in seen:
            seen.add(key)
            result.append(item)
    removed = len(items) - len(result)
    if removed:
        log.info("重複除外: %d 件", removed)
    return result


def _ts_sort_key(item: dict) -> datetime:
    ts = str(item["row"][4]).strip()
    for fmt in ("%Y/%m/%d %H:%M:%S", "%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M"):
        try:
            return datetime.strptime(ts, fmt)
        except ValueError:
            continue
    return datetime.max


def sort_items(items: list[dict]) -> list[dict]:
    """引き継ぎ → 当日の順に並べ、各グループ内は時刻順。"""
    carry = [i for i in items if "[引継]" in str(i["row"][13])]
    today = [i for i in items if "[引継]" not in str(i["row"][13])]
    carry.sort(key=_ts_sort_key)
    today.sort(key=_ts_sort_key)
    return carry + today


# ───────────────────────────────────────────────
# シート書き込み
# ───────────────────────────────────────────────
def write_data(ws: gspread.Worksheet, daily_rows: list[list], lstep_links: list[str]) -> None:
    """ヘッダー + データ行 + 経過数式 を書き込む。"""
    ws.update(range_name="A1", values=[HEADER_WITH_ELAPSED],
              value_input_option="USER_ENTERED")
    if not daily_rows:
        return

    for i, (row, link) in enumerate(zip(daily_rows, lstep_links)):
        if link and row[6]:
            display = str(row[6]).replace('"', '""')
            url = str(link).replace('"', '""')
            row[6] = f'=HYPERLINK("{url}","{display}")'

    end_cell = gspread.utils.rowcol_to_a1(len(daily_rows) + 1, 14)
    ws.update(range_name=f"A2:{end_cell}", values=daily_rows,
              value_input_option="USER_ENTERED")

    formulas = []
    for i in range(len(daily_rows)):
        r = i + 2
        formulas.append([
            f'=IF(M{r}=TRUE,"済",IF(E{r}="","",IF(INT((NOW()-E{r})*24)>0,'
            f'INT((NOW()-E{r})*24)&"h",INT((NOW()-E{r})*24*60)&"m")))'
        ])
    end_f = gspread.utils.rowcol_to_a1(len(daily_rows) + 1, 15)
    ws.update(range_name=f"O2:{end_f}", values=formulas,
              value_input_option="USER_ENTERED")


# ───────────────────────────────────────────────
# 書式設定
# ───────────────────────────────────────────────
def build_format_requests(
    sheet_id: int,
    n_rows: int,
    daily_rows: list[list],
    staff_list: list[str],
) -> list[dict]:
    """全書式設定の batch_update リクエストを構築。"""
    reqs: list[dict] = []

    # 1. ヘッダー: ダークブルー(#1a237e)背景、白文字、太字
    reqs.append({"repeatCell": {
        "range": {"sheetId": sheet_id, "startRowIndex": 0, "endRowIndex": 1,
                  "startColumnIndex": 0, "endColumnIndex": len(HEADER_WITH_ELAPSED)},
        "cell": {"userEnteredFormat": {
            "backgroundColor": {"red": 0.102, "green": 0.137, "blue": 0.494},
            "textFormat": {"foregroundColor": {"red": 1, "green": 1, "blue": 1}, "bold": True},
        }},
        "fields": "userEnteredFormat(backgroundColor,textFormat)",
    }})

    # 2. 行固定: 1行目
    reqs.append({"updateSheetProperties": {
        "properties": {"sheetId": sheet_id, "gridProperties": {"frozenRowCount": 1}},
        "fields": "gridProperties.frozenRowCount",
    }})

    # 3. 列幅
    for i, w in enumerate(COL_WIDTHS):
        reqs.append({"updateDimensionProperties": {
            "range": {"sheetId": sheet_id, "dimension": "COLUMNS",
                      "startIndex": i, "endIndex": i + 1},
            "properties": {"pixelSize": w}, "fields": "pixelSize",
        }})

    # 4. D列(userId)を非表示
    reqs.append({"updateDimensionProperties": {
        "range": {"sheetId": sheet_id, "dimension": "COLUMNS",
                  "startIndex": 3, "endIndex": 4},
        "properties": {"hiddenByUser": True}, "fields": "hiddenByUser",
    }})

    # 15. タブカラー #4285f4
    reqs.append({"updateSheetProperties": {
        "properties": {"sheetId": sheet_id,
                       "tabColorStyle": {"rgbColor": {"red": 0.26, "green": 0.52, "blue": 0.96}}},
        "fields": "tabColorStyle",
    }})

    if n_rows == 0:
        return reqs

    # 5. L列(一時返信=11)・M列(済み=12)にチェックボックス
    for col_idx in [11, 12]:
        reqs.append({"setDataValidation": {
            "range": {"sheetId": sheet_id, "startRowIndex": 1, "endRowIndex": 1 + n_rows,
                      "startColumnIndex": col_idx, "endColumnIndex": col_idx + 1},
            "rule": {"condition": {"type": "BOOLEAN"}, "strict": True, "showCustomUi": True},
        }})

    # 6. E列(時間)の日時フォーマット MM/dd HH:mm
    reqs.append({"repeatCell": {
        "range": {"sheetId": sheet_id, "startRowIndex": 1, "endRowIndex": 1 + n_rows,
                  "startColumnIndex": 4, "endColumnIndex": 5},
        "cell": {"userEnteredFormat": {
            "numberFormat": {"type": "DATE_TIME", "pattern": "MM/dd HH:mm"},
        }},
        "fields": "userEnteredFormat.numberFormat",
    }})

    # 8. 条件付き書式: M列(済み) or L列(一時返信) = TRUE → グレーアウト
    reqs.append({"addConditionalFormatRule": {"rule": {
        "ranges": [{"sheetId": sheet_id, "startRowIndex": 1,
                    "startColumnIndex": 0, "endColumnIndex": 15}],
        "booleanRule": {
            "condition": {"type": "CUSTOM_FORMULA",
                          "values": [{"userEnteredValue": "=OR($M2=TRUE,$L2=TRUE)"}]},
            "format": {
                "backgroundColor": {"red": 0.9, "green": 0.9, "blue": 0.9},
                "textFormat": {"foregroundColor": {"red": 0.6, "green": 0.6, "blue": 0.6}},
            },
        },
    }, "index": 0}})

    # 9. プラン色（C列のみ）— 条件付き書式で効率的に適用
    for plan, color in PLAN_COLORS.items():
        reqs.append({"addConditionalFormatRule": {"rule": {
            "ranges": [{"sheetId": sheet_id, "startRowIndex": 1,
                        "startColumnIndex": 2, "endColumnIndex": 3}],
            "booleanRule": {
                "condition": {"type": "CUSTOM_FORMULA",
                              "values": [{"userEnteredValue": f'=$C2="{plan}"'}]},
                "format": {"backgroundColor": color, "textFormat": {"bold": True}},
            },
        }, "index": 0}})

    # 10. 緊急度「高」の行 → 行全体を #cc0000 背景、白文字、太字（セル単位）
    for i, row in enumerate(daily_rows):
        intent = str(row[8]).strip()
        if intent.startswith("🔴"):
            rn = i + 2
            reqs.append({"repeatCell": {
                "range": {"sheetId": sheet_id, "startRowIndex": rn - 1, "endRowIndex": rn,
                          "startColumnIndex": 0, "endColumnIndex": 14},
                "cell": {"userEnteredFormat": {
                    "backgroundColor": {"red": 0.8, "green": 0, "blue": 0},
                    "textFormat": {"bold": True,
                                   "foregroundColor": {"red": 1, "green": 1, "blue": 1}},
                }},
                "fields": "userEnteredFormat(backgroundColor,textFormat)",
            }})

    # 11. 担当者プルダウン（A列・B列）
    if staff_list:
        vals = [{"userEnteredValue": s} for s in staff_list]
        for col in [0, 1]:
            reqs.append({"setDataValidation": {
                "range": {"sheetId": sheet_id, "startRowIndex": 1,
                          "endRowIndex": 1 + max(n_rows, 100),
                          "startColumnIndex": col, "endColumnIndex": col + 1},
                "rule": {"condition": {"type": "ONE_OF_LIST", "values": vals},
                         "strict": False, "showCustomUi": True},
            }})

    # 13. テキスト折り返し: CLIP
    reqs.append({"repeatCell": {
        "range": {"sheetId": sheet_id, "startRowIndex": 1, "endRowIndex": 1 + n_rows,
                  "startColumnIndex": 0, "endColumnIndex": 15},
        "cell": {"userEnteredFormat": {"wrapStrategy": "CLIP"}},
        "fields": "userEnteredFormat.wrapStrategy",
    }})

    # 14. 行高さ: 72px
    reqs.append({"updateDimensionProperties": {
        "range": {"sheetId": sheet_id, "dimension": "ROWS",
                  "startIndex": 1, "endIndex": 1 + n_rows},
        "properties": {"pixelSize": 72}, "fields": "pixelSize",
    }})

    return reqs


# ───────────────────────────────────────────────
# メイン
# ───────────────────────────────────────────────
def main() -> None:
    parser = argparse.ArgumentParser(description="日別シート作成")
    parser.add_argument("--date", help="作成する日付 (yyyy/MM/dd)")
    parser.add_argument("--force", action="store_true",
                        help="既存シートをバックアップ後に上書き")
    args = parser.parse_args()

    target_date = args.date or datetime.now().strftime("%Y/%m/%d")
    log.info("=== 日別シート作成: %s ===", target_date)

    client = _get_client()
    ss = client.open_by_key(SPREADSHEET_ID)
    log.info("スプレッドシート接続: %s", ss.title)

    # ── 既存シートの処理 ──
    try:
        existing_ws = ss.worksheet(target_date)
        if args.force:
            bak_name = f"{target_date}_bak"
            try:
                old_bak = ss.worksheet(bak_name)
                ss.del_worksheet(old_bak)
            except gspread.exceptions.WorksheetNotFound:
                pass
            existing_ws.update_title(bak_name)
            log.info("既存シートを %s にリネーム", bak_name)
        else:
            log.error("シート「%s」は既に存在します。--force で上書きできます。", target_date)
            sys.exit(1)
    except gspread.exceptions.WorksheetNotFound:
        pass

    # ── 1. userIdマスタ ──
    log.info("--- userIdマスタ読み込み ---")
    master = load_master(ss)

    # ── 2. サポート対応シートから当日データ取得 ──
    log.info("--- サポート対応シート読み込み ---")
    support_rows = read_support_for_date(ss, target_date)
    support_items = [build_daily_row(r, master) for r in support_rows]

    # ── 3. 過去の日付シートから未返信引き継ぎ ──
    log.info("--- 未返信引き継ぎ ---")
    carry_items = collect_unreplied(ss, target_date)
    for item in carry_items:
        row = item["row"]
        uid = str(row[3]).strip()
        if uid and uid in master:
            entry = master[uid]
            if entry.get("name"):
                row[5] = entry["name"]
            if entry.get("line_name"):
                row[6] = entry["line_name"]
            if entry.get("plan"):
                row[2] = entry["plan"]
            item["lstep_link"] = entry.get("lstep_link", "")

    # ── 4. 統合 → 重複排除 → ソート ──
    all_items = carry_items + support_items
    all_items = deduplicate(all_items)
    all_items = sort_items(all_items)

    n_carry = sum(1 for i in all_items if "[引継]" in str(i["row"][13]))
    log.info("最終データ: %d 件（引継 %d + 当日 %d）",
             len(all_items), n_carry, len(all_items) - n_carry)

    # ── 5. 担当者一覧 ──
    staff_list = load_staff_list(ss)

    # ── 6. シート作成 ──
    n = len(all_items)
    ws = ss.add_worksheet(title=target_date, rows=max(n + 10, 100), cols=20)
    sheet_id = ws.id
    log.info("シート「%s」作成 (id=%d)", target_date, sheet_id)

    # ── 7. 書式リクエスト構築（データ変更前に行う） ──
    daily_rows = [item["row"] for item in all_items]
    lstep_links = [item["lstep_link"] for item in all_items]
    reqs = build_format_requests(sheet_id, n, daily_rows, staff_list)

    # ── 8. データ書き込み（HYPERLINK 数式を埋め込む） ──
    write_data(ws, daily_rows, lstep_links)
    log.info("データ書き込み: %d 件", n)

    # ── 9. 書式設定の適用（100件ずつバッチ送信） ──
    for i in range(0, len(reqs), 100):
        ss.batch_update({"requests": reqs[i : i + 100]})
    log.info("書式設定完了 (リクエスト %d 件)", len(reqs))

    log.info("=== 完了: %s (%d 件) ===", target_date, n)


if __name__ == "__main__":
    main()
