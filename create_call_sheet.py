"""
架電シート作成スクリプト
- CSVからSTD会員を読み込み
- 会話履歴からクレーム・高リスク者を除外
- 新規Googleスプレッドシートに架電シートを作成
"""

import csv
import json
import gspread
from google.oauth2.service_account import Credentials
from pathlib import Path

CSV_PATH = "/Users/tatsu828/Desktop/スクショ/アップセル者一覧_2026_03_20_最新_20260320213943.csv"
SUPPORT_CSV_PATH = "/Users/tatsu828/Downloads/【個別相談サポート管理シート】 - メンバー管理シート.csv"
CREDENTIALS_PATH = Path(__file__).parent / "skillplus-automation" / "skill-plus-jsonキー.json"
EXCLUDE_JSON = Path(__file__).parent / "exclude_names.json"

SHARE_EMAIL = "addness.suisin@gmail.com"
AGGREGATION_SPREADSHEET_ID = "1VXyz4GEDfrFQPmZFR31Hdyv5YiHXE2jAjKOYn4PkbdQ"

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

FALSE_POSITIVE_NAMES = [
    "池松",
    "田口 俊介",
    "設計Designer奥村",
    "Momo S.",
    "nobue",
    "さくら",
]


def get_client():
    creds = Credentials.from_service_account_file(str(CREDENTIALS_PATH), scopes=SCOPES)
    return gspread.authorize(creds)


def load_exclude_list():
    with open(EXCLUDE_JSON, "r", encoding="utf-8") as f:
        data = json.load(f)

    exclude_display_names = set(data["exclude_display_names"])

    for fp_name in FALSE_POSITIVE_NAMES:
        exclude_display_names.discard(fp_name)

    return exclude_display_names


def load_support_exclusions():
    """個別相談サポート管理シートからLINE名・本名・電話番号を取得"""
    line_names = set()
    real_names = set()
    phones = set()

    with open(SUPPORT_CSV_PATH, "r", encoding="utf-8") as f:
        reader = csv.reader(f)
        next(reader)
        for row in reader:
            if len(row) > 16:
                ln = row[5].strip()
                rn = row[13].strip()
                ph = row[16].strip()
                if ln:
                    line_names.add(ln)
                if rn:
                    real_names.add(rn)
                if ph:
                    phones.add(ph)

    return line_names, real_names, phones


def load_csv_members():
    members = []
    with open(CSV_PATH, "r", encoding="cp932", errors="replace") as f:
        reader = csv.reader(f)
        next(reader)  # system header
        next(reader)  # human header
        for row in reader:
            if len(row) >= 11:
                members.append({
                    "id": row[0],
                    "display_name": row[1],
                    "last_name": row[3],
                    "first_name": row[4],
                    "last_name_kana": row[5] if len(row) > 5 else "",
                    "first_name_kana": row[6] if len(row) > 6 else "",
                    "enrollment_date": row[7] if len(row) > 7 else "",
                    "phone": row[10] if len(row) > 10 else "",
                    "email": row[9] if len(row) > 9 else "",
                })
    return members


def main():
    print("認証中...")
    client = get_client()

    print("除外リスト読み込み...")
    exclude_names = load_exclude_list()
    print(f"  クレーム/リスク除外: {len(exclude_names)}名")

    print("個別相談サポート管理シート読み込み...")
    support_line_names, support_real_names, support_phones = load_support_exclusions()
    print(f"  個別相談対象: LINE名{len(support_line_names)}件 / 本名{len(support_real_names)}件 / 電話{len(support_phones)}件")

    print("CSV読み込み...")
    all_members = load_csv_members()
    print(f"  全会員: {len(all_members)}名")

    target_members = []
    excluded_members = []
    support_excluded_members = []
    no_phone_members = []

    for m in all_members:
        full_name = f"{m['last_name']} {m['first_name']}".strip()
        full_name_no_space = f"{m['last_name']}{m['first_name']}".strip()

        if m["display_name"] in exclude_names:
            excluded_members.append({**m, "exclude_reason": "クレーム/リスク"})
        elif (m["display_name"] in support_line_names
              or full_name in support_real_names
              or full_name_no_space in support_real_names
              or m["phone"].strip() in support_phones):
            support_excluded_members.append({**m, "exclude_reason": "個別相談サポート対象者"})
        elif not m["phone"].strip():
            no_phone_members.append(m)
        else:
            target_members.append(m)

    print(f"  架電対象: {len(target_members)}名")
    print(f"  除外（クレーム/リスク）: {len(excluded_members)}名")
    print(f"  除外（個別相談サポート）: {len(support_excluded_members)}名")
    print(f"  電話番号なし: {len(no_phone_members)}名")

    print("\n既存スプレッドシートに架電シートを追加中...")
    spreadsheet = client.open_by_key(AGGREGATION_SPREADSHEET_ID)
    print(f"  スプレッドシート: {spreadsheet.title}")
    print(f"  URL: {spreadsheet.url}")

    # === 架電対象シート ===
    MAIN_SHEET_NAME = "架電_STDアップセル対象者"
    try:
        ws_main = spreadsheet.worksheet(MAIN_SHEET_NAME)
        ws_main.clear()
    except gspread.exceptions.WorksheetNotFound:
        ws_main = spreadsheet.add_worksheet(title=MAIN_SHEET_NAME, rows=len(target_members) + 10, cols=20)

    header = [
        "No.", "姓", "名", "姓名", "ふりがな",
        "LINE名", "電話番号", "メールアドレス", "入会日",
        "架電日", "結果", "備考",
    ]

    rows = []
    for i, m in enumerate(target_members, 1):
        full_name = f"{m['last_name']} {m['first_name']}".strip()
        kana = f"{m['last_name_kana']} {m['first_name_kana']}".strip()
        rows.append([
            i,
            m["last_name"],
            m["first_name"],
            full_name,
            kana,
            m["display_name"],
            m["phone"],
            m["email"],
            m["enrollment_date"],
            "", "", "",
        ])

    all_data = [header] + rows
    end_cell = gspread.utils.rowcol_to_a1(len(all_data), len(header))
    ws_main.update(f"A1:{end_cell}", all_data, value_input_option="USER_ENTERED")
    print(f"  架電対象シート: {len(rows)}名書き込み完了")

    # ヘッダー書式設定 (A-L = 12列)
    ws_main.format("A1:L1", {
        "backgroundColor": {"red": 0.2, "green": 0.4, "blue": 0.7},
        "textFormat": {"bold": True, "foregroundColor": {"red": 1, "green": 1, "blue": 1}},
        "horizontalAlignment": "CENTER",
    })

    ws_main.freeze(rows=1)

    # 結果列の注記
    ws_main.update_note("K1", "接続済 / 不在 / 折返待ち / アポ獲得 / NG / 留守電")

    # 列幅調整
    col_widths = [
        (0, 1, 50),    # No.
        (1, 3, 80),    # 姓, 名
        (3, 4, 130),   # 姓名
        (4, 5, 140),   # ふりがな
        (5, 6, 160),   # LINE名
        (6, 7, 130),   # 電話番号
        (7, 8, 200),   # メールアドレス
        (8, 9, 100),   # 入会日
        (9, 10, 100),  # 架電日
        (10, 11, 100), # 結果
        (11, 12, 250), # 備考
    ]
    requests = [
        {"updateDimensionProperties": {
            "range": {"sheetId": ws_main.id, "dimension": "COLUMNS",
                      "startIndex": s, "endIndex": e},
            "properties": {"pixelSize": w}, "fields": "pixelSize"}}
        for s, e, w in col_widths
    ]

    if len(rows) > 0:
        # 結果列（K列 = index 10）の背景色
        requests.append({
            "repeatCell": {
                "range": {
                    "sheetId": ws_main.id,
                    "startRowIndex": 1,
                    "endRowIndex": len(rows) + 1,
                    "startColumnIndex": 10,
                    "endColumnIndex": 11,
                },
                "cell": {
                    "userEnteredFormat": {
                        "backgroundColor": {"red": 1.0, "green": 0.95, "blue": 0.8},
                    }
                },
                "fields": "userEnteredFormat.backgroundColor",
            }
        })

        # ドロップダウン（結果列）
        validation_values = ["接続済", "不在", "折返待ち", "アポ獲得", "NG", "留守電"]
        requests.append({
            "setDataValidation": {
                "range": {
                    "sheetId": ws_main.id,
                    "startRowIndex": 1,
                    "endRowIndex": len(rows) + 1,
                    "startColumnIndex": 10,
                    "endColumnIndex": 11,
                },
                "rule": {
                    "condition": {
                        "type": "ONE_OF_LIST",
                        "values": [{"userEnteredValue": v} for v in validation_values],
                    },
                    "showCustomUi": True,
                    "strict": False,
                },
            }
        })

    spreadsheet.batch_update({"requests": requests})
    print("  書式設定完了")

    # === 除外者シート ===
    EX_SHEET_NAME = "架電_除外者一覧"
    try:
        ws_excluded = spreadsheet.worksheet(EX_SHEET_NAME)
        ws_excluded.clear()
    except gspread.exceptions.WorksheetNotFound:
        ws_excluded = spreadsheet.add_worksheet(title=EX_SHEET_NAME, rows=len(excluded_members) + 10, cols=10)

    ex_header = ["No.", "姓", "名", "姓名", "電話番号", "入会日", "除外理由"]

    with open(EXCLUDE_JSON, "r", encoding="utf-8") as f:
        exclude_data = json.load(f)

    reason_map = {}
    for detail in exclude_data["exclude_details"]:
        dn = detail["display_name"]
        if dn not in [fp for fp in FALSE_POSITIVE_NAMES]:
            reason_map[dn] = f"{detail['risk']}: {detail['reason']}（{', '.join(detail['keywords'])}）"

    all_excluded = excluded_members + support_excluded_members

    ex_rows = []
    for i, m in enumerate(all_excluded, 1):
        full_name = f"{m['last_name']} {m['first_name']}".strip()
        if m.get("exclude_reason") == "個別相談サポート対象者":
            reason = "個別相談サポート管理シート該当者"
        else:
            reason = reason_map.get(m["display_name"], "会話履歴よりクレーム/解約リスクあり")
        ex_rows.append([
            i, m["last_name"], m["first_name"], full_name,
            m["phone"], m["enrollment_date"], reason,
        ])

    total_ex_rows = len(all_excluded) + 10
    try:
        ws_excluded.resize(rows=max(total_ex_rows, 10))
    except Exception:
        pass

    ex_all = [ex_header] + ex_rows
    ex_end = gspread.utils.rowcol_to_a1(len(ex_all), len(ex_header))
    ws_excluded.update(f"A1:{ex_end}", ex_all, value_input_option="USER_ENTERED")

    ws_excluded.format("A1:G1", {
        "backgroundColor": {"red": 0.8, "green": 0.2, "blue": 0.2},
        "textFormat": {"bold": True, "foregroundColor": {"red": 1, "green": 1, "blue": 1}},
        "horizontalAlignment": "CENTER",
    })
    ws_excluded.freeze(rows=1)
    print(f"  除外者シート: {len(ex_rows)}名書き込み完了")
    print(f"    内訳: クレーム/リスク={len(excluded_members)}名, 個別相談サポート={len(support_excluded_members)}名")

    # === 電話番号なしシート ===
    if no_phone_members:
        NP_SHEET_NAME = "架電_電話番号なし"
        try:
            ws_nophone = spreadsheet.worksheet(NP_SHEET_NAME)
            ws_nophone.clear()
        except gspread.exceptions.WorksheetNotFound:
            ws_nophone = spreadsheet.add_worksheet(title=NP_SHEET_NAME, rows=len(no_phone_members) + 5, cols=8)
        np_header = ["No.", "姓", "名", "姓名", "メールアドレス", "入会日"]
        np_rows = []
        for i, m in enumerate(no_phone_members, 1):
            full_name = f"{m['last_name']} {m['first_name']}".strip()
            np_rows.append([
                i, m["last_name"], m["first_name"], full_name,
                m["email"], m["enrollment_date"],
            ])
        np_all = [np_header] + np_rows
        np_end = gspread.utils.rowcol_to_a1(len(np_all), len(np_header))
        ws_nophone.update(f"A1:{np_end}", np_all, value_input_option="USER_ENTERED")
        ws_nophone.format("A1:F1", {
            "backgroundColor": {"red": 0.6, "green": 0.6, "blue": 0.6},
            "textFormat": {"bold": True, "foregroundColor": {"red": 1, "green": 1, "blue": 1}},
            "horizontalAlignment": "CENTER",
        })
        ws_nophone.freeze(rows=1)
        print(f"  電話番号なしシート: {len(np_rows)}名書き込み完了")

    # === サマリーシート ===
    SM_SHEET_NAME = "架電_サマリー"
    try:
        ws_summary = spreadsheet.worksheet(SM_SHEET_NAME)
        ws_summary.clear()
    except gspread.exceptions.WorksheetNotFound:
        ws_summary = spreadsheet.add_worksheet(title=SM_SHEET_NAME, rows=20, cols=4)
    summary_data = [
        ["項目", "人数", "", ""],
        ["CSV全体（STD会員）", len(all_members), "", ""],
        ["架電対象者", len(target_members), "", ""],
        ["除外者（クレーム/リスク）", len(excluded_members), "", ""],
        ["除外者（個別相談サポート）", len(support_excluded_members), "", ""],
        ["除外者合計", len(excluded_members) + len(support_excluded_members), "", ""],
        ["電話番号なし", len(no_phone_members), "", ""],
        ["", "", "", ""],
        ["【担当者】", "", "", ""],
        ["営業部側", "（記入）", "", ""],
        ["サポート側", "小笠原 / 小澤", "", ""],
        ["", "", "", ""],
        ["【連絡方法】", "", "", ""],
        ["LINEグループで都度連携", "", "", ""],
    ]
    sm_end = gspread.utils.rowcol_to_a1(len(summary_data), 4)
    ws_summary.update(f"A1:{sm_end}", summary_data, value_input_option="USER_ENTERED")

    ws_summary.format("A1:D1", {
        "backgroundColor": {"red": 0.2, "green": 0.6, "blue": 0.3},
        "textFormat": {"bold": True, "foregroundColor": {"red": 1, "green": 1, "blue": 1}},
        "horizontalAlignment": "CENTER",
    })
    ws_summary.format("A7:A7", {"textFormat": {"bold": True}})
    ws_summary.format("A11:A11", {"textFormat": {"bold": True}})
    print("  サマリーシート作成完了")

    print(f"\n{'='*60}")
    print(f"架電シート作成完了!")
    print(f"URL: {spreadsheet.url}")
    print(f"{'='*60}")
    print(f"  架電対象: {len(target_members)}名")
    print(f"  除外（クレーム/リスク）: {len(excluded_members)}名")
    print(f"  除外（個別相談サポート）: {len(support_excluded_members)}名")
    print(f"  除外合計: {len(excluded_members) + len(support_excluded_members)}名")
    print(f"  電話番号なし: {len(no_phone_members)}名")
    print(f"{'='*60}")


if __name__ == "__main__":
    main()
