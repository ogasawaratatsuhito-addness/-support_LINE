"""
既存の架電シート(xlsx)に「入会9〜12ヶ月」タブを追加する。
- CSVデータを読み込み
- クレーム/リスク除外 + 個別相談サポート除外を適用
- 既存タブと同じカラム構成で作成
"""

import csv
import json
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from copy import copy
from pathlib import Path

XLSX_PATH = "/Users/tatsu828/Downloads/スキルプラス架電シート｜2026_3_20_決済方法追加.xlsx"
CSV_PATH = "/Users/tatsu828/Downloads/アップセル者一覧_2026_03_27_最新_20260327185107.csv"
OUTPUT_PATH = "/Users/tatsu828/Downloads/スキルプラス架電シート｜2026_3_20_決済方法追加.xlsx"

SUPPORT_CSV_PATH = "/Users/tatsu828/Downloads/【個別相談サポート管理シート】 - メンバー管理シート.csv"
EXCLUDE_JSON = Path(__file__).parent / "exclude_names.json"

PAYMENT_COLS = ["自社分割", "一括", "アップセル", "京都信販", "日本プラム", "CBS", "クレカ一括", "銀振一括"]
FALSE_POSITIVE_NAMES = ["池松", "田口 俊介", "設計Designer奥村", "Momo S.", "nobue", "さくら"]
TAB_NAME = "入会9〜12ヶ月"


def load_exclude_names():
    with open(EXCLUDE_JSON, "r", encoding="utf-8") as f:
        data = json.load(f)
    exclude = set(data["exclude_display_names"])
    for fp in FALSE_POSITIVE_NAMES:
        exclude.discard(fp)
    return exclude


def load_support_exclusions():
    line_names = set()
    real_names = set()
    phones = set()
    if not Path(SUPPORT_CSV_PATH).exists():
        print(f"  ※個別相談サポートCSVが見つかりません。スキップします。")
        return line_names, real_names, phones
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
        next(reader)
        next(reader)
        for row in reader:
            if len(row) < 19:
                continue

            payment_flags = row[2:10]
            methods = []
            for i, flag in enumerate(payment_flags):
                if flag.strip() == "1":
                    methods.append(PAYMENT_COLS[i])
            payment_str = " / ".join(methods) if methods else ""

            members.append({
                "id": row[0],
                "display_name": row[1],
                "last_name": row[11],
                "first_name": row[12],
                "last_name_kana": row[13] if len(row) > 13 else "",
                "first_name_kana": row[14] if len(row) > 14 else "",
                "enrollment_date": row[15] if len(row) > 15 else "",
                "email": row[17] if len(row) > 17 else "",
                "phone": row[18] if len(row) > 18 else "",
                "payment": payment_str,
            })
    return members


def main():
    print("除外リスト読み込み...")
    exclude_names = load_exclude_names()
    support_ln, support_rn, support_ph = load_support_exclusions()
    print(f"  クレーム/リスク除外: {len(exclude_names)}名")
    print(f"  個別相談サポート: LINE名{len(support_ln)}件")

    print("CSV読み込み...")
    all_members = load_csv_members()
    print(f"  全会員: {len(all_members)}名")

    target = []
    excluded = 0
    no_phone = 0
    for m in all_members:
        full_name = f"{m['last_name']} {m['first_name']}".strip()
        full_name_ns = f"{m['last_name']}{m['first_name']}".strip()

        if m["display_name"] in exclude_names:
            excluded += 1
        elif (m["display_name"] in support_ln
              or full_name in support_rn
              or full_name_ns in support_rn
              or m["phone"].strip() in support_ph):
            excluded += 1
        elif not m["phone"].strip():
            no_phone += 1
        else:
            target.append(m)

    print(f"  架電対象: {len(target)}名")
    print(f"  除外: {excluded}名")
    print(f"  電話番号なし: {no_phone}名")

    print(f"\nExcel読み込み: {XLSX_PATH}")
    wb = openpyxl.load_workbook(XLSX_PATH)

    if TAB_NAME in wb.sheetnames:
        del wb[TAB_NAME]
        print(f"  既存の「{TAB_NAME}」タブを削除")

    ref_ws = wb["テレアポリスト_20260322~"]

    ws = wb.create_sheet(title=TAB_NAME)

    headers = []
    for col in range(1, ref_ws.max_column + 1):
        headers.append(ref_ws.cell(row=1, column=col).value)

    for col_idx, header_val in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=header_val)
        ref_cell = ref_ws.cell(row=1, column=col_idx)
        if ref_cell.font:
            cell.font = copy(ref_cell.font)
        if ref_cell.fill:
            cell.fill = copy(ref_cell.fill)
        if ref_cell.alignment:
            cell.alignment = copy(ref_cell.alignment)
        if ref_cell.border:
            cell.border = copy(ref_cell.border)

    for col_idx in range(1, ref_ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        if ref_ws.column_dimensions[col_letter].width:
            ws.column_dimensions[col_letter].width = ref_ws.column_dimensions[col_letter].width

    ws.freeze_panes = "A2"

    for i, m in enumerate(target, 1):
        row_idx = i + 1
        full_name = f"{m['last_name']} {m['first_name']}".strip()
        kana = f"{m['last_name_kana']} {m['first_name_kana']}".strip()

        ws.cell(row=row_idx, column=1, value=i)           # No.
        ws.cell(row=row_idx, column=2, value=m["last_name"])  # 姓
        ws.cell(row=row_idx, column=3, value=m["first_name"]) # 名
        ws.cell(row=row_idx, column=4, value=full_name)    # 姓名
        ws.cell(row=row_idx, column=5, value=kana)         # ふりがな
        ws.cell(row=row_idx, column=6, value=m["display_name"])  # LINE名
        ws.cell(row=row_idx, column=7, value=m["phone"])   # 電話番号
        ws.cell(row=row_idx, column=8, value=m["email"])   # メールアドレス
        ws.cell(row=row_idx, column=9, value=m["enrollment_date"])  # 入会日
        ws.cell(row=row_idx, column=10, value=m["payment"])  # 決済方法

    # プルダウンシートからデータバリデーション用の値を取得
    if "プルダウン" in wb.sheetnames:
        pd_ws = wb["プルダウン"]

        time_values = []
        caller_values = []
        for row in pd_ws.iter_rows(min_row=2, values_only=True):
            if row[0]:
                time_values.append(str(row[0]))
            if len(row) > 1 and row[1]:
                caller_values.append(str(row[1]))

        if time_values and len(target) > 0:
            time_formula = '"' + ",".join(time_values) + '"'
            for time_col in [12, 16, 20]:  # 架電時刻列
                if time_col <= len(headers):
                    dv = DataValidation(type="list", formula1=time_formula, allow_blank=True)
                    dv.showDropDown = False
                    ws.add_data_validation(dv)
                    for r in range(2, len(target) + 2):
                        dv.add(ws.cell(row=r, column=time_col))

        if caller_values and len(target) > 0:
            caller_formula = '"' + ",".join(caller_values) + '"'
            for caller_col in [13, 17, 21]:  # 架電者列
                if caller_col <= len(headers):
                    dv = DataValidation(type="list", formula1=caller_formula, allow_blank=True)
                    dv.showDropDown = False
                    ws.add_data_validation(dv)
                    for r in range(2, len(target) + 2):
                        dv.add(ws.cell(row=r, column=caller_col))

    # 結果列のドロップダウン
    result_values = '"接続済,不在,折返待ち,アポ獲得,NG,留守電"'
    for result_col in [14, 18, 22]:  # 結果列
        if result_col <= len(headers):
            dv = DataValidation(type="list", formula1=result_values, allow_blank=True)
            dv.showDropDown = False
            ws.add_data_validation(dv)
            for r in range(2, len(target) + 2):
                dv.add(ws.cell(row=r, column=result_col))

    print(f"\n保存中: {OUTPUT_PATH}")
    wb.save(OUTPUT_PATH)

    print(f"\n{'='*60}")
    print(f"完了!")
    print(f"  タブ「{TAB_NAME}」を追加: {len(target)}名")
    print(f"  除外: {excluded}名")
    print(f"  電話番号なし: {no_phone}名")
    print(f"{'='*60}")


if __name__ == "__main__":
    main()
