"""
入会9〜12ヶ月の架電シートを単体Excelファイルとして作成。
既存xlsxからプルダウン設定も含めてコピーし、そのまま使える形に。
"""

import csv
import json
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from copy import copy
from pathlib import Path

REFERENCE_XLSX = "/Users/tatsu828/Downloads/スキルプラス架電シート｜2026_3_20_決済方法追加.xlsx"
CSV_PATH = "/Users/tatsu828/Downloads/アップセル者一覧_2026_03_27_最新_20260327185107.csv"
OUTPUT_PATH = "/Users/tatsu828/Downloads/スキルプラス架電シート｜入会9〜12ヶ月.xlsx"

EXCLUDE_JSON = Path(__file__).parent / "exclude_names.json"
PAYMENT_COLS = ["自社分割", "一括", "アップセル", "京都信販", "日本プラム", "CBS", "クレカ一括", "銀振一括"]
FALSE_POSITIVE_NAMES = ["池松", "田口 俊介", "設計Designer奥村", "Momo S.", "nobue", "さくら"]


def load_exclude_names():
    with open(EXCLUDE_JSON, "r", encoding="utf-8") as f:
        data = json.load(f)
    exclude = set(data["exclude_display_names"])
    for fp in FALSE_POSITIVE_NAMES:
        exclude.discard(fp)
    return exclude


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
            methods = [PAYMENT_COLS[i] for i, f in enumerate(payment_flags) if f.strip() == "1"]
            members.append({
                "display_name": row[1],
                "last_name": row[11],
                "first_name": row[12],
                "last_name_kana": row[13] if len(row) > 13 else "",
                "first_name_kana": row[14] if len(row) > 14 else "",
                "enrollment_date": row[15] if len(row) > 15 else "",
                "email": row[17] if len(row) > 17 else "",
                "phone": row[18] if len(row) > 18 else "",
                "payment": " / ".join(methods) if methods else "",
            })
    return members


def main():
    exclude_names = load_exclude_names()
    all_members = load_csv_members()

    target = [m for m in all_members if m["display_name"] not in exclude_names and m["phone"].strip()]
    print(f"全{len(all_members)}名 → 架電対象: {len(target)}名")

    ref_wb = openpyxl.load_workbook(REFERENCE_XLSX)
    ref_ws = ref_wb["テレアポリスト_20260322~"]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "入会9〜12ヶ月"

    # ヘッダーをコピー（書式込み）
    for col in range(1, ref_ws.max_column + 1):
        ref_cell = ref_ws.cell(row=1, column=col)
        cell = ws.cell(row=1, column=col, value=ref_cell.value)
        if ref_cell.font:
            cell.font = copy(ref_cell.font)
        if ref_cell.fill:
            cell.fill = copy(ref_cell.fill)
        if ref_cell.alignment:
            cell.alignment = copy(ref_cell.alignment)
        if ref_cell.border:
            cell.border = copy(ref_cell.border)

    # 列幅コピー
    for col in range(1, ref_ws.max_column + 1):
        letter = get_column_letter(col)
        if ref_ws.column_dimensions[letter].width:
            ws.column_dimensions[letter].width = ref_ws.column_dimensions[letter].width

    ws.freeze_panes = "A2"

    # データ書き込み
    for i, m in enumerate(target, 1):
        r = i + 1
        full_name = f"{m['last_name']} {m['first_name']}".strip()
        kana = f"{m['last_name_kana']} {m['first_name_kana']}".strip()
        ws.cell(row=r, column=1, value=i)
        ws.cell(row=r, column=2, value=m["last_name"])
        ws.cell(row=r, column=3, value=m["first_name"])
        ws.cell(row=r, column=4, value=full_name)
        ws.cell(row=r, column=5, value=kana)
        ws.cell(row=r, column=6, value=m["display_name"])
        ws.cell(row=r, column=7, value=m["phone"])
        ws.cell(row=r, column=8, value=m["email"])
        ws.cell(row=r, column=9, value=m["enrollment_date"])
        ws.cell(row=r, column=10, value=m["payment"])

    last_row = len(target) + 1

    # プルダウンシートをコピー
    if "プルダウン" in ref_wb.sheetnames:
        pd_ref = ref_wb["プルダウン"]
        pd_ws = wb.create_sheet(title="プルダウン")
        for row in pd_ref.iter_rows(min_row=1, max_row=pd_ref.max_row, max_col=pd_ref.max_column):
            for cell in row:
                new_cell = pd_ws.cell(row=cell.row, column=cell.column, value=cell.value)
                if cell.font:
                    new_cell.font = copy(cell.font)
                if cell.fill:
                    new_cell.fill = copy(cell.fill)

        time_values = [str(pd_ref.cell(row=r, column=1).value) for r in range(2, pd_ref.max_row + 1) if pd_ref.cell(row=r, column=1).value]
        caller_values = [str(pd_ref.cell(row=r, column=2).value) for r in range(2, pd_ref.max_row + 1) if pd_ref.cell(row=r, column=2).value]

        # 架電時刻プルダウン (列12,16,20)
        if time_values:
            formula = '"' + ",".join(time_values) + '"'
            for col in [12, 16, 20]:
                dv = DataValidation(type="list", formula1=formula, allow_blank=True)
                dv.showDropDown = False
                ws.add_data_validation(dv)
                for r in range(2, last_row + 1):
                    dv.add(ws.cell(row=r, column=col))

        # 架電者プルダウン (列13,17,21)
        if caller_values:
            formula = '"' + ",".join(caller_values) + '"'
            for col in [13, 17, 21]:
                dv = DataValidation(type="list", formula1=formula, allow_blank=True)
                dv.showDropDown = False
                ws.add_data_validation(dv)
                for r in range(2, last_row + 1):
                    dv.add(ws.cell(row=r, column=col))

    # 結果プルダウン (列14,18,22)
    result_formula = '"接続済,不在,折返待ち,アポ獲得,NG,留守電"'
    for col in [14, 18, 22]:
        dv = DataValidation(type="list", formula1=result_formula, allow_blank=True)
        dv.showDropDown = False
        ws.add_data_validation(dv)
        for r in range(2, last_row + 1):
            dv.add(ws.cell(row=r, column=col))

    wb.save(OUTPUT_PATH)
    print(f"保存完了: {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
