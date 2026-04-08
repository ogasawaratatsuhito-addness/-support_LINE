"""
既存の架電シート(xlsx)に、CSVから決済方法を追加して新しいExcelを出力する。
"""

import csv
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from copy import copy

XLSX_PATH = "/Users/tatsu828/Downloads/スキルプラス架電シート｜2026_3_20.xlsx"
CSV_PATH = "/Users/tatsu828/Downloads/アップセル者一覧_2026_03_21_最新_20260322121209.csv"
OUTPUT_PATH = "/Users/tatsu828/Downloads/スキルプラス架電シート｜2026_3_20_決済方法追加.xlsx"

PAYMENT_COLS = ["自社分割", "一括", "アップセル", "京都信販", "日本プラム", "CBS", "クレカ一括", "銀振一括"]


def load_payment_data():
    """CSVから表示名→決済方法のマッピングを作成"""
    by_display_name = {}
    by_phone = {}

    with open(CSV_PATH, "r", encoding="cp932", errors="replace") as f:
        reader = csv.reader(f)
        next(reader)  # system header
        human_header = next(reader)
        for row in reader:
            if len(row) < 19:
                continue
            display_name = row[1]
            payment_flags = row[2:10]  # 自社分割〜銀振一括
            phone = row[18] if len(row) > 18 else ""

            methods = []
            for i, flag in enumerate(payment_flags):
                if flag.strip() == "1":
                    methods.append(PAYMENT_COLS[i])

            payment_str = " / ".join(methods) if methods else ""

            data = {"methods": methods, "payment_str": payment_str, "flags": payment_flags}
            if display_name:
                by_display_name[display_name] = data
            if phone.strip():
                by_phone[phone.strip()] = data

    return by_display_name, by_phone


def main():
    print("決済方法データ読み込み中...")
    by_display_name, by_phone = load_payment_data()
    print(f"  CSV: 表示名{len(by_display_name)}件, 電話{len(by_phone)}件")

    print("既存Excelファイル読み込み中...")
    wb = openpyxl.load_workbook(XLSX_PATH)
    ws = wb["テレアポリスト_20260322~"]
    print(f"  行数: {ws.max_row}, 列数: {ws.max_column}")

    # 決済方法列を入会日(I列)の直後に挿入 → J列
    insert_col = 10  # J列（1始まり）
    ws.insert_cols(insert_col)

    # ヘッダー設定
    header_cell = ws.cell(row=1, column=insert_col, value="決済方法")

    # ヘッダーの書式をコピー（隣接列から）
    ref_cell = ws.cell(row=1, column=insert_col - 1)
    header_cell.font = copy(ref_cell.font) if ref_cell.font else Font(bold=True, color="FFFFFF")
    header_cell.fill = copy(ref_cell.fill) if ref_cell.fill else PatternFill(start_color="3366BB", fill_type="solid")
    header_cell.alignment = copy(ref_cell.alignment) if ref_cell.alignment else Alignment(horizontal="center")
    if ref_cell.border:
        header_cell.border = copy(ref_cell.border)

    # LINE名列=F(6), 電話番号列=G(7)
    line_name_col = 6
    phone_col = 7

    matched = 0
    unmatched = 0

    for row_idx in range(2, ws.max_row + 1):
        line_name = ws.cell(row=row_idx, column=line_name_col).value
        phone = ws.cell(row=row_idx, column=phone_col).value

        payment_data = None

        if line_name and str(line_name).strip() in by_display_name:
            payment_data = by_display_name[str(line_name).strip()]
        elif phone and str(phone).strip() in by_phone:
            payment_data = by_phone[str(phone).strip()]

        if payment_data:
            ws.cell(row=row_idx, column=insert_col, value=payment_data["payment_str"])
            matched += 1
        else:
            ws.cell(row=row_idx, column=insert_col, value="")
            unmatched += 1

    # 列幅調整
    ws.column_dimensions[get_column_letter(insert_col)].width = 18

    print(f"\n突合結果:")
    print(f"  マッチ: {matched}名")
    print(f"  未マッチ: {unmatched}名")

    print(f"\n保存中: {OUTPUT_PATH}")
    wb.save(OUTPUT_PATH)
    print("完了!")


if __name__ == "__main__":
    main()
