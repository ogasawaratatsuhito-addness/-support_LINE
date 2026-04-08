import csv
import re
from collections import defaultdict

TSV_PATH = "/Users/tatsu828/Desktop/アドネス業務用/アドネス実務用フォルダ/サポートLINE自動返信用/line_history_STD.tsv"
CSV_PATH = "/Users/tatsu828/Desktop/スクショ/アップセル者一覧_2026_03_20_20260320183744.csv"

COMPLAINT_KEYWORDS = [
    "クレーム", "不満", "怒り", "返金", "解約", "退会",
    "詐欺", "騙", "納得できない", "おかしい", "ふざけ",
    "許せ", "訴え", "消費者", "弁護士", "裁判",
    "苦情", "不信感", "信用できない", "ありえない",
    "最悪", "二度と", "損害", "被害",
]

CUSTOMER_COMPLAINT_KEYWORDS = [
    "返金", "解約", "退会", "詐欺", "騙", "消費者", "弁護士",
    "裁判", "苦情", "訴え", "不信感", "信用できない", "ありえない",
    "最悪", "損害", "被害", "ふざけ", "許せ", "納得できない",
    "おかしい", "不満",
]

SEVERE_KEYWORDS = ["詐欺", "消費者", "弁護士", "裁判", "訴え", "損害", "被害"]

def parse_tsv_records(filepath):
    """Parse the TSV file record by record, handling multi-line quoted fields."""
    records = []
    current_record = None
    in_quoted_field = False
    buffer_lines = []

    with open(filepath, "r", encoding="utf-8") as f:
        header = f.readline()  # skip header
        for line in f:
            if not in_quoted_field:
                parts = line.split("\t", 4)
                if len(parts) >= 4:
                    name = parts[0].strip('"')
                    plan = parts[1].strip('"') if len(parts) > 1 else ""
                    last_date = parts[2].strip('"') if len(parts) > 2 else ""
                    msg_count = parts[3].strip('"') if len(parts) > 3 else ""
                    conversation = parts[4] if len(parts) > 4 else ""

                    if current_record and buffer_lines:
                        current_record["conversation"] = "\n".join(buffer_lines)
                        records.append(current_record)

                    current_record = {
                        "name": name,
                        "plan": plan,
                        "last_date": last_date,
                        "msg_count": msg_count,
                    }
                    buffer_lines = [conversation]

                    quote_count = conversation.count('"')
                    stripped = conversation.strip()
                    if stripped.startswith('"') and not stripped.endswith('"'):
                        in_quoted_field = True
                    elif stripped.startswith('"') and stripped.endswith('"') and quote_count % 2 == 0:
                        in_quoted_field = False
                else:
                    if current_record:
                        buffer_lines.append(line.rstrip("\n"))
            else:
                buffer_lines.append(line.rstrip("\n"))
                if line.rstrip("\n").endswith('"'):
                    in_quoted_field = False

    if current_record and buffer_lines:
        current_record["conversation"] = "\n".join(buffer_lines)
        records.append(current_record)

    return records


def analyze_complaints(records):
    """Analyze each record for complaint-related content from the customer side."""
    flagged = []

    for record in records:
        conv = record.get("conversation", "")
        customer_messages = extract_customer_messages(conv)

        found_keywords = set()
        severity = "normal"

        for msg in customer_messages:
            for kw in CUSTOMER_COMPLAINT_KEYWORDS:
                if kw in msg:
                    found_keywords.add(kw)
            for kw in SEVERE_KEYWORDS:
                if kw in msg:
                    severity = "severe"

        if found_keywords:
            if severity != "severe" and found_keywords <= {"不満"}:
                risk_level = "low"
            elif severity == "severe":
                risk_level = "high"
            elif any(kw in found_keywords for kw in ["解約", "退会", "返金"]):
                risk_level = "medium"
            else:
                risk_level = "medium"

            sample_msgs = []
            for msg in customer_messages:
                if any(kw in msg for kw in found_keywords):
                    truncated = msg[:200] + "..." if len(msg) > 200 else msg
                    sample_msgs.append(truncated)
                    if len(sample_msgs) >= 3:
                        break

            flagged.append({
                "name": record["name"],
                "plan": record["plan"],
                "last_date": record["last_date"],
                "msg_count": record["msg_count"],
                "keywords": list(found_keywords),
                "risk_level": risk_level,
                "sample_messages": sample_msgs,
            })

    return flagged


def extract_customer_messages(conv_text):
    """Extract only customer messages from conversation text."""
    messages = []
    lines = conv_text.split("\n")
    current_msg = []
    is_customer = False

    for line in lines:
        if line.startswith("お客様:") or line.startswith("お客様: "):
            if is_customer and current_msg:
                messages.append("\n".join(current_msg))
            is_customer = True
            msg_text = line.replace("お客様: ", "").replace("お客様:", "")
            current_msg = [msg_text]
        elif line.startswith("サポート:") or line.startswith("サポート: "):
            if is_customer and current_msg:
                messages.append("\n".join(current_msg))
            is_customer = False
            current_msg = []
        elif line.startswith("【") and "】" in line:
            if is_customer and current_msg:
                messages.append("\n".join(current_msg))
            is_customer = False
            current_msg = []
        else:
            if is_customer:
                current_msg.append(line)

    if is_customer and current_msg:
        messages.append("\n".join(current_msg))

    return messages


def load_csv_display_names(filepath):
    """Load display names from the CSV file."""
    names = {}
    with open(filepath, "r", encoding="cp932", errors="replace") as f:
        reader = csv.reader(f)
        next(reader)  # skip system header row
        next(reader)  # skip human-readable header row
        for row in reader:
            if len(row) >= 5:
                display_name = row[1]
                real_name = f"{row[3]} {row[4]}".strip()
                names[display_name] = {
                    "id": row[0],
                    "display_name": display_name,
                    "real_name": real_name,
                    "last_name": row[3],
                    "first_name": row[4],
                }
    return names


def main():
    print("=" * 60)
    print("TSVファイル解析中...")
    print("=" * 60)

    records = parse_tsv_records(TSV_PATH)
    print(f"TSVレコード数: {len(records)}")

    print("\n解析中...")
    flagged = analyze_complaints(records)

    csv_names = load_csv_display_names(CSV_PATH)
    print(f"CSVレコード数: {len(csv_names)}")

    tsv_names = {r["name"] for r in records}

    high_risk = [f for f in flagged if f["risk_level"] == "high"]
    medium_risk = [f for f in flagged if f["risk_level"] == "medium"]
    low_risk = [f for f in flagged if f["risk_level"] == "low"]

    print(f"\n{'='*60}")
    print(f"フラグ付きレコード合計: {len(flagged)}")
    print(f"  高リスク (詐欺/消費者/弁護士等): {len(high_risk)}")
    print(f"  中リスク (解約/退会/返金): {len(medium_risk)}")
    print(f"  低リスク (不満のみ): {len(low_risk)}")
    print(f"{'='*60}")

    exclude_recommend = []

    print(f"\n{'='*60}")
    print("■ 高リスク（除外推奨）")
    print(f"{'='*60}")
    for f in high_risk:
        matched = csv_names.get(f["name"])
        csv_status = f"→ CSV一致: {matched['real_name']}" if matched else "→ CSV未一致"
        print(f"\n  LINE表示名: {f['name']}")
        print(f"  {csv_status}")
        print(f"  検出キーワード: {', '.join(f['keywords'])}")
        for msg in f["sample_messages"]:
            print(f"    💬 {msg}")
        if matched:
            exclude_recommend.append({**f, "csv_match": matched})

    print(f"\n{'='*60}")
    print("■ 中リスク（解約・退会・返金関連）")
    print(f"{'='*60}")
    for f in medium_risk:
        matched = csv_names.get(f["name"])
        csv_status = f"→ CSV一致: {matched['real_name']}" if matched else "→ CSV未一致"
        print(f"\n  LINE表示名: {f['name']}")
        print(f"  {csv_status}")
        print(f"  検出キーワード: {', '.join(f['keywords'])}")
        for msg in f["sample_messages"][:2]:
            print(f"    💬 {msg}")
        if matched:
            exclude_recommend.append({**f, "csv_match": matched})

    print(f"\n{'='*60}")
    print("■ 低リスク（不満のみ - 参考）")
    print(f"{'='*60}")
    for f in low_risk:
        matched = csv_names.get(f["name"])
        csv_status = f"→ CSV一致: {matched['real_name']}" if matched else "→ CSV未一致"
        print(f"\n  LINE表示名: {f['name']}")
        print(f"  {csv_status}")
        print(f"  検出キーワード: {', '.join(f['keywords'])}")

    print(f"\n{'='*60}")
    print(f"■ 除外推奨者（CSV一致 高+中リスク）: {len(exclude_recommend)}名")
    print(f"{'='*60}")
    for e in exclude_recommend:
        print(f"  {e['csv_match']['real_name']} (LINE: {e['name']}) - リスク: {e['risk_level']} - キーワード: {', '.join(e['keywords'])}")

    total_csv = len(csv_names)
    remaining = total_csv - len(exclude_recommend)
    print(f"\n{'='*60}")
    print(f"■ サマリー")
    print(f"  CSV全体: {total_csv}名")
    print(f"  除外推奨: {len(exclude_recommend)}名")
    print(f"  架電対象(見込): {remaining}名")
    print(f"{'='*60}")


if __name__ == "__main__":
    main()
