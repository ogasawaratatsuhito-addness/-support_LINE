import csv
import re
import json

TSV_PATH = "/Users/tatsu828/Desktop/アドネス業務用/アドネス実務用フォルダ/サポートLINE自動返信用/line_history_STD.tsv"
CSV_PATH = "/Users/tatsu828/Desktop/スクショ/アップセル者一覧_2026_03_20_20260320183744.csv"

SERVICE_COMPLAINT_KEYWORDS = [
    "不満", "おかしい", "ふざけ", "騙", "許せ", "納得できない",
    "不信感", "信用できない", "ありえない", "最悪", "詐欺",
    "消費者", "弁護士", "裁判", "訴え", "損害", "被害", "苦情",
]

CANCEL_KEYWORDS = ["解約", "退会", "返金"]

FALSE_POSITIVE_CONTEXTS = [
    "クラウドワークス",
    "案件",
    "この案件は詐欺",
    "詐欺案件",
    "詐欺にあって",
    "詐欺まがいの出来事",
]


def parse_tsv_records(filepath):
    records = []
    current_record = None
    in_quoted_field = False
    buffer_lines = []

    with open(filepath, "r", encoding="utf-8") as f:
        header = f.readline()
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

                    stripped = conversation.strip()
                    if stripped.startswith('"') and not stripped.endswith('"'):
                        in_quoted_field = True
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


def extract_customer_messages(conv_text):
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


def is_false_positive(msg):
    """Check if the complaint keyword is used in a non-complaint context."""
    for ctx in FALSE_POSITIVE_CONTEXTS:
        if ctx in msg:
            return True
    return False


def is_about_external_issue(msg):
    """Check if the message is about an external issue, not about the service."""
    external_indicators = [
        "クラウドワークス", "BUYMA", "別のサービス", "海外サービス",
        "不当解雇", "業務委託契約", "体制変更を理由に",
        "事務所のマネージャー", "消費者生活センターに連絡しますと言ったら即座に",
    ]
    for indicator in external_indicators:
        if indicator in msg:
            return True
    return False


def analyze_record(record):
    """Analyze a single record and return exclusion info if applicable."""
    conv = record.get("conversation", "")
    customer_messages = extract_customer_messages(conv)

    service_complaint_msgs = []
    cancel_msgs = []
    has_severe_complaint = False

    for msg in customer_messages:
        if is_false_positive(msg) or is_about_external_issue(msg):
            continue

        msg_service_keywords = []
        msg_cancel_keywords = []

        for kw in SERVICE_COMPLAINT_KEYWORDS:
            if kw in msg:
                msg_service_keywords.append(kw)

        for kw in CANCEL_KEYWORDS:
            if kw in msg:
                msg_cancel_keywords.append(kw)

        if msg_service_keywords:
            service_complaint_msgs.append({
                "keywords": msg_service_keywords,
                "text": msg[:300],
            })
            for kw in ["詐欺", "消費者", "弁護士", "裁判", "訴え", "損害", "被害"]:
                if kw in msg:
                    has_severe_complaint = True

        if msg_cancel_keywords:
            cancel_msgs.append({
                "keywords": msg_cancel_keywords,
                "text": msg[:300],
            })

    if not service_complaint_msgs and not cancel_msgs:
        return None

    # --- Classification ---
    if has_severe_complaint:
        return {
            "name": record["name"],
            "risk": "HIGH",
            "reason": "サービスへの強い不満・法的措置の言及",
            "keywords": list({kw for m in service_complaint_msgs for kw in m["keywords"]}),
            "sample": [m["text"] for m in service_complaint_msgs[:3]],
        }

    all_service_kws = {kw for m in service_complaint_msgs for kw in m["keywords"]}
    complaint_kws = all_service_kws - {"解約", "退会", "返金"}
    if complaint_kws:
        has_cancel_too = bool(cancel_msgs)
        if has_cancel_too or len(complaint_kws) >= 2:
            return {
                "name": record["name"],
                "risk": "MEDIUM_HIGH",
                "reason": "サービスへの不満 + 解約意向",
                "keywords": list(all_service_kws | {kw for m in cancel_msgs for kw in m["keywords"]}),
                "sample": [m["text"] for m in (service_complaint_msgs + cancel_msgs)[:3]],
            }
        else:
            return {
                "name": record["name"],
                "risk": "MEDIUM_HIGH",
                "reason": "サービスへの不満表明",
                "keywords": list(complaint_kws),
                "sample": [m["text"] for m in service_complaint_msgs[:2]],
            }

    if cancel_msgs:
        cancel_count = len(cancel_msgs)
        all_cancel_kws = {kw for m in cancel_msgs for kw in m["keywords"]}

        if "返金" in all_cancel_kws and ("解約" in all_cancel_kws or "退会" in all_cancel_kws):
            return {
                "name": record["name"],
                "risk": "MEDIUM_HIGH",
                "reason": "返金を伴う解約・退会の要求",
                "keywords": list(all_cancel_kws),
                "sample": [m["text"] for m in cancel_msgs[:2]],
            }

        if cancel_count >= 3:
            return {
                "name": record["name"],
                "risk": "MEDIUM_HIGH",
                "reason": "解約・退会の複数回言及",
                "keywords": list(all_cancel_kws),
                "sample": [m["text"] for m in cancel_msgs[:2]],
            }

        return {
            "name": record["name"],
            "risk": "LOW",
            "reason": "解約・退会の軽微な言及のみ",
            "keywords": list(all_cancel_kws),
            "sample": [m["text"] for m in cancel_msgs[:1]],
        }

    return None


def load_csv_display_names(filepath):
    names = {}
    with open(filepath, "r", encoding="cp932", errors="replace") as f:
        reader = csv.reader(f)
        next(reader)
        next(reader)
        for row in reader:
            if len(row) >= 11:
                display_name = row[1]
                names[display_name] = {
                    "id": row[0],
                    "display_name": display_name,
                    "real_name": f"{row[3]} {row[4]}".strip(),
                    "last_name": row[3],
                    "first_name": row[4],
                    "enrollment_date": row[7] if len(row) > 7 else "",
                    "phone": row[10] if len(row) > 10 else "",
                }
    return names


def main():
    print("TSVファイル解析中...")
    records = parse_tsv_records(TSV_PATH)
    print(f"TSVレコード数: {len(records)}")

    csv_names = load_csv_display_names(CSV_PATH)
    print(f"CSVレコード数: {len(csv_names)}")

    exclude_list = []
    low_risk_list = []

    for record in records:
        result = analyze_record(record)
        if result is None:
            continue

        matched = csv_names.get(record["name"])
        if not matched:
            continue

        result["csv_match"] = matched

        if result["risk"] in ("HIGH", "MEDIUM_HIGH"):
            exclude_list.append(result)
        else:
            low_risk_list.append(result)

    seen_names = set()
    unique_exclude = []
    for e in exclude_list:
        key = e["csv_match"]["display_name"]
        if key not in seen_names:
            seen_names.add(key)
            unique_exclude.append(e)

    unique_exclude.sort(key=lambda x: (0 if x["risk"] == "HIGH" else 1, x["name"]))

    print(f"\n{'='*70}")
    print(f"除外対象者一覧（HIGH + MEDIUM_HIGH / CSV一致のみ）: {len(unique_exclude)}名")
    print(f"{'='*70}")

    for i, e in enumerate(unique_exclude, 1):
        m = e["csv_match"]
        print(f"\n{i:3d}. [{e['risk']:11s}] {m['real_name']}（LINE: {e['name']}）")
        print(f"     理由: {e['reason']}")
        print(f"     キーワード: {', '.join(e['keywords'])}")
        if e["sample"]:
            sample = e["sample"][0][:150].replace("\n", " ")
            print(f"     発言例: {sample}...")

    total_csv = len(csv_names)
    remaining = total_csv - len(unique_exclude)
    print(f"\n{'='*70}")
    print(f"■ 最終サマリー")
    print(f"  CSV全体: {total_csv}名")
    print(f"  除外対象（HIGH）: {sum(1 for e in unique_exclude if e['risk']=='HIGH')}名")
    print(f"  除外対象（MEDIUM_HIGH）: {sum(1 for e in unique_exclude if e['risk']=='MEDIUM_HIGH')}名")
    print(f"  除外合計: {len(unique_exclude)}名")
    print(f"  架電対象（見込）: {remaining}名")
    print(f"{'='*70}")

    exclude_display_names = {e["csv_match"]["display_name"] for e in unique_exclude}
    with open("exclude_names.json", "w", encoding="utf-8") as f:
        json.dump({
            "exclude_display_names": list(exclude_display_names),
            "exclude_details": [
                {
                    "display_name": e["csv_match"]["display_name"],
                    "real_name": e["csv_match"]["real_name"],
                    "risk": e["risk"],
                    "reason": e["reason"],
                    "keywords": e["keywords"],
                }
                for e in unique_exclude
            ],
            "total_csv": total_csv,
            "total_exclude": len(unique_exclude),
            "total_remaining": remaining,
        }, f, ensure_ascii=False, indent=2)
    print(f"\n除外リストを exclude_names.json に保存しました。")

    print(f"\n参考: LOW（軽微な言及のみ）= {len(low_risk_list)}名 → 除外しない")


if __name__ == "__main__":
    main()
