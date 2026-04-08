"""
LINE公式アカウントのCSVチャット履歴を会話履歴SSにインポートする。

Usage:
    python scripts/import_line_history.py              # ドライラン（書き込みしない）
    python scripts/import_line_history.py --write       # 本番書き込み
    python scripts/import_line_history.py --write --clear  # クリアしてから書き込み

事前準備:
    Driveフォルダをサービスアカウントのメールアドレスに共有すること:
    skill-plus@skill-plus-489309.iam.gserviceaccount.com
"""

from __future__ import annotations

import csv
import io
import re
import sys
import time
from collections import defaultdict
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import gspread
from google.oauth2.service_account import Credentials

from config.settings import (
    GOOGLE_CREDENTIALS_PATH,
    HISTORY_SPREADSHEET_ID,
    LINE_CSV_FOLDER_ID,
    PLAN_SHEET_MAP,
    SPREADSHEET_ID,
    HISTORY_SHEET_NAMES,
)
from utils.logger import get_logger

log = get_logger(__name__)

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

STAFF_NAMES = ["小笠原", "つちや", "土屋", "おがさわら"]

BROADCAST_PATTERNS = [
    r"^日報の提出はこちら",
    r"^イベントの確認はこちらから",
    r"^【あと\d+時間】",
    r"開始まで$",
    r"開始時刻です！$",
    r"^今日も一日",
    r"^おはようございます[！!]",
    r"^明日.*のご案内",
    r"^本日.*のご案内",
    r"セミナー.*アーカイブ",
    r"^＼.*／$",
    r"受講生の皆",
    r"皆さん[、,へ]",
    r"LINE登録者限定",
    r"期間限定",
    r"アンケート.*回答",
    r"━{3,}",
    r"■{2,}",
    r"▼.*▼",
    r"^【[^】]{2,30}】\n",
]

ACTION_PATTERNS = [
    r"^【.*?】$",
    r"^【次へ進む】",
    r"^【.*?を確認した】",
    r"^【.*?予約】",
    r"予約が完了しました",
    r"日報提出完了",
    r"成果を報告する",
    r"ゴール設定コース$",
    r"^ゴール設定1on1予約$",
    r"^次回1on1面談予約リンク$",
]

SYSTEM_PATTERNS = [
    r"^写真を送信しました",
    r"^動画を送信しました",
    r"^スタンプを送信しました",
    r"^ファイルを送信しました",
    r"^位置情報を送信しました",
    r"^通話を開始しました",
    r"^通話が終了しました",
]

PLAN_KEYWORDS = {
    "PRM": ["PRM", "プライム", "PRIME", "プレミアム", "PREMIUM"],
    "STD": ["STD", "スタンダード", "STANDARD"],
    "ELT": ["ELT", "エリート", "ELITE"],
    "SPS": ["SPS", "スペシャル", "SPECIAL"],
}

CONV_LOG_MAX_LINES = 200


_creds = None

def get_creds() -> Credentials:
    global _creds
    if _creds is None:
        _creds = Credentials.from_service_account_file(
            str(GOOGLE_CREDENTIALS_PATH), scopes=SCOPES
        )
    return _creds


def get_client() -> gspread.Client:
    return gspread.authorize(get_creds())


def detect_plan(folder_name: str) -> str | None:
    upper = folder_name.upper()
    for plan, keywords in PLAN_KEYWORDS.items():
        for kw in keywords:
            if kw in folder_name or kw in upper:
                return plan
    return None


def normalize_line_name(name: str) -> str:
    s = name.strip()
    s = re.sub(r"[\u3000\s]+", "", s)
    s = s.translate(str.maketrans(
        "ＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺａｂｃｄｅｆｇｈｉｊｋｌｍｎｏｐｑｒｓｔｕｖｗｘｙｚ０１２３４５６７８９",
        "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789",
    ))
    return s.lower()


def api_retry(func, *args, max_retries=3, **kwargs):
    """Google API呼び出しのリトライラッパー"""
    for attempt in range(max_retries):
        try:
            return func(*args, **kwargs)
        except gspread.exceptions.APIError as e:
            if "429" in str(e) or "Quota" in str(e):
                wait = 30 * (attempt + 1)
                log.warning("レート制限（%d/%d）: %d秒待機...", attempt + 1, max_retries, wait)
                time.sleep(wait)
            else:
                raise
    return func(*args, **kwargs)


def build_customer_lookup(client: gspread.Client) -> dict[str, list[dict]]:
    """顧客DBからLINE表示名 → [{name, userId, plan}, ...] のマップを構築"""
    ss = api_retry(client.open_by_key, SPREADSHEET_ID)
    lookup: dict[str, list[dict]] = {}

    for plan, sheet_name in PLAN_SHEET_MAP.items():
        try:
            ws = api_retry(ss.worksheet, sheet_name)
        except gspread.exceptions.WorksheetNotFound:
            continue

        time.sleep(2)
        data = api_retry(ws.get_all_values)
        for row in data[1:]:
            if len(row) < 5:
                continue
            user_id = row[0].strip()
            name = row[3].strip()
            line_name = row[4].strip()
            if not line_name:
                continue
            entry = {"name": name, "userId": user_id, "plan": plan}
            lookup.setdefault(line_name, []).append(entry)
        time.sleep(1)

    log.info("顧客DBルックアップ構築完了: %d件のLINE表示名", len(lookup))
    return lookup


def match_customer(
    lookup: dict[str, list[dict]], line_display_name: str, plan: str
) -> dict | None:
    matches = lookup.get(line_display_name)
    if matches:
        for m in matches:
            if m["plan"] == plan:
                return m
        return matches[0]

    normalized_target = normalize_line_name(line_display_name)
    if len(normalized_target) < 2:
        return None

    best = None
    best_score = 999
    for key, entries in lookup.items():
        nk = normalize_line_name(key)
        if not nk:
            continue
        if nk == normalized_target:
            for e in entries:
                if e["plan"] == plan:
                    return e
            return entries[0]
        if len(nk) >= 3 and len(normalized_target) >= 3:
            if nk in normalized_target or normalized_target in nk:
                diff = abs(len(nk) - len(normalized_target))
                if diff <= 5 and diff < best_score:
                    best_score = diff
                    for e in entries:
                        if e["plan"] == plan:
                            best = e
                            break
                    if not best:
                        best = entries[0]
    return best


def matches_any(text: str, patterns: list[str]) -> bool:
    return any(re.search(p, text) for p in patterns)


def has_staff_signature(text: str) -> bool:
    tail = "\n".join(text.split("\n")[-4:])
    return any(name in tail for name in STAFF_NAMES)


def parse_csv_datetime(date_str: str, time_str: str) -> datetime | None:
    for fmt in ["%Y/%m/%d", "%Y-%m-%d"]:
        try:
            d = datetime.strptime(date_str.strip(), fmt)
            if time_str:
                parts = time_str.strip().split(":")
                d = d.replace(hour=int(parts[0]), minute=int(parts[1]))
            return d
        except (ValueError, IndexError):
            continue
    m = re.match(r"(\d{4})年(\d{1,2})月(\d{1,2})日", date_str.strip())
    if m:
        d = datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        if time_str:
            parts = time_str.strip().split(":")
            try:
                d = d.replace(hour=int(parts[0]), minute=int(parts[1]))
            except (ValueError, IndexError):
                pass
        return d
    return None


def classify_account_message(
    content: str, ms_since_user: float | None
) -> str:
    """
    Account メッセージを分類する。

    方針: サポート回答の取りこぼしは致命的 → 迷ったらサポート寄り

    1. 配信パターン一致 → 配信
    2. スタッフ署名あり → サポート
    3. 10秒以内の即レス → 配信（Lステップ自動応答）
    4. User未発言 → 配信
    5. User発言後（時間不問）→ サポート
    """
    if matches_any(content, BROADCAST_PATTERNS):
        return "配信"

    if has_staff_signature(content):
        return "サポート"

    if ms_since_user is not None and ms_since_user < 10_000:
        return "配信"

    if ms_since_user is None:
        return "配信"

    return "サポート"


def process_csv_content(content: str) -> tuple[str | None, list[dict]]:
    """CSVテキストからLINE表示名とメッセージリストを抽出する"""
    if content.startswith("\ufeff"):
        content = content[1:]

    lines = content.split("\n")
    header_idx = -1
    for i, line in enumerate(lines[:20]):
        if "送信者タイプ" in line:
            header_idx = i
            break
    if header_idx == -1:
        return None, []

    csv_text = "\n".join(lines[header_idx:])
    reader = csv.reader(io.StringIO(csv_text))
    next(reader, None)

    messages = []
    line_display_name = None

    for row in reader:
        if len(row) < 5:
            continue
        sender_type = row[0].strip()
        sender_name = row[1].strip()
        date_str = row[2].strip()
        time_str = row[3].strip()
        msg_content = row[4].strip()

        if not sender_type or not date_str:
            continue

        if sender_type == "User" and not line_display_name:
            line_display_name = sender_name

        messages.append({
            "type": sender_type,
            "name": sender_name,
            "date": date_str,
            "time": time_str,
            "content": msg_content,
        })

    return line_display_name, messages


def build_conversation_log(messages: list[dict]) -> tuple[list[str], dict[str, dict], int, str]:
    """メッセージリストから会話ログ行、行動集計、メッセージ数、最終日を返す"""
    conv_lines: list[str] = []
    action_counts: dict[str, dict] = {}
    msg_count = 0
    last_contact = ""
    last_user_time: datetime | None = None
    prev_content = None

    for msg in messages:
        text = msg["content"]
        if not text:
            continue

        ts = parse_csv_datetime(msg["date"], msg["time"])

        if msg["type"] == "User":
            last_user_time = ts

        # 分類
        if msg["type"] == "User":
            if matches_any(text, ACTION_PATTERNS):
                action_name = re.sub(r"^【|】$", "", text)
                if action_name in action_counts:
                    action_counts[action_name]["count"] += 1
                else:
                    date_str = msg["date"]
                    m = re.match(r"(\d{4})[/-](\d{1,2})[/-](\d{1,2})", date_str)
                    d = f"{m.group(1)}/{m.group(2).zfill(2)}/{m.group(3).zfill(2)}" if m else ""
                    action_counts[action_name] = {"count": 1, "date": d}
                continue
            if matches_any(text, SYSTEM_PATTERNS):
                continue
            label = "客"
            msg_count += 1
        elif msg["type"] == "Account":
            if matches_any(text, SYSTEM_PATTERNS):
                continue
            ms_since = None
            if last_user_time and ts:
                ms_since = (ts - last_user_time).total_seconds() * 1000
            role = classify_account_message(text, ms_since)
            if role == "配信":
                label = "配信"
            else:
                label = "SP"
        else:
            continue

        if text == prev_content:
            continue

        m = re.match(r"(\d{4})[/-](\d{1,2})[/-](\d{1,2})", msg["date"])
        full_date = f"{m.group(1)}/{m.group(2).zfill(2)}/{m.group(3).zfill(2)}" if m else ""
        time_short = msg["time"][:5] if len(msg["time"]) >= 5 else msg["time"]
        log_time = f"{full_date} {time_short}"
        if full_date:
            last_contact = full_date

        if len(text) > 500:
            text = text[:500] + "…"
        flat = text.replace("\n", " ")

        conv_lines.append(f"[{log_time}] {label}: {flat}")
        prev_content = msg["content"]

    return conv_lines, action_counts, msg_count, last_contact


def collect_csv_files(client: gspread.Client, folder_id: str) -> list[dict]:
    """DriveフォルダからCSVファイルを再帰的に収集"""
    files = []
    _collect_recursive(client, folder_id, None, files)
    log.info("CSVファイル収集完了: %d件", len(files))
    return files


def _collect_recursive(
    client: gspread.Client, folder_id: str, inherited_plan: str | None, result: list
):
    from googleapiclient.discovery import build as build_service
    drive = build_service("drive", "v3", credentials=get_creds())

    folder_meta = drive.files().get(fileId=folder_id, fields="name").execute()
    folder_name = folder_meta.get("name", "")
    detected = detect_plan(folder_name)
    current_plan = detected or inherited_plan

    items = drive.files().list(
        q=f"'{folder_id}' in parents and trashed=false",
        fields="files(id, name, mimeType)",
        pageSize=1000,
    ).execute().get("files", [])

    for item in items:
        if item["mimeType"] == "application/vnd.google-apps.folder":
            _collect_recursive(client, item["id"], current_plan, result)
        elif item["name"].lower().endswith(".csv") or item["mimeType"] == "text/csv":
            result.append({
                "id": item["id"],
                "name": item["name"],
                "plan": current_plan or "STD",
            })


def download_csv(client: gspread.Client, file_id: str) -> str:
    """DriveからCSVファイルの内容をダウンロード"""
    from googleapiclient.discovery import build as build_service
    drive = build_service("drive", "v3", credentials=get_creds())
    content = drive.files().get_media(fileId=file_id).execute()
    return content.decode("utf-8", errors="replace")


def main():
    write_mode = "--write" in sys.argv
    clear_mode = "--clear" in sys.argv

    if not write_mode:
        log.info("=== ドライランモード（--write で本番書き込み）===")

    client = get_client()

    # 顧客DBルックアップ構築
    lookup = build_customer_lookup(client)

    # DriveからCSV一覧取得
    csv_files = collect_csv_files(client, LINE_CSV_FOLDER_ID)

    if not csv_files:
        log.warning("CSVファイルが見つかりません。フォルダをサービスアカウントに共有してください。")
        log.info("共有先: skill-plus@skill-plus-489309.iam.gserviceaccount.com")
        return

    # 顧客ごとの会話ログを集約
    customer_data: dict[str, dict] = {}
    stats = {"processed": 0, "matched": 0, "unmatched": 0, "skipped": 0}

    for i, f in enumerate(csv_files):
        log.info("[%d/%d] %s (%s)", i + 1, len(csv_files), f["name"], f["plan"])

        try:
            content = download_csv(client, f["id"])
        except Exception as e:
            log.error("  ダウンロードエラー: %s", e)
            stats["skipped"] += 1
            continue

        line_name, messages = process_csv_content(content)
        if not line_name:
            fname = f["name"].replace(".csv", "")
            parts = fname.split("_")
            if len(parts) >= 4:
                line_name = "_".join(parts[3:])

        if not line_name or not messages:
            log.info("  スキップ: LINE表示名なし or メッセージなし")
            stats["skipped"] += 1
            continue

        # 顧客DB照合
        db_match = match_customer(lookup, line_name, f["plan"])
        customer_name = db_match["name"] if db_match else line_name
        user_id = db_match["userId"] if db_match else ""
        plan = db_match["plan"] if db_match else f["plan"]

        if db_match:
            stats["matched"] += 1
            log.info("  ✓ マッチ: %s → %s [%s]", line_name, customer_name, plan)
        else:
            stats["unmatched"] += 1
            log.info("  ✗ 未マッチ: %s → そのまま使用 [%s]", line_name, plan)

        # 会話ログ構築
        conv_lines, action_counts, msg_count, last_contact = build_conversation_log(messages)

        if not conv_lines and not action_counts:
            log.info("  スキップ: 会話ログも行動ログも0件")
            stats["skipped"] += 1
            continue

        # 行動ログ整形
        action_parts = []
        for name, info in action_counts.items():
            if info["count"] > 1:
                action_parts.append(f"{name}x{info['count']}")
            else:
                action_parts.append(f"{name}({info['date']})")
        action_log = ", ".join(action_parts)

        # 顧客別に集約
        key = f"{plan}::{customer_name}"
        if key not in customer_data:
            customer_data[key] = {
                "name": customer_name,
                "userId": user_id,
                "plan": plan,
                "lastContact": last_contact,
                "msgCount": 0,
                "convLines": [],
                "actionLog": "",
            }

        cd = customer_data[key]
        cd["convLines"].extend(conv_lines)
        cd["msgCount"] += msg_count
        if last_contact > cd["lastContact"]:
            cd["lastContact"] = last_contact
        if action_log:
            cd["actionLog"] = f"{cd['actionLog']}, {action_log}" if cd["actionLog"] else action_log
        if user_id and not cd["userId"]:
            cd["userId"] = user_id

        stats["processed"] += 1

    # サマリー表示
    log.info("")
    log.info("=" * 60)
    log.info("処理結果:")
    log.info("  ファイル数: %d", len(csv_files))
    log.info("  処理: %d / マッチ: %d / 未マッチ: %d / スキップ: %d",
             stats["processed"], stats["matched"], stats["unmatched"], stats["skipped"])
    log.info("  顧客数: %d", len(customer_data))

    # プラン別サマリー
    plan_counts = defaultdict(int)
    for cd in customer_data.values():
        plan_counts[cd["plan"]] += 1
    for plan, count in sorted(plan_counts.items()):
        log.info("    %s: %d人", plan, count)

    # 会話ログの行数制限 + セル文字数制限（Google Sheets上限: 50,000文字）
    MAX_CELL_CHARS = 45000
    for cd in customer_data.values():
        if len(cd["convLines"]) > CONV_LOG_MAX_LINES:
            cd["convLines"] = cd["convLines"][-CONV_LOG_MAX_LINES:]
        # 文字数が超える場合は古い行から削る
        while cd["convLines"]:
            total = sum(len(l) + 1 for l in cd["convLines"])
            if total <= MAX_CELL_CHARS:
                break
            cd["convLines"].pop(0)

    # 分類統計（サンプル表示）
    sp_count = sum(1 for cd in customer_data.values() for l in cd["convLines"] if "] SP: " in l)
    broadcast_count = sum(1 for cd in customer_data.values() for l in cd["convLines"] if "] 配信: " in l)
    customer_count = sum(1 for cd in customer_data.values() for l in cd["convLines"] if "] 客: " in l)
    log.info("")
    log.info("分類統計:")
    log.info("  客: %d行 / SP: %d行 / 配信: %d行", customer_count, sp_count, broadcast_count)

    if not write_mode:
        log.info("")
        log.info("ドライランのため書き込みはスキップします。")
        log.info("本番書き込みは: python scripts/import_line_history.py --write")
        log.info("クリアしてから書き込み: python scripts/import_line_history.py --write --clear")
        return

    # 会話履歴SSに書き込み
    history_ss = client.open_by_key(HISTORY_SPREADSHEET_ID)

    if clear_mode:
        log.info("会話履歴SSをクリア中...")
        for plan, sheet_name in HISTORY_SHEET_NAMES.items():
            try:
                ws = history_ss.worksheet(sheet_name)
                api_retry(ws.clear)
                api_retry(ws.update, "A1:G1", [["顧客名", "userId", "プラン", "最終連絡日", "問い合わせ回数", "会話ログ", "行動ログ"]])
                log.info("  %s クリア完了", sheet_name)
                time.sleep(2)
            except Exception as e:
                log.warning("  %s クリア失敗: %s", sheet_name, e)

    for plan, sheet_name in HISTORY_SHEET_NAMES.items():
        plan_customers = [
            cd for cd in customer_data.values() if cd["plan"] == plan
        ]
        if not plan_customers:
            continue

        try:
            ws = history_ss.worksheet(sheet_name)
        except gspread.exceptions.WorksheetNotFound:
            ws = history_ss.add_worksheet(title=sheet_name, rows=1000, cols=7)
            ws.update("A1:G1", [["顧客名", "userId", "プラン", "最終連絡日", "問い合わせ回数", "会話ログ", "行動ログ"]])
            log.info("  シート作成: %s", sheet_name)

        rows = []
        for cd in sorted(plan_customers, key=lambda x: x["name"]):
            conv_log = "\n".join(cd["convLines"])
            rows.append([
                cd["name"],
                cd["userId"],
                cd["plan"],
                cd["lastContact"],
                cd["msgCount"],
                conv_log,
                cd["actionLog"],
            ])

        if rows:
            existing = api_retry(ws.get_all_values)
            start_row = len(existing) + 1 if len(existing) > 1 else 2

            if clear_mode:
                start_row = 2

            # シートの行数を確保
            needed = start_row + len(rows)
            if ws.row_count < needed:
                try:
                    api_retry(ws.resize, rows=needed + 100, cols=7)
                    log.info("  %s: シートを%d行に拡張", sheet_name, needed + 100)
                    time.sleep(2)
                except Exception as e:
                    log.warning("  リサイズ失敗: %s", e)

            # バッチに分割して書き込み（大量データの場合にタイムアウト防止）
            BATCH_SIZE = 100
            written = 0
            for batch_start in range(0, len(rows), BATCH_SIZE):
                batch = rows[batch_start:batch_start + BATCH_SIZE]
                row_offset = start_row + batch_start
                end_col = gspread.utils.rowcol_to_a1(row_offset + len(batch) - 1, 7)
                try:
                    api_retry(
                        ws.update,
                        f"A{row_offset}:{end_col}",
                        batch,
                        value_input_option="USER_ENTERED",
                    )
                    written += len(batch)
                except Exception as e:
                    log.error("  書き込みエラー（%d行目〜）: %s", row_offset, e)
                    # 1行ずつフォールバック
                    for j, row in enumerate(batch):
                        try:
                            r = row_offset + j
                            ec = gspread.utils.rowcol_to_a1(r, 7)
                            api_retry(ws.update, f"A{r}:{ec}", [row], value_input_option="USER_ENTERED")
                            written += 1
                        except Exception as e2:
                            log.error("    行%d書き込み失敗（%s）: %s", r, row[0], e2)
                    time.sleep(5)
                time.sleep(2)
            log.info("  %s: %d/%d人の会話履歴を書き込み", sheet_name, written, len(rows))

    log.info("")
    log.info("✅ インポート完了！")


if __name__ == "__main__":
    main()
