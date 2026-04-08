"""ailead面談録画から文字起こしを取得 → AIで営業→オリ引き継ぎ情報を抽出 → スプレッドシートに書き戻す。

処理フロー:
1. 情報集約シート「営業_全面談合算シート」を読み込み
2. 収録URL列にailead URLがあり、かつ引き継ぎ情報が未記入の行を検出
3. Playwright で ailead にログイン（Cookie再利用で2回目以降高速）
4. 各行のailead URLにアクセス → 文字起こしテキストをスクレイピング
5. OpenAI API で5項目を抽出
6. 結果をスプレッドシートの指定列に書き戻し
"""

from __future__ import annotations

import json
import re
import sys
import time
from pathlib import Path

from playwright.sync_api import Page

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from config.settings import (
    AGGREGATION_SPREADSHEET_ID,
    AILEAD_EMAIL,
    AILEAD_LOGIN_URL,
    AILEAD_PASSWORD,
    GOOGLE_CREDENTIALS_PATH,
    HEADLESS,
    OPENAI_API_KEY,
    SALES_SHEET_NAME,
)
from utils.browser import launch_browser, retry
from utils.logger import get_logger

import gspread
from google.oauth2.service_account import Credentials
from openai import OpenAI

log = get_logger(__name__)

_SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

# ── ヘッダー名でカラム位置を動的に検出する ──
HEADER_RECORDING_URL = "収録URL"
HEADER_MAP_URL = "マップURL"
HEADER_FREE_NOTES = "自由記入"
HEADER_NAME = "名前"
HEADER_LINE_NAME = "LINE名"
HEADER_SALES_STAFF = "営業担当"
HEADER_SALES_PLAN = "販売プラン①"
HEADER_RESULT = "結果"
HEADER_INTERVIEW_DATE = "面談日"

# 出力列のヘッダー名（シートに自動追加）
OUTPUT_HEADERS = [
    "【引継】入会動機",
    "【引継】不安・懸念",
    "【引継】ロードマップ目標",
    "【引継】性格・学習トーン",
    "【引継】営業特記事項",
    "【引継】処理日時",
]


# ===================================================================
# Google Sheets 操作
# ===================================================================


def get_aggregation_sheet() -> gspread.Worksheet:
    """情報集約シートの営業面談シートを取得する。"""
    creds = Credentials.from_service_account_file(
        str(GOOGLE_CREDENTIALS_PATH), scopes=_SCOPES
    )
    client = gspread.authorize(creds)
    ss = client.open_by_key(AGGREGATION_SPREADSHEET_ID)
    return ss.worksheet(SALES_SHEET_NAME)


def detect_columns(headers: list[str]) -> dict[str, int]:
    """ヘッダー行からカラム位置を検出する（0始まりインデックス）。"""
    col_map: dict[str, int] = {}
    for i, h in enumerate(headers):
        h_clean = h.strip()
        if h_clean:
            col_map[h_clean] = i
    return col_map


def ensure_output_columns(ws: gspread.Worksheet, headers: list[str]) -> list[int]:
    """出力列がなければヘッダー行に追加し、各出力列のインデックスを返す。"""
    output_indices: list[int] = []
    existing = set(h.strip() for h in headers)

    cols_to_add = [h for h in OUTPUT_HEADERS if h not in existing]
    if cols_to_add:
        start_col = len(headers) + 1
        for i, col_name in enumerate(cols_to_add):
            col_idx = start_col + i
            ws.update_cell(1, col_idx, col_name)
            headers.append(col_name)
        log.info("出力列を追加: %s", cols_to_add)

    for h in OUTPUT_HEADERS:
        idx = next(i for i, x in enumerate(headers) if x.strip() == h)
        output_indices.append(idx)

    return output_indices


def find_unprocessed_rows(
    data: list[list[str]], col_map: dict[str, int], output_indices: list[int]
) -> list[int]:
    """未処理の行インデックス（0始まり、ヘッダー行除く）を返す。"""
    rec_col = col_map.get(HEADER_RECORDING_URL)
    if rec_col is None:
        raise RuntimeError(f"「{HEADER_RECORDING_URL}」列が見つかりません")

    first_output_col = output_indices[0]
    unprocessed = []

    for i, row in enumerate(data):
        if i == 0:
            continue

        rec_url = row[rec_col].strip() if rec_col < len(row) else ""
        if not rec_url or "ailead.app" not in rec_url:
            continue

        already_done = (
            first_output_col < len(row) and row[first_output_col].strip() != ""
        )
        if already_done:
            continue

        unprocessed.append(i)

    return unprocessed


# ===================================================================
# ailead ログイン・文字起こし取得
# ===================================================================


def login_ailead(page: Page) -> None:
    """aileadにログインする。保存済みセッションがあればスキップ。"""
    log.info("ailead にアクセス: %s", AILEAD_LOGIN_URL)
    page.goto(AILEAD_LOGIN_URL, wait_until="domcontentloaded")

    try:
        page.wait_for_load_state("networkidle", timeout=15_000)
    except Exception:
        log.debug("networkidle タイムアウト — 続行")

    # ログイン済みチェック（ダッシュボードが表示されているか）
    if _is_ailead_logged_in(page):
        log.info("ailead: セッション有効 — ログインスキップ")
        return

    log.info("ailead: ログイン実行中 (Email: %s)", AILEAD_EMAIL)

    # メールアドレス入力
    email_selectors = [
        'input[type="email"]',
        'input[name="email"]',
        'input[name="username"]',
        'input[placeholder*="メール"]',
        'input[placeholder*="email" i]',
        'input[type="text"]',
    ]
    email_field = _find_element(page, email_selectors, "メールアドレス入力欄")
    email_field.fill(AILEAD_EMAIL)

    # パスワード入力
    pw_field = page.wait_for_selector(
        'input[type="password"]', state="visible", timeout=5_000
    )
    pw_field.fill(AILEAD_PASSWORD)

    # ログインボタン
    login_selectors = [
        'button[type="submit"]',
        'button:has-text("ログイン")',
        'button:has-text("Log in")',
        'button:has-text("Sign in")',
        'input[type="submit"]',
    ]
    _click_first(page, login_selectors, "ログインボタン")

    # 2段階認証の手動待機
    log.info(
        "2段階認証が表示された場合は、ブラウザで手動で完了してください（最大180秒待機）"
    )
    try:
        page.wait_for_url(
            re.compile(r"dashboard\.ailead\.app/(?!.*login)"),
            timeout=180_000,
        )
    except Exception:
        pass

    time.sleep(3)

    if not _is_ailead_logged_in(page):
        if HEADLESS:
            raise RuntimeError(
                "ailead ログイン失敗。初回は HEADLESS=false で実行し、"
                "2段階認証を手動で通してください。"
            )
        # headless=false なら手動操作を待つ
        log.info("ログイン完了を待機中... ブラウザでログインを完了してください")
        page.wait_for_url(
            re.compile(r"dashboard\.ailead\.app/(?!.*login)"),
            timeout=300_000,
        )

    log.info("ailead: ログイン成功")


def _is_ailead_logged_in(page: Page) -> bool:
    """aileadにログイン済みかを判定する。"""
    url = page.url
    if "login" in url.lower() or "signin" in url.lower():
        return False
    try:
        page.wait_for_selector(
            'nav, [class*="sidebar"], [class*="header"], a[href*="/home"]',
            timeout=5_000,
        )
        return True
    except Exception:
        return False


def extract_transcript(page: Page, call_url: str) -> str:
    """ailead通話ページから文字起こしテキストを取得する。"""
    log.info("文字起こし取得: %s", call_url)
    page.goto(call_url, wait_until="domcontentloaded")

    try:
        page.wait_for_load_state("networkidle", timeout=30_000)
    except Exception:
        log.debug("networkidle タイムアウト — 続行")

    time.sleep(3)

    # 「文字起こし」タブが選択されていることを確認（クリックで切り替え）
    transcript_tab_selectors = [
        'button:has-text("文字起こし")',
        'a:has-text("文字起こし")',
        '[role="tab"]:has-text("文字起こし")',
        'div:has-text("文字起こし")',
    ]
    for sel in transcript_tab_selectors:
        try:
            el = page.query_selector(sel)
            if el and el.is_visible():
                el.click()
                time.sleep(2)
                log.debug("文字起こしタブをクリック")
                break
        except Exception:
            continue

    # 方法1: コピーボタンを試す（クリップボードにコピー）
    transcript = _try_copy_button(page)
    if transcript and len(transcript) > 50:
        log.info("コピーボタンで文字起こし取得成功 (%d文字)", len(transcript))
        return transcript

    # 方法2: 文字起こしエリアをスクロールして全テキストを収集
    transcript = _scroll_and_collect_transcript(page)
    if transcript and len(transcript) > 50:
        log.info("スクロール方式で文字起こし取得成功 (%d文字)", len(transcript))
        return transcript

    # 方法3: ページ全体からテキストを取得（フォールバック）
    transcript = _fallback_extract(page)
    log.info("フォールバック方式で文字起こし取得 (%d文字)", len(transcript))
    return transcript


def _try_copy_button(page: Page) -> str:
    """コピーボタンをクリックしてクリップボードからテキストを取得する。"""
    try:
        copy_selectors = [
            'button[aria-label*="コピー"]',
            'button[aria-label*="copy" i]',
            'button[title*="コピー"]',
            'button[title*="copy" i]',
            '[data-testid*="copy" i]',
        ]
        for sel in copy_selectors:
            btn = page.query_selector(sel)
            if btn and btn.is_visible():
                btn.click()
                time.sleep(1)
                text = page.evaluate("navigator.clipboard.readText()")
                if text and len(text) > 50:
                    return text
    except Exception as e:
        log.debug("コピーボタン方式失敗: %s", e)
    return ""


def _scroll_and_collect_transcript(page: Page) -> str:
    """文字起こしエリアをスクロールしながら全テキストを収集する。"""
    # 文字起こしコンテナを探す
    container_selectors = [
        '[class*="transcript" i]',
        '[class*="Transcript" i]',
        '[data-testid*="transcript" i]',
        '[class*="intelligence"]',
        '[class*="right-panel"]',
        '[class*="side-panel"]',
    ]

    container = None
    for sel in container_selectors:
        try:
            container = page.query_selector(sel)
            if container:
                log.debug("文字起こしコンテナ検出: %s", sel)
                break
        except Exception:
            continue

    if not container:
        log.debug("文字起こしコンテナが見つかりません")
        return ""

    # スクロールして全コンテンツを読み込む
    prev_height = 0
    max_scroll_attempts = 50
    for _ in range(max_scroll_attempts):
        current_height = page.evaluate(
            "(el) => el.scrollHeight", container
        )
        if current_height == prev_height:
            break
        page.evaluate(
            "(el) => el.scrollTo(0, el.scrollHeight)", container
        )
        time.sleep(0.5)
        prev_height = current_height

    # テキスト要素を収集
    entries = page.evaluate("""(container) => {
        const items = container.querySelectorAll(
            '[class*="utterance"], [class*="entry"], [class*="message"], '
            + '[class*="segment"], [class*="turn"], p, [class*="text"]'
        );
        if (items.length > 0) {
            return Array.from(items).map(el => el.textContent.trim()).filter(t => t);
        }
        return [container.textContent];
    }""", container)

    return "\n".join(entries) if entries else ""


def _fallback_extract(page: Page) -> str:
    """ページ右側パネルからテキストを取得するフォールバック。"""
    try:
        text = page.evaluate("""() => {
            // ailead intelligence パネルを探す
            const panels = document.querySelectorAll(
                '[class*="intelligence"], [class*="right"], '
                + '[class*="panel"], [class*="aside"]'
            );
            for (const panel of panels) {
                const text = panel.textContent;
                if (text && text.length > 100) {
                    return text;
                }
            }
            return document.body.textContent.substring(0, 50000);
        }""")
        return text or ""
    except Exception as e:
        log.warning("フォールバック抽出エラー: %s", e)
        return ""


def extract_topic_summary(page: Page) -> str:
    """aileadの「トピック要約」タブからAI要約を取得する（補助情報）。"""
    try:
        tab_selectors = [
            'button:has-text("トピック要約")',
            'a:has-text("トピック要約")',
            '[role="tab"]:has-text("トピック要約")',
        ]
        for sel in tab_selectors:
            el = page.query_selector(sel)
            if el and el.is_visible():
                el.click()
                time.sleep(2)
                break
        else:
            return ""

        content = page.evaluate("""() => {
            const panels = document.querySelectorAll(
                '[class*="intelligence"], [class*="summary"], '
                + '[class*="topic"], [class*="panel"]'
            );
            for (const p of panels) {
                const text = p.textContent;
                if (text && text.length > 50 && text.includes('要約')) {
                    return text;
                }
            }
            return '';
        }""")
        return content or ""
    except Exception as e:
        log.debug("トピック要約の取得スキップ: %s", e)
        return ""


# ===================================================================
# OpenAI API による引き継ぎ情報抽出
# ===================================================================


ORIENTATION_SYSTEM_PROMPT = """\
あなたはオンラインスクール「スキルプラス」（運営: アドネス）の面談分析アシスタントです。
営業面談の文字起こしから、オリエンテーション担当が受講生対応に使う引き継ぎ情報を抽出してください。

スキルプラスは、AI・SNSマーケティング・広告・デザイン・Cursor・SNS運用代行などを教えるオンラインスクールです。
営業面談は入会を検討している方との面談で、ここで得た情報を次のオリエンテーション面談の担当に正確に引き継ぐことが目的です。

## 文字起こしの注意点
- Whisper等の音声認識で自動生成されたため、誤変換があります。文脈から正しい意味を判断してください
- スキルプラス、アドネス、Dify、Cursor、ChatGPT、Claude 等の固有名詞を正しく読み替えてください

## 抽出ルール
- 面談内の発言から事実のみを抽出。推測や捏造をしない
- 顧客（入会検討者）の発言を重視する
- 各項目は簡潔だが具体的に（固有名詞・数値を含める）
- 面談で触れられなかった項目は「（言及なし）」とする

## 出力形式（JSON）
```json
{
  "enrollmentMotivation": "入会動機: 顧客が解決したい核心的な課題。なぜスキルプラスに入りたいのか",
  "anxietiesAndConcerns": "現在の不安・懸念: 入会や継続にあたってのボトルネック、迷っている理由",
  "roadmapGoals": "ロードマップ目標: 受講期間終了時にどうなっていたいか、成功の定義",
  "personalityAndTone": "受講生の性格・学習トーン: どのような接し方が最適か。会話の印象から判断",
  "salesNotes": "営業担当からの特記事項: 信頼構築に繋がる個別トピック、家庭事情、趣味、仕事の詳細など"
}
```

JSON以外のテキストは含めないでください。"""


def extract_orientation_data(
    transcript: str,
    free_notes: str = "",
    topic_summary: str = "",
) -> dict[str, str]:
    """OpenAI APIで文字起こしから引き継ぎ情報を抽出する。"""
    if not OPENAI_API_KEY:
        raise RuntimeError(
            "OPENAI_API_KEY が未設定です。.env に追加してください。"
        )

    client = OpenAI(api_key=OPENAI_API_KEY)

    # トークン制限対策: 長いトランスクリプトは切り詰め
    max_chars = 80_000
    if len(transcript) > max_chars:
        transcript = transcript[:max_chars]
        log.info("文字起こしを %d 文字に切り詰め", max_chars)

    user_prompt = "以下の営業面談の文字起こしから、オリエンテーション引き継ぎ情報を抽出してください。\n\n"

    if free_notes:
        user_prompt += f"## 営業担当の手書きメモ\n{free_notes}\n\n"

    if topic_summary:
        user_prompt += f"## aileadトピック要約\n{topic_summary}\n\n"

    user_prompt += f"## 面談の文字起こし\n---\n{transcript}"

    try:
        response = client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[
                {"role": "system", "content": ORIENTATION_SYSTEM_PROMPT},
                {"role": "user", "content": user_prompt},
            ],
            max_tokens=2000,
            temperature=0.3,
        )
        response_text = response.choices[0].message.content.strip()
        return _parse_orientation_response(response_text)
    except Exception as e:
        log.error("OpenAI API エラー: %s", e)
        return {
            "enrollmentMotivation": f"（AI抽出失敗: {e}）",
            "anxietiesAndConcerns": "",
            "roadmapGoals": "",
            "personalityAndTone": "",
            "salesNotes": "",
        }


def _parse_orientation_response(response_text: str) -> dict[str, str]:
    """AIレスポンスをパースする。"""
    try:
        json_str = response_text
        json_match = re.search(r"```json?\s*([\s\S]*?)\s*```", response_text)
        if json_match:
            json_str = json_match.group(1)
        parsed = json.loads(json_str.strip())
        return {
            "enrollmentMotivation": parsed.get("enrollmentMotivation", ""),
            "anxietiesAndConcerns": parsed.get("anxietiesAndConcerns", ""),
            "roadmapGoals": parsed.get("roadmapGoals", ""),
            "personalityAndTone": parsed.get("personalityAndTone", ""),
            "salesNotes": parsed.get("salesNotes", ""),
        }
    except Exception as e:
        log.warning("JSONパース失敗: %s", e)
        return {
            "enrollmentMotivation": response_text[:500],
            "anxietiesAndConcerns": "",
            "roadmapGoals": "",
            "personalityAndTone": "",
            "salesNotes": f"（パース失敗）{e}",
        }


# ===================================================================
# ヘルパー
# ===================================================================


def _find_element(page: Page, selectors: list[str], description: str):
    """複数セレクタを試して最初に見つかった要素を返す。"""
    for sel in selectors:
        try:
            el = page.wait_for_selector(sel, state="visible", timeout=3_000)
            if el:
                return el
        except Exception:
            continue
    raise RuntimeError(f"{description}が見つかりません")


def _click_first(page: Page, selectors: list[str], description: str) -> None:
    """複数セレクタを試して最初に見つかったものをクリック。"""
    for sel in selectors:
        try:
            page.click(sel, timeout=3_000)
            return
        except Exception:
            continue
    raise RuntimeError(f"{description}をクリックできません")


# ===================================================================
# メイン処理
# ===================================================================


def run() -> None:
    """メイン実行: シート読み込み → ailead文字起こし取得 → AI抽出 → 書き戻し。"""
    log.info("=" * 60)
    log.info("営業→オリエンテーション引き継ぎ自動化 開始")
    log.info("=" * 60)

    # 1. スプレッドシート読み込み
    log.info("情報集約シートを読み込み中...")
    ws = get_aggregation_sheet()
    data = ws.get_all_values()
    if len(data) < 2:
        log.info("データがありません")
        return

    headers = data[0]
    col_map = detect_columns(headers)
    output_indices = ensure_output_columns(ws, headers)

    log.info(
        "検出カラム: 収録URL=%s, 名前=%s, 営業担当=%s",
        col_map.get(HEADER_RECORDING_URL, "?"),
        col_map.get(HEADER_NAME, "?"),
        col_map.get(HEADER_SALES_STAFF, "?"),
    )

    # 2. 未処理行を検出
    unprocessed = find_unprocessed_rows(data, col_map, output_indices)
    if not unprocessed:
        log.info("未処理の行はありません")
        return

    log.info("未処理: %d 件", len(unprocessed))

    # 3. ailead にログイン
    rec_col = col_map[HEADER_RECORDING_URL]
    free_notes_col = col_map.get(HEADER_FREE_NOTES)
    name_col = col_map.get(HEADER_NAME)

    with launch_browser() as (ctx, page):
        retry(login_ailead, page, description="ailead ログイン")

        # 4. 各行を処理
        processed = 0
        errors = 0

        for row_idx in unprocessed:
            row = data[row_idx]
            call_url = row[rec_col].strip()
            student_name = row[name_col].strip() if name_col is not None and name_col < len(row) else "不明"
            free_notes = row[free_notes_col].strip() if free_notes_col is not None and free_notes_col < len(row) else ""

            log.info(
                "--- [%d/%d] %s (行 %d) ---",
                processed + errors + 1,
                len(unprocessed),
                student_name,
                row_idx + 1,
            )

            try:
                # 文字起こし取得
                transcript = extract_transcript(page, call_url)
                if not transcript or len(transcript) < 50:
                    log.warning("文字起こしが短すぎます。スキップ: %s", student_name)
                    errors += 1
                    continue

                # トピック要約も取得（補助情報）
                topic_summary = extract_topic_summary(page)

                # AI抽出
                log.info("AI抽出中... (%d文字の文字起こし)", len(transcript))
                extracted = extract_orientation_data(
                    transcript, free_notes, topic_summary
                )

                # スプレッドシートに書き戻し
                from datetime import datetime

                now_str = datetime.now().strftime("%Y/%m/%d %H:%M")
                values = [
                    extracted["enrollmentMotivation"],
                    extracted["anxietiesAndConcerns"],
                    extracted["roadmapGoals"],
                    extracted["personalityAndTone"],
                    extracted["salesNotes"],
                    now_str,
                ]

                sheet_row = row_idx + 1  # gspread は1始まり
                for i, val in enumerate(values):
                    col_num = output_indices[i] + 1  # gspread は1始まり
                    ws.update_cell(sheet_row, col_num, val)

                processed += 1
                log.info("完了: %s → 入会動機: %s...",
                         student_name,
                         extracted["enrollmentMotivation"][:50])

            except Exception as e:
                errors += 1
                log.error("処理エラー (%s): %s", student_name, e)

            # API レートリミット対策
            time.sleep(3)

    log.info("=" * 60)
    log.info("処理完了: 成功=%d件, エラー=%d件", processed, errors)
    log.info("=" * 60)


if __name__ == "__main__":
    run()
