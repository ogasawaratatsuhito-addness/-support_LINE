"""使い方ガイドシートを作成する。

上から順に読めばサポートLINE返信シートの使い方がわかるストーリー形式。
実際の色でセルを塗って視覚的にわかりやすくする。

Usage:
    cd skillplus-automation
    python scripts/create_help_sheet.py
"""

from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import gspread
from gspread.utils import rowcol_to_a1
from google.oauth2.service_account import Credentials
from config.settings import GOOGLE_CREDENTIALS_PATH, SPREADSHEET_ID

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

SHEET_NAME = "📖 使い方ガイド"


def get_client() -> gspread.Client:
    creds = Credentials.from_service_account_file(
        str(GOOGLE_CREDENTIALS_PATH), scopes=SCOPES
    )
    return gspread.authorize(creds)


def rgb(hex_color: str) -> dict:
    h = hex_color.lstrip("#")
    return {
        "red": int(h[0:2], 16) / 255,
        "green": int(h[2:4], 16) / 255,
        "blue": int(h[4:6], 16) / 255,
    }


def build_requests(sheet_id: int) -> tuple[list[list[str]], list[dict]]:
    """シートのデータと書式リクエストを組み立てる。"""

    rows: list[list[str]] = []
    fmts: list[dict] = []
    merges: list[tuple[int, int, int, int]] = []

    COL_COUNT = 2

    def r():
        return len(rows)

    def add_merge(row_idx, cols=COL_COUNT):
        merges.append((row_idx, row_idx + 1, 0, cols))

    def title(text):
        idx = r()
        rows.append([text, ""])
        add_merge(idx)
        fmts.append(
            cell_fmt(idx, 0, idx + 1, COL_COUNT, bg="#e3f2fd", fg="#1565c0",
                     bold=True, size=18, height=56)
        )

    def section(text, bg_color):
        idx = r()
        rows.append([text, ""])
        add_merge(idx)
        fmts.append(
            cell_fmt(idx, 0, idx + 1, COL_COUNT, bg=bg_color, fg="#ffffff",
                     bold=True, size=14, height=40)
        )

    def subsection(text, bg_color):
        idx = r()
        rows.append([text, ""])
        add_merge(idx)
        fmts.append(
            cell_fmt(idx, 0, idx + 1, COL_COUNT, bg=bg_color,
                     bold=True, size=11, height=30)
        )

    def text(t):
        idx = r()
        rows.append([t, ""])
        add_merge(idx)
        fmts.append(cell_fmt(idx, 0, idx + 1, COL_COUNT, wrap=True, height=0))

    def pair(label, desc, bg=None, fg=None, label_bg=None):
        idx = r()
        rows.append([label, desc])
        fmt = cell_fmt(idx, 0, idx + 1, 1, bold=True, bg=label_bg, fg=fg)
        fmts.append(fmt)
        fmt2 = cell_fmt(idx, 1, idx + 1, COL_COUNT, wrap=True, bg=bg, fg=fg)
        fmts.append(fmt2)

    def blank():
        rows.append(["", ""])

    def cell_fmt(r1, c1, r2, c2, bg=None, fg=None, bold=False, size=None,
                 wrap=False, height=None):
        fmt: dict = {}
        uf: dict = {}
        fields = []

        if bg:
            fmt["backgroundColor"] = rgb(bg)
            fields.append("userEnteredFormat.backgroundColor")
        if fg:
            fmt.setdefault("textFormat", {})["foregroundColor"] = rgb(fg)
            fields.append("userEnteredFormat.textFormat.foregroundColor")
        if bold:
            fmt.setdefault("textFormat", {})["bold"] = True
            fields.append("userEnteredFormat.textFormat.bold")
        if size:
            fmt.setdefault("textFormat", {})["fontSize"] = size
            fields.append("userEnteredFormat.textFormat.fontSize")
        if wrap:
            fmt["wrapStrategy"] = "WRAP"
            fields.append("userEnteredFormat.wrapStrategy")

        req = {
            "repeatCell": {
                "range": {
                    "sheetId": sheet_id,
                    "startRowIndex": r1,
                    "endRowIndex": r2,
                    "startColumnIndex": c1,
                    "endColumnIndex": c2,
                },
                "cell": {"userEnteredFormat": fmt},
                "fields": ",".join(fields),
            }
        }
        return req

    def row_height(row_idx, h):
        return {
            "updateDimensionProperties": {
                "range": {
                    "sheetId": sheet_id,
                    "dimension": "ROWS",
                    "startIndex": row_idx,
                    "endIndex": row_idx + 1,
                },
                "properties": {"pixelSize": h},
                "fields": "pixelSize",
            }
        }

    def color_row(row_idx, bg_hex, fg_hex=None):
        f = {"backgroundColor": rgb(bg_hex)}
        fields = ["userEnteredFormat.backgroundColor"]
        if fg_hex:
            f["textFormat"] = {"foregroundColor": rgb(fg_hex)}
            fields.append("userEnteredFormat.textFormat.foregroundColor")
        return {
            "repeatCell": {
                "range": {
                    "sheetId": sheet_id,
                    "startRowIndex": row_idx,
                    "endRowIndex": row_idx + 1,
                    "startColumnIndex": 0,
                    "endColumnIndex": COL_COUNT,
                },
                "cell": {"userEnteredFormat": f},
                "fields": ",".join(fields),
            }
        }

    def color_cell(row_idx, col_idx, bg_hex):
        return {
            "repeatCell": {
                "range": {
                    "sheetId": sheet_id,
                    "startRowIndex": row_idx,
                    "endRowIndex": row_idx + 1,
                    "startColumnIndex": col_idx,
                    "endColumnIndex": col_idx + 1,
                },
                "cell": {"userEnteredFormat": {"backgroundColor": rgb(bg_hex)}},
                "fields": "userEnteredFormat.backgroundColor",
            }
        }

    # =====================================================================
    # コンテンツ組み立て
    # =====================================================================

    title("サポートLINE 返信シート ─ 操作ガイド")
    text("このシートを上から順に読めば、日々のサポート対応の流れがわかります。困ったときはここに戻ってきてください。")
    blank()

    # --- STEP 1 ---
    section("STEP 1 ─ 朝いちばんにやること", "#1565c0")
    text('メニューバーの「⚡ サポート」→「☀️ 朝の準備」をクリック。\nこれ1つで、今日のシート作成・未返信引継・AI回答生成・ダッシュボード更新が全部済みます。')
    blank()
    subsection("「朝の準備」が自動でやること：", "#e3f2fd")
    pair("① シート作成", "今日の日付（例: 2026/04/10）のシートタブを自動作成")
    pair("② 未返信の引継", "昨日以前の未返信メッセージを今日のシートに自動コピー。メモ欄に [引継] と表示")
    pair("③ AI回答を一括生成", "まだAI案がない行に、AIが回答の下書きを自動作成（J列に入る）")
    pair("④ ダッシュボード更新", "プラン別・担当者別の対応状況を「ダッシュボード」シートに集計")
    blank()
    text("💡 シートが既にある場合は新着メッセージの同期だけ行います（既存の手入力は消えません）")
    text('💡 明日のシートを先に準備したい場合 →「サポート対応」→「📅 明日の返信シートを作成」')
    blank()

    # --- STEP 2 ---
    section("STEP 2 ─ シートの見方（1行＝1メッセージ）", "#2e7d32")
    text("日別シート（例: 2026/04/10 タブ）を開くと、お客様からのメッセージが1行ずつ並んでいます。")
    blank()
    subsection("【触らなくてOKの列】自動入力される情報", "#e8f5e9")
    pair("C  プロダクト", "SPS / STD / ELT / PRM を色分けで表示")
    pair("E  時間", "メッセージが届いた日時")
    pair("F  本名", "お客様の本名（顧客DBやマスタから自動解決）")
    pair("G  LINE名", "LINEの表示名。クリックするとLステップのトーク画面が開く（超便利）")
    pair("H  問い合わせ", "お客様から届いたメッセージの内容")
    pair("I  意図/緊急度", "AIが自動分類した結果（例:「学習方法の質問」「🔴 解約の意図」など）")
    pair("J  AI案", "AIが作った回答の下書き。これを参考に返信を書く")
    pair("O  経過", "受信からの経過時間。2h30m のように表示。遅れてないかチェック")
    blank()
    subsection("【ここだけ触ればOK】操作する列", "#c8e6c9")
    pair("A  担当者", "プルダウンで自分の名前を選ぶ。同じお客様の全行に自動反映される")
    pair("B  引き継ぎ", "他のスタッフに引き継ぐときに選択")
    pair("K  返信入力 ★", "ここに返信文を書く。J列（AI案）をコピペして編集するのが最速")
    pair("L  一時返信  ☐", "チェック →「とりあえず見たよ」マーク。行が薄くなる。後で正式に返信")
    pair("M  済み  ☐ ★", "チェック → K列に返信があればLINEに自動送信！ 行がグレーになり完了")
    pair("N  メモ", "社内用メモ欄。送信履歴も自動で追記される")
    blank()

    # --- STEP 3 ---
    section("STEP 3 ─ お客様に返信する（3ステップ）", "#e65100")
    blank()
    subsection("基本の流れ", "#fff3e0")
    pair("❶ 確認する", "H列（問い合わせ）を読む → J列（AI案）を見て参考にする")
    pair("❷ 返信を書く", "K列に返信文を入力。AI案をそのままコピペでもOK、編集してもOK")
    pair("❸ 完了！", "M列（済み）にチェック ☑ を入れる → K列の内容がLINEで自動送信される")
    blank()
    subsection("よくあるパターン", "#fff3e0")
    pair("AI案がそのままでOK", "AI案（J列）をK列にコピペ → M列チェック で完了")
    pair("Lステップで既に返信した", "K列は空のまま → M列チェック → 送信されず「対応済み」マークだけ付く")
    pair("今は返信できないけど見た", "L列（一時返信）にチェック → 薄グレーになる → 後でK列を書いてM列チェック")
    pair("AI案がイマイチ", 'I列に「もっと丁寧に」「具体的な手順を書いて」と書く → AI案が自動で再生成される')
    pair("同じ人が何通も送ってきた", "一番上の最新行だけ対応すればOK。M列チェックすると古い行も全部まとめて完了になる")
    blank()

    # --- STEP 4 ---
    section("STEP 4 ─ 色でパッとわかる！早見表", "#6a1b9a")
    text("シートを開いたら、まず行の色を見る。色で「何をすべきか」「どれが急ぎか」が一瞬でわかります。")
    blank()

    subsection("━━  行の背景色 ＝ 対応ステータス  ━━", "#ede7f6")
    c1 = r()
    pair("  白い行", "→ 未対応。返信が必要！ 上から順に対応しよう")
    pair("  薄グレーの行", "→ 一時返信済み（L列チェック済み）。正式返信はまだ")
    pair("  濃グレーの行", "→ 対応完了（M列チェック済み）。何もしなくてOK")
    fmts.append(color_row(c1, "#ffffff"))
    fmts.append(color_row(c1 + 1, "#f0f0f0", "#888888"))
    fmts.append(color_row(c1 + 2, "#d9d9d9", "#999999"))
    blank()

    subsection("━━  行の背景色 ＝ 緊急度（AIが自動で色を付ける）  ━━", "#ede7f6")
    c2 = r()
    pair("  赤い行", "🔴 最優先！ 解約・退会・返金・クーリングオフの意図あり → すぐ上長に相談")
    pair("  オレンジの行", "💰 支払い・契約に関する相談 → 慎重に確認してから返信")
    pair("  黄色い行", "🟠 感情ケアが必要（不満・不安を感じている）→ 寄り添った対応を")
    fmts.append(color_row(c2, "#ffcdd2", "#b71c1c"))
    fmts.append(color_row(c2 + 1, "#ffe0b2", "#e65100"))
    fmts.append(color_row(c2 + 2, "#fff9c4", "#f57f17"))
    blank()

    subsection("━━  C列（プロダクト）の色 ＝ プラン識別  ━━", "#ede7f6")
    c3 = r()
    pair("  STD", "スタンダードプラン")
    pair("  PRM", "プレミアムプラン")
    pair("  ELT", "エリートプラン")
    pair("  SPS", "スペシャルプラン")
    fmts.append(color_cell(c3, 0, "#bbdefb"))
    fmts.append(color_cell(c3 + 1, 0, "#ffe0b2"))
    fmts.append(color_cell(c3 + 2, 0, "#c8e6c9"))
    fmts.append(color_cell(c3 + 3, 0, "#ffcdd2"))
    blank()

    subsection("━━  F-G列（名前欄）が紫色 ＝ 複数メッセージ  ━━", "#ede7f6")
    c4 = r()
    pair("  紫の名前欄", "この人は複数回メッセージを送ってきている。\n最新の行（一番上にある）だけ対応すればOK。\n古い行は自動でグレーアウトされ、下に移動する。")
    fmts.append(color_cell(c4, 0, "#e1bee7"))
    blank()

    # --- STEP 5 ---
    section("STEP 5 ─ 行の並び順（自動ソート）", "#00695c")
    text("シートは自動でソートされています。「上から順に対応する」だけでOK。")
    blank()
    pair("▲ いちばん上", "今すぐ対応が必要な最新メッセージ（各お客様の一番新しいもの）")
    pair("── 真ん中あたり", "同じお客様の古いメッセージ（グレーアウト済み。参考用）")
    pair("▼ いちばん下", "対応完了済み（濃グレー）")
    blank()
    text("💡 新着メッセージは自動で正しい位置に入ります\n💡 M列チェックすると自動的にいちばん下に移動します")
    blank()

    # --- 1日の流れ ---
    section("1日の流れ ─ 朝から退勤まで", "#1b5e20")
    text("サポートLINE対応の1日のタイムラインです。この通りにやれば漏れなく対応できます。")
    blank()
    subsection("■ 朝（出勤したら）", "#e8f5e9")
    pair("① 朝の準備", '「⚡ サポート」→「☀️ 朝の準備」をクリック\n→ 当日シート作成＋未返信引継＋AI生成が全部完了')
    pair("② 上から順に対応", "シートを上から見ていき、STEP 3 の手順で返信していく")
    blank()
    subsection("■ 日中（メッセージが来たら）", "#e8f5e9")
    pair("リアルタイム追記", "新着メッセージは自動でシートに追加される。AIの回答案も自動生成")
    pair("通知を見たら対応", "新しい行が増えていたら、同じようにK列に返信を書いてM列チェック")
    pair("途中で中断するとき", "L列（一時返信）にチェックを入れておけば「見たよ」マークが付く")
    blank()
    subsection("■ 夕方〜退勤前（1日の締め）", "#e8f5e9")
    pair("① 未返信を確認", '「⚡ サポート」→「📊 未返信サマリー」で残件チェック')
    pair("② 残りを対応 or 引き継ぎ", "対応できるものは返信。残りはA列に次の担当者を設定、B列に引き継ぎ者を入れる")
    pair("③ 明日のシートを作成", '「サポート対応」→「📅 明日の返信シートを作成」\n→ 今日の未返信が引き継がれた状態で明日のシートが作られる\n→ 翌朝「朝の準備」を実行すれば新着メッセージが追加される')
    blank()
    text("💡 明日のシート作成は任意です。翌朝の「朝の準備」でも自動作成されます\n💡 ただし前日の夕方に作っておくと、引き継ぎ状況を事前に確認できて便利です")
    blank()

    # --- 仕組み ---
    section("仕組み ─ 裏側で何が起きているか", "#37474f")
    text("知らなくても日常操作には困りませんが、知っておくとトラブル時に役立ちます。")
    blank()

    subsection("■ メッセージが届いてからシートに表示されるまで", "#eceff1")
    pair("① LINE送信", "お客様がLINE公式アカウント（SPS/STD/ELT/PRM）にメッセージを送る")
    pair("② Webhook受信", "LINEサーバーからこのスプレッドシートに自動転送される（数秒）")
    pair("③ 顧客情報を解決", "LINEのuserIdから「userIdマスタ」→「顧客DB」の順で本名・プランを自動特定")
    pair("④ 日別シートに追記", "当日のシートに1行追加。LINE名にLステップへのリンクも自動で埋め込み")
    pair("⑤ AI回答を生成", "30秒のバッファリング後（連投をまとめるため）、AIが意図分類＋回答案を生成 → J列に書き込み")
    blank()

    subsection("■ M列チェック → LINE送信のしくみ", "#eceff1")
    pair("トリガー", "M列のチェックボックスを変更すると、GASの「onEdit」が自動で発火する")
    pair("K列に内容がある場合", "LステップAPI経由でLINEにメッセージを自動送信。同一顧客の他の未返信行もまとめて完了")
    pair("K列が空の場合", "送信はせず「対応済み」マークだけ付ける（L-stepで既に返信した場合に使う）")
    blank()

    subsection("■ シート構成（タブの役割）", "#eceff1")
    pair("日別シート (yyyy/MM/dd)", "← 普段触るのはこれ。当日分のメッセージ＋過去の未返信引き継ぎ")
    pair("サポート対応シート", "全メッセージの元データ。Webhook受信時に蓄積される（直接触らない）")
    pair("顧客DB（プラン別4シート）", "お客様の情報。名前・プラン・登録IDなど。LINE名の自動解決に使用")
    pair("userIdマスタ", "LINE userId → 本名・プランの対応表。顧客DBより優先して参照される")
    pair("ダッシュボード", "プラン別・担当者別の対応状況を集計。5分毎に自動更新")
    pair("設定", "API キーやWebhook URL等のシステム設定（管理者用）")
    blank()

    subsection("■ 未返信の引き継ぎの仕組み", "#eceff1")
    text("過去7日分の日別シートから、M列が未チェック（未対応）の行を毎朝自動で引き継ぎます。")
    text("引き継がれた行のN列（メモ）には [引継] と表示されます。")
    text("→ 前日に対応しきれなかったものが翌日のシートに自動で出てくるので、対応漏れがありません。")
    blank()

    subsection("■ Lステップとの関係", "#eceff1")
    text("Lステップの「LINE Webhook転送設定」で、LINE公式アカウント宛メッセージがこのGASに転送されています。")
    text("M列チェックでの送信はLステップAPI経由（担当者ごとのトリガーURL）で行われます。")
    text("G列（LINE名）のリンクはLステップの管理画面（トーク画面）へのショートカットです。")
    blank()

    # --- 困ったとき ---
    section("困ったときは", "#455a64")
    blank()
    subsection("■ 表示・見た目の問題", "#eceff1")
    pair("表示がおかしい / 色がずれてる", '「⚡ サポート」→「🔄 シートをリフレッシュ」\n→ 経過時間・色・ソートを一括再適用')
    pair("LINE名のリンクがない", '「サポート対応」→「🔧 日別シートを修復」\n→ リンク・名前を一括補完')
    pair("旧シートにL列（一時返信）がない", '「サポート対応」→「🔄 現在のシートを新レイアウトに変換」\n→ L列を挿入して旧M→新Mにシフト')
    blank()
    subsection("■ AI回答の問題", "#eceff1")
    pair("AI案（J列）が空のまま", '「サポート対応」→「📋 このシートのAI回答を一括生成」')
    pair("AI案の内容がイマイチ", 'I列に「もっと丁寧に」「具体的な手順を」等の指示を書く\n→ 指示に沿ったAI案が自動で再生成される')
    pair("特定の行だけAI再生成したい", '行を選択 →「サポート対応」→「選択行のAI回答を再生成」')
    blank()
    subsection("■ 状況の把握", "#eceff1")
    pair("全体の対応状況を見たい", '「サポート対応」→「📊 ダッシュボード更新」\n→「ダッシュボード」タブで確認')
    pair("未返信が何件あるか知りたい", '「⚡ サポート」→「📊 未返信サマリー」\n→ 画面右下にトースト表示')
    blank()
    subsection("■ その他", "#eceff1")
    pair("明日のシートを先に準備したい", '「サポート対応」→「📅 明日の返信シートを作成」')
    pair("メニューが表示されない", "シートを一度閉じて開き直す → メニューが再読み込みされます")
    pair("チャットで使い方を聞きたい", "Cursorに「返信して」「未返信を確認」と話しかければ対応できます")

    # =====================================================================
    # merge リクエスト生成
    # =====================================================================
    merge_requests = []
    for r1, r2, c1, c2 in merges:
        merge_requests.append({
            "mergeCells": {
                "range": {
                    "sheetId": sheet_id,
                    "startRowIndex": r1,
                    "endRowIndex": r2,
                    "startColumnIndex": c1,
                    "endColumnIndex": c2,
                },
                "mergeType": "MERGE_ALL",
            }
        })

    # 列幅
    col_width_requests = [
        {
            "updateDimensionProperties": {
                "range": {
                    "sheetId": sheet_id,
                    "dimension": "COLUMNS",
                    "startIndex": 0,
                    "endIndex": 1,
                },
                "properties": {"pixelSize": 230},
                "fields": "pixelSize",
            }
        },
        {
            "updateDimensionProperties": {
                "range": {
                    "sheetId": sheet_id,
                    "dimension": "COLUMNS",
                    "startIndex": 1,
                    "endIndex": 2,
                },
                "properties": {"pixelSize": 720},
                "fields": "pixelSize",
            }
        },
    ]

    # 全体フォント
    global_font = {
        "repeatCell": {
            "range": {
                "sheetId": sheet_id,
                "startRowIndex": 0,
                "endRowIndex": len(rows),
                "startColumnIndex": 0,
                "endColumnIndex": COL_COUNT,
            },
            "cell": {
                "userEnteredFormat": {
                    "textFormat": {"fontFamily": "Meiryo", "fontSize": 11},
                    "verticalAlignment": "MIDDLE",
                }
            },
            "fields": "userEnteredFormat.textFormat.fontFamily,userEnteredFormat.textFormat.fontSize,userEnteredFormat.verticalAlignment",
        }
    }

    # ヘッダー固定
    freeze = {
        "updateSheetProperties": {
            "properties": {"sheetId": sheet_id, "gridProperties": {"frozenRowCount": 1}},
            "fields": "gridProperties.frozenRowCount",
        }
    }

    all_requests = [global_font, freeze] + col_width_requests + merge_requests + fmts
    return rows, all_requests


def main():
    print("📖 使い方ガイドシートを作成中...", flush=True)
    client = get_client()
    ss = client.open_by_key(SPREADSHEET_ID)

    # 既存シートがあれば削除
    try:
        existing = ss.worksheet(SHEET_NAME)
        ss.del_worksheet(existing)
        print("  既存シートを削除しました", flush=True)
    except gspread.exceptions.WorksheetNotFound:
        pass

    # 新しいシートを先頭に作成
    sheet = ss.add_worksheet(title=SHEET_NAME, rows=200, cols=2, index=0)
    sheet_id = sheet.id
    print(f"  シートを作成: {SHEET_NAME} (id={sheet_id})", flush=True)

    rows, requests = build_requests(sheet_id)

    # データ書き込み
    end_cell = rowcol_to_a1(len(rows), 2)
    sheet.update(values=rows, range_name=f"A1:{end_cell}", value_input_option="RAW")
    print(f"  {len(rows)}行のデータを書き込みました", flush=True)

    # 書式適用（バッチ）
    if requests:
        ss.batch_update({"requests": requests})
        print(f"  {len(requests)}件の書式リクエストを適用しました", flush=True)

    # タブの色
    ss.batch_update({
        "requests": [{
            "updateSheetProperties": {
                "properties": {
                    "sheetId": sheet_id,
                    "tabColor": rgb("#1565c0"),
                },
                "fields": "tabColor",
            }
        }]
    })

    print(f"\n✅ 完了！「{SHEET_NAME}」シートを作成しました。", flush=True)


if __name__ == "__main__":
    main()
