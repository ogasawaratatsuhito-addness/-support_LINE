#!/bin/bash
# ===================================================================
# サポートLINE 自動返信システム — ワンクリックセットアップ
#
# 使い方:
#   1. credentials.json を管理者から受け取る
#   2. このスクリプトを実行:
#      ./setup.sh /path/to/credentials.json
#
# これだけで全て完了します。
# ===================================================================

set -e

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
AUTO_DIR="$SCRIPT_DIR/skillplus-automation"
CRED_DEST="$AUTO_DIR/credentials.json"
ENV_FILE="$AUTO_DIR/.env"

echo ""
echo "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━"
echo "  サポートLINE 自動返信システム セットアップ"
echo "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━"
echo ""

# ---- 1. credentials.json の配置 ----
if [ -n "$1" ]; then
    if [ -f "$1" ]; then
        cp "$1" "$CRED_DEST"
        echo "✅ credentials.json を配置しました"
    else
        echo "❌ ファイルが見つかりません: $1"
        exit 1
    fi
elif [ -f "$CRED_DEST" ]; then
    echo "✅ credentials.json は既に配置済みです"
else
    echo "❌ credentials.json が必要です"
    echo ""
    echo "  使い方: ./setup.sh /path/to/credentials.json"
    echo ""
    echo "  credentials.json は管理者（小笠原）から受け取ってください。"
    exit 1
fi

# ---- 2. Python 環境構築 ----
echo ""
echo "📦 Python 環境を構築中..."

cd "$AUTO_DIR"

if [ ! -d ".venv" ]; then
    python3 -m venv .venv
    echo "  仮想環境を作成しました"
fi

.venv/bin/pip install --upgrade pip >/dev/null 2>&1 || true
.venv/bin/pip install -r requirements.txt >/dev/null 2>&1 || pip3 install -r requirements.txt >/dev/null 2>&1
echo "✅ Python パッケージをインストールしました"

# Playwright（ブラウザ自動化）
if ! .venv/bin/python3 -c "from playwright.sync_api import sync_playwright" 2>/dev/null; then
    .venv/bin/playwright install chromium 2>/dev/null || true
    echo "✅ Playwright をインストールしました"
else
    echo "✅ Playwright は既にインストール済みです"
fi

# 以降のpython呼び出しはvenvを使う
alias python3=".venv/bin/python3"

# ---- 3. .env の自動生成 ----
if [ ! -f "$ENV_FILE" ]; then
    cat > "$ENV_FILE" << 'ENVEOF'
# ===================================================
# サポートLINE 自動返信システム 環境設定
# setup.sh により自動生成
# ===================================================

# --- Google Sheets ---
SPREADSHEET_ID=1OHcwXSTrCrHknv1CB_yrxGdqhtAQGTtTCLKsmWvqDW8
HISTORY_SPREADSHEET_ID=13SC9thSf1WR1cO1mJmPnCHb4_LmxwH0kNJNsIe9fXR4
GOOGLE_CREDENTIALS_PATH=./credentials.json

# --- Lステップ（スクレイピング用） ---
LSTEP_ID=
LSTEP_PASSWORD=

# --- OpenAI ---
OPENAI_API_KEY=

# --- 実行設定 ---
HEADLESS=true
ENVEOF
    echo "✅ .env を生成しました"
else
    echo "✅ .env は既に存在します"
fi

# ---- 4. 接続テスト ----
echo ""
echo "🔗 Google Sheets への接続をテスト中..."

.venv/bin/python3 -c "
import sys
sys.path.insert(0, '.')
from config.settings import GOOGLE_CREDENTIALS_PATH, SPREADSHEET_ID
from google.oauth2.service_account import Credentials
import gspread

creds = Credentials.from_service_account_file(
    str(GOOGLE_CREDENTIALS_PATH),
    scopes=['https://www.googleapis.com/auth/spreadsheets']
)
client = gspread.authorize(creds)
ss = client.open_by_key(SPREADSHEET_ID)
print(f'✅ 接続成功: 「{ss.title}」')
sheets = [ws.title for ws in ss.worksheets()]
daily = [s for s in sheets if '/' in s and len(s) == 10]
print(f'   シート数: {len(sheets)}  日別シート: {len(daily)}')
" 2>&1

if [ $? -ne 0 ]; then
    echo "❌ 接続に失敗しました。credentials.json を確認してください。"
    exit 1
fi

# ---- 5. 使い方ガイドシートを作成 ----
echo ""
echo "📖 使い方ガイドシートを作成中..."
.venv/bin/python3 scripts/create_help_sheet.py 2>&1 | tail -1

# ---- 6. 完了 ----
echo ""
echo "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━"
echo "  ✅ セットアップ完了！"
echo "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━"
echo ""
echo "  📋 当日のシートを作成するには:"
echo "     cd skillplus-automation"
echo "     source .venv/bin/activate"
echo "     python scripts/create_daily_sheet_today.py"
echo ""
echo "  💬 Cursor で「当日分のシートを作成して」と言えばOK"
echo ""
echo "  📊 ダッシュボードの更新:"
echo "     スプレッドシートのメニュー →"
echo "     「サポート対応」→「📊 ダッシュボード更新」"
echo ""
echo "  📖 詳しい使い方はスプレッドシートの"
echo "     「📖 使い方ガイド」タブを参照"
echo ""
