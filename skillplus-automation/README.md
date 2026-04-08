# SkillPlus 業務自動化システム

Lステップ管理画面から友だちCSV・カレンダー予約データを自動取得し、Google スプレッドシートに反映するシステム。

## セットアップ

### 1. Python 環境

```bash
cd skillplus-automation
python -m venv .venv
source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -r requirements.txt
playwright install chromium
```

### 2. 環境変数

`.env.example` をコピーして `.env` を作成し、認証情報を記入する。

```bash
cp .env.example .env
```

### 3. Google Sheets API（サービスアカウント）

1. [Google Cloud Console](https://console.cloud.google.com/) でプロジェクトを作成
2. 「APIとサービス」→「ライブラリ」→ **Google Sheets API** と **Google Drive API** を有効化
3. 「APIとサービス」→「認証情報」→「サービスアカウントを作成」
4. サービスアカウントのキー（JSON）をダウンロード → `credentials.json` としてプロジェクトルートに配置
5. サービスアカウントのメールアドレス（`xxx@xxx.iam.gserviceaccount.com`）を対象スプレッドシートに **編集者** として共有

## 実行

```bash
# 全タスクを実行（Lステップ CSV + カレンダー → スプレッドシート反映）
python -m scripts.main

# 個別タスク
python -m scripts.lstep_export      # 友だちCSVエクスポートのみ
python -m scripts.lstep_calendar    # カレンダー予約取得のみ
```

### デバッグ（ブラウザ画面を表示）

`.env` で `HEADLESS=false` に設定するとブラウザが表示される。

## Windows タスクスケジューラ（本番運用）

```
プログラム: C:\path\to\.venv\Scripts\python.exe
引数:       -m scripts.main
開始:       C:\path\to\skillplus-automation
トリガー:   毎日 07:00
```
