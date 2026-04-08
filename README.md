# サポートLINE自動返信システム

スキルプラス（アドネス運営オンラインスクール）のサポートLINEに届く受講生メッセージに対し、AI回答案を自動生成してスタッフの返信業務を効率化するシステム。

## 処理フロー

```
受講生がLINEメッセージ送信
  → Lステップ → GAS doPost（Webhook受信）
  → メッセージ分類（10カテゴリ）＋ 色付け
  → OpenAI APIでAI回答案を自動生成
  → スタッフが確認・修正 → チェックで LINE自動送信
```

## ディレクトリ構成

```
.
├── main.gs                  # メニュー、Webhook受信(doPost)、日別シート作成、LINE送信
├── config.gs                # 設定定数、システムプロンプト
├── messageProcessor.gs      # メッセージ分類（10カテゴリ）、テンプレ回答、AI一括生成
├── aiGenerator.gs           # OpenAI API呼び出し（分類→回答の2ステップ）
├── sheetUtils.gs            # シート操作ユーティリティ、顧客DB検索、解約通知
├── knowledgeBase.gs         # ナレッジ検索（FAQ/受講生サイト等）
├── knowledgeData.gs         # ナレッジデータ本体
├── masterSync.gs            # userIdマスタ同期
├── historyManager.gs        # 会話履歴管理
├── lineHistoryImporter.gs   # LINE会話履歴のインポート
├── customerImporter.gs      # 顧客一括インポート
├── interviewProcessor.gs    # 面談記録処理
├── dbSync.gs                # DB同期
├── archiver.gs              # 古いシートのアーカイブ
├── improvementLogger.gs     # 改善ログ
├── notifier.gs              # 通知機能
├── CursorBridge.gs          # Cursor連携ブリッジ
│
├── cloud-function-whisper/  # Cloud Functions（音声文字起こし）
│   ├── Dockerfile
│   ├── main.py
│   └── requirements.txt
│
├── skillplus-automation/    # Python業務自動化（Lステップ CSV取得等）
│   ├── scripts/             # 各種自動化スクリプト
│   ├── config/              # 設定
│   ├── utils/               # ユーティリティ
│   └── README.md            # セットアップ手順
│
├── *.py                     # スタンドアロンPythonスクリプト
├── .env.example             # 環境変数テンプレート
├── HANDOFF.md               # 詳細引き継ぎドキュメント
├── セットアップ手順.md       # GAS初期セットアップ手順
└── 運用ガイド.md             # 日常運用ガイド
```

## セットアップ

### 1. 環境変数

```bash
cp .env.example .env
# .env に各種APIキー・トークンを設定
```

### 2. GAS（Google Apps Script）

GASファイル（`*.gs`）はスプレッドシートに紐づくスクリプトエディタで管理。
CursorBridge.gs を使用してローカルと同期可能。

### 3. Python（skillplus-automation）

```bash
cd skillplus-automation
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
playwright install chromium
```

詳細は `skillplus-automation/README.md` を参照。

## 関連ドキュメント

| ドキュメント | 内容 |
|---|---|
| `HANDOFF.md` | システム全体の詳細引き継ぎ（アーキテクチャ・トラブルシューティング含む） |
| `セットアップ手順.md` | GAS初期セットアップの手順書 |
| `運用ガイド.md` | 日常運用のフロー・注意点 |
| `skillplus-automation/README.md` | Python自動化のセットアップ・実行方法 |
