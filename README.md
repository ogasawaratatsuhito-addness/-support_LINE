# サポートLINE自動返信システム

スキルプラスのサポートLINEに届くメッセージに対して、AI回答案を自動生成し、スタッフの返信業務を効率化するシステム。

## できること

- LINE メッセージを自動受信 → スプレッドシートにリアルタイム記録
- AI が回答案を自動生成（解約・支払い等は自動で色付け・緊急通知）
- チェックボックス1つで LINE に自動送信
- 担当者割り当て・引き継ぎ・ダッシュボードを自動管理
- Cursor から「〇〇さんに返信して」で会話履歴を見ながら返信

---

## セットアップ（2ステップで完了）

### 1. credentials.json を受け取る

管理者（小笠原）から `credentials.json` を1つ受け取る。これだけ。

### 2. セットアップを実行

```bash
git clone <リポジトリURL>
cd サポートLINE自動返信用
./setup.sh /path/to/credentials.json
```

自動で以下が全部行われます：
- Python 環境構築（venv + パッケージ）
- 認証情報の配置
- `.env` の自動生成
- Google Sheets への接続テスト
- 使い方ガイドシートの作成

完了したらすぐ使えます。

### GAS コードのデプロイ（管理者のみ）

スプレッドシート → 拡張機能 → Apps Script で以下のファイルを更新：

`config.gs` `main.gs` `sheetUtils.gs` `masterSync.gs` `CursorBridge.gs`

---

## 日常の使い方

### スプレッドシートのメニューから

| 操作 | メニュー |
|---|---|
| 朝の準備（シート作成+AI生成） | ⚡ サポート → ☀️ 朝の準備 |
| シートを整備 | ⚡ サポート → 🔄 シートをリフレッシュ |
| 明日のシートを準備 | サポート対応 → 📅 明日の返信シートを作成 |
| ダッシュボード更新 | サポート対応 → 📊 ダッシュボード更新 |

### Cursor から

```
# 未返信を確認
「未返信を確認」

# 特定の顧客に返信
「田中さんに返信して」

# 当日のシートを作成
「当日分のシートを作成して」
```

### Python コマンドから

```bash
cd skillplus-automation

# 当日のシートを作成
python scripts/create_daily_sheet_today.py

# 明日のシートを作成
python scripts/create_daily_sheet_today.py --date 2026/04/11

# 使い方ガイドを再作成
python scripts/create_help_sheet.py
```

---

## 日別シートのレイアウト（14列）

| 列 | ヘッダー | 操作 |
|---|---|---|
| A | 担当者 | プルダウンで選択 |
| B | 引き継ぎ | 引き継ぎ先を選択 |
| C | プロダクト | 自動（SPS/STD/ELT/PRM） |
| D | userId | 自動（非表示） |
| E | 時間 | 自動 |
| F | 本名 | 自動 |
| G | LINE名 | 自動（クリックでLステップ画面） |
| H | 問い合わせ | 自動 |
| I | 意図/緊急度 | 自動（手動書き換えでAI再生成） |
| J | AI案 | 自動 |
| **K** | **返信入力** | **ここに返信を書く** |
| **L** | **一時返信** | **☐ チェック → 「見たよ」マーク** |
| **M** | **済み** | **☐ チェック → LINE自動送信** |
| N | メモ | 社内メモ（送信履歴自動追記） |

### 返信の3ステップ

1. **H列**（問い合わせ）を読む → **J列**（AI案）を参考にする
2. **K列**に返信文を入力
3. **M列**にチェック → LINE に自動送信！

---

## ファイル構成

```
├── *.gs                         # GAS（Google Apps Script）コード
│   ├── config.gs                # 列定数・設定
│   ├── main.gs                  # メニュー・Webhook・シート作成・ダッシュボード
│   ├── sheetUtils.gs            # シート操作・ソート・互換性ヘルパー
│   ├── messageProcessor.gs      # メッセージ分類・AI一括生成
│   ├── aiGenerator.gs           # OpenAI API呼び出し
│   ├── masterSync.gs            # userIdマスタ同期
│   ├── CursorBridge.gs          # Cursor連携
│   └── ...                      # その他
│
├── skillplus-automation/        # Python 自動化
│   ├── scripts/
│   │   ├── create_daily_sheet_today.py  # 日別シート作成
│   │   ├── create_help_sheet.py         # 使い方ガイド作成
│   │   ├── reply_with_context.py        # 会話履歴つき返信
│   │   └── ...
│   ├── config/settings.py       # 設定
│   ├── utils/google_sheets.py   # Google Sheets API
│   └── requirements.txt         # Python依存パッケージ
│
├── HANDOFF.md                   # 詳細引き継ぎドキュメント
├── .env.example                 # 環境変数テンプレート
└── .gitignore
```

---

## 関連ドキュメント

| ドキュメント | 内容 |
|---|---|
| `HANDOFF.md` | システム全体の詳細（アーキテクチャ・トラブルシュート） |
| `📖 使い方ガイド`（シート内） | スタッフ向け操作ガイド |
| `.env.example` | 環境変数テンプレート |
