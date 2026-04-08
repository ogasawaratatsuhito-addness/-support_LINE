"""設定値の読み込み。.env → 環境変数 → デフォルト値 の優先順位で解決する。"""

from pathlib import Path
from dotenv import load_dotenv
import os

PROJECT_ROOT = Path(__file__).resolve().parent.parent
load_dotenv(PROJECT_ROOT / ".env")


def _env(key: str, default: str = "") -> str:
    return os.getenv(key, default)


# ── Lステップ ──
LSTEP_ID = _env("LSTEP_ID")
LSTEP_PASSWORD = _env("LSTEP_PASSWORD")
LSTEP_LOGIN_URL = _env("LSTEP_LOGIN_URL", "https://manager.linestep.net/account/login")

# ── ailead ──
AILEAD_EMAIL = _env("AILEAD_EMAIL")
AILEAD_PASSWORD = _env("AILEAD_PASSWORD")
AILEAD_LOGIN_URL = _env("AILEAD_LOGIN_URL", "https://dashboard.ailead.app")

# ── OpenAI ──
OPENAI_API_KEY = _env("OPENAI_API_KEY")

# ── Google Sheets ──
SPREADSHEET_ID = _env(
    "SPREADSHEET_ID",
    "1OHcwXSTrCrHknv1CB_yrxGdqhtAQGTtTCLKsmWvqDW8",
)
AGGREGATION_SPREADSHEET_ID = _env(
    "AGGREGATION_SPREADSHEET_ID",
    "1VXyz4GEDfrFQPmZFR31Hdyv5YiHXE2jAjKOYn4PkbdQ",
)
GOOGLE_CREDENTIALS_PATH = Path(
    _env("GOOGLE_CREDENTIALS_PATH", str(PROJECT_ROOT / "credentials.json"))
)

# ── 顧客DBシート名（プラン→シート名） ──
PLAN_SHEET_MAP = {
    "SPS": "顧客DB_SPS",
    "STD": "顧客DB_STD",
    "ELT": "顧客DB_ELT",
    "PRM": "顧客DB_PRM",
}

HISTORY_SPREADSHEET_ID = _env(
    "HISTORY_SPREADSHEET_ID",
    "13SC9thSf1WR1cO1mJmPnCHb4_LmxwH0kNJNsIe9fXR4",
)
LINE_CSV_FOLDER_ID = _env("LINE_CSV_FOLDER_ID", "1IUQLVJ1G6poH0--KfnaoYom8Or26JDql")

HISTORY_SHEET_NAMES = {
    "SPS": "会話履歴_SPS",
    "STD": "会話履歴_STD",
    "ELT": "会話履歴_ELT",
    "PRM": "会話履歴_PRM",
}

CALENDAR_SHEET_NAME = "カレンダー予約"
SALES_SHEET_NAME = "営業_全面談合算シート"

# ── RAW予約シート（プラン別、加工なし） ──
RAW_RESERVATION_SHEETS = {
    "STD": "RAW_予約_STD",
    "PRM": "RAW_予約_PRM",
    "OTHER": "RAW_予約_その他",
}

# ── ビューシート（全プラン合算） ──
INTERVIEW_SHEET = "面談管理"
ORIENTATION_SHEET = "オリエンテーション"

# ── 実行設定 ──
HEADLESS = _env("HEADLESS", "true").lower() in ("true", "1", "yes")
DOWNLOAD_DIR = Path(_env("DOWNLOAD_DIR", str(PROJECT_ROOT / "data")))
LOG_DIR = Path(_env("LOG_DIR", str(PROJECT_ROOT / "logs")))

MAX_RETRIES = int(_env("MAX_RETRIES", "3"))
RETRY_DELAY_SEC = int(_env("RETRY_DELAY_SEC", "5"))
