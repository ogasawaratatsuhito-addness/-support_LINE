"""ロギング設定。コンソール + ファイル（日付ローテーション）の二重出力。"""

import logging
from logging.handlers import TimedRotatingFileHandler
from datetime import datetime
from config.settings import LOG_DIR

LOG_DIR.mkdir(parents=True, exist_ok=True)

_FMT = "%(asctime)s [%(levelname)s] %(name)s: %(message)s"
_DATE_FMT = "%Y-%m-%d %H:%M:%S"


def get_logger(name: str) -> logging.Logger:
    logger = logging.getLogger(name)
    if logger.handlers:
        return logger

    logger.setLevel(logging.DEBUG)

    console = logging.StreamHandler()
    console.setLevel(logging.INFO)
    console.setFormatter(logging.Formatter(_FMT, datefmt=_DATE_FMT))
    logger.addHandler(console)

    log_file = LOG_DIR / f"{datetime.now():%Y-%m-%d}.log"
    file_handler = TimedRotatingFileHandler(
        log_file, when="midnight", backupCount=30, encoding="utf-8"
    )
    file_handler.setLevel(logging.DEBUG)
    file_handler.setFormatter(logging.Formatter(_FMT, datefmt=_DATE_FMT))
    logger.addHandler(file_handler)

    return logger
