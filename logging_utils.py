import os
import logging
from datetime import datetime


LOG_DIR = os.path.join(os.path.dirname(__file__), "logs")


def setup_logging(prefix: str = "aldur_mvp") -> str:
    os.makedirs(LOG_DIR, exist_ok=True)
    log_path = os.path.join(LOG_DIR, f"{prefix}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log")
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        handlers=[
            logging.FileHandler(log_path, encoding="utf-8"),
            logging.StreamHandler(),
        ],
    )
    logging.info("Logging initialized: %s", log_path)
    return log_path


def get_latest_log_path() -> str:
    os.makedirs(LOG_DIR, exist_ok=True)
    candidates = [os.path.join(LOG_DIR, f) for f in os.listdir(LOG_DIR) if f.endswith(".log")]
    if not candidates:
        return ""
    return max(candidates, key=lambda p: os.stat(p).st_mtime)


