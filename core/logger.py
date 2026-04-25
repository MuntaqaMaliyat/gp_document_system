import logging
from gp_document_system.config import LOG_DIR

LOG_FILE = LOG_DIR / "system.log"

logging.basicConfig(
    filename=str(LOG_FILE),
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s"
)

def log_info(msg: str):
    logging.info(msg)

def log_error(msg: str):
    logging.error(msg)
