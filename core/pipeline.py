from pathlib import Path
import shutil
from datetime import datetime

from gp_document_system.config import INCOMING_STORE, OUTGOING_STORE
from gp_document_system.core.ocr_engine import extract_text
from gp_document_system.core.field_extractor import extract_all
from gp_document_system.core.excel_db import append_record
from gp_document_system.core.logger import log_info, log_error

# ✅ Step 3B: Bangla-aware issue date extractor
from gp_document_system.core.extractors.date_extractor import extract_issue_date


def store_original_file(original_path: Path, letter_type: str) -> Path:
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    safe_name = f"{ts}_{original_path.name}"
    target_dir = INCOMING_STORE if letter_type == "incoming" else OUTGOING_STORE
    target_path = target_dir / safe_name
    shutil.copy2(original_path, target_path)
    return target_path


def _apply_date_fix(record: dict, ocr_text: str) -> dict:
    """
    Priority rule:
      - always prefer date from extract_issue_date() because it handles Bangla dates
      - override record date fields if extractor returns something
    """
    raw_date, norm_date = extract_issue_date(ocr_text)

    if raw_date:
        # Your system likely uses one of these keys; we set both safely.
        record["date"] = raw_date
        record["Date"] = raw_date

        # Optional: keep normalized if you want later (won't break anything)
        record["date_normalized"] = norm_date or ""
        record["Date_Normalized"] = norm_date or ""

    return record


def process_letter_file(file_path: Path) -> dict:
    try:
        log_info(f"Started processing: {file_path}")

        # 1) OCR
        text = extract_text(file_path)

        # 2) Extract fields (existing logic)
        record = extract_all(text)

        # ✅ 3) Fix date accuracy (especially Bangla incoming)
        record = _apply_date_fix(record, text)

        # 4) Store original file
        stored_path = store_original_file(file_path, record["letter_type"])

        # 5) Append to Excel DB
        append_record(record, stored_path)

        log_info(f"Success: {file_path} -> {record['letter_type']} stored at {stored_path}")
        return {"ok": True, "record": record, "stored_path": str(stored_path)}

    except Exception as e:
        log_error(f"Failed: {file_path} error={str(e)}")
        return {"ok": False, "error": str(e)}
