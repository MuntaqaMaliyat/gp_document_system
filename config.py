from pathlib import Path

ROOT_DIR = Path(r"D:\gp_document_system")

# Storage locations
INCOMING_STORE = ROOT_DIR / "data" / "letters" / "incoming"
OUTGOING_STORE = ROOT_DIR / "data" / "letters" / "outgoing"
EXCEL_DIR = ROOT_DIR / "data" / "excel"
LOG_DIR = ROOT_DIR / "logs"

# Database file
DB_XLSX = EXCEL_DIR / "letters_database.xlsx"

# Tesseract setup
TESSERACT_PATH = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
OCR_LANGUAGES = "eng+ben"
OCR_CONFIG = "--oem 3 --psm 6 -c preserve_interword_spaces=1"

# Ensure folders exist
for p in [INCOMING_STORE, OUTGOING_STORE, EXCEL_DIR, LOG_DIR]:
    p.mkdir(parents=True, exist_ok=True)
