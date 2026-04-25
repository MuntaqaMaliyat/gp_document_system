from pathlib import Path

# Base = ...\gp_document_system\guidelines
BASE_DIR = Path(__file__).resolve().parent

PDF_DIR = BASE_DIR / "pdfs"
INDEX_DIR = BASE_DIR / "index"
EXPORTS_DIR = BASE_DIR / "exports"

# Index files
PAGES_JSONL = INDEX_DIR / "pages.jsonl"     # extracted pages (one json per line)
BM25_PICKLE = INDEX_DIR / "bm25.pkl"        # bm25 model + metadata

# Search controls
TOP_K = 5                 # how many passages to retrieve
SNIPPET_CHARS = 650       # evidence length shown
MIN_SCORE_TO_ANSWER = 0.05
