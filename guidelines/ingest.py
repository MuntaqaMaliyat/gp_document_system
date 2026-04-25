import json
import re
from pathlib import Path
import fitz  # PyMuPDF

from settings import PDF_DIR, INDEX_DIR, PAGES_JSONL


def _clean_text(t: str) -> str:
    if not t:
        return ""
    # normalize whitespace
    t = t.replace("\u00a0", " ")
    t = re.sub(r"[ \t]+", " ", t)
    t = re.sub(r"\n{3,}", "\n\n", t)
    return t.strip()


def extract_pages_from_pdf(pdf_path: Path):
    doc = fitz.open(str(pdf_path))
    for i in range(doc.page_count):
        page = doc.load_page(i)

        # Main text extraction
        text = page.get_text("text")

        # Fallback: sometimes layout text works better
        if len(text.strip()) < 30:
            text = page.get_text("blocks")
            text = "\n".join([b[4] for b in text if len(b) >= 5])

        yield {
            "source_pdf": pdf_path.name,
            "page": i + 1,  # 1-based for humans
            "text": _clean_text(text),
        }
    doc.close()


def run_ingest():
    INDEX_DIR.mkdir(parents=True, exist_ok=True)

    # Remove old file to avoid duplicates
    if PAGES_JSONL.exists():
        PAGES_JSONL.unlink()

    pdf_files = sorted(PDF_DIR.glob("*.pdf"))
    if not pdf_files:
        raise FileNotFoundError(f"No PDFs found in: {PDF_DIR}")

    count_pages = 0
    with open(PAGES_JSONL, "w", encoding="utf-8") as f:
        for pdf in pdf_files:
            for page_obj in extract_pages_from_pdf(pdf):
                # Skip empty pages
                if not page_obj["text"]:
                    continue
                f.write(json.dumps(page_obj, ensure_ascii=False) + "\n")
                count_pages += 1

    print(f"[INGEST] Done. Extracted {count_pages} pages into {PAGES_JSONL}")


if __name__ == "__main__":
    run_ingest()
