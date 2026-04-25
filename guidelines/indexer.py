import json
import pickle
import re

from rank_bm25 import BM25Okapi

from settings import PAGES_JSONL, BM25_PICKLE, INDEX_DIR


def tokenize(text: str):
    """
    Tokenizer that works reasonably for BOTH English and Bengali:
    - splits on non-word boundaries, keeps Bengali unicode letters and digits
    """
    if not text:
        return []
    text = text.lower()
    # keep Bengali letters, English letters, digits
    parts = re.findall(r"[0-9a-z\u0980-\u09ff]+", text)
    return [p for p in parts if p.strip()]


def load_pages():
    pages = []
    with open(PAGES_JSONL, "r", encoding="utf-8") as f:
        for line in f:
            obj = json.loads(line)
            pages.append(obj)
    return pages


def run_index():
    if not PAGES_JSONL.exists():
        raise FileNotFoundError("Run ingest.py first. pages.jsonl not found.")

    INDEX_DIR.mkdir(parents=True, exist_ok=True)
    pages = load_pages()

    tokenized_corpus = [tokenize(p["text"]) for p in pages]
    bm25 = BM25Okapi(tokenized_corpus)

    payload = {
        "pages": pages,
        "bm25": bm25,
    }

    with open(BM25_PICKLE, "wb") as f:
        pickle.dump(payload, f)

    print(f"[INDEX] Done. BM25 index saved to {BM25_PICKLE}")
    print(f"[INDEX] Indexed pages: {len(pages)}")


if __name__ == "__main__":
    run_index()
