import pickle
from dataclasses import dataclass
from typing import List, Dict
import re

from rapidfuzz import fuzz

from settings import BM25_PICKLE, TOP_K, SNIPPET_CHARS, MIN_SCORE_TO_ANSWER
from indexer import tokenize
from validator import decide_answer


@dataclass
class BotResult:
    answer: str
    evidence: List[Dict]


def _make_snippet(text: str, query: str, max_chars: int = 650) -> str:
    """
    Try to show the most relevant part near query keywords.
    """
    if not text:
        return ""

    # Pick best window around a matched keyword (works for Bangla/English tokens)
    q_tokens = tokenize(query)
    if not q_tokens:
        return text[:max_chars]

    lower = text.lower()
    best_pos = None
    for tok in q_tokens:
        pos = lower.find(tok)
        if pos != -1:
            best_pos = pos
            break

    if best_pos is None:
        return text[:max_chars]

    start = max(0, best_pos - max_chars // 3)
    end = min(len(text), start + max_chars)
    return text[start:end].strip()


class RegulatoryExpertBot:
    def __init__(self):
        if not BM25_PICKLE.exists():
            raise FileNotFoundError("Index not found. Run ingest.py then indexer.py first.")
        with open(BM25_PICKLE, "rb") as f:
            payload = pickle.load(f)

        self.pages = payload["pages"]
        self.bm25 = payload["bm25"]

    def search(self, query: str, top_k: int = TOP_K):
        q_tokens = tokenize(query)
        scores = self.bm25.get_scores(q_tokens)

        # Build scored list
        scored = []
        for i, s in enumerate(scores):
            if s <= 0:
                continue
            p = self.pages[i]
            scored.append({
                "score": float(s),
                "source_pdf": p["source_pdf"],
                "page": p["page"],
                "text": p["text"],
            })

        # Sort by BM25 score
        scored.sort(key=lambda x: x["score"], reverse=True)

        # Add a fuzzy rerank bonus (helps OCR noise + mixed scripts)
        for item in scored[: top_k * 3]:
            snippet = item["text"][:1500]
            bonus = fuzz.partial_ratio(query.lower(), snippet.lower()) / 100.0
            item["score"] = item["score"] * (1.0 + 0.25 * bonus)

        scored.sort(key=lambda x: x["score"], reverse=True)
        return scored[:top_k]

    def answer(self, query: str) -> BotResult:
        results = self.search(query, TOP_K)
        ok, msg = decide_answer(results, MIN_SCORE_TO_ANSWER)
        if not ok:
            return BotResult(
                answer=msg,
                evidence=[]
            )

        # Answer strategy (simple + honest):
        # - We return the top snippet as "raw output" evidence.
        # - Keep it in the same language as the PDF text.
        best = results[0]
        snippet = _make_snippet(best["text"], query, SNIPPET_CHARS)

        guideline = best["source_pdf"]

        answer = (
            f"Guideline: {guideline}\n"
            f"Page: {best['page']}\n\n"
            f"{snippet}"
        )


        evidence = []
        for r in results:
            evidence.append({
                "pdf": r["source_pdf"],
                "page": r["page"],
                "score": round(r["score"], 4),
                "snippet": _make_snippet(r["text"], query, 420),
            })

        return BotResult(answer=answer, evidence=evidence)


if __name__ == "__main__":
    bot = RegulatoryExpertBot()
    while True:
        q = input("\nYou: ").strip()
        if q.lower() in ("exit", "quit"):
            break
        out = bot.answer(q)
        print("\nRegulatory Expert:\n")
        print(out.answer)
        if out.evidence:
            print("\n--- Evidence (top matches) ---")
            for e in out.evidence:
                print(f"- Page {e['page']} | score={e['score']}: {e['snippet'][:200]} ...")
