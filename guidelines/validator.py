def decide_answer(results, min_score=0.05):
    """
    results: list of dicts with keys: score, page, text, source_pdf
    """
    if not results:
        return False, "No relevant section found in the guideline PDF."

    best = results[0]
    if best["score"] < min_score:
        return False, "The guideline PDF does not clearly mention this (based on the extracted text)."

    return True, ""
