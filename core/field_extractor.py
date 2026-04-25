import re
from datetime import datetime

# Bengali digit translation
BN_TO_EN = str.maketrans("০১২৩৪৫৬৭৮৯", "0123456789")

BN_MONTH_MAP = {
    "জানুয়ারি": 1, "জানুয়ারি": 1,
    "ফেব্রুয়ারি": 2, "ফেব্রুয়ারি": 2,
    "মার্চ": 3,
    "এপ্রিল": 4,
    "মে": 5,
    "জুন": 6,
    "জুলাই": 7,
    "আগস্ট": 8,
    "সেপ্টেম্বর": 9,
    "অক্টোবর": 10,
    "নভেম্বর": 11,
    "ডিসেম্বর": 12,
}

EN_MONTH_MAP = {
    "january": 1, "february": 2, "march": 3, "april": 4,
    "may": 5, "june": 6, "july": 7, "august": 8,
    "september": 9, "october": 10, "november": 11, "december": 12,
}

# designation anchors for incoming issued-by block
BN_DESIG = ["উপ পরিচালক", "পরিচালক", "সহকারী পরিচালক", "উপ-পরিচালক", "চেয়ারম্যান", "কমিশনার"]
EN_DESIG = ["Director", "Deputy", "Manager", "Officer", "Head", "Chairman", "Commissioner"]

# words we do NOT want as names
BN_BAD = ["শর্ত", "সমূহ", "অনুমোদন", "বিষয়", "বিষয়", "সংযুক্ত", "প্রদান", "করতে", "পারবে"]
EN_BAD = ["Office", "Address", "Copy", "Encl", "Telephone", "Email", "Fax"]


def _lines(text: str) -> list[str]:
    return [l.strip() for l in text.split("\n") if l.strip()]


def _normalize_date(y: int, m: int, d: int) -> str | None:
    try:
        return datetime(y, m, d).strftime("%Y-%m-%d")
    except Exception:
        return None


def classify_letter(text: str) -> str:
    t = text.lower()
    # Outgoing markers (GP letter)
    if "attention" in t or "dear" in t or "yours sincerely" in t or "sincerely" in t or "Regards".lower() in t or "বরাবর" in t:
        return "outgoing"
    return "incoming"


# ---------------- Reference Number ----------------
def extract_reference_number(text: str) -> str | None:
    lines = _lines(text)

    # Outgoing: "No. .... Dated ..."
    for l in lines[:40]:
        m = re.search(r"\bNo\.\s*(.+?)(?:\s+Dated\b|$)", l, re.IGNORECASE)
        if m:
            return m.group(1).strip()

    # Incoming BTRC: digit-dot pattern (Bangla/English digits)
    m = re.search(r"([0-9০-৯]{2,}\.[0-9০-৯\.]{10,})", text)
    if m:
        return m.group(1).strip()

    # keyword fallback
    for l in lines[:60]:
        if any(k in l for k in ["স্মারক", "সারক", "স্মারক নং", "স্মারক নম্বর", "Reference", "Ref", "Memo"]):
            if ":" in l:
                return l.split(":", 1)[1].strip()
            return l.strip()

    return None


# ---------------- Tracking Number (Outgoing only) ----------------
def extract_tracking_number(text: str) -> str | None:
    """
    Expected from your screenshot:
    'ট্র্যাকিং নম্বরঃ ১৪৯'
    """
    # Strong Bengali pattern
    m = re.search(r"ট্র্যাকিং\s*নম্বর[:ঃ]?\s*([০-৯]{1,6})", text)
    if m:
        return m.group(1).strip()

    # Alternative Bengali words
    m = re.search(r"(ট্র্যাকিং|ইউনিক\s*আইডি|আইডি)[:ঃ]?\s*([০-৯]{1,10})", text)
    if m:
        return m.group(2).strip()

    # English keyword fallback
    m = re.search(r"(Tracking\s*No\.?|Tracking\s*Number|Unique\s*ID|ID)\s*[:\-]?\s*([A-Za-z0-9\-/_.]+)", text, re.IGNORECASE)
    if m:
        return m.group(2).strip()

    return None


# ---------------- Date (ONLY date; normalized) ----------------
def extract_date(text: str) -> str | None:
    lines = _lines(text)

    # English: Dated 03 November 2025
    for l in lines[:80]:
        m = re.search(r"\bDated\s+(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})\b", l, re.IGNORECASE)
        if m:
            d = int(m.group(1))
            mon = EN_MONTH_MAP.get(m.group(2).lower())
            y = int(m.group(3))
            if mon:
                return _normalize_date(y, mon, d)

    # Bengali: ৩১ ডিসেম্বর ২০২৪ (find anywhere)
    m = re.search(r"([০-৯]{1,2})\s+([^\s]+)\s+([০-৯]{4})", text)
    if m and m.group(2) in BN_MONTH_MAP:
        d = int(m.group(1).translate(BN_TO_EN))
        y = int(m.group(3).translate(BN_TO_EN))
        mon = BN_MONTH_MAP[m.group(2)]
        return _normalize_date(y, mon, d)

    # Numeric: dd/mm/yyyy or dd-mm-yyyy
    m = re.search(r"\b(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})\b", text)
    if m:
        d = int(m.group(1))
        mo = int(m.group(2))
        y = int(m.group(3))
        if y < 100:
            y += 2000
        return _normalize_date(y, mo, d)

    return None


# ---------------- Subject ----------------
def extract_subject(text: str) -> str | None:
    lines = _lines(text)
    for i, l in enumerate(lines):
        if re.search(r"\bSubject\b", l, re.IGNORECASE) or "বিষয়" in l or "বিষয়" in l:
            if ":" in l:
                val = l.split(":", 1)[1].strip()
                if val:
                    return val
            if i + 1 < len(lines):
                return lines[i + 1].strip()
    return None


# ---------------- Attention (Outgoing) ----------------
def extract_attention(text: str) -> str | None:
    lines = _lines(text)
    for l in lines[:80]:
        m = re.search(r"\bAttention\b\s*:?\s*(.+)$", l, re.IGNORECASE)
        if m:
            return m.group(1).strip()
        if "বরাবর" in l:
            return l.split(":", 1)[1].strip() if ":" in l else l.strip()
    return None


# ---------------- Name-only extraction ----------------
def _is_probable_bengali_name(line: str) -> bool:
    if re.search(r"[0-9০-৯]", line):
        return False
    if any(b in line for b in BN_BAD):
        return False
    # Bengali letters
    if re.search(r"[অ-ঔক-হড়ঢ়য়ৎংঃঁ]", line):
        # avoid long sentences
        if len(line.split()) <= 5:
            return True
    return False


def _extract_bengali_names(block_lines: list[str]) -> list[str]:
    names = []
    for l in block_lines:
        l = l.strip(" ,:-")
        if _is_probable_bengali_name(l):
            names.append(l)
    out = []
    for n in names:
        if n not in out:
            out.append(n)
    return out


def _extract_english_names(block_lines: list[str]) -> list[str]:
    names = []
    for l in block_lines:
        if any(b.lower() in l.lower() for b in EN_BAD):
            continue
        # Candidate: two+ capitalized words
        cands = re.findall(r"\b([A-Z][a-z]+(?:\s+[A-Z][a-z]+){1,3})\b", l)
        for c in cands:
            # avoid titles in the name itself
            if any(t in c.lower() for t in ["director", "manager", "officer", "head"]):
                continue
            names.append(c.strip())
    out = []
    for n in names:
        if n not in out:
            out.append(n)
    return out


def extract_issued_by_names_only(text: str) -> str | None:
    """
    Incoming: name is usually above the designation line near bottom.
    Return only name(s), max 2, comma-separated.
    """
    lines = _lines(text)
    tail = lines[-60:]

    candidates = []

    for i, l in enumerate(tail):
        if any(d in l for d in BN_DESIG) or any(d.lower() in l.lower() for d in EN_DESIG):
            # name often 1-2 lines above designation
            for j in [i-1, i-2]:
                if 0 <= j < len(tail):
                    candidates.append(tail[j])

    bn = _extract_bengali_names(candidates)
    en = _extract_english_names(candidates)

    names = bn + en
    if not names:
        # fallback: last 10 lines, name-like lines only
        bn2 = _extract_bengali_names(tail[-15:])
        en2 = _extract_english_names(tail[-15:])
        names = bn2 + en2

    if not names:
        return None
    return ", ".join(names[:2])


def extract_sign_names_only(text: str) -> str | None:
    """
    Outgoing: name(s) appear after Sincerely/Regards block.
    Return only person name(s), max 2.
    """
    lines = _lines(text)

    start = None
    for i, l in enumerate(lines):
        if re.search(r"(Sincerely yours|Yours sincerely|Regards)", l, re.IGNORECASE):
            start = i + 1
            break

    block = lines[start:start + 15] if start is not None else lines[-25:]

    en = _extract_english_names(block)
    bn = _extract_bengali_names(block)

    names = en + bn
    if not names:
        return None
    return ", ".join(names[:2])


# ---------------- Master ----------------
def extract_all(text: str) -> dict:
    letter_type = classify_letter(text)

    data = {
        "letter_type": letter_type,
        "reference_number": extract_reference_number(text),
        "subject": extract_subject(text),
        "date": extract_date(text),
        "issued_by": None,
        "attention": None,
        "sign": None,
        "tracking_number": ""
    }

    if letter_type == "incoming":
        data["issued_by"] = extract_issued_by_names_only(text)
        # incoming tracking is ALWAYS blank
        data["tracking_number"] = ""
    else:
        data["attention"] = extract_attention(text)
        data["sign"] = extract_sign_names_only(text)
        data["tracking_number"] = extract_tracking_number(text) or ""

    return data
