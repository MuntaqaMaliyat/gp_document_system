import re
from typing import Optional, Tuple

# Bangla digit -> English digit
BN2EN = str.maketrans({
    "০": "0", "১": "1", "২": "2", "৩": "3", "৪": "4",
    "৫": "5", "৬": "6", "৭": "7", "৮": "8", "৯": "9",
})

BN_MONTHS = [
    "জানুয়ারি", "জানুয়ারি",
    "ফেব্রুয়ারি", "ফেব্রুয়ারি",
    "মার্চ",
    "এপ্রিল",
    "মে",
    "জুন",
    "জুলাই",
    "আগস্ট",
    "সেপ্টেম্বর",
    "অক্টোবর",
    "নভেম্বর",
    "ডিসেম্বর",
]

EN_MONTHS = [
    "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December"
]

BN_DATE_KEYS = ["তারিখ", "তারিখঃ", "তারিখ:"]

# Numeric date
RE_NUMERIC_DATE = re.compile(r"(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})")

# Bangla long date
RE_BN_LONG_DATE = re.compile(
    rf"([০-৯0-9]{{1,2}})\s*({'|'.join(BN_MONTHS)})\s*([০-৯0-9]{{4}})"
)

# English long date
RE_EN_LONG_DATE = re.compile(
    rf"(\d{{1,2}})\s*({'|'.join(EN_MONTHS)})\s*(\d{{4}})",
    flags=re.IGNORECASE
)


def extract_issue_date(text: str) -> Tuple[Optional[str], Optional[str]]:
    """
    Special tuned for BTRC incoming letters.
    Priority:
      1) Top-right Bangla Gregorian date line containing 'খ্রিস্টাব্দ'
      2) Line with 'তারিখ' + Gregorian Bangla date
      3) Fallback generic scanning
    """

    if not text:
        return None, None

    lines = [l.strip() for l in text.splitlines() if l.strip()]

    # -----------------------------
    # STEP 1 — HARD PRIORITY (BTRC incoming style)
    # Look in top 12 lines for Gregorian Bangla date (contains খ্রিস্টাব্দ)
    # -----------------------------
    for line in lines[:12]:
        if "খ্রিস্টাব্দ" in line:
            raw = _extract_any_date_from_line(line)
            if raw:
                return raw, normalize_date_best_effort(raw)

    # -----------------------------
    # STEP 2 — Look for "তারিখ" lines (Bangla keyword)
    # Prefer Gregorian (not বঙ্গাব্দ)
    # -----------------------------
    for i, line in enumerate(lines[:20]):
        if any(k in line for k in BN_DATE_KEYS):
            # Check same line and next line (often date is in next line)
            candidates = []
            candidates += _extract_candidates_from_line(line)

            if i + 1 < len(lines):
                candidates += _extract_candidates_from_line(lines[i + 1])

            # Prefer Gregorian (contains month + not বঙ্গাব্দ)
            for c in candidates:
                if "বঙ্গাব্দ" not in c:
                    return c, normalize_date_best_effort(c)

    # -----------------------------
    # STEP 3 — Generic top scan (fallback)
    # -----------------------------
    for line in lines[:40]:
        cands = _extract_candidates_from_line(line)
        if cands:
            # Again prefer Gregorian
            for c in cands:
                if "বঙ্গাব্দ" not in c:
                    return c, normalize_date_best_effort(c)

            return cands[0], normalize_date_best_effort(cands[0])

    return None, None


# ---------------- HELPERS ----------------

def _extract_candidates_from_line(line: str):
    out = []

    # numeric
    tmp = line.translate(BN2EN)
    for m in RE_NUMERIC_DATE.finditer(tmp):
        out.append(m.group(0))

    # bangla long
    for m in RE_BN_LONG_DATE.finditer(line):
        out.append(m.group(0))

    # english long
    for m in RE_EN_LONG_DATE.finditer(line):
        out.append(m.group(0))

    return out


def _extract_any_date_from_line(line: str):
    cands = _extract_candidates_from_line(line)
    return cands[0] if cands else None


def normalize_date_best_effort(raw_date: str) -> Optional[str]:
    if not raw_date:
        return None

    s = raw_date.strip()

    # numeric
    s_num = s.translate(BN2EN)
    m = RE_NUMERIC_DATE.search(s_num)
    if m:
        d, mth, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if y < 100:
            y += 2000
        return f"{y:04d}-{mth:02d}-{d:02d}"

    # bangla long
    m = RE_BN_LONG_DATE.search(s)
    if m:
        dd = int(m.group(1).translate(BN2EN))
        mon = m.group(2)
        yy = int(m.group(3).translate(BN2EN))

        mon_map = {
            "জানুয়ারি": 1, "জানুয়ারি": 1,
            "ফেব্রুয়ারি": 2, "ফেব্রুয়ারি": 2,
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

        mo = mon_map.get(mon)
        if mo:
            return f"{yy:04d}-{mo:02d}-{dd:02d}"

    # english long
    m = RE_EN_LONG_DATE.search(s)
    if m:
        dd = int(m.group(1))
        mon = m.group(2).lower()
        yy = int(m.group(3))

        mon_map = {
            "january": 1, "february": 2, "march": 3, "april": 4,
            "may": 5, "june": 6, "july": 7, "august": 8,
            "september": 9, "october": 10, "november": 11, "december": 12
        }

        mo = mon_map.get(mon)
        if mo:
            return f"{yy:04d}-{mo:02d}-{dd:02d}"

    return None
