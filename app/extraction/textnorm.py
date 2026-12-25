"""
Text / number normalization utilities shared by every bank adapter.

Persian/Arabic text in PDFs often comes out in visual (reversed) order with
Arabic presentation forms, so we normalize with NFKC and reverse when needed.
"""

from __future__ import annotations

import re
import unicodedata

_ARABIC_RE = re.compile(r"[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uF900-\uFDFF\uFB50-\uFDFF\uFE70-\uFEFF]")
_DIGITS_MAP = str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "0123456789" * 2)


def normalize_digits(s: str) -> str:
    return s.translate(_DIGITS_MAP)


def has_arabic(s: str) -> bool:
    return bool(_ARABIC_RE.search(s))


def decode_rtl_line(line: str) -> str:
    """
    Decode a single line of Persian/Arabic text.

    - NFKC normalizes presentation forms.
    - Arabic digits → Latin digits.
    - Pure Persian lines are reversed (they come out in visual order).
    - Mixed lines (numbers + Persian, e.g. "۱۴۰۵/۰۹/۱۲" with Latin digits)
      are left as-is with only digit normalization.
    """
    line = unicodedata.normalize("NFKC", line)
    line = normalize_digits(line)
    if has_arabic(line) and not re.search(r"\d", line):
        line = line[::-1]
    elif has_arabic(line):
        # mixed Persian + digits: reverse only the Persian runs,
        # leaving digit runs as-is
        parts = re.split(r"([\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uF900-\uFDFF\uFB50-\uFDFF\uFE70-\uFEFF]+)", line)
        new = []
        for part in parts:
            if has_arabic(part):
                new.append(part[::-1])
            else:
                new.append(part)
        line = "".join(new)
    return line.strip()


def decode_cell(cell: str | None) -> str:
    """
    Decode a multi-line table cell to a single line of clean text.
    """
    if cell is None:
        return ""
    lines = cell.splitlines()
    decoded = [decode_rtl_line(l) for l in lines]
    # Numeric-like cells (amounts, codes) must be joined without space
    all_num = all(re.fullmatch(r"[\s\d,.\-_/:]*", d or "") for d in decoded)
    if all_num:
        joined = "".join(d for d in decoded if d)
    else:
        joined = " ".join(d for d in decoded if d)
    return joined.strip()


def number_from_cell(cell: str | None) -> int | None:
    """
    Extract a numeric amount from a cell.

    Strips commas / spaces, converts Persian digits, and tolerates
    wrapped lines (e.g. "60,000,00\n0,000" → 60000000000).
    Returns an int or None.
    """
    if cell is None:
        return None
    s = normalize_digits(decode_cell(cell))
    s = s.replace(",", "").replace(" ", "").replace("\u200f", "").replace("\u200e", "")
    s = re.sub(r"[^\d-]", "", s)
    if not s:
        return None
    try:
        return int(s)
    except ValueError:
        return None


def clean_amount(cell) -> int | None:
    """Near-alias kept for readability at call sites."""
    return number_from_cell(cell)


def looks_like_amount_cell(cell: str | None) -> bool:
    return bool(cell and re.search(r"\d", normalize_digits(decode_cell(cell))))


def clean_text(cell: str | None) -> str:
    """Decode a text cell: Arabic digits → Latin, RTL reversal, single line."""
    return normalize_digits(decode_cell(cell))


def join_amount_lines(lines) -> int | None:
    """
    Join a cell whose digits were split across multiple lines.

    Numbers like "60,000,00\n0,000" arrive as two lines; the intended
    number is "60,000,000,000" — 99% of the time the split is at a
    three-digit boundary. We strip everything non-numeric and join.
    """
    all_digits = []
    for line in lines:
        if line is None:
            continue
        s = normalize_digits(decode_cell(line))
        s = re.sub(r"[^\d-]", "", s)
        all_digits.append(s)
    s = "".join(all_digits)
    if not s:
        return None
    try:
        return int(s)
    except ValueError:
        return None


def fmt_amount(n: int | None) -> str:
    """Display-safe amount string with Persian separators — kept Latin for files."""
    if n is None:
        return ""
    return f"{int(n):,}"


def amount_center_align(s) -> str:
    return str(s)


def dedupe_line_text(text):
    """Drop blank lines, strip each, and rejoin with a single space."""
    if not text:
        return ""
    return " ".join(normalize_digits(decode_rtl_line(l)) for l in text.splitlines() if l.strip())
