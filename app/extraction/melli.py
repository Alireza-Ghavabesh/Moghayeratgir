"""
بانک ملت adapter.

Layout (single-page statement, 12 columns):
    مانده | بستانکار مبلغ گردش | بدهکار مبلغ گردش | شرح | واریز کننده/ذینفع |
    شماره سریال | شناسه واریز | کد حسابگری | شعبه | زمان | تاریخ | ردیف
(visual order right→left).

Header row identified by the presence of «ردیف» and «مانده» in the same row.
"""

from __future__ import annotations

import re

import pdfplumber

from app.extraction.base import BankAdapter, BankResult
from app.extraction.textnorm import decode_cell, normalize_digits, number_from_cell

# column key -> (index-in-extraction, keywords in header)
COLUMNS = [
    ("balance",      0, ["مانده"]),
    ("credit",       1, ["بستانکار"]),
    ("debit",        2, ["بدهکار"]),
    ("description",  3, ["شرح"]),
    ("beneficiary",  4, ["واریز"]),
    ("serial",       5, ["شماره سریال", "سریال"]),
    ("deposit_ref",  6, ["شناسه واریز"]),
    ("account_code", 7, ["حسابگری"]),
    ("branch",       8, ["شعبه"]),
    ("time",         9, ["زمان"]),
    ("date",         10, ["تاریخ"]),
    ("row_no",       11, ["ردیف"]),
]
COLUMN_LABELS_FA = {
    "row_no": "ردیف",
    "date": "تاریخ",
    "time": "زمان",
    "branch": "شعبه",
    "account_code": "کد حسابگری",
    "deposit_ref": "شناسه واریز",
    "serial": "شماره سریال",
    "beneficiary": "واریزکننده/ذینفع",
    "description": "شرح",
    "debit": "بدهکار مبلغ گردش",
    "credit": "بستانکار مبلغ گردش",
    "balance": "مانده",
}


def _find_header_row(table):
    """Header row = first row with many Persian cells and NO Jalali date."""
    for i, row in enumerate(table):
        if row is None:
            continue
        cells = [normalize_digits(decode_cell(c)) for c in row if c]
        if not cells:
            continue
        from app.extraction.textnorm import has_arabic
        persian = sum(1 for c in cells if has_arabic(c))
        text = " ".join(cells)
        if persian >= 6 and not re.search(r"\d{4}/\d{2}/\d{2}", text):
            return i
    return None


def _is_data_row(row):
    if row is None:
        return False
    text = " ".join(normalize_digits(decode_cell(c)) for c in row if c)
    if not re.search(r"\d{4}/\d{2}/\d{2}", text):   # must contain a Jalali date
        return False
    # row 0 is the metadata band; it also contains dates — reject it by
    # requiring a «ردیف» with a small integer in the last column
    return True


class MelliAdapter(BankAdapter):
    code = "melli"
    name_fa = "بانک ملت"

    def extract(self, path: str) -> BankResult:
        result = BankResult(bank_code=self.code, title_fa=self.name_fa)
        with pdfplumber.open(path) as pdf:
            result.pages = len(pdf.pages)
            for page in pdf.pages:
                tables = page.extract_tables()
                table = next((t for t in tables if len(t) >= 3), None)
                if table is None:
                    continue
                header_idx = _find_header_row(table)
                if header_idx is None:
                    continue
                # header row is validated by _find_header_row (Persian text, no dates)
                for raw_row in table[header_idx + 1:]:
                    if not _is_data_row(raw_row):
                        continue
                    row = {}
                    for key, idx, _ in COLUMNS:
                        cell = raw_row[idx] if idx < len(raw_row) else None
                        row[key] = self._normalize(key, cell)
                    # skip the metadata band (row 0) when it contains double-line
                    # metadata and not a row number at the end
                    if isinstance(row.get("row_no"), int) and row["row_no"] < 1000:
                        result.rows.append(row)
        self._require_rows(result.rows, "بانک ملت")
        # presentation order (visual, right→left):
        visual_order = ["row_no", "date", "time", "branch", "account_code",
                        "deposit_ref", "serial", "beneficiary", "description",
                        "debit", "credit", "balance"]
        result.columns = [(k, COLUMN_LABELS_FA[k]) for k in visual_order]
        return result

    @staticmethod
    def _normalize(key, cell):
        if cell is None:
            return None
        txt = decode_cell(cell)
        if key in ("balance", "credit", "debit"):
            return number_from_cell(txt)
        if key == "row_no":
            n = number_from_cell(txt)
            return n if isinstance(n, int) and n < 1000 else None
        if key in ("serial", "deposit_ref", "account_code"):
            return normalize_digits(txt) or None
        return txt or None

    def display_columns(self):
        from app.extraction.melli import COLUMN_LABELS_FA
        visual_order = ["row_no", "date", "time", "branch", "account_code",
                        "deposit_ref", "serial", "beneficiary", "description",
                        "debit", "credit", "balance"]
        return [(k, COLUMN_LABELS_FA[k]) for k in visual_order]
