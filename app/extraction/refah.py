"""
بانک رفاه کارگران adapter.

Layout (bordered single-page table) — columns (left→right, extraction order):
    یادداشت | موجودی | توضیحات | شناسه واریز | چک/فیش | شعبه | شماره سند | برداشت | واریز | زمان | تاریخ | ردیف

Totals row ("جمع کل") carries sums of واریز / برداشت.
"""

from __future__ import annotations

import re

import pdfplumber

from app.extraction.textnorm import has_arabic

from app.extraction.base import BankAdapter, BankResult
from app.extraction.textnorm import decode_cell, normalize_digits, number_from_cell

COLUMN_LABELS_FA = {
    "row_no": "ردیف",
    "date": "تاریخ",
    "time": "زمان",
    "deposit": "واریز",
    "withdrawal": "برداشت",
    "document": "شماره سند",
    "branch": "شعبه",
    "cheque": "چک/فیش",
    "deposit_ref": "شناسه واریز",
    "description": "توضیحات",
    "balance": "موجودی",
    "note": "یادداشت",
}


def _header_ok(row):
    cells = [str(c or "") for c in (row or [])]
    persian = sum(1 for c in cells if has_arabic(c))
    return persian >= 9


class RefahAdapter(BankAdapter):
    code = "refah"
    name_fa = "بانک رفاه کارگران"

    def extract(self, path: str) -> BankResult:
        result = BankResult(bank_code=self.code, title_fa=self.name_fa)

        with pdfplumber.open(path) as pdf:
            result.pages = len(pdf.pages)
            for page in pdf.pages:
                tables = page.extract_tables()
                tables = [t for t in tables if len(t) >= 4 and len(t[0]) >= 12]
                if not tables:
                    continue
                table = tables[0]
                header_idx = next((i for i, r in enumerate(table) if _header_ok(r)), None)
                if header_idx is None:
                    continue
                for raw in table[header_idx + 1:]:
                    if raw is None or len(raw) < 12:
                        continue
                    cells = [(c or "") for c in raw]

                    # totals row: idx 0 contains «جمع»/«کل» words
                    txt0 = normalize_digits(decode_cell(cells[0]))
                    if re.search(r"جمع|کل", txt0):
                        totals = {
                            "kind": "totals",
                            "withdrawal": number_from_cell(cells[7]),
                            "deposit": number_from_cell(cells[8]),
                        }
                        if totals["withdrawal"] is not None or totals["deposit"] is not None:
                            result.totals.append(totals)
                        continue

                    date_cell = normalize_digits(decode_cell(cells[10]))
                    row_no_cell = normalize_digits(decode_cell(cells[11])).strip()
                    if not re.search(r"\d{4}/\d{2}/\d{2}", date_cell):
                        continue
                    if not re.fullmatch(r"\d{1,3}", row_no_cell):
                        continue

                    row = {
                        "row_no": number_from_cell(row_no_cell),
                        "date": date_cell.split()[0] if date_cell else None,
                        "time": normalize_digits(decode_cell(cells[9])) or None,
                        "deposit": number_from_cell(cells[8]),
                        "withdrawal": number_from_cell(cells[7]),
                        "document": normalize_digits(decode_cell(cells[6])) or None,
                        "branch": normalize_digits(decode_cell(cells[5])) or None,
                        "cheque": normalize_digits(decode_cell(cells[4])) or None,
                        "deposit_ref": normalize_digits(decode_cell(cells[3])) or None,
                        "description": normalize_digits(decode_cell(cells[2])) or None,
                        "balance": number_from_cell(cells[1]),
                        "note": normalize_digits(decode_cell(cells[0])) or None,
                    }
                    result.rows.append(row)

        self._require_rows(result.rows, "بانک رفاه کارگران")
        visual_order = [
            "row_no", "date", "time", "deposit", "withdrawal", "document",
            "branch", "cheque", "deposit_ref", "description", "balance", "note",
        ]
        result.columns = [(k, COLUMN_LABELS_FA[k]) for k in visual_order]
        return result

    def display_columns(self):
        from app.extraction.refah import COLUMN_LABELS_FA
        visual_order = ["row_no", "date", "time", "deposit", "withdrawal", "document",
                        "branch", "cheque", "deposit_ref", "description", "balance", "note"]
        return [(k, COLUMN_LABELS_FA[k]) for k in visual_order]
