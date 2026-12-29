"""
بانک صادرات ایران adapter.

Layout (bordered table) — full header only on page 1, grey band headers
repeated on later pages. Columns (left→right, extraction order):
    مانده | برداشت | واریز | شرح | شماره سند | نوع تراکنش | کد شعبه | زمان | تاریخ | ردیف
…and a grey full-width band under each payment row carrying the IBAN/شبا.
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
    "branch_code": "کد شعبه",
    "txn_type": "نوع تراکنش",
    "document": "شماره سند",
    "description": "شرح",
    "deposit": "واریز",
    "withdrawal": "برداشت",
    "balance": "مانده",
    "iban": "شبا / ارجاع",
}


def _header_ok(row):
    if row is None:
        return False
    cells = [str(c or "") for c in row]
    persian = sum(1 for c in cells if has_arabic(c))
    return persian >= 6


def _is_fee_row(row) -> bool:
    """ردیف کارمزد است یا حواله؟

    نوار شبا زیر ردیف کارمزد، مقصد «حواله»‌ی مربوطه را توصیف می‌کند، نه
    خود کارمزد را (کارمزد به شبا واریز نشده). پس شبا فقط به ردیف‌های
    حواله/انتقال نسبت داده می‌شود تا مبلغ کارمزد به جمع شبا اضافه نشود.
    """
    txn = (row.get("txn_type") or "")
    # متن PDF ممکن است از حروف عربی (ي/ك) استفاده کند — نرمال‌سازی فارسی
    txn = txn.replace("ي", "ی").replace("ك", "ک")
    return "کارمزد" in txn and not txn.startswith("حواله")


class SaderatAdapter(BankAdapter):
    code = "saderat"
    name_fa = "بانک صادرات"

    def extract(self, path: str) -> BankResult:
        result = BankResult(bank_code=self.code, title_fa=self.name_fa)

        with pdfplumber.open(path) as pdf:
            result.pages = len(pdf.pages)
            for page in pdf.pages:
                tables = self._find_data_table(page)
                if not tables:
                    continue
                table = tables[0]
                header_idx = next((i for i, r in enumerate(table) if _header_ok(r)), None)
                if header_idx is None:
                    continue
                prev_row = None
                for raw in table[header_idx + 1:]:
                    if raw is None:
                        continue
                    cells = [(c or "") for c in raw]
                    if len(cells) < 10:
                        continue

                    # IBAN/شبا band: single text cell + empty rest
                    if re.search(r"IR\d{8,}", normalize_digits(decode_cell(cells[0]))):
                        iban = self._extract_iban(cells[0])
                        # شبا فقط به ردیف حواله نسبت داده می‌شود، نه کارمزد
                        if prev_row is not None and not _is_fee_row(prev_row):
                            prev_row["iban"] = iban
                        continue

                    # data row: date in idx 8 + small int in idx 9
                    date_cell = normalize_digits(decode_cell(cells[8]))
                    row_no_cell = normalize_digits(decode_cell(cells[9])).strip()
                    if not re.search(r"\d{4}/\d{2}/\d{2}", date_cell):
                        continue
                    if not re.fullmatch(r"\d{1,3}", row_no_cell):
                        continue

                    deposit = number_from_cell(cells[2])
                    withdrawal = number_from_cell(cells[1])
                    balance = number_from_cell(cells[0])
                    row = {
                        "row_no": number_from_cell(row_no_cell),
                        "date": date_cell.split()[0] if date_cell else None,
                        "time": normalize_digits(decode_cell(cells[7])) or None,
                        "branch_code": normalize_digits(decode_cell(cells[6])) or None,
                        "txn_type": normalize_digits(decode_cell(cells[5])) or None,
                        "document": normalize_digits(decode_cell(cells[4])) or None,
                        "description": normalize_digits(decode_cell(cells[3])) or None,
                        "deposit": deposit,
                        "withdrawal": withdrawal,
                        "balance": balance,
                        "iban": None,
                    }
                    result.rows.append(row)
                    prev_row = row

        self._require_rows(result.rows, "بانک صادرات")
        visual_order = [
            "row_no", "date", "time", "branch_code", "txn_type", "document",
            "description", "deposit", "withdrawal", "balance", "iban",
        ]
        result.columns = [(k, COLUMN_LABELS_FA[k]) for k in visual_order]
        return result

    def _find_data_table(self, page):
        tables = page.extract_tables()
        return [t for t in tables if len(t) >= 4 and len(t[0]) >= 10]

    @staticmethod
    def _extract_iban(cell):
        txt = normalize_digits(decode_cell(cell))
        m = re.search(r"IR\d{8,}", txt)
        return m.group(0) if m else None

    def display_columns(self):
        from app.extraction.saderat import COLUMN_LABELS_FA
        visual_order = ["row_no", "date", "time", "branch_code", "txn_type", "document",
                        "description", "deposit", "withdrawal", "balance", "iban"]
        return [(k, COLUMN_LABELS_FA[k]) for k in visual_order]
