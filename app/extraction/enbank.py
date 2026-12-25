"""
بانک اقتصاد نوین (Enbank) adapter.

Layout per page (bordered table):
    ردیف | تاریخ+زمان | واریز (ریال) | برداشت (ریال) | مانده (ریال) | شعبه |
    شماره برگه/شماره چک | شناسه واریز یا پرداخت                 (visual, r→l)
and a full-width grey band under each grid row with the description (شرح).

The extraction table columns (left→right):
    0=شرح   1=—   2=شناسه واریز   3=شماره چک/برگه   4=—   5=شعبه
    6=مانده  7=برداشت  8=واریز  9=—(12-col)/—(13-col) 10/11=تاریخ+زمان  11/12=ردیف
The column indices are stable; the totals band lives only on the last page.
"""

from __future__ import annotations

import re

import pdfplumber

from app.extraction.base import BankAdapter, BankResult
from app.extraction.textnorm import (
    decode_cell, normalize_digits, number_from_cell,
)

COLUMN_LABELS_FA = {
    "row_no": "ردیف",
    "date": "تاریخ",
    "time": "زمان",
    "deposit": "واریز (ریال)",
    "withdrawal": "برداشت (ریال)",
    "balance": "مانده (ریال)",
    "branch": "شعبه",
    "cheque": "شماره برگه/شماره چک",
    "payment_ref": "شناسه واریز یا پرداخت",
    "description": "شرح",
}


class EnbankAdapter(BankAdapter):
    code = "enbank"
    name_fa = "بانک اقتصاد نوین"

    def extract(self, path: str) -> BankResult:
        result = BankResult(bank_code=self.code, title_fa=self.name_fa)

        with pdfplumber.open(path) as pdf:
            result.pages = len(pdf.pages)
            for page in pdf.pages:
                tables = page.extract_tables()
                for table in tables:
                    if len(table) < 3 or len(table[0]) < 10:
                        continue
                    in_totals = False
                    last_grid_row = None
                    for raw in table:
                        if raw is None or len(raw) < 10:
                            continue
                        cells = [(c or "") for c in raw]
                        last = cells[-1]
                        second_last = cells[-2]

                        # totals band ------------------------------------------------
                        if cells[0] and re.search(r"مجموع|مبالغ", decode_cell(cells[0])):
                            in_totals = True
                            continue
                        if in_totals and cells[0]:
                            last_col = normalize_digits(last).strip()
                            if re.fullmatch(r"\s*", last_col or " ") and not re.search(r"\d{4}/\d{2}/\d{2}", normalize_digits(second_last)):
                                txt = decode_cell(cells[0])
                                label_txt = decode_cell(cells[9]) if len(cells) > 9 else ""
                                amount = number_from_cell(txt)
                                if amount is not None:
                                    if "واریز" in label_txt:
                                        result.totals.append({"kind": "totals", "deposit": amount})
                                    elif "برداشت" in label_txt:
                                        result.totals.append({"kind": "totals", "withdrawal": amount})
                                    # stay in totals mode: the band spans two rows
                                    continue
                            in_totals = False

                        # grid row ---------------------------------------------------
                        if re.fullmatch(r"\s*\d{1,3}\s*", normalize_digits(last)) and re.search(
                            r"\d{4}/\d{2}/\d{2}", normalize_digits(second_last)
                        ):
                            in_totals = False
                            current = self._build_grid_row(cells)
                            result.rows.append(current)
                            last_grid_row = current
                            continue

                        # description band --------------------------------------------
                        if cells[0] and not re.search(
                            r"\d{4}/\d{2}/\d{2}", decode_cell(cells[0])
                        ):
                            if last_grid_row is not None and not re.search(
                                r"\d{4}/\d{2}/\d{2}", normalize_digits(second_last)
                            ):
                                last_grid_row["description"] = decode_cell(cells[0])
                            continue

        self._require_rows(result.rows, "بانک اقتصاد نوین")
        # presentation order
        visual_order = [
            "row_no", "date", "time", "deposit", "withdrawal", "balance",
            "branch", "cheque", "payment_ref", "description",
        ]
        result.columns = [(k, COLUMN_LABELS_FA[k]) for k in visual_order]
        return result

    def _build_grid_row(self, cells):
        # date + time (two lines) live in the second-to-last cell
        dt = decode_cell(cells[-2])
        date, time = self._split_dt(dt)
        branch_raw = normalize_digits(decode_cell(cells[5])) if len(cells) > 5 else ""
        branch = self._split_branch(branch_raw)
        row = {
            "row_no": number_from_cell(normalize_digits(cells[-1])),
            "date": date,
            "time": time,
            "deposit": number_from_cell(cells[8]) if len(cells) > 8 else None,
            "withdrawal": number_from_cell(cells[7]) if len(cells) > 7 else None,
            "balance": number_from_cell(cells[6]) if len(cells) > 6 else None,
            "branch": branch or None,
            "cheque": self._clean_cheque(cells[3]) if len(cells) > 3 else None,
            "payment_ref": (normalize_digits(decode_cell(cells[2])) or None) if len(cells) > 2 else None,
            "description": "",
        }
        return row

    @staticmethod
    def _split_dt(dt):
        if not dt:
            return None, None
        m = re.search(r"(\d{4}/\d{2}/\d{2})", dt)
        date = m.group(1) if m else None
        m = re.search(r"(\d{2}:\d{2}(?::\d{1,2})?)", dt)
        time = m.group(1) if m else None
        return date, time

    @staticmethod
    def _split_branch(raw):
        if not raw:
            return None
        raw = re.sub(r"\s+", " ", raw).strip()
        return raw

    @staticmethod
    def _clean_cheque(cell):
        if not cell:
            return None
        txt = normalize_digits(decode_cell(cell))
        txt = txt.strip()
        if txt in ("-", "—", "۰", "٠", ""):
            return None
        return txt or None

    def display_columns(self):
        from app.extraction.enbank import COLUMN_LABELS_FA
        visual_order = ["row_no", "date", "time", "deposit", "withdrawal", "balance",
                        "branch", "cheque", "payment_ref", "description"]
        return [(k, COLUMN_LABELS_FA[k]) for k in visual_order]
