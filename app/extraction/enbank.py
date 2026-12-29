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
    "iban": "شبا / ارجاع",
}


def _compact_fa(text: str) -> str:
    """متن فارسی فشرده برای جست‌وجوی کلمات کلیدی (حذف فاصله/نیم‌فاصله، یکسان‌سازی ي/ك)."""
    s = (text or "").replace("ي", "ی").replace("ك", "ک")
    return re.sub(r"[\s‌‍‎‏]+", "", s)


def _is_header_text(text: str) -> bool:
    """ردیف سرستون جدول است یا نوار شرح؟ (سرستون هر سه کلمه را دارد)"""
    c = _compact_fa(text)
    return "ردیف" in c and "تاریخ" in c and "مانده" in c


def _is_payment_withdrawal(text: str) -> bool:
    """برداشتِ دستورپرداخت؟

    فقط ردیف‌هایی که شرحشان هر دو کلمه‌ی «برداشت» و «دستورپرداخت» را دارد
    (مثل «مدیریت دستورپرداخت - برداشت با سند جمعی - صدور پایا ... گیرنده
    ... شبای ...») برداشت از حساب برای پرداخت به گیرنده‌اند و باید با
    دفتر پرداخت چک شوند؛ بقیه (کارمزد، تسویه اسناد، انتقال داخلی و...)
    شبای گیرنده ندارند.
    """
    c = _compact_fa(text)
    return "برداشت" in c and "دستورپرداخت" in c


def _extract_payment_iban(text: str) -> str | None:
    """شبا‌ی گیرنده از شرح ردیف برداشتِ دستورپرداخت.

    شبا در شرح یا به صورت `IR<۲۴ رقم>` می‌آید یا در انتهای متن به صورت
    `<۲۴ رقم>-IR` (بسته به جهت استخراج PDF). خروجی: `IR` + ۲۴ رقم.
    """
    if not text or not _is_payment_withdrawal(text):
        return None
    txt = normalize_digits(text).upper()
    m = re.search(r"IR[\s\-]*(\d{24})(?!\d)", txt)
    if not m:
        m = re.search(r"(?<!\d)(\d{24})[\s\-]*IR(?!\d)", txt)
    if not m:
        m = re.search(r"(?<!\d)(\d{24})(?!\d)", txt)
    return ("IR" + m.group(1)) if m else None


class EnbankAdapter(BankAdapter):
    code = "enbank"
    name_fa = "بانک اقتصاد نوین"

    def extract(self, path: str) -> BankResult:
        result = BankResult(bank_code=self.code, title_fa=self.name_fa)

        with pdfplumber.open(path) as pdf:
            result.pages = len(pdf.pages)
            # آخرین ردیف شبکه در کل سند نگه داشته می‌شود: نوار شرحِ ردیف آخر
            # یک صفحه ممکن است بالای صفحه‌ی بعد (در جدول تک‌ستونی) بیاید.
            last_grid_row = None
            in_totals = False
            for page in pdf.pages:
                for table in page.extract_tables():
                    for raw in table:
                        if raw is None:
                            continue
                        cells = [(c or "") for c in raw]
                        if not any((c or "").strip() for c in cells):
                            continue
                        text0 = decode_cell(cells[0]) if cells else ""

                        # نوار جمع مبالغ ---------------------------------------
                        if text0 and re.search(r"مجموع|مبالغ", text0):
                            in_totals = True
                            continue
                        if in_totals:
                            label_txt = " ".join(decode_cell(c) for c in cells[1:] if c)
                            amount = number_from_cell(cells[0])
                            if amount is not None and ("واریز" in label_txt or "برداشت" in label_txt):
                                if "واریز" in label_txt:
                                    result.totals.append({"kind": "totals", "deposit": amount})
                                else:
                                    result.totals.append({"kind": "totals", "withdrawal": amount})
                                continue
                            # ردیف شبکه‌ی بعدی یعنی نوار جمع تمام شده است

                        # ردیف شبکه -------------------------------------------
                        if len(cells) >= 10 and re.fullmatch(
                            r"\s*\d{1,3}\s*", normalize_digits(cells[-1])
                        ) and re.search(r"\d{4}/\d{2}/\d{2}", normalize_digits(cells[-2])):
                            in_totals = False
                            current = self._build_grid_row(cells)
                            result.rows.append(current)
                            last_grid_row = current
                            continue

                        # نوار شرح (تک‌سلولی) ----------------------------------
                        # متن شرح ممکن است تاریخ هم داشته باشد؛ ملاک، تک‌سلولی
                        # بودن ردیف است، نه نبود تاریخ در متن.
                        if (
                            last_grid_row is not None
                            and not in_totals
                            and text0
                            and all(not (c or "").strip() for c in cells[1:])
                            and not _is_header_text(text0)
                        ):
                            last_grid_row["description"] = text0
                            iban = _extract_payment_iban(text0)
                            if iban:
                                last_grid_row["iban"] = iban
                            continue

        self._require_rows(result.rows, "بانک اقتصاد نوین")
        # presentation order
        visual_order = [
            "row_no", "date", "time", "deposit", "withdrawal", "balance",
            "branch", "cheque", "payment_ref", "description", "iban",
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
            "iban": None,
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
                        "branch", "cheque", "payment_ref", "description", "iban"]
        return [(k, COLUMN_LABELS_FA[k]) for k in visual_order]
