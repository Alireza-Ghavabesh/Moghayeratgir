"""تشخیص خودکار بانک از روی PDF صورت‌حساب و استخراج با آداپتور مناسب.

هر بانک امضای ساختاری خودش را دارد (عبارت‌های سرستون‌ها/متن صفحه‌ی اول).
برای اضافه شدن بانک جدید کافی است آداپتور آن در ``app.extraction`` ثبت شود
و امضای آن در ``BANK_SIGNATURES`` اینجا اضافه شود.
"""

from __future__ import annotations

import re
import unicodedata

import pdfplumber

from app.extraction import BANKS
from app.extraction.textnorm import decode_cell, normalize_digits

# هر بانک: مجموعه‌ای از گروه‌ها؛ اگر یکی از عبارت‌های هر گروه در صفحه‌ی اول
# پیدایش شود، یک امتیاز به آن بانک تعلق می‌گیرد.
BANK_SIGNATURES: dict[str, tuple[tuple[str, ...], ...]] = {
    "melli": (
        ("مبلغ گردش بستانکار",),
        ("مبلغ گردش بدهکار",),
        ("کد حسابگری",),
        ("شماره سریال",),
        ("بانک ملت",),
    ),
    "saderat": (
        ("نوع تراکنش",),
        ("کد شعبه",),
        ("شماره سند",),
        ("وصول چک", "حواله سيستم", "حواله سیستم"),
    ),
    "refah": (
        ("یادداشت",),
        ("موجودی",),
        ("چک/فیش",),
        ("شناسه واریز",),
        ("توضیحات",),
    ),
    "enbank": (
        ("واریز )ریال(", "واریز (ریال)"),
        ("برداشت )ریال(", "برداشت (ریال)"),
        ("مانده )ریال(", "مانده (ریال)"),
        ("برگه/شماره", "شماره برگه"),
        ("شناسه واریز",),
    ),
}

_MIN_SCORE = 2


class UnsupportedBankError(ValueError):
    """بانک فایل PDF در میان بانک‌های پشتیبانی‌شده شناسایی نشد."""


def _sig_norm(text: str) -> str:
    s = unicodedata.normalize("NFKC", normalize_digits(str(text or "")))
    s = s.replace("ي", "ی").replace("ك", "ک").replace("ۀ", "ه").replace("ة", "ه")
    s = re.sub(r"[\s\u200c\u200d\u200e\u200f\u00a0]+", "", s)
    return s


def _first_page_corpus(path: str) -> str:
    """متن و سلول‌های جدول‌های صفحه‌ی اول برای تشخیص امضای بانک."""
    parts: list[str] = []
    with pdfplumber.open(path) as pdf:
        if not pdf.pages:
            return ""
        page = pdf.pages[0]
        try:
            parts.append(decode_cell(page.extract_text() or ""))
        except Exception:
            pass
        try:
            for table in page.extract_tables():
                for row in table[:8]:
                    for cell in row:
                        if cell:
                            parts.append(decode_cell(cell))
        except Exception:
            pass
    return "\n".join(parts)


def bank_scores(path: str) -> dict[str, int]:
    corpus = _sig_norm(_first_page_corpus(path))
    scores: dict[str, int] = {}
    for code, groups in BANK_SIGNATURES.items():
        if code not in BANKS:
            continue
        score = 0
        for group in groups:
            if any(_sig_norm(term) in corpus for term in group):
                score += 1
        scores[code] = score
    return scores


def detect_bank_code(path: str) -> str | None:
    """کد بانک PDF را از روی ساختار صفحه‌ی اول تشخیص می‌دهد؛ ناشناس → None."""
    scores = bank_scores(path)
    if not scores:
        return None
    code, best = max(scores.items(), key=lambda kv: kv[1])
    return code if best >= _MIN_SCORE else None


def supported_bank_names() -> str:
    return "، ".join(adapter.name_fa for adapter in BANKS.values())


def extract_bank_pdf(path: str, forced_bank: str | None = None):
    """استخراج ردیف‌های PDF با آداپتور بانک تشخیص‌داده‌شده.

    خروجی: ``(bank_code, BankResult)``. اگر بانک شناسایی نشود
    ``UnsupportedBankError`` با پیام واضح پرتاب می‌شود.
    """
    code = (forced_bank or "").strip().lower() or detect_bank_code(path)
    if not code or code not in BANKS:
        raise UnsupportedBankError(
            "بانک این فایل PDF شناسایی نشد. بانک‌های پشتیبانی‌شده: "
            + supported_bank_names()
        )
    adapter = BANKS[code]
    result = adapter.extract(path)
    return code, result
