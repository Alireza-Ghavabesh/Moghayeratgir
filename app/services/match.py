"""
مقایسه‌ی دفتر پرداخت اکسل با صورت‌حساب بانکی (PDF).

ورودی اکسل (دفتر پرداخت) ستون‌های زیر را دارد:
    شماره دستور پرداخت | مبلغ | شماره حساب بانکی (خودمان) |
    شماره حساب بانکی طرف مقابل (شبا) | لیست شماره درخواست پرداخت | نام طرف مقابل

مبنای تطبیق «شبا» است (اگر در اکسل به‌جای شبا فقط شماره حساب داخلی طرف مقابل آمده باشد، جزء حساب شبای ردیف PDF با همان شماره حساب یکی گرفته می‌شود): ابتدا در هر شبا، ردیف‌های PDF با ردیف‌های اکسل
بر اساس مبلغ دقیق تک‌به‌تک تطبیق داده می‌شوند (هر حواله‌ی بانک با همان
دستور پرداخت)؛ اگر باقی‌مانده‌ها جمعاً برابر شدند (ردیف‌های تجمیعی بانک
ملت که بدهکار هر نفر یک جمع است، نه تراکنش تکی)، آن‌ها هم مطابق‌اند.
مازاد هر طرف پس از این تطبیق، دسته‌ی ۲ یا ۳ می‌شود.

سه دسته‌ی گزارش:
    ۱) مبلغ هم‌زمان در بدهکار و بستانکار (یکسان) — ثبت و اطلاع‌رسانی.
    ۲) «برداشت‌های ناشناس»: مبلغ در PDF هست ولی در اکسل نیست (یا مازاد PDF).
    ۳) «پرداخت‌های انجام نشده»: مبلغ در اکسل هست ولی در PDF نیست (یا مازاد اکسل).

دسته‌های ۴ و ۵ وارد تطبیق پرداخت‌ها نمی‌شوند. اولویت‌ها به ترتیب: کارمزد
(دسته‌ی ۵) همیشه کارمزد است؛ اگر شماره دستور پرداخت در شرح یا شماره سند ردیف پیدا شود و
مبلغش با دستور پرداخت اکسل برابر باشد پرداخت انجام‌شده است (هر بانکی،
حتی بدون شبا، با شبای متفاوت، یا با نوع «انتقال»)؛ بعد اگر برای شبا/نام گیرنده در اکسل دستور پرداخت وجود داشته
باشد ردیف «پرداخت انجام‌شده» است و وارد تطبیق می‌شود (حتی اگر گیرنده
جزو حساب‌های خودمان باشد یا نوع تراکنش «انتقال» باشد)؛ فقط ردیف‌هایی که
در اکسل همتایی ندارند با قواعد شبا/نوع تراکنش دسته‌بندی می‌شوند
(گیرنده‌ی خودمان → انتقالی؛ گیرنده‌ی خارجی → پرداخت ناشناس).
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field

from openpyxl import load_workbook
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

from app.extraction.textnorm import normalize_digits, number_from_cell
from app.services.xlsx import (
    ALT_FILL,
    AMOUNT_NUM_FMT,
    BORDER,
    CELL_FONT,
    HEADER_FILL,
    HEADER_FONT,
    NUMBER_FONT,
    RTL_ALIGN,
    SUB_FONT,
    TITLE_FILL,
    TITLE_FONT,
    FOOT_FONT,
)


# ---------------------------------------------------------------------------
# نرمال‌سازی شبا
# ---------------------------------------------------------------------------

_SHBA_SEP_RE = re.compile(r"[\s\-_.\u200c\u200d\u200e\u200f]")


def normalize_shba(value) -> str:
    """ارقام شبا (۲۴ رقم) برای کلید تطبیق؛ اگر مقدار شبا نباشد رشته‌ی خالی."""
    if value is None:
        return ""
    compact = normalize_digits(_text_from_cell(value)).strip()
    compact = _SHBA_SEP_RE.sub("", compact).upper()
    if compact.startswith("IR"):
        compact = compact[2:]
    if compact.isdigit() and len(compact) == 24:
        return compact
    # شبا ممکن است همراه متن یا نام آمده باشد: اولین رشته‌ی ۲۴ رقمی
    m = re.search(r"(?<!\d)(\d{24})(?!\d)", compact)
    return m.group(1) if m else ""


def _shba_display(raw, key: str) -> str:
    text = normalize_digits(_text_from_cell(raw)).strip() if raw is not None else ""
    text = re.sub(r"\s+", " ", text)
    if text:
        return text
    return ("IR" + key) if key else ""


_IBAN_TEXT_RE = re.compile(r"IR[\s\-]*((?:\d[\s\-]*){24})(?!\d)", re.IGNORECASE)
_HAS_FA_RE = re.compile(r"[\u0600-\u06FF]")


def shba_from_text(value) -> str:
    """پیدا کردن شبا (۲۴ رقم) درون یک متن؛ مثل شرح تراکنش بانک اقتصاد نوین."""
    text = normalize_digits(_text_from_cell(value))
    if not text:
        return ""
    m = _IBAN_TEXT_RE.search(text)
    if m:
        digits = re.sub(r"\D", "", m.group(1))
        if len(digits) == 24:
            return digits
    compact = _SHBA_SEP_RE.sub("", text)
    m2 = re.search(r"(?<!\d)(\d{24})(?!\d)", compact)
    return m2.group(1) if m2 else ""


def _display_for_shba(raw_value, key: str) -> str:
    """نمایش شبا: اگر خود سلول دقیقاً شبا بود همان، وگرنه IR+شبا."""
    raw = re.sub(r"\s+", " ", normalize_digits(_text_from_cell(raw_value))).strip()
    compact = _SHBA_SEP_RE.sub("", raw).upper()
    if compact.startswith("IR"):
        compact = compact[2:]
    if compact == key:
        return raw or ("IR" + key)
    return "IR" + key


# ---------------------------------------------------------------------------
# خواندن اکسل دفتر پرداخت
# ---------------------------------------------------------------------------

def _norm_header(value) -> str:
    if value is None:
        return ""
    s = unicodedata.normalize("NFKC", str(value))
    s = s.replace("ي", "ی").replace("ك", "ک")
    s = normalize_digits(s)
    s = re.sub(r"[^0-9A-Za-z\u0600-\u06FF]", "", s)
    return s


def _header_key(compact: str) -> str | None:
    """تشخیص ستون از روی سرستون نرمال‌شده (بدون فاصله).

    ساختار واقعی «لیست دستور پرداختهـا به ریز قلم» ستون‌های فاصله‌دار
    (B, C, D, F, I, K, L, O, Q, R, T, U, V) دارد؛ بنابراین باید بین
    «شماره حساب بانکی طرف مقابل» (شبا) و «بانک حساب طرف مقابل» و همچنین
    بین «شماره دستور پرداخت» و «تاریخ دستور پرداخت» تفکیک کنیم.
    """
    if not compact:
        return None
    if ("نامطرفمقابل" in compact or "نامتامین" in compact or "نامتأمین" in compact
            or "نامذینفع" in compact):
        return "counterparty_name"
    if compact == "ازبانک" or "بانکمبدا" in compact:
        return "source_bank"
    # ستون‌های بانک/تاریخ/توضیحات/ردیف/صاحب حساب جزو داده‌های تطبیق نیستند
    if compact.startswith("بانک") or compact in {"ازبانک", "بانک"} or "بانکحساب" in compact:
        return None
    if "شبا" in compact or "شمارهحساببانکیطرفمقابل" in compact:
        return "counterparty_account"
    if "طرفمقابل" in compact and "نام" not in compact:
        return "counterparty_account"
    if "درخواستپرداخت" in compact:
        if "شرح" in compact:
            return None
        return "request_list"
    if "دستورپرداخت" in compact:
        if "تاریخ" in compact:
            return None
        if "شماره" in compact or compact == "دستورپرداخت":
            return "payment_order_no"
        return None
    if compact in {"شمارهدستور", "شمارهدستورپرداخت"}:
        return "payment_order_no"
    if "مبلغ" in compact:
        return "amount"
    if "شمارهحساببانکی" in compact or compact in {"حساببانکی", "شمارهحساب"}:
        return "own_account"
    return None


def _amount_from_cell(value) -> int | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        return int(round(value))
    return number_from_cell(str(value))


def _text_from_cell(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def read_ledger_excel(path: str) -> list[dict]:
    """خواندن دفتر پرداخت اکسل و برگرداندن لیست ردیف‌ها."""
    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        for ws in wb.worksheets:
            rows = list(ws.iter_rows(values_only=True))
            header_idx, col_map = None, {}
            for i, row in enumerate(rows[:15]):
                candidate = {}
                for col_idx, cell in enumerate(row):
                    key = _header_key(_norm_header(cell))
                    if key and key not in candidate:
                        candidate[key] = col_idx
                if "amount" in candidate and (
                        "counterparty_account" in candidate or "counterparty_name" in candidate):
                    header_idx, col_map = i, candidate
                    break
            if header_idx is None:
                continue

            def get(row, key):
                idx = col_map.get(key)
                if idx is None or idx >= len(row):
                    return None
                return row[idx]

            ledger = []
            for r_no, row in enumerate(rows[header_idx + 1:], start=header_idx + 2):
                if row is None or all(c is None for c in row):
                    continue
                amount = _amount_from_cell(get(row, "amount"))
                if amount is None:
                    continue  # ردیف بدون مبلغ (مثلاً ردیف خالی یا توضیح)
                raw_account = get(row, "counterparty_account")
                shba_key = normalize_shba(raw_account)
                name = _text_from_cell(get(row, "counterparty_name"))
                order_no = _text_from_cell(get(row, "payment_order_no"))
                # ردیف‌های جمع/جمع کل انتهای جدول یا ردیف‌های بدون شبا و نام
                # نباید به‌عنوان پرداخت حساب شوند
                if not shba_key:
                    label = re.sub(r"[\s\u200c\u200d]", "", name + order_no).lower()
                    if not name or label in {
                            "جمع", "جمعکل", "مجموع", "مجموعکل", "total", "totals", "sum"}:
                        continue
                ledger.append({
                    "excel_row": r_no,
                    "payment_order_no": order_no,
                    "amount": amount,
                    "own_account": _text_from_cell(get(row, "own_account")),
                    "source_bank": _text_from_cell(get(row, "source_bank")),
                    "counterparty_account_raw": raw_account,
                    "shba_key": shba_key,
                    "shba_display": _shba_display(raw_account, shba_key),
                    "request_list": _text_from_cell(get(row, "request_list")),
                    "counterparty_name": name,
                })
            return ledger
    finally:
        wb.close()
    raise ValueError("ستون‌های لازم (مبلغ و حساب طرف مقابل) در فایل اکسل پیدا نشد.")


# ---------------------------------------------------------------------------
# یکسان‌سازی ردیف‌های PDF چند بانک
# ---------------------------------------------------------------------------

def unify_pdf_rows(bank_code: str, bank_name: str, filename: str, result,
                   source_account: str = "", file_index=None) -> list[dict]:
    """تبدیل ردیف‌های خروجی آداپتور هر بانک به ساختار واحد برای تطبیق.

    خروجی برای هر ردیف PDF: ``debit`` (بدهکار/برداشت)، ``credit``
    (بستانکار/واریز)، ``shba_key`` (۲۴ رقم یا خالی)، ``shba_display``،
    ``beneficiary`` (شبا/نام/شرح ذینفع)، ``description`` و اطلاعات منبع
    (``bank_code``، ``bank_name``، ``source_file``).
    """
    rows: list[dict] = []
    for raw in result.rows:
        debit = raw.get("debit")
        if debit is None:
            debit = raw.get("withdrawal")
        credit = raw.get("credit")
        if credit is None:
            credit = raw.get("deposit")
        debit = int(debit or 0)
        credit = int(credit or 0)

        desc = _text_from_cell(raw.get("description"))
        txn_type = _text_from_cell(raw.get("txn_type"))
        beneficiary = ""
        shba_raw = ""
        shba_key = ""

        if bank_code == "melli":
            # ستون «واریز کننده/ذینفع» یا شبا دارد یا نام
            beneficiary = _text_from_cell(raw.get("beneficiary"))
            shba_raw = beneficiary
            shba_key = normalize_shba(beneficiary) or shba_from_text(beneficiary)
        elif bank_code in ("saderat", "tosee"):
            # شبا در نوار زیر هر ردیف (ستون iban) است
            iban = _text_from_cell(raw.get("iban"))
            shba_key = normalize_shba(iban) or shba_from_text(iban) or shba_from_text(desc)
            shba_raw = iban or desc
            beneficiary = desc if _HAS_FA_RE.search(desc) else (txn_type or desc)
        elif bank_code == "enbank":
            # شبا‌ی گیرنده در شرح ردیف برداشتِ دستورپرداخت است و آداپتور آن
            # را در فیلد iban گذاشته (فقط وقتی شرح هر دو کلمه‌ی «برداشت» و
            # «دستورپرداخت» را دارد)؛ ردیف‌های دیگر شبا نمی‌گیرند.
            iban = _text_from_cell(raw.get("iban"))
            shba_key = normalize_shba(iban)
            if not shba_key and "iban" not in raw:
                # سازگاری با ردیف‌های دستی/قدیمی بدون فیلد iban
                shba_key = shba_from_text(desc)
            shba_raw = iban or desc
            beneficiary = desc
        else:
            beneficiary = _text_from_cell(raw.get("beneficiary")) or desc
            shba_raw = beneficiary
            shba_key = normalize_shba(beneficiary) or shba_from_text(beneficiary)

        shba_display = _display_for_shba(shba_raw, shba_key) if shba_key else ""
        rows.append({
            "bank_code": bank_code,
            "bank_name": bank_name,
            "source_file": filename,
            "source_account": source_account or "",
            "source_file_index": file_index,
            "row_no": raw.get("row_no") or "",
            "date": _text_from_cell(raw.get("date")),
            "time": _text_from_cell(raw.get("time")),
            "description": desc,
            "beneficiary": beneficiary.strip() if isinstance(beneficiary, str) else beneficiary,
            "txn_type": txn_type,
            "shba_key": shba_key,
            "shba_display": shba_display,
            "debit": debit,
            "credit": credit,
            "serial": _text_from_cell(
                raw.get("serial") or raw.get("document") or raw.get("payment_ref")
            ),
            "account_code": _text_from_cell(raw.get("account_code")),
            "branch": _text_from_cell(raw.get("branch") or raw.get("branch_code")),
        })
    return rows


def pdf_source_summary(filename: str, bank_code: str, bank_name: str,
                       result, unified_rows: list[dict]) -> dict:
    """اطلاعات خلاصه‌ی یک فایل PDF واردشده برای گزارش و پاسخ JSON."""
    return {
        "filename": filename,
        "bank_code": bank_code,
        "bank_name": bank_name,
        "rows": len(unified_rows),
        "account": (unified_rows[0].get("source_account") or "") if unified_rows else "",
        "pages": int(getattr(result, "pages", 0) or 0),
        "out_total": sum(r["debit"] for r in unified_rows),
        "in_total": sum(r["credit"] for r in unified_rows),
    }


# ---------------------------------------------------------------------------
# تطبیق
# ---------------------------------------------------------------------------

@dataclass
class MatchResult:
    both_debit_credit: list = field(default_factory=list)   # دسته ۱
    unknown_withdrawals: list = field(default_factory=list)  # دسته ۲: برداشت‌های ناشناس
    unpaid_payments: list = field(default_factory=list)      # دسته ۳: پرداخت‌های انجام نشده
    transfers: list = field(default_factory=list)            # دسته ۴: انتقالی
    fees: list = field(default_factory=list)                 # دسته ۵: کارمزد
    matched: list = field(default_factory=list)
    comparison: list = field(default_factory=list)           # همه‌ی گروه‌ها (PDF و اکسل) برای جدول نهایی
    excel_items: list = field(default_factory=list)          # اقلام دستور پرداخت اکسل با وضعیت رنگی
    sources: list = field(default_factory=list)              # فایل‌های PDF واردشده (بانک، ردیف، جمع‌ها)
    excel_rows: int = 0
    pdf_rows: int = 0
    pdf_files: int = 0


def _pdf_detail(row: dict) -> str:
    bank = row.get("bank_name") or ""
    src = row.get("source_file") or ""
    head = " — ".join(p for p in (bank, src) if p)
    parts = [head, row.get("date") or "", row.get("description") or "",
             ("سریال: " + str(row["serial"])) if row.get("serial") else ""]
    return " | ".join(p for p in parts if p)


def _iban_account_part(shba_key: str) -> str:
    """بخش حساب شبا (۱۹ رقم آخر از ۲۴ رقم) بدون صفرهای سمت چپ.

    شماره‌حسابی که در تنظیمات ثبت شده (مثلاً ``0100015631009`` یا
    ``190585074651822``) با همین بخشِ شبای گیرنده مقایسه می‌شود.
    """
    digits = re.sub(r"\D", "", shba_key or "")
    if len(digits) == 24:
        return digits[5:].lstrip("0")
    return digits.lstrip("0")


def _own_account_keys(company_accounts) -> set[str]:
    """کلیدهای حساب‌های خودمان: شماره‌حساب نرمال + شبای کامل (اگر شبا ثبت شده باشد)."""
    keys: set[str] = set()
    for raw in company_accounts or []:
        d = re.sub(r"\D", "", normalize_digits(str(raw or "")))
        if not d:
            continue
        if len(d) == 24:
            keys.add(d)
            part = _iban_account_part(d)
            if part:
                keys.add(part)
        else:
            part = d.lstrip("0")
            if part:
                keys.add(part)
    return keys


def _row_category(row: dict, own_keys=frozenset()) -> str | None:
    """دسته‌ی ردیف: ``"fee"`` | ``"transfer"`` | None (پرداخت).

    اولویت تشخیص، به ترتیب:
    ۱) کارمزد: شرح/نوع تراکنش کارمزدی (اقتصاد نوین: «کارمزد» در شرح با هر
       دو ترتیب کلمات؛ توسعه صادرات: نوع شروع‌شونده با «کارمزد»).
    ۲) شبای گیرنده جزو حساب‌های خودمانِ ثبت‌شده در تنظیمات باشد →
       «انتقالی» (دسته‌ی ۴)، حتی اگر نوع تراکنش «حواله» باشد.
    ۳) شبای گیرنده خارجی باشد → پرداخت، حتی اگر نوع تراکنش «انتقال»
       باشد (مثلاً انتقال بین دو حساب صادرات که گیرنده‌اش ما نیستیم).
    ۴) بدون شبا (یا وقتی هیچ حسابی ثبت نشده): قواعد قبلی بر اساس شرح
       (اقتصاد نوین: «انتقال وجه») یا نوع تراکنش (توسعه صادرات: «انتقال»).

    «کارمزد» عمداً اول است چون شرح کارمزدِ یک انتقال معمولاً «کارمزد بابت
    انتقال وجه» است و حواله‌هایی که نوعشان با «حواله» شروع می‌شود
    پرداخت‌اند نه کارمزد.
    """
    bank = row.get("bank_code") or ""
    desc_compact = ""
    txn_compact = ""
    if bank == "enbank":
        desc = row.get("description") or ""
        desc_compact = desc.replace("ي", "ی").replace("ك", "ک")
        desc_compact = re.sub(r"[\s\u200c\u200d\u200e\u200f\-]+", "", desc_compact)
        if "کارمزد" in desc_compact:
            return "fee"
    elif bank == "tosee":
        txn = (row.get("txn_type") or "").replace("ي", "ی").replace("ك", "ک")
        txn_compact = re.sub(r"[\s\u200c\u200d\u200e\u200f\-]+", "", txn)
        if txn_compact.startswith("کارمزد"):
            return "fee"

    shba_key = row.get("shba_key") or ""
    if own_keys and shba_key:
        if shba_key in own_keys or _iban_account_part(shba_key) in own_keys:
            return "transfer"
        return None

    if bank == "enbank":
        if "انتقالوجه" in desc_compact or "وجهانتقال" in desc_compact:
            return "transfer"
    elif bank == "tosee":
        if "انتقال" in txn_compact:
            return "transfer"
    return None


def _pdf_excel_key(row: dict, excel_groups=None, acct_to_key=None) -> str | None:
    """کلید گروه احتمالی این ردیف PDF در تجمیع اکسل (شبا/شماره حساب/نام).

    برای «اولویت تطبیق با اکسل»: اگر این کلید در گروه‌های اکسل باشد، ردیف
    پرداخت انجام‌شده است حتی اگر گیرنده‌اش حساب خودمان یا نوع تراکنشش
    «انتقال» باشد. جزء حساب شبا (بدون صفرهای اول) با شماره حساب داخلیِ
    ثبت‌شده در اکسل یکی گرفته می‌شود تا گروه اکسلیِ بدون شبای معتبر هم
    به ردیف PDF دارای شبا وصل شود.
    """
    shba_key = row.get("shba_key") or ""
    if not shba_key:
        cand = row.get("beneficiary") or row.get("description") or ""
        shba_key = normalize_shba(cand) or shba_from_text(cand)
    if shba_key:
        key = "shba:" + shba_key
        if excel_groups and key in excel_groups:
            return key
        if acct_to_key:
            part = _iban_account_part(shba_key)
            if part and part in acct_to_key:
                return acct_to_key[part]
        return key
    if acct_to_key:
        text = normalize_digits(" ".join(
            str(row.get(f) or "") for f in ("beneficiary", "description", "account_code")))
        for run in re.findall(r"\d+", text):
            part = run.lstrip("0")
            if part and part in acct_to_key:
                return acct_to_key[part]
    name = (row.get("beneficiary") or "").strip() or (row.get("description") or "").strip()
    return ("name:" + name) if name else None

def match_payments(excel_rows: list[dict], pdf_input,
                   sources: list[dict] | None = None,
                   company_accounts=None) -> MatchResult:
    """تطبیق ردیف‌های اکسل با یک یا چند PDF بانکی.

    ``pdf_input`` می‌تواند لیست ردیف‌های یکپارچه‌شده (خروجی
    ``unify_pdf_rows`` برای چند فایل/بانک) یا یک ``BankResult`` تکی باشد.
    """
    if isinstance(pdf_input, (list, tuple)):
        pdf_rows = [dict(r) for r in pdf_input]
    elif pdf_input is None:
        pdf_rows = []
    else:
        bank_code = getattr(pdf_input, "bank_code", "") or ""
        bank_name = getattr(pdf_input, "title_fa", "") or bank_code
        pdf_rows = unify_pdf_rows(bank_code, bank_name, "", pdf_input)
        if sources is None:
            sources = [pdf_source_summary("", bank_code, bank_name, pdf_input, pdf_rows)]

    result = MatchResult(excel_rows=len(excel_rows), pdf_rows=len(pdf_rows),
                         sources=list(sources or []),
                         pdf_files=len(sources or []))

    # حساب‌های خودمان (ثبت‌شده در تنظیمات) برای اولویت تشخیص انتقالی:
    # شبای گیرنده‌ی جزو حساب‌های خودمان → انتقالی، وگرنه پرداخت.
    own_keys = _own_account_keys(company_accounts)

    # ---- تجمیع اکسل بر اساس شبا / شماره حساب طرف مقابل ----------------------
    # کلید گروه اکسل: شبای کامل اگر معتبر باشد؛ وگرنه شماره حساب داخلی طرف
    # مقابل (مثل 0116585271001 در دفتر ملت)؛ وگرنه نام. ردیف PDF ممکن است
    # همان حساب را به‌صورت شبا بدهد (IR94019...116585271001)؛ جزء حساب شبا
    # با شماره حساب داخلی اکسل یکی است و با acct_to_key به هم وصل می‌شوند.
    def _excel_key(r):
        if r["shba_key"]:
            return "shba:" + r["shba_key"]
        _raw_digits = re.sub(r"\D", "", normalize_digits(str(r.get("counterparty_account_raw") or "")))
        if 8 <= len(_raw_digits) <= 19 and _raw_digits.lstrip("0"):
            return "acct:" + _raw_digits.lstrip("0")
        if r["counterparty_name"]:
            return "name:" + r["counterparty_name"]
        return f"row:{r['excel_row']}"

    excel_groups: dict[str, dict] = {}
    for row in excel_rows:
        key = _excel_key(row)
        group = excel_groups.setdefault(key, {
            "key": key, "shba_key": row["shba_key"],
            "shba_display": row["shba_display"],
            "counterparty_name": row["counterparty_name"],
            "amount": 0, "rows": [],
        })
        group["amount"] += row["amount"]
        group["rows"].append(row)

    # نگاشت جزء حساب (بدون صفرهای اول) -> کلید گروه اکسل؛ اول شباهای کامل،
    # بعد شماره حساب‌های داخلی، تا مسیر PDF دارای شبا به گروه اکسل وصل شود.
    acct_to_key: dict[str, str] = {}
    for row in excel_rows:
        if row["shba_key"]:
            _p = _iban_account_part(row["shba_key"])
            if _p:
                acct_to_key.setdefault(_p, "shba:" + row["shba_key"])
    for row in excel_rows:
        _k = _excel_key(row)
        if _k.startswith("acct:"):
            acct_to_key.setdefault(_k[5:], _k)
    # نگاشت نام طرف مقابل -> کلید گروه اکسل (برای ردیف PDF که فقط نام دارد)
    name_to_key: dict[str, str] = {}
    for row in excel_rows:
        if row["counterparty_name"]:
            name_to_key.setdefault(row["counterparty_name"], _excel_key(row))
    # نامی که زیر چند کلید گروه مختلف آمده برای ردیف فقط‌نام مبهم است؛
    # نگاشت آن به اولین گروه قابل‌اعتماد نیست (مثلاً یک طرف مقابل با دو
    # دستور پرداخت و دو شبای جدا).
    name_to_keys: dict[str, set[str]] = {}
    for row in excel_rows:
        if row["counterparty_name"]:
            name_to_keys.setdefault(row["counterparty_name"], set()).add(_excel_key(row))

    # ---- اولویت شماره دستور پرداخت در شرح/سند (همه بانک‌ها) -------------------
    # قاعده: اگر مبلغ یک ردیف بدهکار PDF با مبلغ یک دستور پرداخت اکسل
    # برابر باشد و شمارهٔ آن دستور پرداخت (کامل و دقیق، نه زیررشته) در
    # شرح یا شماره سند یا نام ذینفع ردیف PDF دیده شود، پرداخت انجام‌شده
    # است — حتی اگر ردیف شبا نداشته باشد، شبایش با اکسل فرق داشته باشد،
    # یا نوع تراکنشش «انتقال» باشد. کلید گروه ردیف به همان دستور وصل
    # می‌شود تا تطبیق مبلغی عادی آن را با دستور جفت کند. کارمزدها مستثنا.
    # تکمیلی: ردیفِ بدون شبا که فقط یک نامزدِ شماره‌دستور دارد، حتی
    # بی‌تطبیق مبلغی هم به همان دستور وصل می‌شود.
    orders_by_no: dict[str, list[dict]] = {}
    for _r in excel_rows:
        _raw_no = normalize_digits(str(_r.get("payment_order_no") or "")).strip()
        # شماره دستورِ عددیِ اکسل ممکن است 108013.0 باشد و سلول ممکن است
        # پسوند/جداکننده داشته باشد؛ همهٔ توکن‌های عددی شماره ثبت می‌شوند.
        for _tok in re.findall(r"\d+", _raw_no):
            _ono = _tok.lstrip("0")
            if _ono:
                orders_by_no.setdefault(_ono, []).append(_r)
    if orders_by_no:
        for row in pdf_rows:
            if not (row.get("debit") or 0):
                continue
            if _row_category(row, own_keys) == "fee":
                continue
            _txn = re.sub(r"[\s\u200c\u200d\u200e\u200f\-]+", "",
                          (row.get("txn_type") or "").replace("ي", "ی").replace("ك", "ک"))
            if "کارمزد" in _txn and not _txn.startswith("حواله"):
                continue
            _text = normalize_digits(
                (row.get("description") or "") + " " + (row.get("serial") or "")
                + " " + (row.get("beneficiary") or ""))
            _tokens = {t.lstrip("0") for t in re.findall(r"\d+", _text)}
            _tokens.discard("")
            _cands = [ono for ono in orders_by_no if ono in _tokens]
            if not _cands:
                continue
            _debit = row.get("debit") or 0
            _chosen = None
            _orow = None
            for _ono in _cands:
                _orows = orders_by_no[_ono]
                _exact = next((_x for _x in _orows if _x["amount"] == _debit), None)
                if _exact is not None:
                    _chosen, _orow = _ono, _exact
                    break
                if sum(_x["amount"] for _x in _orows) == _debit:
                    _chosen, _orow = _ono, _orows[0]
                    break
            if _chosen is None:
                # بی‌تطبیق مبلغی: فقط وقتی ردیف شبا ندارد و نامزد یگانه است
                if (row.get("shba_key") or "") or len(_cands) != 1:
                    continue
                _chosen = _cands[0]
                _orow = orders_by_no[_chosen][0]
            row["_order_forced"] = True
            if _orow.get("shba_key"):
                row["shba_key"] = _orow["shba_key"]
                row["shba_display"] = _orow.get("shba_display") or ("IR" + _orow["shba_key"])
            elif _orow.get("counterparty_name"):
                _raw_digits = re.sub(r"\D", "", normalize_digits(str(_orow.get("counterparty_account_raw") or "")))
                if 8 <= len(_raw_digits) <= 19 and _raw_digits.lstrip("0"):
                    # گروه اکسل با کلید شماره حساب داخلی است؛ ذینفع را همان
                    # شماره حساب می‌گذاریم تا گروه‌بندی PDF به آن وصل شود.
                    row["beneficiary"] = str(_orow.get("counterparty_account_raw") or _orow["counterparty_name"])
                else:
                    row["beneficiary"] = _orow["counterparty_name"]
                row["shba_key"] = ""
                row["shba_display"] = ""

    # ---- تجمیع PDF بر اساس شبا (فقط بدهکار/برداشت) --------------------------
    pdf_groups: dict[str, dict] = {}
    for row in pdf_rows:
        debit = row.get("debit") or 0
        credit = row.get("credit") or 0
        # دسته‌های ۴ و ۵ : انتقالی/کارمزد بر اساس شرح/نوع تراکنش؛
        # این ردیف‌ها وارد تطبیق پرداخت‌ها (گروه‌های بدهکار) نمی‌شوند.
        row_cat = _row_category(row, own_keys)
        if row_cat != "fee" and row.get("_order_forced"):
            row_cat = None
        elif row_cat == "transfer" and _pdf_excel_key(row, excel_groups, acct_to_key) in excel_groups:
            # در اکسل برای همین شبا/نام دستور پرداخت ثبت شده → پرداخت
            # انجام‌شده است و وارد تطبیق می‌شود، حتی اگر گیرنده جزو
            # حساب‌های خودمان باشد یا نوع تراکنش «انتقال» باشد.
            row_cat = None
        if row_cat is not None:
            if debit or credit:
                entry = {
                    "date": row.get("date") or "",
                    "time": row.get("time") or "",
                    "description": row.get("description") or "",
                    "beneficiary": row.get("beneficiary") or "",
                    "debit": debit,
                    "credit": credit,
                    "serial": row.get("serial") or "",
                    "account_code": row.get("account_code") or "",
                    "branch": row.get("branch") or "",
                    "bank_name": row.get("bank_name") or "",
                    "source_file": row.get("source_file") or "",
                    "source_account": row.get("source_account") or "",
                    "source_file_index": row.get("source_file_index"),
                }
                if row_cat == "fee":
                    result.fees.append(entry)
                else:
                    result.transfers.append(entry)
            continue
        if debit and credit and debit == credit:
            result.both_debit_credit.append({
                "date": row.get("date") or "",
                "time": row.get("time") or "",
                "description": row.get("description") or "",
                "beneficiary": row.get("beneficiary") or "",
                "debit": debit,
                "credit": credit,
                "serial": row.get("serial") or "",
                "account_code": row.get("account_code") or "",
                "branch": row.get("branch") or "",
                "bank_name": row.get("bank_name") or "",
                "source_file": row.get("source_file") or "",
                "source_account": row.get("source_account") or "",
                "source_file_index": row.get("source_file_index"),
            })
            continue  # این ردیف در جمع بدهکار حساب نمی‌شود
        if not debit:
            continue
        shba_key = row.get("shba_key") or ""
        if not shba_key:
            # سازگاری با ردیف‌هایی که مستقیم پاس داده شده‌اند
            cand = row.get("beneficiary") or row.get("description") or ""
            shba_key = normalize_shba(cand) or shba_from_text(cand)
        key = None
        if shba_key and ("shba:" + shba_key) in excel_groups:
            key = "shba:" + shba_key
        elif shba_key and _iban_account_part(shba_key) in acct_to_key:
            key = acct_to_key[_iban_account_part(shba_key)]
        if key is None:
            _akey = _pdf_excel_key(row, excel_groups, acct_to_key)
            if _akey is not None and not _akey.startswith("name:"):
                key = _akey
        if key is None and shba_key:
            key = "shba:" + shba_key
        if shba_key:
            display = row.get("shba_display") or _display_for_shba(
                row.get("beneficiary"), shba_key)
        elif key in excel_groups and excel_groups[key]["shba_display"]:
            display = excel_groups[key]["shba_display"]
        else:
            display = ""
        if key is None:
            # بدهکار بدون شبا (کارمزد، بورس، انتقال بین حساب‌ها و...) — با نام/شرح
            name = (row.get("beneficiary") or "").strip()
            if not name:
                name = (row.get("description") or "").strip()
            if not name:
                name = f"{row.get('bank_name') or 'PDF'} ردیف {row.get('row_no') or '?'}"
            key = name_to_key.get(name) or ("name:" + name)
            if not display and key in excel_groups:
                display = excel_groups[key]["shba_display"]
        group = pdf_groups.setdefault(key, {
            "key": key, "shba_key": shba_key,
            "shba_display": display,
            "beneficiary": (row.get("beneficiary") or "").strip()
                           or (row.get("description") or "").strip(),
            "amount": 0, "rows": [], "banks": [], "files": [],
            "accounts": [], "file_indexes": [], "file_entries": [],
        })
        group["amount"] += debit
        group["rows"].append(row)
        bank = row.get("bank_name") or ""
        if bank and bank not in group["banks"]:
            group["banks"].append(bank)
        src = row.get("source_file") or ""
        if src and src not in group["files"]:
            group["files"].append(src)
        acct = row.get("source_account") or ""
        if acct and acct not in group["accounts"]:
            group["accounts"].append(acct)
        fidx = row.get("source_file_index")
        if fidx is not None and fidx not in group["file_indexes"]:
            group["file_indexes"].append(fidx)
        fentry = {"name": src, "index": fidx}
        if src and fentry not in group["file_entries"]:
            group["file_entries"].append(fentry)

    def _dedup_join(values):
        """اتصال با «، » بدون تکرار (هر شماره فقط یک بار، به ترتیب اولین ظهور)."""
        seen: list[str] = []
        for v in values:
            v = (v or "").strip()
            if v and v not in seen:
                seen.append(v)
        return "، ".join(seen)

    def _entry_fields(pg, eg, pdf_sub, excel_sub):
        """فیلدهای مشترک گزارش برای زیرمجموعه‌ی مشخصی از ردیف‌های یک گروه."""
        own_accounts = []
        excel_banks = []
        for r in (excel_sub or (eg["rows"] if eg else [])):
            acc = r.get("own_account") or ""
            if acc and acc not in own_accounts:
                own_accounts.append(acc)
            bnk = (r.get("source_bank") or "").strip()
            if bnk and bnk not in excel_banks:
                excel_banks.append(bnk)
        return {
            "shba": (pg or eg)["shba_display"] if (pg or eg) else "",
            "counterparty_name": (eg["counterparty_name"] if eg else "")
                                 or (pg["beneficiary"] if pg else ""),
            "own_accounts": "، ".join(own_accounts),
            "pdf_banks": ("، ".join(excel_banks) or ("، ".join(pg["banks"]) if pg else "")),
            "pdf_files": ("، ".join(pg["files"]) if pg else ""),
            "pdf_details": "\n".join(_pdf_detail(r) for r in pdf_sub),
            "payment_orders": _dedup_join(r["payment_order_no"] for r in excel_sub),
            "request_lists": _dedup_join(r["request_list"] for r in excel_sub),
            "source_accounts": "، ".join(own_accounts) or ("، ".join(pg["accounts"]) if pg else ""),
            "pdf_file_entries": [dict(f) for f in pg["file_entries"]] if pg else [],
            "pdf_count": len(pdf_sub),
            "excel_count": len(excel_sub),
        }

    comparison = []
    status_labels = {"matched": "مطابق", "unknown": "برداشت ناشناس",
                     "unpaid": "پرداخت انجام نشده"}
    matched_excel_ids: set[int] = set()
    matched_amount_by_key: dict[str, int] = {}

    def _add_comparison(entry, status, diff_kind):
        comparison.append({
            "shba": entry["shba"],
            "counterparty_name": entry["counterparty_name"],
            "pdf_banks": entry["pdf_banks"],
            "pdf_files": entry["pdf_files"],
            "pdf_amount": entry["pdf_amount"],
            "excel_amount": entry["excel_amount"],
            "difference": entry.get("difference", 0),
            "difference_kind": diff_kind,
            "status": status,
            "status_label": ("بر اساس مبلغ پیدا شده" if entry.get("amount_only")
                             else status_labels[status]),
            "amount_only": bool(entry.get("amount_only")),
            "pdf_count": entry["pdf_count"],
            "excel_count": entry["excel_count"],
            "payment_orders": entry["payment_orders"],
            "request_lists": entry["request_lists"],
            "source_accounts": entry.get("source_accounts", ""),
            "pdf_file_entries": entry.get("pdf_file_entries", []),
        })

    # ---- تطبیق درون‌گروهی: مبلغ دقیق تک‌به‌تک، سپس برابری جمع باقی‌مانده ----
    group_plans: dict[str, dict] = {}
    for key in sorted(set(pdf_groups) | set(excel_groups)):
        pg = pdf_groups.get(key)
        eg = excel_groups.get(key)
        pdf_rows_all = pg["rows"] if pg else []
        excel_rows_all = eg["rows"] if eg else []
        excel_by_amount: dict[int, list[int]] = {}
        for idx, r in enumerate(excel_rows_all):
            excel_by_amount.setdefault(r["amount"], []).append(idx)
        matched_pdf_idx: set[int] = set()
        matched_excel_idx: set[int] = set()
        for p_idx, prow in enumerate(pdf_rows_all):
            queue = excel_by_amount.get(prow.get("debit") or 0)
            if queue:
                matched_excel_idx.add(queue.pop(0))
                matched_pdf_idx.add(p_idx)
        rest_pdf_idx = [i for i in range(len(pdf_rows_all)) if i not in matched_pdf_idx]
        rest_excel_idx = [i for i in range(len(excel_rows_all)) if i not in matched_excel_idx]
        rest_pdf_amt = sum((pdf_rows_all[i].get("debit") or 0) for i in rest_pdf_idx)
        rest_excel_amt = sum(excel_rows_all[i]["amount"] for i in rest_excel_idx)
        if rest_pdf_idx and rest_excel_idx and rest_pdf_amt == rest_excel_amt:
            matched_pdf_idx.update(rest_pdf_idx)
            matched_excel_idx.update(rest_excel_idx)
            rest_pdf_idx, rest_excel_idx = [], []
        matched_pdf_rows = [pdf_rows_all[i] for i in sorted(matched_pdf_idx)]
        matched_excel_rows = [excel_rows_all[i] for i in sorted(matched_excel_idx)]
        matched_pdf_amt = sum((r.get("debit") or 0) for r in matched_pdf_rows)
        matched_excel_amt = sum(r["amount"] for r in matched_excel_rows)
        matched_amount_by_key[key] = matched_excel_amt
        for r in matched_excel_rows:
            matched_excel_ids.add(id(r))
        group_plans[key] = {
            "key": key, "pg": pg, "eg": eg,
            "matched_pdf_rows": matched_pdf_rows,
            "matched_excel_rows": matched_excel_rows,
            "matched_pdf_amt": matched_pdf_amt,
            "matched_excel_amt": matched_excel_amt,
            "rest_pdf_rows": [pdf_rows_all[i] for i in rest_pdf_idx],
            "rest_excel_rows": [excel_rows_all[i] for i in rest_excel_idx],
        }

    # ---- نجات با مبلغ تنها (اقتصاد نوین، وقتی هیچ شناسه‌ای نیست) ----------------
    # اگر ردیف بدهکار اقتصاد نوین شبا/شماره حساب گیرنده ندارد (شرح ممکن است
    # «حواله/دستورپرداخت» داشته باشد یا هیچ‌کدام)، با مبلغ به دستور پرداخت
    # باقی‌مانده وصل می‌شود: مبلغ یکتا = مطابق عادی؛ چند مبلغ مساوی =
    # جفت‌شدن به‌اجبار با برچسب «بر اساس مبلغ پیدا شده» و رنگ نارنجی.
    amount_only_excel_ids: set[int] = set()
    rescue_entries: list[dict] = []

    def _enbank_amount_candidate(prow):
        """(نامزد مبلغ‌تنها؟، کلمهٔ حواله/دستورپرداخت دارد؟) — None یعنی نه."""
        if (prow.get("bank_code") or "") != "enbank" or prow.get("_order_forced"):
            return None
        _k = _pdf_excel_key(prow, excel_groups, acct_to_key)
        if _k:
            if _k.startswith(("shba:", "acct:")) or _k in excel_groups:
                return None
            if _k.startswith("name:") and len(name_to_keys.get(_k[5:], ())) == 1:
                return None
        _text = normalize_digits((prow.get("description") or "") + " "
                                 + (prow.get("beneficiary") or ""))
        _compact = re.sub(r"[\s\u200c\u200d\u200e\u200f\-]+", "",
                          _text.replace("ي", "ی").replace("ك", "ک"))
        return ("حواله" in _compact) or ("دستورپرداخت" in _compact)

    _pdf_by_amt: dict[int, list] = {}
    _excel_by_amt: dict[int, list] = {}
    for _plan in group_plans.values():
        for _prow in _plan["rest_pdf_rows"]:
            _kw = _enbank_amount_candidate(_prow)
            if _kw is not None and (_prow.get("debit") or 0):
                _pdf_by_amt.setdefault(_prow["debit"], []).append((_plan, _prow, _kw))
        for _erow in _plan["rest_excel_rows"]:
            _excel_by_amt.setdefault(_erow["amount"], []).append((_plan, _erow))
    for _amt in sorted(set(_pdf_by_amt) & set(_excel_by_amt)):
        _plist = sorted(_pdf_by_amt[_amt], key=lambda t: 0 if t[2] else 1)
        _elist = _excel_by_amt[_amt]
        _unique = len(_plist) == 1 and len(_elist) == 1
        _combos: dict[tuple, dict] = {}
        for (_pplan, _prow, _kw), (_eplan, _erow) in zip(_plist, _elist):
            _combo = _combos.setdefault((_pplan["key"], _eplan["key"]),
                                         {"pg": _pplan["pg"], "eg": _eplan["eg"],
                                          "pdf": [], "excel": []})
            _combo["pdf"].append(_prow)
            _combo["excel"].append(_erow)
        for _combo in _combos.values():
            _entry = _entry_fields(_combo["pg"], _combo["eg"], _combo["pdf"], _combo["excel"])
            _entry["shba"] = _entry["shba"] or (_combo["eg"]["shba_display"] if _combo["eg"] else "")
            _entry.update({"pdf_amount": _amt * len(_combo["pdf"]),
                           "excel_amount": _amt * len(_combo["excel"]),
                           "difference": 0,
                           "source": "برابر" if _unique else "بر اساس مبلغ پیدا شده",
                           "amount_only": not _unique})
            rescue_entries.append(_entry)
            for _erow in _combo["excel"]:
                matched_excel_ids.add(id(_erow))
                if not _unique:
                    amount_only_excel_ids.add(id(_erow))
            if _combo["eg"]:
                _ekey = _combo["eg"]["key"]
                matched_amount_by_key[_ekey] = (matched_amount_by_key.get(_ekey, 0)
                                                + _amt * len(_combo["excel"]))
        _rescued_pdf = {id(pair[0][1]) for pair in zip(_plist, _elist)}
        _rescued_excel = {id(pair[1][1]) for pair in zip(_plist, _elist)}
        for _plan in group_plans.values():
            _plan["rest_pdf_rows"] = [r for r in _plan["rest_pdf_rows"]
                                      if id(r) not in _rescued_pdf]
            _plan["rest_excel_rows"] = [r for r in _plan["rest_excel_rows"]
                                        if id(r) not in _rescued_excel]

    # ---- نجات با مبلغ تنها، فاز جمع گروهی (یک برداشت = جمع چند ردیف اکسل) -------
    # اگر برداشت باقی‌ماندهٔ اقتصاد نوین شناسه‌ای ندارد ولی مبلغش با جمع
    # ردیف‌های باقی‌ماندهٔ یک دستور پرداخت اکسل (برای یک شبا) برابر است،
    # بر اساس مبلغ وصل می‌شود؛ چون استنتاج از جمع چند ردیف است، همیشه
    # نارنجی («بر اساس مبلغ پیدا شده») علامت می‌خورد.
    _units_by_sum: dict[int, list[dict]] = {}
    for _plan in group_plans.values():
        _units: dict[tuple, dict] = {}
        for _erow in _plan["rest_excel_rows"]:
            _ukey = (_plan["key"], _erow.get("payment_order_no") or "")
            _unit = _units.setdefault(_ukey, {"plan": _plan, "rows": [], "total": 0})
            _unit["rows"].append(_erow)
            _unit["total"] += _erow["amount"]
        for _unit in _units.values():
            if len(_unit["rows"]) >= 2 and _unit["total"]:
                _units_by_sum.setdefault(_unit["total"], []).append(_unit)
    _grouped_pdf_by_amt: dict[int, list] = {}
    for _plan in group_plans.values():
        for _prow in _plan["rest_pdf_rows"]:
            _kw = _enbank_amount_candidate(_prow)
            if _kw is not None and (_prow.get("debit") or 0):
                _grouped_pdf_by_amt.setdefault(_prow["debit"], []).append((_plan, _prow, _kw))
    _grouped_rescued_pdf: set[int] = set()
    _grouped_rescued_excel: set[int] = set()
    for _amt in sorted(set(_grouped_pdf_by_amt) & set(_units_by_sum)):
        _plist2 = sorted(_grouped_pdf_by_amt[_amt], key=lambda t: 0 if t[2] else 1)
        _units2 = sorted(_units_by_sum[_amt],
                         key=lambda u: min(r.get("excel_row") or 0 for r in u["rows"]))
        for (_pplan, _prow, _kw), _unit in zip(_plist2, _units2):
            _eplan = _unit["plan"]
            _entry = _entry_fields(_pplan["pg"], _eplan["eg"], [_prow], _unit["rows"])
            if _eplan["eg"]:
                _entry["shba"] = _eplan["eg"]["shba_display"] or _entry["shba"]
            _entry.update({"pdf_amount": _amt, "excel_amount": _amt,
                           "difference": 0,
                           "source": "بر اساس مبلغ پیدا شده",
                           "amount_only": True})
            rescue_entries.append(_entry)
            _grouped_rescued_pdf.add(id(_prow))
            for _erow in _unit["rows"]:
                matched_excel_ids.add(id(_erow))
                amount_only_excel_ids.add(id(_erow))
                _grouped_rescued_excel.add(id(_erow))
            _ekey = _eplan["key"]
            matched_amount_by_key[_ekey] = matched_amount_by_key.get(_ekey, 0) + _amt
    if _grouped_rescued_pdf or _grouped_rescued_excel:
        for _plan in group_plans.values():
            _plan["rest_pdf_rows"] = [r for r in _plan["rest_pdf_rows"]
                                      if id(r) not in _grouped_rescued_pdf]
            _plan["rest_excel_rows"] = [r for r in _plan["rest_excel_rows"]
                                        if id(r) not in _grouped_rescued_excel]

    # ---- صدور خروجی هر گروه + ورودی‌های نجات با مبلغ -----------------------------
    for key in sorted(group_plans):
        _plan = group_plans[key]
        pg, eg = _plan["pg"], _plan["eg"]
        matched_pdf_rows = _plan["matched_pdf_rows"]
        matched_excel_rows = _plan["matched_excel_rows"]
        rest_pdf_rows = _plan["rest_pdf_rows"]
        rest_excel_rows = _plan["rest_excel_rows"]
        rest_pdf_amt = sum((r.get("debit") or 0) for r in rest_pdf_rows)
        rest_excel_amt = sum(r["amount"] for r in rest_excel_rows)
        if matched_pdf_rows or matched_excel_rows:
            entry = _entry_fields(pg, eg, matched_pdf_rows, matched_excel_rows)
            entry.update({"pdf_amount": _plan["matched_pdf_amt"],
                          "excel_amount": _plan["matched_excel_amt"],
                          "difference": 0, "source": "برابر"})
            result.matched.append(entry)
            _add_comparison(entry, "matched", "برابر")
        if rest_pdf_rows:
            entry = _entry_fields(pg, eg, rest_pdf_rows, [])
            entry.update({"pdf_amount": rest_pdf_amt, "excel_amount": 0,
                          "difference": rest_pdf_amt,
                          "source": "فقط در PDF" if not eg else "مازاد PDF نسبت به اکسل"})
            result.unknown_withdrawals.append(entry)
            _add_comparison(entry, "unknown", entry["source"])
        if rest_excel_rows:
            entry = _entry_fields(pg, eg, [], rest_excel_rows)
            entry.update({"pdf_amount": 0, "excel_amount": rest_excel_amt,
                          "difference": rest_excel_amt,
                          "source": "فقط در اکسل" if not pg else "مازاد اکسل نسبت به PDF"})
            result.unpaid_payments.append(entry)
            _add_comparison(entry, "unpaid", entry["source"])
    for _entry in rescue_entries:
        result.matched.append(_entry)
        _add_comparison(_entry, "matched", _entry["source"])

    order = {"unpaid": 0, "matched": 1, "unknown": 2}
    result.comparison = sorted(
        comparison,
        key=lambda e: (order[e["status"]], -max(e["pdf_amount"], e["excel_amount"])),
    )

    # ---- وضعیت تک‌تک اقلام دستور پرداخت اکسل --------------------------------
    for row in excel_rows:
        key = _excel_key(row)
        group_pdf = pdf_groups[key]["amount"] if key in pdf_groups else 0
        group_excel = excel_groups[key]["amount"] if key in excel_groups else row["amount"]
        if id(row) in matched_excel_ids:
            item_status = "found"
            item_label = ("پیدا شد (بر اساس مبلغ)" if id(row) in amount_only_excel_ids
                          else "پیدا شد")
        elif group_pdf <= 0:
            item_status, item_label = "missing", "پیدا نشد"
        elif matched_amount_by_key.get(key, 0) > 0:
            # در این گروه پرداختی انجام شده ولی این قلم مشخص پرداخت نشده
            item_status, item_label = "missing", "پیدا نشد"
        elif group_pdf < group_excel:
            item_status, item_label = "partial", "ناقص (PDF کمتر)"
        else:
            item_status, item_label = "missing", "پیدا نشد"
        result.excel_items.append({
            "excel_row": row["excel_row"],
            "payment_order_no": row["payment_order_no"],
            "request_list": row["request_list"],
            "counterparty_name": row["counterparty_name"],
            "shba": row["shba_display"],
            "own_account": row["own_account"],
            "amount": row["amount"],
            "pdf_amount": group_pdf,
            "excel_group_amount": group_excel,
            "pdf_banks": ((row.get("source_bank") or "").strip()
                          or ("، ".join(pdf_groups[key]["banks"]) if key in pdf_groups else "")),
            "source_accounts": (row.get("own_account") or ""
                                or ("، ".join(pdf_groups[key]["accounts"]) if key in pdf_groups else "")),
            "pdf_files": ("، ".join(pdf_groups[key]["files"]) if key in pdf_groups else ""),
            "pdf_file_entries": ([dict(f) for f in pdf_groups[key]["file_entries"]]
                                 if key in pdf_groups else []),
            "status": item_status,
            "status_label": item_label,
            "amount_only": id(row) in amount_only_excel_ids,
        })
    return result




# ---------------------------------------------------------------------------
# گزارش اکسل
# ---------------------------------------------------------------------------

def _write_sheet(ws, title, subtitle, headers, rows, amount_cols=(), widths=None):
    ws.sheet_view.showGridLines = False
    n_cols = max(len(headers), 1)

    def merge_row(r, value, font, fill, align, height):
        if n_cols > 1:
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=n_cols)
        cell = ws.cell(row=r, column=1, value=value)
        cell.font = font
        cell.fill = fill
        cell.alignment = align
        ws.row_dimensions[r].height = height

    merge_row(1, title, TITLE_FONT, TITLE_FILL,
              Alignment(horizontal="center", vertical="center"), 34)
    merge_row(2, subtitle, SUB_FONT, TITLE_FILL,
              Alignment(horizontal="center", vertical="center", wrap_text=True),
              20 if len(str(subtitle)) <= 110 else 42)
    ws.row_dimensions[3].height = 6

    header_row = 4
    for col_idx, label in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=label)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.border = BORDER
        cell.alignment = RTL_ALIGN
    ws.row_dimensions[header_row].height = 32

    r = header_row + 1
    for i, row in enumerate(rows):
        for col_idx, value in enumerate(row, start=1):
            cell = ws.cell(row=r, column=col_idx, value=value)
            cell.border = BORDER
            cell.alignment = RTL_ALIGN
            cell.font = CELL_FONT
            if col_idx - 1 in amount_cols and isinstance(value, int):
                cell.number_format = AMOUNT_NUM_FMT
                cell.font = NUMBER_FONT
            if i % 2 == 1:
                cell.fill = ALT_FILL
        ws.row_dimensions[r].height = 26
        r += 1

    if widths:
        for col_idx, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(col_idx)].width = w
    ws.freeze_panes = f"A{header_row + 1}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = 5
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return r


def build_match_xlsx(match: MatchResult, output_path: str,
                     excel_name: str, pdf_name: str) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill

    wb = Workbook()

    # ---- خلاصه ---------------------------------------------------------------
    ws = wb.active
    ws.title = "خلاصه"
    gen = f"اکسل: {excel_name}   |   {match.pdf_files} فایل PDF: {pdf_name}"
    unknown_sum = sum(e["difference"] for e in match.unknown_withdrawals)
    unpaid_sum = sum(e["difference"] for e in match.unpaid_payments)
    both_sum = sum(e["debit"] for e in match.both_debit_credit)
    matched_sum = sum(e["pdf_amount"] for e in match.matched)

    summary_headers = ["دسته", "تعداد", "مبلغ"]
    summary_rows = [
        ["پرداخت‌های انجام نشده (دسته ۳)", len(match.unpaid_payments), unpaid_sum],
        ["تطبیق‌شده (مطابق در اکسل و PDF)", len(match.matched), matched_sum],
        ["برداشت‌های ناشناس (دسته ۲)", len(match.unknown_withdrawals), unknown_sum],
        ["مبالغ هم‌زمان در بدهکار و بستانکار (دسته ۱)", len(match.both_debit_credit), both_sum],
        ["انتقالی‌ها (دسته ۴)", len(match.transfers),
         sum((e.get("debit") or 0) + (e.get("credit") or 0) for e in match.transfers)],
        ["کارمزدها (دسته ۵)", len(match.fees),
         sum((e.get("debit") or 0) + (e.get("credit") or 0) for e in match.fees)],
    ]
    _write_sheet(ws, "گزارش مقایسه‌ی دفتر پرداخت با صورت‌حساب بانکی", gen,
                 summary_headers, summary_rows, amount_cols={2}, widths=[52, 14, 24])
    r = 4 + 1 + len(summary_rows) + 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    c = ws.cell(row=r, column=1,
                value=f"ردیف اکسل: {match.excel_rows}    ردیف PDF: {match.pdf_rows}    "
                      f"فایل PDF: {match.pdf_files}    "
                      f"توجه: ردیف‌های دسته‌ی ۱ مبلغشان در جمع بدهکار لحاظ نشده است.")
    c.font = FOOT_FONT
    c.alignment = Alignment(horizontal="center", vertical="center")

    # ---- فایل‌های PDF واردشده ---------------------------------------------------
    ws_src = wb.create_sheet("فایل‌های PDF")
    src_rows = [[i + 1, s["filename"], s["bank_name"], s.get("account") or "", s["pages"], s["rows"],
                 s["out_total"], s["in_total"]]
                for i, s in enumerate(match.sources)]
    _write_sheet(ws_src, "فایل‌های PDF واردشده در مقایسه",
                 "همه‌ی صورت‌حساب‌های بانک‌های مختلف در یک مقایسه تجمیع شده‌اند.",
                 ["ردیف", "نام فایل PDF", "بانک تشخیص‌داده‌شده", "شماره حساب صورتحساب",
                  "تعداد صفحه", "تعداد ردیف", "جمع بدهکار/برداشت", "جمع بستانکار/واریز"],
                 src_rows, amount_cols={6, 7}, widths=[8, 42, 24, 20, 12, 12, 24, 24])

    # ---- دسته ۱ ---------------------------------------------------------------
    ws1 = wb.create_sheet("دسته۱-بدهکارو‌بستانکار")
    rows1 = [[i + 1, e["date"], e["time"], e["description"], e["beneficiary"], e["debit"],
              e["credit"], e["serial"], e["branch"],
              e.get("bank_name") or "", e.get("source_account") or "",
              e.get("source_file") or ""]
             for i, e in enumerate(match.both_debit_credit)]
    _write_sheet(ws1, "دسته‌ی ۱: مبلغ هم‌زمان در بدهکار و بستانکار",
                 "این ردیف‌ها مبلغ یکسان در هر دو ستون بدهکار و بستانکار دارند — نیازمند بررسی.",
                 ["ردیف", "تاریخ", "زمان", "شرح", "واریزکننده/ذینفع", "بدهکار", "بستانکار",
                  "شماره سریال", "شعبه", "نام بانک مبدا", "حساب بانکی ما", "نام فایل PDF"],
                 rows1, amount_cols={5, 6}, widths=[8, 14, 12, 34, 30, 20, 20, 16, 20, 20, 18, 28])

    # ---- دسته ۲ و ۳ -----------------------------------------------------------
    headers23 = ["ردیف", "شبا / حساب طرف مقابل", "نام طرف مقابل", "نام بانک مبدا",
                 "حساب بانکی ما", "نام فایل PDF", "شماره حساب بانکی (اکسل)",
                 "مبلغ PDF (بدهکار)", "مبلغ اکسل", "اختلاف",
                 "منبع اختلاف", "تعداد ردیف PDF", "تعداد ردیف اکسل", "شماره دستور پرداخت",
                 "لیست شماره درخواست پرداخت", "جزئیات ردیف‌های PDF"]

    def rows23(entries):
        out = []
        for i, e in enumerate(entries):
            out.append([i + 1, e["shba"], e["counterparty_name"],
                        e.get("pdf_banks", ""), e.get("source_accounts", ""),
                        e.get("pdf_files", ""), e["own_accounts"],
                        e["pdf_amount"], e["excel_amount"], e["difference"], e["source"],
                        e["pdf_count"], e["excel_count"], e["payment_orders"],
                        e["request_lists"], e["pdf_details"]])
        return out

    widths23 = [8, 30, 24, 20, 18, 28, 20, 18, 18, 18, 22, 13, 13, 24, 24, 44]

    ws2 = wb.create_sheet("برداشت‌های ناشناس")
    _write_sheet(ws2, "دسته‌ی ۲: برداشت‌های ناشناس",
                 "مبالغی که در صورت‌حساب (PDF) بدهکار شده‌اند اما در دفتر پرداخت اکسل نیستند (یا مازاد PDF)."
                 " در صورت چند بانک، سهم هر شبا/نام در PDF تجمیع شده است.",
                 headers23, rows23(match.unknown_withdrawals),
                 amount_cols={7, 8, 9}, widths=widths23)

    ws3 = wb.create_sheet("پرداخت‌های انجام نشده")
    _write_sheet(ws3, "دسته‌ی ۳: پرداخت‌های انجام نشده",
                 "مبالغی که در دفتر پرداخت اکسل ثبت شده‌اند اما در صورت‌حساب (PDF) پرداخت نشده‌اند (یا مازاد اکسل).",
                 headers23, rows23(match.unpaid_payments),
                 amount_cols={7, 8, 9}, widths=widths23)

    # ---- دسته‌های ۴ و ۵  ------------------------------------
    cat_headers = ["ردیف", "تاریخ", "زمان", "شرح", "واریزکننده/ذینفع", "بدهکار",
                   "بستانکار", "شماره سریال", "شعبه", "نام بانک مبدا",
                   "حساب بانکی ما", "نام فایل PDF"]

    def _cat_rows(entries):
        return [[i + 1, e["date"], e["time"], e["description"], e["beneficiary"], e["debit"],
                 e["credit"], e["serial"], e["branch"],
                 e.get("bank_name") or "", e.get("source_account") or "",
                 e.get("source_file") or ""]
                for i, e in enumerate(entries)]

    def _color_sheet(ws, fill, n_cols):
        for col in range(1, n_cols + 1):
            ws.cell(row=1, column=col).fill = fill
            ws.cell(row=2, column=col).fill = fill
            ws.cell(row=4, column=col).fill = fill

    ws5t = wb.create_sheet("دسته۴-انتقالی")
    _write_sheet(ws5t, "دسته‌ی ۴: انتقالی‌ها",
                 "ردیف‌های انتقالی (اولویت با شبای گیرنده است: اگر شبای گیرنده جزو حساب‌های ثبت‌شده‌ی خودمان باشد انتقالی است، حتی اگر نوع تراکنش «حواله» باشد؛ اگر گیرنده خارجی باشد پرداخت است، حتی اگر نوع تراکنش «انتقال» باشد) مگر اینکه در اکسل برای همان شبا دستور پرداخت باشد که پرداخت انجام‌شده حساب می‌شود؛ در تطبیق پرداخت‌ها وارد نمی‌شوند.",
                 cat_headers, _cat_rows(match.transfers),
                 amount_cols={5, 6}, widths=[8, 14, 12, 34, 30, 20, 20, 16, 20, 20, 18, 28])
    _color_sheet(ws5t, PatternFill("solid", fgColor="2563EB"), len(cat_headers))

    fee_rows = _cat_rows(match.fees)
    if match.fees:
        fee_rows.append(["جمع کارمزدها", "", "", "", "",
                         sum(e["debit"] for e in match.fees),
                         sum(e["credit"] for e in match.fees), "", "", "", "", ""])

    ws6f = wb.create_sheet("دسته۵-کارمزد")
    _write_sheet(ws6f, "دسته‌ی ۵: کارمزدها",
                 "ردیف‌های کارمزد (اقتصاد نوین: «کارمزد» در شرح؛ توسعه صادرات: نوع تراکنش با «کارمزد»)؛ در تطبیق پرداخت‌ها وارد نمی‌شوند.",
                 cat_headers, fee_rows,
                 amount_cols={5, 6}, widths=[8, 14, 12, 34, 30, 20, 20, 16, 20, 20, 18, 28])
    _color_sheet(ws6f, PatternFill("solid", fgColor="9333EA"), len(cat_headers))

    # ---- تطبیق‌شده -------------------------------------------------------------
    ws4 = wb.create_sheet("تطبیق‌شده")
    mrows = [[i + 1, e["shba"], e["counterparty_name"], e.get("pdf_banks", ""),
              e.get("source_accounts", ""), e.get("pdf_files", ""),
              e["own_accounts"], e["pdf_amount"],
              e["payment_orders"], e["request_lists"]] for i, e in enumerate(match.matched)]
    _write_sheet(ws4, "تطبیق‌شده‌ها", "مبالغ این شباها در اکسل و کل PDFهای واردشده برابر است.",
                 ["ردیف", "شبا", "نام طرف مقابل", "نام بانک مبدا", "حساب بانکی ما",
                  "نام فایل PDF", "شماره حساب بانکی (اکسل)", "مبلغ",
                  "شماره دستور پرداخت", "لیست شماره درخواست پرداخت"],
                 mrows, amount_cols={7}, widths=[8, 30, 24, 20, 18, 28, 20, 20, 24, 24])

    # ترتیب شیت‌ها: پرداخت‌های انجام نشده، تطبیق‌شده، برداشت‌های ناشناس، دسته‌های ۱/۴/۵
    wb._sheets = [ws, ws_src, ws3, ws4, ws2, ws1, ws5t, ws6f]

    wb.save(output_path)
