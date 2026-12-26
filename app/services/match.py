"""
مقایسه‌ی دفتر پرداخت اکسل با صورت‌حساب بانکی (PDF).

ورودی اکسل (دفتر پرداخت) ستون‌های زیر را دارد:
    شماره دستور پرداخت | مبلغ | شماره حساب بانکی (خودمان) |
    شماره حساب بانکی طرف مقابل (شبا) | لیست شماره درخواست پرداخت | نام طرف مقابل

مبنای تطبیق «شبا» است: مبالغ اکسل برای هر شبا جمع زده می‌شود و با «مجموع
بدهکار» همان شخص در PDF مقایسه می‌شود (ستون بدهکار PDF به‌ازای هر نفر،
مجموع واریزی/برداشت‌هاست، نه هر تراکنش تکی).

سه دسته‌ی گزارش:
    ۱) مبلغ هم‌زمان در بدهکار و بستانکار (یکسان) — ثبت و اطلاع‌رسانی.
    ۲) «برداشت‌های ناشناس»: مبلغ در PDF هست ولی در اکسل نیست (یا مازاد PDF).
    ۳) «پرداخت‌های انجام نشده»: مبلغ در اکسل هست ولی در PDF نیست (یا مازاد اکسل).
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

def unify_pdf_rows(bank_code: str, bank_name: str, filename: str, result) -> list[dict]:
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
        elif bank_code == "saderat":
            # شبا در نوار زیر هر ردیف (ستون iban) است
            iban = _text_from_cell(raw.get("iban"))
            shba_key = normalize_shba(iban) or shba_from_text(iban) or shba_from_text(desc)
            shba_raw = iban or desc
            beneficiary = desc if _HAS_FA_RE.search(desc) else (txn_type or desc)
        elif bank_code == "enbank":
            # شبا در متن شرح تراکنش است
            shba_key = shba_from_text(desc)
            shba_raw = desc
            beneficiary = desc
        elif bank_code == "refah":
            shba_key = shba_from_text(desc)
            shba_raw = desc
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


def match_payments(excel_rows: list[dict], pdf_input,
                   sources: list[dict] | None = None) -> MatchResult:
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

    # ---- تجمیع PDF بر اساس شبا (فقط بدهکار/برداشت) --------------------------
    pdf_groups: dict[str, dict] = {}
    for row in pdf_rows:
        debit = row.get("debit") or 0
        credit = row.get("credit") or 0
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
            })
            continue  # این ردیف در جمع بدهکار حساب نمی‌شود
        if not debit:
            continue
        shba_key = row.get("shba_key") or ""
        if not shba_key:
            # سازگاری با ردیف‌هایی که مستقیم پاس داده شده‌اند
            cand = row.get("beneficiary") or row.get("description") or ""
            shba_key = normalize_shba(cand) or shba_from_text(cand)
        if shba_key:
            key = "shba:" + shba_key
            display = row.get("shba_display") or _display_for_shba(
                row.get("beneficiary"), shba_key)
        else:
            # بدهکار بدون شبا (کارمزد، بورس، انتقال بین حساب‌ها و...) — با نام/شرح
            name = (row.get("beneficiary") or "").strip()
            if not name:
                name = (row.get("description") or "").strip()
            if not name:
                name = f"{row.get('bank_name') or 'PDF'} ردیف {row.get('row_no') or '?'}"
            key = "name:" + name
            display = ""
        group = pdf_groups.setdefault(key, {
            "key": key, "shba_key": shba_key,
            "shba_display": display,
            "beneficiary": (row.get("beneficiary") or "").strip()
                           or (row.get("description") or "").strip(),
            "amount": 0, "rows": [], "banks": [], "files": [],
        })
        group["amount"] += debit
        group["rows"].append(row)
        bank = row.get("bank_name") or ""
        if bank and bank not in group["banks"]:
            group["banks"].append(bank)
        src = row.get("source_file") or ""
        if src and src not in group["files"]:
            group["files"].append(src)

    # ---- تجمیع اکسل بر اساس شبا --------------------------------------------
    excel_groups: dict[str, dict] = {}
    for row in excel_rows:
        if row["shba_key"]:
            key = "shba:" + row["shba_key"]
        elif row["counterparty_name"]:
            key = "name:" + row["counterparty_name"]
        else:
            key = f"row:{row['excel_row']}"
        group = excel_groups.setdefault(key, {
            "key": key, "shba_key": row["shba_key"],
            "shba_display": row["shba_display"],
            "counterparty_name": row["counterparty_name"],
            "amount": 0, "rows": [],
        })
        group["amount"] += row["amount"]
        group["rows"].append(row)

    def common_fields(pg, eg):
        pdf_rows = pg["rows"] if pg else []
        excel_g_rows = eg["rows"] if eg else []
        own_accounts = []
        for r in excel_g_rows:
            acc = r.get("own_account") or ""
            if acc and acc not in own_accounts:
                own_accounts.append(acc)
        return {
            "shba": (pg or eg)["shba_display"] if (pg or eg) else "",
            "counterparty_name": (eg["counterparty_name"] if eg else "")
                                 or (pg["beneficiary"] if pg else ""),
            "own_accounts": "، ".join(own_accounts),
            "pdf_banks": "، ".join(pg["banks"]) if pg else "",
            "pdf_files": "، ".join(pg["files"]) if pg else "",
            "pdf_details": "\n".join(_pdf_detail(r) for r in pdf_rows),
            "payment_orders": "، ".join(r["payment_order_no"] for r in excel_g_rows
                                        if r["payment_order_no"]),
            "request_lists": "، ".join(r["request_list"] for r in excel_g_rows
                                       if r["request_list"]),
            "pdf_count": len(pdf_rows),
            "excel_count": len(excel_g_rows),
        }

    comparison = []
    status_by_key: dict[str, str] = {}
    status_labels = {"matched": "مطابق", "unknown": "برداشت ناشناس",
                     "unpaid": "پرداخت انجام نشده"}
    for key in sorted(set(pdf_groups) | set(excel_groups)):
        pg = pdf_groups.get(key)
        eg = excel_groups.get(key)
        # تطبیق بر اساس شبا وقتی کلیدها از نوع نام باشند هم نام‌محور است؛
        # شباهای PDF و اکسل هر دو با پیشوند shba: ساخته شده‌اند.
        pdf_amount = pg["amount"] if pg else 0
        excel_amount = eg["amount"] if eg else 0
        entry = common_fields(pg, eg)
        entry.update({"pdf_amount": pdf_amount, "excel_amount": excel_amount})

        if pg and eg and pdf_amount == excel_amount:
            status = "matched"
            result.matched.append(entry)
        elif pdf_amount > excel_amount:
            status = "unknown"
            entry["difference"] = pdf_amount - excel_amount
            entry["source"] = "فقط در PDF" if not eg else "مازاد PDF نسبت به اکسل"
            result.unknown_withdrawals.append(entry)
        else:
            status = "unpaid"
            entry["difference"] = excel_amount - pdf_amount
            entry["source"] = "فقط در اکسل" if not pg else "مازاد اکسل نسبت به PDF"
            result.unpaid_payments.append(entry)

        status_by_key[key] = status
        comparison.append({
            "shba": entry["shba"],
            "counterparty_name": entry["counterparty_name"],
            "pdf_banks": entry["pdf_banks"],
            "pdf_files": entry["pdf_files"],
            "pdf_amount": pdf_amount,
            "excel_amount": excel_amount,
            "difference": entry.get("difference", 0),
            "difference_kind": entry.get("source", "برابر"),
            "status": status,
            "status_label": status_labels[status],
            "pdf_count": entry["pdf_count"],
            "excel_count": entry["excel_count"],
            "payment_orders": entry["payment_orders"],
        })

    order = {"matched": 0, "unknown": 1, "unpaid": 2}
    result.comparison = sorted(
        comparison,
        key=lambda e: (order[e["status"]], -max(e["pdf_amount"], e["excel_amount"])),
    )

    # ---- وضعیت تک‌تک اقلام دستور پرداخت اکسل --------------------------------
    for row in excel_rows:
        if row["shba_key"]:
            key = "shba:" + row["shba_key"]
        elif row["counterparty_name"]:
            key = "name:" + row["counterparty_name"]
        else:
            key = f"row:{row['excel_row']}"
        status = status_by_key.get(key, "unpaid")
        group_pdf = pdf_groups[key]["amount"] if key in pdf_groups else 0
        group_excel = excel_groups[key]["amount"] if key in excel_groups else row["amount"]
        if status == "matched":
            item_status, item_label = "found", "پیدا شد"
        elif status == "unknown":
            item_status, item_label = "found-extra", "پیدا شد (PDF بیشتر)"
        elif group_pdf <= 0:
            item_status, item_label = "missing", "پیدا نشد"
        else:
            item_status, item_label = "partial", "ناقص (PDF کمتر)"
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
            "pdf_banks": ("، ".join(pdf_groups[key]["banks"]) if key in pdf_groups else ""),
            "status": item_status,
            "status_label": item_label,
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
        ["مبالغ هم‌زمان در بدهکار و بستانکار (دسته ۱)", len(match.both_debit_credit), both_sum],
        ["برداشت‌های ناشناس (دسته ۲)", len(match.unknown_withdrawals), unknown_sum],
        ["پرداخت‌های انجام نشده (دسته ۳)", len(match.unpaid_payments), unpaid_sum],
        ["تطبیق‌شده (مطابق در اکسل و PDF)", len(match.matched), matched_sum],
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
    src_rows = [[i + 1, s["filename"], s["bank_name"], s["pages"], s["rows"],
                 s["out_total"], s["in_total"]]
                for i, s in enumerate(match.sources)]
    _write_sheet(ws_src, "فایل‌های PDF واردشده در مقایسه",
                 "همه‌ی صورت‌حساب‌های بانک‌های مختلف در یک مقایسه تجمیع شده‌اند.",
                 ["ردیف", "نام فایل PDF", "بانک تشخیص‌داده‌شده", "تعداد صفحه",
                  "تعداد ردیف", "جمع بدهکار/برداشت", "جمع بستانکار/واریز"],
                 src_rows, amount_cols={5, 6}, widths=[8, 42, 24, 12, 12, 24, 24])

    # ---- دسته ۱ ---------------------------------------------------------------
    ws1 = wb.create_sheet("دسته۱-بدهکارو‌بستانکار")
    rows1 = [[i + 1, e["date"], e["time"], e["description"], e["beneficiary"], e["debit"],
              e["credit"], e["serial"], e["branch"],
              " — ".join(p for p in (e.get("bank_name") or "", e.get("source_file") or "") if p)]
             for i, e in enumerate(match.both_debit_credit)]
    _write_sheet(ws1, "دسته‌ی ۱: مبلغ هم‌زمان در بدهکار و بستانکار",
                 "این ردیف‌ها مبلغ یکسان در هر دو ستون بدهکار و بستانکار دارند — نیازمند بررسی.",
                 ["ردیف", "تاریخ", "زمان", "شرح", "واریزکننده/ذینفع", "بدهکار", "بستانکار",
                  "شماره سریال", "شعبه", "بانک / فایل PDF"],
                 rows1, amount_cols={5, 6}, widths=[8, 14, 12, 34, 30, 20, 20, 16, 20, 28])

    # ---- دسته ۲ و ۳ -----------------------------------------------------------
    headers23 = ["ردیف", "شبا / حساب طرف مقابل", "نام طرف مقابل", "بانک / فایل PDF (طرف PDF)",
                 "شماره حساب بانکی (اکسل)", "مبلغ PDF (بدهکار)", "مبلغ اکسل", "اختلاف",
                 "منبع اختلاف", "تعداد ردیف PDF", "تعداد ردیف اکسل", "شماره دستور پرداخت",
                 "لیست شماره درخواست پرداخت", "جزئیات ردیف‌های PDF"]

    def rows23(entries):
        out = []
        for i, e in enumerate(entries):
            out.append([i + 1, e["shba"], e["counterparty_name"],
                        e.get("pdf_banks", ""), e["own_accounts"],
                        e["pdf_amount"], e["excel_amount"], e["difference"], e["source"],
                        e["pdf_count"], e["excel_count"], e["payment_orders"],
                        e["request_lists"], e["pdf_details"]])
        return out

    widths23 = [8, 30, 24, 24, 20, 18, 18, 18, 22, 13, 13, 24, 24, 44]

    ws2 = wb.create_sheet("برداشت‌های ناشناس")
    _write_sheet(ws2, "دسته‌ی ۲: برداشت‌های ناشناس",
                 "مبالغی که در صورت‌حساب (PDF) بدهکار شده‌اند اما در دفتر پرداخت اکسل نیستند (یا مازاد PDF)."
                 " در صورت چند بانک، سهم هر شبا/نام در PDF تجمیع شده است.",
                 headers23, rows23(match.unknown_withdrawals),
                 amount_cols={5, 6, 7}, widths=widths23)

    ws3 = wb.create_sheet("پرداخت‌های انجام نشده")
    _write_sheet(ws3, "دسته‌ی ۳: پرداخت‌های انجام نشده",
                 "مبالغی که در دفتر پرداخت اکسل ثبت شده‌اند اما در صورت‌حساب (PDF) پرداخت نشده‌اند (یا مازاد اکسل).",
                 headers23, rows23(match.unpaid_payments),
                 amount_cols={5, 6, 7}, widths=widths23)

    # ---- تطبیق‌شده -------------------------------------------------------------
    ws4 = wb.create_sheet("تطبیق‌شده")
    mrows = [[i + 1, e["shba"], e["counterparty_name"], e.get("pdf_banks", ""),
              e["own_accounts"], e["pdf_amount"],
              e["payment_orders"], e["request_lists"]] for i, e in enumerate(match.matched)]
    _write_sheet(ws4, "تطبیق‌شده‌ها", "مبالغ این شباها در اکسل و کل PDFهای واردشده برابر است.",
                 ["ردیف", "شبا", "نام طرف مقابل", "بانک / فایل PDF (طرف PDF)",
                  "شماره حساب بانکی (اکسل)", "مبلغ",
                  "شماره دستور پرداخت", "لیست شماره درخواست پرداخت"],
                 mrows, amount_cols={5}, widths=[8, 30, 24, 24, 20, 20, 28, 28])

    wb.save(output_path)
