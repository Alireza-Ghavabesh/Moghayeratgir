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
    """تشخیص ستون از روی سرستون نرمال‌شده (بدون فاصله)."""
    if not compact:
        return None
    if ("نامطرفمقابل" in compact or "نامتامین" in compact or "نامتأمین" in compact
            or "نامذینفع" in compact):
        return "counterparty_name"
    if "شبا" in compact or "طرفمقابل" in compact:
        return "counterparty_account"
    if "دستورپرداخت" in compact:
        return "payment_order_no"
    if "درخواستپرداخت" in compact:
        return "request_list"
    if "مبلغ" in compact:
        return "amount"
    if "شمارهحساببانکی" in compact or "حساببانکی" in compact:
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
# تطبیق
# ---------------------------------------------------------------------------

@dataclass
class MatchResult:
    both_debit_credit: list = field(default_factory=list)   # دسته ۱
    unknown_withdrawals: list = field(default_factory=list)  # دسته ۲: برداشت‌های ناشناس
    unpaid_payments: list = field(default_factory=list)      # دسته ۳: پرداخت‌های انجام نشده
    matched: list = field(default_factory=list)
    excel_rows: int = 0
    pdf_rows: int = 0


def _pdf_detail(row: dict) -> str:
    parts = [row.get("date") or "", row.get("description") or "",
             ("سریال: " + str(row["serial"])) if row.get("serial") else ""]
    return " | ".join(p for p in parts if p)


def match_payments(excel_rows: list[dict], pdf_result) -> MatchResult:
    """تطبیق ردیف‌های اکسل با نتیجه‌ی استخراج PDF (آداپتور بانک)."""
    result = MatchResult(excel_rows=len(excel_rows), pdf_rows=len(pdf_result.rows))

    # ---- تجمیع PDF بر اساس شبا (فقط بدهکار) --------------------------------
    pdf_groups: dict[str, dict] = {}
    for row in pdf_result.rows:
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
            })
            continue  # این ردیف در جمع بدهکار حساب نمی‌شود
        if not debit:
            continue
        beneficiary = (row.get("beneficiary") or "").strip()
        shba_key = normalize_shba(beneficiary)
        if shba_key:
            key = "shba:" + shba_key
            display = _shba_display(beneficiary, shba_key)
        else:
            # بدهکار بدون شبا (کارمزد، بورس و...) — با نام ذینفع گروه‌بندی می‌شود
            key = "name:" + beneficiary
            display = ""
        group = pdf_groups.setdefault(key, {
            "key": key, "shba_key": shba_key,
            "shba_display": display, "beneficiary": beneficiary,
            "amount": 0, "rows": [],
        })
        group["amount"] += debit
        group["rows"].append(row)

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
            "pdf_details": "\n".join(_pdf_detail(r) for r in pdf_rows),
            "payment_orders": "، ".join(r["payment_order_no"] for r in excel_g_rows
                                        if r["payment_order_no"]),
            "request_lists": "، ".join(r["request_list"] for r in excel_g_rows
                                       if r["request_list"]),
            "pdf_count": len(pdf_rows),
            "excel_count": len(excel_g_rows),
        }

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
            result.matched.append(entry)
        elif pdf_amount > excel_amount:
            entry["difference"] = pdf_amount - excel_amount
            entry["source"] = "فقط در PDF" if not eg else "مازاد PDF نسبت به اکسل"
            result.unknown_withdrawals.append(entry)
        elif excel_amount > pdf_amount:
            entry["difference"] = excel_amount - pdf_amount
            entry["source"] = "فقط در اکسل" if not pg else "مازاد اکسل نسبت به PDF"
            result.unpaid_payments.append(entry)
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
              Alignment(horizontal="center", vertical="center", wrap_text=True), 20)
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
    gen = f"اکسل: {excel_name}   |   PDF: {pdf_name}"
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
                      f"توجه: ردیف‌های دسته‌ی ۱ مبلغشان در جمع بدهکار لحاظ نشده است.")
    c.font = FOOT_FONT
    c.alignment = Alignment(horizontal="center", vertical="center")

    # ---- دسته ۱ ---------------------------------------------------------------
    ws1 = wb.create_sheet("دسته۱-بدهکارو‌بستانکار")
    rows1 = [[i + 1, e["date"], e["time"], e["description"], e["beneficiary"], e["debit"],
              e["credit"], e["serial"], e["branch"]]
             for i, e in enumerate(match.both_debit_credit)]
    _write_sheet(ws1, "دسته‌ی ۱: مبلغ هم‌زمان در بدهکار و بستانکار",
                 "این ردیف‌ها مبلغ یکسان در هر دو ستون بدهکار و بستانکار دارند — نیازمند بررسی.",
                 ["ردیف", "تاریخ", "زمان", "شرح", "واریزکننده/ذینفع", "بدهکار", "بستانکار",
                  "شماره سریال", "شعبه"],
                 rows1, amount_cols={5, 6}, widths=[8, 14, 12, 34, 30, 20, 20, 16, 20])

    # ---- دسته ۲ و ۳ -----------------------------------------------------------
    headers23 = ["ردیف", "شبا / حساب طرف مقابل", "نام طرف مقابل", "شماره حساب بانکی (اکسل)",
                 "مبلغ PDF (بدهکار)", "مبلغ اکسل", "اختلاف", "منبع اختلاف",
                 "تعداد ردیف PDF", "تعداد ردیف اکسل", "شماره دستور پرداخت",
                 "لیست شماره درخواست پرداخت", "جزئیات ردیف‌های PDF"]

    def rows23(entries):
        out = []
        for i, e in enumerate(entries):
            out.append([i + 1, e["shba"], e["counterparty_name"], e["own_accounts"],
                        e["pdf_amount"], e["excel_amount"], e["difference"], e["source"],
                        e["pdf_count"], e["excel_count"], e["payment_orders"],
                        e["request_lists"], e["pdf_details"]])
        return out

    widths23 = [8, 30, 24, 20, 18, 18, 18, 22, 13, 13, 24, 24, 44]

    ws2 = wb.create_sheet("برداشت‌های ناشناس")
    _write_sheet(ws2, "دسته‌ی ۲: برداشت‌های ناشناس",
                 "مبالغی که در صورت‌حساب (PDF) بدهکار شده‌اند اما در دفتر پرداخت اکسل نیستند (یا مازاد PDF).",
                 headers23, rows23(match.unknown_withdrawals),
                 amount_cols={4, 5, 6}, widths=widths23)

    ws3 = wb.create_sheet("پرداخت‌های انجام نشده")
    _write_sheet(ws3, "دسته‌ی ۳: پرداخت‌های انجام نشده",
                 "مبالغی که در دفتر پرداخت اکسل ثبت شده‌اند اما در صورت‌حساب (PDF) پرداخت نشده‌اند (یا مازاد اکسل).",
                 headers23, rows23(match.unpaid_payments),
                 amount_cols={4, 5, 6}, widths=widths23)

    # ---- تطبیق‌شده -------------------------------------------------------------
    ws4 = wb.create_sheet("تطبیق‌شده")
    mrows = [[i + 1, e["shba"], e["counterparty_name"], e["own_accounts"], e["pdf_amount"],
              e["payment_orders"], e["request_lists"]] for i, e in enumerate(match.matched)]
    _write_sheet(ws4, "تطبیق‌شده‌ها", "مبالغ این شباها در اکسل و PDF برابر است.",
                 ["ردیف", "شبا", "نام طرف مقابل", "شماره حساب بانکی (اکسل)", "مبلغ",
                  "شماره دستور پرداخت", "لیست شماره درخواست پرداخت"],
                 mrows, amount_cols={4}, widths=[8, 30, 24, 20, 20, 28, 28])

    wb.save(output_path)
