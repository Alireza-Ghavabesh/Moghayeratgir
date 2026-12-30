"""
Bank Statement Converter — FastAPI web app.

Upload bank statements (PDF), pick the bank, press «شروع» and receive an
Excel (.xlsx) with the statement's table data. Data is stored in a local
SQLite file — appending only; nothing is ever deleted or overwritten.
"""

from __future__ import annotations

import asyncio
import base64
import json
import logging
import re
import uuid
from contextlib import asynccontextmanager
from datetime import datetime, timezone
from pathlib import Path
from urllib.parse import quote

from fastapi import FastAPI, File, Form, Request, UploadFile
from fastapi.staticfiles import StaticFiles
from fastapi.responses import (
    FileResponse, HTMLResponse, JSONResponse, RedirectResponse, StreamingResponse,
)
from fastapi.templating import Jinja2Templates

from app import config
from app.db import (
    get_connection, ensure_schema,
    create_batch, create_upload, set_upload_status, finalize_batch,
    add_transaction, get_batch, list_uploads_for_batch, get_upload,
    list_transactions, list_recent_uploads, list_banks,
    list_bank_accounts, add_bank_account, delete_bank_account,
    bank_accounts_by_code, normalize_account_number,
)
from app.db import get_setting, set_setting
from app.extraction import BANKS
from app.extraction.detect import (
    extract_bank_pdf, detect_bank_code, extract_header_account,
    extract_header_account_any, registered_account_ok, UnsupportedBankError,
)
from app.services.match import (
    build_match_xlsx, match_payments, pdf_source_summary, read_ledger_excel,
    unify_pdf_rows,
)
from app.services.xlsx import build_xlsx

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s: %(message)s")
logger = logging.getLogger("bank_app")

templates = Jinja2Templates(directory=str(Path(__file__).parent / "templates"))


# ---------------------------------------------------------------------------
# Lifespan
# ---------------------------------------------------------------------------

@asynccontextmanager
async def lifespan(app):
    ensure_schema()
    config.UPLOADS_DIR.mkdir(parents=True, exist_ok=True)
    config.LOG_DIR.mkdir(parents=True, exist_ok=True)
    yield


app = FastAPI(title="تبدیل‌دهنده‌ی گزارشات بانکی", lifespan=lifespan)

# Static assets (CSS, fonts, favicon)
app.mount("/static", StaticFiles(directory=str(Path(__file__).parent / "static")), name="static")


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def safe_filename(name: str) -> str:
    name = Path(name).name
    name = re.sub(r"[^\w.\-() ]", "_", name, flags=re.UNICODE)
    return name or "file.pdf"


def now_iso() -> str:
    return datetime.now(timezone.utc).isoformat()


def _error_redirect(path: str, message: str, param: str = "error", anchor: str = ""):
    url = f"{path}?{param}={quote(message)}"
    if anchor:
        url += f"#{anchor}"
    return RedirectResponse(url=url, status_code=303)


# ---------------------------------------------------------------------------
# Pages
# ---------------------------------------------------------------------------

@app.get("/", response_class=HTMLResponse)
async def index(request: Request, error: str | None = None,
                match_error: str | None = None):
    # فهرست بانک‌های پشتیبانی‌شده از رجیستری آداپتورها می‌آید (نه از جدول DB)
    # تا بانک تازه‌اضافه‌شده بی‌درنگ در دراپ‌داون بیاید و بانک حذف‌شده نماند؛
    # جدول banks در DB فقط برای سوابق تاریخی نگهداری می‌شود (seed فقط درج است).
    table_view = {}
    conn = get_connection()
    try:
        ensure_schema(conn)
        filter_mode = get_setting(conn, "filter_mode", "browser") or "browser"
        table_view = _load_table_view(conn)
    finally:
        conn.close()
    banks = [{"code": a.code, "name_fa": a.name_fa} for a in BANKS.values()]
    return templates.TemplateResponse(request, "index.html",
                                      {"banks": banks, "error": error,
                                       "match_error": match_error, "filter_mode": filter_mode,
                                       "table_view": table_view})


@app.get("/settings", response_class=HTMLResponse)
async def settings_page(request: Request, error: str | None = None,
                        msg: str | None = None):
    """تنظیمات: شماره‌حساب‌های خود شرکت برای هر بانک (چک دوم تشخیص خودکار)."""
    conn = get_connection()
    try:
        ensure_schema(conn)
        grouped = bank_accounts_by_code(conn)
        filter_mode = get_setting(conn, "filter_mode", "browser") or "browser"
        created = {(r["bank_code"], r["account_number"]): r["created_at"]
                   for r in list_bank_accounts(conn)}
    finally:
        conn.close()
    banks = [{"code": a.code, "name_fa": a.name_fa,
              "accounts": [{"account_number": acct,
                            "created_at": created.get((a.code, acct), "")}
                           for acct in sorted(grouped.get(a.code, set()))]}
             for a in BANKS.values()]
    return templates.TemplateResponse(request, "settings.html",
                                      {"banks": banks, "error": error, "msg": msg, "filter_mode": filter_mode})


@app.post("/settings/filter-mode")
async def settings_set_filter_mode(filter_mode: str = Form(...)):
    """منبع فیلتر جدول‌های نتیجه: مرورگر یا دیتابیس (سرور)."""
    if filter_mode not in ("browser", "database"):
        return _error_redirect("/settings", "گزینه‌ی منبع فیلتر معتبر نیست")
    conn = get_connection()
    try:
        ensure_schema(conn)
        set_setting(conn, "filter_mode", filter_mode)
    finally:
        conn.close()
    label = "مرورگر" if filter_mode == "browser" else "دیتابیس"
    return _error_redirect("/settings",
                           f"منبع فیلتر جدول‌ها روی «{label}» تنظیم شد",
                           param="msg")


@app.post("/settings/accounts")
async def settings_add_account(bank_code: str = Form(...),
                               account_numbers: str = Form(...)):
    """ثبت گروهی شماره‌حساب‌ها: هر خط (یا جداشده با کاما/نقطه‌ویرگول) یک حساب."""
    if bank_code not in BANKS:
        return RedirectResponse(
            f"/settings?error={quote('بانک معتبر نیست')}", status_code=303)
    tokens = [t for t in re.split(r"[\n\r,;]+", account_numbers or "") if t.strip()]
    if not tokens:
        return RedirectResponse(
            f"/settings?error={quote('شماره حسابی وارد نشده است')}", status_code=303)
    conn = get_connection()
    try:
        ensure_schema(conn)
        existing = {r["account_number"]
                    for r in list_bank_accounts(conn, bank_code)}
        added = duplicates = invalid = 0
        for token in tokens:
            acct = normalize_account_number(token)
            if not acct:
                invalid += 1
                continue
            if acct in existing:
                duplicates += 1
                continue
            add_bank_account(conn, bank_code, acct)
            existing.add(acct)
            added += 1
    finally:
        conn.close()
    msg = f"{added} حساب ثبت شد"
    if duplicates:
        msg += f" — {duplicates} تکراری رد شد"
    if invalid:
        msg += f" — {invalid} نامعتبر رد شد"
    return RedirectResponse(
        f"/settings?msg={quote(msg)}", status_code=303)


@app.post("/settings/accounts/delete")
async def settings_delete_account(bank_code: str = Form(...),
                                  account_number: str = Form(...)):
    conn = get_connection()
    try:
        ensure_schema(conn)
        delete_bank_account(conn, bank_code, account_number)
    finally:
        conn.close()
    return RedirectResponse(
        f"/settings?msg={quote('شماره حساب حذف شد')}", status_code=303)


_TABLE_VIEW_TABLES = ("comparison", "excel_items", "both_items",
                      "transfer_items", "fee_items")


def _load_table_view(conn) -> dict:
    """نمای ذخیره‌شدهٔ جدول‌های نتیجه (مرتب‌سازی و فیلتر ستون‌ها) از دیتابیس."""
    try:
        data = json.loads(get_setting(conn, "table_view", "") or "")
    except Exception:
        return {}
    return data if isinstance(data, dict) else {}


def _clean_table_view_patch(patch: dict) -> dict:
    """صحت‌سنجی ورودی نمای جدول: نام جدول/فیلد، جهت مرتب‌سازی و طول مقادیر."""
    out: dict = {}
    sorts = patch.get("sorts") if isinstance(patch, dict) else None
    if isinstance(sorts, dict):
        clean_sorts = {}
        for table, val in sorts.items():
            if table not in _TABLE_VIEW_TABLES or not isinstance(val, dict):
                continue
            raw_keys = val.get("keys")
            items = raw_keys if isinstance(raw_keys, list) else [val]
            keys = []
            seen = set()
            for item in items[:11]:
                if not isinstance(item, dict):
                    continue
                field = str(item.get("field") or "")[:60]
                if field and field not in seen and re.fullmatch(r"[A-Za-z0-9_]+", field):
                    seen.add(field)
                    keys.append({"field": field,
                                 "dir": -1 if item.get("dir") in (-1, "-1") else 1})
            if keys:
                clean_sorts[table] = {"keys": keys}
        out["sorts"] = clean_sorts
    filters = patch.get("filters") if isinstance(patch, dict) else None
    if isinstance(filters, dict):
        clean_filters = {}
        for table, val in filters.items():
            if table in _TABLE_VIEW_TABLES and isinstance(val, dict):
                per = {}
                for field, value in val.items():
                    field = str(field)[:60]
                    value = str(value or "")[:200]
                    if re.fullmatch(r"[A-Za-z0-9_]+", field) and value.strip():
                        per[field] = value
                if per:
                    clean_filters[table] = per
        out["filters"] = clean_filters
    return out


@app.post("/settings/table-view")
async def settings_table_view(request: Request):
    """ذخیرهٔ نمای جدول‌های نتیجه (مرتب‌سازی ستون‌ها و فیلترها) در دیتابیس.

    بدنه: ``{"sorts": {"comparison": {"keys": [{"field": "pdf_amount", "dir": -1}]}},
    "filters": {"comparison": {"status_label": "..."}}}`` — هر بخش اگر
    فرستاده شود جایگزین قبلی می‌شود. صفحهٔ اصلی آن را هنگام بارگذاری به
    جدول‌های تازه می‌آورد.
    """
    try:
        patch = await request.json()
    except Exception:
        patch = {}
    if not isinstance(patch, dict):
        patch = {}
    clean = _clean_table_view_patch(patch)
    conn = get_connection()
    try:
        ensure_schema(conn)
        current = _load_table_view(conn)
        current.update(clean)
        set_setting(conn, "table_view", json.dumps(current, ensure_ascii=False))
    finally:
        conn.close()
    return JSONResponse({"ok": True})


@app.get("/documentation", response_class=HTMLResponse)
async def docs_page(request: Request):
    """مستندات برنامه: روش تشخیص/استخراج/تطبیق هر بانک (صفحه ایستا)."""
    banks = [{"code": a.code, "name_fa": a.name_fa} for a in BANKS.values()]
    return templates.TemplateResponse(request, "docs.html", {"banks": banks})


@app.get("/history", response_class=HTMLResponse)
async def history(request: Request):
    conn = get_connection()
    uploads = list_recent_uploads(conn, 50)
    banks = list_banks(conn)
    conn.close()
    bank_map = {b["code"]: b["name_fa"] for b in banks}
    return templates.TemplateResponse(request, "history.html",
                                      {"uploads": uploads, "bank_map": bank_map})


@app.post("/extract")
async def extract_files(request: Request,
                       bank_code: str = Form(...),
                       files: list[UploadFile] = File(...)):
    bank = BANKS.get(bank_code)
    if bank is None:
        return _error_redirect("/", "نوع بانک معتبر نیست — لطفاً دوباره انتخاب کنید")

    file_list = [f for f in files if f and f.filename]
    if not file_list:
        return _error_redirect("/", "هیچ فایلی انتخاب نشد")

    # save to uploads folder (append-only: new uuid-prefixed names, never overwrite)
    config.UPLOADS_DIR.mkdir(parents=True, exist_ok=True)
    batch_id = str(uuid.uuid4())
    saved_files: list[tuple[str, str, int, str]] = []

    for f in file_list:
        data = await f.read()
        size = len(data)
        if size == 0:
            continue
        if size > config.MAX_UPLOAD_BYTES:
            return _error_redirect("/", f"حجم «{f.filename}» بیش از حد مجاز است")
        if not f.filename.lower().endswith(".pdf"):
            return _error_redirect("/", "فایل‌ها باید PDF باشند")
        original = safe_filename(f.filename)
        stored = f"{batch_id[:8]}_{uuid.uuid4().hex[:8]}_{original}"
        stored_path = config.UPLOADS_DIR / stored
        stored_path.write_bytes(data)
        saved_files.append((original, stored, size, str(stored_path)))

    if not saved_files:
        return _error_redirect("/", "هیچ فایل معتبری دریافت نشد")

    # DB: batch + uploads (append-only)
    conn = get_connection()
    try:
        create_batch(conn, batch_id, bank_code, len(saved_files))
        for original, stored, size, _abs in saved_files:
            create_upload(conn, batch_id, bank_code, original, stored, size)
        conn.commit()
    except Exception as e:
        logger.error("batch creation failed: %s", e)
        conn.close()
        return _error_redirect("/", "خطا در ثبت فایل‌ها در دیتابیس")

    failed = 0
    for original, stored, size, abs_path in saved_files:
        upload_row = conn.execute(
            "SELECT id FROM uploads WHERE batch_id=? AND stored_filename=?",
            (batch_id, stored),
        ).fetchone()
        upload_id = upload_row["id"]
        try:
            result = bank.extract(abs_path)
            rows = result.rows

            for idx, row in enumerate(rows):
                add_transaction(conn, upload_id, idx, "data",
                                json.dumps(row, ensure_ascii=False))
            for idx, totals_row in enumerate(result.totals or []):
                add_transaction(conn, upload_id, len(rows) + idx, "totals",
                                json.dumps(totals_row, ensure_ascii=False))

            set_upload_status(conn, upload_id, "done", page_count=result.pages,
                              row_count=len(rows), error=None)
            conn.commit()
            logger.info("upload %s done: %d rows", original, len(rows))
        except Exception as e:
            logger.exception("extraction failed for %s", original)
            failed += 1
            try:
                set_upload_status(conn, upload_id, "failed", error=str(e))
                conn.commit()
            except Exception:
                conn.rollback()

    batch_status = "done" if failed == 0 else ("partial" if failed < len(saved_files) else "failed")
    try:
        finalize_batch(conn, batch_id, batch_status,
                       error=None if failed == 0 else f"{failed} فایل ناموفق")
        conn.commit()
    finally:
        conn.close()

    return RedirectResponse(url=f"/batches/{batch_id}", status_code=303)


MAX_MATCH_PDF_FILES = 50


# ---- پردازش دومرحله‌ای مقایسه (تشخیص بانک ← استخراج/مقایسه) -------------------
# وضعیت هر اجرا در حافظه نگه داشته می‌شود تا فرانت‌اند بتواند مرحله‌به‌مرحله
# پیشرفت را نشان دهد؛ همه‌ی داده‌ها هنگام پردازش در RAM هستند و مقایسه سریع است.

_MATCH_JOBS: dict[str, dict] = {}


class _MatchJobError(ValueError):
    """خطای مرحله‌ای مقایسه که به کاربر نمایش داده می‌شود."""


def _job_set(job: dict | None, **kw) -> None:
    if job is not None:
        job.update(kw)


def _create_match_job(saved_pdfs) -> tuple[str, dict]:
    # حذف اجراهای تمام‌شده‌ی قدیمی برای جلوگیری از رشد بی‌نهایت حافظه
    while len(_MATCH_JOBS) > 50:
        oldest_done = next((k for k, v in _MATCH_JOBS.items() if v.get("done")), None)
        if oldest_done is None:
            break
        _MATCH_JOBS.pop(oldest_done, None)
    job_id = uuid.uuid4().hex[:16]
    job = {
        "job_id": job_id,
        "stage": "detect",
        "message": "مرحله ۱: تشخیص بانک هر فایل PDF…",
        "done": False,
        "error": None,
        "files": [{"filename": name, "bank_code": None, "bank_name": None,
                   "account": None, "status": "pending", "error": None}
                  for name, _ in saved_pdfs],
        "result": None,
        "paths": [str(p) for _, p in saved_pdfs],
    }
    _MATCH_JOBS[job_id] = job
    return job_id, job


def _run_match_job(job, excel_original, excel_path, saved_pdfs, forced_bank,
                   registered_accounts, tmp_xlsx: Path, want_b64: bool) -> dict:
    """اجرای همگام مقایسه با گزارش مرحله‌ای؛ خروجی payload موفقیت.

    ``saved_pdfs``: لیست ``(original_name, path)`` — فایل‌ها از قبل ذخیره‌اند.
    در صورت خطای کاربرپسند ``_MatchJobError`` پرتاب می‌کند.
    """
    states = job["files"] if job is not None else [{} for _ in saved_pdfs]
    try:
        # ---- مرحله ۱: تشخیص بانک هر PDF (+ چک شماره حساب سربرگ) ----------
        detected: list[tuple[str, str, str, str]] = []
        failed: list[dict] = []
        for idx, (original, pdf_path) in enumerate(saved_pdfs):
            st = states[idx]
            st.update(status="detecting", error=None)
            try:
                code = forced_bank or None
                account = None
                if not code:
                    # چک اول: شماره حساب سربرگ در تنظیمات کدام بانک ثبت شده؟
                    any_acct = extract_header_account_any(pdf_path)
                    if any_acct:
                        for reg_code, accts in (registered_accounts or {}).items():
                            if reg_code in BANKS and any_acct in accts:
                                code, account = reg_code, any_acct
                                break
                if not code:
                    code = detect_bank_code(pdf_path)
                if not code or code not in BANKS:
                    raise UnsupportedBankError(
                        "بانک این فایل PDF شناسایی نشد. بانک‌های پشتیبانی‌شده: "
                        + "، ".join(a.name_fa for a in BANKS.values()))
                if account is None:
                    account = extract_header_account(pdf_path, code)
                if not registered_account_ok(code, account, registered_accounts):
                    raise UnsupportedBankError(
                        f"شماره صورتحساب سپرده «{account or 'نامشخص'}» برای "
                        f"{BANKS[code].name_fa} در تنظیمات ثبت نشده است")
                st.update(status="detected", bank_code=code,
                          bank_name=BANKS[code].name_fa, account=account)
                detected.append((original, pdf_path, code, account or ""))
            except Exception as e:
                logger.warning("match stage1: detect failed for %s: %s", original, e)
                st.update(status="failed", error=str(e))
                failed.append({"filename": original, "error": str(e)})
        if not detected:
            detail = "؛ ".join(f"{x['filename']}: {x['error']}" for x in failed)
            raise _MatchJobError(
                "از هیچ‌کدام از فایل‌های PDF داده‌ای استخراج نشد"
                + (" — " + detail if detail else ""))

        # ---- مرحله ۲: استخراج اطلاعات و مقایسه ----------------------------
        _job_set(job, stage="process",
                 message="مرحله ۲: استخراج اطلاعات از PDFها و مقایسه با اکسل…")
        try:
            ledger_rows = read_ledger_excel(excel_path)
        except Exception as e:
            logger.exception("reading ledger failed")
            raise _MatchJobError("خطا در خواندن فایل اکسل: " + str(e)) from e

        sources: list[dict] = []
        unified_rows: list[dict] = []
        for original, pdf_path, code, account in detected:
            idx = next(i for i, (n, _) in enumerate(saved_pdfs) if n == original)
            st = states[idx]
            st.update(status="processing")
            try:
                adapter = BANKS[code]
                pdf_result = adapter.extract(pdf_path)
                rows = unify_pdf_rows(code, adapter.name_fa, original, pdf_result,
                                      source_account=account or "", file_index=idx)
                sources.append(pdf_source_summary(
                    original, code, adapter.name_fa, pdf_result, rows))
                unified_rows.extend(rows)
                st.update(status="processed")
            except Exception as e:
                logger.warning("match: pdf extract failed for %s: %s", original, e)
                st.update(status="failed", error=str(e))
                failed.append({"filename": original, "error": str(e)})
        if not sources:
            detail = "؛ ".join(f"{x['filename']}: {x['error']}" for x in failed)
            raise _MatchJobError(
                "از هیچ‌کدام از فایل‌های PDF داده‌ای استخراج نشد"
                + (" — " + detail if detail else ""))

        # ---- مرحله ۳: ساخت گزارش -------------------------------------------
        _job_set(job, stage="report", message="مرحله ۳: ساخت گزارش…")
        try:
            match = match_payments(ledger_rows, unified_rows, sources=sources,
                                   company_accounts=[a for accts in
                                                     (registered_accounts or {}).values()
                                                     for a in accts])
            pdf_label = "، ".join(
                f"{s['filename']} ({s['bank_name']})" for s in sources)
            build_match_xlsx(match, str(tmp_xlsx), excel_original, pdf_label)
        except Exception as e:
            logger.exception("matching failed")
            try:
                tmp_xlsx.unlink(missing_ok=True)
            except Exception:
                pass
            raise _MatchJobError("خطا در مقایسه‌ی فایل‌ها: " + str(e)) from e

        logger.info(
            "match done: excel=%s pdfs=%d (%s) failed_pdfs=%d both=%d unknown=%d unpaid=%d matched=%d",
            excel_original, len(sources),
            ", ".join(f"{s['filename']}:{s['bank_code']}" for s in sources),
            len(failed),
            len(match.both_debit_credit),
            len(match.unknown_withdrawals), len(match.unpaid_payments),
            len(match.matched))
        if match.both_debit_credit:
            logger.warning(
                "match: %d PDF row(s) have equal debit & credit — see category 1 in the report",
                len(match.both_debit_credit),
            )

        download_name = f"گزارش_مقایسه_{Path(excel_original).stem}.xlsx"
        summary = {
            "both": len(match.both_debit_credit),
            "both_amount": sum(e.get("debit") or 0 for e in match.both_debit_credit),
            "unknown": len(match.unknown_withdrawals),
            "unknown_amount": sum(e["difference"] for e in match.unknown_withdrawals),
            "unpaid": len(match.unpaid_payments),
            "unpaid_amount": sum(e["difference"] for e in match.unpaid_payments),
            "matched": len(match.matched),
            "matched_amount": sum(e["pdf_amount"] for e in match.matched),
            "transfers": len(match.transfers),
            "transfers_amount": sum((e.get("debit") or 0) + (e.get("credit") or 0)
                                     for e in match.transfers),
            "fees": len(match.fees),
            "fees_amount": sum((e.get("debit") or 0) + (e.get("credit") or 0)
                                for e in match.fees),
            "groups": len(match.comparison),
            "excel_rows": match.excel_rows,
            "pdf_rows": match.pdf_rows,
            "pdf_files": len(sources),
            "pdf_failed": len(failed),
            "pdf_out_total": sum(s["out_total"] for s in sources),
            "pdf_in_total": sum(s["in_total"] for s in sources),
        }
        payload = {
            "ok": True,
            "filename": download_name,
            "summary": summary,
            "comparison": match.comparison,
            "excel_items": match.excel_items,
            "both_items": match.both_debit_credit,
            "transfer_items": match.transfers,
            "fee_items": match.fees,
            "sources": sources,
            "pdf_errors": failed,
            "excel_name": excel_original,
            "pdf_name": pdf_label,
        }
        if want_b64:
            try:
                payload["report_b64"] = base64.b64encode(
                    tmp_xlsx.read_bytes()).decode("ascii")
            finally:
                try:
                    tmp_xlsx.unlink()
                except Exception:
                    logger.warning("could not remove temp match xlsx %s", tmp_xlsx)
        _job_set(job, stage="done", done=True, result=payload,
                 message="پایان — گزارش آماده است")
        return payload
    except _MatchJobError as e:
        _job_set(job, stage="error", done=True, error=str(e), message="خطا در پردازش")
        raise
    except Exception as e:
        logger.exception("match job failed")
        _job_set(job, stage="error", done=True, error=str(e), message="خطا در پردازش")
        raise _MatchJobError(str(e)) from e


@app.post("/match")
async def match_files(request: Request,
                      bank_code: str = Form("melli"),
                      excel_file: UploadFile = File(...),
                      pdf_files: list[UploadFile] = File(default=[]),
                      pdf_file: UploadFile | None = File(default=None)):
    """مقایسه‌ی دفتر پرداخت اکسل با صورت‌حساب PDF.

    انتخاب بانک برای تشخیص/استخراج از رابط کاربری دریافت می‌شود.
    """
    wants_json = "application/json" in (request.headers.get("accept") or "").lower()

    def _match_error(message: str):
        if wants_json:
            return JSONResponse({"ok": False, "error": message}, status_code=422)
        return _error_redirect("/", message, param="match_error", anchor="match")

    forced_bank = (bank_code or "").strip().lower()
    if forced_bank in ("", "auto"):
        forced_bank = ""
    elif forced_bank not in BANKS:
        return _match_error("نوع بانک معتبر نیست — لطفاً دوباره انتخاب کنید")

    incoming = [f for f in (pdf_files or []) if f and f.filename]
    if pdf_file is not None and pdf_file.filename:
        incoming.append(pdf_file)

    if not excel_file.filename or not excel_file.filename.lower().endswith((".xlsx", ".xlsm")):
        return _match_error("فایل اکسل باید با پسوند .xlsx باشد")
    if not incoming:
        return _match_error("حداقل یک فایل PDF صورت‌حساب بانکی انتخاب کنید")
    if len(incoming) > MAX_MATCH_PDF_FILES:
        return _match_error(
            f"حداکثر {MAX_MATCH_PDF_FILES} فایل PDF در هر مقایسه پشتیبانی می‌شود")
    for f in incoming:
        if not f.filename.lower().endswith(".pdf"):
            return _match_error(f"فایل «{f.filename}» باید PDF باشد")

    excel_data = await excel_file.read()
    if not excel_data:
        return _match_error("فایل اکسل خالی است")
    if len(excel_data) > config.MAX_UPLOAD_BYTES:
        return _match_error("حجم فایل اکسل بیش از حد مجاز (۲۰ مگابایت) است")

    pdf_payloads: list[tuple[str, bytes]] = []
    for f in incoming:
        data = await f.read()
        if not data:
            return _match_error(f"فایل «{f.filename}» خالی است")
        if len(data) > config.MAX_UPLOAD_BYTES:
            return _match_error(f"حجم فایل «{f.filename}» بیش از حد مجاز (۲۰ مگابایت) است")
        pdf_payloads.append((safe_filename(f.filename), data))

    # ذخیره‌ی فقط-افزودنی (مثل بقیه‌ی آپلودها — هرگز بازنویسی نمی‌شود)
    config.UPLOADS_DIR.mkdir(parents=True, exist_ok=True)
    uid = uuid.uuid4().hex[:8]
    excel_original = safe_filename(excel_file.filename)
    excel_path = config.UPLOADS_DIR / f"match_{uid}_{excel_original}"
    excel_path.write_bytes(excel_data)

    saved_pdfs: list[tuple[str, Path]] = []
    for idx, (original, data) in enumerate(pdf_payloads):
        pdf_path = config.UPLOADS_DIR / f"match_{uid}_{idx}_{original}"
        pdf_path.write_bytes(data)
        saved_pdfs.append((original, pdf_path))

    tmp_dir = config.UPLOADS_DIR / ".tmp"
    tmp_dir.mkdir(parents=True, exist_ok=True)
    tmp_xlsx = tmp_dir / f"match_{uid}.xlsx"

    # شماره‌حساب‌های ثبت‌شده در تنظیمات (چک دوم تشخیص خودکار)
    conn = get_connection()
    try:
        ensure_schema(conn)
        registered_accounts = bank_accounts_by_code(conn)
    finally:
        conn.close()

    saved_str = [(name, str(path)) for name, path in saved_pdfs]

    if wants_json:
        # اجرای دومرحله‌ای پس‌زمینه؛ فرانت‌اند پیشرفت را با polling می‌خواند
        job_id, job = _create_match_job(saved_pdfs)

        async def _runner():
            try:
                await asyncio.to_thread(
                    _run_match_job, job, excel_original, str(excel_path),
                    saved_str, forced_bank, registered_accounts, tmp_xlsx, True)
            except Exception:
                pass  # خطا داخل وضعیت job ثبت شده است

        asyncio.create_task(_runner())
        return JSONResponse({"ok": True, "job_id": job_id,
                             "status_url": f"/match/jobs/{job_id}"})

    # حالت بدون JS: اجرای همگام و دانلود مستقیم فایل گزارش (مثل قبل)
    try:
        _run_match_job(None, excel_original, str(excel_path), saved_str,
                       forced_bank, registered_accounts, tmp_xlsx, False)
    except _MatchJobError as e:
        try:
            tmp_xlsx.unlink(missing_ok=True)
        except Exception:
            pass
        return _match_error(str(e))

    def _iter(path: Path):
        try:
            with open(path, "rb") as fh:
                while True:
                    chunk = fh.read(1 << 16)
                    if not chunk:
                        break
                    yield chunk
        finally:
            try:
                path.unlink()
            except Exception:
                logger.warning("could not remove temp match xlsx %s", path)

    return StreamingResponse(
        _iter(tmp_xlsx),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition":
                 f'attachment; filename="match_report_{uid}.xlsx"; '
                 f"filename*=UTF-8''{quote(f'گزارش_مقایسه_{Path(excel_original).stem}.xlsx')}"},
    )


@app.get("/match/jobs/{job_id}")
async def match_job_status(job_id: str):
    """وضعیت اجرای دومرحله‌ای مقایسه (polling فرانت‌اند)."""
    job = _MATCH_JOBS.get(job_id)
    if job is None:
        return JSONResponse({"ok": False, "error": "اجرای موردنظر یافت نشد"},
                            status_code=404)
    return JSONResponse({
        "ok": True,
        "job_id": job["job_id"],
        "stage": job["stage"],
        "message": job["message"],
        "done": job["done"],
        "error": job["error"],
        "files": job["files"],
        "result": job["result"] if job["done"] and not job["error"] else None,
    })


# ---- فیلتر سمت سرور/دیتابیس جدول‌های نتیجه -----------------------------------

_FILTER_DIGIT_TABLE = str.maketrans(
    "۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789")


def _norm_filter_text(value) -> str:
    """نرمال‌سازی متن فیلتر: ارقام فارسی/عربی، ي/ك عربی و جداکننده‌ها حذف."""
    s = str(value if value is not None else "")
    s = s.replace("ي", "ی").replace("ك", "ک").translate(_FILTER_DIGIT_TABLE)
    return re.sub(r"[\s,،]", "", s).lower()


def _filter_haystack(row: dict, field: str) -> str:
    if field == "pdf_files":
        entries = row.get("pdf_file_entries") or []
        joined = "، ".join(str(e.get("name") or "") for e in entries)
        return joined or str(row.get("pdf_files") or "")
    v = row.get(field, "")
    return "" if v is None else str(v)


def _apply_table_filter(rows, filters: dict) -> list:
    """فیلتر زیررشته‌ای (نرمال‌شده) روی فیلدهای مشخص هر جدول."""
    if not filters:
        return list(rows or [])
    needles = {f: _norm_filter_text(v) for f, v in filters.items()
               if v is not None and str(v).strip() != ""}
    if not needles:
        return list(rows or [])
    out = []
    for row in rows or []:
        if all(n in _norm_filter_text(_filter_haystack(row, f))
               for f, n in needles.items()):
            out.append(row)
    return out


@app.post("/match/jobs/{job_id}/filter")
async def match_job_filter(job_id: str, request: Request):
    """فیلتر جدول‌های نتیجه روی سرور (حالت «دیتابیس» در تنظیمات).

    بدنه: ``{"comparison": {"field": "needle", ...}, "excel_items": {...}, ...}``
    خروجی: همان پنج کلید با ردیف‌های منطبق (برای رندر دوباره در صفحه).
    """
    job = _MATCH_JOBS.get(job_id)
    if job is None or not job.get("done") or job.get("error"):
        return JSONResponse({"ok": False, "error": "اجرای موردنظر یافت نشد"},
                            status_code=404)
    try:
        filters = await request.json()
    except Exception:
        filters = {}
    if not isinstance(filters, dict):
        filters = {}
    result = job.get("result") or {}
    data = {}
    for key in ("comparison", "excel_items", "both_items",
                "transfer_items", "fee_items"):
        per = filters.get(key)
        data[key] = _apply_table_filter(result.get(key) or [],
                                        per if isinstance(per, dict) else {})
    return JSONResponse(data)


@app.get("/match/jobs/{job_id}/files/{index}")
async def match_job_file(job_id: str, index: int):
    """مشاهده‌ی inline یک فایل PDF ورودیِ اجرای مقایسه (دکمه‌ی «مشاهده PDF» در UI)."""
    job = _MATCH_JOBS.get(job_id)
    if job is None:
        return JSONResponse({"ok": False, "error": "اجرای موردنظر یافت نشد"},
                            status_code=404)
    paths = job.get("paths") or []
    if index < 0 or index >= len(paths):
        return JSONResponse({"ok": False, "error": "فایل موردنظر یافت نشد"},
                            status_code=404)
    path = Path(paths[index]).resolve()
    uploads_root = Path(config.UPLOADS_DIR).resolve()
    if uploads_root not in path.parents or not path.is_file():
        return JSONResponse({"ok": False, "error": "فایل موردنظر یافت نشد"},
                            status_code=404)
    files = job.get("files") or []
    filename = files[index].get("filename") if index < len(files) else path.name
    return FileResponse(path, media_type="application/pdf", filename=filename,
                        content_disposition_type="inline")


@app.get("/batches/{batch_id}", response_class=HTMLResponse)
async def batch_result(request: Request, batch_id: str):
    conn = get_connection()
    batch = get_batch(conn, batch_id)
    if batch is None:
        conn.close()
        return _error_redirect("/", "گروه کاری پیدا نشد")
    uploads = list_uploads_for_batch(conn, batch_id)
    banks = list_banks(conn)
    bank_map = {b["code"]: b["name_fa"] for b in banks}
    conn.close()
    return templates.TemplateResponse(
        request, "batch.html",
        {"batch": batch, "uploads": uploads, "bank_map": bank_map},
    )


@app.get("/uploads/{upload_id}", response_class=HTMLResponse)
async def upload_detail(request: Request, upload_id: int):
    conn = get_connection()
    upload = get_upload(conn, upload_id)
    if upload is None:
        conn.close()
        return _error_redirect("/", "فایل پیدا نشد")
    transactions = list_transactions(conn, upload_id)
    banks = list_banks(conn)
    bank_map = {b["code"]: b["name_fa"] for b in banks}
    conn.close()

    data_rows, totals_rows = [], []
    for t in transactions:
        obj = json.loads(t["raw_json"])
        if t["kind"] == "totals":
            totals_rows.append(obj)
        else:
            data_rows.append(obj)

    bank = BANKS.get(upload["bank_code"])
    columns = bank.display_columns() if bank else []

    return templates.TemplateResponse(
        request, "upload_detail.html",
        {
            "upload": upload,
            "bank_name": bank_map.get(upload["bank_code"], upload["bank_code"]),
            "columns": columns,
            "data_rows": data_rows,
            "totals_rows": totals_rows,
        },
    )


@app.get("/uploads/{upload_id}/download.xlsx")
async def download_xlsx(request: Request, upload_id: int):
    conn = get_connection()
    upload = get_upload(conn, upload_id)
    if upload is None:
        conn.close()
        return _error_redirect("/", "فایل پیدا نشد")
    transactions = list_transactions(conn, upload_id)
    banks = list_banks(conn)
    bank_map = {b["code"]: b["name_fa"] for b in banks}
    conn.close()

    bank = BANKS.get(upload["bank_code"])
    columns = bank.display_columns() if bank else []

    data_rows = [json.loads(t["raw_json"]) for t in transactions if t["kind"] != "totals"]
    totals_rows = [json.loads(t["raw_json"]) for t in transactions if t["kind"] == "totals"]

    # metadata: account + holder from the file's first-page text (best-effort)
    metadata = _extract_metadata(upload)

    filename_base = Path(upload["original_filename"]).stem
    tmp_dir = config.UPLOADS_DIR / ".tmp"
    tmp_dir.mkdir(parents=True, exist_ok=True)
    tmp_xlsx = tmp_dir / f"{upload_id}_{uuid.uuid4().hex[:8]}.xlsx"

    try:
        build_xlsx(upload, transactions, columns, bank_map.get(upload["bank_code"], upload["bank_code"]),
                   metadata, str(tmp_xlsx))
    except Exception as e:
        logger.exception("xlsx build failed for upload %s", upload_id)
        return _error_redirect(f"/uploads/{upload_id}", "خطا در ساخت فایل اکسل: " + str(e))

    def _iter(path: Path):
        try:
            with open(path, "rb") as fh:
                while True:
                    chunk = fh.read(1 << 16)
                    if not chunk:
                        break
                    yield chunk
        finally:
            try:
                path.unlink()
            except Exception:
                logger.warning("could not remove temp xlsx %s", path)

    download_name = f"{filename_base}.xlsx"
    return StreamingResponse(
        _iter(tmp_xlsx),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition":
                 f'attachment; filename="{download_name}"; filename*=UTF-8\'\'{quote(download_name)}'},
    )


@app.get("/health")
async def health():
    return {"ok": True, "time": now_iso()}


# ---------------------------------------------------------------------------
# Metadata (best-effort — account + holder from the first PDF page)
# ---------------------------------------------------------------------------

def _extract_metadata(upload) -> dict:
    meta = {"holder": "", "account_number": "", "period": ""}
    try:
        stored = str(config.UPLOADS_DIR / upload["stored_filename"])
        import pdfplumber
        with pdfplumber.open(stored) as pdf:
            page = pdf.pages[0]
            text = page.extract_text() or ""
        # account: look only at the header area (first few lines), which is where
        # every bank prints its account number — avoid picking refs from data rows
        header_lines = "\n".join(text.splitlines()[:4])
        m = re.search(r"IR\d{10,30}", header_lines)
        if not m:
            m = re.search(r"(?<!\d)(\d{8,14})(?!\d)", header_lines)
        if m:
            meta["account_number"] = m.group(0)
        # period: earliest and latest Jalali dates (both ISO and dd/mm/yyyy forms)
        dates = set(re.findall(r"\d{4}/\d{2}/\d{2}", text))
        for d in re.findall(r"\d{2}/\d{2}/\d{4}", text):
            dd, mm, yyyy = d.split("/")
            dates.add(f"{yyyy}/{mm}/{dd}")
        dates = sorted(dates)
        if dates:
            meta["period"] = f"{dates[0]} تا {dates[-1]}" if dates[0] != dates[-1] else dates[0]
    except Exception as e:
        logger.warning("metadata extraction failed for %s: %s", upload["stored_filename"], e)
    return meta
