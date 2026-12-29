"""
Bank Statement Converter — FastAPI web app.

Upload bank statements (PDF), pick the bank, press «شروع» and receive an
Excel (.xlsx) with the statement's table data. Data is stored in a local
SQLite file — appending only; nothing is ever deleted or overwritten.
"""

from __future__ import annotations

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
    HTMLResponse, JSONResponse, RedirectResponse, StreamingResponse,
)
from fastapi.templating import Jinja2Templates

from app import config
from app.db import (
    get_connection, ensure_schema,
    create_batch, create_upload, set_upload_status, finalize_batch,
    add_transaction, get_batch, list_uploads_for_batch, get_upload,
    list_transactions, list_recent_uploads, list_banks,
)
from app.extraction import BANKS
from app.extraction.detect import extract_bank_pdf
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
    banks = [{"code": a.code, "name_fa": a.name_fa} for a in BANKS.values()]
    return templates.TemplateResponse(request, "index.html",
                                      {"banks": banks, "error": error,
                                       "match_error": match_error})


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

    try:
        ledger_rows = read_ledger_excel(str(excel_path))
    except Exception as e:
        logger.exception("reading ledger failed")
        return _match_error("خطا در خواندن فایل اکسل: " + str(e))

    sources: list[dict] = []
    failed: list[dict] = []
    unified_rows: list[dict] = []
    for original, pdf_path in saved_pdfs:
        try:
            code, pdf_result = extract_bank_pdf(str(pdf_path), forced_bank or None)
            adapter = BANKS[code]
            rows = unify_pdf_rows(code, adapter.name_fa, original, pdf_result)
            sources.append(pdf_source_summary(
                original, code, adapter.name_fa, pdf_result, rows))
            unified_rows.extend(rows)
        except Exception as e:
            logger.warning("match: pdf extract failed for %s: %s", original, e)
            failed.append({"filename": original, "error": str(e)})

    if not sources:
        detail = "؛ ".join(f"{x['filename']}: {x['error']}" for x in failed)
        return _match_error(
            "از هیچ‌کدام از فایل‌های PDF داده‌ای استخراج نشد" +
            (" — " + detail if detail else ""))

    try:
        match = match_payments(ledger_rows, unified_rows, sources=sources)
        pdf_label = "، ".join(
            f"{s['filename']} ({s['bank_name']})" for s in sources)
        build_match_xlsx(match, str(tmp_xlsx), excel_original, pdf_label)
    except Exception as e:
        logger.exception("matching failed")
        try:
            tmp_xlsx.unlink(missing_ok=True)
        except Exception:
            pass
        return _match_error("خطا در مقایسه‌ی فایل‌ها: " + str(e))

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

    if wants_json:
        try:
            report_bytes = tmp_xlsx.read_bytes()
        finally:
            try:
                tmp_xlsx.unlink()
            except Exception:
                logger.warning("could not remove temp match xlsx %s", tmp_xlsx)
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
        return JSONResponse({
            "ok": True,
            "filename": download_name,
            "report_b64": base64.b64encode(report_bytes).decode("ascii"),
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
        })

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
                 f"filename*=UTF-8''{quote(download_name)}"},
    )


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
