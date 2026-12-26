"""
Bank Statement Converter — FastAPI web app.

Upload bank statements (PDF), pick the bank, press «شروع» and receive an
Excel (.xlsx) with the statement's table data. Data is stored in a local
SQLite file — appending only; nothing is ever deleted or overwritten.
"""

from __future__ import annotations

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
from fastapi.responses import HTMLResponse, RedirectResponse, StreamingResponse
from fastapi.templating import Jinja2Templates

from app import config
from app.db import (
    get_connection, ensure_schema,
    create_batch, create_upload, set_upload_status, finalize_batch,
    add_transaction, get_batch, list_uploads_for_batch, get_upload,
    list_transactions, list_recent_uploads, list_banks,
)
from app.extraction import BANKS
from app.services.match import build_match_xlsx, match_payments, read_ledger_excel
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
    conn = get_connection()
    banks = list_banks(conn)
    conn.close()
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


@app.post("/match")
async def match_files(bank_code: str = Form("melli"),
                      excel_file: UploadFile = File(...),
                      pdf_file: UploadFile = File(...)):
    """مقایسه‌ی دفتر پرداخت اکسل با صورت‌حساب بانکی PDF بر اساس شبا."""
    def _match_error(message: str):
        return _error_redirect("/", message, param="match_error", anchor="match")

    bank = BANKS.get(bank_code)
    if bank is None:
        return _match_error("نوع بانک معتبر نیست — لطفاً دوباره انتخاب کنید")

    if not excel_file.filename or not excel_file.filename.lower().endswith((".xlsx", ".xlsm")):
        return _match_error("فایل اکسل باید با پسوند .xlsx باشد")
    if not pdf_file.filename or not pdf_file.filename.lower().endswith(".pdf"):
        return _match_error("فایل صورت‌حساب باید PDF باشد")

    excel_data = await excel_file.read()
    pdf_data = await pdf_file.read()
    if not excel_data or not pdf_data:
        return _match_error("یکی از فایل‌ها خالی است")
    if len(excel_data) > config.MAX_UPLOAD_BYTES or len(pdf_data) > config.MAX_UPLOAD_BYTES:
        return _match_error("حجم یکی از فایل‌ها بیش از حد مجاز (۲۰ مگابایت) است")

    # ذخیره‌ی فقط-افزودنی (مثل بقیه‌ی آپلودها — هرگز بازنویسی نمی‌شود)
    config.UPLOADS_DIR.mkdir(parents=True, exist_ok=True)
    uid = uuid.uuid4().hex[:8]
    excel_original = safe_filename(excel_file.filename)
    pdf_original = safe_filename(pdf_file.filename)
    excel_path = config.UPLOADS_DIR / f"match_{uid}_{excel_original}"
    pdf_path = config.UPLOADS_DIR / f"match_{uid}_{pdf_original}"
    excel_path.write_bytes(excel_data)
    pdf_path.write_bytes(pdf_data)

    tmp_dir = config.UPLOADS_DIR / ".tmp"
    tmp_dir.mkdir(parents=True, exist_ok=True)
    tmp_xlsx = tmp_dir / f"match_{uid}.xlsx"

    try:
        ledger_rows = read_ledger_excel(str(excel_path))
        pdf_result = bank.extract(str(pdf_path))
        match = match_payments(ledger_rows, pdf_result)
        build_match_xlsx(match, str(tmp_xlsx), excel_original, pdf_original)
    except Exception as e:
        logger.exception("matching failed")
        try:
            tmp_xlsx.unlink(missing_ok=True)
        except Exception:
            pass
        return _match_error("خطا در مقایسه‌ی فایل‌ها: " + str(e))

    logger.info("match done: excel=%s pdf=%s both=%d unknown=%d unpaid=%d matched=%d",
                excel_original, pdf_original,
                len(match.both_debit_credit),
                len(match.unknown_withdrawals), len(match.unpaid_payments),
                len(match.matched))
    if match.both_debit_credit:
        logger.warning(
            "match: %d PDF row(s) have equal debit & credit — see category 1 in the report",
            len(match.both_debit_credit),
        )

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

    download_name = f"گزارش_مقایسه_{Path(excel_original).stem}.xlsx"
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
