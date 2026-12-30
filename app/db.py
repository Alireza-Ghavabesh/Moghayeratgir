"""
SQLite data layer (file-based, no server).

HARD RULE (see README): the database is APPEND-ONLY.
  * Never DROP TABLE / DELETE / UPDATE rows.
  * New uploads get a fresh id; old data rows are never overwritten.
  * Upgrades only ADD tables and ADD columns (via _ensure_column).
"""

from __future__ import annotations

import re
import sqlite3
from contextlib import contextmanager
from datetime import datetime, timezone
from pathlib import Path

from app import config

# -----------------------------------------------------------------------------
# Connection
# -----------------------------------------------------------------------------
def get_connection(db_path: Path | None = None) -> sqlite3.Connection:
    db_path = Path(db_path or config.DB_PATH)
    db_path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(db_path))
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    conn.execute("PRAGMA journal_mode = WAL")
    conn.execute("PRAGMA busy_timeout = 5000")
    return conn


@contextmanager
def transaction(conn: sqlite3.Connection | None = None):
    """Yield a connection and commit/rollback cleanly."""
    own = conn is None
    conn = conn or get_connection()
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        if own:
            conn.close()


# -----------------------------------------------------------------------------
# Schema — CREATE IF NOT EXISTS only. Never DROP / DELETE / TRUNCATE / UPDATE.
# -----------------------------------------------------------------------------
SCHEMA_SQL = """
CREATE TABLE IF NOT EXISTS schema_versions (
    version INTEGER PRIMARY KEY,
    applied_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS banks (
    code TEXT PRIMARY KEY,
    name_fa TEXT NOT NULL,
    adapter TEXT NOT NULL,
    active INTEGER NOT NULL DEFAULT 1,
    created_at TEXT NOT NULL DEFAULT (datetime('now'))
);

CREATE TABLE IF NOT EXISTS bank_accounts (
    bank_code TEXT NOT NULL,
    account_number TEXT NOT NULL,
    created_at TEXT NOT NULL DEFAULT (datetime('now')),
    PRIMARY KEY (bank_code, account_number)
);

CREATE TABLE IF NOT EXISTS app_settings (
    key TEXT PRIMARY KEY,
    value TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS batches (
    id TEXT PRIMARY KEY,
    bank_code TEXT NOT NULL,
    file_count INTEGER NOT NULL DEFAULT 0,
    status TEXT NOT NULL DEFAULT 'processing',   -- processing | done | failed | partial
    error TEXT,
    created_at TEXT NOT NULL DEFAULT (datetime('now')),
    completed_at TEXT
);

CREATE TABLE IF NOT EXISTS uploads (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    batch_id TEXT NOT NULL REFERENCES batches(id),
    bank_code TEXT NOT NULL,
    original_filename TEXT NOT NULL,
    stored_filename TEXT NOT NULL,
    file_size INTEGER,
    page_count INTEGER DEFAULT 0,
    status TEXT NOT NULL DEFAULT 'pending',      -- pending | processing | done | failed
    row_count INTEGER DEFAULT 0,
    error TEXT,
    uploaded_at TEXT NOT NULL DEFAULT (datetime('now')),
    processed_at TEXT
);

CREATE TABLE IF NOT EXISTS transactions (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    upload_id INTEGER NOT NULL REFERENCES uploads(id),
    row_index INTEGER NOT NULL,
    kind TEXT NOT NULL DEFAULT 'data',            -- data | totals
    raw_json TEXT NOT NULL,
    created_at TEXT NOT NULL DEFAULT (datetime('now'))
);

CREATE INDEX IF NOT EXISTS idx_uploads_batch_id ON uploads(batch_id);
CREATE INDEX IF NOT EXISTS idx_uploads_bank_code ON uploads(bank_code);
CREATE INDEX IF NOT EXISTS idx_transactions_upload_id ON transactions(upload_id);
"""

# Per-column defaults used by _ensure_column() for future migrations.
# (Nothing is dropped or removed from existing columns ever.)
COLUMN_DEFINITIONS = {
    # uploads (future-proofing — all columns exist already in v1)
    "uploads": {},
    # transactions
    "transactions": {},
}


def _ensure_column(conn: sqlite3.Connection, table: str, column: str, definition: str) -> None:
    """Add a column IF IT IS MISSING. Only ever adds. Never drops."""
    cols = {row[1] for row in conn.execute(f"PRAGMA table_info({table})")}
    if column not in cols:
        conn.execute(f"ALTER TABLE {table} ADD COLUMN {column} {definition}")


def ensure_schema(conn: sqlite3.Connection | None = None) -> None:
    """
    Initialize the database. This only ever ADDS tables / columns — never deletes.
   
    If the app is upgraded later and new columns are needed, add them here,
    via _ensure_column(), and bump config.SCHEMA_VERSION.
    """
    own = conn is None
    conn = conn or get_connection()
    try:
        conn.executescript(SCHEMA_SQL)
        # Seed banks — only inserts (INSERT OR IGNORE → never overwrites).
        from app.extraction import BANKS  # local import to avoid cycles

        for code, adapter in BANKS.items():
            conn.execute(
                "INSERT OR IGNORE INTO banks (code, name_fa, adapter) VALUES (?, ?, ?)",
                (code, adapter.name_fa, adapter.code),
            )
        # Record baseline version.
        conn.execute(
            "INSERT OR IGNORE INTO schema_versions (version, applied_at) VALUES (?, ?)",
            (config.SCHEMA_VERSION, datetime.now(timezone.utc).isoformat()),
        )
        conn.commit()
    finally:
        if own:
            conn.close()


def seed_banks(conn: sqlite3.Connection | None = None) -> None:
    """Insert any banks that are missing from the banks table (no overwrite)."""
    ensure_schema(conn)


# -----------------------------------------------------------------------------
# Insert-only writers + read helpers
# (status transitions on the CURRENT run's rows are allowed; the DB is never
#  pruned, truncated or wiped — only appends)
# -----------------------------------------------------------------------------

def create_batch(conn: sqlite3.Connection, batch_id: str, bank_code: str, file_count: int) -> int:
    conn.execute(
        "INSERT INTO batches (id, bank_code, file_count, status) VALUES (?, ?, ?, 'processing')",
        (batch_id, bank_code, file_count),
    )
    return batch_id


def create_upload(conn: sqlite3.Connection, batch_id: str, bank_code: str,
                  original_filename: str, stored_filename: str, file_size: int) -> int:
    cur = conn.execute(
        """INSERT INTO uploads (batch_id, bank_code, original_filename, stored_filename, file_size, status)
           VALUES (?, ?, ?, ?, ?, 'processing')""",
        (batch_id, bank_code, original_filename, stored_filename, file_size),
    )
    return int(cur.lastrowid)


def set_upload_status(conn: sqlite3.Connection, upload_id: int, status: str,
                      page_count: int | None = None, row_count: int | None = None,
                      error: str | None = None) -> None:
    conn.execute(
        "UPDATE uploads SET status=?, page_count=COALESCE(?, page_count), row_count=COALESCE(?, row_count), error=?, processed_at=datetime('now') WHERE id=?",
        (status, page_count, row_count, error, upload_id),
    )


def finalize_batch(conn: sqlite3.Connection, batch_id: str, status: str,
                   error: str | None = None) -> None:
    conn.execute(
        "UPDATE batches SET status=?, error=?, completed_at=datetime('now') WHERE id=?",
        (status, error, batch_id),
    )


def add_transaction(conn: sqlite3.Connection, upload_id: int, row_index: int,
                    kind: str, raw_json: str) -> int:
    cur = conn.execute(
        "INSERT INTO transactions (upload_id, row_index, kind, raw_json) VALUES (?, ?, ?, ?)",
        (upload_id, row_index, kind, raw_json),
    )
    return int(cur.lastrowid)


def get_batch(conn: sqlite3.Connection, batch_id: str):
    return conn.execute("SELECT * FROM batches WHERE id=?", (batch_id,)).fetchone()


def list_uploads_for_batch(conn: sqlite3.Connection, batch_id: str):
    rows = conn.execute(
        "SELECT * FROM uploads WHERE batch_id=? ORDER BY id ASC", (batch_id,)
    ).fetchall()
    return rows


def get_upload(conn: sqlite3.Connection, upload_id: int):
    return conn.execute("SELECT * FROM uploads WHERE id=?", (upload_id,)).fetchone()


def list_transactions(conn: sqlite3.Connection, upload_id: int):
    rows = conn.execute(
        "SELECT * FROM transactions WHERE upload_id=? ORDER BY row_index ASC, id ASC",
        (upload_id,),
    ).fetchall()
    return rows


def list_recent_uploads(conn: sqlite3.Connection, limit: int = 50):
    return conn.execute(
        "SELECT * FROM uploads ORDER BY uploaded_at DESC, id DESC LIMIT ?",
        (limit,),
    ).fetchall()


def list_banks(conn: sqlite3.Connection):
    return conn.execute(
        "SELECT * FROM banks ORDER BY code ASC"
    ).fetchall()


# ---- bank account settings (چک دوم تشخیص خودکار بانک) -----------------------
# شماره‌حساب‌های خود شرکت برای هر بانک که کاربر در تنظیمات ثبت می‌کند؛
# هنگام تشخیص خودکار PDF، شماره حساب مندرج در سربرگ صورتحساب با این
# فهرست چک می‌شود. شماره‌ها فقط به‌صورت ارقام (بدون خط تیره/فاصله) ذخیره
# می‌شوند تا قالب نمایش در PDF مهم نباشد.

_ACCOUNT_DIGITS = str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "0123456789" * 2)


def normalize_account_number(value) -> str:
    """فقط ارقام شماره حساب (تبدیل ارقام فارسی/عربی و حذف جداکننده‌ها)."""
    if value is None:
        return ""
    return re.sub(r"\D", "", str(value).translate(_ACCOUNT_DIGITS))


def list_bank_accounts(conn: sqlite3.Connection, bank_code: str | None = None):
    if bank_code:
        return conn.execute(
            "SELECT bank_code, account_number, created_at FROM bank_accounts "
            "WHERE bank_code = ? ORDER BY account_number",
            (bank_code,),
        ).fetchall()
    return conn.execute(
        "SELECT bank_code, account_number, created_at FROM bank_accounts "
        "ORDER BY bank_code ASC, account_number ASC"
    ).fetchall()


def bank_accounts_by_code(conn: sqlite3.Connection) -> dict[str, set[str]]:
    """نگاشت کد بانک ← مجموعه‌ی شماره حساب‌های ثبت‌شده (ارقام فقط)."""
    grouped: dict[str, set[str]] = {}
    for row in list_bank_accounts(conn):
        grouped.setdefault(row["bank_code"], set()).add(row["account_number"])
    return grouped


def add_bank_account(conn: sqlite3.Connection, bank_code: str, account_number) -> str:
    """ثبت شماره حساب برای بانک؛ خروجی شماره‌ی نرمال‌شده (یا '' اگر نامعتبر)."""
    acct = normalize_account_number(account_number)
    if not acct:
        return ""
    conn.execute(
        "INSERT OR IGNORE INTO bank_accounts (bank_code, account_number) VALUES (?, ?)",
        (bank_code, acct),
    )
    conn.commit()
    return acct


def delete_bank_account(conn: sqlite3.Connection, bank_code: str, account_number) -> None:
    """حذف شماره حساب از تنظیمات (فقط داده‌ی تنظیمات، نه داده‌های پردازش)."""
    acct = normalize_account_number(account_number)
    conn.execute(
        "DELETE FROM bank_accounts WHERE bank_code = ? AND account_number = ?",
        (bank_code, acct),
    )
    conn.commit()


# ---- تنظیمات عمومی برنامه (کلید/مقدار) ------------------------------------------

def get_setting(conn: sqlite3.Connection, key: str, default: str = "") -> str:
    """خواندن یک تنظیم ذخیره‌شده؛ اگر نبود مقدار پیش‌فرض."""
    row = conn.execute(
        "SELECT value FROM app_settings WHERE key = ?", (key,)).fetchone()
    return row[0] if row else default


def set_setting(conn: sqlite3.Connection, key: str, value: str) -> None:
    """ذخیره/به‌روزرسانی یک تنظیم."""
    conn.execute(
        "INSERT INTO app_settings (key, value) VALUES (?, ?) "
        "ON CONFLICT(key) DO UPDATE SET value = excluded.value",
        (key, value))
    conn.commit()
