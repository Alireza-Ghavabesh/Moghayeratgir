"""
App configuration.

All paths are absolute and resolved from the project root (the folder that
contains this file's parent). No values are hard-coded per machine — only
sensible defaults that can be overridden via environment variables.
"""

from __future__ import annotations

import os
from pathlib import Path

# ---- project root ------------------------------------------------------------
BASE_DIR = Path(__file__).resolve().parent.parent          # .../app (parent of app/)
APP_DIR = Path(__file__).resolve().parent                  # .../app

# ---- data / files -----------------------------------------------------------
# Database file (file-based, SQLite — no server, no network).
DB_PATH = Path(os.environ.get("BANK_APP_DB", BASE_DIR / "data" / "bank_data.db"))
# Uploads folder — every PDF is stored once, in a unique file; nothing is ever
# overwritten or deleted.
UPLOADS_DIR = Path(os.environ.get("BANK_APP_UPLOADS", BASE_DIR / "data" / "uploads"))
LOG_DIR = Path(os.environ.get("BANK_APP_LOGS", BASE_DIR / "data" / "logs"))

# ---- server ------------------------------------------------------------------
HOST = os.environ.get("BANK_APP_HOST", "0.0.0.0")
PORT = int(os.environ.get("BANK_APP_PORT", "8000"))

# Max uploaded PDF size (20 MB). Larger files are rejected with a clear message.
MAX_UPLOAD_BYTES = int(os.environ.get("BANK_APP_MAX_UPLOAD", 20 * 1024 * 1024))

# ---- database / migrations ----------------------------------------------------
# Bump this when the schema needs to evolve. The migration runner only ever ADDS
# tables / columns — it never drops, deletes or overwrites data.
SCHEMA_VERSION = 1
