"""
Shared base for all per-bank adapters.

Each bank has its own dedicated adapter — layout, column names and table
arithmetic are known and specific to the bank. The base class only
provides the shared Result dataclass.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field


@dataclass
class BankResult:
    bank_code: str
    title_fa: str
    metadata: dict = field(default_factory=dict)     # account_number, holder, ...
    columns: list = field(default_factory=list)       # ordered list of (key, label_fa)
    rows: list = field(default_factory=list)          # list of dicts keyed by column keys
    totals: list = field(default_factory=list)        # list of totals-row dicts
    pages: int = 0

    @property
    def column_keys(self):
        return [k for k, _ in self.columns]


class BankAdapter:
    """Base class — subclass per bank."""

    code: str = "base"
    name_fa: str = "base"

    # ---- hooks ---------------------------------------------------------------
    def extract(self, path: str) -> BankResult:
        raise NotImplementedError

    # ---- shared validation helpers ------------------------------------------
    def _require_rows(self, rows, context):
        if not rows:
            raise ValueError(f"{context}: هیچ ردیف داده‌ای از PDF استخراج نشد.")
        return rows
