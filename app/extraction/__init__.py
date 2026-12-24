"""
Per-bank adapters registry.

Each supported bank has its own dedicated adapter here. Adding a new bank =
add an adapter file + a line in BANKS_REGISTRY. No other code changes.
"""

from __future__ import annotations

from app.extraction.base import BankAdapter, BankResult
from app.extraction.melli import MelliAdapter
from app.extraction.enbank import EnbankAdapter
from app.extraction.saderat import SaderatAdapter
from app.extraction.refah import RefahAdapter

BANKS: dict[str, BankAdapter] = {}

for _adapter in (MelliAdapter(), EnbankAdapter(), SaderatAdapter(), RefahAdapter()):
    BANKS[_adapter.code] = _adapter

SUPPORTED_BANKS = list(BANKS.values())
