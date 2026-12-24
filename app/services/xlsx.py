"""
Excel (.xlsx) export.

One .xlsx per uploaded PDF. The layout mirrors the bank's own table:
Persian column titles, numbers stored as real numbers (with thousands
separators in display), totals rows bolded.
"""

from __future__ import annotations

import json

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


def _get(mapping, key, default=""):
    try:
        return mapping[key] if key in mapping.keys() else default
    except Exception:
        return default


# ---- styles ------------------------------------------------------------------
TITLE_FONT = Font(name="Tahoma", size=20, bold=True, color="FFFFFF")
SUB_FONT = Font(name="Tahoma", size=11, color="FFFFFF")
AUTH_FONT = Font(name="Tahoma", size=9, italic=True, color="F8FAFC")
HEADER_FONT = Font(name="Tahoma", size=11, bold=True, color="FFFFFF")
CELL_FONT = Font(name="Tahoma", size=10, color="1A1A2E")
NUMBER_FONT = Font(name="Tahoma", size=10, color="1A1A2E")
TOTAL_FONT = Font(name="Tahoma", size=11, bold=True, color="FFFFFF")
FOOT_FONT = Font(name="Tahoma", size=8, italic=True, color="64748B")

TITLE_FILL = PatternFill("solid", fgColor="1B2E59")
HEADER_FILL = PatternFill("solid", fgColor="1E3A8A")
TOTAL_FILL = PatternFill("solid", fgColor="374151")
ALT_FILL = PatternFill("solid", fgColor="F1F5F9")
THIN = Side(style="thin", color="CBD5E1")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
RTL_ALIGN = Alignment(horizontal="right", vertical="center", wrap_text=True)

AMOUNT_NUM_FMT = "#,##0"


def build_xlsx(upload, transactions, columns, title_fa, metadata, output_path):
    """
    columns: list of (key, label_fa) in display order.
    transactions: rows from the transactions table (raw_json).
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "گزارش"[:31]
    ws.sheet_view.showGridLines = False

    data_rows, totals = _split_rows(transactions)

    # ---- title block -------------------------------------------------------
    n_cols = max(len(columns), 1)

    def _merge(r1, r2, c1, c2, value, font, fill, align, height):
        ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
        cell = ws.cell(row=r1, column=c1, value=value)
        cell.font = font
        cell.fill = fill
        cell.alignment = align
        ws.row_dimensions[r2].height = height

    _merge(1, 1, 1, n_cols, title_fa, TITLE_FONT, TITLE_FILL,
           Alignment(horizontal="center", vertical="center"), 34)

    holder = metadata.get("holder") or metadata.get("customer_name") or ""
    account = metadata.get("account_number") or metadata.get("account") or ""
    period = metadata.get("period") or ""

    _merge(2, 2, 1, n_cols, "  |  ".join(b for b in [account, holder, period] if b),
           SUB_FONT, TITLE_FILL,
           Alignment(horizontal="center", vertical="center", wrap_text=True), 20)

    _merge(3, 3, 1, n_cols, f"منبع: {_get(upload, 'original_filename')}    تعداد ردیف: {len(data_rows)}",
           AUTH_FONT, TITLE_FILL,
           Alignment(horizontal="center", vertical="center"), 18)

    header_row_idx = 5
    keys = [k for k, _ in columns]
    labels = [_ for _, _ in columns]

    for col_idx, (key, label) in enumerate(columns, start=1):
        cell = ws.cell(row=header_row_idx, column=col_idx, value=label)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.border = BORDER
        cell.alignment = RTL_ALIGN
    ws.row_dimensions[header_row_idx].height = 32

    r = header_row_idx + 1
    for i, row in enumerate(data_rows):
        for col_idx, (key, _label) in enumerate(columns, start=1):
            value = row.get(key)
            cell = ws.cell(row=r, column=col_idx, value=_cell_value(value))
            cell.border = BORDER
            cell.alignment = RTL_ALIGN
            cell.font = CELL_FONT
            if isinstance(value, int) and not isinstance(value, bool):
                cell.number_format = AMOUNT_NUM_FMT
                cell.font = NUMBER_FONT
            if i % 2 == 1:
                cell.fill = ALT_FILL
        ws.row_dimensions[r].height = 26
        r += 1

    for totals_row in totals:
        for col_idx, (key, _label) in enumerate(columns, start=1):
            value = totals_row.get(key)
            cell = ws.cell(row=r, column=col_idx, value=_cell_value(value))
            cell.font = TOTAL_FONT
            cell.fill = TOTAL_FILL
            cell.border = BORDER
            cell.alignment = RTL_ALIGN
            if isinstance(value, int) and not isinstance(value, bool):
                cell.number_format = AMOUNT_NUM_FMT
        ws.row_dimensions[r].height = 28
        r += 1

    # footer
    ws.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=n_cols)
    ws.cell(row=r + 1, column=1, value="خروجی خودکار از گزارش بانکی — داده‌ها بدون حذف، فقط اضافه‌شده‌اند").font = FOOT_FONT
    ws.cell(row=r + 1, column=1).alignment = Alignment(horizontal="center", vertical="center")

    # widths
    for col_idx, (key, label) in enumerate(columns, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = _col_width(key, label, data_rows)

    ws.freeze_panes = f"A{header_row_idx + 1}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = 5
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = False

    wb.save(output_path)


def _split_rows(transactions):
    data, totals = [], []
    for raw in transactions:
        raw_json = raw["raw_json"]
        obj = json.loads(raw_json) if isinstance(raw_json, str) else raw_json
        kind = raw["kind"] if isinstance(raw["kind"], str) else raw.get("kind")
        if kind == "totals":
            totals.append(obj)
        else:
            data.append(obj)
    return data, totals


def _cell_value(value):
    if value is None:
        return ""
    if isinstance(value, (str, int, float)):
        return value
    return str(value)


def _col_width(key, label, data_rows):
    max_len = len(str(label))
    for row in data_rows[:200]:
        v = row.get(key)
        if v is None:
            continue
        max_len = max(max_len, len(str(v)))
    return min(max(max_len + 5, 16), 58)
