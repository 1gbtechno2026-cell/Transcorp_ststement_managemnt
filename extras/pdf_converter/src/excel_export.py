"""Combine parsed TRANSCORP statements into a single Excel workbook."""

from __future__ import annotations

import os

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from statement_parser import Statement

BASE_HEADERS = [
    "Card Holder Name",
    "Card No",
    "Date",
    "Time",
    "Description",
    "Type",
    "Currency",
    "TxnAmt",
    "Balance",
    "Source File",
]

BASE_WIDTHS = [22, 22, 12, 8, 46, 6, 9, 12, 12, 28]

# Preferred display order for the closing-balance category columns; any
# category not in this list (a card type we haven't seen) is appended
# alphabetically after these.
KNOWN_CATEGORY_ORDER = ["FF01", "FUEL", "FOOD", "MEDICAL", "FFFE", "INR"]


def _collect_category_columns(statements: list[Statement]) -> list[str]:
    seen: set[str] = set()
    for statement in statements:
        seen.update(statement.category_balances.keys())
    known = [k for k in KNOWN_CATEGORY_ORDER if k in seen]
    extra = sorted(k for k in seen if k not in KNOWN_CATEGORY_ORDER)
    return known + extra


def export_statements(statements: list[Statement], output_path: str) -> int:
    """Write all transactions from every statement into one Excel file.

    Returns the total number of transaction rows written.
    """
    category_columns = _collect_category_columns(statements)
    headers = BASE_HEADERS + ["Balance As On"] + [f"{c} Balance" for c in category_columns]
    widths = BASE_WIDTHS + [20] + [12] * len(category_columns)

    wb = Workbook()
    ws = wb.active
    ws.title = "Transactions"

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    row_idx = 2
    total_rows = 0
    for statement in statements:
        source_name = os.path.basename(statement.source_file)
        category_values = [
            statement.category_balances.get(c) for c in category_columns
        ]
        for txn in statement.transactions:
            row = [
                statement.card_holder_name,
                statement.card_no,
                txn.date,
                txn.time,
                txn.description,
                txn.type,
                txn.currency,
                txn.amount,
                txn.balance,
                source_name,
                statement.balance_as_on,
                *category_values,
            ]
            for col_idx, value in enumerate(row, start=1):
                ws.cell(row=row_idx, column=col_idx, value=value)
            row_idx += 1
            total_rows += 1

    ws.freeze_panes = "A2"
    for col_idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    if total_rows > 0:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{row_idx - 1}"

    wb.save(output_path)
    return total_rows
