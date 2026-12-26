"""Parse transaction exports (CSV / XLSX) into a normalized list of transactions.

Column headers are matched flexibly (case/spacing/punctuation-insensitive) against
the aliases below, so most bank/processor exports work without changes.
"""
from __future__ import annotations

import csv
import io
import re
from dataclasses import dataclass, asdict
from datetime import date, datetime
from typing import Any

from openpyxl import load_workbook

COLUMN_ALIASES: dict[str, list[str]] = {
    "card_number": ["cardnumber", "cardno", "card", "pan", "maskedcard", "maskedpan", "cardnum"],
    "card_holder": ["cardholder", "cardholdername", "name", "customername", "customer", "holdername"],
    "date": ["date", "txndate", "transactiondate", "postingdate", "valuedate", "txndatetime", "transactiondatetime"],
    "description": ["description", "narration", "merchant", "merchantname", "details", "particulars", "remarks"],
    "reference": ["reference", "referenceno", "refno", "ref", "rrn", "txnid", "transactionid", "utr"],
    "debit": ["debit", "debitamount", "withdrawal", "dr", "dramount"],
    "credit": ["credit", "creditamount", "deposit", "cr", "cramount", "load", "loadamount"],
    "amount": ["amount", "txnamount", "transactionamount"],
    "txn_type": ["type", "txntype", "transactiontype", "drcr", "crdr", "debitcredit"],
    "balance": ["balance", "closingbalance", "availablebalance", "runningbalance"],
}

DATE_FORMATS = [
    "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%Y/%m/%d", "%d-%b-%Y", "%d %b %Y", "%d-%b-%y",
    "%d/%m/%y", "%m/%d/%Y", "%Y-%m-%d %H:%M:%S", "%d-%m-%Y %H:%M:%S", "%d/%m/%Y %H:%M:%S",
    "%d/%m/%Y %H:%M", "%d-%m-%Y %H:%M", "%Y-%m-%dT%H:%M:%S", "%d %B %Y",
]


class ParseError(ValueError):
    pass


@dataclass
class Transaction:
    card_number: str
    card_holder: str
    date: date
    description: str
    reference: str
    debit: float
    credit: float
    balance: float | None

    def to_json(self) -> dict[str, Any]:
        d = asdict(self)
        d["date"] = self.date.isoformat()
        d["card_number"] = mask_card(self.card_number)
        return d


def _norm(s: Any) -> str:
    return re.sub(r"[^a-z0-9]", "", str(s or "").lower())


def mask_card(card: str) -> str:
    digits = re.sub(r"\D", "", card)
    if len(digits) >= 10:
        return f"{digits[:4]} XXXX XXXX {digits[-4:]}"
    return card  # already masked or non-standard


def _parse_date(v: Any) -> date:
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    s = str(v or "").strip()
    if not s:
        raise ValueError("empty date")
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"unrecognized date '{s}'")


def _parse_amount(v: Any) -> float:
    if v is None:
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("₹", "").replace("INR", "").replace("Rs.", "").strip()
    if not s or s == "-":
        return 0.0
    neg = s.startswith("(") and s.endswith(")")
    s = s.strip("()")
    val = float(s)
    return -val if neg else val


def _map_headers(headers: list[Any]) -> dict[str, int]:
    normed = [_norm(h) for h in headers]
    mapping: dict[str, int] = {}
    for field, aliases in COLUMN_ALIASES.items():
        for alias in aliases:
            if alias in normed:
                idx = normed.index(alias)
                if idx not in mapping.values():
                    mapping[field] = idx
                    break
    if "date" not in mapping:
        raise ParseError("Could not find a date column (e.g. 'Date', 'Txn Date').")
    if not ({"debit", "credit"} & mapping.keys()) and "amount" not in mapping:
        raise ParseError("Could not find amount columns ('Debit'/'Credit' or 'Amount').")
    return mapping


def _read_rows(filename: str, content: bytes) -> list[list[Any]]:
    name = filename.lower()
    if name.endswith((".xlsx", ".xlsm")):
        wb = load_workbook(io.BytesIO(content), read_only=True, data_only=True)
        ws = wb.active
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
        return rows
    if name.endswith(".csv"):
        text = content.decode("utf-8-sig", errors="replace")
        dialect = csv.Sniffer().sniff(text[:4096], delimiters=",;\t|") if text.strip() else csv.excel
        return [row for row in csv.reader(io.StringIO(text), dialect)]
    raise ParseError("Unsupported file type. Upload a .csv or .xlsx file.")


def parse_file(filename: str, content: bytes) -> tuple[list[Transaction], list[str]]:
    """Returns (transactions, warnings)."""
    rows = [r for r in _read_rows(filename, content) if any(c not in (None, "") for c in r)]
    if not rows:
        raise ParseError("The file is empty.")

    # Header may not be on the first row (some exports have a title block).
    header_idx, mapping = None, None
    for i, row in enumerate(rows[:15]):
        try:
            mapping = _map_headers(row)
            header_idx = i
            break
        except ParseError as e:
            last_err = e
    if mapping is None:
        raise last_err  # noqa: F821

    def get(row: list[Any], field: str) -> Any:
        idx = mapping.get(field)
        return row[idx] if idx is not None and idx < len(row) else None

    txns: list[Transaction] = []
    warnings: list[str] = []
    for line_no, row in enumerate(rows[header_idx + 1:], start=header_idx + 2):
        try:
            d = _parse_date(get(row, "date"))
            debit = abs(_parse_amount(get(row, "debit")))
            credit = abs(_parse_amount(get(row, "credit")))
            if "amount" in mapping and not ({"debit", "credit"} & mapping.keys()):
                amt = _parse_amount(get(row, "amount"))
                ttype = _norm(get(row, "txn_type"))
                if ttype in ("cr", "credit", "c", "load", "refund", "reversal"):
                    credit = abs(amt)
                elif ttype in ("dr", "debit", "d", "purchase", "withdrawal"):
                    debit = abs(amt)
                else:  # signed amount: negative = debit
                    debit, credit = (abs(amt), 0.0) if amt < 0 else (0.0, amt)
            bal_raw = get(row, "balance")
            balance = _parse_amount(bal_raw) if bal_raw not in (None, "") else None
        except (ValueError, TypeError) as e:
            warnings.append(f"Row {line_no} skipped: {e}")
            continue
        txns.append(Transaction(
            card_number=str(get(row, "card_number") or "DEFAULT").strip(),
            card_holder=str(get(row, "card_holder") or "").strip(),
            date=d,
            description=str(get(row, "description") or "").strip(),
            reference=str(get(row, "reference") or "").strip(),
            debit=round(debit, 2),
            credit=round(credit, 2),
            balance=balance,
        ))
    if not txns:
        raise ParseError("No valid transactions found. " + (warnings[0] if warnings else ""))
    return txns, warnings
