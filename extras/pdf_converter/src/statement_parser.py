"""
Parser for TRANSCORP prepaid/credit card PDF statements.

Extracts the cardholder name, masked card number, and every transaction
row from one statement PDF. Built against the "Statement for the period"
layout (Date (IST) / Description / Type / Currency / TxnAmt / Balance).
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field

import pdfplumber

CARD_NO_RE = re.compile(r"Card No\s*:\s*([0-9Xx]+)")

# 2026-07-08 17:54  832524608/TRANSCORP TRANSCORP  CR  INR  161560.00  161560.00
TXN_RE = re.compile(
    r"^(?P<date>\d{4}-\d{2}-\d{2})\s+(?P<time>\d{2}:\d{2})\s+"
    r"(?P<desc>.*?)\s+"
    r"(?P<type>CR|DR)\s+"
    r"(?P<currency>[A-Z]{3})\s+"
    r"(?P<amount>[\d,]+\.\d{2})\s+"
    r"(?P<balance>[\d,]+\.\d{2})$"
)

# "Balance as on 2026-08-07 16:36 IST"
BALANCE_AS_ON_RE = re.compile(r"^Balance as on\s+(.+)$")

# Category rows right after it, e.g. "FF01 0.00", "INR 88.00"
CATEGORY_BALANCE_RE = re.compile(r"^([A-Z0-9]+)\s+([\d,]+\.\d{2})$")


@dataclass
class Transaction:
    date: str
    time: str
    description: str
    type: str
    currency: str
    amount: float
    balance: float


@dataclass
class Statement:
    source_file: str
    card_holder_name: str
    card_no: str
    transactions: list[Transaction] = field(default_factory=list)
    balance_as_on: str = ""
    category_balances: dict[str, float] = field(default_factory=dict)


class StatementParseError(ValueError):
    pass


def _extract_name(first_page_text: str) -> str:
    for line in first_page_text.splitlines():
        line = line.strip()
        if line:
            return line
    raise StatementParseError("Could not find cardholder name on first page")


def _extract_card_no(full_text: str) -> str:
    match = CARD_NO_RE.search(full_text)
    if not match:
        raise StatementParseError("Could not find 'Card No :' on statement")
    return match.group(1)


def parse_statement(pdf_path: str) -> Statement:
    with pdfplumber.open(pdf_path) as pdf:
        if not pdf.pages:
            raise StatementParseError("PDF has no pages")

        first_page_text = pdf.pages[0].extract_text() or ""
        card_holder_name = _extract_name(first_page_text)

        all_text_parts = [first_page_text]
        for page in pdf.pages[1:]:
            all_text_parts.append(page.extract_text() or "")
        full_text = "\n".join(all_text_parts)

        card_no = _extract_card_no(full_text)

        transactions: list[Transaction] = []
        balance_as_on = ""
        category_balances: dict[str, float] = {}
        in_balance_section = False

        for line in full_text.splitlines():
            line = line.strip()

            as_on_match = BALANCE_AS_ON_RE.match(line)
            if as_on_match:
                balance_as_on = as_on_match.group(1).strip()
                in_balance_section = True
                continue

            if in_balance_section:
                cat_match = CATEGORY_BALANCE_RE.match(line)
                if cat_match:
                    category_balances[cat_match.group(1)] = float(
                        cat_match.group(2).replace(",", "")
                    )
                    continue
                in_balance_section = False

            m = TXN_RE.match(line)
            if not m:
                continue
            transactions.append(
                Transaction(
                    date=m.group("date"),
                    time=m.group("time"),
                    description=m.group("desc").strip(),
                    type=m.group("type"),
                    currency=m.group("currency"),
                    amount=float(m.group("amount").replace(",", "")),
                    balance=float(m.group("balance").replace(",", "")),
                )
            )

    return Statement(
        source_file=pdf_path,
        card_holder_name=card_holder_name,
        card_no=card_no,
        transactions=transactions,
        balance_as_on=balance_as_on,
        category_balances=category_balances,
    )
