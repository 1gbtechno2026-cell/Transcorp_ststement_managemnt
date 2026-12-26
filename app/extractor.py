"""Extract transactions from Transcorp statement PDFs and combine them into one Excel workbook.

Parsing rules come from the Transcorp Statement Converter (Transcorp/src/statement_parser.py and
excel_export.py): cardholder name, masked card no, every transaction row
(Date (IST) / Description / Type / Currency / TxnAmt / Balance) and the "Balance as on" category
balances. The export adds the account's ID, mobile number and kit so rows can be traced back.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path

import pdfplumber
from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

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
BALANCE_AS_ON_RE = re.compile(r"^Balance as on\s+(.+)$")
CATEGORY_BALANCE_RE = re.compile(r"^([A-Z0-9]+)\s+([\d,]+\.\d{2})$")
KNOWN_CATEGORY_ORDER = ["FF01", "FUEL", "FOOD", "MEDICAL", "FFFE", "INR"]


class StatementParseError(ValueError):
    pass


@dataclass
class Txn:
    date: str
    time: str
    description: str
    type: str
    currency: str
    amount: float
    balance: float


@dataclass
class ParsedStatement:
    source_file: str
    card_holder_name: str
    card_no: str
    transactions: list[Txn] = field(default_factory=list)
    balance_as_on: str = ""
    category_balances: dict[str, float] = field(default_factory=dict)
    # Filled in by the downloader from the accounts file:
    account_id: str = ""
    mobile: str = ""
    kit: str = ""


def _digits(v: str) -> str:
    return re.sub(r"\D", "", v or "")


def _kit_matches(card_no: str, wanted: str) -> bool:
    """Kit number / dropdown text vs a masked card no like 508637XXXXXX1486 (compare trailing digits)."""
    w, tail = _digits(wanted), _digits(card_no.split("X")[-1] if "X" in card_no.upper() else card_no)
    if not w:
        return False
    return w.endswith(tail) or tail.endswith(w) or card_no.upper().endswith(w) if tail else False


def _is_header_line(line: str) -> bool:
    """A name/address line: not empty, not a transaction, not part of a balance block."""
    return bool(line) and not (TXN_RE.match(line) or BALANCE_AS_ON_RE.match(line) or CATEGORY_BALANCE_RE.match(line))


def _page_lines(pdf):
    """Yield the text lines of every page, freeing each page's cache so memory stays O(one page)."""
    for page in pdf.pages:
        text = page.extract_text() or ""
        page.flush_cache()
        yield from text.splitlines()


def parse_lines(lines, source_file: str = "", kit: str = "") -> ParsedStatement:
    """Single pass over the statement text: O(lines) time, and memory only for the transactions of the
    kit that is kept (the first section, or the one matching `kit`). If the statement holds several
    kits (several 'Card No :' sections), other kits' transactions are skipped, never stored."""
    prev: list[str] = []          # the last 3 lines, to find the holder name above a "Card No" line
    first_line = ""
    card_nos: list[str] = []      # every card in the statement (for the error message)
    kept: list[ParsedStatement] = []
    cur: ParsedStatement | None = None
    in_balance = False
    for raw in lines:
        line = raw.strip()
        if not first_line and line:
            first_line = line
        m = CARD_NO_RE.search(raw)
        if m:
            card_no = m.group(1)
            card_nos.append(card_no)
            # Holder name: first line of the (up to 3) name/address lines directly above this one.
            k, steps = len(prev), 0
            while steps < 3 and k > 0 and _is_header_line(prev[k - 1].strip()):
                k -= 1
                steps += 1
            name = prev[k].strip() if k < len(prev) else ""
            if not name:
                name = first_line
            cur = None
            in_balance = False
            if len(card_nos) == 1 or (kit and _kit_matches(card_no, kit)):
                cur = ParsedStatement(source_file=source_file, card_holder_name=name, card_no=card_no)
                kept.append(cur)
        elif cur is not None:
            on = BALANCE_AS_ON_RE.match(line)
            if on:
                cur.balance_as_on = on.group(1).strip()
                in_balance = True
            else:
                cat = CATEGORY_BALANCE_RE.match(line) if in_balance else None
                if cat:
                    cur.category_balances[cat.group(1)] = float(cat.group(2).replace(",", ""))
                else:
                    in_balance = False
                    t = TXN_RE.match(line)
                    if t:
                        cur.transactions.append(Txn(
                            date=t.group("date"), time=t.group("time"), description=t.group("desc").strip(),
                            type=t.group("type"), currency=t.group("currency"),
                            amount=float(t.group("amount").replace(",", "")),
                            balance=float(t.group("balance").replace(",", "")),
                        ))
        prev.append(raw)
        if len(prev) > 3:
            del prev[0]
    if not card_nos:
        raise StatementParseError("Could not find 'Card No :' on statement")
    pick = kept[0]
    if kit and len(card_nos) > 1:
        found = next((st for st in kept if _kit_matches(st.card_no, kit)), None)
        if found is None:
            raise StatementParseError(
                f"Kit {kit} not found in the statement (kits in PDF: {', '.join(card_nos)})")
        pick = found
    if not pick.card_holder_name:
        raise StatementParseError("Could not find cardholder name on first page")
    return pick


def parse_statement(pdf_path: str | Path, kit: str = "") -> ParsedStatement:
    """Parse a statement PDF (only the requested kit is kept; blank = the first one)."""
    with pdfplumber.open(str(pdf_path)) as pdf:
        if not pdf.pages:
            raise StatementParseError("PDF has no pages")
        return parse_lines(_page_lines(pdf), str(pdf_path), kit)


BASE_HEADERS = ["Mobile", "Kit", "Card Holder Name", "Card No", "Date", "Time", "Description",
                "Type", "Currency", "TxnAmt", "Balance"]
BASE_WIDTHS = [13, 14, 22, 22, 12, 8, 46, 6, 9, 12, 12]


def _category_columns(statements: list[ParsedStatement]) -> list[str]:
    seen: set[str] = set()
    for s in statements:
        seen.update(s.category_balances)
    return [k for k in KNOWN_CATEGORY_ORDER if k in seen] + sorted(k for k in seen if k not in KNOWN_CATEGORY_ORDER)


def dedupe_statements(statements: list[ParsedStatement]) -> list[ParsedStatement]:
    """Drop repeated transactions (same card, date, time, description, type, amount, balance),
    within one statement and across statements (e.g. overlapping runs or a kit listed twice)."""
    seen: set[tuple] = set()
    for s in statements:
        kept = []
        for t in s.transactions:
            key = (s.card_no, t.date, t.time, t.description, t.type, t.currency, t.amount, t.balance)
            if key not in seen:
                seen.add(key)
                kept.append(t)
        s.transactions = kept
    # A card that appears twice with the same data would otherwise give an empty duplicate summary row.
    out, cards = [], set()
    for s in statements:
        if s.transactions or s.card_no not in cards:
            out.append(s)
            cards.add(s.card_no)
    return out


def export_excel(statements: list[ParsedStatement], output_path: str | Path) -> int:
    """Write every transaction of every statement to one sheet, plus a per-account summary sheet.
    Returns the number of transaction rows written.

    Uses openpyxl's write-only mode: rows are streamed to disk as they are produced, so memory stays
    constant however many transactions there are (the normal mode keeps every cell object in memory)."""
    statements = dedupe_statements(statements)
    cats = _category_columns(statements)
    headers = BASE_HEADERS + ["Balance As On"] + [f"{c} Balance" for c in cats]
    widths = BASE_WIDTHS + [20] + [12] * len(cats)
    head_font = Font(bold=True, color="FFFFFF")
    head_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    center = Alignment(horizontal="center")

    wb = Workbook(write_only=True)

    def new_sheet(title, cols, col_widths):
        ws = wb.create_sheet(title)
        for i, w in enumerate(col_widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "A2"
        head = []
        for h in cols:
            c = WriteOnlyCell(ws, value=h)
            c.font, c.fill, c.alignment = head_font, head_fill, center
            head.append(c)
        ws.append(head)
        return ws

    def money(ws, v):
        c = WriteOnlyCell(ws, value=v)
        c.number_format = "#,##0.00"
        return c

    ws = new_sheet("Transactions", headers, widths)
    total = 0
    for s in statements:
        cat_vals = [s.category_balances.get(c) for c in cats]
        for t in s.transactions:
            ws.append([s.mobile, s.kit, s.card_holder_name, s.card_no, t.date, t.time, t.description,
                       t.type, t.currency, money(ws, t.amount), money(ws, t.balance), s.balance_as_on, *cat_vals])
            total += 1
    if total:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{total + 1}"

    # One line per account: quick overview of who was downloaded.
    sum_headers = ["Mobile", "Kit", "Card Holder Name", "Card No", "Transactions", "Total CR", "Total DR",
                   "Balance As On"] + [f"{c} Balance" for c in cats]
    sm = new_sheet("Summary", sum_headers, [13, 14, 22, 22, 13, 14, 14, 20] + [12] * len(cats))
    for s in statements:
        cr = dr = 0.0
        for t in s.transactions:  # one pass for both totals
            if t.type == "CR":
                cr += t.amount
            elif t.type == "DR":
                dr += t.amount
        sm.append([s.mobile, s.kit, s.card_holder_name, s.card_no, len(s.transactions),
                   money(sm, round(cr, 2)), money(sm, round(dr, 2)), s.balance_as_on,
                   *[s.category_balances.get(c) for c in cats]])

    wb.save(str(output_path))
    return total


def export_balances(rows, output_path: str | Path) -> dict[str, float]:
    """One row per account with its card balance per category (INR first), plus a TOTAL row.

    rows: list of (downloader.Card, downloader.CardResult). Failed accounts are listed too, with the
    reason, so nothing goes missing. Returns the totals per category.
    """
    seen: set[str] = set()
    for _, r in rows:
        seen.update((r.balances or {}).keys())
    order = ["INR"] + [k for k in KNOWN_CATEGORY_ORDER if k != "INR"]
    cats = [k for k in order if k in seen] + sorted(k for k in seen if k not in order)
    if not cats:
        cats = ["INR"]
    headers = ["#", "Mobile", "Status"] + [f"{c} Balance" for c in cats] + ["Remarks"]
    widths = [5, 14, 10] + [16] * len(cats) + [50]
    head_font = Font(bold=True, color="FFFFFF")
    head_fill = PatternFill(start_color="4A148C", end_color="4A148C", fill_type="solid")
    money = "#,##0.00"

    wb = Workbook()
    ws = wb.active
    ws.title = "Card Balances"
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=1, column=i, value=h)
        c.font, c.fill, c.alignment = head_font, head_fill, Alignment(horizontal="center")
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

    totals = {c: 0.0 for c in cats}
    ok_rows = 0
    for n, (card, r) in enumerate(rows, start=1):
        bal = r.balances or {}
        status = "OK" if r.balances is not None else ("No data" if r.ok else "Failed")
        row = [n, card.card_number, status] + [bal.get(c) for c in cats]
        row.append("" if r.balances is not None else r.message)
        for i, v in enumerate(row, start=1):
            ws.cell(row=n + 1, column=i, value=v)
        for j, c in enumerate(cats):
            ws.cell(row=n + 1, column=4 + j).number_format = money
            if bal.get(c) is not None:
                totals[c] += bal[c]
        if r.balances is not None:
            ok_rows += 1
        else:
            ws.cell(row=n + 1, column=3).font = Font(color="C62828", bold=True)

    # TOTAL row
    t = len(rows) + 2
    total_fill = PatternFill(start_color="F3E5F5", end_color="F3E5F5", fill_type="solid")
    ws.cell(row=t, column=2, value="TOTAL")
    ws.cell(row=t, column=3, value=f"{ok_rows} of {len(rows)}")
    for j, c in enumerate(cats):
        cell = ws.cell(row=t, column=4 + j, value=round(totals[c], 2))
        cell.number_format = money
    for i in range(1, len(headers) + 1):
        ws.cell(row=t, column=i).font = Font(bold=True)
        ws.cell(row=t, column=i).fill = total_fill
    if rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{t - 1}"
    wb.save(str(output_path))
    return {c: round(v, 2) for c, v in totals.items()}
