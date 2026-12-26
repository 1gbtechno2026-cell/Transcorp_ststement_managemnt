"""Date filtering and statement summary (opening/closing balances, totals)."""
from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date

from .parser import Transaction, mask_card


@dataclass
class Statement:
    card_number: str
    card_holder: str
    period_from: date
    period_to: date
    opening_balance: float | None
    closing_balance: float | None
    total_debit: float
    total_credit: float
    transactions: list[Transaction] = field(default_factory=list)

    @property
    def masked_card(self) -> str:
        return mask_card(self.card_number)

    def to_json(self) -> dict:
        return {
            "card_number": self.masked_card,
            "card_holder": self.card_holder,
            "period_from": self.period_from.isoformat(),
            "period_to": self.period_to.isoformat(),
            "opening_balance": self.opening_balance,
            "closing_balance": self.closing_balance,
            "total_debit": self.total_debit,
            "total_credit": self.total_credit,
            "count": len(self.transactions),
            "transactions": [t.to_json() for t in self.transactions],
        }


def filter_by_date(txns: list[Transaction], date_from: date | None, date_to: date | None) -> list[Transaction]:
    return [
        t for t in txns
        if (date_from is None or t.date >= date_from) and (date_to is None or t.date <= date_to)
    ]


def cards_in(txns: list[Transaction]) -> list[str]:
    return sorted({t.card_number for t in txns})


def build_statement(
    all_txns: list[Transaction],
    card_number: str | None,
    date_from: date | None,
    date_to: date | None,
) -> Statement:
    """Build a statement for one card over [date_from, date_to] (inclusive; None = open-ended)."""
    card_txns = [t for t in all_txns if card_number is None or t.card_number == card_number]
    # Stable sort keeps file order within the same day (matters for running balances).
    card_txns = sorted(card_txns, key=lambda t: t.date)
    in_range = filter_by_date(card_txns, date_from, date_to)

    period_from = date_from or (in_range[0].date if in_range else (card_txns[0].date if card_txns else date.today()))
    period_to = date_to or (in_range[-1].date if in_range else period_from)

    total_debit = round(sum(t.debit for t in in_range), 2)
    total_credit = round(sum(t.credit for t in in_range), 2)

    # Balances are only known if the source had a balance column.
    opening = closing = None
    if in_range and in_range[0].balance is not None:
        first = in_range[0]
        opening = round(first.balance - first.credit + first.debit, 2)
    elif not in_range:
        before = [t for t in card_txns if date_from and t.date < date_from and t.balance is not None]
        if before:
            opening = before[-1].balance
    if opening is not None:
        closing = round(opening + total_credit - total_debit, 2)

    holder = next((t.card_holder for t in card_txns if t.card_holder), "")
    return Statement(
        card_number=card_number or (card_txns[0].card_number if card_txns else ""),
        card_holder=holder,
        period_from=period_from,
        period_to=period_to,
        opening_balance=opening,
        closing_balance=closing,
        total_debit=total_debit,
        total_credit=total_credit,
        transactions=in_range,
    )
