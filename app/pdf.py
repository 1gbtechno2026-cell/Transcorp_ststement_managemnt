"""Render a Statement to a branded PDF using ReportLab."""
from __future__ import annotations

import io
from datetime import datetime
from xml.sax.saxutils import escape as E

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from . import config
from .statement import Statement

BRAND = colors.HexColor(config.BRAND_COLOR)


def _money(v: float | None) -> str:
    if v is None:
        return "-"
    return f"{v:,.2f}"


def _fmt_date(d) -> str:
    return d.strftime("%d-%b-%Y")


def _footer(canvas, doc):
    canvas.saveState()
    canvas.setFont("Helvetica", 7.5)
    canvas.setFillColor(colors.grey)
    w, _ = A4
    canvas.drawString(15 * mm, 10 * mm, config.SUPPORT_LINE)
    canvas.drawRightString(w - 15 * mm, 10 * mm, f"Page {doc.page}")
    canvas.drawString(15 * mm, 6 * mm, "This is a system-generated statement and does not require a signature.")
    canvas.restoreState()


def render_pdf(st: Statement) -> bytes:
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=A4, leftMargin=15 * mm, rightMargin=15 * mm, topMargin=14 * mm, bottomMargin=18 * mm,
        title=f"Card Statement {st.masked_card}", author=config.COMPANY_NAME,
    )
    ss = getSampleStyleSheet()
    h = ParagraphStyle("h", parent=ss["Title"], textColor=BRAND, fontSize=18, alignment=0, spaceAfter=2)
    sub = ParagraphStyle("sub", parent=ss["Normal"], fontSize=9, textColor=colors.grey)
    cell = ParagraphStyle("cell", parent=ss["Normal"], fontSize=8, leading=10)
    lbl = ParagraphStyle("lbl", parent=ss["Normal"], fontSize=8, textColor=colors.grey)
    val = ParagraphStyle("val", parent=ss["Normal"], fontSize=10, fontName="Helvetica-Bold")

    story = [
        Paragraph(E(config.COMPANY_NAME), h),
        Paragraph(f"{E(config.COMPANY_TAGLINE)} &nbsp;|&nbsp; {E(config.COMPANY_ADDRESS)}", sub),
        Spacer(1, 6 * mm),
    ]

    info = [
        [Paragraph("Card Number", lbl), Paragraph("Card Holder", lbl), Paragraph("Statement Period", lbl), Paragraph("Generated On", lbl)],
        [Paragraph(st.masked_card, val), Paragraph(E(st.card_holder or "-"), val),
         Paragraph(f"{_fmt_date(st.period_from)} to {_fmt_date(st.period_to)}", val),
         Paragraph(datetime.now().strftime("%d-%b-%Y %H:%M"), val)],
    ]
    t = Table(info, colWidths=[45 * mm, 45 * mm, 55 * mm, 35 * mm])
    t.setStyle(TableStyle([("BOX", (0, 0), (-1, -1), 0.5, colors.lightgrey), ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F5F8FC")),
                           ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4)]))
    story += [t, Spacer(1, 4 * mm)]

    cur = config.CURRENCY
    summary = [
        [Paragraph(f"Opening Balance ({cur})", lbl), Paragraph(f"Total Credits ({cur})", lbl),
         Paragraph(f"Total Debits ({cur})", lbl), Paragraph(f"Closing Balance ({cur})", lbl)],
        [Paragraph(_money(st.opening_balance), val), Paragraph(_money(st.total_credit), val),
         Paragraph(_money(st.total_debit), val), Paragraph(_money(st.closing_balance), val)],
    ]
    t = Table(summary, colWidths=[45 * mm] * 4)
    t.setStyle(TableStyle([("BOX", (0, 0), (-1, -1), 0.5, colors.lightgrey), ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4)]))
    story += [t, Spacer(1, 6 * mm)]

    has_bal = any(x.balance is not None for x in st.transactions)
    head = ["Date", "Description", "Reference", f"Debit ({cur})", f"Credit ({cur})"] + ([f"Balance ({cur})"] if has_bal else [])
    rows = [head]
    for x in st.transactions:
        r = [_fmt_date(x.date), Paragraph(E(x.description or "-"), cell), Paragraph(E(x.reference or "-"), cell),
             _money(x.debit) if x.debit else "", _money(x.credit) if x.credit else ""]
        if has_bal:
            r.append(_money(x.balance))
        rows.append(r)
    if len(rows) == 1:
        rows.append(["", Paragraph("No transactions in this period.", cell), "", "", ""] + ([""] if has_bal else []))

    widths = [22 * mm, 62 * mm, 30 * mm, 22 * mm, 22 * mm] + ([22 * mm] if has_bal else [])
    if not has_bal:
        widths[1] += 22 * mm
    t = Table(rows, colWidths=widths, repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), BRAND), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"), ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("ALIGN", (3, 0), (-1, -1), "RIGHT"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F7F9FB")]),
        ("LINEBELOW", (0, 0), (-1, -1), 0.25, colors.lightgrey),
        ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    story.append(t)

    doc.build(story, onFirstPage=_footer, onLaterPages=_footer)
    return buf.getvalue()
