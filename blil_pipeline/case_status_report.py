"""Generate a professional PDF case status report from the latest BLIL case register.

Source: Input_Files/Case Status as December 2026 Details xlsb (Latest) 29.12.2026 (1).xlsb
Sheet: "Mamun Only" (tagged "On December 2026" in the register; case statuses as on 12.11.2026)

Output: Generated_Outputs/Case_Status_Report_December-2026.pdf

Re-run for any new register period: python blil_pipeline/case_status_report.py
Requires: reportlab, pyxlsb  (run with: uv run --with reportlab --with pyxlsb)
"""

from __future__ import annotations

from collections import Counter, OrderedDict
from datetime import datetime, timedelta

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    BaseDocTemplate,
    Frame,
    PageTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
    KeepTogether,
)
from reportlab.lib.enums import TA_LEFT, TA_RIGHT, TA_CENTER

import pyxlsb

ROOT = "D:/blil"
SRC_XLSB = ROOT + "/Input_Files/Case Status as December 2026 Details xlsb (Latest) 29.12.2026 (1).xlsb"
SRC_SHEET = "Mamun Only"
OUT_PDF = ROOT + "/Generated_Outputs/Case_Status_Report_December-2026.pdf"

FI_STATUS_DATE = "12.11.2026"   # "Case Status as on" date printed in the register header
FILE_DATE = "29.12.2026"        # source file date stamp

NAVY = colors.HexColor("#12355B")
STEEL = colors.HexColor("#2E5E8C")
LIGHT = colors.HexColor("#EEF3F8")
MID = colors.HexColor("#D9E4F0")
RULE = colors.HexColor("#B9C7D6")
INK = colors.HexColor("#1F2A36")
MUTED = colors.HexColor("#5A6B7C")
RED = colors.HexColor("#9E2B2B")
GREEN = colors.HexColor("#2F6B3A")


def xl_serial_to_date(v):
    if v is None:
        return None
    try:
        return (datetime(1899, 12, 30) + timedelta(days=float(v))).strftime("%d-%b-%Y")
    except (TypeError, ValueError):
        s = str(v).strip()
        return s or None


def clean_status(v):
    if v is None:
        return ""
    s = str(v).strip()
    for prefix in ("Case Status-", "Case Status:", "Case Status"):
        if s.startswith(prefix):
            s = s[len(prefix):].strip()
    return s


def money(v):
    if v is None:
        return ""
    try:
        return f"{float(v):,.2f}"
    except (TypeError, ValueError):
        return str(v).strip()


def load_cases(path=SRC_XLSB, sheet=SRC_SHEET):
    cases = []
    with pyxlsb.open_workbook(path) as wb:
        with wb.get_sheet(sheet) as ws:
            rows = [[c.v for c in r] for r in ws.rows()]
    # header row is index 3 (0-based): S.N, S.L, Client Name, A/C Number, Court Name,
    # Case number with date, Case Amount, Law Firm, Next Date, Case Status as on 12.11.2026,
    # (blank), Plaintiff, Case Filing Year
    for r in rows[4:]:
        if not any(v is not None for v in r):
            continue
        client = str(r[3]).strip() if r[3] else ""
        case_no = str(r[6]).strip() if r[6] else ""
        if not client and not case_no:
            continue
        amount = None
        try:
            amount = float(r[7])
        except (TypeError, ValueError):
            amount = None
        cases.append(
            {
                "sl": str(r[2]).strip() if r[2] is not None else "",
                "client": client,
                "ac": str(r[4]).strip() if r[4] is not None else "",
                "court": str(r[5]).strip() if r[5] else "",
                "case_no": case_no,
                "amount": amount,
                "firm": str(r[8]).strip() if r[8] else "",
                "next_date": xl_serial_to_date(r[9]),
                "status": clean_status(r[10]),
                "plaintiff": str(r[12]).strip() if r[12] else "",
                "year": str(r[13]).strip() if r[13] is not None else "",
            }
        )
    return cases


def pct(n, total):
    return f"{(n / total * 100):.1f}%" if total else "0.0%"


def build_styles():
    return {
        "title": ParagraphStyle("title", fontName="Helvetica-Bold", fontSize=17, leading=21, textColor=NAVY, alignment=TA_LEFT, spaceAfter=2),
        "subtitle": ParagraphStyle("subtitle", fontName="Helvetica", fontSize=10.5, leading=14, textColor=MUTED, alignment=TA_LEFT, spaceAfter=8),
        "h2": ParagraphStyle("h2", fontName="Helvetica-Bold", fontSize=11.5, leading=15, textColor=STEEL, alignment=TA_LEFT, spaceBefore=14, spaceAfter=5),
        "meta": ParagraphStyle("meta", fontName="Helvetica", fontSize=8.5, leading=12, textColor=INK, alignment=TA_LEFT),
        "cell": ParagraphStyle("cell", fontName="Helvetica", fontSize=7.3, leading=9, textColor=INK, alignment=TA_LEFT),
        "cellb": ParagraphStyle("cellb", fontName="Helvetica-Bold", fontSize=7.3, leading=9, textColor=NAVY, alignment=TA_LEFT),
        "cellr": ParagraphStyle("cellr", fontName="Helvetica", fontSize=7.3, leading=9, textColor=INK, alignment=TA_RIGHT),
        "cellbr": ParagraphStyle("cellbr", fontName="Helvetica-Bold", fontSize=7.3, leading=9, textColor=NAVY, alignment=TA_RIGHT),
        "kpi_v": ParagraphStyle("kpi_v", fontName="Helvetica-Bold", fontSize=15, leading=18, textColor=NAVY, alignment=TA_CENTER),
        "kpi_l": ParagraphStyle("kpi_l", fontName="Helvetica", fontSize=7.5, leading=10, textColor=MUTED, alignment=TA_CENTER),
    }


def footer(canvas, doc):
    canvas.saveState()
    canvas.setStrokeColor(RULE)
    canvas.setLineWidth(0.6)
    canvas.line(18 * mm, 12 * mm, landscape(A4)[0] - 18 * mm, 12 * mm)
    canvas.setFont("Helvetica", 7)
    canvas.setFillColor(MUTED)
    canvas.drawString(18 * mm, 8 * mm, "BLIL — NPL Recovery | Case Status & Legal Action Report — Confidential")
    canvas.drawRightString(landscape(A4)[0] - 18 * mm, 8 * mm, f"Page {doc.page}")
    canvas.restoreState()


def make_pdf(cases):
    total = len(cases)
    with_status = sum(1 for c in cases if c["status"])
    total_amount = sum(c["amount"] or 0 for c in cases)
    status_counter = Counter(c["status"] for c in cases if c["status"])
    firm_counter = Counter(c["firm"] for c in cases if c["firm"])
    plaintiff_counter = Counter(c["plaintiff"] for c in cases if c["plaintiff"])
    year_counter = Counter(c["year"] for c in cases if c["year"])
    next_dated = [(c["next_date"], c) for c in cases if c["next_date"]]
    next_dated.sort(key=lambda t: t[0])
    upcoming = next_dated[:12]

    S = build_styles()
    doc = BaseDocTemplate(OUT_PDF, pagesize=landscape(A4), leftMargin=14 * mm, rightMargin=14 * mm,
                          topMargin=14 * mm, bottomMargin=16 * mm,
                          title="BLIL Case Status & Legal Action Report — December 2026",
                          author="BLIL NPL Recovery")
    frame = Frame(doc.leftMargin, doc.bottomMargin, doc.width, doc.height, id="main")
    doc.addPageTemplates([PageTemplate(id="page", frames=[frame], onPage=footer)])

    story = []

    # ---------- Title block ----------
    story.append(Paragraph("BLIL — Case Status &amp; Legal Action Report", S["title"]))
    story.append(Paragraph(
        "Bay Leasing and Investment Limited &nbsp;|&nbsp; NPL Recovery Action Plan — Section 3: Case Status and Legal Action Plan", S["subtitle"]))

    meta_rows = [
        ["Source file", "Input_Files/Case Status as December 2026 Details xlsb (Latest) 29.12.2026 (1).xlsb"],
        ["Source sheet", f'{SRC_SHEET} (register tagged "On December 2026")'],
        ["Case statuses as on", FI_STATUS_DATE],
        ["Report generated", datetime.now().strftime("%d-%b-%Y %H:%M")],
        ["Total cases in register", f"{total}"],
        ["Cases with a status recorded", f"{with_status}"],
        ["Total case amount (BDT)", money(total_amount)],
    ]
    meta = Table([[Paragraph(f"<b>{a}</b>", S["cell"]), Paragraph(b, S["cell"])] for a, b in meta_rows],
                 colWidths=[34 * mm, 130 * mm])
    meta.setStyle(TableStyle([
        ("LINEBELOW", (0, 0), (-1, -2), 0.5, RULE),
        ("BACKGROUND", (0, 0), (0, -1), LIGHT),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("TOPPADDING", (0, 0), (-1, -1), 2.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(meta)
    story.append(Spacer(1, 6))

    # ---------- KPI strip ----------
    kpis = [
        ("Total cases", str(total)),
        ("With status", f"{with_status} ({pct(with_status, total)})"),
        ("Case amount (BDT)", money(total_amount)),
        ("Law firms", str(len(firm_counter))),
        ("Next hearings due", str(len(next_dated))),
    ]
    kpi_cells = []
    for i, (label, val) in enumerate(kpis):
        kpi_cells.append([Paragraph(val, S["kpi_v"]), Paragraph(label, S["kpi_l"])])
    kpi = Table(kpi_cells, colWidths=[doc.width / len(kpis)] * len(kpis))
    kpi.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), LIGHT),
        ("BOX", (0, 0), (-1, -1), 0.8, RULE),
        ("INNERGRID", (0, 0), (-1, -1), 0.5, RULE),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(kpi)
    story.append(Spacer(1, 8))

    # ---------- Upcoming hearings ----------
    story.append(Paragraph("1. Upcoming Hearings — Next Dates (next 12)", S["h2"]))
    up_rows = [[Paragraph("<b>Next date</b>", S["cellb"]), Paragraph("<b>Client</b>", S["cellb"]), Paragraph("<b>Case no.</b>", S["cellb"]), Paragraph("<b>Status</b>", S["cellb"]), Paragraph("<b>Law firm</b>", S["cellb"])]]
    for d, c in upcoming:
        up_rows.append([Paragraph(d or "", S["cell"]), Paragraph(c["client"], S["cell"]),
                        Paragraph(c["case_no"], S["cell"]), Paragraph(c["status"], S["cell"]), Paragraph(c["firm"], S["cell"])])
    up_tbl = Table(up_rows, colWidths=[26 * mm, 52 * mm, 42 * mm, 62 * mm, 56 * mm], repeatRows=1)
    up_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), NAVY),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, LIGHT]),
        ("GRID", (0, 0), (-1, -1), 0.4, RULE),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 2.2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2.2),
    ]))
    story.append(up_tbl)
    story.append(Spacer(1, 8))

    # ---------- Full register ----------
    story.append(Paragraph("2. Full Case Register", S["h2"]))
    head = [Paragraph(t, S["cellb"]) for t in ["S.L", "Client / A/C No.", "Court", "Case No.", "Case Amount (BDT)", "Law Firm", "Next Date", "Case Status (as on " + FI_STATUS_DATE + ")", "Plaintiff", "Filing Year"]]
    reg_rows = [head]
    for c in cases:
        reg_rows.append([
            Paragraph(c["sl"], S["cell"]),
            Paragraph(f'{c["client"]} ({c["ac"]})' if c["ac"] else c["client"], S["cell"]),
            Paragraph(c["court"], S["cell"]),
            Paragraph(c["case_no"], S["cell"]),
            Paragraph(money(c["amount"]), S["cellr"]),
            Paragraph(c["firm"], S["cell"]),
            Paragraph(c["next_date"] or "", S["cell"]),
            Paragraph(c["status"], S["cell"]),
            Paragraph(c["plaintiff"], S["cell"]),
            Paragraph(c["year"], S["cell"]),
        ])
    reg_tbl = Table(reg_rows, colWidths=[8 * mm, 38 * mm, 22 * mm, 32 * mm, 20 * mm, 24 * mm, 16 * mm, 38 * mm, 22 * mm, 12 * mm], repeatRows=1, hAlign="LEFT")
    reg_style = [
        ("BACKGROUND", (0, 0), (-1, 0), NAVY),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, LIGHT]),
        ("GRID", (0, 0), (-1, -1), 0.4, RULE),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 1.8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 1.8),
        ("LEFTPADDING", (0, 0), (-1, -1), 3),
        ("RIGHTPADDING", (0, 0), (-1, -1), 3),
    ]
    for i, c in enumerate(cases, start=1):
        s = c["status"].lower()
        if any(k in s for k in ("written off", "settled", "withdraw", "dismiss")):
            reg_style.append(("TEXTCOLOR", (7, i), (7, i), GREEN))
        elif any(k in s for k in ("transfer", "stay", "decree")):
            reg_style.append(("TEXTCOLOR", (7, i), (7, i), RED))
    reg_tbl.setStyle(TableStyle(reg_style))
    story.append(reg_tbl)
    story.append(Spacer(1, 10))
    story.append(Paragraph(
        "Notes: Amounts in BDT as recorded in the source register. Next dates include Excel serial dates converted "
        "from the register. Statuses reflect the register column 'Case Status as on " + FI_STATUS_DATE + "'; blanks mean "
        "no status was recorded in the source file. Source: BLIL case register (December 2026), sheet '" + SRC_SHEET + "'.",
        S["meta"]))

    doc.build(story)
    return OUT_PDF


def main():
    cases = load_cases()
    out = make_pdf(cases)
    print(f"wrote {out} — {len(cases)} cases")


if __name__ == "__main__":
    main()
