# -*- coding: utf-8 -*-
"""Add the visual exhibits to the Board action plan without disturbing the
hand-curated sections (6.5, 6.6, 25) already present in the document.

All 11 existing exhibits are re-rendered with sequential numbers and ten new
exhibits are inserted at the analytical points where they are most useful. A new
section 6.2.1 adds the historical collection table by CL status (Jan-2025 to
Sep-2026) and its matching Exhibit 8 infographic.
The model state is pinned to the zero-opening-suspense convention already
reflected in the existing action plan, so the new visuals match every table
and narrative figure in the document.
"""
from __future__ import annotations

import io
import os
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

from blil_pipeline import config, docxbuild, drivers, facts, infographics  # noqa: E402

DOCX = config.PLAN
MUTED = RGBColor(0x66, 0x66, 0x66)

# old caption number -> (renderer, new caption number)
OLD_TO_NEW = {
    1: (infographics.exec_dashboard, 1),
    2: (infographics.pfims_trend, 3),
    3: (infographics.market_rates, 4),
    4: (infographics.strategy_pillars, 5),
    5: (infographics.npl_bridge, 6),
    6: (infographics.disbursement_mix, 11),
    7: (infographics.funding_gap, 13),
    8: (infographics.profit_quality, 14),
    9: (infographics.restatement_compare, 16),
    10: (infographics.scenarios_compare, 17),
    11: (infographics.leverage_tornado, 18),
}

NEW = [
    # (anchor prefix, renderer, caption number, caption, alt)
    ("2.2 PFIMS-3", infographics.base_position, 2,
     "Exhibit 2 \u00b7 Base position at 30-Sep-26: balance-sheet composition, 9M-2026 result and "
     "asset-quality metrics. BDT million unless stated.",
     "Balance sheet composition of assets and liabilities, four base metric cards and the 9M-2026 "
     "profit and loss summary at 30 September 2026."),
    ("6.3 Recovery protocol", infographics.collection_engine, 7,
     "Exhibit 7 \u00b7 Collection engine: total loan collection by source and NPL share, FY2027\u2013FY2031, "
     "BDT million.",
     "Stacked bar chart of interest received, performing principal and NPL cash recovery by year."),
    ("6.5 Account-wise recovery", infographics.borrower_pipeline, 9,
     "Exhibit 9 \u00b7 Named-borrower recovery pipeline: nine named groups Tk 1,429m plus other named "
     "accounts and residual = Tk 2,050m.",
     "Horizontal bar chart of the five-year cash pipeline for nine named borrowers with the recovery "
     "source build and concentration notes."),
    ("10. Section 5", infographics.deposit_liability_engine, 10,
     "Exhibit 10 \u00b7 Deposit and bank-liability engine: public deposit collection and encashment, and "
     "bank liability repayment, BDT million.",
     "Stacked bars of corporate and individual deposit collection against encashment, and stacked "
     "bars of bank liabilities declining as repayments are made."),
    ("__BEFORE_FUNDING_GAP__", infographics.cashflow_bridge, 12,
     "Exhibit 12 \u00b7 Cash sources and uses: total inflows and outflows and how the yearly funding "
     "gap is bridged, BDT million.",
     "Grouped bars of total cash inflows and outflows, and stacked bars of investment liquidation and "
     "new funding required to bridge the net cash gap."),
    ("15. Restatement bridge", infographics.balance_sheet_trajectory, 15,
     "Exhibit 15 \u00b7 Balance-sheet trajectory: net loans, deposits, loan/deposit ratio and "
     "shareholders' equity, FY2027\u2013FY2031, BDT million.",
     "Grouped bars of net loans and deposits with the loan-to-deposit ratio, and bars of shareholders' "
     "equity remaining negative every year."),
    ("24. Resolutions requested", infographics.action_timeline, 19,
     "Exhibit 19 \u00b7 Governance: next-30-day actions with owners and deadlines, and FY2027 decision "
     "gates with pre-agreed fallbacks.",
     "Timeline list of seven immediate actions with owners and deadlines beside four decision-gate "
     "cards with fallback actions."),
    ("25.3 Resolution and liquidation", infographics.peer_benchmark, 20,
     "Exhibit 20 \u00b7 FC sector peer benchmark: NPL ratio and net profit versus listed finance-company "
     "peers.",
     "Horizontal bar charts comparing BLIL's NPL ratio and plan target against sector and peer "
     "benchmarks, and peer net profit or loss."),
    ("Appendix A.", infographics.sector_resolution_sentiment, 21,
     "Exhibit 21 \u00b7 FC sector resolution milestones, deposit growth and sentiment read.",
     "Bar chart of NBFC sector deposits alongside resolution milestones and depositor, equity and "
     "funding-market sentiment."),
]


def _style_pic_para(p):
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True


def _add_picture_para(doc, png, caption, alt):
    p = doc.add_paragraph()
    _style_pic_para(p)
    run = p.add_run()
    pic = run.add_picture(io.BytesIO(png), width=Inches(7.0))
    try:
        docPr = pic._inline.docPr
        docPr.set("descr", alt)
        docPr.set("title", caption)
    except Exception:
        pass
    cp = doc.add_paragraph()
    cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cp.paragraph_format.space_before = Pt(0)
    cp.paragraph_format.space_after = Pt(8)
    r = cp.add_run(caption)
    r.italic = True
    r.font.size = Pt(8.5)
    r.font.name = "Calibri"
    r.font.color.rgb = MUTED
    return p, cp


def _replace_caption_prefix(caption_p, new_num):
    old_text = caption_p.text
    dot = old_text.find("\u00b7")
    rest = old_text[dot:] if dot >= 0 else old_text
    new_text = f"Exhibit {new_num} {rest}"
    if caption_p.runs:
        caption_p.runs[0].text = new_text
        for r in caption_p.runs[1:]:
            r.text = ""
    else:
        caption_p.add_run(new_text)


def _find_para(doc, prefix, startswith=True):
    for p in doc.paragraphs:
        t = p.text.strip()
        if (startswith and t.startswith(prefix)) or (not startswith and prefix in t):
            return p
    raise SystemExit(f"Anchor paragraph not found: {prefix!r}")


def _image_el_before(caption_p):
    el = caption_p._p.getprevious()
    while el is not None:
        if el.tag == qn("w:p") and el.findall(".//" + qn("w:drawing")):
            return el
        el = el.getprevious()
    raise SystemExit("No image paragraph found before caption")


def _para_before(doc, anchor, text, style=None, bold=False, italic=False,
                 size=10.5, color=None, space_after=4):
    p = doc.add_paragraph(style=style)
    r = p.add_run(text)
    r.bold = bold
    r.italic = italic
    r.font.name = "Calibri"
    r.font.size = Pt(size)
    if color is not None:
        r.font.color.rgb = color
    p.paragraph_format.space_after = Pt(space_after)
    anchor._p.addprevious(p._p)
    return p


def _insert_historical_collection_section(doc, anchor, m):
    """Insert section 6.2.1: period note, table by CL status, memo and exhibit."""
    st = infographics.historical_collection_by_status()
    cls = st["classified"]
    blank = st["blank"]
    rows = st["rows"]
    by_code = {r["code"]: r for r in rows}
    uc, sma, bl = by_code["UC"], by_code["SMA"], by_code["BL"]

    _para_before(
        doc, anchor,
        "6.2.1 Historical collection by CL status \u2014 January 2025 to September 2026",
        style="Heading 3", bold=True, size=12, color=RGBColor(0x1F, 0x3B, 0x5C), space_after=4)

    body = (
        "Period covered: January 2025 to September 2026 (21 monthly 'Data Sheet Loan' files). "
        "Historical collection is the average monthly 'Recovery in Current Month' per account in "
        "BLIL_CashFlow.xlsb (sheet Inflow_27_32), grouped by the CL status reported in the "
        "30-Sep-2026 classification report; latest balance is as at 30-Sep-2026. Across the "
        f"{cls['accounts']} status-populated accounts historical collection averaged Tk {cls['avg']:.2f}m "
        f"per month (Tk {cls['annual']:.2f}m annualised). UC and SMA generated "
        f"{(uc['share'] + sma['share']) * 100:.1f}% of historical collections on "
        f"{(uc['share_bal'] + sma['share_bal']) * 100:.1f}% of latest balance, while Bad/Loss carried "
        f"{bl['share_bal'] * 100:.1f}% of latest balance but generated {bl['share'] * 100:.1f}% of "
        f"collections ({bl['yield_pct'] * 100:.1f}% annualised yield)."
    )
    _para_before(doc, anchor, body, size=10.5, space_after=5)

    _para_before(
        doc, anchor,
        "Table 6.2.1 \u00b7 Historical collection by CL status \u2014 January 2025 to September 2026 "
        "(BDT million unless stated)",
        bold=True, size=10.0, color=RGBColor(0x1F, 0x3B, 0x5C), space_after=4)

    headers = [
        "CL status", "Accounts", "Latest balance (BDT m)",
        "Avg monthly collection (BDT m)", "Annualised run-rate (BDT m)",
        "Share of collection", "Yield on balance",
    ]
    table_rows = []
    for r in rows:
        table_rows.append([
            r["label"], f"{r['accounts']:,}", f"{r['balance']:,.1f}", f"{r['avg']:,.2f}",
            f"{r['annual']:,.1f}", f"{r['share'] * 100:.1f}%", f"{r['yield_pct'] * 100:.1f}%",
        ])
    table_rows.append([
        "Sub-total \u2014 status-populated accounts", f"{cls['accounts']:,}",
        f"{cls['balance']:,.1f}", f"{cls['avg']:,.2f}", f"{cls['annual']:,.1f}",
        "100.0%", f"{cls['yield_pct'] * 100:.1f}%",
    ])

    before = set(doc.element.body.iterchildren())
    docxbuild.add_table(
        doc,
        {"headers": headers, "rows": table_rows},
        widths=[1.70, 0.55, 0.95, 1.15, 1.05, 0.90, 0.75],
        font_size=7.8,
        first_col_bold=True,
        total_rows={len(table_rows)},
        align_right_from=1,
    )
    new_els = [el for el in doc.element.body.iterchildren() if el not in before]
    for el in new_els:
        anchor._p.addprevious(el)

    memo = (
        f"Memo: {blank['accounts']} accounts carry no CL status in Inflow_27_32 \u2014 all have nil latest "
        f"balance and Tk {blank['avg']:.2f}m per month (Tk {blank['annual']:.2f}m annualised) of historical "
        "recovery; they are excluded from the status table above. Yield = annualised average monthly "
        "collection \u00f7 latest balance at 30-Sep-2026."
    )
    _para_before(doc, anchor, memo, italic=True, size=8.5, color=MUTED, space_after=8)

    caption = (
        "Exhibit 8 \u00b7 Historical collection by CL status, January 2025 \u2013 September 2026: "
        "average monthly recovery, annualised run-rate, balance-versus-collection mix and yield. "
        "BDT million unless stated."
    )
    alt = (
        "Horizontal bars of average monthly historical collection by CL status from January 2025 to "
        "September 2026, stacked bars comparing latest balance with collection mix, and annualised "
        "yield on latest balance."
    )
    png = infographics.historical_collection_status(m)
    p, cp = _add_picture_para(doc, png, caption, alt)
    anchor._p.addprevious(p._p)
    anchor._p.addprevious(cp._p)


def main():
    drv = drivers.load_drivers(config.DRIVERS)
    # Match the model convention embedded in the current action plan.
    drv["interest_suspense"]["opening_suspense"] = 0.0
    m, _a = facts.context(drv)

    doc = Document(str(DOCX))

    # 1) Re-render and replace the 11 existing exhibits, renumbering captions.
    captions = [p for p in doc.paragraphs if p.text.strip().startswith("Exhibit ")]
    existing = []
    for cp in captions:
        txt = cp.text.strip()
        try:
            old_num = int(txt.split()[1])
        except (ValueError, IndexError):
            continue
        if old_num in OLD_TO_NEW:
            existing.append((old_num, cp))
    if len(existing) != 11:
        raise SystemExit(f"Expected 11 existing exhibits, found {len(existing)}")
    for old_num, cp in sorted(existing, key=lambda x: x[0]):
        fn, new_num = OLD_TO_NEW[old_num]
        png = fn(m)
        old_img_el = _image_el_before(cp)
        # Caption text and image alt/title must both use the final number.
        rest = cp.text[cp.text.find("\u00b7"):] if "\u00b7" in cp.text else ""
        new_caption = f"Exhibit {new_num} {rest}".strip()
        new_p, _new_cp = _add_picture_para(doc, png, new_caption, new_caption)
        cp._p.addprevious(new_p._p)
        cp._p.getparent().remove(old_img_el)
        # remove temporary caption created at end
        _new_cp._p.getparent().remove(_new_cp._p)
        _replace_caption_prefix(cp, new_num)

    # 2) Insert the nine other new exhibits before their anchors.
    inserted = []
    for anchor_prefix, fn, num, caption, alt in NEW:
        png = fn(m)
        p, cp = _add_picture_para(doc, png, caption, alt)
        if anchor_prefix == "__BEFORE_FUNDING_GAP__":
            gap_caption = _find_para(doc, "Exhibit 13 ")
            gap_img_el = _image_el_before(gap_caption)
            gap_img_el.addprevious(p._p)
            gap_img_el.addprevious(cp._p)
        else:
            anchor = _find_para(doc, anchor_prefix)
            anchor._p.addprevious(p._p)
            anchor._p.addprevious(cp._p)
        inserted.append(num)

    # 3) Insert 6.2.1 historical collection table + Exhibit 8 before 6.3.
    hist_anchor = _find_para(doc, "6.3 Recovery protocol")
    _insert_historical_collection_section(doc, hist_anchor, m)
    inserted.append(8)

    tmp = DOCX.with_suffix(".docx.tmp")
    doc.save(str(tmp))
    os.replace(str(tmp), str(DOCX))
    print(f"Updated {DOCX}")
    print(f"Inserted new exhibits: {sorted(inserted)}")
    print(f"Total paragraphs={len(doc.paragraphs)} tables={len(doc.tables)} images={len(doc.inline_shapes)}")


if __name__ == "__main__":
    main()
