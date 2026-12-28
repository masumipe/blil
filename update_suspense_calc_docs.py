# -*- coding: utf-8 -*-
"""Update BLIL Five-Year Recovery Action Plan documents with the interest-suspense
income-reversal calculation (from Portfolio 30.10.2026.xls Suspense column).

Rule (per account, BDT Taka):
  threshold = outstanding − suspense   (clean principal portion)
  Case A: recovery < threshold  -> recovery applied to principal only;
        no current-year P&L income; suspense unchanged;
        booked interest income reversed -> retained earnings reduced by recovery.
  Case B: recovery >= threshold -> excess = recovery + suspense − outstanding
        recognised as current-year income; suspense cleared to nil.

Updates:
  1. BLIL_Five_Year_Recovery_Action_Plan.docx  -> add Section 6.6
  2. BLIL_Five_Year_Recovery_Action_Plan_short.docx -> add suspense subsection
  3. Budget.pptx -> add suspense income-reversal slide
"""
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor as PptxRGB
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

ROOT = "D:/blil"
FULL_DOCX = f"{ROOT}/BLIL_Five_Year_Recovery_Action_Plan.docx"
SHORT_DOCX = f"{ROOT}/BLIL_Five_Year_Recovery_Action_Plan_short.docx"
PPTX = f"{ROOT}/Budget.pptx"

DARK = RGBColor(0x1F, 0x38, 0x64)
GREY = RGBColor(0x59, 0x59, 0x59)

# ---------------------------------------------------------------------------
# Suspense income-reversal results (from build_account_recovery.py, real execution)
# ---------------------------------------------------------------------------
SUSPENSE_TOTAL = 413172256.32      # Tk
OUTSTANDING_TOTAL = 1629174091.07  # Tk
RECOVERY_TOTAL = 5700000.0         # Tk
PANDL_INCOME_TOTAL = 965808.06     # Tk (current-year P&L income, Case B only)
RE_REDUCTION_TOTAL = 4500000.0     # Tk (retained earnings reduction, Case A only)
N_REVERSE = 31                      # accounts Case A
N_RECOGNIZE = 1                     # accounts Case B
N_MATCHED = 32                      # of 32 Top10 accounts have suspense data

# ---------------------------------------------------------------------------
# 1. Full DOCX — add Section 6.6
# ---------------------------------------------------------------------------
def update_full_docx():
    doc = Document(FULL_DOCX)

    # Find Section 7 heading to anchor insertion (after Section 6.5)
    target_idx = None
    for i, p in enumerate(doc.paragraphs):
        if p.text.strip().startswith("7. Section 2 · Regular"):
            target_idx = i
            break
    if target_idx is None:
        raise SystemExit("Could not find Section 7 heading anchor in full DOCX.")

    h1 = doc.add_paragraph()
    h1.text = "6.6 Interest-suspense income reversal (per Portfolio 30.10.2026.xls)"
    for run in h1.runs:
        run.bold = True
        run.font.size = Pt(12)
        run.font.color.rgb = DARK

    intro = (
        "Per Portfolio 30.10.2026.xls (Suspense column, stored as negative Taka; magnitudes shown below), "
        "each account's recovery is tested against the clean principal portion: "
        "threshold = outstanding − suspense.\n"
        "• Case A — recovery < threshold: recovery is applied to principal only. No interest income is recognised "
        "in the current year (current-year P&L income = Tk 0). Suspense is NOT cleared. Any interest income "
        "previously booked is reversed against retained earnings, so retained earnings is reduced by the recovery "
        "applied to principal. This has no impact on current-year income.\n"
        "• Case B — recovery ≥ threshold: excess = recovery + suspense − outstanding is recognised as current-year "
        "income; suspense is cleared to nil. Retained earnings is not reduced."
    )
    p1 = doc.add_paragraph()
    p1.text = intro

    h2 = doc.add_paragraph()
    h2.text = "6.6.1 Suspense income-reversal results — Top-10 accounts (BDT Taka)"
    for run in h2.runs:
        run.bold = True
        run.font.size = Pt(11)
        run.font.color.rgb = DARK

    tbl = doc.add_table(rows=1, cols=4)
    tbl.style = "Table Grid"
    hdr = tbl.rows[0].cells
    for j, h in enumerate(["Measure", "Value", "Basis", "Impact"]):
        hdr[j].text = h
        for pr in hdr[j].paragraphs:
            for rr in pr.runs:
                rr.font.bold = True
                rr.font.size = Pt(9.5)
                rr.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        tcPr = hdr[j]._tc.get_or_add_tcPr()
        shd = tcPr.makeelement("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}shd",
                               {"val": "clear", "fill": "1F3864"})
        tcPr.append(shd)

    rows = [
        ["Accounts with suspense data", f"{N_MATCHED} of 32 Top-10 accounts",
         "Matched on Account (UL ID), fallback Old Account", "Portfolio 30.10.2026.xls Suspense column"],
        ["Total suspense", f"Tk {SUSPENSE_TOTAL:,.0f}", "Sum of suspense magnitudes", "Clean principal base"],
        ["Total outstanding", f"Tk {OUTSTANDING_TOTAL:,.0f}", "loan_Ac Current Balance (fallback CL-Mortgage)", "—"],
        ["Recovery applied (Top-10 Dec-25)", f"Tk {RECOVERY_TOTAL:,.0f}", "Crore x 10,000,000 = Taka", "—"],
        ["Case A — reverse income", f"{N_REVERSE} accounts",
         "recovery < outstanding − suspense", "Current-year P&L income Tk 0; retained earnings reduced Tk "
          f"{RE_REDUCTION_TOTAL:,.0f}; suspense unchanged"],
        ["Case B — recognise income", f"{N_RECOGNIZE} account (Padma Poly Cotton a/c-2079)",
         "recovery ≥ outstanding − suspense", f"Current-year income Tk {PANDL_INCOME_TOTAL:,.2f}; suspense cleared to nil"],
        ["Current-year P&L income (total)", f"Tk {PANDL_INCOME_TOTAL:,.2f}", "Case B excess only", "No impact on Case A accounts"],
        ["Retained earnings reduction (total)", f"Tk {RE_REDUCTION_TOTAL:,.0f}", "Case A booked-interest reversal", "Reduces equity, not P&L"],
    ]
    for label, val, basis, impact in rows:
        cells = tbl.add_row().cells
        for j, v in enumerate([label, val, basis, impact]):
            cells[j].text = str(v)
            for pr in cells[j].paragraphs:
                for rr in pr.runs:
                    rr.font.size = Pt(9)
    for j, w in enumerate([2.1, 1.5, 2.2, 2.7]):
        for row in tbl.rows:
            row.cells[j].width = Inches(w)

    note = (
        "Time-point note: suspense is as at 30-Oct-2026 (Portfolio), recovery as at Dec-2025 (Top-10), and outstanding "
        "from the live loan_Ac ledger. The suspension test is applied per account and feeds the account-wise recovery "
        "prediction in Account_Wise_Recovery_Updated.xlsx (sheet Suspense_Income). FY2027–FY2031 cash-recovery control "
        "totals (600 / 500 / 400 / 400 / 150 = Tk 2,050m) are unchanged; suspense treatment affects income recognition "
        "and retained earnings, not the recovery schedule."
    )
    pnote = doc.add_paragraph()
    pnote.text = note
    for run in pnote.runs:
        run.font.size = Pt(9)
        run.font.color.rgb = GREY
        run.italic = True

    # Move inserted paragraphs before the Section 7 anchor
    anchor = doc.paragraphs[target_idx]
    # The newly added paragraphs are at the end; move them before anchor
    els = []
    # Find the paragraphs we just added: they are the last ones added.
    # Re-find by text to be safe.
    added = [p for p in doc.paragraphs if p.text.strip().startswith(
        ("6.6 Interest-suspense", "Per Portfolio 30.10.2026.xls", "6.6.1 Suspense income-reversal",
         "Time-point note: suspense is as at"))]
    # Move tables too: the last table added is our suspense table.
    last_tbl = doc.tables[-1]
    # Build ordered list of elements to move: h1, p1, h2, tbl, note
    elements = []
    for p in added:
        elements.append(p._p)
    elements.append(last_tbl._tbl)
    for el in elements:
        anchor._p.addprevious(el)

    doc.save(FULL_DOCX)
    print(f"Updated {FULL_DOCX} — added Section 6.6 before Section 7 (paragraph {target_idx})")


# ---------------------------------------------------------------------------
# 2. Short memo DOCX — add suspense subsection under recovery data
# ---------------------------------------------------------------------------
def update_short_docx():
    doc = Document(SHORT_DOCX)

    # Find the "2. Where the company stands" heading; insert suspense subsection after Section 1 content.
    target_idx = None
    for i, p in enumerate(doc.paragraphs):
        if p.text.strip().startswith("2. Where the company stands"):
            target_idx = i
            break
    if target_idx is None:
        raise SystemExit("Could not find Section 2 anchor in short memo.")

    h = doc.add_paragraph()
    h.text = "1.5 Interest-suspense income reversal (Portfolio 30.10.2026.xls)"
    for run in h.runs:
        run.bold = True
        run.font.size = Pt(12)
        run.font.color.rgb = DARK

    body = (
        "Per Portfolio 30.10.2026.xls Suspense column, each Top-10 account's recovery is tested against "
        f"threshold = outstanding − suspense. Of {N_MATCHED} accounts with suspense data (total suspense "
        f"Tk {SUSPENSE_TOTAL/1e6:.2f}m against outstanding Tk {OUTSTANDING_TOTAL/1e6:.2f}m):\n"
        f"• Case A — {N_REVERSE} accounts: recovery below threshold → recovery applied to principal only; "
        f"no current-year P&L income; suspense unchanged; booked interest income reversed → retained earnings "
        f"reduced by Tk {RE_REDUCTION_TOTAL/1e6:.2f}m. No impact on current-year income.\n"
        f"• Case B — {N_RECOGNIZE} account (Padma Poly Cotton a/c-2079): recovery exceeds threshold → "
        f"excess Tk {PANDL_INCOME_TOTAL:,.2f} recognised as current-year income; suspense cleared to nil.\n"
        "FY2027–FY2031 cash-recovery control totals (600 / 500 / 400 / 400 / 150 = Tk 2,050m) are unchanged; "
        "suspense treatment affects income recognition and retained earnings, not the recovery schedule. "
        "Full account-level detail: Account_Wise_Recovery_Updated.xlsx → Suspense_Income."
    )
    p = doc.add_paragraph()
    p.text = body

    anchor = doc.paragraphs[target_idx]
    added = [p for p in doc.paragraphs if p.text.strip().startswith(
        ("1.5 Interest-suspense", "Per Portfolio 30.10.2026.xls"))]
    for pp in added:
        anchor._p.addprevious(pp._p)

    doc.save(SHORT_DOCX)
    print(f"Updated {SHORT_DOCX} — added Section 1.5 before Section 2 (paragraph {target_idx})")


# ---------------------------------------------------------------------------
# 3. Budget.pptx — add suspense income-reversal slide
# ---------------------------------------------------------------------------
def update_pptx():
    prs = Presentation(PPTX)
    blank = prs.slide_layouts[6]
    DARK = PptxRGB(0x1F, 0x38, 0x64)
    WHITE = PptxRGB(0xFF, 0xFF, 0xFF)
    GREY = PptxRGB(0x59, 0x59, 0x59)
    LIGHT = PptxRGB(0xD9, 0xE1, 0xF2)

    def add_textbox(slide, left, top, width, height, text, size=13, bold=False,
                    color=DARK, align=PP_ALIGN.LEFT, italic=False):
        tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
        tf = tb.text_frame
        tf.word_wrap = True
        pp = tf.paragraphs[0]
        pp.alignment = align
        run = pp.add_run()
        run.text = text
        f = run.font
        f.size = Pt(size)
        f.bold = bold
        f.color.rgb = color
        f.italic = italic
        return tb

    def style_table(tbl, header_fill=DARK, header_color=WHITE, body_size=10, header_size=10):
        for j, cell in enumerate(tbl.rows[0].cells):
            cell.fill.solid()
            cell.fill.fore_color.rgb = header_fill
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            for pp in cell.text_frame.paragraphs:
                for rr in pp.runs:
                    rr.font.size = Pt(header_size)
                    rr.font.bold = True
                    rr.font.color.rgb = header_color
        for i in range(1, len(tbl.rows)):
            for cell in tbl.rows[i].cells:
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                for pp in cell.text_frame.paragraphs:
                    for rr in pp.runs:
                        rr.font.size = Pt(body_size)

    def set_cell(cell, text):
        cell.text = str(text)
        cell.margin_left = Inches(0.04)
        cell.margin_right = Inches(0.04)
        cell.margin_top = Inches(0.01)
        cell.margin_bottom = Inches(0.01)

    slide = prs.slides.add_slide(blank)
    add_textbox(slide, 0.55, 0.45, 12.0, 0.5,
                "Interest-suspense income reversal — Portfolio 30.10.2026 (Suspense column)", size=20, bold=True, color=DARK)
    add_textbox(slide, 0.55, 1.02, 12.2, 0.3,
                "SECTION 1 · NPL RECOVERY ACTION PLAN · INTEREST-SUSPENSE INCOME REVERSAL", size=10, bold=True, color=GREY)
    add_textbox(slide, 0.55, 1.38, 12.2, 1.15,
                "Rule per account (BDT Taka): threshold = outstanding − suspense (clean principal portion). "
                "Case A — recovery < threshold: recovery → principal; no current-year P&L income; suspense unchanged; "
                "booked interest income reversed → retained earnings reduced (no current-year income impact). "
                "Case B — recovery ≥ threshold: excess (recovery + suspense − outstanding) recognised as current-year "
                "income; suspense cleared to nil.",
                size=10.5, color=GREY)

    tbl_shape = slide.shapes.add_table(8, 4, Inches(0.55), Inches(2.62), Inches(12.2), Inches(2.9))
    tbl = tbl_shape.table
    tbl.columns[0].width = Inches(2.6)
    tbl.columns[1].width = Inches(2.2)
    tbl.columns[2].width = Inches(3.6)
    tbl.columns[3].width = Inches(3.8)
    hdrs = ["Measure", "Value", "Basis", "Impact"]
    for j, h in enumerate(hdrs):
        set_cell(tbl.cell(0, j), h)
    style_table(tbl)
    data = [
        ["Accounts with suspense data", f"{N_MATCHED} of 32 Top-10",
         "Matched on Account (UL ID), fallback Old Account", "Portfolio 30.10.2026 Suspense column"],
        ["Total suspense", f"Tk {SUSPENSE_TOTAL/1e6:.2f}m", "Sum of suspense magnitudes", "Clean principal base"],
        ["Total outstanding", f"Tk {OUTSTANDING_TOTAL/1e6:.2f}m", "loan_Ac Current Balance (fallback CL-Mortgage)", "—"],
        ["Recovery applied", f"Tk {RECOVERY_TOTAL/1e6:.2f}m", "Top-10 Dec-25 (Crore x 10^7 = Taka)", "—"],
        ["Case A — reverse income", f"{N_REVERSE} accounts",
         "recovery < outstanding − suspense", f"P&L income Tk 0; retained earnings −Tk {RE_REDUCTION_TOTAL/1e6:.2f}m; "
         "suspense unchanged; no current-year income impact"],
        ["Case B — recognise income", f"{N_RECOGNIZE} account (Padma Poly a/c-2079)",
         "recovery ≥ outstanding − suspense", f"Income Tk {PANDL_INCOME_TOTAL:,.2f}; suspense cleared to nil"],
        ["FY2027–31 recovery control", "600 / 500 / 400 / 400 / 150 = Tk 2,050m",
         "blil_drivers.json npl.cash_recovery", "Unchanged by suspense treatment"],
    ]
    for i, row in enumerate(data, start=1):
        for j, v in enumerate(row):
            set_cell(tbl.cell(i, j), v)
    style_table(tbl)

    add_textbox(slide, 0.55, 5.75, 12.2, 0.95,
                f"Result: {N_REVERSE} accounts reverse booked interest income against retained earnings "
                f"(Tk {RE_REDUCTION_TOTAL/1e6:.2f}m total, no current-year P&L impact); {N_RECOGNIZE} account recognises "
                f"Tk {PANDL_INCOME_TOTAL:,.2f} of current-year income and clears suspense. "
                "Suspense treatment affects income recognition and equity, not the recovery schedule.",
                size=10, color=GREY, italic=True)

    prs.save(PPTX)
    print(f"Updated {PPTX} — added suspense income-reversal slide ({len(prs.slides)} slides total)")


if __name__ == "__main__":
    # Full DOCX already has Section 6.6 from prior run; update short memo and PPTX only.
    update_short_docx()
    update_pptx()
