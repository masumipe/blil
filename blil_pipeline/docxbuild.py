# -*- coding: utf-8 -*-
"""Build the Board recovery action plan DOCX from the live model.

Every table and every narrative fragment comes from ``facts``; no forecast
number is hard-coded here.  Style follows the prior Board document: Calibri
11-ish body, dark-blue headings (1F3B5C), navy table headers, A4/Letter
portrait with 0.75in side margins and 1.0in top/bottom.
"""
from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

from . import facts
from . import config

NAVY = RGBColor(0x1F, 0x3B, 0x5C)
DARK = RGBColor(0x26, 0x26, 0x26)
MUTED = RGBColor(0x66, 0x66, 0x66)
GOLD = RGBColor(0xC0, 0x7A, 0x10)
HDR_FILL = "1F3B5C"
ALT_FILL = "EEF3F8"
TOTAL_FILL = "DCE7F1"


# ------------------------------------------------------------------ styles

def _set_cell_shading(cell, color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color)
    tcPr.append(shd)


def _set_cell_margins(table, top=30, bottom=30, left=70, right=70):
    tblPr = table._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for tag, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        el = OxmlElement(f"w:{tag}")
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tblPr.append(mar)


def _repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    el.set(qn("w:val"), "true")
    trPr.append(el)


def _cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:cantSplit")
    el.set(qn("w:val"), "true")
    trPr.append(el)


def _set_repeat_on_row(row):
    _repeat_header(row)


def _style_doc(doc):
    st = doc.styles
    normal = st["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = DARK
    normal.paragraph_format.space_after = Pt(4)
    normal.paragraph_format.line_spacing = 1.12

    for name, size, before, after in (("Heading 1", 15, 14, 6),
                                      ("Heading 2", 12.5, 10, 4),
                                      ("Heading 3", 11, 8, 3)):
        h = st[name]
        h.font.name = "Calibri"
        h.font.size = Pt(size)
        h.font.bold = True
        h.font.color.rgb = NAVY
        h.paragraph_format.space_before = Pt(before)
        h.paragraph_format.space_after = Pt(after)
        h.paragraph_format.keep_with_next = True

    t = st["Title"]
    t.font.name = "Calibri"
    t.font.size = Pt(26)
    t.font.bold = True
    t.font.color.rgb = NAVY
    t.paragraph_format.space_after = Pt(4)

    for lname in ("List Bullet", "List Number"):
        lst = st[lname]
        lst.font.name = "Calibri"
        lst.font.size = Pt(10.5)
        lst.font.color.rgb = DARK
        lst.paragraph_format.space_after = Pt(3)
        lst.paragraph_format.line_spacing = 1.08

    # page setup: US Letter portrait, 0.75" sides, 1.0" top/bottom
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.top_margin = Inches(0.9)
        sec.bottom_margin = Inches(0.85)
        sec.header_distance = Inches(0.4)
        sec.footer_distance = Inches(0.4)


def _add_field(paragraph, instr):
    run = paragraph.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    run._r.append(fld_begin)
    run2 = paragraph.add_run()
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = instr
    run2._r.append(it)
    run3 = paragraph.add_run()
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    run3._r.append(fld_sep)
    run4 = paragraph.add_run("1")
    run5 = paragraph.add_run()
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run5._r.append(fld_end)
    for r in (run, run2, run3, run4, run5):
        r.font.size = Pt(8)
        r.font.color.rgb = MUTED


def _add_header_footer(doc, title):
    sec = doc.sections[0]
    hp = sec.header.paragraphs[0]
    hp.text = ""
    r = hp.add_run(title)
    r.font.size = Pt(8)
    r.font.color.rgb = MUTED
    hp.add_run("\t\t")
    r2 = hp.add_run("Strictly confidential \u2014 for Board deliberation")
    r2.font.size = Pt(8)
    r2.font.color.rgb = MUTED
    # bottom border on header paragraph
    pPr = hp._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "4")
    bottom.set(qn("w:space"), "4")
    bottom.set(qn("w:color"), "BFBFBF")
    pbdr.append(bottom)
    pPr.append(pbdr)

    fp = sec.footer.paragraphs[0]
    fp.text = ""
    fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = fp.add_run("BLIL Five-Year Recovery Action Plan  \u00b7  FY2027\u2013FY2031  \u00b7  Page ")
    r.font.size = Pt(8)
    r.font.color.rgb = MUTED
    _add_field(fp, "PAGE")
    r = fp.add_run(" of ")
    r.font.size = Pt(8)
    r.font.color.rgb = MUTED
    _add_field(fp, "NUMPAGES")


# --------------------------------------------------------------- building

def h1(doc, text, page_break=True):
    p = doc.add_paragraph(text, style="Heading 1")
    if page_break:
        p.paragraph_format.page_break_before = True
    return p


def h2(doc, text):
    return doc.add_paragraph(text, style="Heading 2")


def h3(doc, text):
    return doc.add_paragraph(text, style="Heading 3")


def para(doc, text, italic=False, size=10.5, color=None, bold=False, after=4):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.italic = italic
    r.bold = bold
    r.font.size = Pt(size)
    r.font.name = "Calibri"
    if color is not None:
        r.font.color.rgb = color
    p.paragraph_format.space_after = Pt(after)
    return p


def bullets(doc, items, numbered=False):
    style = "List Number" if numbered else "List Bullet"
    for it in items:
        p = doc.add_paragraph(it, style=style)
        p.paragraph_format.space_after = Pt(3)


def _auto_widths(data, total=7.0, widths=None):
    if widths:
        s = sum(widths)
        return [total * w / s for w in widths]
    ncol = len(data[0])
    if ncol == 2:
        return [4.3, 2.7]
    if ncol == 3:
        return [1.75, 2.9, 2.35]
    if ncol == 4:
        return [0.75, 1.55, 2.55, 2.15]
    if ncol == 5:
        return [0.55, 1.05, 2.65, 1.75, 1.0]
    if ncol == 6:
        return [2.45, 0.91, 0.91, 0.91, 0.91, 0.91]
    if ncol == 7:
        return [0.35, 1.75, 0.85, 0.85, 0.85, 0.85, 0.75]
    return [total / ncol] * ncol


def add_table(doc, table, widths=None, font_size=None, first_col_bold=False,
              total_rows=None, align_right_from=1):
    headers = table["headers"]
    rows = table["rows"]
    data = [headers] + rows
    ncol = len(headers)
    if font_size is None:
        font_size = 9.0 if ncol <= 3 else (8.5 if ncol <= 5 else (8.0 if ncol == 6 else 7.5))
    tbl = doc.add_table(rows=len(data), cols=ncol)
    tbl.style = "Table Grid"
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    _set_cell_margins(tbl)
    col_w = _auto_widths(data, widths=widths)
    for ri, row in enumerate(data):
        tr = tbl.rows[ri]
        _cant_split(tr)
        if ri == 0:
            _repeat_header(tr)
        for ci, val in enumerate(row):
            cell = tr.cells[ci]
            cell.width = Inches(col_w[ci])
            text = "" if val is None else str(val)
            cell.text = ""
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            r = p.add_run(text)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            if ri == 0:
                r.bold = True
                r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                _set_cell_shading(cell, HDR_FILL)
            else:
                r.font.color.rgb = DARK
                if first_col_bold and ci == 0:
                    r.bold = True
                if ri % 2 == 0:
                    _set_cell_shading(cell, ALT_FILL)
                if total_rows and ri in total_rows:
                    _set_cell_shading(cell, TOTAL_FILL)
                    r.bold = True
            if ci >= align_right_from:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            cell.vertical_alignment = 1  # center
    # spacing after table
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(2)
    sp.paragraph_format.space_before = Pt(0)
    for r in sp.runs:
        r.font.size = Pt(2)
    return tbl


def callout(doc, text, fill="F3F6F9", color=NAVY, bold=False):
    p = doc.add_paragraph()
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    pPr.append(shd)
    pbdr = OxmlElement("w:pBdr")
    left = OxmlElement("w:left")
    left.set(qn("w:val"), "single")
    left.set(qn("w:sz"), "18")
    left.set(qn("w:space"), "6")
    left.set(qn("w:color"), "C07A10")
    pbdr.append(left)
    pPr.append(pbdr)
    p.paragraph_format.left_indent = Inches(0.08)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run(text)
    r.font.size = Pt(9.5)
    r.font.color.rgb = color
    r.bold = bold
    r.font.name = "Calibri"
    return p


def kv_block(doc, rows, col_widths=(1.7, 5.3)):
    tbl = doc.add_table(rows=len(rows), cols=2)
    tbl.style = "Table Grid"
    tbl.autofit = False
    _set_cell_margins(tbl, 40, 40, 90, 90)
    for i, (k, v) in enumerate(rows):
        for j, val in enumerate((k, v)):
            cell = tbl.rows[i].cells[j]
            cell.width = Inches(col_widths[j])
            cell.text = ""
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"
            r.font.size = Pt(9.5)
            if j == 0:
                r.bold = True
                r.font.color.rgb = NAVY
                _set_cell_shading(cell, "EEF3F8")
            else:
                r.font.color.rgb = DARK
    return tbl


def build(drivers=None, overrides=None, out_path=None):
    m, a = facts.context(drivers, overrides)
    out_path = Path(out_path) if out_path else config.ROOT / "BLIL_Five_Year_Recovery_Action_Plan.docx"
    doc = Document()
    _style_doc(doc)
    _add_header_footer(doc, m["drivers"]["meta"]["document_title"])

    # ------------------------------------------------------------- cover
    tp = doc.add_paragraph(m["drivers"]["meta"]["document_title"], style="Title")
    para(doc, "FY2027 \u2013 FY2031  \u00b7  Standalone (non-consolidated)  \u00b7  Recovery, Waivers and Lending Growth",
         size=12, color=NAVY, bold=True, after=8)
    kv_block(doc, facts.meta_rows(m))
    para(doc, "", after=2)
    callout(doc, facts.units_note(m))
    para(doc, "Board paper \u2014 analysis, strategy, loopholes, conflicts, code debug log, leverage points and "
              "holistic single-source propagation. Prepared for the Board Recovery & Resolution Committee (BRRC).",
         italic=True, size=9.5, color=MUTED)

    # ------------------------------------------------- 1 Executive summary
    h1(doc, "1. Executive Summary \u2014 the recovery carries the P&L", page_break=True)
    h2(doc, "1.1 Five-year headline")
    add_table(doc, facts.headline_table(m), widths=[1.65, 0.85, 0.85, 3.65])
    h2(doc, "1.2 What the model says")
    bullets(doc, facts.exec_bullets(m))
    callout(doc, facts.exec_recommendation(m), bold=True, color=NAVY)
    h2(doc, "1.3 Scope of improvement and assurance at a glance")
    bullets(doc, [
        f"This revision is regenerated end to end from a single drivers file and articulated model; "
        f"{len(a['checks'])} integrity checks pass and all three outputs (plan, deck, workbook) are rebuilt in one command.",
        "New sections cover the scope of improvement, strategy, loophole register, conflict register, logic/architecture/code "
        "debug log, leverage points, the zero-cost gap restatement bridge and holistic variable propagation.",
        f"The largest disclosed loophole is the unpriced funding gap: pricing Tk {facts.fm0(m['cum_gap'])}m at the plan's "
        f"own funding curve adds Tk {facts.fm(m['_cf']['hidden_interest'], 1)}m of interest and restates cumulative NPAT to "
        f"{facts.fm(m['_cf']['priced_cum_npat'], 1)}m.",
    ])

    # -------------------------------------------------- 2 Base position
    h1(doc, "2. Where the company stands \u2014 base position")
    h2(doc, "2.1 Balance sheet and profit & loss at 30 September 2026 (BDT million)")
    add_table(doc, facts.base_bs_table(m), widths=[4.4, 2.6])
    add_table(doc, facts.base_pl_table(m), widths=[4.9, 2.1])
    para(doc, facts.base_position_text(m))
    para(doc, facts.base_reconciliation_note(m), italic=True, size=9.5, color=MUTED)
    h2(doc, "2.2 PFIMS-3 quarterly status, September 2025 \u2013 June 2026 (BDT million)")
    add_table(doc, facts.pfims_table(), widths=[2.5, 1.12, 1.12, 1.12, 1.14])
    add_table(doc, facts.classified_table(), widths=[2.5, 1.12, 1.12, 1.12, 1.14])
    para(doc, facts.pfims_reading(m))
    para(doc, facts.base_reading_note(m), italic=True, size=9.5, color=MUTED)

    # ------------------------------------------------ 3 Analysis
    h1(doc, "3. Analysis \u2014 root causes, market context and budget-versus-economy read-across")
    h2(doc, "3.1 Root causes and what the plan does about them")
    add_table(doc, facts.root_cause_table(m), widths=[1.35, 2.75, 2.9])
    h2(doc, "3.2 External market data used in the plan")
    mt, bt, rt = facts.market_tables(m)
    add_table(doc, mt, widths=[1.35, 0.8, 0.8, 0.85, 3.2], align_right_from=1)
    add_table(doc, bt, widths=[1.55, 0.8, 0.8, 0.85, 3.0])
    add_table(doc, rt, widths=[1.2, 0.8, 0.8, 0.95, 3.25])
    para(doc, facts.market_sources(m), italic=True, size=8.5, color=MUTED)
    h2(doc, "3.3 Budget versus economy")
    add_table(doc, facts.budget_vs_economy_table(m), widths=[1.25, 1.75, 2.0, 2.0])
    h2(doc, "3.4 What it means for the budget")
    bullets(doc, facts.market_readacross(m))

    # ------------------------------------------------ 4 Scope of improvement
    h1(doc, "4. Scope of improvement \u2014 what changed and why")
    para(doc, "This revision is a controlled rebuild rather than a cosmetic refresh. The table records each weakness in "
              "the prior drafts, the structural improvement implemented, and the computed evidence that it works. "
              "The improvements cover model integrity, economic honesty, document quality and assurance.")
    add_table(doc, facts.scope_improvement_table(m), widths=[0.95, 1.75, 1.95, 2.35], font_size=7.8)
    callout(doc, "Boundary of the scope: standalone (non-consolidated) BLIL only; subsidiary BLI Capital is excluded from "
                 "write-offs and shown as memo. Historical PFIMS data is retained un-rescaled and never mixed with the "
                 "30-Sep-2026 budget base inside one table.")

    # ------------------------------------------------ 5 Strategy
    h1(doc, "5. Strategy to achieve the goals")
    h2(doc, "5.1 Six strategic pillars")
    add_table(doc, facts.strategy_pillars(m), widths=[1.1, 1.55, 2.15, 1.05, 1.15], font_size=8.0)
    h2(doc, "5.2 Theory of change and execution sequence")
    bullets(doc, facts.strategy_theory(m))
    h2(doc, "5.3 Five-year KPI targets (computed from the model drivers)")
    add_table(doc, facts.kpi_table(m), widths=[2.15, 0.75, 0.75, 0.75, 0.75, 0.75, 1.1], font_size=7.8)

    # ------------------------------------------------ 6 Section 1 NPL
    h1(doc, "6. Section 1 \u00b7 NPL Recovery Action Plan")
    h2(doc, "6.1 Recovery budget: cash recovery, waivers, write-offs and provision release (BDT million)")
    add_table(doc, facts.recovery_table(m), widths=[2.55, 0.89, 0.89, 0.89, 0.89, 0.89])
    bullets(doc, facts.recovery_bullets(m))
    h2(doc, "6.2 Collection budget (BDT million)")
    add_table(doc, facts.collection_table(m), widths=[2.55, 0.89, 0.89, 0.89, 0.89, 0.89])
    para(doc, facts.collection_note(m))
    h2(doc, "6.3 Recovery protocol \u2014 standard to Bad/Loss ladder (days overdue)")
    add_table(doc, facts.recovery_protocol_table(), widths=[0.95, 2.35, 1.15, 1.35, 1.2], font_size=7.8)
    h3(doc, "Monitoring and governance layer (Bangladesh Bank DFIM Circular 04/2021 aligned)")
    bullets(doc, facts.governance_layer_bullets(m))
    h2(doc, "6.4 Named-borrower pipeline \u2014 nine named groups plus unallocated residual")
    add_table(doc, facts.pipeline_table(m), widths=[1.25, 0.85, 0.7, 0.75, 3.45], font_size=7.8)
    para(doc, facts.pipeline_note(m))
    para(doc, facts.other_pipeline_note(m), italic=True, size=9, color=MUTED)

    # ------------------------------------------------ 7 Section 2 Regular recovery
    h1(doc, "7. Section 2 \u00b7 Regular (performing-account) recovery action plan")
    add_table(doc, facts.regular_table(m), widths=[2.55, 0.89, 0.89, 0.89, 0.89, 0.89])
    bullets(doc, facts.regular_bullets(m))

    # ------------------------------------------------ 8 Section 3 Case status
    h1(doc, "8. Section 3 \u00b7 Case status and legal action plan (November 2026 register)")
    add_table(doc, facts.case_table(m), widths=[1.3, 0.85, 2.65, 2.2], font_size=7.8)
    para(doc, facts.case_note(m))

    # ------------------------------------------------ 9 Section 4 Deposits
    h1(doc, "9. Section 4 \u00b7 Deposit budget")
    h2(doc, "9.1 Corporate deposits (4a) \u2014 60% of public deposit collection")
    add_table(doc, facts.corp_dep_table(m), widths=[2.55, 0.89, 0.89, 0.89, 0.89, 0.89])
    bullets(doc, facts.corporate_bullets(m))
    h2(doc, "9.2 Individual deposits (4b) \u2014 40% of public deposit collection")
    add_table(doc, facts.indiv_dep_table(m), widths=[2.55, 0.89, 0.89, 0.89, 0.89, 0.89])
    bullets(doc, facts.individual_bullets(m))
    h2(doc, "9.3 Bank deposit / liability repayment (4c)")
    add_table(doc, facts.bank_dep_table(m), widths=[2.55, 0.89, 0.89, 0.89, 0.89, 0.89])
    bullets(doc, facts.bank_dep_bullets(m))

    # ------------------------------------------------ 10 Section 5 Bank loan
    h1(doc, "10. Section 5 \u00b7 Bank loan budget")
    add_table(doc, facts.bank_loan_table(m), widths=[2.55, 0.89, 0.89, 0.89, 0.89, 0.89])
    bullets(doc, facts.bank_loan_bullets(m))

    # ------------------------------------------------ 11 Section 6 Disbursement
    h1(doc, f"11. Section 6 \u00b7 Loan disbursement budget \u2014 Tk {facts.fm0(m['cum_disb'])}m staged programme")
    para(doc, "Fresh disbursement is allocated across four segments from one mix driver and is stage-gated on funding "
              "availability. Each segment schedule below is computed from that mix; the narrative uses the same arrays.")
    add_table(doc, facts.disb_summary_table(m), widths=[2.2, 0.96, 0.96, 0.96, 0.96, 0.96])
    seg_titles = {
        "Corporate": "11.1 Corporate lending (6a) \u2014 15% of fresh disbursement",
        "SME": "11.2 SME lending (6b) \u2014 25% of fresh disbursement",
        "Retail": "11.3 Retail lending (6c) \u2014 30% of fresh disbursement",
        "Refinance": "11.4 Refinance scheme (6d) \u2014 30% of fresh disbursement",
    }
    for seg in m["segments"]:
        h2(doc, seg_titles.get(seg, f"11.x {seg} lending"))
        add_table(doc, facts.disb_segment_table(m, seg), widths=[2.55, 0.89, 0.89, 0.89, 0.89, 0.89])
        bullets(doc, facts.disb_segment_bullets(m, seg))

    # ------------------------------------------------ 12 Section 7 ALM
    h1(doc, "12. Section 7 \u00b7 Asset liability management and funding")
    h2(doc, "12.1 Cash inflow budget (BDT million)")
    add_table(doc, facts.cashflow_inflow_table(m), widths=[2.55, 0.89, 0.89, 0.89, 0.89, 0.89])
    h2(doc, "12.2 Cash outflow budget (BDT million)")
    add_table(doc, facts.cashflow_outflow_table(m), widths=[2.55, 0.89, 0.89, 0.89, 0.89, 0.89])
    h2(doc, "12.3 Net cash position and the funding gap (BDT million)")
    add_table(doc, facts.cashflow_net_table(m), widths=[2.55, 0.89, 0.89, 0.89, 0.89, 0.89])
    h2(doc, "12.4 Condensed cash flow bridge (BDT million)")
    add_table(doc, facts.cashflow_condensed_table(m), widths=[2.55, 0.89, 0.89, 0.89, 0.89, 0.89], font_size=7.8)
    bullets(doc, facts.cashflow_bullets(m))

    # ------------------------------------------------ 13 Section 8 P&L
    h1(doc, "13. Section 8 \u00b7 Profit & loss analysis")
    h2(doc, "13.1 Income budget (BDT million)")
    add_table(doc, facts.pl_income_table(m), widths=[2.55, 0.89, 0.89, 0.89, 0.89, 0.89], font_size=7.8)
    h2(doc, "13.2 Expense budget (BDT million)")
    add_table(doc, facts.pl_expense_table(m), widths=[2.55, 0.89, 0.89, 0.89, 0.89, 0.89], font_size=7.8)
    h2(doc, "13.3 Earnings: provision release carries reported profit (BDT million)")
    add_table(doc, facts.pl_earnings_table(m), widths=[1.95, 0.72, 0.72, 0.72, 0.72, 0.72, 0.85], font_size=7.5)
    h2(doc, "13.4 Projected income statement (BDT million)")
    add_table(doc, facts.pl_statement_table(m), widths=[2.55, 0.89, 0.89, 0.89, 0.89, 0.89])
    bullets(doc, facts.pl_bullets(m))

    # ------------------------------------------------ 14 Section 9 BS
    h1(doc, "14. Section 9 \u00b7 Balance sheet analysis")
    add_table(doc, facts.bs_projected_table(m), widths=[2.55, 0.89, 0.89, 0.89, 0.89, 0.89], font_size=7.8)
    bullets(doc, facts.bs_bullets(m))

    # ------------------------------------------------ 15 Restatement bridge
    h1(doc, "15. Restatement bridge \u2014 zero-cost gap convention versus priced funding gap")
    para(doc, "The approved convention carries the funding gap as a zero-interest financing liability. That keeps continuity "
              "with the approved plan numbers but understates interest cost. The priced variant solves interest on the new "
              "funding balance iteratively at the plan's own funding curve and shows the full effect.")
    add_table(doc, facts.restatement_table(m), widths=[1.95, 1.65, 1.65, 1.0])
    bullets(doc, facts.restatement_bullets(m))
    h2(doc, "15.1 Priced-variant yearly funding gap and NPAT (BDT million)")
    cf = m["_cf"]
    def _cum(values):
        out, s = [], 0.0
        for v in values:
            s += v
            out.append(s)
        return out
    rows = [
        ["Approved-convention cumulative NPAT"] + [facts.fm(x, 1) for x in _cum(m["npat"])],
        ["Priced-variant cumulative NPAT"] + [facts.fm(x, 1) for x in _cum(cf["priced_npat"])],
        ["Approved-convention funding gap"] + [facts.fm(x, 1) if x > 0.05 else "\u2013" for x in m["funding_gap"]],
        ["Priced-variant funding gap"] + [facts.fm(x, 1) if x > 0.05 else "\u2013" for x in cf["priced_gap_by_year"]],
    ]
    add_table(doc, {"headers": ["BDT million"] + [str(y) for y in m["years"]], "rows": rows},
              widths=[2.55, 0.89, 0.89, 0.89, 0.89, 0.89])

    # ------------------------------------------------ 16 Risks
    h1(doc, "16. Risks and sensitivities \u2014 what could break the plan")
    add_table(doc, facts.risk_table(m), widths=[1.25, 3.05, 2.7], font_size=8.0)
    h2(doc, "16.1 Scenarios (full model re-run under each case)")
    add_table(doc, facts.scenario_table(m), widths=[0.75, 2.1, 0.72, 0.78, 0.78, 0.72, 0.65], font_size=7.5)
    bullets(doc, facts.scenario_bullets(m))

    # ------------------------------------------------ 17 Loopholes
    h1(doc, "17. Loophole identification register")
    para(doc, "A loophole is a place where the plan's arithmetic or assumptions create an appearance of strength that "
              "would not survive Board, auditor or regulator challenge. Each loophole is quantified from the live model "
              "and paired with a closure control.")
    add_table(doc, facts.loophole_table(m), widths=[0.4, 0.95, 1.8, 2.0, 1.85], font_size=7.5)
    callout(doc, "Board focus: the two loopholes that change the decision are the unpriced funding gap (L02) and the "
                 "dependence of reported profit on non-cash provision release (L01). Both are tested in the restatement "
                 "bridge and in the integrity checks.")

    # ------------------------------------------------ 18 Conflicts
    h1(doc, "18. Conflict identification register")
    h2(doc, "18.1 Prior-draft conflicts resolved in this revision")
    add_table(doc, facts.conflict_table(m), widths=[0.4, 0.95, 2.55, 3.1], font_size=7.5)
    h2(doc, "18.2 Open conflicts requiring a Board decision")
    add_table(doc, facts.open_conflict_table(m), widths=[0.45, 1.25, 3.0, 2.3], font_size=7.8)

    # ------------------------------------------------ 19 Debug log
    h1(doc, "19. Logic, architecture and code debugging log")
    h2(doc, "19.1 Defects found in the legacy model and builders")
    add_table(doc, facts.debug_table(m), widths=[0.3, 1.05, 2.55, 3.1], font_size=7.8)
    h2(doc, "19.2 Architecture and change control")
    for t in facts.architecture_text(m):
        para(doc, t)
    h2(doc, "19.3 Automated integrity checks")
    add_table(doc, facts.integrity_table(m), widths=[0.35, 1.4, 0.45, 4.8], font_size=7.5)

    # ------------------------------------------------ 20 Leverage
    h1(doc, "20. Leverage points \u2014 what moves the five-year outcome most")
    para(doc, "Each row is a one-at-a-time shock to the live drivers, re-run through the full articulated model. "
              "Deltas are against the approved-plan baseline; ranking is by absolute effect on cumulative NPAT. "
              "Leverage is shown for NPAT, FY2031 equity, funding gap and minimum provision cover.")
    add_table(doc, facts.leverage_table(m), widths=[0.35, 1.85, 0.8, 0.95, 0.95, 0.95, 0.85], font_size=7.5)
    bullets(doc, facts.leverage_bullets(m))
    callout(doc, "Implication for the Board: cost of funds and disbursement scale dominate. Funding cost is the largest "
                 "controllable profit lever; disbursement scale is the largest funding-gap lever and the pre-agreed fallback "
                 "if the funding gate is missed.")

    # ------------------------------------------------ 21 Propagation
    h1(doc, "21. Holistic variable propagation \u2014 single source of truth")
    para(doc, "Every change starts in one place: blil_drivers.json. The model, analytics, facts layer, plan, deck and "
              "workbook are regenerated in one command. The table maps each driver path to the calculations it feeds "
              "and to every output that updates when the driver changes.")
    add_table(doc, facts.propagation_table(m), widths=[1.5, 2.35, 3.15], font_size=7.8)
    h2(doc, "21.1 Required model tokens verified across plan, deck and workbook")
    para(doc, "The verifier requires these computed tokens to appear in both the DOCX and the PPTX and matches the "
              "workbook key cells to the same model values: " + ", ".join(facts.verification_tokens(m)) + ".")
    h2(doc, "21.2 How to change a driver")
    bullets(doc, [
        "Edit blil_drivers.json directly, or run: py -X utf8 pipeline.py regenerate --set disbursement.total=800,1500,1700,2000,2300",
        "Run: py -X utf8 pipeline.py regenerate \u2014 rebuilds DOCX, PPTX and both workbooks and runs the cross-file verifier.",
        "Run: py -X utf8 pipeline.py verify \u2014 re-checks deck defects, integrity checks, cross-file tokens, workbook key cells and stale-token guards.",
        "The BRRC minutes record the driver change; the regenerated pack is the only version tabled.",
    ])

    # ------------------------------------------------ 22 Assumptions
    h1(doc, "22. Budget assumptions \u2014 basis of preparation")
    add_table(doc, facts.assumptions_table(m), widths=[1.3, 2.75, 2.95], font_size=7.8)

    # ------------------------------------------------ 23 Scorecard
    h1(doc, "23. Five-year scorecard and trends")
    add_table(doc, facts.scorecard_table(m), widths=[1.9, 0.77, 0.77, 0.77, 0.77, 0.77, 0.85], font_size=7.8)
    bullets(doc, facts.scorecard_bullets(m))

    # ------------------------------------------------ 24 Governance
    h1(doc, "24. Governance, dashboard and next 30 days")
    h2(doc, "24.1 Board Recovery & Resolution Committee (BRRC)")
    bullets(doc, [
        "Constitute a Board Recovery & Resolution Committee with written terms of reference, monthly meetings chaired by "
        "a director, and authority over settlements, asset sales and exception approvals.",
        "The BRRC receives the monthly dashboard: recovery pipeline versus plan, case milestones, deposit collection "
        "versus encashment, disbursement versus funding gate, and the 13-week rolling cash forecast.",
        "Quarterly progress reports go to the Board and to Bangladesh Bank against the scorecard, with variance explanations.",
        "The BRRC owns blil_drivers.json and approves every driver change before regeneration of the Board pack.",
    ])
    h2(doc, "24.2 Immediate actions")
    add_table(doc, facts.governance_actions(m), widths=[0.3, 3.55, 1.55, 1.6], font_size=8.0)
    h2(doc, "24.3 Decision gates")
    add_table(doc, facts.gates_table(m), widths=[0.45, 1.15, 2.75, 2.65], font_size=7.8)
    h2(doc, "24.4 Next 30 days")
    bullets(doc, facts.next_30_days(m))

    # ------------------------------------------------ 25 Resolutions
    h1(doc, "25. Resolutions requested from the Board")
    para(doc, "The Board is requested to resolve:")
    bullets(doc, facts.resolutions(m), numbered=True)

    # ------------------------------------------------ Appendices
    h1(doc, "Appendix A. PFIMS-2 cash inflow / outflow, 1 April \u2013 30 June 2026 (BDT million)")
    add_table(doc, facts.pfims2_table(), widths=[5.6, 1.4], font_size=8.5)
    para(doc, "The Tk 84.3m gap between cash movement and closing balances is to be reconciled by the CFO / Internal "
              "Audit in the first 30 days (immediate action 2).", italic=True, size=9.5, color=MUTED)
    h1(doc, "Appendix B. Sources and conventions")
    bullets(doc, facts.appendix_b_text(m))

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    return {"path": str(out_path), "paras": len(doc.paragraphs), "tables": len(doc.tables)}


if __name__ == "__main__":
    print(build())
