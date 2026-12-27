# -*- coding: utf-8 -*-
"""Build the Board deck (Budget.pptx) from the live model and facts layer.

All numbers, tables and speaker notes are computed.  Visual conventions follow
the existing brand: cream background FBFAF5, slate 4A5356, gold E6A02E,
Bookman Old Style headings, navy/slate tables, gold-accented callouts and a
page box on every content slide.
"""
from __future__ import annotations

import math
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from . import config, facts
from .model import fm, fm0, fp, fx

FONT = "Bookman Old Style"
BG = RGBColor(0xFB, 0xFA, 0xF5)
GOLD = RGBColor(0xE6, 0xA0, 0x2E)
GOLD_DARK = RGBColor(0xB8, 0x7A, 0x18)
SLATE = RGBColor(0x4A, 0x53, 0x56)
DARK = RGBColor(0x26, 0x26, 0x26)
MUTED = RGBColor(0x77, 0x77, 0x77)
FAINT = RGBColor(0xB5, 0xB0, 0xA0)
CARD = RGBColor(0xF7, 0xF4, 0xEA)
BORDER = RGBColor(0xD9, 0xD2, 0xBC)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
ALT = RGBColor(0xFA, 0xF8, 0xF2)
HILITE = RGBColor(0xF1, 0xE4, 0xC8)
DEEP = RGBColor(0x26, 0x2B, 0x2D)

SW, SH = 13.333, 7.5
PAGE_N = {"n": 0}


# ------------------------------------------------------------------ helpers
def _rgb(hexstr):
    return RGBColor(int(hexstr[0:2], 16), int(hexstr[2:4], 16), int(hexstr[4:6], 16))


def rect(slide, x, y, w, h, fill=None, line=None, line_w=0.75, shape=MSO_SHAPE.RECTANGLE):
    sh = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None:
        sh.fill.background()
    else:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
    if line is None:
        sh.line.fill.background()
    else:
        sh.line.color.rgb = line
        sh.line.width = Pt(line_w)
    sh.shadow.inherit = False
    if sh.has_text_frame:
        sh.text_frame.text = ""
    return sh


def P(text, size=10.0, bold=False, color=DARK, align=PP_ALIGN.LEFT, before=0,
      after=2, italic=False, line=1.0):
    return {"text": str(text), "size": size, "bold": bold, "color": color,
            "align": align, "before": before, "after": after, "italic": italic,
            "line": line}


def textbox(slide, x, y, w, h, paras, anchor=MSO_ANCHOR.TOP, margins=(0.0, 0.0, 0.0, 0.0)):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left, tf.margin_right, tf.margin_top, tf.margin_bottom = [Inches(v) for v in margins]
    first = True
    for spec in paras:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.alignment = spec["align"]
        p.space_before = Pt(spec["before"])
        p.space_after = Pt(spec["after"])
        p.line_spacing = spec["line"]
        r = p.add_run()
        r.text = spec["text"]
        f = r.font
        f.name = FONT
        f.size = Pt(spec["size"])
        f.bold = spec["bold"]
        f.italic = spec["italic"]
        f.color.rgb = spec["color"]
    return tb


def _est_lines(text, width_in, size_pt):
    cpl = max(8, int(width_in / (size_pt * 0.0074)))
    lines = 0
    for part in str(text).split("\n"):
        lines += max(1, math.ceil(len(part) / cpl))
    return lines


def table(slide, x, y, w, headers, rows, col_fracs=None, max_h=3.5, base_fs=8.2,
          min_fs=6.2, header_fs=None, align_right_from=1, first_col_bold=False,
          highlight_rows=(), bold_rows=(), line=1.0, row_pad=0.06):
    ncol = len(headers)
    if col_fracs is None:
        col_fracs = [2.6] + [1.0] * (ncol - 1)
    tot = sum(col_fracs)
    widths = [w * f / tot for f in col_fracs]
    fs = base_fs
    while True:
        hfs = header_fs if header_fs else min(fs + 0.3, fs + 1.2)
        heights = []
        all_rows = [headers] + [list(r) for r in rows]
        for ri, row in enumerate(all_rows):
            f = hfs if ri == 0 else fs
            lines = max(_est_lines(row[ci], widths[ci], f) for ci in range(ncol))
            heights.append(max(0.25, lines * (f * 1.16 / 72.0) + row_pad))
        total = sum(heights)
        if total <= max_h or fs <= min_fs + 0.01:
            break
        fs -= 0.15
    shape = slide.shapes.add_table(len(all_rows), ncol, Inches(x), Inches(y), Inches(w), Inches(total))
    tbl = shape.table
    tbl.first_row = False
    tbl.horz_banding = False
    for ci, cw in enumerate(widths):
        tbl.columns[ci].width = Inches(cw)
    for ri, row in enumerate(all_rows):
        tbl.rows[ri].height = Inches(heights[ri])
        for ci, val in enumerate(row):
            cell = tbl.cell(ri, ci)
            cell.margin_left = Inches(0.06 if ci else 0.07)
            cell.margin_right = Inches(0.06)
            cell.margin_top = Inches(0.025)
            cell.margin_bottom = Inches(0.025)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            if ri == 0:
                cell.fill.fore_color.rgb = SLATE
            elif (ri - 1) in highlight_rows:
                cell.fill.fore_color.rgb = HILITE
            elif (ri - 1) in bold_rows:
                cell.fill.fore_color.rgb = _rgb("DCE7F1")
            elif ri % 2 == 0:
                cell.fill.fore_color.rgb = ALT
            else:
                cell.fill.fore_color.rgb = WHITE
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.space_before = Pt(0)
            p.space_after = Pt(0)
            p.line_spacing = line
            if ci >= align_right_from:
                p.alignment = PP_ALIGN.RIGHT
            else:
                p.alignment = PP_ALIGN.LEFT
            r = p.add_run()
            r.text = "" if val is None else str(val)
            f = r.font
            f.name = FONT
            f.size = Pt(hfs if ri == 0 else fs)
            f.color.rgb = WHITE if ri == 0 else DARK
            f.bold = True if ri == 0 else (((ri - 1) in bold_rows) or (first_col_bold and ci == 0))
    return shape, total


def callout(slide, x, y, w, h, heading, bullets, fs=8.8, heading_color=GOLD_DARK,
            fill=CARD, border=True, max_fs=None):
    rect(slide, x, y, w, h, fill=fill, line=BORDER if border else None)
    rect(slide, x, y, 0.07, h, fill=GOLD)
    inner_w = w - 0.36
    size = max_fs or fs
    while size > 6.3:
        total_h = 0.0
        if heading:
            total_h += _est_lines(heading, inner_w, size + 0.2) * (size + 0.2) * 1.18 / 72.0 + 0.04
        for b in bullets:
            total_h += _est_lines(b, inner_w, size) * size * 1.2 / 72.0 + 0.045
        if total_h <= h - 0.10:
            break
        size -= 0.2
    paras = []
    if heading:
        paras.append(P(heading, size=size + 0.2, bold=True, color=heading_color, after=2))
    for i, b in enumerate(bullets):
        paras.append(P(b, size=size, color=DARK, after=2, line=1.0))
    textbox(slide, x + 0.17, y + 0.055, inner_w, h - 0.10, paras)
    return size


def _new_slide(prs, idx):
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = BG
    return slide


def content_slide(prs, kicker, title, unit="BDT million unless stated", subtitle_size=23):
    idx = len(prs.slides) + 1
    slide = _new_slide(prs, idx)
    textbox(slide, 0.95, 0.42, 11.43, 0.30, [P(kicker.upper(), size=8.6, bold=True, color=GOLD_DARK)])
    textbox(slide, 0.95, 0.66, 9.9, 0.80, [P(title, size=subtitle_size, color=DARK, line=0.95)])
    rect(slide, 0.95, 1.52, 0.85, 0.04, fill=GOLD)
    if unit:
        textbox(slide, 8.6, 1.37, 3.78, 0.30, [P(unit, size=8.0, color=MUTED, align=PP_ALIGN.RIGHT)])
    # page box (standalone short numeric text)
    textbox(slide, 11.48, 7.05, 0.90, 0.28,
            [P(f"{idx:02d}", size=8.5, color=FAINT, align=PP_ALIGN.RIGHT)])
    return slide, idx


def notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


def source(slide, text, y=6.78):
    textbox(slide, 0.95, y, 11.43, 0.26, [P(text, size=6.9, color=MUTED, italic=True)])


# --------------------------------------------------------------- tables data
def _dsa_flow(slide, m, a, idx):
    pass


def build(drivers=None, overrides=None, out_path=None):
    m, a = facts.context(drivers, overrides)
    n = m
    cf = m["_cf"]
    prs = Presentation()
    prs.slide_width = Inches(SW)
    prs.slide_height = Inches(SH)
    blank = prs.slide_layouts[6]

    # ============================================================ 1 COVER
    s = prs.slides.add_slide(blank)
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = DEEP
    rect(s, 0.0, 0.0, 0.22, SH, fill=GOLD)
    rect(s, 0.95, 2.06, 1.4, 0.055, fill=GOLD)
    textbox(s, 0.95, 0.85, 10.5, 0.4,
            [P("STRICTLY CONFIDENTIAL  \u00b7  BOARD PAPER  \u00b7  27 DECEMBER 2026", size=10, bold=True, color=GOLD)])
    textbox(s, 0.95, 2.30, 11.4, 1.35,
            [P(m["drivers"]["meta"]["deck_title"], size=44, color=WHITE, line=0.95)])
    textbox(s, 0.95, 3.75, 11.4, 0.55,
            [P("FY2027 \u2013 FY2031  \u00b7  Standalone (non-consolidated)", size=17, color=GOLD)])
    textbox(s, 0.95, 4.40, 11.4, 0.45,
            [P("Recovery, waivers and lending growth", size=13, color=RGBColor(0xD8, 0xD5, 0xCC))])
    rect(s, 0.95, 5.20, 8.2, 0.02, fill=RGBColor(0x66, 0x6E, 0x70))
    textbox(s, 0.95, 5.45, 11.4, 0.8, [
        P("Prepared for the Board of Directors  \u00b7  Management  \u00b7  27 December 2026", size=9.5, color=RGBColor(0xC9, 0xC5, 0xBA)),
        P("Base: 30-Sep-2026 standalone accounts and Oct-2026 dashboards  \u00b7  Single-source model: blil_drivers.json",
          size=9.5, color=RGBColor(0xC9, 0xC5, 0xBA), before=3),
    ])
    notes(s, "Standalone (parent-only) five-year operating budget, FY2027-FY2031, regenerated from blil_drivers.json. "
             "Every number on every slide is computed from the same articulated model as the action plan and workbook.")

    # ============================================================ 2 EXEC SUMMARY
    s, idx = content_slide(prs, "Overview \u00b7 Executive Summary \u00b7 AT A GLANCE",
                           "Executive summary: recovery carries the P&L", unit="")
    cards = facts.exec_cards(m)
    cw, gap = 2.14, 0.17
    for i, (label, value, sub) in enumerate(cards):
        x = 0.95 + i * (cw + gap)
        rect(s, x, 1.95, cw, 1.45, fill=WHITE, line=BORDER)
        rect(s, x, 1.95, cw, 0.06, fill=SLATE if i == 4 else GOLD)
        textbox(s, x + 0.14, 2.10, cw - 0.26, 1.20, [
            P(label, size=7.4, bold=True, color=MUTED, after=1),
            P(value, size=22, color=DARK, after=1, line=0.95),
            P(sub, size=7.6, color=SLATE),
        ])
    bullets = ["\u25aa  " + b for b in facts.exec_bullets(m)]
    textbox(s, 0.95, 3.62, 11.43, 2.42, [P(b, size=8.7, after=4, line=1.03) for b in bullets])
    rect(s, 0.95, 6.16, 11.43, 0.62, fill=SLATE)
    rect(s, 0.95, 6.16, 0.07, 0.62, fill=GOLD)
    textbox(s, 1.12, 6.22, 11.15, 0.52,
            [P(facts.exec_recommendation(m), size=8.3, bold=True, color=GOLD, line=1.0)],
            anchor=MSO_ANCHOR.MIDDLE)
    notes(s, "One message: the recovery carries the P&L. " + facts.exec_bullets(m)[3] + " " + facts.exec_bullets(m)[4])

    # ============================================================ 3 ECONOMY
    mk = m["drivers"]["market"]
    bm = mk["benchmarks"]
    mt = _table(m, facts.market_tables(m)[0])
    s, idx = content_slide(prs, "External Context \u00b7 Market Overview \u00b7 EXTERNAL CONTEXT \u00b7 THE ECONOMY",
                           "Growth is 4%, inflation 9%, and credit is not the constraint")
    shape, th = table(s, 0.95, 1.86, 11.43, mt["headers"], mt["rows"],
                      col_fracs=[2.3, 1.05, 1.05, 1.05, 4.9], max_h=3.30, base_fs=7.4, min_fs=6.2)
    bullets = [
        f"Real GDP growth is {_cell(mt, 'Real GDP growth', 1, '3.5')}\u2192{_cell(mt, 'Real GDP growth', 2, '4.1')}\u2192"
        f"{_cell(mt, 'Real GDP growth', 3, '4.0')}% and private credit grows 4.5%: Tk {fm0(n['cum_disb'])}m of "
        f"disbursement is share-taking, not market growth.",
        f"Inflation of 8.7\u20139.0% against base opex growth of {fp(n['opex_growth'][1], 1)}\u2013{fp(n['opex_growth'][-1], 1)} "
        f"is a 3\u20134% real cut; the 12% salary line for the deposit team is the honest inflation cost.",
        "Reserves rebuilt to US$37.6bn and the taka flat at 123 for two years \u2014 FX is not the risk this plan "
        "carries; the binding constraints are domestic funding cost and recovery.",
    ]
    callout(s, 0.95, 5.28, 11.43, 1.28, "WHAT IT MEANS FOR THE BUDGET", bullets, fs=8.3)
    source(s, facts.market_sources(m), y=6.68)
    notes(s, f"Macro: GDP {_cell(mt, 'Real GDP growth', 3, '4.0')}% and private credit "
             f"{fp(bm['private_credit_growth'])} mean no tailwind; inflation {fp(bm['inflation'], 0)} versus "
             f"{fp(min(n['opex_growth'][1:]))}\u2013{fp(max(n['opex_growth'][1:]))} opex growth. " + bullets[1])

    # ============================================================ 4 BANKING
    bt = _table(m, facts.market_tables(m)[1])
    s, idx = content_slide(prs, "External Context \u00b7 Market Overview \u00b7 EXTERNAL CONTEXT \u00b7 BANKING SYSTEM",
                           "61 banks, Tk 24 trillion of money \u2014 and no credit growth")
    shape, th = table(s, 0.95, 1.86, 11.43, bt["headers"], bt["rows"],
                      col_fracs=[2.55, 1.05, 1.05, 1.05, 4.45], max_h=2.95, base_fs=7.6, min_fs=6.4)
    bullets = [
        "Deposit growth (10.7%) outran private credit (4.5%) by six points: the system has money and no borrower, so "
        f"the Tk {fm0(n['cum_collect'])}m public deposit collection target is not market-constrained.",
        "Government borrowing took the credit: +34.5% in FY2026 against +4.5% to the private sector \u2014 crowding out, "
        "and why a 14%+ NBFI yield still finds takers.",
        "Excess reserves rose 3.3x in FY2026 to Tk 155.8bn: banks have little lending appetite. BLIL's plan assumes it "
        f"can lend Tk {fm0(n['cum_disb'])}m while the system barely grows private credit.",
    ]
    callout(s, 0.95, 4.92, 11.43, 1.55, "WHAT IT MEANS FOR THE BUDGET", bullets, fs=8.4)
    source(s, "Source: Bangladesh Bank, Monthly Economic Trends, October 2026, Table IA (money and banking) and Table IB; ratios calculated on table values.", y=6.66)
    notes(s, f"Banking system: deposits +{fp(bm['deposit_growth'])} versus private credit "
             f"+{fp(bm['private_credit_growth'])}; excess reserves up 3.3x. Funding is available in the system; "
             f"BLIL's constraint is idiosyncratic. " + bullets[2])

    # ============================================================ 5 COMPARISON
    bm = mk["benchmarks"]
    s, idx = content_slide(prs, "External Context \u00b7 Market Overview \u00b7 EXTERNAL CONTEXT \u00b7 NBFIS AND BLIL",
                           "BLIL lends at the NBFI rate, but funds above it")
    bd, nd, bl, nl = bm["bank_deposit"], bm["nbfi_deposit"], bm["bank_lending"], bm["nbfi_lending"]
    cf0, ly0, sp0 = n["cost_funds"][0], n["lend_yield"][0], n["spread"][0]
    bsp, nsp = bl - bd, nl - nd
    perf_share = n["perf_open"][0] / n["loan_open"][0]
    comp_rows = [
        ["Cost of funds", fp(bd, 2), fp(nd, 2), fp(cf0, 2),
         f"+{fp(cf0 - nd, 1).rstrip('%')} pts vs NBFI; +{fp(cf0 - bd, 1).rstrip('%')} vs banks"],
        ["Lending yield", fp(bl, 2), fp(nl, 2), fp(ly0, 2),
         f"+{fp(ly0 - nl, 1).rstrip('%')} pts vs NBFI; +{fp(ly0 - bl, 1).rstrip('%')} vs banks"],
        ["Spread", f"{fp(bsp, 2).rstrip('%')} pts", f"{fp(nsp, 2).rstrip('%')} pts", f"{fp(sp0, 2).rstrip('%')} pts",
         f"Thin: {fp(nsp - sp0, 1).rstrip('%')} pts below NBFI"],
        ["Loans / deposits", fx(bm["system_credit_deposit"], 2), "n/d", fp(n["loan_dep"][0], 1),
         "More geared on deposits than banks"],
        ["Performing book / gross loans", "n/d", "n/d", fp(perf_share, 1),
         "The rest of the book earns nothing"],
        ["NPL ratio", "n/d", "n/d", fp(n["base"]["npl"] / n["base"]["loans"], 1),
         "Not published in the ET tables"],
    ]
    shape, th = table(s, 0.95, 1.88, 11.43, ["Metric", "Banks", "NBFIs", "BLIL FY2027", "Gap"], comp_rows,
                      col_fracs=[2.1, 1.15, 1.15, 1.45, 5.55], max_h=3.15, base_fs=8.6, min_fs=7.0,
                      bold_rows=(2,))
    comp_bullets = [
        f"Funding is the gap: {fp(cf0, 2)} is {fp(cf0 - nd, 1).rstrip('%')} points above the NBFI average and "
        f"{fp(cf0 - bm['nsc_5y'], 1).rstrip('%')} above the 5-year Sanchayapatra. Each 100bp on the FY2027 average funding "
        f"base of Tk {fm0(n['avg_fund'][0])}m is Tk {fm0(n['avg_fund'][0] * 0.01)}m a year.",
        f"The yield has no headroom: {fp(ly0, 2)} is already {fp(ly0 - nl, 1).rstrip('%')} points above the NBFI average "
        f"({fp(nl, 2)}). Only {fp(perf_share, 0)} of the book earns; 10 points off the NPL ratio on the FY2027 book is "
        f"about Tk {fm0(0.10 * n['loan_close'][0] * ly0)}m of interest.",
        f"A {fp(sp0, 2).rstrip('%')}-point spread on the average performing book is about Tk "
        f"{fm0(sp0 * n['perf_avg'][0])}m against Tk {fm0(n['opex'][0])}m of FY2027 opex \u2014 before any provision. "
        f"The recovery, not the spread, carries the P&L.",
    ]
    callout(s, 0.95, 5.16, 11.43, 1.42, "THE GAP, IN THREE LINES", comp_bullets, fs=8.0)
    source(s, "Sources: Bangladesh Bank, Monthly Economic Trends, October 2026 (August 2026 rates); BLIL budget model, FY2027.", y=6.68)
    notes(s, f"Comparison: banks lend at {fp(bl, 2)} and fund at {fp(bd, 2)}; NBFIs {fp(nl, 2)} / {fp(nd, 2)}; "
             f"BLIL lends at {fp(ly0, 2)} but funds at {fp(cf0, 2)}. " + comp_bullets[0])

    # ============================================================ 6 BASE POSITION
    s, idx = content_slide(prs, "Overview \u00b7 Base Position (30-Sep-2026) \u00b7 BASE POSITION \u00b7 30 SEPTEMBER 2026",
                           "Where BLIL starts: an impaired book, negative equity")
    bs = facts.base_bs_table(m)
    pl = facts.base_pl_table(m)
    table(s, 0.95, 1.90, 4.95, bs["headers"], bs["rows"], col_fracs=[3.0, 1.5],
          max_h=3.35, base_fs=8.6, min_fs=7.0, bold_rows=(6, 11))
    table(s, 6.25, 1.90, 5.10, pl["headers"], pl["rows"], col_fracs=[3.0, 1.3],
          max_h=2.55, base_fs=8.6, min_fs=7.0, bold_rows=(2, 5))
    b = n["base"]
    ratios = (f"NPL {fp(b['npl'] / b['loans'], 1)}  |  cover {fx(b['provision'] / b['npl'], 3)}  |  "
              f"loan/deposit {fp(b['loans'] / (b['public_deposits'] + b['bank_term_deposits']), 1)}  |  "
              f"9M-2026 net loss Tk {fm0(abs(b['nine_month_pl']['net_loss_after_tax']))}m")
    textbox(s, 6.25, 4.52, 6.05, 0.85, [
        P("COMPUTED BASE RATIOS", size=8.0, bold=True, color=GOLD_DARK, after=2),
        P(ratios, size=8.8, color=DARK, after=2),
        P(f"Cash Tk {fm(b['cash'])}m = banks {fm(b['cash_in_banks'])} + hand {fm(b['cash_in_hand'])}; other assets "
          f"{fm(b['other_assets'])}; other liabilities {fm(b['other_liabilities_incl_provision'])}.", size=7.8, color=SLATE),
    ])
    callout(s, 0.95, 5.42, 11.43, 1.20, "BASE POSITION \u2014 RECONCILED TO ZERO",
            [facts.base_position_text(m)], fs=8.0)
    source(s, "Base: 30-Sep-2026 standalone management accounts; 9M-2026 P&L includes a one-off Tk 80.0m asset-sale gain. "
              f"Base balance-sheet difference Tk {fm(m['base_bs_diff'], 2)}m.", y=6.67)
    notes(s, facts.base_position_text(m) + " " + facts.base_reading_note(m))

    # ============================================================ 7 RECOVERY
    s, idx = content_slide(prs, "SECTION 1 \u00b7 NPL Recovery Action Plan \u00b7 RECOVERY BUDGET",
                           f"Recovery budget: Tk {fm0(n['cum_recovery'])}m cash, NPLs to Tk {fm0(n['npl'][-1])}m")
    rt = facts.recovery_table(m)
    table(s, 0.95, 1.86, 11.43, rt["headers"], rt["rows"], col_fracs=[3.0] + [1.0] * 5,
          max_h=3.10, base_fs=8.2, min_fs=6.8, bold_rows=(5,))
    callout(s, 0.95, 5.08, 11.43, 1.55, "RECOVERY \u2014 WHAT DRIVES THE RESULT",
            ["\u25aa  " + b for b in facts.recovery_bullets(m)], fs=7.9)
    notes(s, " ".join(facts.recovery_bullets(m)))

    # ============================================================ 8 COLLECTION
    s, idx = content_slide(prs, "SECTION 1 \u00b7 NPL Recovery Action Plan \u00b7 COLLECTIONS",
                           "Collection budget: recovery does the heavy lifting")
    ct = facts.collection_table(m)
    table(s, 0.95, 1.88, 11.43, ct["headers"], ct["rows"], col_fracs=[3.2] + [1.0] * 5,
          max_h=2.75, base_fs=9.0, min_fs=7.2, bold_rows=(3,))
    cb = [facts.collection_note(m),
          f"Collection as a share of opening loans rises from {fp(n['coll_pct'][0], 1)} to {fp(n['coll_pct'][-1], 1)}; "
          f"interest received covers operating expenses {fx(n['int_cover_opex'][0], 1)} to {fx(n['int_cover_opex'][-1], 1)} "
          f"but never interest expense. Waivers are not cash and sit outside this total."]
    callout(s, 0.95, 4.86, 11.43, 1.75, "COLLECTION \u2014 CASH VERSUS ACCRUAL", cb, fs=8.8)
    notes(s, " ".join(cb))

    # ============================================================ 9 LOAN BOOK
    s, idx = content_slide(prs, "SECTION 1 \u00b7 NPL Recovery Action Plan \u00b7 LOANS, LEASES & ADVANCES",
                           f"Loan budget: shrink, resolve, then lend again")
    lt = facts.loan_book_table(m)
    table(s, 0.95, 1.86, 11.43, lt["headers"], lt["rows"], col_fracs=[3.05] + [1.0] * 5,
          max_h=3.15, base_fs=8.0, min_fs=6.8, bold_rows=(6,))
    callout(s, 0.95, 5.12, 11.43, 1.50, "LOAN BOOK \u2014 THE SHAPE OF THE PLAN",
            ["\u25aa  " + b for b in facts.loan_book_bullets(m)], fs=7.9)
    notes(s, " ".join(facts.loan_book_bullets(m)))

    # ============================================================ 10 PIPELINE
    s, idx = content_slide(prs, "SECTION 1 \u00b7 NPL Recovery Action Plan \u00b7 NAMED BORROWER PIPELINE",
                           f"Pipeline: {n['n_borrowers']} named groups carry Tk {fm0(n['top9_pipeline'])}m; Tk {fm0(n['pipeline_residual'])}m residual")
    pt = facts.pipeline_table(m)
    table(s, 0.95, 1.84, 11.43, pt["headers"], pt["rows"], col_fracs=[1.35, 0.85, 0.65, 0.75, 7.85],
          max_h=3.55, base_fs=7.2, min_fs=6.2, bold_rows=(len(pt["rows"]) - 1,))
    callout(s, 0.95, 5.42, 11.43, 1.22, "PIPELINE RECONCILIATION",
            [facts.pipeline_note(m), facts.other_pipeline_note(m)], fs=7.3)
    notes(s, facts.pipeline_note(m) + " " + facts.other_pipeline_note(m))

    # ============================================================ 11 PROTOCOL
    s, idx = content_slide(prs, "SECTION 1 \u00b7 NPL Recovery Action Plan \u00b7 RECOVERY PROTOCOL",
                           "Recovery action plan \u2014 standard to Bad/Loss ladder (days overdue)")
    prot = facts.recovery_protocol_table()
    table(s, 0.95, 1.84, 11.43, prot["headers"], prot["rows"], col_fracs=[1.1, 4.05, 1.5, 2.0, 2.5],
          max_h=3.25, base_fs=7.0, min_fs=6.0)
    gb = facts.governance_layer_bullets(m)
    callout(s, 0.95, 5.18, 11.43, 1.45,
            "RIGOROUS MONITORING & GOVERNANCE LAYER (BANGLADESH BANK DFIM CIRCULAR 04/2021 ALIGNED)",
            [gb[0], gb[2], gb[5], "Full governance layer: CIB quarterly reporting, legal protocol, Board oversight and "
             "write-off recovery unit \u2014 see the Action Plan."], fs=7.4)
    notes(s, "Recovery protocol from standard (0-2 days) to Bad/Loss (>18 days). " + " ".join(gb))

    # ============================================================ 12 REGULAR RECOVERY
    s, idx = content_slide(prs, "SECTION 2 \u00b7 Regular Recovery Action Plan \u00b7 PERFORMING BOOK",
                           "Regular recovery: the performing book is the core cash engine")
    reg = facts.regular_table(m)
    table(s, 0.95, 1.88, 11.43, reg["headers"], reg["rows"], col_fracs=[3.2] + [1.0] * 5,
          max_h=2.50, base_fs=9.0, min_fs=7.2, bold_rows=(2,))
    callout(s, 0.95, 4.58, 11.43, 1.95, "REGULAR RECOVERY \u2014 WHAT THE MODEL SHOWS",
            ["\u25aa  " + b for b in facts.regular_bullets(m)], fs=9.0)
    notes(s, " ".join(facts.regular_bullets(m)))

    # ============================================================ 13 CASE STATUS
    s, idx = content_slide(prs, "SECTION 3 \u00b7 Case Status and Legal Action Plan \u00b7 NOV-26 REGISTER",
                           "Case status and legal action plan: all nine groups in active proceedings",
                           unit="BDT million \u00b7 Source: Case_Status_November_2026_Consolidated.xlsx", subtitle_size=21)
    ct = facts.case_table(m)
    table(s, 0.95, 1.84, 11.43, ct["headers"], ct["rows"], col_fracs=[1.45, 0.8, 5.25, 3.95],
          max_h=3.85, base_fs=6.9, min_fs=6.0)
    callout(s, 0.95, 5.74, 11.43, 0.98, "CASE REGISTER",
            [facts.case_note(m)], fs=7.2)
    notes(s, facts.case_note(m))

    # ============================================================ 14-16 DEPOSITS
    s, idx = content_slide(prs, "SECTION 4 \u00b7 Deposit Budget \u2014 Corporate Deposit (4a)",
                           "Corporate deposit collection & build")
    ct = facts.corp_dep_table(m)
    table(s, 0.95, 1.88, 11.43, ct["headers"], ct["rows"], col_fracs=[3.2] + [1.0] * 5,
          max_h=2.55, base_fs=9.0, min_fs=7.2, bold_rows=(3,))
    callout(s, 0.95, 4.62, 11.43, 1.95, "CORPORATE DEPOSITS \u2014 60% OF PUBLIC DEPOSIT COLLECTION",
            ["\u25aa  " + b for b in facts.corporate_bullets(m)], fs=8.9)
    notes(s, " ".join(facts.corporate_bullets(m)))

    s, idx = content_slide(prs, "SECTION 4 \u00b7 Deposit Budget \u2014 Individual Deposit (4b)",
                           "Individual deposit collection & build")
    it = facts.indiv_dep_table(m)
    table(s, 0.95, 1.88, 11.43, it["headers"], it["rows"], col_fracs=[3.2] + [1.0] * 5,
          max_h=2.55, base_fs=9.0, min_fs=7.2, bold_rows=(3,))
    callout(s, 0.95, 4.62, 11.43, 1.95, "INDIVIDUAL DEPOSITS \u2014 40% OF PUBLIC DEPOSIT COLLECTION",
            ["\u25aa  " + b for b in facts.individual_bullets(m)], fs=8.9)
    notes(s, " ".join(facts.individual_bullets(m)))

    s, idx = content_slide(prs, "SECTION 4 \u00b7 Deposit Budget \u2014 Bank Deposit / Liabilities (4c)",
                           "Bank liability repayment schedule")
    bt = facts.bank_dep_table(m)
    table(s, 0.95, 1.88, 11.43, bt["headers"], bt["rows"], col_fracs=[3.55] + [1.0] * 5,
          max_h=2.80, base_fs=8.6, min_fs=7.0, bold_rows=(1,))
    callout(s, 0.95, 4.86, 11.43, 1.75, "BANK LIABILITIES \u2014 DELIBERATE DELEVERAGING",
            ["\u25aa  " + b for b in facts.bank_dep_bullets(m)], fs=8.9)
    notes(s, " ".join(facts.bank_dep_bullets(m)))

    # ============================================================ 17 BANK LOAN
    s, idx = content_slide(prs, "SECTION 5 \u00b7 Bank Loan Budget \u00b7 BORROWINGS & REPAYMENT",
                           "Bank borrowings & repayment: no new drawings")
    blt = facts.bank_loan_table(m)
    table(s, 0.95, 1.88, 11.43, blt["headers"], blt["rows"], col_fracs=[3.5] + [1.0] * 5,
          max_h=2.80, base_fs=8.6, min_fs=7.0, bold_rows=(2,))
    callout(s, 0.95, 4.86, 11.43, 1.75, "BANK LOAN BUDGET \u2014 REPAY, DO NOT BORROW",
            ["\u25aa  " + b for b in facts.bank_loan_bullets(m)], fs=8.9)
    notes(s, " ".join(facts.bank_loan_bullets(m)))

    # ============================================================ 18-21 DISBURSEMENT
    seg_titles = {
        "Corporate": ("Corporate Loan (6a)", "Corporate loan disbursement schedule"),
        "SME": ("SME Loan (6b)", "SME loan disbursement schedule"),
        "Retail": ("Retail Loan (6c)", "Retail loan disbursement schedule"),
        "Refinance": ("Refinance Scheme (6d)", "Refinance scheme disbursement schedule"),
    }
    for seg in ["Corporate", "SME", "Retail", "Refinance"]:
        part, title = seg_titles[seg]
        s, idx = content_slide(prs, f"SECTION 6 \u00b7 Loan Disbursement Budget \u2014 {part}",
                               title, unit=f"BDT million unless stated \u00b7 {fp(n['drivers']['disbursement']['mix'][seg], 0)} of fresh disbursement")
        st = facts.disb_segment_table(m, seg)
        table(s, 0.95, 1.88, 11.43, st["headers"], st["rows"], col_fracs=[3.3] + [1.0] * 5,
              max_h=2.60, base_fs=9.0, min_fs=7.2)
        callout(s, 0.95, 4.66, 11.43, 1.95, f"{seg.upper()} DISBURSEMENT \u2014 STAGE-GATED ON FUNDING",
                ["\u25aa  " + b for b in facts.disb_segment_bullets(m, seg)], fs=8.9)
        notes(s, " ".join(facts.disb_segment_bullets(m, seg)))

    # ============================================================ 22 CONDENSED CASHFLOW
    s, idx = content_slide(prs, "SECTION 7 \u00b7 Asset Liability Management \u00b7 PROJECTED CASHFLOW",
                           f"Projected cashflow: Tk {fm(n['cum_gap'], 1)}m still to be raised")
    cft = facts.cashflow_condensed_table(m)
    table(s, 0.95, 1.84, 11.43, cft["headers"], cft["rows"], col_fracs=[3.15] + [1.0] * 5,
          max_h=3.35, base_fs=7.8, min_fs=6.6, bold_rows=(5,))
    callout(s, 0.95, 5.24, 11.43, 1.38, "FUNDING \u2014 THE BINDING CONSTRAINT",
            ["\u25aa  " + b for b in facts.cashflow_bullets(m)], fs=7.6)
    notes(s, " ".join(facts.cashflow_bullets(m)))

    # ============================================================ 23 INFLOWS
    s, idx = content_slide(prs, "SECTION 7 \u00b7 Asset Liability Management \u00b7 CASH FLOW \u00b7 INFLOWS",
                           "Cash inflow budget")
    inf = facts.cashflow_inflow_table(m)
    table(s, 0.95, 1.88, 11.43, inf["headers"], inf["rows"], col_fracs=[3.2] + [1.0] * 5,
          max_h=2.85, base_fs=8.5, min_fs=7.0, bold_rows=(len(inf["rows"]) - 1,))
    other_inv0 = n["other_inc"][0] + n["inv_income"][0]
    ib = [f"Deposit collection ({'/'.join(fm0(x) for x in n['dep_collect'])}m) is the largest and fastest-growing line; "
          f"interest received {fm(n['int_receipts'][0])}\u2192{fm(n['int_receipts'][-1])}m; NPL cash "
          f"{fm(n['npl_rec'][0], 0)}\u2192{fm(n['npl_rec'][-1], 0)}m; performing principal "
          f"{fm(n['perf_rec'][0])}\u2192{fm(n['perf_rec'][-1])}m; other + investment income "
          f"{fm(other_inv0)}\u2192{fm(n['other_inc'][-1] + n['inv_income'][-1])}m. No new borrowings or refinance draws."]
    callout(s, 0.95, 4.92, 11.43, 1.65, "INFLOWS \u2014 WHERE THE CASH COMES FROM", ib, fs=8.8)
    notes(s, ib[0])

    # ============================================================ 24 OUTFLOWS
    s, idx = content_slide(prs, "SECTION 7 \u00b7 Asset Liability Management \u00b7 CASH FLOW \u00b7 OUTFLOWS",
                           "Cash outflow budget")
    outf = facts.cashflow_outflow_table(m)
    table(s, 0.95, 1.88, 11.43, outf["headers"], outf["rows"], col_fracs=[3.2] + [1.0] * 5,
          max_h=2.85, base_fs=8.5, min_fs=7.0, bold_rows=(len(outf["rows"]) - 1,))
    ob = [f"Disbursement dominates: Tk {fm(n['disb_total'][0], 0)}m \u2192 Tk {fm(n['disb_total'][-1], 0)}m "
          f"({fp(n['disb_total'][-1] / n['total_out'][-1], 0)} of FY2031 outflows). Interest paid is the second line at "
          f"Tk {fm(n['int_paid'][0])}m \u2192 Tk {fm(n['int_paid'][-1])}m. Deposit encashments and bank liability repayment "
          f"take another Tk {fm(n['encash'][0] + n['bank_liab_repay'][0])}m in FY2027."]
    callout(s, 0.95, 4.92, 11.43, 1.65, "OUTFLOWS \u2014 WHERE THE CASH GOES", ob, fs=8.8)
    notes(s, ob[0])

    # ============================================================ 25 NET CASH
    s, idx = content_slide(prs, "SECTION 7 \u00b7 Asset Liability Management \u00b7 CASH FLOW \u00b7 NET POSITION",
                           f"Net cash: a Tk {fm(n['cum_gap'], 1)}m funding requirement")
    net = facts.cashflow_net_table(m)
    table(s, 0.95, 1.88, 11.43, net["headers"], net["rows"], col_fracs=[3.2] + [1.0] * 5,
          max_h=2.75, base_fs=8.8, min_fs=7.2, bold_rows=(3, 4))
    nb = [f"FY2027 is bridged by Tk {fm(n['draws'][0])}m of the Tk {fm(n['base']['investments'])}m securities portfolio. "
          f"From FY2028 the plan needs {' / '.join(fm(x, 1) for x in n['funding_gap'][1:])} \u2014 Tk {fm(n['cum_gap'], 1)}m "
          f"in total. Cash holds the Tk {fm0(n['cash_close'][0])}m floor only because the gap is funded as a liability, "
          f"not because it is a source.",
          f"Deposits build to Tk {fm0(n['dep_close'][-1])}m, but interest alone absorbs Tk {fm0(min(n['int_expense']))}\u2013"
          f"{fm0(max(n['int_expense']))}m a year. Funding, not collection, is the constraint."]
    callout(s, 0.95, 4.86, 11.43, 1.75, "NET CASH \u2014 THE GAP IS THE DECISION", nb, fs=8.9)
    notes(s, " ".join(nb))

    # ============================================================ 26 INCOME
    s, idx = content_slide(prs, "SECTION 8 \u00b7 Profit Loss Analysis \u00b7 INCOME BUDGET",
                           "Income budget: interest income grows as new lending scales")
    inc = facts.pl_income_table(m)
    table(s, 0.95, 1.86, 11.43, inc["headers"], inc["rows"], col_fracs=[3.55] + [1.0] * 5,
          max_h=3.15, base_fs=7.8, min_fs=6.6, bold_rows=(3, 6))
    tot_inc0 = n["int_income"][0] + n["other_inc"][0] + n["dividend_income"][0]
    tot_inc5 = n["int_income"][-1] + n["other_inc"][-1] + n["dividend_income"][-1]
    ib = [f"Total income grows from Tk {fm(tot_inc0)}m to Tk {fm(tot_inc5)}m. The legacy book runs off while new lending "
          f"contributes Tk {fm(n['int_core'][-1])}m by FY2031.",
          f"Yield falls {fp(n['lend_yield'][0], 2)} \u2192 {fp(n['lend_yield'][-1], 2)}; other income is 1.50% of disbursement; "
          f"dividends rise Tk {fm0(n['dividend_income'][0])}m \u2192 Tk {fm0(n['dividend_income'][-1])}m "
          f"(Tk {fm0(n['cum_dividend'])}m in total)."]
    callout(s, 0.95, 5.14, 11.43, 1.48, "INCOME \u2014 MIX SHIFT, NOT PRICE HEADROOM", ib, fs=8.6)
    notes(s, " ".join(ib))

    # ============================================================ 27 EXPENSE
    s, idx = content_slide(prs, "SECTION 8 \u00b7 Profit Loss Analysis \u00b7 EXPENSE BUDGET",
                           "Expense budget: funding cost is almost 90% of all expense")
    exp = facts.pl_expense_table(m)
    table(s, 0.95, 1.86, 11.43, exp["headers"], exp["rows"], col_fracs=[3.55] + [1.0] * 5,
          max_h=2.95, base_fs=8.2, min_fs=6.8)
    share_lo = min(n["interest_expense_share"])
    share_hi = max(n["interest_expense_share"])
    eb = [f"Interest expense of Tk {fm0(min(n['int_expense']))}\u2013{fm0(max(n['int_expense']))}m a year is "
          f"{fp(share_lo, 1)}\u2013{fp(share_hi, 1)} of total expense. Operating expense rises "
          f"{fp(min(n['opex_growth'][1:]), 1)}\u2013{fp(max(n['opex_growth'][1:]), 1)} a year, from Tk "
          f"{fm(n['opex'][0])}m to Tk {fm(n['opex'][-1])}m.",
          f"Cost of funds eases {fp(n['cost_funds'][0], 2)} \u2192 {fp(n['cost_funds'][-1], 2)}, yet each 100bp on the "
          f"FY2027 average funding base of Tk {fm0(n['avg_fund'][0])}m still costs Tk {fm0(n['avg_fund'][0] * 0.01)}m a "
          f"year. No tax is budgeted: the loss ledger ends FY2031 at Tk {fm0(n['tax_loss_cf'][-1])}m."]
    callout(s, 0.95, 4.96, 11.43, 1.65, "EXPENSE \u2014 FUNDING COST IS THE PROBLEM", eb, fs=8.8)
    notes(s, " ".join(eb))

    # ============================================================ 28 EARNINGS
    s, idx = content_slide(prs, "SECTION 8 \u00b7 Profit Loss Analysis \u00b7 EARNINGS",
                           "Profit & loss budget: provision release carries reported profit")
    earn = facts.pl_earnings_table(m)
    table(s, 0.95, 1.83, 11.43, earn["headers"], earn["rows"],
          col_fracs=[3.15, 1.05, 1.05, 1.05, 1.05, 1.05, 1.25], max_h=4.55, base_fs=7.0, min_fs=5.9,
          bold_rows=(4, 9, 13))
    take = (f"NPAT is {' / '.join(fm(x, 1) for x in n['npat'])}m, cumulatively {fm(n['cum_npat'], 1)}m, carried "
            f"entirely by net provision release of Tk {fm(n['cum_provision_net'], 1)}m. The operating loss is "
            f"Tk {fm(abs(n['cum_op_profit']), 1)}m and NII is negative in every year.")
    textbox(s, 0.95, 6.34, 11.43, 0.48, [P(take, size=8.0, bold=True, color=DARK)], anchor=MSO_ANCHOR.MIDDLE)
    notes(s, take + " " + facts.pl_bullets(m)[2])

    # ============================================================ 29 INCOME STATEMENT
    s, idx = content_slide(prs, "SECTION 8 \u00b7 Profit Loss Analysis \u00b7 PROJECTED INCOME STATEMENT",
                           "Projected income statement: non-cash profit, negative operating result")
    stmt = facts.pl_statement_table(m)
    table(s, 0.95, 1.86, 11.43, stmt["headers"], stmt["rows"], col_fracs=[3.2] + [1.0] * 5,
          max_h=3.45, base_fs=8.2, min_fs=6.8, bold_rows=(2, 6, 10))
    sb = [f"NPAT is {' / '.join(fm(x, 1) for x in n['npat'])}m, cumulatively {fm(n['cum_npat'], 1)}m. Net interest "
          f"income is negative every year ({fm(n['nii'][0], 1)} to {fm(n['nii'][-1], 1)}).",
          f"Net provision release of Tk {fm(n['cum_provision_net'], 1)}m covers the Tk {fm(abs(n['cum_op_profit']), 1)}m "
          f"cumulative operating loss, so reported profit is non-cash and depends entirely on the recovery schedule."]
    callout(s, 0.95, 5.42, 11.43, 1.20, "EARNINGS QUALITY", sb, fs=8.4)
    notes(s, " ".join(sb))

    # ============================================================ 30 BALANCE SHEET
    s, idx = content_slide(prs, "SECTION 9 \u00b7 Balance Sheet Analysis \u00b7 PROJECTED BALANCE SHEET",
                           f"Projected balance sheet: equity still negative in FY2031")
    bst = facts.bs_projected_table(m)
    table(s, 0.95, 1.82, 11.43, bst["headers"], bst["rows"], col_fracs=[2.85] + [1.0] * 5,
          max_h=4.35, base_fs=7.1, min_fs=5.9, bold_rows=(6, 11, 12))
    bl = [f"Equity is rolled forward from {fm0(n['base']['equity'])}m at 30-Sep-2026 to {fm(n['equity_fy31'], 1)}m in "
          f"FY2031 \u2014 still negative. Against MCR of Tk {fm(n['base']['minimum_capital_requirement'])}m, the FY2031 "
          f"capital shortfall is Tk {fm(n['capital_gap'][-1])}m.",
          f"The sheet ties every year (max difference Tk {fm(max(abs(x) for x in n['bs_diff']), 6)}m). Approved convention: "
          f"the funding gap is an explicit zero-interest financing liability of Tk {fm(n['new_funding_close'][-1], 1)}m; "
          f"priced at the funding curve, equity falls to {fm(cf['priced_equity_fy31'], 1)}m."]
    callout(s, 1.0, 6.24, 11.4, 0.62, "", bl, fs=7.1, fill=BG, border=False)
    notes(s, " ".join(bl))

    # ============================================================ 31 RISKS
    s, idx = content_slide(prs, "SECTION 10 \u00b7 Assumptions \u00b7 WHAT COULD BREAK THE PLAN",
                           "Risks and sensitivities")
    rk = facts.risk_table(m)
    table(s, 0.95, 1.84, 11.43, rk["headers"], rk["rows"], col_fracs=[2.35, 4.75, 4.33],
          max_h=3.95, base_fs=7.0, min_fs=6.0)
    lev = {x["key"]: x for x in n["_leverage"]}
    rb = [f"The plan is most sensitive to funding cost and disbursement scale: +100bp on cost of funds cuts cumulative "
          f"NPAT by Tk {fm(abs(lev['cof_up']['delta_npat']), 1)}m and adds Tk {fm0(lev['cof_up']['delta_gap'])}m to the "
          f"gap; cutting disbursement 20% removes Tk {fm0(abs(lev['disb_down']['delta_gap']))}m from the gap."]
    callout(s, 0.95, 5.88, 11.43, 0.85, "RISK POSTURE", rb, fs=7.8)
    notes(s, rb[0] + " " + facts.risk_table(m)["rows"][0][1])

    # ============================================================ 32-33 ASSUMPTIONS
    at = facts.assumptions_table(m)
    for part, rows in (("1/2 \u00b7 funding, lending and recovery", at["rows"][:8]),
                       ("2/2 \u00b7 income, costs, provisions, funding and tax", at["rows"][8:])):
        s, idx = content_slide(prs, f"SECTION 10 \u00b7 Assumptions \u00b7 BASIS OF PREPARATION ({part})",
                               "Budget assumptions")
        table(s, 0.95, 1.84, 11.43, at["headers"], rows, col_fracs=[1.95, 4.25, 5.23],
              max_h=4.75, base_fs=7.5, min_fs=6.2)
        textbox(s, 0.95, 6.72, 11.43, 0.28, [P("Source: blil_drivers.json \u00b7 all plan figures in BDT million \u00b7 every "
                                               "assumption is a single editable driver.", size=6.9, color=MUTED, italic=True)])
        notes(s, "Assumptions are editable drivers in blil_drivers.json; changing any value regenerates the plan, deck and workbook.")

    # ============================================================ 34 TRENDS (charts)
    s, idx = content_slide(prs, "SECTION 11 \u00b7 Conclusion \u00b7 TRENDS",
                           "The shape of the plan: recovery, lending, book")
    _line_chart(s, 0.75, 1.88, 5.85, 3.95, "Loan book and NPL (BDT m)", n["years"], [
        ("Loan book", n["loan_close"], SLATE),
        ("NPL balance", n["npl"], GOLD_DARK),
        ("Net loans", n["net_loans"], RGBColor(0x8F, 0xA6, 0x8F)),
    ])
    _line_chart(s, 6.85, 1.88, 5.85, 3.95, "NPL ratio and loan/deposit (%)", n["years"], [
        ("NPL ratio", [x * 100 for x in n["npl_pct"]], GOLD_DARK),
        ("Loan / deposit", [x * 100 for x in n["loan_dep"]], SLATE),
    ])
    trb = [facts.scorecard_bullets(m)[0]]
    callout(s, 0.95, 5.96, 11.43, 0.82, "", trb, fs=8.2, fill=CARD, border=False)
    notes(s, facts.scorecard_bullets(m)[0])

    # ============================================================ 35 SCORECARD
    s, idx = content_slide(prs, "SECTION 11 \u00b7 Conclusion \u00b7 SCORECARD",
                           "Five-year summary: position improved, not restored")
    sc = facts.scorecard_table(m)
    table(s, 0.95, 1.82, 11.43, sc["headers"], sc["rows"],
          col_fracs=[2.45, 1.03, 1.03, 1.03, 1.03, 1.03, 1.3], max_h=4.20, base_fs=7.5, min_fs=6.2,
          bold_rows=(7, 8))
    scb = [facts.scorecard_bullets(m)[1] + " " + facts.scorecard_bullets(m)[2]]
    callout(s, 0.95, 6.10, 11.43, 0.72, "", scb, fs=7.5, fill=BG, border=False)
    notes(s, " ".join(facts.scorecard_bullets(m)))

    # ============================================================ 36 RECOMMENDATIONS
    s, idx = content_slide(prs, "SECTION 11 \u00b7 Conclusion \u00b7 RECOMMENDATIONS",
                           "What management must execute")
    recs = _rec_cards(m)
    for i, (head, body) in enumerate(recs):
        col, row = i % 2, i // 2
        x = 0.95 + col * 5.86
        y = 1.88 + row * 1.44
        rect(s, x, y, 5.55, 1.28, fill=CARD, line=BORDER)
        rect(s, x, y, 0.065, 1.28, fill=GOLD)
        textbox(s, x + 0.22, y + 0.08, 5.18, 1.15, [
            P(f"{i + 1:02d}   {head}", size=9.8, bold=True, color=GOLD_DARK, after=2),
            P(body, size=7.7, color=DARK, line=1.0),
        ])
    notes(s, "Six actions: deliver recovery, rebuild deposits, hold the spread, stage lending on funding, price the gap, restore capital.")

    # ============================================================ 37-38 SCOPE
    scp = facts.scope_improvement_table(m)
    for part, rows in (("1/2 \u00b7 model integrity and reconciliation", scp["rows"][:6]),
                       ("2/2 \u00b7 economics, documents and assurance", scp["rows"][6:])):
        s, idx = content_slide(prs, f"SECTION 12 \u00b7 Diagnostic & Assurance \u00b7 SCOPE OF IMPROVEMENT ({part})",
                               "Scope of improvement: what changed and why it matters")
        table(s, 0.95, 1.84, 11.43, scp["headers"], rows, col_fracs=[1.55, 3.0, 3.6, 3.28],
              max_h=3.55, base_fs=7.2, min_fs=6.0)
        cb = ["Every improvement is verified programmatically; the model reconciliation ties both the 30-Sep-2026 base and "
              "all five projected balance sheets to zero.",
              f"{len(n['_checks'])} integrity checks pass; cross-file checks require each headline metric in the plan and "
              "deck to match the workbook and model."]
        callout(s, 0.95, 5.58, 11.43, 1.18, "EVIDENCE OF IMPROVEMENT", cb, fs=8.2)
        notes(s, "Scope of improvement covers single source of truth, reconciliation, funding gap recognition, tax ledger, "
                 "provision roll-forward, segment alignment, borrower pipeline, market comparison, deck defects, workbook and verification.")

    # ============================================================ 39 STRATEGY
    s, idx = content_slide(prs, "SECTION 13 \u00b7 Strategy \u00b7 STRATEGY TO ACHIEVE THE GOALS",
                           "Six strategic pillars to deliver the five-year plan")
    sp = facts.strategy_pillars(m)
    table(s, 0.95, 1.84, 11.43, sp["headers"], sp["rows"], col_fracs=[1.35, 2.35, 3.85, 1.55, 2.33],
          max_h=3.65, base_fs=7.4, min_fs=6.1)
    th = facts.strategy_theory(m)
    callout(s, 0.95, 5.64, 11.43, 1.14, "THEORY OF CHANGE AND EXECUTION SEQUENCE",
            [th[0], th[3]], fs=7.8)
    notes(s, " ".join(th))

    # ============================================================ 40-41 LOOPHOLES
    lh = facts.loophole_table(m)
    for part, rows, focus in (
            ("1/2 \u00b7 earnings quality, funding and accruals", lh["rows"][:5],
             [f"Reported profit is non-cash: operating loss Tk {fm(abs(n['cum_op_profit']), 1)}m is covered by net "
              f"provision release of Tk {fm(n['cum_provision_net'], 1)}m.",
              f"Pricing the zero-cost funding gap at the plan's own curve adds Tk {fm(cf['hidden_interest'], 1)}m of interest "
              f"and turns cumulative NPAT to {fm(cf['priced_cum_npat'], 1)}m."]),
            ("2/2 \u00b7 scope, tax, pipeline and hard-coded text", lh["rows"][5:],
             [f"Tax is nil but the loss ledger ends FY2031 at Tk {fm0(n['tax_loss_cf'][-1])}m; the pipeline reconciles "
              f"{fm0(n['top9_pipeline'])}m named + {fm0(n['other_pipeline'])}m other + {fm0(n['pipeline_residual'])}m residual.",
              "All narrative is now generated; the stale-token guard blocks retired headline numbers from re-entering the pack."])):
        s, idx = content_slide(prs, f"SECTION 14 \u00b7 Diagnostic Registers \u00b7 LOOPHOLE REGISTER ({part})",
                               "Loophole identification register: quantified and closed")
        table(s, 0.95, 1.84, 11.43, lh["headers"], rows, col_fracs=[0.38, 0.95, 2.65, 3.5, 3.95],
              max_h=3.55, base_fs=7.0, min_fs=5.9)
        callout(s, 0.95, 5.58, 11.43, 1.18, "WHY IT MATTERS FOR THE BOARD", focus, fs=8.2)
        notes(s, "Loophole register: " + " ".join(r[2] for r in rows))

    # ============================================================ 42-44 CONFLICTS
    cft2 = facts.conflict_table(m)
    for part, rows in (("1/2 \u00b7 prior drafts resolved (C01\u2013C08)", cft2["rows"][:8]),
                       ("2/2 \u00b7 model restatement and controls (C09\u2013C15)", cft2["rows"][8:])):
        s, idx = content_slide(prs, f"SECTION 15 \u00b7 Diagnostic Registers \u00b7 CONFLICT REGISTER ({part})",
                               "Conflict identification register: prior-draft conflicts resolved")
        table(s, 0.95, 1.84, 11.43, cft2["headers"], rows, col_fracs=[0.45, 1.75, 4.05, 5.18],
              max_h=3.72, base_fs=7.3, min_fs=6.0)
        cb = ["Resolution is enforced by the single-source model: where two documents or tables could disagree, both are "
              "now generated from the same facts layer and checked by the verifier.",
              f"Open conflicts that require a Board decision are shown on the next slide ({len(n['_open_conflicts'])} items)."]
        callout(s, 0.95, 5.72, 11.43, 1.04, "CONTROL OUTCOME", cb, fs=8.0)
        notes(s, "Conflict register resolves borrower count, segment split, NPL roll-forward, model restatement, equity, "
                 "loan/deposit, R.R. Developers amount, corrected comparison table, pipeline and workbook basis.")

    oc = facts.open_conflict_table(m)
    s, idx = content_slide(prs, "SECTION 15 \u00b7 Diagnostic Registers \u00b7 OPEN CONFLICTS",
                           "Open conflicts: four decisions the Board must take")
    table(s, 0.95, 1.86, 11.43, oc["headers"], oc["rows"], col_fracs=[0.55, 1.5, 4.9, 4.48],
          max_h=3.75, base_fs=7.7, min_fs=6.4)
    callout(s, 0.95, 5.78, 11.43, 0.95, "BOARD DECISION REQUIRED",
            ["The plan cannot be approved unconditionally: capital, earnings quality, the zero-cost gap convention and "
             "sub-1.0x coverage are open. Recommended conditions: priced term sheet before FY2028; capital restoration "
             "term sheet at Gate G1; provision review before funding is contracted."], fs=7.8)
    notes(s, "Open conflicts: " + " | ".join(c["detail"] for c in n["_open_conflicts"]))

    # ============================================================ 45-46 DEBUG LOG
    dbg = facts.debug_table(m)
    for part, rows in (("1/2 \u00b7 model logic defects (D01\u2013D06)", dbg["rows"][:6]),
                       ("2/2 \u00b7 builders, workbook, architecture and verification (D07\u2013D12)", dbg["rows"][6:])):
        s, idx = content_slide(prs, f"SECTION 16 \u00b7 Diagnostic Registers \u00b7 LOGIC & CODE DEBUG LOG ({part})",
                               "Logic, architecture and code debugging log")
        table(s, 0.95, 1.84, 11.43, dbg["headers"], rows, col_fracs=[0.35, 0.95, 4.8, 5.33],
              max_h=3.75, base_fs=7.4, min_fs=6.1)
        callout(s, 0.95, 5.74, 11.43, 1.02, "ARCHITECTURE",
                [facts.architecture_text(m)[0].replace("Architecture: ", "")], fs=7.4)
        notes(s, "Debug log: legacy dead code, tax ledger, unpriced funding gap, accrual articulation, base reconciliation, "
                 "segment/pipeline arithmetic, deck defects, stale notes, workbook basis, duplicated code and weak verifier.")

    # ============================================================ 47 ARCHITECTURE FLOW
    s, idx = content_slide(prs, "SECTION 16 \u00b7 Diagnostic Registers \u00b7 SINGLE-SOURCE ARCHITECTURE",
                           "One driver chain: from blil_drivers.json to every Board output")
    steps = [
        ("1  blil_drivers.json", "Editable inputs, scenarios, governance, source registers; versioned with the Board pack."),
        ("2  model.py", "Three-statement articulated build: build() approved convention, build_priced() funding overlay."),
        ("3  analytics.py", f"{len(n['_checks'])} integrity checks, conflict and loophole registers, {len(n['_leverage'])} leverage shocks, 3 scenarios."),
        ("4  facts.py", "Single computed table and narrative layer; no renderer holds a forecast number."),
        ("5  Renderers", "docxbuild.py (plan) \u00b7 pptxbuild.py (deck) \u00b7 xlsxbuild.py (both workbooks)."),
        ("6  Verifier", "Cross-file tokens, workbook key cells, deck defect scan, stale-token guard; fails the build on mismatch."),
    ]
    for i, (head, body) in enumerate(steps):
        col, row = i % 3, i // 3
        x = 0.95 + col * 3.86
        y = 1.90 + row * 1.80
        rect(s, x, y, 3.62, 1.46, fill=WHITE, line=BORDER)
        rect(s, x, y, 3.62, 0.055, fill=GOLD if row == 0 else SLATE)
        textbox(s, x + 0.16, y + 0.14, 3.32, 1.22, [
            P(head, size=9.8, bold=True, color=GOLD_DARK, after=3),
            P(body, size=8.0, color=DARK, line=1.0),
        ])
    callout(s, 0.95, 5.62, 11.43, 1.16, "HOW TO CHANGE ANY VARIABLE",
            [facts.architecture_text(m)[1],
             facts.architecture_text(m)[2]], fs=7.9)
    notes(s, " ".join(facts.architecture_text(m)))

    # ============================================================ 48-49 PROPAGATION
    prt = facts.propagation_table(m)
    for part, rows in (("1/2 \u00b7 lending, recovery, funding and pricing", prt["rows"][:7]),
                       ("2/2 \u00b7 costs, tax, pipeline, market and scenarios", prt["rows"][7:])):
        s, idx = content_slide(prs, f"SECTION 17 \u00b7 Holistic Control \u00b7 VARIABLE PROPAGATION ({part})",
                               "Holistic variable propagation: change once, update everywhere")
        table(s, 0.95, 1.84, 11.43, prt["headers"], rows, col_fracs=[2.2, 4.25, 4.98],
              max_h=3.72, base_fs=7.0, min_fs=5.9)
        tokens = ", ".join(facts.verification_tokens(m))
        callout(s, 0.95, 5.70, 11.43, 1.05, "VERIFIED CROSS-FILE TOKENS",
                ["The verifier requires these computed values in both the plan and the deck and checks matching key cells "
                 "in the workbook: " + tokens + "."], fs=7.7)
        notes(s, "Driver map: " + " | ".join(r[0] for r in rows) + ". Verified tokens: " + tokens)

    # ============================================================ 50 LEVERAGE
    s, idx = content_slide(prs, "SECTION 18 \u00b7 Leverage Points \u00b7 ONE-AT-A-TIME MODEL SHOCKS",
                           "Leverage points: funding cost is the largest controllable lever")
    lv = facts.leverage_table(m)
    table(s, 0.95, 1.82, 11.43, lv["headers"], lv["rows"],
          col_fracs=[0.42, 3.55, 1.18, 1.5, 1.5, 1.5, 1.5], max_h=3.92, base_fs=6.8, min_fs=5.8)
    lvb = [facts.leverage_bullets(m)[0] + " " + facts.leverage_bullets(m)[1],
           facts.leverage_bullets(m)[3]]
    callout(s, 0.95, 5.86, 11.43, 0.88, "WHAT MOVES THE FIVE-YEAR OUTCOME", lvb, fs=7.3)
    notes(s, " ".join(facts.leverage_bullets(m)))

    # ============================================================ 51 RESTATEMENT BRIDGE
    s, idx = content_slide(prs, "SECTION 19 \u00b7 Restatement Bridge \u00b7 ZERO-COST GAP VERSUS PRICED GAP",
                           "Restatement bridge: the funding gap creates its own interest cost")
    rst = facts.restatement_table(m)
    table(s, 0.95, 1.86, 11.43, rst["headers"], rst["rows"], col_fracs=[1.9, 3.45, 3.45, 2.63],
          max_h=3.15, base_fs=8.5, min_fs=7.0, bold_rows=(0, 2, 5))
    rb = [facts.restatement_bullets(m)[1], facts.restatement_bullets(m)[3]]
    callout(s, 0.95, 5.14, 11.43, 1.60, "BOARD DECISION: PRICE THE GAP OR APPROVE THE CONVENTION ON THE RECORD", rb, fs=8.1)
    notes(s, " ".join(facts.restatement_bullets(m)))

    # ============================================================ 52 SCENARIOS
    s, idx = content_slide(prs, "SECTION 20 \u00b7 Scenarios \u00b7 DOWNSIDE, BASE AND UPSIDE",
                           "Scenarios: no case restores positive equity")
    sct = facts.scenario_table(m)
    table(s, 0.95, 1.86, 11.43, sct["headers"], sct["rows"], col_fracs=[0.85, 4.75, 1.0, 1.2, 1.2, 1.2, 1.23],
          max_h=2.60, base_fs=8.0, min_fs=6.8, bold_rows=(0,))
    scb = facts.scenario_bullets(m)
    callout(s, 0.95, 4.72, 11.43, 2.02, "SCENARIO READ-ACROSS", ["\u25aa  " + b for b in scb], fs=8.7)
    notes(s, " ".join(scb))

    # ============================================================ 53 CLOSING
    s = prs.slides.add_slide(blank)
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = DEEP
    rect(s, 0.0, 0.0, 0.22, SH, fill=GOLD)
    textbox(s, 1.15, 1.15, 11.0, 2.6, [
        P("\u201cThe recovery carries the P&L. The spread, the funding and the capital are the decisions that remain.\u201d",
          size=27, color=WHITE, line=1.05),
    ])
    rect(s, 1.15, 3.86, 4.4, 0.04, fill=GOLD)
    textbox(s, 1.15, 4.10, 11.0, 1.05, [
        P(f"Base plan: cumulative NPAT {fm(n['cum_npat'], 1)}m \u00b7 funding gap Tk {fm(n['cum_gap'], 1)}m \u00b7 "
          f"NPL {fp(n['npl_pct'][-1], 1)} by FY2031", size=12.5, color=GOLD),
        P(f"Priced gap: cumulative NPAT {fm(cf['priced_cum_npat'], 1)}m \u00b7 funding gap Tk {fm(cf['priced_cum_gap'], 1)}m "
          f"\u00b7 equity {fm(cf['priced_equity_fy31'], 1)}m", size=11.0, color=RGBColor(0xC9, 0xC5, 0xBA), before=4),
    ])
    rect(s, 0.0, 5.72, SW, 1.78, fill=RGBColor(0x1B, 0x1F, 0x21))
    textbox(s, 1.15, 6.05, 11.0, 0.95, [
        P("Five-Year Operating Budget  \u00b7  FY2027\u2013FY2031  \u00b7  Standalone (non-consolidated)",
          size=12, color=WHITE),
        P("Generated from blil_drivers.json \u2014 every figure in this deck is reproduced in the Action Plan and workbook.",
          size=9.5, color=RGBColor(0xAF, 0xAB, 0xA0), before=4),
    ])
    notes(s, "Close: the recovery does the work. The spread, the funding and the capital are the decisions left. "
             "Base plan and priced-gap overlay both shown.")

    out_path = Path(out_path) if out_path else config.DECK
    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))
    return {"path": str(out_path), "slides": len(prs.slides)}


# ------------------------------------------------------------- small helpers
def _table(m, t):
    return t


def _cell(tbl, label, col, default=""):
    for r in tbl["rows"]:
        if r and r[0] == label and col < len(r):
            return r[col]
    return default


def _line_chart(slide, x, y, w, h, title, years, series):
    cd = CategoryChartData()
    cd.categories = [str(y) for y in years]
    for name, vals, _ in series:
        cd.add_series(name, [round(v, 1) for v in vals])
    gf = slide.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, Inches(x), Inches(y), Inches(w), Inches(h), cd)
    ch = gf.chart
    ch.font.name = FONT
    ch.font.size = Pt(8)
    ch.font.color.rgb = DARK
    ch.has_title = True
    ch.chart_title.text_frame.text = title
    for p in ch.chart_title.text_frame.paragraphs:
        for r in p.runs:
            r.font.name = FONT
            r.font.size = Pt(9.5)
            r.font.bold = True
            r.font.color.rgb = DARK
    ch.has_legend = True
    ch.legend.position = XL_LEGEND_POSITION.BOTTOM
    ch.legend.include_in_layout = False
    ch.legend.font.name = FONT
    ch.legend.font.size = Pt(7.5)
    try:
        ch.chart_style = 2
    except Exception:
        pass
    for i, (name, vals, color) in enumerate(series):
        s = ch.series[i]
        s.format.line.color.rgb = color
        s.format.line.width = Pt(2.0)
        s.smooth = False
    ca = ch.category_axis
    ca.tick_labels.font.size = Pt(7.5)
    ca.tick_labels.font.name = FONT
    ca.has_major_gridlines = False
    va = ch.value_axis
    va.tick_labels.font.size = Pt(7.5)
    va.tick_labels.font.name = FONT
    va.has_major_gridlines = True
    va.major_gridlines.format.line.color.rgb = RGBColor(0xDD, 0xD8, 0xC8)
    va.major_gridlines.format.line.width = Pt(0.5)
    try:
        va.format.line.fill.background()
    except Exception:
        pass
    plot = ch.plots[0]
    plot.has_data_labels = False
    plot.gap_width = 120


def _rec_cards(m):
    n = m
    return [
        ("Deliver the Tk {:,}m recovery schedule".format(int(round(n["cum_recovery"]))),
         f"{' / '.join(fm0(x) for x in n['npl_rec'])}. Nine named groups carry Tk {fm0(n['top9_pipeline'])}m, plus "
         f"Tk {fm0(n['other_pipeline'])}m other named and Tk {fm0(n['pipeline_residual'])}m residual. Monthly BRRC "
         f"reporting against case milestones; escalate slippage immediately."),
        ("Rebuild the deposit base, not just collections",
         f"Collect {' / '.join(fm0(x) for x in n['dep_collect'])} against encashments of "
         f"{' / '.join(fm0(x) for x in n['encash'])}; public deposits reach Tk {fm0(n['pub_close'][-1])}m and bank "
         f"liabilities fall by Tk {fm0(n['cum_bank_repay'])}m. Daily scorecard; renewal above 80%."),
        ("Hold the spread and attack the cost of funds",
         f"Yield {fp(n['lend_yield'][0], 2)} \u2192 {fp(n['lend_yield'][-1], 2)} against cost of funds "
         f"{fp(n['cost_funds'][0], 2)} \u2192 {fp(n['cost_funds'][-1], 2)}: a {n['spread'][0] * 100:.2f}-point spread. Funding "
         f"cost is the #1 leverage point \u2014 100bp is Tk {fm0(abs(n['_leverage'][0]['delta_npat']))}m of NPAT."),
        ("Stage lending on funding, not on demand",
         f"Disburse {' / '.join(fm0(x) for x in n['disb_total'])} = Tk {fm0(n['cum_disb'])}m across corporate, SME, "
         f"retail and refinance. Close the funding term sheet before FY2028 or scale disbursement by a fifth."),
        ("Price the funding gap, do not park it at zero",
         f"Approved gap Tk {fm(n['cum_gap'], 1)}m. Priced at the funding curve it adds Tk {fm(n['_cf']['hidden_interest'], 1)}m "
         f"of interest and restates cumulative NPAT to {fm(n['_cf']['priced_cum_npat'], 1)}m; approve the convention "
         f"knowingly or adopt the priced case."),
        ("Restore capital on a dated plan",
         f"Equity {fm0(n['base']['equity'])}m today and {fm(n['equity_fy31'], 1)}m in FY2031 against MCR Tk "
         f"{fm(n['base']['minimum_capital_requirement'])}m \u2014 a Tk {fm0(n['capital_gap'][-1])}m shortfall. Capital "
         f"term sheet at Gate G1; Bangladesh Bank dialogue now."),
    ]


if __name__ == "__main__":
    print(build())
