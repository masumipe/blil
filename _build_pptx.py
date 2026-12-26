# -*- coding: utf-8 -*-
"""Build D:\\blil\\Budget.pptx — BLIL 5-year budget deck (v5: recovery, waivers, lending growth)."""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
from pptx.chart.data import CategoryChartData
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn, nsdecls

import _model

M = _model.build()
Y = _model.YEARS
FYS = [str(y) for y in Y]
N = len(Y)

# palette (from template theme)
INK = RGBColor(0x26, 0x26, 0x26)
SLATE = RGBColor(0x4A, 0x53, 0x56)
AMBER = RGBColor(0xE6, 0xA0, 0x2E)
CREAM = RGBColor(0xE8, 0xE3, 0xCE)
CREAM_L = RGBColor(0xF7, 0xF4, 0xEA)
SAND = RGBColor(0xD9, 0xD2, 0xBC)
RUST = RGBColor(0xBF, 0x6A, 0x3B)
OLIVE = RGBColor(0x6E, 0x76, 0x55)
GRAY = RGBColor(0x77, 0x77, 0x77)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BG = RGBColor(0xFB, 0xFA, 0xF5)

SERIF = "Bookman Old Style"

prs = Presentation(r"D:\blil\BLIL_template.pptx")
BLANK = prs.slide_layouts[6]

SW = 13.333
L = 0.95
W = 11.43


def f(v, dec=1):
    if abs(v) < 0.05:
        return "\u2013"
    return f"{v:,.{dec}f}" if v >= 0 else f"({abs(v):,.{dec}f})"


def pct(v):
    s = f"{abs(v)*100:,.1f}%"
    return s if v >= 0 else f"({s})"


def txbox(slide, x, y, w, h, anchor=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    return tf


def para(tf, text, size=12, color=INK, bold=False, italic=False, align=PP_ALIGN.LEFT,
         space_before=0, space_after=0, first=False, spacing=None):
    p = tf.paragraphs[0] if first else tf.add_paragraph()
    p.alignment = align
    p.space_before = Pt(space_before)
    p.space_after = Pt(space_after)
    if spacing:
        p.line_spacing = spacing
    r = p.add_run()
    r.text = text
    r.font.size = Pt(size)
    r.font.name = SERIF
    r.font.bold = bold
    r.font.italic = italic
    r.font.color.rgb = color
    return p


def bullets(slide, x, y, w, h, items, size=12, color=INK, gap=7, bullet_color=AMBER):
    tf = txbox(slide, x, y, w, h)
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_before = Pt(0 if i == 0 else gap)
        p.line_spacing = 1.08
        b = p.add_run()
        b.text = "\u25aa  "
        b.font.size = Pt(size)
        b.font.name = SERIF
        b.font.color.rgb = bullet_color
        b.font.bold = True
        r = p.add_run()
        r.text = item
        r.font.size = Pt(size)
        r.font.name = SERIF
        r.font.color.rgb = color
    return tf


def rect(slide, x, y, w, h, fill, line=None, shape=MSO_SHAPE.RECTANGLE, lw=0.75):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        s.adjustments[0] = 0.07
    if fill is None:
        s.fill.background()
    else:
        s.fill.solid()
        s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(lw)
    s.shadow.inherit = False
    s.text_frame.word_wrap = True
    return s


SLIDE_NO = [1]


def content_slide(title, units=True, kicker=None):
    s = prs.slides.add_slide(BLANK)
    SLIDE_NO[0] += 1
    bg = s.background.fill
    bg.solid()
    bg.fore_color.rgb = BG

    ty = 0.50 if kicker else 0.58
    if kicker:
        tfk = txbox(s, L, 0.42, W, 0.3)
        para(tfk, kicker.upper(), size=9.5, color=AMBER, bold=True, first=True)
        ty = 0.68
    tf = txbox(s, L, ty, W - 1.6, 0.8)
    para(tf, title, size=24, color=INK, first=True, spacing=0.95)

    rect(s, L, 1.52, 0.85, 0.045, AMBER)
    if units:
        tfu = txbox(s, L + W - 2.6, 1.38, 2.6, 0.3)
        para(tfu, "BDT million unless stated", size=8.5, color=GRAY,
             align=PP_ALIGN.RIGHT, first=True)

    tff = txbox(s, L, 7.05, 9.0, 0.28)
    para(tff, "Bay Leasing & Investment Limited  |  Five-Year Operating Budget FY2027\u2013FY2031  |  Standalone (non-consolidated)",
         size=8.5, color=RGBColor(0xB5, 0xB0, 0xA0), first=True)
    tfn = txbox(s, L + W - 0.9, 7.05, 0.9, 0.28)
    para(tfn, f"{SLIDE_NO[0]:02d}", size=8.5, color=RGBColor(0xB5, 0xB0, 0xA0),
         align=PP_ALIGN.RIGHT, first=True)
    return s


def callout(slide, y, lines, h=0.95, title=None):
    box = rect(slide, L, y, W, h, CREAM_L)
    rect(slide, L, y, 0.075, h, AMBER)
    tf = box.text_frame
    tf.margin_left = Inches(0.28)
    tf.margin_right = Inches(0.2)
    tf.margin_top = Inches(0.1)
    tf.margin_bottom = Inches(0.06)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    if title:
        para(tf, title.upper(), size=9, color=AMBER, bold=True, first=True, space_after=3)
        for ln in lines:
            para(tf, ln, size=10.5, color=INK, space_before=2)
    else:
        for i, ln in enumerate(lines):
            para(tf, ln, size=10.5, color=INK, first=(i == 0), space_before=0 if i == 0 else 3)


def _cell_border(cell, rules):
    tcPr = cell._tc.get_or_add_tcPr()
    for e in ("L", "R", "T", "B"):
        tag = qn(f"a:ln{e}")
        for old in tcPr.findall(tag):
            tcPr.remove(old)
    for edge in ("B", "T", "R", "L"):
        if edge not in rules:
            continue
        color, w = rules[edge]
        if color is None:
            xml = f'<a:ln{edge} {nsdecls("a")} w="0"><a:noFill/></a:ln{edge}>'
        else:
            xml = (f'<a:ln{edge} {nsdecls("a")} w="{w}" cap="flat" cmpd="sng" algn="ctr">'
                   f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
                   f'<a:prstDash val="solid"/><a:round/></a:ln{edge}>')
        tcPr.insert(0, parse_xml(xml))


def table(slide, x, y, col_w, rows, head_h=0.34, row_h=0.275, fs=10, hfs=9.5,
          aligns=None, fills=None, bold_rows=(), top_rules=(), head_fill=SLATE):
    nrows, ncols = len(rows), len(rows[0])
    wsum = sum(col_w)
    gf = slide.shapes.add_table(nrows, ncols, Inches(x), Inches(y),
                                Inches(wsum), Inches(head_h + row_h * (nrows - 1)))
    t = gf.table
    t.first_row = False
    t.first_col = False
    t.horz_banding = False
    t.vert_banding = False
    for i, cw in enumerate(col_w):
        t.columns[i].width = Inches(cw)
    t.rows[0].height = Inches(head_h)
    for i in range(1, nrows):
        t.rows[i].height = Inches(row_h)

    aligns = aligns or ["l"] + ["r"] * (ncols - 1)
    fills = fills or {}
    for ri, row in enumerate(rows):
        for ci, val in enumerate(row):
            cell = t.cell(ri, ci)
            cell.margin_left = Inches(0.09 if ci else 0.04)
            cell.margin_right = Inches(0.09)
            cell.margin_top = Inches(0.02)
            cell.margin_bottom = Inches(0.02)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE

            if ri == 0:
                fill = head_fill
            elif ri in fills:
                fill = fills[ri]
            else:
                fill = WHITE if ri % 2 == 1 else CREAM_L
            cell.fill.solid()
            cell.fill.fore_color.rgb = fill

            text = str(val)
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = {"l": PP_ALIGN.LEFT, "r": PP_ALIGN.RIGHT, "c": PP_ALIGN.CENTER}[aligns[ci]]
            r = p.add_run()
            r.text = text
            r.font.name = SERIF
            r.font.size = Pt(hfs if ri == 0 else fs)
            if ri == 0:
                r.font.color.rgb = WHITE
                r.font.bold = True
            else:
                r.font.bold = ri in bold_rows
                r.font.color.rgb = RUST if text.startswith("(") else INK

            if ri == 0:
                rules = {"L": (None, 0), "R": (None, 0), "T": (None, 0), "B": ("262626", 12700)}
            elif ri in top_rules:
                rules = {"L": (None, 0), "R": (None, 0), "T": ("4A5356", 9525), "B": ("4A5356", 9525)}
            else:
                rules = {"L": (None, 0), "R": (None, 0), "T": (None, 0), "B": ("D9D2BC", 6350)}
            _cell_border(cell, rules)
    return y + head_h + row_h * (nrows - 1)


def year_header(first):
    return [first] + FYS


def set_run(r, text, size, color, bold=False, name=SERIF):
    r.text = text
    r.font.size = Pt(size)
    r.font.name = name
    r.font.bold = bold
    r.font.color.rgb = color
    return r


def style_chart(ch, title, fs=8, title_fs=10):
    ch.has_title = True
    ch.chart_title.text_frame.text = title
    for p in ch.chart_title.text_frame.paragraphs:
        for r in p.runs:
            r.font.size = Pt(title_fs)
            r.font.name = SERIF
            r.font.color.rgb = SLATE
    ch.font.size = Pt(fs)
    ch.font.name = SERIF


def axes_style(ch, val_fmt=None, val_max=None, val_min=None, cat_fs=8.5, val_fs=8):
    va = ch.value_axis
    va.has_major_gridlines = True
    va.major_gridlines.format.line.color.rgb = RGBColor(0xE4, 0xDF, 0xCF)
    va.major_gridlines.format.line.width = Pt(0.75)
    va.format.line.fill.background()
    va.tick_labels.font.size = Pt(val_fs)
    va.tick_labels.font.name = SERIF
    if val_fmt:
        va.tick_labels.number_format = val_fmt
        va.tick_labels.number_format_is_linked = False
    if val_max is not None:
        va.maximum_scale = val_max
    if val_min is not None:
        va.minimum_scale = val_min
    ca = ch.category_axis
    ca.format.line.color.rgb = SAND
    ca.format.line.width = Pt(0.75)
    ca.tick_labels.font.size = Pt(cat_fs)
    ca.tick_labels.font.name = SERIF


def series_fill(ser, color):
    ser.format.fill.solid()
    ser.format.fill.fore_color.rgb = color
    ser.format.line.fill.background()


def series_line(ser, color, width=2.5):
    ser.format.line.color.rgb = color
    ser.format.line.width = Pt(width)
    try:
        ser.marker.style = 8
        ser.marker.size = 7
        ser.marker.format.fill.solid()
        ser.marker.format.fill.fore_color.rgb = color
        ser.marker.format.line.color.rgb = color
    except Exception:
        pass


NOTES = [
    "Standalone (parent-only) budget, FY2027-FY2031. Base: 30-Sep-2026 accounts and Oct-2026 dashboards. Drivers per management: deposits 500/750/1,000/1,250/1,450 collected against 367/450/520/575/600 encashed; bank liabilities repaid 400/250/250/175/125; lending yield 14.00 -> 13.25; cost of funds 12.50 -> 11.50; other income 1.5% of disbursement; dividend 50-70.",
    "One message: the recovery carries the P&L. At a 1.5-point spread the lending book does not cover opex, so reported profit depends entirely on Tk 2,012m of provision releases - and the plan still needs Tk 2,336m of funding.",
    "Base: Tk 5,248m NPL (61.2%), provision Tk 5,223m (99.5% cover). Equity -Tk 3,293m; 9M-2026 loss Tk 168m; cost of funds 13.44%.",
    "Loan book: 8,570 -> 7,678 (FY27) -> 8,520 (FY31). Disbursement 750/1,500/2,000/2,500/3,000 (9,750 total) at 14.00/13.50/13.25%; NPL falls to 893 (10.5%) on 2,050 recovery + 1,000 waiver + 1,500 write-off.",
    "Deposits: collection 500/750/1,000/1,250/1,450 against encashments 367/450/520/575/600, so public deposits build Tk 2,438m to 5,087m. Bank liabilities are repaid Tk 1,200m (40% term deposits, 60% borrowings) with no new drawings. Total deposits 4,877 -> 6,859.",
    "Collections FY2027 Tk 1,550m: 600 NPL cash, 492 performing principal, 458 interest. NPL recovery is 39% of collection.",
    "Named pipeline: 10 accounts totalling 1,680m (Aman Cement 500, Padma 350, Shahin/China/Anisur 200, Fahami 150, Lucky Feed 150, Max 80, R R 75, Brothers 65, Furnitec 60, C&B 50) plus residual portfolio 370m = 2,050m. Write-offs: Mahabub Spinning; BLI Capital (subsidiary, memo only).",
    "Inflows: deposit collection 500-1,450m is the largest line and the fastest growing; interest received 458-883m; NPL cash 600-150m; performing principal 492-1,717m. No new borrowings or refinance draws.",
    "Outflows: disbursement 750-3,000m dominates; interest paid 962-995m is now the second line, because cost of funds is 12.5%; encashments 367-600m; bank liabilities 400-125m.",
    "Net cash: FY2027 draws Tk 628m of the Tk 679m securities portfolio; FY2028-31 needs 642/682/473/539m - Tk 2,336m in total. Cash holds the Tk 300m floor only because the gap is a requirement, not a source.",
    "P&L: one lending yield (14.00 -> 13.25) against cost of funds 12.50 -> 11.50. NII is negative every year (-531 to -118); NPAT 11/31/67/139/-38, cumulative +211. Releases of Tk 2,012m carry it; operating loss is Tk 1,726m.",
    "Shape: book shrinks 10% then grows 15% off the FY2028 trough; NPL ratio 61.2% -> 10.5%; performing book 3,436 -> 7,627; deposits grow 41% to 6,859.",
    "Scorecard. Equity reaches -Tk 3,081m; capital still needed. Coverage falls to 0.88x by FY2031 as waivers consume stock faster than new charging. Loan/deposit falls to 124%.",
    "Assumptions explicit: named pipeline, waiver schedule, 2% new NPL formation, 10/5/0/20/40 top-up charge, 1.5-point spread, Tk 2,336m funding requirement.",
    "Six actions: deliver the named pipeline, deploy 9.75bn of lending, close the 2.3bn gap, build the deposit engine, widen the 1.5-point spread, bring the capital plan forward.",
    "Sensitive to the spread and to funding. Each 100bp on the Tk 8.1bn funding base costs Tk 81m a year; each Tk 100m of recovery slipping removes Tk 100m of cash and Tk 99m of release.",
    "Close: the recovery is doing the work. The spread, the funding and the capital are the decisions left.",
]


# =====================================================================
# 1. TITLE
# =====================================================================
s1 = prs.slides[0]
for sh in s1.shapes:
    if sh.name == "Title 1":
        tf = sh.text_frame
        tf.paragraphs[0].runs[0].text = "Bay Leasing & Investment Limited"
        for r in tf.paragraphs[0].runs:
            r.font.size = Pt(31)
            r.font.color.rgb = INK
        tf.paragraphs[0].line_spacing = 1.0
    if sh.name == "Subtitle 2":
        tf = sh.text_frame
        tf.clear()
        for i, (txt, col) in enumerate([
            ("Five-Year Operating Budget", SLATE),
            ("FY2027 \u2013 FY2031  \u00b7  Standalone (non-consolidated)", AMBER),
            ("Recovery, waivers and lending growth", GRAY),
        ]):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            r = p.add_run()
            r.text = txt
            r.font.size = Pt(19 if i == 0 else 13 if i == 1 else 10.5)
            r.font.name = SERIF
            r.font.color.rgb = col

# =====================================================================
# 2. EXECUTIVE SUMMARY
# =====================================================================
s = content_slide("Executive summary: recovery carries the P&L",
                  units=False, kicker="At a glance")

tiles = [
    ("Lending yield FY2027", "14.0%", "falling to 13.25% by FY2029"),
    ("Cost of funds FY2027", "12.5%", "1.5-point spread"),
    ("NPL ratio FY2031", "10.5%", "from 61.2% today"),
    ("Net profit, 5-yr", "+211", "all of it provision release"),
    ("Funding to raise", "2,336", "FY2028-31, unfunded"),
]
tw, gap = 2.14, 0.17
for i, (lab, val, sub) in enumerate(tiles):
    x = L + i * (tw + gap)
    rect(s, x, 2.15, tw, 1.45, WHITE, line=SAND)
    rect(s, x, 2.15, tw, 0.055, AMBER if i != 4 else SLATE)
    tf = txbox(s, x + 0.16, 2.3, tw - 0.32, 1.15)
    para(tf, lab.upper(), size=7.8, color=GRAY, bold=True, first=True)
    para(tf, val, size=23, color=INK, space_before=4)
    para(tf, sub, size=8.2, color=SLATE, space_before=2)

bullets(s, L, 3.95, W, 2.1, [
    "The recovery is still the engine: Tk 2,050m of cash recovery plus Tk 1,000m of waivers and Tk 1,500m of write-offs take NPLs from Tk 5,248m to Tk 893m, releasing Tk 2,012m of provision to income.",
    "Lending runs 750 / 1,500 / 2,000 / 2,500 / 3,000 at 14.00% \u2192 13.25%, funded at 12.50% \u2192 11.50%. The 1.5-1.75 point spread does not cover Tk 106-134m of operating cost, so NII stays negative (\u2212531 \u2192 \u2212118).",
    "Deposits now grow properly: collection of 500 / 750 / 1,000 / 1,250 / 1,450 against encashments of 367 / 450 / 520 / 575 / 600 builds public deposits by Tk 2,438m to Tk 5,087m; Tk 1,200m of bank liabilities are repaid.",
    "Reported NPAT is +Tk 211m cumulative (11 / 31 / 67 / 139 / \u221238) \u2014 entirely the release; the operating loss is Tk 1,726m. Funding need is Tk 2,336m and equity still ends at \u2212Tk 3,081m.",
], size=10.2, gap=8)
band = rect(s, L, 6.2, W, 0.55, SLATE)
tfb = band.text_frame
tfb.margin_left = Inches(0.25); tfb.margin_right = Inches(0.25)
tfb.vertical_anchor = MSO_ANCHOR.MIDDLE
pb = tfb.paragraphs[0]; pb.alignment = PP_ALIGN.LEFT
set_run(pb.add_run(), "RECOMMENDATION   ", 9, AMBER, bold=True)
set_run(pb.add_run(), "Approve the budget with two conditions: fund the Tk 2.3bn gap and widen the 1.5-point spread.", 9.5, WHITE)

# =====================================================================
# 3. STARTING POSITION
# =====================================================================
s = content_slide("Where BLIL starts: an impaired book, negative equity", kicker="Base position \u00b7 30 September 2026")
rows_a = [["Balance sheet", "30-09-26"], ["Loans, leases & advances", "8,566.7"],
          ["Investments (mostly listed)", "677.6"], ["Balances with banks", "108.4"],
          ["Fixed assets", "748.0"], ["Other assets", "1,949.7"],
          ["Total assets", "12,050.4"], ["Deposits (public + bank)", "4,905.7"],
          ["Borrowings", "3,328.7"], ["Other liabilities (incl. provisions)", "7,108.8"],
          ["Shareholders' equity", "(3,292.7)"]]
table(s, L, 2.12, [3.55, 1.35], rows_a, row_h=0.285, fs=9.8,
      fills={6: CREAM, 10: CREAM}, bold_rows=(6, 10), top_rules=(7, 10))

rows_b = [["Profit & loss (9M-2026)", "Tk m"], ["Interest income", "246.7"],
          ["Interest expense", "(427.9)"], ["Net interest income", "(181.3)"],
          ["Other operating income*", "81.2"], ["Operating expenses", "(67.5)"],
          ["Net loss after tax", "(167.9)"]]
table(s, L + 5.35, 2.12, [3.6, 1.3], rows_b, row_h=0.315, fs=9.8,
      fills={3: CREAM, 6: CREAM}, bold_rows=(3, 6))

tfr = txbox(s, L + 5.35, 4.45, 6.1, 0.9)
para(tfr, "Ratios (annualised)", size=9, color=AMBER, bold=True, first=True)
para(tfr, "NIM  \u20132.09%   |   Cost of funds 13.44%   |   Loan / deposit 174.6%   |   ROA \u20131.38%",
     size=9.5, color=INK, space_before=3)

callout(s, 5.55, [
    "Provision stock Tk 5,223m covers the Tk 5,248m NPL ~99.5%. Recoveries release matched provision to income (Tk 2,012m over five years, non-cash); waivers and write-offs consume the stock without touching the P&L.",
    "*Includes a one-off Tk 80.0m fixed-asset sale gain; recurring other income is ~Tk 1.3m for the nine months.",
], h=1.05)

# =====================================================================
# 4. LOAN BUDGET
# =====================================================================
s = content_slide("Loan budget: shrink, resolve, then lend again", kicker="Loans, leases & advances")
rows = [year_header("BDT million")]
rows.append(["Opening gross loans"] + [f(v) for v in M["loan_open"]])
rows.append(["Add: fresh disbursement"] + [f(v) for v in M["disb_total"]])
rows.append(["Less: NPL cash recovery"] + [f(-v) for v in M["npl_rec"]])
rows.append(["Less: performing principal recovery"] + [f(-v) for v in M["perf_rec"]])
rows.append(["Less: NPL waiver"] + [f(-v) for v in M["waiver"]])
rows.append(["Less: NPL write-off"] + [f(-v) for v in M["writeoff"]])
rows.append(["Closing gross loans"] + [f(v) for v in M["loan_close"]])
rows.append(["NPL balance"] + [f(v) for v in M["npl"]])
rows.append(["NPL % of gross loans"] + [pct(v) for v in M["npl_pct"]])
rows.append(["Loan / deposit ratio"] + [pct(v) for v in M["loan_dep"]])
rows.append(["Book growth / (decline)"] + [pct(v) for v in M["book_move"]])
table(s, L, 2.12, [3.55, 1.57, 1.57, 1.57, 1.57, 1.57], rows, row_h=0.245, fs=9.3,
      fills={7: CREAM}, bold_rows=(7, 8))

callout(s, 5.22, [
    "Book: Tk 8,570m \u2192 Tk 7,678m (FY27) \u2192 Tk 8,520m (FY31). The first two years shrink the book; fresh lending then lifts it 15 per cent off the FY2028 trough.",
    "NPLs fall Tk 5,248m \u2192 Tk 893m (10.5% of book) on Tk 2,050m recovery + Tk 1,000m waiver + Tk 1,500m write-off. Provision cover falls to 0.88x by FY2031.",
], h=1.15)


# =====================================================================
# 5. DEPOSIT BUDGET
# =====================================================================
s = content_slide("Deposit budget: collection outruns encashment", kicker="Deposits & funding")
rows = [year_header("BDT million")]
rows.append(["Public deposits \u2013 opening"] + [f(v) for v in M["pub_open"]])
rows.append(["Add: fresh deposits collected"] + [f(v) for v in M["dep_collect"]])
rows.append(["Less: encashments"] + [f(-v) for v in M["encash"]])
rows.append(["Public deposits \u2013 closing"] + [f(v) for v in M["pub_close"]])
rows.append(["Bank liabilities \u2013 opening"] + [f(v) for v in M["bank_liab_open"]])
rows.append(["Less: bank liability repayment"] + [f(-v) for v in M["bank_liab_repay"]])
rows.append(["   of which: term deposits"] + [f(-v) for v in M["bt_repay"]])
rows.append(["   of which: borrowings"] + [f(-v) for v in M["bor_repay"]])
rows.append(["Bank liabilities \u2013 closing"] + [f(v) for v in M["bank_liab_close"]])
rows.append(["Total deposits \u2013 closing"] + [f(v) for v in M["dep_close"]])
rows.append(["Effective cost of funds"] + [pct(v) for v in M["cost_funds"]])
table(s, L, 2.05, [3.45, 1.6, 1.6, 1.6, 1.6, 1.6], rows, row_h=0.26, fs=9.5,
      fills={9: CREAM}, bold_rows=(9,))

callout(s, 5.3, [
    "Collection of 500 / 750 / 1,000 / 1,250 / 1,450 against encashments of 367 / 450 / 520 / 575 / 600 builds public deposits Tk 2,438m to Tk 5,087m \u2014 the first time the book grows on its own cash.",
    "Bank liabilities fall Tk 1,200m on the combined 400 / 250 / 250 / 175 / 125 schedule (40 per cent term deposits, 60 per cent borrowings, no new drawings). Cost of funds is 12.50% \u2192 11.50%.",
], h=1.05)


# =====================================================================
# 6. COLLECTION BUDGET
# =====================================================================
s = content_slide("Collection budget: recovery does the heavy lifting", kicker="Collections")
rows = [year_header("BDT million")]
rows.append(["Interest received (cash)"] + [f(v) for v in M["int_receipts"]])
rows.append(["Performing principal recovered"] + [f(v) for v in M["perf_rec"]])
rows.append(["NPL cash recovered"] + [f(v) for v in M["npl_rec"]])
rows.append(["Total loan collection"] + [f(v) for v in M["collection"]])
rows.append(["Collection as % of opening loans"] + [pct(v) for v in M["coll_pct"]])
rows.append(["Interest received / operating expenses"] + [f"{v:.1f}x" for v in M["int_cover_opex"]])
table(s, L, 2.12, [3.9, 1.5, 1.5, 1.5, 1.5, 1.5], rows, row_h=0.38, fs=10.5,
      fills={4: CREAM}, bold_rows=(4,))

callout(s, 5.05, [
    "Collection FY2027 is Tk 1,550m \u2014 Tk 600m NPL cash, Tk 492m performing principal and Tk 458m interest. NPL cash is 39 per cent of collections; waivers are not cash and sit outside this total.",
    "Recovery steps down 600 / 500 / 400 / 400 / 150 as the named accounts settle. The pipeline slide shows the 10 named borrowers behind the schedule.",
], h=1.05)


# =====================================================================
# 6b. NPL PIPELINE (named accounts)
# =====================================================================
s = content_slide("NPL recovery pipeline: the named accounts", kicker="NPL resolution")
rows = [["Borrower", "Tk m"]]
for name, amt in M["npl_rec_breakup"]:
    rows.append([name, f(amt)])
rows.append(["Named accounts (10)", f(M["npl_rec_breakup_total"])])
rows.append(["Residual portfolio", f(M["npl_residual"])])
rows.append(["Total cash recovery", f(sum(M["npl_rec"]))])
table(s, L, 1.95, [3.9, 1.3], rows, row_h=0.22, fs=9.0,
      fills={11: CREAM, 12: CREAM, 13: CREAM}, bold_rows=(11, 12, 13), top_rules=(11, 13))

rows = [["Waiver on NPL accounts"] + FYS]
rows.append(["Tk m"] + [f(v) for v in M["waiver"]])
rows.append(["Cumulative"] + [f(sum(M["waiver"][:i + 1])) for i in range(N)])
table(s, L + 5.5, 1.95, [2.55, 0.77, 0.77, 0.77, 0.77, 0.77], rows, row_h=0.3, fs=9.2)

b = rect(s, L + 5.5, 3.3, 5.85, 1.6, CREAM_L, line=SAND)
rect(s, L + 5.5, 3.3, 0.06, 1.6, AMBER)
tf = txbox(s, L + 5.72, 3.4, 5.5, 1.4)
para(tf, "WRITE-OFF \u2014 TK 300M A YEAR", size=8.5, color=AMBER, bold=True, first=True)
para(tf, "Mahabub Spinning: the annual Tk 300m written off against provision stock, no P&L charge.", size=9.2, color=INK, space_before=3, spacing=1.05)
para(tf, "BLI Capital: a subsidiary \u2014 outside the standalone loan book; memo item only.", size=9.2, color=INK, space_before=3, spacing=1.05)
para(tf, "Total Tk 1,500m over five years, consuming cover alongside the Tk 1,000m of waivers.", size=9.2, color=INK, space_before=3, spacing=1.05)

callout(s, 5.45, [
    "Named accounts are 82 per cent of planned cash recovery (Tk 1,680m of Tk 2,050m); the residual Tk 370m comes from the wider portfolio. Waivers (Tk 1,000m) cut the balance without cash and are charged to provision.",
    "Recoveries release ~99% of matched provision to income (Tk 2,012m over five years, non-cash). Waivers and write-offs consume stock, so cover falls from 0.995x to 0.88x by FY2031.",
], h=1.3)


# =====================================================================
# 7. CASH INFLOWS
# =====================================================================
s = content_slide("Cash inflow budget", kicker="Cash flow \u00b7 inflows")
rows = [year_header("BDT million")]
rows.append(["Interest received"] + [f(v) for v in M["int_receipts"]])
rows.append(["Performing principal recovered"] + [f(v) for v in M["perf_rec"]])
rows.append(["NPL cash recovered"] + [f(v) for v in M["npl_rec"]])
rows.append(["Fresh public deposits"] + [f(v) for v in M["dep_collect"]])
rows.append(["New borrowings"] + [f(v) for v in M["bor_new"]])
rows.append(["Other + investment income"] + [f(M["other_inc"][i] + M["inv_income"][i]) for i in range(N)])
rows.append(["Total cash inflows"] + [f(v) for v in M["total_in"]])
table(s, L, 2.12, [3.9, 1.5, 1.5, 1.5, 1.5, 1.5], rows, row_h=0.4, fs=10.5,
      fills={7: CREAM}, bold_rows=(7,))

callout(s, 5.5, [
    "Inflows: deposit collection 500-1,450m is the largest and fastest-growing line; interest received 458-883m; NPL cash 600-150m; performing principal 492-1,717m. No new borrowings or refinance draws.",
], h=0.95)


# =====================================================================
# 8. CASH OUTFLOWS
# =====================================================================
s = content_slide("Cash outflow budget", kicker="Cash flow \u00b7 outflows")
rows = [year_header("BDT million")]
rows.append(["Interest paid"] + [f(v) for v in M["int_paid"]])
rows.append(["Deposit encashments"] + [f(-v) for v in M["encash"]])
rows.append(["Bank liability repayment"] + [f(-v) for v in M["bank_liab_repay"]])
rows.append(["Loan disbursements"] + [f(-v) for v in M["disb_total"]])
rows.append(["Operating expenses"] + [f(-v) for v in M["opex"]])
rows.append(["Tax paid"] + [f(-v) for v in M["tax"]])
rows.append(["Total cash outflows"] + [f(-v) for v in M["total_out"]])
table(s, L, 2.12, [3.9, 1.5, 1.5, 1.5, 1.5, 1.5], rows, row_h=0.36, fs=10.5,
      fills={7: CREAM}, bold_rows=(7,))

callout(s, 5.5, [
    "Disbursement dominates and escalates: Tk 750m \u2192 3,000m (62 per cent of all outflows by FY2031).",
    "Interest paid is now the second line at Tk 962m \u2192 995m \u2014 12.5% on Tk 8.1bn of funding. Bank liabilities and encashments together take another Tk 767-725m.",
], h=0.95)


# =====================================================================
# 9. NET CASH & FUNDING BRIDGE
# =====================================================================
s = content_slide("Net cash: a Tk 2,336m funding requirement", kicker="Cash flow \u00b7 net position")
rows = [year_header("BDT million")]
rows.append(["Total cash inflows"] + [f(v) for v in M["total_in"]])
rows.append(["Total cash outflows"] + [f(-v) for v in M["total_out"]])
rows.append(["Net cash before funding"] + [f(v) for v in M["net_before"]])
rows.append(["Investment liquidation (to cash)"] + [f(v) for v in M["draws"]])
rows.append(["Funding requirement (to raise)"] + [f(v) for v in M["funding_req"]])
rows.append(["Closing cash & equivalents"] + [f(v) for v in M["cash_close"]])
table(s, L, 2.12, [3.9, 1.5, 1.5, 1.5, 1.5, 1.5], rows, row_h=0.38, fs=10.5,
      fills={5: SAND, 6: CREAM}, bold_rows=(5, 6))

callout(s, 5.5, [
    "FY2027 is bridged by the securities portfolio: Tk 628m of the Tk 679m is drawn, leaving Tk 50m. From FY2028 the plan needs Tk 642m / 682m / 473m / 539m \u2014 Tk 2,336m in total.",
    "Deposits now build to Tk 6,859m, but interest alone absorbs Tk 960-1,048m a year. Funding, not collection, is the constraint.",
], h=1.0)


# =====================================================================
# 10. P&L BUDGET
# =====================================================================
s = content_slide("Profit & loss budget: a 1.5-point spread", kicker="Earnings")
rows = [["BDT million"] + FYS + ["5-yr total"]]
def add_pnl(label, key, total=True, fmt=f):
    vals = M[key]
    row = [label] + [fmt(v) for v in vals]
    row.append(fmt(sum(vals)) if total else "\u2013")
    rows.append(row)

add_pnl("Interest income - legacy book", "int_legacy")
add_pnl("Interest income - new lending", "int_core")
add_pnl("Total interest income", "int_income")
add_pnl("Interest expense - deposits/borrow", "int_dep_bor")
add_pnl("Total interest expense", "int_expense")
add_pnl("Net interest income", "nii")
add_pnl("Other income (1.5% of disbursement)", "other_inc")
add_pnl("Dividend income", "inv_income")
add_pnl("Total operating income", "total_op_inc")
add_pnl("Operating expenses", "opex")
add_pnl("Operating profit", "op_profit")
add_pnl("Provision release / (charge)", "provision")
add_pnl("Profit before tax", "pbt")
add_pnl("Tax", "tax")
add_pnl("Net profit after tax", "npat")
rows.append(["Net interest margin"] + [pct(v) for v in M["nim"]] + ["\u2013"])
table(s, L, 1.95, [3.35, 1.42, 1.42, 1.42, 1.42, 1.42, 1.45], rows,
      head_h=0.30, row_h=0.215, fs=8.7, hfs=8.5,
      fills={3: CREAM, 5: CREAM, 6: CREAM, 9: CREAM, 15: CREAM},
      bold_rows=(3, 5, 6, 9, 11, 15))

callout(s, 6.1, [
    "NPAT is 11 / 31 / 67 / 139 / \u221238, cumulatively +Tk 211m \u2014 carried entirely by net provision release of Tk 1,937m (gross Tk 2,012m less Tk 75m of top-up). The operating loss is Tk 1,726m and NII is negative in every year.",
    "A yield of 14.00 per cent falling to 13.25 per cent against funding at 12.50 per cent falling to 11.50 per cent leaves a spread of just 1.5-1.75 points, which does not cover Tk 106-134m of opex. FY2031 turns negative as the net release falls to Tk 99m.",
], h=0.8)


# =====================================================================
# 11. TREND CHARTS
# =====================================================================
s = content_slide("The shape of the plan: recovery, lending, book", kicker="Trends")

cd = CategoryChartData()
cd.categories = ["2026A"] + FYS
cd.add_series("Loans", (M["base_loans"],) + tuple(M["loan_close"]))
cd.add_series("Performing", (M["base_perf"],) + tuple(M["perf_close"]))
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.9), Inches(1.95),
                        Inches(5.6), Inches(4.35), cd)
ch = gf.chart
ch.has_title = True
ch.chart_title.text_frame.text = "Loan book vs performing book (Tk m)"
for p in ch.chart_title.text_frame.paragraphs:
    for r in p.runs:
        r.font.size = Pt(10)
        r.font.name = SERIF
        r.font.color.rgb = SLATE
ch.has_legend = True
ch.legend.position = XL_LEGEND_POSITION.BOTTOM
ch.legend.include_in_layout = False
ch.legend.font.size = Pt(8.5)
ch.legend.font.name = SERIF
ch.font.size = Pt(8)
ch.font.name = SERIF
pl = ch.plots[0]
pl.gap_width = 45
pl.overlap = -8
for i, c in enumerate([SLATE, AMBER]):
    series_fill(ch.series[i], c)
va = ch.value_axis
va.has_major_gridlines = True
va.major_gridlines.format.line.color.rgb = RGBColor(0xE4, 0xDF, 0xCF)
va.major_gridlines.format.line.width = Pt(0.75)
va.format.line.fill.background()
va.tick_labels.font.size = Pt(8)
va.tick_labels.font.name = SERIF
ca = ch.category_axis
ca.format.line.color.rgb = SAND
ca.format.line.width = Pt(0.75)
ca.tick_labels.font.size = Pt(8.5)
ca.tick_labels.font.name = SERIF

cd2 = CategoryChartData()
cd2.categories = ["2026A"] + FYS
cd2.add_series("NPL ratio", (0.6123,) + tuple(M["npl_pct"]))
gf2 = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, Inches(6.75), Inches(1.95),
                         Inches(5.6), Inches(4.35), cd2)
ch2 = gf2.chart
ch2.has_title = True
ch2.chart_title.text_frame.text = "NPL ratio (% of gross loans)"
for p in ch2.chart_title.text_frame.paragraphs:
    for r in p.runs:
        r.font.size = Pt(10)
        r.font.name = SERIF
        r.font.color.rgb = SLATE
ch2.has_legend = False
ch2.font.size = Pt(8)
ch2.font.name = SERIF
pl2 = ch2.plots[0]
pl2.has_data_labels = True
dl2 = pl2.data_labels
dl2.number_format = "0.0%"
dl2.number_format_is_linked = False
dl2.font.size = Pt(8.5)
dl2.font.name = SERIF
dl2.position = XL_LABEL_POSITION.ABOVE
series_line(ch2.series[0], RUST)

va2 = ch2.value_axis
va2.has_major_gridlines = True
va2.major_gridlines.format.line.color.rgb = RGBColor(0xE4, 0xDF, 0xCF)
va2.major_gridlines.format.line.width = Pt(0.75)
va2.format.line.fill.background()
va2.tick_labels.font.size = Pt(8)
va2.tick_labels.font.name = SERIF
va2.tick_labels.number_format = "0%"
va2.tick_labels.number_format_is_linked = False
va2.minimum_scale = 0.0
va2.maximum_scale = 0.7
va2.major_unit = 0.1
ca2 = ch2.category_axis
ca2.format.line.color.rgb = SAND
ca2.format.line.width = Pt(0.75)
ca2.tick_labels.font.size = Pt(8.5)
ca2.tick_labels.font.name = SERIF


# =====================================================================
# 12. FIVE-YEAR SUMMARY
# =====================================================================
s = content_slide("Five-year summary", kicker="Scorecard")
rows = [["BDT million"] + FYS + ["5-yr total"]]
def total_row(label, vals, fmt=f, total=True):
    return [label] + [fmt(v) for v in vals] + ([fmt(sum(vals))] if total else ["\u2013"])

rows.append(total_row("Loan closing balance", M["loan_close"], total=False))
rows.append(total_row("Performing closing balance", M["perf_close"], total=False))
rows.append(total_row("Deposit closing balance", M["dep_close"], total=False))
rows.append(total_row("Total loan collection", M["collection"]))
rows.append(total_row("Total cash inflow", M["total_in"]))
rows.append(total_row("Total cash outflow", M["total_out"]))
rows.append(total_row("Funding requirement (to raise)", M["funding_req"]))
rows.append(total_row("Net profit after tax", M["npat"]))
rows.append(total_row("Closing cash", M["cash_close"], total=False))
rows.append([f"NPL %"] + [pct(v) for v in M["npl_pct"]] + ["\u2013"])
rows.append([f"Loan / deposit %"] + [pct(v) for v in M["loan_dep"]] + ["\u2013"])
table(s, L, 2.1, [3.35, 1.42, 1.42, 1.42, 1.42, 1.42, 1.45], rows,
      head_h=0.34, row_h=0.245, fs=9.4,
      fills={3: CREAM, 6: CREAM, 7: CREAM}, bold_rows=(3, 5, 6, 7))

callout(s, 5.22, [
    "Cumulative 5-year NPAT is +Tk 211m and four of five years are positive \u2014 but the operating result is \u2212Tk 1,726m and the reported profit is net provision release of Tk 1,937m.",
    "Position improved, not restored: equity \u2212Tk 3,081m, loan/deposit 124%, and Tk 2,336m of the lending plan unfunded.",
], h=1.0)


# =====================================================================
# 13. ASSUMPTIONS
# =====================================================================
s = content_slide("Budget assumptions", kicker="Basis of preparation")
rows = [["Driver", "Assumption FY2027 \u2192 FY2031", "Basis"]]
A = [
    ("Deposit collection", "500 / 750 / 1,000 / 1,250 / 1,450 (cum Tk 4,950m)", "50-member team (41 new); salary +12% p.a."),
    ("Deposit encashments", "367 / 450 / 520 / 575 / 600", "User driver. Net public build 133 / 300 / 480 / 675 / 850 = Tk 2,438m"),
    ("Bank liabilities", "Repay 400 / 250 / 250 / 175 / 125 (cum Tk 1,200m)", "User driver. 40% term deposits, 60% borrowings; no new drawings"),
    ("Lending yield", "14.00 \u2192 13.50 \u2192 13.25 \u2192 13.25 \u2192 13.25%", "User driver. One blended yield on the whole performing book"),
    ("Effective cost of funds", "12.50 \u2192 12.00 \u2192 11.50 \u2192 11.50 \u2192 11.50%", "User driver. On total deposits + borrowings; spread only 1.50-1.75 points"),
    ("Loan disbursement", "750 / 1,500 / 2,000 / 2,500 / 3,000 (cum Tk 9,750m)", "Legacy amortises 12%, new lending 25%; no scheme"),
    ("NPL recovery", "600 / 500 / 400 / 400 / 150 (cum Tk 2,050m)", "User driver. Named pipeline Tk 1,680m (10 accounts) + residual Tk 370m"),
    ("NPL waiver", "250 / 250 / 200 / 200 / 100 (cum Tk 1,000m)", "User driver. Settlement forgiveness charged to provision; no cash, no P&L"),
    ("NPL write-off", "Tk 300m a year from 2027 (cum Tk 1,500m)", "Mahabub Spinning; BLI Capital outside standalone scope (memo)"),
    ("Other income", "1.50% of fresh disbursement (Tk 11.3 \u2192 45.0m)", "User driver. Replaces 0.4% of average performing book"),
    ("Dividend income", "50 / 55 / 60 / 65 / 70", "User driver. Replaces Tk 5-7m treasury income"),
    ("Operating expenses", "Tk 94.5 \u2192 Tk 114.9m + team cost (12.0 \u2192 18.9m)", "9M-2026 annualised + inflation + user-specified team"),
    ("Provision release on recovery", "Recovery \u00d7 opening cover: 597 / 497 / 394 / 385 / 139 \u2192 Tk 2,012m", "User instruction. Non-cash; stock also falls on waiver and write-off"),
    ("Provision top-up charge", "Charge 10 / 5 / 0 / 20 / 40 to the provision stock", "Conservative cover on 2% new NPL formation; cover 0.88x by FY2031"),
    ("Funding requirement", "Nil / 642 / 682 / 473 / 539 (cum Tk 2,336m)", "No refinance. Securities cover FY2027 only; the rest must be raised"),
    ("Cash floor", "Tk 300m (up from Tk 146m)", "Deposit-shock buffer; held in every year"),
    ("Tax", "Nil - carried-forward losses > Tk 3.2bn", "Loss accrual exceeds budgeted profit"),
]
for a, b, c in A:
    rows.append([a, b, c])
table(s, L, 1.95, [2.1, 5.35, 3.95], rows, head_h=0.30, row_h=0.185, fs=7.5, hfs=8.2,
      aligns=["l", "l", "l"])


# =====================================================================
# 14. RECOMMENDATIONS
# =====================================================================
s = content_slide("What management must execute", kicker="Recommendations", units=False)
recs = [
    ("01", "Deliver the Tk 2,050m recovery schedule",
     "Tk 600m in 2027, Tk 500m in 2028, then Tk 400 / 400 / 150m. Ten named accounts carry Tk 1,680m \u2014 Aman Cement 500 and Padma 350 lead. Monthly Board reporting against the pipeline."),
    ("02", "Deploy Tk 9.75bn of new lending",
     "750 / 1,500 / 2,000 / 2,500 / 3,000 at 14.00% \u2192 13.25%. Stage-gate each year's book on funding availability, not on demand."),
    ("03", "Close the Tk 2,336m funding gap",
     "Raise term debt or subordinated funding before FY2028, or scale disbursement by a third. The securities portfolio covers FY2027 only."),
    ("04", "Build the deposit engine to Tk 1,450m",
     "Collection of 500 / 750 / 1,000 / 1,250 / 1,450 against encashments capped at 600. Hire and train 41 staff; daily scorecard; renewal above 80%."),
    ("05", "Widen the 1.5-point spread",
     "The 12.50% cost of funds against a 13.25-14.00% yield leaves nothing for opex. Reprice the book and the deposit base by 200bp within two years."),
    ("06", "Bring the capital plan forward by 12 months",
     "Equity is \u2212Tk 3,293m today and reaches \u2212Tk 3,081m by FY2031. A capital raise remains required regardless of the operating result."),
]
bw, bh, gx, gy = 5.55, 0.98, 0.32, 0.29
for i, (num, head, body) in enumerate(recs):
    cx = L + (i % 2) * (bw + gx)
    cy = 2.05 + (i // 2) * (bh + gy)
    b = rect(s, cx, cy, bw, bh, CREAM_L, line=SAND)
    rect(s, cx, cy, 0.06, bh, AMBER)
    tf = txbox(s, cx + 0.26, cy + 0.11, bw - 0.45, bh - 0.18)
    p = tf.paragraphs[0]
    set_run(p.add_run(), num + "   ", 10.5, AMBER, bold=True)
    set_run(p.add_run(), head, 10.5, INK, bold=True)
    para(tf, body, size=8.6, color=RGBColor(0x44, 0x44, 0x44), space_before=2.5, spacing=1.02)


# =====================================================================
# 15. RISKS & SENSITIVITIES
# =====================================================================
s = content_slide("Risks and sensitivities", kicker="What could break the plan")
rows = [["Risk", "Impact", "Mitigation"]]
R = [
    ("Spread does not widen", "+100bp on Tk 8.1bn of funding costs Tk 81m a year; NII stays negative and FY2031 loss deepens",
     "Reprice the book above 14% and the deposit base below 11%; reprice on renewal, not on new business only"),
    ("FY2028-29 funding not raised", "Tk 1,323m of the plan unfunded; disbursement cannot proceed and the book stalls",
     "Term sheet before the FY2028 budget; fallback is to scale disbursement to deposit growth"),
    ("Recovery slips by 3 months", "Tk 150m less cash in 2027; the portfolio draw accelerates and Tk 149m of release is deferred",
     "Dedicated settlement authority; early-sign fee; weekly collection meetings"),
    ("Encashments exceed plan", "Each Tk 100m above the 600m ceiling removes Tk 100m of funding one-for-one",
     "Maturity laddering; renewal pricing; cap early encashment"),
    ("Further provisioning required", "A 10% uplift on NPL = Tk 240-410m; extends the funding gap one-for-one",
     "Complete the provision review before funding is contracted"),
    ("Regulatory action (capital shortfall)", "Restrictions on lending and deposit-taking; plan moot",
     "Engage Bangladesh Bank early with this plan + a dated capital-raising commitment"),
]
for r in R:
    rows.append(list(r))
table(s, L, 2.0, [2.85, 4.5, 4.1], rows, head_h=0.30, row_h=0.52, fs=8.6, hfs=8.6,
      aligns=["l", "l", "l"])

callout(s, 5.95, [
    "The plan is most sensitive to the spread and to funding: 100bp on Tk 8.1bn costs Tk 81m a year, and an unfunded disbursement plan breaks the Tk 300m floor from FY2028.",
], h=0.5)


# =====================================================================
# 16. CLOSING
# =====================================================================
sldIdLst = prs.slides._sldIdLst
ids = list(sldIdLst)
sldIdLst.remove(ids[1])
sldIdLst.append(ids[1])

s2 = prs.slides[-1]
for sh in s2.shapes:
    if sh.name == "Title 1":
        tf = sh.text_frame
        tf.clear()
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        r = p.add_run()
        r.text = ("\u201cThe recovery carries the P&L. The spread, the funding and "
                  "the capital are the decisions that remain.\u201d")
        r.font.size = Pt(24)
        r.font.name = SERIF
        r.font.color.rgb = WHITE
        p.line_spacing = 1.1
    if sh.name == "Subtitle 2":
        tf = sh.text_frame
        tf.clear()
        for i, (txt, col) in enumerate([
            ("Five-Year Operating Budget  \u00b7  FY2027\u2013FY2031", WHITE),
            ("Bay Leasing & Investment Limited  \u00b7  standalone (non-consolidated)", AMBER),
        ]):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            r = p.add_run()
            r.text = txt
            r.font.size = Pt(12.5)
            r.font.name = SERIF
            r.font.color.rgb = col


# =====================================================================
# speaker notes + properties
# =====================================================================
for i, txt in enumerate(NOTES):
    if i < len(prs.slides):
        prs.slides[i].notes_slide.notes_text_frame.text = txt

cp = prs.core_properties
cp.title = "Bay Leasing & Investment Limited - Five-Year Operating Budget FY2027-FY2031"
cp.subject = "Standalone loan, deposit, collection and cash flow budget (14% yield, 12.5% cost, NPL recovery)"
cp.author = "Bay Leasing & Investment Limited"
cp.comments = "Indicative management budget, 30-Sep-2026 standalone accounts; deposits 500-1,450 vs encashments 367-600, cost of funds 12.5% -> 11.5%, lending 14% -> 13.25%, NPL recovery releases provision to income."
cp.keywords = "BLIL; budget; FY2027-FY2031; standalone; NPL; spread; cash flow"

prs.save(r"D:\blil\Budget.pptx")
print("saved", len(prs.slides), "slides")
