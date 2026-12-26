# -*- coding: utf-8 -*-
"""Insert the market-context slides into D:\\blil\\Budget.pptx.

Adds three slides after the executive summary:
    03  The economy
    04  The banking system
    05  NBFIs and BLIL
and renumbers the page markers on every slide. Idempotent: an existing
"External context" set is removed first. A one-off backup is kept.

Run:  pythoncore-3.14\\python.exe _add_market_slides.py
"""

import os
import re
import shutil
import zipfile

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn, nsdecls

import _market_context as mc

DECK = r"D:\blil\Budget.pptx"
BACKUP = r"D:\blil\Budget_pre_market_context.pptx"

INK = RGBColor(0x26, 0x26, 0x26)
SLATE = RGBColor(0x4A, 0x53, 0x56)
AMBER = RGBColor(0xE6, 0xA0, 0x2E)
CREAM_L = RGBColor(0xF7, 0xF4, 0xEA)
SAND = RGBColor(0xD9, 0xD2, 0xBC)
RUST = RGBColor(0xBF, 0x6A, 0x3B)
GRAY = RGBColor(0x77, 0x77, 0x77)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BG = RGBColor(0xFB, 0xFA, 0xF5)
FOOT = RGBColor(0xB5, 0xB0, 0xA0)

SERIF = "Bookman Old Style"
L, W = 0.95, 11.43

prs = Presentation(DECK)
BLANK = prs.slide_layouts[6]


# ---------------------------------------------------------------------------
# drawing helpers (same conventions as _build_pptx.py)
# ---------------------------------------------------------------------------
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


def para(tf, text, size=12, color=INK, bold=False, italic=False,
         align=PP_ALIGN.LEFT, space_before=0, space_after=0, first=False, spacing=None):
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


def rect(slide, x, y, w, h, fill, line=None, shape=MSO_SHAPE.RECTANGLE, lw=0.75):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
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
            para(tf, ln, size=10.5, color=INK, first=(i == 0),
                 space_before=0 if i == 0 else 3)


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


def table(slide, x, y, col_w, rows, head_h=0.34, row_h=0.30, fs=9.5, hfs=9,
          aligns=None, fills=None, bold_rows=(), top_rules=(), head_fill=SLATE,
          bold_cols=(), col_fill=None):
    nrows, ncols = len(rows), len(rows[0])
    gf = slide.shapes.add_table(nrows, ncols, Inches(x), Inches(y),
                                Inches(sum(col_w)), Inches(head_h + row_h * (nrows - 1)))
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

    aligns = aligns or ["l"] + ["r"] * (ncols - 2) + ["l"]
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
            elif col_fill and ci in col_fill:
                fill = col_fill[ci]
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
                r.font.bold = ri in bold_rows or ci in bold_cols
                r.font.color.rgb = RUST if text.startswith("(") else INK

            if ri == 0:
                rules = {"L": (None, 0), "R": (None, 0), "T": (None, 0), "B": ("262626", 12700)}
            elif ri in top_rules:
                rules = {"L": (None, 0), "R": (None, 0), "T": ("4A5356", 9525), "B": ("4A5356", 9525)}
            else:
                rules = {"L": (None, 0), "R": (None, 0), "T": (None, 0), "B": ("D9D2BC", 6350)}
            _cell_border(cell, rules)
    return y + head_h + row_h * (nrows - 1)


def content_slide(title, kicker=None, number=3):
    s = prs.slides.add_slide(BLANK)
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
    tfu = txbox(s, L + W - 2.6, 1.38, 2.6, 0.3)
    para(tfu, "BDT million unless stated", size=8.5, color=GRAY,
         align=PP_ALIGN.RIGHT, first=True)

    tff = txbox(s, L, 7.05, 9.0, 0.28)
    para(tff, "Bay Leasing & Investment Limited  |  Five-Year Operating Budget FY2027\u2013FY2031  |  "
              "Standalone (non-consolidated)", size=8.5, color=FOOT, first=True)
    tfn = txbox(s, L + W - 0.9, 7.05, 0.9, 0.28)
    para(tfn, f"{number:02d}", size=8.5, color=FOOT, align=PP_ALIGN.RIGHT, first=True)
    return s


def fmt(v, f):
    if v is None:
        return "\u2013"
    if isinstance(v, str):
        return v
    if f == "pct1":
        return f"{v:,.1f}"
    if f == "pct2":
        return f"{v:,.2f}"
    if f == "num0":
        return f"{v:,.0f}"
    if f == "num1":
        return f"{v:,.1f}"
    if f == "num2":
        return f"{v:,.2f}"
    return str(v)


def note_rows(data, head):
    rows = [head]
    for row in data:
        rows.append([row[0]] + [fmt(v, row[-1]) for v in row[1:4]] + [row[4]])
    return rows


# ---------------------------------------------------------------------------
# find an earlier copy of these slides, so reruns do not duplicate.
# They are deleted only after the new ones are built: reusing their part
# names inside one session makes python-pptx write both copies.
# ---------------------------------------------------------------------------
def drop_slide(index):
    """Remove a slide and its relationship, so its part is not saved again."""
    sld_id_lst = prs.slides._sldIdLst
    sld_id = list(sld_id_lst)[index]
    prs.part.drop_rel(sld_id.get(qn("r:id")))
    sld_id_lst.remove(sld_id)


drop = []
for idx, s in enumerate(prs.slides):
    for sh in s.shapes:
        if sh.has_text_frame and sh.text_frame.text.strip().startswith("EXTERNAL CONTEXT"):
            drop.append(idx)
            break

start = 3  # the three new slides land after the executive summary

# ---------------------------------------------------------------------------
# 1. THE ECONOMY
# ---------------------------------------------------------------------------
kicker, title = mc.SLIDE_TITLES["economy"]
s = content_slide(title, kicker=kicker, number=start)
SHORT_NOTE = {
    "Real GDP growth": "BBS FY2026; ADB 3.7% / 4.0%",
    "Nominal GDP (Tk trillion)": "+11.0% nominal; deflator 6.6%",
    "Financial & insurance GVA (Tk bn)": "3.24% of GDP; +10.3% nominal",
    "Inflation - 12-month average": "FY2027 to Sep: 8.66%; ADB 9.0%",
    "Inflation - point-to-point": "Sep-26; food 7.22, non-food 9.30",
    "Exports / imports (US$ bn)": "Deficit US$26.9bn (FY2025: 20.1)",
    "Gross FX reserves (US$ bn)": "BPM6: 26.7 / 32.9 / 31.2",
    "Exchange rate (Tk per US$)": "Flat for two years",
}
rows = [["Indicator", "FY2024-25", "FY2025-26", "FY2026-27F", "Note"]]
for label, a, b, c_, note, f in mc.MACRO:
    rows.append([label, fmt(a, f), fmt(b, f), fmt(c_, f), SHORT_NOTE.get(label, note)])
table(s, L, 1.88, [3.35, 1.35, 1.35, 1.5, 3.88], rows,
      row_h=0.34, fs=9.5, aligns=["l", "r", "r", "r", "l"])
callout(s, 5.08, mc.SLIDE_CALLOUTS["economy"], h=1.5, title="What it means for the budget")
tf = txbox(s, L, 6.72, W, 0.24)
para(tf, "Source: Bangladesh Bank, Monthly Economic Trends, October 2026 (data to August 2026); "
         "ADB, Asian Development Outlook, September 2026; BBS provisional GDP.",
     size=7.5, color=GRAY, first=True)

# ---------------------------------------------------------------------------
# 2. THE BANKING SYSTEM
# ---------------------------------------------------------------------------
kicker, title = mc.SLIDE_TITLES["banks"]
s = content_slide(title, kicker=kicker, number=start + 1)
rows = note_rows(mc.BANKS[:-1], ["Metric", "June 2025", "June 2026", "August 2026", "Note"])
table(s, L, 1.88, [3.5, 1.3, 1.3, 1.55, 3.78], rows,
      row_h=0.34, fs=9.5, aligns=["l", "r", "r", "r", "l"])
callout(s, 5.08, mc.SLIDE_CALLOUTS["banks"], h=1.5, title="What it means for the budget")
tf = txbox(s, L, 6.72, W, 0.24)
para(tf, "Source: Bangladesh Bank, Monthly Economic Trends, October 2026, Table IA (money and "
         "banking) and Table IB; ratios calculated on table values.",
     size=7.5, color=GRAY, first=True)

# ---------------------------------------------------------------------------
# 3. NBFIs AND BLIL
# ---------------------------------------------------------------------------
kicker, title = mc.SLIDE_TITLES["nbfi"]
s = content_slide(title, kicker=kicker, number=start + 2)
rows = [["Metric", "Banks", "NBFIs", "BLIL FY2027", "Gap"]]
for label, banks, nbfis, blil, gap in mc.compare_rows():
    rows.append([label, banks, nbfis, blil, gap])
table(s, L, 1.88, [3.55, 1.2, 1.2, 1.6, 3.88], rows,
      row_h=0.44, fs=10.5, hfs=9.5, aligns=["l", "r", "r", "r", "l"],
      bold_cols=(3,), col_fill={3: CREAM_L})
callout(s, 5.02, mc.SLIDE_CALLOUTS["nbfi"], h=1.55, title="The gap, in three lines")
tf = txbox(s, L, 6.72, W, 0.24)
para(tf, "Sources: Bangladesh Bank, Monthly Economic Trends, October 2026 (August 2026 rates; "
         "29 deposit-taking NBFIs); BLIL budget model, FY2027.",
     size=7.5, color=GRAY, first=True)

# ---------------------------------------------------------------------------
# now drop the earlier copy, then move the new slides into place
# ---------------------------------------------------------------------------
for idx in sorted(drop, reverse=True):
    drop_slide(idx)

n_new = 3
ids = list(prs.slides._sldIdLst)
new_ids = ids[-n_new:]
for el in new_ids:
    prs.slides._sldIdLst.remove(el)
for k, el in enumerate(new_ids):
    prs.slides._sldIdLst.insert(2 + k, el)

# ---------------------------------------------------------------------------
# renumber the page markers
# ---------------------------------------------------------------------------
for i, s in enumerate(prs.slides):
    for sh in s.shapes:
        if not sh.has_text_frame:
            continue
        if not re.fullmatch(r"\d{2}", sh.text_frame.text.strip()):
            continue
        if sh.top < Inches(6.9) or sh.left < Inches(11.0):
            continue
        p = sh.text_frame.paragraphs[0]
        if not p.runs:
            continue
        p.runs[0].text = f"{i + 1:02d}"
        for extra in p.runs[1:]:
            extra.text = ""

if not os.path.exists(BACKUP):
    shutil.copy2(DECK, BACKUP)

prs.save(DECK)

# ---------------------------------------------------------------------------
# sanity check: reopen, count slides, look for duplicate zip entries
# ---------------------------------------------------------------------------
check = Presentation(DECK)
with zipfile.ZipFile(DECK) as z:
    names = z.namelist()
dup = sorted({n for n in names if names.count(n) > 1})
assert not dup, f"duplicate parts: {dup}"
print(f"saved {DECK}: {len(check.slides)} slides, {len(names)} parts "
      f"(backup: {os.path.basename(BACKUP)})")
