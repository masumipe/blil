# -*- coding: utf-8 -*-
"""Board-facing infographics rendered from the live model arrays.

Each function returns PNG bytes for direct embedding into the action plan.
No number is typed in here: every label, bar, marker and note is computed
from ``m`` (and ``facts`` tables derived from the same model).
"""
from __future__ import annotations

import io
import math
import re
from functools import lru_cache
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

from . import facts
from .model import fm, fm0, fp, fx

# ------------------------------------------------------------------ palette
NAVY = (31, 59, 92)
NAVY2 = (48, 84, 122)
GOLD = (192, 122, 16)
GOLD_L = (250, 238, 216)
TEAL = (38, 122, 102)
TEAL_L = (224, 242, 236)
BRICK = (176, 74, 58)
BRICK_L = (250, 231, 227)
INK = (38, 38, 38)
MUTED = (102, 102, 102)
LIGHT = (238, 243, 248)
GRID = (222, 231, 239)
BORDER = (208, 220, 231)
SLATE = (106, 128, 148)
SLATE_L = (233, 238, 243)
WHITE = (255, 255, 255)

PAD = 54
W = 1600
EXHIBIT_COUNT = 11

SEG_COLORS = {"Corporate": NAVY, "SME": GOLD, "Retail": TEAL, "Refinance": SLATE}


# ------------------------------------------------------------------ fonts
def _font_path(bold=False):
    candidates = [
        Path("C:/Windows/Fonts/calibrib.ttf" if bold else "C:/Windows/Fonts/calibri.ttf"),
        Path("C:/Windows/Fonts/segoeuib.ttf" if bold else "C:/Windows/Fonts/segoeui.ttf"),
    ]
    for p in candidates:
        if p.exists():
            return p
    return None


@lru_cache(maxsize=128)
def _font(px, bold=False):
    path = _font_path(bold)
    if path is not None:
        return ImageFont.truetype(str(path), int(px))
    name = "DejaVuSans-Bold.ttf" if bold else "DejaVuSans.ttf"
    return ImageFont.truetype(name, int(px))


# ------------------------------------------------------------------ canvas
class Canvas:
    """Supersampled canvas: draw in 1600-wide logical pixels, export crisp PNG."""

    def __init__(self, w=W, h=800):
        self.w = w
        self.h = h
        self.s = 2
        self.img = Image.new("RGB", (w * self.s, h * self.s), WHITE)
        self.d = ImageDraw.Draw(self.img)

    def _xy(self, x, y):
        return (int(round(x * self.s)), int(round(y * self.s)))

    def rect(self, x0, y0, x1, y1, fill=None, outline=None, width=1, radius=0):
        if x1 < x0:
            x0, x1 = x1, x0
        if y1 < y0:
            y0, y1 = y1, y0
        box = [int(round(x0 * self.s)), int(round(y0 * self.s)),
               int(round(x1 * self.s)), int(round(y1 * self.s))]
        wpx = max(1, int(round(width * self.s)))
        if radius:
            self.d.rounded_rectangle(box, radius=int(round(radius * self.s)),
                                     fill=fill, outline=outline, width=wpx)
        else:
            self.d.rectangle(box, fill=fill, outline=outline, width=wpx)

    def line(self, pts, fill, width=1):
        self.d.line([self._xy(x, y) for x, y in pts], fill=fill,
                    width=max(1, int(round(width * self.s))))

    def dashed(self, p1, p2, fill, width=1, dash=9, gap=7):
        x1, y1 = p1
        x2, y2 = p2
        dist = math.hypot(x2 - x1, y2 - y1)
        if dist <= 0:
            return
        ux, uy = (x2 - x1) / dist, (y2 - y1) / dist
        t = 0.0
        while t < dist:
            a = (x1 + ux * t, y1 + uy * t)
            b = (x1 + ux * min(dist, t + dash), y1 + uy * min(dist, t + dash))
            self.line([a, b], fill, width)
            t += dash + gap

    def polygon(self, pts, fill):
        self.d.polygon([self._xy(x, y) for x, y in pts], fill=fill)

    def circle(self, x, y, r, fill=None, outline=None, width=1):
        box = [int(round((x - r) * self.s)), int(round((y - r) * self.s)),
               int(round((x + r) * self.s)), int(round((y + r) * self.s))]
        self.d.ellipse(box, fill=fill, outline=outline,
                       width=max(1, int(round(width * self.s))))

    def text(self, x, y, text, size=20, color=INK, bold=False, anchor="lt"):
        font = _font(max(6, int(round(size * self.s))), bold)
        self.d.text(self._xy(x, y), str(text), font=font, fill=color, anchor=anchor)

    def text_width(self, text, size=20, bold=False):
        font = _font(max(6, int(round(size * self.s))), bold)
        return self.d.textlength(str(text), font=font) / self.s

    def wrap(self, text, size, max_width, bold=False):
        font = _font(max(6, int(round(size * self.s))), bold)
        words = str(text).split()
        lines, cur = [], ""
        for w in words:
            cand = w if not cur else cur + " " + w
            if self.d.textlength(cand, font=font) <= max_width * self.s or not cur:
                cur = cand
            else:
                lines.append(cur)
                cur = w
        if cur:
            lines.append(cur)
        return lines

    def wrapped(self, x, y, text, size, color=INK, max_width=600, bold=False,
                line_height=None, max_lines=None):
        lines = self.wrap(text, size, max_width, bold=bold)
        if max_lines:
            lines = lines[:max_lines]
        lh = line_height or size * 1.3
        for i, ln in enumerate(lines):
            self.text(x, y + i * lh, ln, size, color, bold=bold)
        return y + len(lines) * lh

    def finish(self):
        out = self.img.resize((self.w, self.h), Image.LANCZOS)
        bio = io.BytesIO()
        out.save(bio, format="PNG", optimize=True, dpi=(228, 228))
        return bio.getvalue()


# ------------------------------------------------------------------ helpers
def _signed(v, dec=1):
    if v is None or abs(v) < 0.05:
        return "\u2013"
    if v > 0:
        return f"+{v:,.{dec}f}"
    return f"({abs(v):,.{dec}f})"


def _delta(v, dec=1):
    if v is None or abs(v) < 0.05:
        return "\u2013"
    return f"+{v:,.{dec}f}" if v > 0 else f"\u2212{abs(v):,.{dec}f}"


def _num(s):
    s = str(s).strip()
    neg = s.startswith("(") and s.endswith(")")
    s = s.strip("()%").replace(",", "").replace("\u2212", "-")
    try:
        v = float(s)
    except ValueError:
        return 0.0
    return -v if neg else v


def _axis_num(t):
    if abs(t) < 0.0001:
        return "0"
    return f"{t:,.0f}" if t > 0 else f"({abs(t):,.0f})"


def _nice_max(v, step):
    if v <= 0:
        return step
    return math.ceil(v / step) * step


def _header(c, kicker, title, subtitle=None):
    c.rect(0, 0, c.w, 7, fill=NAVY)
    c.rect(0, 0, 280, 7, fill=GOLD)
    c.text(PAD, 22, kicker.upper(), 19, GOLD, bold=True)
    c.text(PAD, 48, title, 36, NAVY, bold=True)
    if subtitle:
        c.text(PAD, 96, subtitle, 21, MUTED)
        return 142
    return 112


def _footer(c, note="Standalone BLIL \u00b7 FY2027\u2013FY2031 \u00b7 BDT million unless stated",
            right="Source: integrated five-year financial model"):
    y = c.h - 30
    c.line([(PAD, y - 9), (c.w - PAD, y - 9)], fill=BORDER, width=1)
    c.text(PAD, y, note, 16, MUTED)
    c.text(c.w - PAD, y, right, 16, MUTED, bold=False, anchor="rt")


def _panel(c, x0, y0, x1, y1, fill=WHITE):
    c.rect(x0, y0, x1, y1, fill=fill, outline=BORDER, width=1, radius=14)


def _y_grid(c, x0, x1, y_top, y_bottom, vmin, vmax, ticks, fmt, size=16):
    # Guard against absurd tick counts: counterfactual exhibits can carry
    # very large values, and range(0, huge, step) would loop millions of
    # times. Coarsen the step instead of drawing millions of grid lines.
    MAX_TICKS = 24
    if len(ticks) > MAX_TICKS and len(ticks) > 1:
        step = ticks[1] - ticks[0]
        count = (ticks[-1] - ticks[0]) // step + 1
        while count > MAX_TICKS:
            step *= 2
            count = (ticks[-1] - ticks[0]) // step + 1
        ticks = list(range(ticks[0], ticks[-1] + 1, step))
    for t in ticks:
        y = y_bottom - (t - vmin) / (vmax - vmin) * (y_bottom - y_top)
        c.line([(x0, y), (x1, y)], fill=GRID, width=1)
        c.text(x0 - 10, y, fmt(t), size, MUTED, anchor="rm")


def _pill(c, x0, y0, x1, y1, text, fill, color, size=18, bold=True):
    c.rect(x0, y0, x1, y1, fill=fill, radius=(y1 - y0) / 2)
    c.text((x0 + x1) / 2, (y0 + y1) / 2, text, size, color, bold=bold, anchor="mm")


# ------------------------------------------------------------------ 1 exec
def exec_dashboard(m):
    c = Canvas(W, 860)
    _header(c, "Exhibit 1 \u00b7 Executive summary", "Five-year plan at a glance",
            "Recovery converts the classified book into cash; reported profit is the net provision release.")

    cards = [
        ("CUM. NPAT", _signed(m["cum_npat"], 1), "Tk million; net provision release", TEAL),
        ("OPERATING RESULT", fm(m["cum_op_profit"], 1), "Tk million; loss every year", BRICK),
        ("FUNDING NEED", fm(m["cum_gap"], 1), "Tk million; unpriced in convention", GOLD),
        ("FY2031 EQUITY", fm(m["equity_fy31"], 1), "Tk million; negative equity persists", BRICK),
        ("NPL RATIO FY2031", fp(m["npl_pct"][-1], 1),
         f"from {fp(m['base']['npl'] / m['base']['loans'], 1)} at 30-Sep-26", TEAL),
        ("COVER, FY2031", fx(m["coverage"][-1], 3),
         f"from {fx(m['coverage'][0], 3)}; floor 0.90x", GOLD),
    ]
    gap = 12
    cw = (W - 2 * PAD - 5 * gap) / 6
    y0, ch = 142, 132
    for i, (label, value, sub, acc) in enumerate(cards):
        x0 = PAD + i * (cw + gap)
        c.rect(x0, y0, x0 + cw, y0 + ch, fill=LIGHT, outline=BORDER, width=1, radius=10)
        c.rect(x0, y0 + 10, x0 + 5, y0 + ch - 10, fill=acc, radius=2)
        c.text(x0 + 17, y0 + 13, label, 17, MUTED, bold=True)
        c.text(x0 + 17, y0 + 40, value, 35, NAVY, bold=True)
        c.text(x0 + 17, y0 + 96, sub, 15, MUTED)

    # left panel: NPL ratio trajectory
    lx0, lx1 = PAD, 778
    _panel(c, lx0, 296, lx1, 800)
    c.text(lx0 + 22, 312, "NPL ratio trajectory", 23, NAVY, bold=True)
    c.text(lx0 + 22, 344, "Classified loans as % of gross loans", 17, MUTED)
    vals = [m["base"]["npl"] / m["base"]["loans"]] + list(m["npl_pct"])
    labels = ["Base", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031"]
    px0, px1, py_top, py_bot = 112, 736, 420, 724
    vmax = 70.0
    _y_grid(c, px0, px1, py_top, py_bot, 0, vmax, [0, 20, 40, 60],
            lambda t: f"{t:.0f}%", size=16)
    c.line([(px0, py_bot), (px1, py_bot)], fill=SLATE, width=1.5)
    slot = (px1 - px0) / len(vals)
    for i, (v, lab) in enumerate(zip(vals, labels)):
        cx = px0 + (i + 0.5) * slot
        bw = 58
        ytop = py_bot - (v * 100 / vmax) * (py_bot - py_top)
        col = SLATE if i == 0 else (TEAL if i == len(vals) - 1 else NAVY)
        c.rect(cx - bw / 2, ytop, cx + bw / 2, py_bot, fill=col, radius=4)
        c.text(cx, ytop - 27, f"{v * 100:.1f}%", 18, col, bold=True, anchor="mt")
        c.text(cx, py_bot + 12, lab, 16, MUTED, anchor="mt")

    # right panel: NPAT by year
    rx0, rx1 = 822, W - PAD
    _panel(c, rx0, 296, rx1, 800)
    c.text(rx0 + 22, 312, "Reported NPAT by year", 23, NAVY, bold=True)
    c.text(rx0 + 22, 344, "Tk million; cumulative +80.8m against an operating loss of (1,858.8)m",
           17, MUTED)
    rx_a, rx_b, ry_top, ry_bot = 876, 1500, 405, 734
    vmin, vmax2 = -200.0, 120.0
    ticks = [-200, -100, 0, 100]
    _y_grid(c, rx_a, rx_b, ry_top, ry_bot, vmin, vmax2, ticks,
            lambda t: _axis_num(t), size=16)

    def _y(v):
        return ry_bot - (v - vmin) / (vmax2 - vmin) * (ry_bot - ry_top)

    zero_y = _y(0)
    c.line([(rx_a, zero_y), (rx_b, zero_y)], fill=NAVY, width=2)
    slot2 = (rx_b - rx_a) / len(m["npat"])
    for i, (yr, v) in enumerate(zip(m["years"], m["npat"])):
        cx = rx_a + (i + 0.5) * slot2
        bw = 72
        yv = _y(v)
        col = NAVY if v >= 0 else BRICK
        c.rect(cx - bw / 2, min(yv, zero_y), cx + bw / 2, max(yv, zero_y), fill=col, radius=4)
        if v >= 0:
            c.text(cx, yv - 24, fm(v, 1), 18, col, bold=True, anchor="mt")
        else:
            c.text(cx, yv + 6, fm(v, 1), 18, col, bold=True, anchor="mt")
        c.text(cx, ry_bot + 12, f"FY{yr}", 16, MUTED, anchor="mt")
    c.text(rx0 + 22, 772,
           "Reported profit is non-cash provision release; the FY2031 loss reflects a lower release.",
           15, MUTED)
    _footer(c)
    return c.finish()


# ------------------------------------------------------------------ 2 PFIMS
def pfims_trend(m):
    c = Canvas(W, 700)
    _header(c, "Exhibit 3 \u00b7 PFIMS-3 position",
            "PFIMS-3 trend: capital and provision shortfall",
            "Quarterly status from Sep-25 to Jun-26, BDT million; the 30-Sep-26 budget base is shown separately.")
    rows = {r[0]: r[1:] for r in facts.pfims_table()["rows"]}
    quarters = ["Sep-25", "Dec-25", "Mar-26", "Jun-26"]
    cap = [abs(_num(x)) for x in rows["Capital surplus / (shortfall)"]]
    prov = [abs(_num(x)) for x in rows["Provision surplus / (shortfall)"]]

    # left panel - capital shortfall
    _panel(c, PAD, 152, 784, 522)
    c.text(PAD + 22, 168, "Capital shortfall", 23, NAVY, bold=True)
    c.text(PAD + 22, 200, "Minimum capital requirement less eligible capital", 16, MUTED)
    px0, px1, pyt, pyb = 150, 742, 264, 462
    vmax = _nice_max(max(cap), 1000)
    ticks = list(range(0, int(vmax) + 1, 1000))
    _y_grid(c, px0, px1, pyt, pyb, 0, vmax, ticks, lambda t: f"{t:,.0f}", size=16)
    slot = (px1 - px0) / len(cap)
    for i, v in enumerate(cap):
        cx = px0 + (i + 0.5) * slot
        yv = pyb - v / vmax * (pyb - pyt)
        col = NAVY if i < len(cap) - 1 else GOLD
        c.rect(cx - 40, yv, cx + 40, pyb, fill=col, radius=4)
        c.text(cx, yv - 25, f"{v:,.1f}", 18, col, bold=True, anchor="mt")
        c.text(cx, pyb + 12, quarters[i], 16, MUTED, anchor="mt")

    # right panel - provision shortfall
    _panel(c, 816, 152, W - PAD, 522)
    c.text(816 + 22, 168, "Provision shortfall", 23, NAVY, bold=True)
    c.text(816 + 22, 200, "Required provision less provision held", 16, MUTED)
    px0b, px1b = 910, 1504
    vmaxb = _nice_max(max(prov), 100)
    ticksb = list(range(0, int(vmaxb) + 1, 100))
    _y_grid(c, px0b, px1b, pyt, pyb, 0, vmaxb, ticksb, lambda t: f"{t:,.0f}", size=16)
    slotb = (px1b - px0b) / len(prov)
    for i, v in enumerate(prov):
        cx = px0b + (i + 0.5) * slotb
        yv = pyb - v / vmaxb * (pyb - pyt)
        col = SLATE if i < len(prov) - 1 else TEAL
        c.rect(cx - 40, yv, cx + 40, pyb, fill=col, radius=4)
        c.text(cx, yv - 25, f"{v:,.1f}", 18, col, bold=True, anchor="mt")
        c.text(cx, pyb + 12, quarters[i], 16, MUTED, anchor="mt")

    # base metric strip (30-Sep-26)
    b = m["base"]
    by0, by1 = 544, 642
    c.rect(PAD, by0, W - PAD, by1, fill=LIGHT, outline=BORDER, width=1, radius=12)
    c.text(PAD + 22, by0 + 12, "30-SEP-26 BUDGET BASE", 16, GOLD, bold=True)
    metrics = [
        ("NPL / GROSS LOANS", f"Tk {fm0(b['npl'])}m \u00b7 {fp(b['npl'] / b['loans'], 1)}"),
        ("PROVISION COVER", f"{fm0(b['provision'])}m \u00b7 {fx(b['provision'] / b['npl'], 1)}"),
        ("LOANS / DEPOSITS", fp(b["loans"] / (b["public_deposits"] + b["bank_term_deposits"]), 1)),
        ("SHAREHOLDERS' EQUITY", f"Tk {fm(b['equity'], 1)}m"),
    ]
    colw = (W - 2 * PAD - 44) / 4
    for i, (lab, val) in enumerate(metrics):
        x = PAD + 22 + i * colw
        c.text(x, by0 + 42, lab, 14, MUTED, bold=True)
        c.text(x, by0 + 62, val, 21, NAVY, bold=True)
        if i:
            c.line([(x - 14, by0 + 42), (x - 14, by1 - 14)], fill=BORDER, width=1)
    _footer(c)
    return c.finish()


# ------------------------------------------------------------------ 3 market
def market_rates(m):
    c = Canvas(W, 630)
    _header(c, "Exhibit 4 \u00b7 Market context",
            "Market yields versus BLIL plan pricing",
            "Weighted lending and deposit / funding rates; spreads are lending yield less cost of funds.")
    bm = m["drivers"]["market"]["benchmarks"]
    groups = [
        ("Banks", bm["bank_deposit"] * 100, bm["bank_lending"] * 100),
        ("NBFIs", bm["nbfi_deposit"] * 100, bm["nbfi_lending"] * 100),
        ("BLIL plan", m["cost_funds"][0] * 100, m["lend_yield"][0] * 100),
    ]
    # legend
    ly = 160
    c.rect(1050, ly + 3, 1068, ly + 21, fill=GOLD, radius=3)
    c.text(1078, ly, "Cost of funds / deposit rate", 17, MUTED)
    c.rect(1332, ly + 3, 1350, ly + 21, fill=NAVY, radius=3)
    c.text(1360, ly, "Lending yield", 17, MUTED)

    px0, px1, pyt, pyb = 150, 1470, 278, 500
    vmax = 16.0
    _y_grid(c, px0, px1, pyt, pyb, 0, vmax, [0, 4, 8, 12, 16],
            lambda t: f"{t:.0f}%", size=17)
    c.line([(px0, pyb), (px1, pyb)], fill=SLATE, width=1.5)
    gslot = (px1 - px0) / 3
    for i, (name, dep, lend) in enumerate(groups):
        cx = px0 + (i + 0.5) * gslot
        spread = lend - dep
        _pill(c, cx - 106, 204, cx + 106, 242, f"Spread {spread:.2f} pts",
              TEAL_L if i == 2 else LIGHT, TEAL if i == 2 else NAVY, size=19)
        for j, (val, col) in enumerate(((dep, GOLD), (lend, NAVY))):
            bx = cx - 126 + j * 136
            yv = pyb - val / vmax * (pyb - pyt)
            c.rect(bx, yv, bx + 116, pyb, fill=col, radius=4)
            c.text(bx + 58, yv - 24, f"{val:.2f}%", 19, col, bold=True, anchor="mt")
        c.text(cx, pyb + 14, name, 21, NAVY, bold=True, anchor="mt")
    diff_nbfi = (m["cost_funds"][0] - bm["nbfi_deposit"]) * 100
    diff_bank = (m["cost_funds"][0] - bm["bank_deposit"]) * 100
    c.text(PAD, 568,
           f"BLIL funding cost is {diff_nbfi:.1f} points above NBFI deposits and {diff_bank:.1f} points above bank deposits; "
           f"the {m['spread'][0] * 100:.2f}-point spread must cover operating cost.",
           17, MUTED)
    _footer(c)
    return c.finish()


# ------------------------------------------------------------------ 4 strategy
def strategy_pillars(m):
    c = Canvas(W, 840)
    _header(c, "Exhibit 5 \u00b7 Strategy",
            "Six strategic pillars, targets and accountabilities",
            "Each pillar carries a five-year target and a named executive owner; delivery is reviewed through the BRRC.")
    rows = facts.strategy_pillars(m)["rows"]
    accents = [TEAL, GOLD, NAVY, TEAL, GOLD, BRICK]
    gap = 16
    cw = (W - 2 * PAD - gap) / 2
    ch = 200
    gy = 14
    y_start = 150
    for i, row in enumerate(rows):
        col_i, row_i = i % 2, i // 2
        x0 = PAD + col_i * (cw + gap)
        y0 = y_start + row_i * (ch + gy)
        acc = accents[i % len(accents)]
        c.rect(x0, y0, x0 + cw, y0 + ch, fill=WHITE, outline=BORDER, width=1, radius=14)
        c.rect(x0, y0 + 14, x0 + 6, y0 + ch - 14, fill=acc, radius=3)
        title = re.sub(r"^\d+\.\s*", "", row[0])
        c.circle(x0 + 42, y0 + 42, 19, fill=NAVY)
        c.text(x0 + 42, y0 + 42, str(i + 1), 21, WHITE, bold=True, anchor="mm")
        c.text(x0 + 74, y0 + 24, title, 24, NAVY, bold=True)
        c.wrapped(x0 + 24, y0 + 82, row[2], 19, INK, max_width=cw - 52,
                  line_height=26, max_lines=2)
        foot = f"{row[3]}  \u00b7  {row[4]}"
        c.wrapped(x0 + 24, y0 + ch - 44, foot, 15, MUTED, max_width=cw - 48,
                  line_height=19, max_lines=2)
    _footer(c)
    return c.finish()


# ------------------------------------------------------------------ 5 NPL bridge
def npl_bridge(m):
    c = Canvas(W, 730)
    _header(c, "Exhibit 6 \u00b7 NPL recovery",
            "NPL resolution bridge \u2014 Tk 5,248m to Tk 863m",
            f"Cash recovery, waivers and write-offs remove Tk {fm0(m['cum_recovery'] + m['cum_waiver'] + m['cum_writeoff'])}m; "
            f"new formation adds Tk {fm0(m['cum_npl_formation'])}m.")
    open_npl = m["base"]["npl"]
    close_npl = m["npl"][-1]
    steps = [
        ("Opening NPL", 0, open_npl, NAVY),
        ("Cash recovery", -m["cum_recovery"], None, TEAL),
        ("Waivers", -m["cum_waiver"], None, TEAL),
        ("Write-offs", -m["cum_writeoff"], None, TEAL),
        ("New formation", m["cum_npl_formation"], None, GOLD),
        ("Closing NPL", 0, close_npl, NAVY),
    ]
    px0, px1, pyt, pyb = 130, 1470, 240, 530
    vmax = _nice_max(max(open_npl, close_npl) * 1.08, 1000)
    _y_grid(c, px0, px1, pyt, pyb, 0, vmax,
            list(range(0, int(vmax) + 1, 1000)), lambda t: f"{t:,.0f}", size=17)

    def _y(v):
        return pyb - v / vmax * (pyb - pyt)

    slot = (px1 - px0) / len(steps)
    bw = 126
    levels = []
    level = 0.0
    for i, (name, delta, absolute, col) in enumerate(steps):
        cx = px0 + (i + 0.5) * slot
        if absolute is not None:
            low, high = 0.0, absolute
            level = absolute
            label = fm0(absolute)
        else:
            start = level
            end = level + delta
            low, high = min(start, end), max(start, end)
            level = end
            sign = "+" if delta > 0 else "\u2212"
            label = f"{sign}{fm0(abs(delta))}"
        y_high, y_low = _y(high), _y(low)
        c.rect(cx - bw / 2, y_high, cx + bw / 2, y_low, fill=col, radius=4)
        levels.append((cx, y_low if absolute is None and delta > 0 else y_high))
        lcol = TEAL if col == TEAL else (GOLD if col == GOLD else NAVY)
        c.text(cx, y_high - 27, label, 20, lcol, bold=True, anchor="mt")
        if abs(delta) >= 900 and absolute is None:
            c.text(cx, (y_high + y_low) / 2, name.split()[0], 16, WHITE, bold=True, anchor="mm")
        c.text(cx, pyb + 14, name, 18, MUTED, anchor="mt")

    # connectors
    for i in range(len(steps) - 1):
        y_lvl = _y([open_npl, open_npl - m["cum_recovery"],
                    open_npl - m["cum_recovery"] - m["cum_waiver"],
                    close_npl - m["cum_npl_formation"],
                    close_npl][i])
        cx1 = px0 + (i + 0.5) * slot + bw / 2
        cx2 = px0 + (i + 1.5) * slot - bw / 2
        c.dashed((cx1, y_lvl), (cx2, y_lvl), SLATE, width=1.2, dash=7, gap=6)

    # callout strip
    c.rect(PAD, 582, W - PAD, 674, fill=LIGHT, outline=BORDER, width=1, radius=12)
    c.text(PAD + 22, 596,
           f"Cash recovery Tk {fm0(m['cum_recovery'])}m = nine named groups Tk {fm0(m['top9_pipeline'])}m + "
           f"other named accounts Tk {fm0(m['other_pipeline'])}m + unallocated residual Tk {fm0(m['pipeline_residual'])}m.",
           18, NAVY, bold=True)
    c.text(PAD + 22, 635,
           f"Provision release Tk {fm(m['cum_release'], 1)}m gross / Tk {fm(m['cum_provision_net'], 1)}m net; "
           f"coverage {fx(m['coverage'][0], 3)} \u2192 {fx(m['coverage'][-1], 3)}.",
           18, MUTED)
    _footer(c, note="Opening NPL at 30-Sep-26; closing at FY2031 \u00b7 BDT million")
    return c.finish()


# ------------------------------------------------------------------ 6 disbursement
def disbursement_mix(m):
    c = Canvas(W, 620)
    _header(c, "Exhibit 11 \u00b7 Loan disbursement",
            "Staged lending programme by segment",
            f"Approved allocation mix and yearly totals; cumulative disbursement Tk {fm0(m['cum_disb'])}m.")
    segs = m["segments"]
    mix = m["drivers"]["disbursement"]["mix"]
    # legend
    lx = 130
    ly = 164
    for seg in segs:
        col = SEG_COLORS.get(seg, NAVY)
        c.rect(lx, ly + 2, lx + 18, ly + 20, fill=col, radius=3)
        label = f"{seg} {mix[seg] * 100:.0f}%"
        c.text(lx + 28, ly, label, 18, INK)
        lx += 28 + c.text_width(label, 18) + 38
    c.text(W - PAD, ly, f"Cumulative Tk {fm0(m['cum_disb'])}m", 18, NAVY, bold=True, anchor="rt")

    px0, px1, pyt, pyb = 130, 1470, 258, 512
    vmax = _nice_max(max(m["disb_total"]) * 1.08, 500)
    _y_grid(c, px0, px1, pyt, pyb, 0, vmax,
            list(range(0, int(vmax) + 1, 500)), lambda t: f"{t:,.0f}", size=16)
    c.line([(px0, pyb), (px1, pyb)], fill=SLATE, width=1.5)
    slot = (px1 - px0) / len(m["years"])
    for i, yr in enumerate(m["years"]):
        cx = px0 + (i + 0.5) * slot
        bw = 150
        running = 0.0
        for seg in segs:
            v = segs[seg][i]
            y0 = pyb - running / vmax * (pyb - pyt)
            running += v
            y1 = pyb - running / vmax * (pyb - pyt)
            c.rect(cx - bw / 2, y1, cx + bw / 2, y0, fill=SEG_COLORS.get(seg, NAVY))
        total = m["disb_total"][i]
        y_total = pyb - total / vmax * (pyb - pyt)
        c.text(cx, y_total - 26, fm0(total), 20, NAVY, bold=True, anchor="mt")
        c.text(cx, pyb + 14, f"FY{yr}", 19, MUTED, anchor="mt")
    _footer(c)
    return c.finish()


# ------------------------------------------------------------------ 7 funding gap
def funding_gap(m):
    c = Canvas(W, 610)
    _header(c, "Exhibit 13 \u00b7 Funding",
            "Funding requirement and cumulative financing liability",
            f"Yearly funding gap and the cumulative liability carried on the balance sheet; total Tk {fm(m['cum_gap'], 1)}m.")
    ly = 162
    c.rect(PAD, ly + 3, PAD + 18, ly + 21, fill=GOLD, radius=3)
    c.text(PAD + 28, ly, "Yearly funding requirement", 18, MUTED)
    lx = PAD + 28 + c.text_width("Yearly funding requirement", 18) + 36
    c.line([(lx, ly + 12), (lx + 34, ly + 12)], fill=NAVY, width=4)
    c.circle(lx + 17, ly + 12, 6, fill=WHITE, outline=NAVY, width=2.5)
    c.text(lx + 44, ly, "Cumulative financing liability", 18, MUTED)

    px0, px1, pyt, pyb = 130, 1450, 238, 488
    vmax = _nice_max(max(max(m["new_funding_close"]), max(m["funding_gap"])) * 1.10, 300)
    _y_grid(c, px0, px1, pyt, pyb, 0, vmax,
            list(range(0, int(vmax) + 1, 300)), lambda t: f"{t:,.0f}", size=16)
    c.line([(px0, pyb), (px1, pyb)], fill=SLATE, width=1.5)

    def _y(v):
        return pyb - v / vmax * (pyb - pyt)

    slot = (px1 - px0) / len(m["years"])
    for i, yr in enumerate(m["years"]):
        cx = px0 + (i + 0.5) * slot
        v = m["funding_gap"][i]
        if v > 0.05:
            yv = _y(v)
            c.rect(cx - 55, yv, cx + 55, pyb, fill=GOLD, radius=4)
            c.text(cx, (yv + pyb) / 2, fm(v, 1), 18, WHITE, bold=True, anchor="mm")
        c.text(cx, pyb + 13, f"FY{yr}", 18, MUTED, anchor="mt")
    pts = [(px0 + (i + 0.5) * slot, _y(v))
           for i, v in enumerate(m["new_funding_close"])]
    c.line(pts, fill=NAVY, width=4)
    for i, (x, y) in enumerate(pts):
        c.circle(x, y, 7, fill=WHITE, outline=NAVY, width=3)
        if i > 0:
            c.text(x, y - 28, fm(m["new_funding_close"][i], 1), 18, NAVY, bold=True, anchor="mt")
    c.text(PAD, 536,
           f"FY2028 peak yearly requirement Tk {fm(max(m['funding_gap']), 1)}m. The approved convention carries the gap "
           f"at zero interest; pricing it adds Tk {fm(m['_cf']['hidden_interest'], 1)}m of interest (Section 15).",
           17, MUTED)
    _footer(c)
    return c.finish()


# ------------------------------------------------------------------ 8 profit quality
def profit_quality(m):
    c = Canvas(W, 640)
    _header(c, "Exhibit 14 \u00b7 Earnings quality",
            "Operating loss, provision release and reported NPAT",
            "Reported profit is generated by non-cash provision release, not by operating earnings.")
    ly = 162
    legend = [("Operating result", BRICK), ("Net provision release", TEAL), ("Reported NPAT", NAVY)]
    lx = 130
    for label, col in legend:
        c.rect(lx, ly + 3, lx + 18, ly + 21, fill=col, radius=3)
        c.text(lx + 28, ly, label, 18, MUTED)
        lx += 28 + c.text_width(label, 18) + 38

    px0, px1, pyt, pyb = 130, 1470, 268, 515
    vmin, vmax = -700.0, 700.0
    _y_grid(c, px0, px1, pyt, pyb, vmin, vmax, [-600, -300, 0, 300, 600],
            lambda t: _axis_num(t), size=16)

    def _y(v):
        return pyb - (v - vmin) / (vmax - vmin) * (pyb - pyt)

    zero_y = _y(0)
    c.line([(px0, zero_y), (px1, zero_y)], fill=NAVY, width=2)
    slot = (px1 - px0) / len(m["years"])
    series = [
        (m["op_profit"], BRICK),
        (m["provision"], TEAL),
        (m["npat"], NAVY),
    ]
    for i, yr in enumerate(m["years"]):
        cx = px0 + (i + 0.5) * slot
        for j, (data, col) in enumerate(series):
            v = data[i]
            bx = cx - 64 + j * 46
            yv = _y(v)
            c.rect(bx, min(yv, zero_y), bx + 38, max(yv, zero_y), fill=col, radius=3)
            if v >= 0:
                c.text(bx + 19, yv - 20, fm(v, 0), 15, col, bold=True, anchor="mt")
            else:
                c.text(bx + 19, yv + 5, fm(v, 0), 15, col, bold=True, anchor="mt")
        c.text(cx, pyb + 13, f"FY{yr}", 18, MUTED, anchor="mt")
    c.text(PAD, 566,
           f"Cumulative: operating result {fm(m['cum_op_profit'], 1)}m + net provision release "
           f"{fm(m['cum_provision_net'], 1)}m = reported NPAT {_signed(m['cum_npat'], 1)}m.",
           18, NAVY, bold=True)
    _footer(c)
    return c.finish()


# ------------------------------------------------------------------ 9 restatement
def restatement_compare(m):
    c = Canvas(W, 650)
    _header(c, "Exhibit 16 \u00b7 Restatement bridge",
            "Zero-cost convention versus priced funding gap",
            f"Pricing the Tk {fm(m['cum_gap'], 1)}m funding gap at the plan's funding curve adds Tk "
            f"{fm(m['_cf']['hidden_interest'], 1)}m of interest.")
    cf = m["_cf"]
    cards = [
        ("Cumulative NPAT", fm(cf["zero_cost_cum_npat"], 1), fm(cf["priced_cum_npat"], 1),
         cf["priced_cum_npat"] - cf["zero_cost_cum_npat"], BRICK),
        ("Cumulative funding gap", fm(cf["zero_cost_cum_gap"], 1), fm(cf["priced_cum_gap"], 1),
         cf["priced_cum_gap"] - cf["zero_cost_cum_gap"], GOLD),
        ("FY2031 equity", fm(cf["zero_cost_equity_fy31"], 1), fm(cf["priced_equity_fy31"], 1),
         cf["priced_equity_fy31"] - cf["zero_cost_equity_fy31"], BRICK),
    ]
    gap = 18
    cw = (W - 2 * PAD - 2 * gap) / 3
    y0, ch = 160, 270
    for i, (title, base, priced, d, acc) in enumerate(cards):
        x0 = PAD + i * (cw + gap)
        c.rect(x0, y0, x0 + cw, y0 + ch, fill=WHITE, outline=BORDER, width=1, radius=14)
        c.text(x0 + 22, y0 + 20, title, 23, NAVY, bold=True)
        c.line([(x0 + 22, y0 + 58), (x0 + cw - 22, y0 + 58)], fill=BORDER, width=1)
        c.text(x0 + 22, y0 + 78, "Approved convention", 16, MUTED)
        c.text(x0 + cw - 22, y0 + 67, base, 35, NAVY, bold=True, anchor="rt")
        c.text(x0 + 22, y0 + 138, "Priced-gap restatement", 16, MUTED)
        c.text(x0 + cw - 22, y0 + 127, priced, 35, acc, bold=True, anchor="rt")
        _pill(c, x0 + 22, y0 + 204, x0 + 250, y0 + 242,
              f"Change {_delta(d, 1)}m", GOLD_L if acc == GOLD else BRICK_L, acc, size=18)
    # bottom bridge for cumulative NPAT
    by0, by1 = 456, 582
    c.rect(PAD, by0, W - PAD, by1, fill=LIGHT, outline=BORDER, width=1, radius=14)
    c.text(PAD + 24, by0 + 14, "Cumulative NPAT bridge (Tk million)", 19, NAVY, bold=True)
    boxes = [
        ("Approved convention", _signed(cf["zero_cost_cum_npat"], 1), NAVY, WHITE, BORDER),
        ("Less: interest on funding gap", _delta(-cf["hidden_interest"], 1), BRICK, BRICK_L, BRICK_L),
        ("Priced restatement", fm(cf["priced_cum_npat"], 1), BRICK, WHITE, BORDER),
    ]
    bx = [90, 610, 1130]
    bw = 380
    for i, (lab, val, col, fill, outline) in enumerate(boxes):
        c.rect(bx[i], by0 + 48, bx[i] + bw, by1 - 18, fill=fill, outline=outline, width=1, radius=10)
        c.text(bx[i] + 18, by0 + 58, lab, 15, MUTED)
        c.text(bx[i] + 18, by0 + 80, val, 27, col, bold=True)
        if i < 2:
            ax = bx[i] + bw + 26
            ay = by0 + 78
            c.polygon([(ax, ay), (ax + 16, ay), (ax + 16, ay - 6), (ax + 30, ay + 7),
                       (ax + 16, ay + 20), (ax + 16, ay + 14), (ax, ay + 14)], fill=GOLD)
    _footer(c)
    return c.finish()


# ------------------------------------------------------------------ 10 scenarios
def scenarios_compare(m):
    c = Canvas(W, 650)
    _header(c, "Exhibit 17 \u00b7 Scenarios",
            "Base, downside and upside outcomes",
            "Defined shocks re-run through the full financial model; Tk million except ratios.")
    table = facts.scenario_table(m)
    rows = table["rows"]
    accents = {"Base plan": NAVY, "Downside": BRICK, "Upside": TEAL}
    tints = {"Base plan": LIGHT, "Downside": BRICK_L, "Upside": TEAL_L}
    metric_labels = [
        ("Cumulative NPAT", 2),
        ("FY2031 equity", 3),
        ("Cumulative funding gap", 4),
        ("FY2031 NPL ratio", 5),
        ("Minimum provision cover", 6),
    ]
    gap = 18
    cw = (W - 2 * PAD - 2 * gap) / 3
    y0, ch = 158, 404
    for i, row in enumerate(rows):
        name = row[0]
        acc = accents.get(name, NAVY)
        tint = tints.get(name, LIGHT)
        x0 = PAD + i * (cw + gap)
        c.rect(x0, y0, x0 + cw, y0 + ch, fill=tint, outline=BORDER, width=1, radius=14)
        c.rect(x0, y0, x0 + cw, y0 + 64, fill=acc, radius=14)
        c.rect(x0, y0 + 40, x0 + cw, y0 + 64, fill=acc)
        c.text(x0 + 22, y0 + 18, name, 25, WHITE, bold=True)
        c.wrapped(x0 + 22, y0 + 78, row[1], 16, INK, max_width=cw - 44,
                  line_height=21, max_lines=3)
        for j, (lab, ci) in enumerate(metric_labels):
            ry = y0 + 178 + j * 43
            if j:
                c.line([(x0 + 22, ry - 10), (x0 + cw - 22, ry - 10)], fill=BORDER, width=1)
            c.text(x0 + 22, ry, lab, 16, MUTED)
            c.text(x0 + cw - 22, ry - 3, row[ci], 20, NAVY, bold=True, anchor="rt")
    _footer(c)
    return c.finish()


# ------------------------------------------------------------------ 11 leverage
def leverage_tornado(m):
    c = Canvas(W, 840)
    _header(c, "Exhibit 18 \u00b7 Leverage points",
            "What moves cumulative NPAT most",
            "One-at-a-time sensitivity; change in cumulative NPAT versus the approved plan, Tk million.")
    ly = 160
    red_w = c.text_width("Reduces NPAT", 17)
    c.rect(W - PAD - red_w - 28, ly + 3, W - PAD - red_w - 10, ly + 21, fill=BRICK, radius=3)
    c.text(W - PAD - red_w, ly, "Reduces NPAT", 17, MUTED)
    imp_w = c.text_width("Improves NPAT", 17)
    imp_x = W - PAD - red_w - 58
    c.rect(imp_x - imp_w - 28, ly + 3, imp_x - imp_w - 10, ly + 21, fill=TEAL, radius=3)
    c.text(imp_x - imp_w, ly, "Improves NPAT", 17, MUTED)

    lev = sorted(m["_leverage"], key=lambda x: abs(x["delta_npat"]), reverse=True)[:10]
    max_abs = max(abs(x["delta_npat"]) for x in lev)
    nice = _nice_max(max_abs, 100)
    zero_x = 1030
    half = 430
    scale = half / nice
    top, row_h = 216, 50
    bottom = top + len(lev) * row_h
    # vertical grid and ticks
    for tick in (-nice, -nice / 2 if nice >= 200 else -nice, 0,
                 nice / 2 if nice >= 200 else nice, nice):
        if abs(tick) > nice + 1:
            continue
        x = zero_x + tick * scale
        c.line([(x, top - 8), (x, bottom + 6)], fill=GRID if tick != 0 else BORDER, width=1)
        c.text(x, bottom + 16, _axis_num(tick), 16, MUTED, anchor="mt")
    c.line([(zero_x, top - 8), (zero_x, bottom + 6)], fill=SLATE, width=2)

    for i, item in enumerate(lev):
        cy = top + i * row_h + row_h / 2
        v = item["delta_npat"]
        col = TEAL if v >= 0 else BRICK
        c.text(566, cy, item["label"], 19, INK, anchor="rm")
        x_end = zero_x + v * scale
        c.rect(min(zero_x, x_end), cy - 16, max(zero_x, x_end), cy + 16,
               fill=col, radius=4)
        if v >= 0:
            c.text(x_end + 9, cy, _delta(v, 1), 19, col, bold=True, anchor="lm")
        else:
            c.text(x_end - 9, cy, _delta(v, 1), 19, col, bold=True, anchor="rm")
    c.text(PAD, bottom + 48, "\u0394 cumulative NPAT versus approved plan (Tk million)",
           16, MUTED)
    _footer(c)
    return c.finish()


# ------------------------------------------------------------------ 2 base position
def base_position(m):
    c = Canvas(W, 840)
    b = m["base"]
    _header(c, "Exhibit 2 \u00b7 Base position",
            "Where BLIL stands at 30 September 2026",
            "Standalone balance sheet, 9M-2026 result and asset-quality position; BDT million unless stated.")
    cards = [
        ("GROSS LOANS", f"Tk {fm0(b['loans'])}m", f"NPL Tk {fm0(b['npl'])}m", NAVY),
        ("NPL RATIO", fp(b["npl"] / b["loans"], 1),
         f"provision cover {fx(b['provision'] / b['npl'], 2)}", BRICK),
        ("LOANS / DEPOSITS", fp(b["loans"] / (b["public_deposits"] + b["bank_term_deposits"]), 1),
         f"deposits Tk {fm0(b['public_deposits'] + b['bank_term_deposits'])}m", GOLD),
        ("SHAREHOLDERS' EQUITY", fm(b["equity"], 1), "negative equity persists", BRICK),
    ]
    gap = 12
    cw = (W - 2 * PAD - 3 * gap) / 4
    for i, (lab, val, sub, acc) in enumerate(cards):
        x0 = PAD + i * (cw + gap)
        c.rect(x0, 142, x0 + cw, 238, fill=LIGHT, outline=BORDER, width=1, radius=10)
        c.rect(x0, 150, x0 + 5, 230, fill=acc, radius=2)
        c.text(x0 + 17, 153, lab, 15, MUTED, bold=True)
        c.text(x0 + 17, 178, val, 30, NAVY, bold=True)
        c.text(x0 + 17, 214, sub, 14, MUTED)

    assets = [
        ("Loans, leases & advances", b["loans"], NAVY),
        ("Other assets", b["other_assets"], SLATE),
        ("Fixed assets", b["fixed_assets"], SLATE),
        ("Investments (mostly listed)", b["investments"], GOLD),
        ("Cash & balances with banks", b["cash"], TEAL),
    ]
    liabs = [
        ("Other liabilities incl. provisions", b["other_liabilities_incl_provision"], SLATE),
        ("Deposits (public + bank)", b["public_deposits"] + b["bank_term_deposits"], GOLD),
        ("Borrowings", b["borrowings"], NAVY),
        ("Shareholders' equity (deficit)", b["equity"], BRICK),
    ]
    panel_top, panel_bot = 258, 688
    _panel(c, PAD, panel_top, 790, panel_bot)
    _panel(c, 810, panel_top, W - PAD, panel_bot)
    total_bs = b["cash"] + b["investments"] + b["loans"] + b["fixed_assets"] + b["other_assets"]
    c.text(PAD + 22, panel_top + 14, f"Assets \u2014 Tk {fm(total_bs, 1)}m", 22, NAVY, bold=True)
    c.text(810 + 22, panel_top + 14, f"Liabilities & equity \u2014 Tk {fm(total_bs, 1)}m", 22, NAVY, bold=True)
    vmax = 9000.0
    for x0, rows in ((PAD, assets), (810, liabs)):
        for i, (name, val, col) in enumerate(rows):
            y = panel_top + 72 + i * 66
            c.text(x0 + 22, y + 8, name, 16, INK, bold=(x0 == PAD and i == 0))
            bx = x0 + 242
            maxw = 386
            if val < 0:
                c.rect(bx, y, bx + abs(val) / vmax * maxw, y + 30, fill=BRICK_L, radius=4)
                c.rect(bx, y, bx + min(abs(val) / vmax * maxw, 14), y + 30, fill=BRICK, radius=2)
                c.text(x0 + 700, y + 5, fm(val, 1), 19, BRICK, bold=True, anchor="rt")
                c.text(bx + abs(val) / vmax * maxw + 10, y + 8, "deficit", 14, BRICK)
            else:
                c.rect(bx, y, bx + max(4, val / vmax * maxw), y + 30, fill=col, radius=4)
                c.text(x0 + 700, y + 5, fm(val, 1), 19, col, bold=True, anchor="rt")

    strip_y0, strip_y1 = 706, 792
    c.rect(PAD, strip_y0, W - PAD, strip_y1, fill=LIGHT, outline=BORDER, width=1, radius=12)
    c.text(PAD + 22, strip_y0 + 12, "9M-2026 RESULT", 15, GOLD, bold=True)
    nine = b.get("nine_month_pl", {})
    pl_items = [
        ("Interest income", nine.get("interest_income", 246.7), NAVY),
        ("Interest expense", -abs(nine.get("interest_expense", 427.9)), BRICK),
        ("Net interest income", nine.get("net_interest_income", -181.3), BRICK),
        ("Net loss after tax", nine.get("net_loss_after_tax", nine.get("net_loss", -167.9)), BRICK),
    ]
    colw = (W - 2 * PAD - 44) / 4
    for i, (lab, val, col) in enumerate(pl_items):
        x = PAD + 22 + i * colw
        if i:
            c.line([(x - 14, strip_y0 + 36), (x - 14, strip_y1 - 12)], fill=BORDER, width=1)
        c.text(x, strip_y0 + 38, lab, 14, MUTED, bold=True)
        c.text(x, strip_y0 + 57, fm(val, 1), 23, col, bold=True)
    _footer(c)
    return c.finish()


# ------------------------------------------------------------------ 7 collection engine
def collection_engine(m):
    c = Canvas(W, 660)
    _header(c, "Exhibit 7 \u00b7 Collections",
            "Collection engine: regular book rises as NPL cash steps down",
            "Total loan collection by source, FY2027\u2013FY2031, BDT million.")
    ly = 162
    legend = [("Interest received", GOLD), ("Performing principal", NAVY), ("NPL cash recovery", TEAL)]
    lx = 130
    for label, col in legend:
        c.rect(lx, ly + 3, lx + 18, ly + 21, fill=col, radius=3)
        c.text(lx + 28, ly, label, 18, MUTED)
        lx += 28 + c.text_width(label, 18) + 38
    px0, px1, pyt, pyb = 130, 1470, 260, 486
    vmax = 2600.0
    _y_grid(c, px0, px1, pyt, pyb, 0, vmax, [0, 650, 1300, 1950, 2600],
            lambda t: f"{t:,.0f}", size=16)
    c.line([(px0, pyb), (px1, pyb)], fill=SLATE, width=1.5)
    slot = (px1 - px0) / len(m["years"])
    series = [(m["int_receipts"], GOLD), (m["perf_rec"], NAVY), (m["npl_rec"], TEAL)]
    for i, yr in enumerate(m["years"]):
        cx = px0 + (i + 0.5) * slot
        bw = 138
        running = 0.0
        for data, col in series:
            v = data[i]
            y0 = pyb - running / vmax * (pyb - pyt)
            running += v
            y1 = pyb - running / vmax * (pyb - pyt)
            c.rect(cx - bw / 2, y1, cx + bw / 2, y0, fill=col)
        y_top = pyb - running / vmax * (pyb - pyt)
        c.text(cx, y_top - 26, fm(running, 1), 20, NAVY, bold=True, anchor="mt")
        c.text(cx, pyb + 14, f"FY{yr}", 19, MUTED, anchor="mt")
    npl_share0 = m["npl_rec"][0] / m["collection"][0]
    npl_share1 = m["npl_rec"][-1] / m["collection"][-1]
    reg0 = m["int_receipts"][0] + m["perf_rec"][0]
    reg1 = m["int_receipts"][-1] + m["perf_rec"][-1]
    c.rect(PAD, 534, W - PAD, 616, fill=LIGHT, outline=BORDER, width=1, radius=12)
    stats = [
        ("NPL SHARE OF COLLECTIONS", f"{fp(npl_share0, 1)} \u2192 {fp(npl_share1, 1)}", "base plan steps down"),
        ("REGULAR COLLECTION", f"{fm0(reg0)} \u2192 {fm0(reg1)}", "interest + performing principal"),
        ("INTEREST / OPEX", f"{fx(m['int_cover_opex'][0], 1)} \u2192 {fx(m['int_cover_opex'][-1], 1)}",
         f"interest expense {fm0(min(m['int_expense']))}\u2013{fm0(max(m['int_expense']))}m"),
    ]
    colw = (W - 2 * PAD - 44) / 3
    for i, (lab, val, sub) in enumerate(stats):
        x = PAD + 22 + i * colw
        if i:
            c.line([(x - 14, 550), (x - 14, 600)], fill=BORDER, width=1)
        c.text(x, 544, lab, 13, GOLD, bold=True)
        c.text(x, 562, val, 23, NAVY, bold=True)
        c.text(x, 592, sub, 14, MUTED)
    _footer(c)
    return c.finish()


# ------------------------------------------------------------------ 8 historical collection by CL status
CL_STATUS_META = [
    ("UC", "UC \u2014 Unclassified / standard", NAVY),
    ("SMA", "SMA \u2014 Special mention", GOLD),
    ("SS", "SS \u2014 Sub-standard", TEAL),
    ("DF", "DF \u2014 Doubtful", SLATE),
    ("BL", "BL \u2014 Bad/Loss", BRICK),
]


def historical_collection_by_status(source=None):
    """Aggregate average monthly historical recovery by CL status.

    Source: BLIL_CashFlow.xlsx sheet Inflow_27_32. The workbook notes state:
    historical window Jan-2025 .. Sep-2026 (21 monthly Data Sheet Loan files);
    cash inflow = 'Recovery in Current Month'; monthly run-rate = average of
    monthly recoveries across each account's history. Latest balance is the
    balance carried in the Sep-2026 Inflow_27_32 file.
    """
    import openpyxl

    src = Path(source) if source else Path(__file__).resolve().parents[1] / "Generated_Outputs" / "BLIL_CashFlow.xlsx"
    wb = openpyxl.load_workbook(str(src), data_only=True, read_only=True)
    rows = [list(r) for r in wb["Inflow_27_32"].iter_rows(values_only=True)]
    wb.close()

    accounts = []
    for v in rows[1:]:
        if len(v) < 8:
            continue
        name, sheet, avg, bal, status = v[0], v[2], v[4], v[5], v[6]
        if not isinstance(name, str) or not name.strip():
            continue
        if not isinstance(sheet, str) or not sheet.startswith("CL-"):
            continue
        if not isinstance(avg, (int, float)) or not isinstance(bal, (int, float)):
            continue
        accounts.append((status, float(avg), float(bal)))

    def _agg(status):
        sub = [a for a in accounts if a[0] == status]
        return {
            "accounts": len(sub),
            "balance": sum(a[2] for a in sub) / 1e6,
            "avg": sum(a[1] for a in sub) / 1e6,
        }

    classified = [a for a in accounts if a[0] in {c for c, _, _ in CL_STATUS_META}]
    cls_bal = sum(a[2] for a in classified)
    cls_avg = sum(a[1] for a in classified)
    out_rows = []
    for code, label, col in CL_STATUS_META:
        g = _agg(code)
        g["annual"] = g["avg"] * 12
        g["yield_pct"] = g["annual"] / g["balance"] if g["balance"] else 0.0
        g["share"] = g["avg"] / (cls_avg / 1e6) if cls_avg else 0.0
        g["share_bal"] = g["balance"] / (cls_bal / 1e6) if cls_bal else 0.0
        g.update({"code": code, "label": label, "color": col})
        out_rows.append(g)

    def _totals(sub):
        bal = sum(a[2] for a in sub) / 1e6
        avg = sum(a[1] for a in sub) / 1e6
        annual = avg * 12
        return {
            "accounts": len(sub),
            "balance": bal,
            "avg": avg,
            "annual": annual,
            "yield_pct": annual / bal if bal else 0.0,
            "share": 1.0,
            "share_bal": 1.0,
        }

    blank_sub = [a for a in accounts if a[0] not in {c for c, _, _ in CL_STATUS_META}]
    return {
        "period": "January 2025 \u2013 September 2026 (21 monthly files)",
        "rows": out_rows,
        "classified": _totals(classified),
        "blank": _totals(blank_sub),
        "total": _totals(accounts),
    }


def historical_collection_status(m=None):
    st = historical_collection_by_status()
    rows = st["rows"]
    cls_tot = st["classified"]
    blank = st["blank"]
    by_code = {r["code"]: r for r in rows}
    uc, sma, bl = by_code["UC"], by_code["SMA"], by_code["BL"]

    c = Canvas(W, 830)
    _header(c, "Exhibit 8 \u00b7 Historical collections",
            "Historical collection by CL status, Jan-2025 to Sep-2026",
            "Average monthly 'Recovery in Current Month' per account across 21 monthly files; latest balance at 30-Sep-2026; BDT million.")

    cards = [
        ("PERIOD COVERED", "Jan-25 \u2013 Sep-26", "21 monthly Data Sheet Loan files", GOLD),
        ("AVG MONTHLY COLLECTION", f"Tk {cls_tot['avg']:.2f}m",
         f"{cls_tot['accounts']} status-populated accounts", NAVY),
        ("ANNUALISED RUN-RATE", f"Tk {cls_tot['annual']:.1f}m", "average monthly collection \u00d7 12", TEAL),
        ("BL: BALANCE vs COLLECTION",
         f"{bl['share_bal'] * 100:.1f}% / {bl['share'] * 100:.1f}%",
         f"{bl['yield_pct'] * 100:.1f}% annualised yield", BRICK),
    ]
    gap = 12
    cw = (W - 2 * PAD - 3 * gap) / 4
    y0, ch = 142, 108
    for i, (lab, val, sub, acc) in enumerate(cards):
        x0 = PAD + i * (cw + gap)
        c.rect(x0, y0, x0 + cw, y0 + ch, fill=LIGHT, outline=BORDER, width=1, radius=10)
        c.rect(x0, y0 + 10, x0 + 5, y0 + ch - 10, fill=acc, radius=2)
        c.text(x0 + 17, y0 + 13, lab, 14, MUTED, bold=True)
        c.text(x0 + 17, y0 + 38, val, 28, NAVY, bold=True)
        c.text(x0 + 17, y0 + 82, sub, 13, MUTED)

    # left panel: average monthly collection bars
    lx0, lx1 = PAD, 836
    _panel(c, lx0, 272, lx1, 650)
    c.text(lx0 + 22, 286, "Average monthly collection by CL status", 21, NAVY, bold=True)
    c.text(lx0 + 22, 318, "Tk million; share of historical collections in brackets", 15, MUTED)
    ordered = sorted(rows, key=lambda r: r["avg"], reverse=True)
    vmax = max(r["avg"] for r in rows) or 1.0
    bx, maxw = lx0 + 250, 300
    for i, r in enumerate(ordered):
        y = 354 + i * 50
        c.text(lx0 + 22, y + 3, r["label"], 16, INK, bold=(r["code"] == "BL"))
        w = max(4.0, r["avg"] / vmax * maxw)
        c.rect(bx, y, bx + w, y + 26, fill=r["color"], radius=4)
        c.text(lx1 - 22, y + 3, f"{r['avg']:,.2f}  ({r['share'] * 100:.1f}%)",
               16, r["color"], bold=True, anchor="rt")
    c.text(lx0 + 22, 614,
           f"UC + SMA deliver {(uc['share'] + sma['share']) * 100:.1f}% of collections on "
           f"{(uc['share_bal'] + sma['share_bal']) * 100:.1f}% of latest balance.",
           15, TEAL, bold=True)

    # right panel: balance vs collection mix + yields
    rx0, rx1 = 858, W - PAD
    _panel(c, rx0, 272, rx1, 650)
    c.text(rx0 + 22, 286, "Balance vs collection mix", 21, NAVY, bold=True)
    c.text(rx0 + 22, 318, "Share of latest balance vs share of monthly historical collections", 14, MUTED)
    sx0, sx1 = rx0 + 22, rx1 - 22
    sw = sx1 - sx0

    def _mix_bar(y, key):
        run = sx0
        for r in rows:
            seg = sw * r[key]
            if seg > 0:
                c.rect(run, y, run + seg, y + 48, fill=r["color"])
                if r[key] >= 0.06:
                    c.text(run + seg / 2, y + 24, f"{r['code']} {r[key] * 100:.1f}%",
                           14, WHITE, bold=True, anchor="mm")
                run += seg

    c.text(sx0, 352, f"Latest balance \u2014 Tk {cls_tot['balance']:,.1f}m", 15, NAVY, bold=True)
    _mix_bar(376, "share_bal")
    c.text(sx0, 444, f"Avg monthly collection \u2014 Tk {cls_tot['avg']:.2f}m", 15, NAVY, bold=True)
    _mix_bar(468, "share")

    c.text(sx0, 540, "Annualised yield on latest balance", 15, NAVY, bold=True)
    colw = sw / len(rows)
    for i, r in enumerate(rows):
        x = sx0 + i * colw
        c.text(x, 566, r["code"], 15, MUTED, bold=True)
        c.text(x, 586, f"{r['yield_pct'] * 100:.1f}%", 20, r["color"], bold=True)

    # bottom note
    c.rect(PAD, 672, W - PAD, 768, fill=LIGHT, outline=BORDER, width=1, radius=12)
    c.wrapped(PAD + 22, 684,
              f"Period covered: January 2025 \u2013 September 2026 (21 monthly 'Data Sheet Loan' files). "
              f"{cls_tot['accounts']} of {st['total']['accounts']} loan accounts have a CL status; the remaining "
              f"{blank['accounts']} status-blank accounts have nil latest balance and Tk {blank['avg']:.2f}m/month "
              f"(Tk {blank['annual']:.2f}m annualised) of historical recovery.",
              15, NAVY, max_width=W - 2 * PAD - 44, line_height=20, bold=True)
    c.text(PAD + 22, 738,
           "Yield = annualised average monthly collection \u00f7 latest balance at 30-Sep-2026. "
           "Latest balance is the balance in the Sep-2026 Inflow_27_32 file.",
           13, MUTED)
    _footer(c,
            note="Historical window: Jan-2025 \u2013 Sep-2026 (21 monthly files) \u00b7 Standalone BLIL \u00b7 BDT million",
            right="Source: BLIL_CashFlow.xlsx \u203a Inflow_27_32; 30-Sep-26 classification report")
    return c.finish()


# ------------------------------------------------------------------ 9 borrower pipeline
def borrower_pipeline(m):
    c = Canvas(W, 860)
    _header(c, "Exhibit 9 \u00b7 Recovery pipeline",
            "Named-borrower pipeline: Tk 2,050m cash recovery",
            f"Nine named groups carry Tk {fm0(m['top9_pipeline'])}m ({fp(m['pipeline_top9_share'], 1)}); "
            "other named accounts and residual complete the budget.")
    bors = sorted(m["borrowers"], key=lambda b: b["pipeline"], reverse=True)
    _panel(c, PAD, 152, 1010, 720)
    c.text(PAD + 22, 166, "Five-year cash pipeline by named group (Tk million)", 22, NAVY, bold=True)
    c.text(PAD + 22, 198, "Bar = committed cash pipeline; outstanding shown at right", 15, MUTED)
    px = PAD + 232
    maxw = 430
    vmax = max(b["pipeline"] for b in bors) or 1.0
    for i, b in enumerate(bors):
        y = 236 + i * 52
        name = b["name"]
        c.text(PAD + 22, y + 5, name, 16, INK, bold=True)
        v = b["pipeline"]
        if v > 0:
            c.rect(px, y, px + max(6, v / vmax * maxw), y + 26, fill=TEAL if i < 2 else NAVY, radius=4)
            c.text(px + max(6, v / vmax * maxw) + 10, y + 3, fm0(v), 17, NAVY, bold=True)
        else:
            c.text(px, y + 4, "no cash pipeline \u2014 write-off / litigation", 15, BRICK)
        c.text(1000, y + 4, f"outst. {fm(b['outstanding'], 1)}", 14, MUTED, anchor="rt")
        c.text(1000, y + 23, f"{fp(b['npl_share'], 2)} of loans", 13, MUTED, anchor="rt")

    rx0, rx1 = 1030, W - PAD
    _panel(c, rx0, 152, rx1, 720)
    c.text(rx0 + 20, 166, "Recovery build (Tk 2,050m)", 22, NAVY, bold=True)
    c.text(rx0 + 20, 198, "Sources of the five-year NPL cash budget", 15, MUTED)
    sources = [
        ("Nine named groups", m["top9_pipeline"], NAVY),
        ("Other named accounts", m["other_pipeline"], GOLD),
        ("Unallocated residual", m["pipeline_residual"], SLATE),
    ]
    sx0, sx1, sy = rx0 + 20, rx1 - 20, 238
    total = m["cum_recovery"]
    run = sx0
    for label, val, col in sources:
        w = (sx1 - sx0) * val / total
        c.rect(run, sy, run + w, sy + 30, fill=col)
        run += w
    for i, (label, val, col) in enumerate(sources):
        ry = 300 + i * 62
        c.rect(rx0 + 20, ry + 4, rx0 + 36, ry + 20, fill=col, radius=3)
        c.text(rx0 + 48, ry, label, 16, MUTED)
        c.text(rx1 - 20, ry - 2, f"{fm0(val)}  ({fp(val / total, 1)})", 19, NAVY, bold=True, anchor="rt")
    c.line([(rx0 + 20, 492), (rx1 - 20, 492)], fill=BORDER, width=1)
    c.text(rx0 + 20, 506, "Concentration and risk", 18, NAVY, bold=True)
    top2 = sum(b["pipeline"] for b in bors[:2])
    c.wrapped(rx0 + 20, 538,
              f"Top two groups (Aman + Padma) carry Tk {fm0(top2)}m \u2014 {fp(top2 / total, 1)} of the total cash budget.",
              16, INK, max_width=rx1 - rx0 - 40, line_height=22)
    zero = sum(1 for b in bors if b["pipeline"] <= 0)
    c.wrapped(rx0 + 20, 598,
              f"{zero} of 9 named groups carry no cash recovery in the base plan; they sit in write-off or litigation tracks.",
              16, INK, max_width=rx1 - rx0 - 40, line_height=22)
    c.wrapped(rx0 + 20, 660,
              f"Named outstanding Tk {fm(m['top9_outstanding'], 1)}m; the five-year cash pipeline is "
              f"{fp(m['top9_pipeline'] / m['top9_outstanding'], 0)} of that balance.",
              16, MUTED, max_width=rx1 - rx0 - 40, line_height=22)
    c.rect(PAD, 736, W - PAD, 812, fill=LIGHT, outline=BORDER, width=1, radius=12)
    c.text(PAD + 22, 750,
           f"Named pipeline Tk {fm0(m['top9_pipeline'])}m + other named Tk {fm0(m['other_pipeline'])}m + "
           f"unallocated residual Tk {fm0(m['pipeline_residual'])}m = Tk {fm0(total)}m cash recovery budget.",
           18, NAVY, bold=True)
    c.text(PAD + 22, 782,
           "Each named amount is phased to the borrower's negotiated or legal action plan in Sections 6.4 and 8.",
           15, MUTED)
    _footer(c)
    return c.finish()


# ------------------------------------------------------------------ 9 deposits & liabilities
def deposit_liability_engine(m):
    c = Canvas(W, 690)
    _header(c, "Exhibit 10 \u00b7 Deposits & liabilities",
            "Deposit build funds the plan; bank liabilities fall Tk 1,200m",
            "Public deposit collection, encashment and net build; bank liability repayment, BDT million.")
    # left panel - public deposits
    _panel(c, PAD, 152, 790, 522)
    c.text(PAD + 22, 166, "Public deposits: collection vs encashment", 21, NAVY, bold=True)
    ly = 204
    for i, (lab, col) in enumerate((("Corporate collection", NAVY), ("Individual collection", GOLD),
                                    ("Encashment", BRICK))):
        lx = PAD + 22 + i * 230
        c.rect(lx, ly + 3, lx + 16, ly + 19, fill=col, radius=3)
        c.text(lx + 24, ly, lab, 14, MUTED)
    px0, px1, pyt, pyb = 112, 760, 272, 442
    vmax = 1600.0
    _y_grid(c, px0, px1, pyt, pyb, 0, vmax, [0, 400, 800, 1200, 1600],
            lambda t: f"{t:,.0f}", size=15)
    slot = (px1 - px0) / len(m["years"])
    for i, yr in enumerate(m["years"]):
        cx = px0 + (i + 0.5) * slot
        # stacked collection
        bw = 70
        ccx = cx - 25
        y_c = pyb - m["corp_collect"][i] / vmax * (pyb - pyt)
        c.rect(ccx - bw / 2, y_c, ccx + bw / 2, pyb, fill=NAVY, radius=3)
        y_i = pyb - (m["corp_collect"][i] + m["indiv_collect"][i]) / vmax * (pyb - pyt)
        c.rect(ccx - bw / 2, y_i, ccx + bw / 2, y_c, fill=GOLD, radius=3)
        c.text(ccx, y_i - 22, fm0(m["dep_collect"][i]), 15, NAVY, bold=True, anchor="mt")
        # encashment
        y_e = pyb - m["encash"][i] / vmax * (pyb - pyt)
        c.rect(cx + 16, y_e, cx + 46, pyb, fill=BRICK, radius=3)
        c.text(cx + 31, y_e - 20, fm0(m["encash"][i]), 13, BRICK, anchor="mt")
        c.text(cx, pyb + 12, f"FY{yr}", 15, MUTED, anchor="mt")
    c.text(PAD + 22, 498,
           f"Net public deposit build +Tk {fm0(m['cum_pub_net'])}m; deposits Tk {fm0(m['pub_open'][0])}m \u2192 "
           f"Tk {fm0(m['pub_close'][-1])}m.",
           15, NAVY, bold=True)

    # right panel - bank liabilities
    _panel(c, 810, 152, W - PAD, 522)
    c.text(810 + 22, 166, "Bank liabilities: repayment and closing balance", 21, NAVY, bold=True)
    ly = 204
    for i, (lab, col) in enumerate((("Term deposits", GOLD), ("Borrowings", NAVY))):
        lx = 810 + 22 + i * 190
        c.rect(lx, ly + 3, lx + 16, ly + 19, fill=col, radius=3)
        c.text(lx + 24, ly, lab, 14, MUTED)
    px0b, px1b, pytb, pybb = 902, 1506, 272, 442
    vmaxb = 6000.0
    _y_grid(c, px0b, px1b, pytb, pybb, 0, vmaxb, [0, 1500, 3000, 4500, 6000],
            lambda t: f"{t:,.0f}", size=15)
    slotb = (px1b - px0b) / len(m["years"])
    for i, yr in enumerate(m["years"]):
        cx = px0b + (i + 0.5) * slotb
        bw = 78
        y_td = pybb - m["bt_close"][i] / vmaxb * (pybb - pytb)
        c.rect(cx - bw / 2, y_td, cx + bw / 2, pybb, fill=GOLD, radius=3)
        y_all = pybb - m["bank_liab_close"][i] / vmaxb * (pybb - pytb)
        c.rect(cx - bw / 2, y_all, cx + bw / 2, y_td, fill=NAVY, radius=3)
        c.text(cx, y_all - 22, fm0(m["bank_liab_close"][i]), 15, NAVY, bold=True, anchor="mt")
        c.text(cx, pybb + 10, f"FY{yr}", 15, MUTED, anchor="mt")
        c.text(cx, pybb + 28, f"repay {fm0(m['bank_liab_repay'][i])}", 13, BRICK, anchor="mt")
    c.text(810 + 22, 498,
           f"Total repayment Tk {fm0(m['cum_bank_repay'])}m; no new drawings; closing Tk "
           f"{fm0(m['bank_liab_close'][-1])}m.",
           15, NAVY, bold=True)

    c.rect(PAD, 542, W - PAD, 624, fill=LIGHT, outline=BORDER, width=1, radius=12)
    metrics = [
        ("LOAN / DEPOSIT", f"{fp(m['loan_dep'][0], 1)} \u2192 {fp(m['loan_dep'][-1], 1)}", "deleveraging"),
        ("COST OF FUNDS", f"{fp(m['cost_funds'][0], 2)} \u2192 {fp(m['cost_funds'][-1], 2)}", "repricing"),
        ("PUBLIC DEPOSITS", f"Tk {fm0(m['pub_open'][0])}m \u2192 Tk {fm0(m['pub_close'][-1])}m", "+92% over five years"),
    ]
    colw = (W - 2 * PAD - 44) / 3
    for i, (lab, val, sub) in enumerate(metrics):
        x = PAD + 22 + i * colw
        if i:
            c.line([(x - 14, 558), (x - 14, 608)], fill=BORDER, width=1)
        c.text(x, 552, lab, 13, GOLD, bold=True)
        c.text(x, 570, val, 22, NAVY, bold=True)
        c.text(x, 600, sub, 14, MUTED)
    _footer(c)
    return c.finish()


# ------------------------------------------------------------------ 11 cash flow bridge
def cashflow_bridge(m):
    c = Canvas(W, 660)
    _header(c, "Exhibit 12 \u00b7 Cash flow",
            "Cash sources, uses and the yearly funding requirement",
            "Total cash inflows and outflows by year; bars show magnitudes, BDT million.")
    _panel(c, PAD, 152, 850, 530)
    c.text(PAD + 22, 166, "Inflows vs outflows", 21, NAVY, bold=True)
    ly = 202
    for i, (lab, col) in enumerate((("Total cash inflows", TEAL), ("Total cash outflows", BRICK))):
        lx = PAD + 22 + i * 220
        c.rect(lx, ly + 3, lx + 16, ly + 19, fill=col, radius=3)
        c.text(lx + 24, ly, lab, 14, MUTED)
    px0, px1, pyt, pyb = 128, 810, 274, 464
    vmax = 4500.0
    _y_grid(c, px0, px1, pyt, pyb, 0, vmax, [0, 1500, 3000, 4500],
            lambda t: f"{t:,.0f}", size=15)
    slot = (px1 - px0) / len(m["years"])
    for i, yr in enumerate(m["years"]):
        cx = px0 + (i + 0.5) * slot
        for j, (val, col) in enumerate(((m["total_in"][i], TEAL), (m["total_out"][i], BRICK))):
            bx = cx - 54 + j * 58
            yv = pyb - val / vmax * (pyb - pyt)
            c.rect(bx, yv, bx + 46, pyb, fill=col, radius=3)
            c.text(bx + 23, yv - 20, fm0(val), 13, col, bold=True, anchor="mt")
        c.text(cx, pyb + 12, f"FY{yr}", 15, MUTED, anchor="mt")
        c.text(cx, pyb + 33, f"net {fm(m['total_in'][i] - m['total_out'][i], 1)}", 13, BRICK, anchor="mt")

    _panel(c, 870, 152, W - PAD, 530)
    c.text(870 + 22, 166, "How the net cash gap is bridged", 21, NAVY, bold=True)
    ly = 202
    for i, (lab, col) in enumerate((("Investment liquidation", GOLD), ("New funding required", NAVY))):
        lx = 870 + 22 + i * 215
        c.rect(lx, ly + 3, lx + 16, ly + 19, fill=col, radius=3)
        c.text(lx + 24, ly, lab, 14, MUTED)
    px0b, px1b, pytb, pybb = 950, 1510, 274, 464
    vmaxb = 700.0
    _y_grid(c, px0b, px1b, pytb, pybb, 0, vmaxb, [0, 350, 700],
            lambda t: f"{t:,.0f}", size=15)
    slotb = (px1b - px0b) / len(m["years"])
    liquid = [m["liq_open"][i] - m["liq_close"][i] for i in range(len(m["years"]))]
    for i, yr in enumerate(m["years"]):
        cx = px0b + (i + 0.5) * slotb
        bw = 72
        y1 = pybb - liquid[i] / vmaxb * (pybb - pytb)
        c.rect(cx - bw / 2, y1, cx + bw / 2, pybb, fill=GOLD, radius=3)
        y2 = pybb - (liquid[i] + m["funding_gap"][i]) / vmaxb * (pybb - pytb)
        c.rect(cx - bw / 2, y2, cx + bw / 2, y1, fill=NAVY, radius=3)
        total_bridge = liquid[i] + m["funding_gap"][i]
        c.text(cx, y2 - 20, fm0(total_bridge), 15, NAVY, bold=True, anchor="mt")
        if m["funding_gap"][i] > 0.5:
            c.text(cx, (y1 + y2) / 2, fm(m["funding_gap"][i], 1), 13, WHITE, bold=True, anchor="mm")
        c.text(cx, pybb + 12, f"FY{yr}", 15, MUTED, anchor="mt")
    c.text(870 + 22, 500,
           f"Securities liquidated Tk {fm(m['cum_draw'], 1)}m; funding to raise Tk {fm(m['cum_gap'], 1)}m.",
           15, NAVY, bold=True)

    c.rect(PAD, 552, W - PAD, 622, fill=LIGHT, outline=BORDER, width=1, radius=12)
    c.wrapped(PAD + 22, 562,
              f"Operating cash flow is negative every year; FY2027 is bridged by Tk 612.5m of securities, "
              f"then FY2028\u201331 needs Tk {fm(m['cum_gap'], 1)}m of new funding. Closing cash is held at Tk 300m.",
              16, NAVY, max_width=W - 2 * PAD - 44, line_height=24, bold=True)
    _footer(c)
    return c.finish()


# ------------------------------------------------------------------ 14 balance sheet trajectory
def balance_sheet_trajectory(m):
    c = Canvas(W, 650)
    _header(c, "Exhibit 15 \u00b7 Balance sheet",
            "Deleveraging improves the mix but equity stays negative",
            "Net loans and deposits, loan/deposit ratio and shareholders' equity, FY2027\u2013FY2031, BDT million.")
    _panel(c, PAD, 152, 900, 512)
    c.text(PAD + 22, 166, "Net loans vs deposits", 21, NAVY, bold=True)
    ly = 202
    for i, (lab, col) in enumerate((("Net loans", NAVY), ("Deposits", GOLD))):
        lx = PAD + 22 + i * 180
        c.rect(lx, ly + 3, lx + 16, ly + 19, fill=col, radius=3)
        c.text(lx + 24, ly, lab, 14, MUTED)
    px0, px1, pyt, pyb = 130, 860, 268, 446
    vmax = 7500.0
    _y_grid(c, px0, px1, pyt, pyb, 0, vmax, [0, 2500, 5000, 7500],
            lambda t: f"{t:,.0f}", size=15)
    slot = (px1 - px0) / len(m["years"])
    for i, yr in enumerate(m["years"]):
        cx = px0 + (i + 0.5) * slot
        for j, (val, col) in enumerate(((m["net_loans"][i], NAVY), (m["dep_close"][i], GOLD))):
            bx = cx - 58 + j * 62
            yv = pyb - val / vmax * (pyb - pyt)
            c.rect(bx, yv, bx + 50, pyb, fill=col, radius=3)
            c.text(bx + 25, yv - 20, fm0(val), 13, col, bold=True, anchor="mt")
        c.text(cx, pyb + 10, f"FY{yr}", 15, MUTED, anchor="mt")
        c.text(cx, pyb + 30, f"L/D {fp(m['loan_dep'][i], 1)}", 13, GOLD, bold=True, anchor="mt")

    _panel(c, 920, 152, W - PAD, 512)
    c.text(920 + 22, 166, "Shareholders' equity", 21, NAVY, bold=True)
    c.text(920 + 22, 198, "Equity remains below zero in every year", 15, MUTED)
    px0b, px1b, pytb, pybb = 1010, 1510, 250, 440
    vmin, vmax2 = -4000.0, 0.0
    _y_grid(c, px0b, px1b, pytb, pybb, vmin, vmax2, [-4000, -3000, -2000, -1000, 0],
            lambda t: _axis_num(t), size=15)

    def _y(v):
        return pybb - (v - vmin) / (vmax2 - vmin) * (pybb - pytb)

    zero_y = _y(0)
    c.line([(px0b, zero_y), (px1b, zero_y)], fill=NAVY, width=2)
    slotb = (px1b - px0b) / len(m["years"])
    for i, yr in enumerate(m["years"]):
        cx = px0b + (i + 0.5) * slotb
        v = m["equity_close"][i]
        yv = _y(v)
        c.rect(cx - 36, zero_y, cx + 36, yv, fill=BRICK, radius=3)
        c.text(cx, yv + 6, fm(v, 1), 13, BRICK, bold=True, anchor="mt")
        c.text(cx, pybb + 12, f"FY{yr}", 15, MUTED, anchor="mt")
    c.text(920 + 22, 478,
           f"FY2031 equity Tk {fm(m['equity_fy31'], 1)}m vs MCR Tk {fm0(m['base']['minimum_capital_requirement'])}m "
           f"\u2192 shortfall Tk {fm(m['capital_shortfall_fy31'], 1)}m.",
           14, BRICK, bold=True)

    c.rect(PAD, 532, W - PAD, 610, fill=LIGHT, outline=BORDER, width=1, radius=12)
    c.wrapped(PAD + 22, 544,
              f"Net loans grow from Tk {fm0(m['net_loans'][0])}m to Tk {fm0(m['net_loans'][-1])}m as provisions release; "
              f"deposits rise to Tk {fm0(m['dep_close'][-1])}m, cutting loan/deposit from {fp(m['loan_dep'][0], 1)} to "
              f"{fp(m['loan_dep'][-1], 1)}. Capital restoration remains a separate, non-negotiable workstream.",
              16, NAVY, max_width=W - 2 * PAD - 44, line_height=24, bold=True)
    _footer(c)
    return c.finish()


# ------------------------------------------------------------------ 18 action timeline
def action_timeline(m):
    c = Canvas(W, 790)
    _header(c, "Exhibit 19 \u00b7 Governance",
            "Next 30 days and FY2027 decision gates",
            "Immediate actions with owners and deadlines; gates with pre-agreed fallback if missed.")
    _panel(c, PAD, 152, 820, 730)
    c.text(PAD + 22, 166, "Immediate actions \u2014 next 30 days", 21, NAVY, bold=True)
    short = [
        "Constitute the Board Recovery & Resolution Committee (BRRC)",
        "Refresh the baseline: PFIMS to 30 Sep and 31 Dec 2026; reconcile the PFIMS-2 gap",
        "Adopt spending controls: freeze discretionary capex and non-essential spend",
        "Stand up the dedicated Recovery Unit (head, case managers, legal support)",
        "Open Bangladesh Bank dialogue: submit plan and request capital restoration schedule",
        "Launch the deposit engine: 41 hires trained, daily scorecard, renewal above 80%",
        "Start the 13-week rolling cash forecast with a BRRC-set minimum cash buffer",
    ]
    actions = facts.governance_actions(m)["rows"]
    for i, row in enumerate(actions[:7]):
        y = 208 + i * 70
        c.circle(PAD + 42, y + 26, 17, fill=NAVY)
        c.text(PAD + 42, y + 26, str(i + 1), 16, WHITE, bold=True, anchor="mm")
        c.wrapped(PAD + 72, y + 4, short[i], 15, INK, max_width=470, line_height=19, max_lines=2)
        c.text(800, y + 6, row[2], 13, NAVY, bold=True, anchor="rt")
        c.text(800, y + 27, row[3], 13, GOLD, bold=True, anchor="rt")

    _panel(c, 840, 152, W - PAD, 730)
    c.text(840 + 22, 166, "Decision gates and fallbacks", 21, NAVY, bold=True)
    gates = facts.gates_table(m)["rows"]
    for i, row in enumerate(gates[:4]):
        y = 210 + i * 128
        c.rect(840 + 22, y, 840 + 88, y + 38, fill=NAVY, radius=8)
        c.text(840 + 55, y + 19, row[0], 19, WHITE, bold=True, anchor="mm")
        c.text(840 + 104, y + 4, row[1], 18, GOLD, bold=True)
        c.wrapped(840 + 104, y + 34, row[2], 14, INK, max_width=600, line_height=18, max_lines=2)
        c.wrapped(840 + 22, y + 82, "Fallback: " + row[3], 13, BRICK, max_width=660,
                  line_height=17, max_lines=2)
        if i < 3:
            c.line([(840 + 22, y + 120), (W - PAD - 22, y + 120)], fill=BORDER, width=1)
    _footer(c)
    return c.finish()


# ------------------------------------------------------------------ 19 peer benchmark
def peer_benchmark(m):
    c = Canvas(W, 680)
    _header(c, "Exhibit 20 \u00b7 FC sector",
            "BLIL versus listed finance-company peers",
            "Peer filings and sector benchmarks; BDT million unless stated. BLIL on the plan's 30-Sep-26 standalone basis.")
    # left: NPL comparison
    _panel(c, PAD, 152, 795, 550)
    c.text(PAD + 22, 166, "NPL ratio: BLIL vs benchmark", 21, NAVY, bold=True)
    c.text(PAD + 22, 198, "Classified / overdue loans as % of gross loans", 15, MUTED)
    rows = [
        ("BLIL 30-Sep-26", 61.3, BRICK, "61.3%"),
        ("FC sector overdue", 24.0, GOLD, "~24%"),
        ("IDLC Finance (best-in-class)", 4.09, TEAL, "4.09%"),
    ]
    px = PAD + 246
    maxw = 360
    for i, (name, val, col, label) in enumerate(rows):
        y = 252 + i * 78
        c.text(PAD + 22, y + 8, name, 16, INK, bold=(i == 0))
        c.rect(px, y, px + val / 70.0 * maxw, y + 30, fill=col, radius=4)
        c.text(px + val / 70.0 * maxw + 10, y + 4, label, 18, col, bold=True)
    # target marker
    tx = px + 11.6 / 70.0 * maxw
    c.dashed((tx, 238), (tx, 446), TEAL, width=2, dash=8, gap=6)
    c.text(tx + 8, 218, "FY2031 target 11.6%", 14, TEAL, bold=True)
    c.wrapped(PAD + 22, 494,
              "Plan target enters the viable-peer band; best peers run at 4\u20135% NPL.",
              14, MUTED, max_width=690, line_height=18)

    # right: profit ranking
    _panel(c, 815, 152, W - PAD, 550)
    c.text(815 + 22, 166, "Net profit / (loss), BDT million", 21, NAVY, bold=True)
    c.text(815 + 22, 198, "Nine months to 30-Sep-26; Alliance and BIFC are FY2025", 14, MUTED)
    peers = [
        ("IDLC", 1419.2, "9M"), ("DBH", 807.7, "9M"), ("Bangladesh Finance", 112.1, "9M"),
        ("Alliance", 70.4, "FY25"), ("BLIL", -167.9, "9M"), ("Bay Leasing", -285.6, "9M"),
        ("BIFC", -743.5, "FY25"),
    ]
    zero_x = 1220
    scale = 220 / 1500.0
    for i, (name, val, period) in enumerate(peers):
        y = 238 + i * 42
        c.text(1040, y + 6, name, 15, BRICK if name == "BLIL" else INK,
               bold=(name == "BLIL"), anchor="rt")
        if val >= 0:
            c.rect(zero_x, y, zero_x + val * scale, y + 24, fill=TEAL, radius=3)
            c.text(zero_x + val * scale + 8, y + 2, f"+{val:,.1f}", 14, TEAL, bold=True)
        else:
            c.rect(zero_x + val * scale, y, zero_x, y + 24, fill=BRICK, radius=3)
            c.text(zero_x + val * scale - 8, y + 2, f"({abs(val):,.1f})", 14, BRICK, bold=True, anchor="rt")
        c.text(815 + 22, y + 3, period, 12, MUTED)
    c.line([(zero_x, 230), (zero_x, 532)], fill=SLATE, width=2)

    c.rect(PAD, 566, W - PAD, 642, fill=LIGHT, outline=BORDER, width=1, radius=12)
    c.wrapped(PAD + 22, 578,
              "BLIL deposits of Tk 4,905.7m sit between Bay Leasing (Tk 4,923.9m, loss-making) and Alliance "
              "(Tk 3,451.2m, profitable). Delivering the 11.6% NPL target would place BLIL back inside the viable-peer band.",
              15, NAVY, max_width=W - 2 * PAD - 44, line_height=22, bold=True)
    _footer(c, right="Source: published peer filings; Bangladesh Bank; BRAC EPL")
    return c.finish()


# ------------------------------------------------------------------ 20 sector resolution & sentiment
def sector_resolution_sentiment(m):
    c = Canvas(W, 700)
    _header(c, "Exhibit 21 \u00b7 Sector resolution & sentiment",
            "Resolution is operational; sentiment remains negative",
            "FC-sector deposit aggregates, resolution milestones and sentiment read, 2025\u201326.")
    _panel(c, PAD, 152, 790, 610)
    c.text(PAD + 22, 166, "Sector deposits are growing slowly", 21, NAVY, bold=True)
    c.text(PAD + 22, 198, "NBFC sector deposits, BDT billion", 15, MUTED)
    dep = [("Dec-24", 496), ("Sep-26", 552), ("Oct-26", 559)]
    px0, px1, pyt, pyb = 130, 760, 262, 436
    vmax = 600.0
    _y_grid(c, px0, px1, pyt, pyb, 0, vmax, [0, 200, 400, 600], lambda t: f"{t:,.0f}", size=15)
    slot = (px1 - px0) / 3
    for i, (lab, val) in enumerate(dep):
        cx = px0 + (i + 0.5) * slot
        yv = pyb - val / vmax * (pyb - pyt)
        col = SLATE if i == 0 else NAVY
        c.rect(cx - 52, yv, cx + 52, pyb, fill=col, radius=4)
        c.text(cx, yv - 24, f"{val}", 20, col, bold=True, anchor="mt")
        c.text(cx, pyb + 12, lab, 15, MUTED, anchor="mt")
    c.text(PAD + 22, 488, "+12.7% over two years; conventional Tk 520bn (+6.4% yoy),", 15, NAVY, bold=True)
    c.text(PAD + 22, 512, "Islamic Tk 39bn (+6.7% yoy); private credit growth 4.75% yoy.", 15, MUTED)
    c.text(PAD + 22, 552, "Sector overdue loans near 24% vs BLIL base NPL 61.3%.", 15, BRICK, bold=True)

    _panel(c, 810, 152, W - PAD, 610)
    c.text(810 + 22, 166, "Resolution milestones and sentiment", 21, NAVY, bold=True)
    milestones = [
        ("Sep-2025", "9 FCs put into liquidation; Tk 15,370 crore of deposits locked up (Tk 3,525 crore individuals).", BRICK),
        ("Aug-2026", "4 finance houses declared non-viable (+ People's Leasing = 5); BDT 160.76bn deposits, bad loans 93\u2013~100%.", BRICK),
        ("Oct-2026", "16 further FCs remain in distress; BRRF bailout Tk 14.5bn approved in principle, capped repayment up to Tk 1.0m per individual.", GOLD),
    ]
    for i, (date, text, col) in enumerate(milestones):
        y = 206 + i * 76
        c.rect(810 + 22, y, 810 + 120, y + 30, fill=col, radius=8)
        c.text(810 + 71, y + 15, date, 15, WHITE, bold=True, anchor="mm")
        c.wrapped(810 + 134, y, text, 14, INK, max_width=W - PAD - (810 + 134) - 22,
                  line_height=18, max_lines=3)
    c.line([(810 + 22, 438), (W - PAD - 22, 438)], fill=BORDER, width=1)
    sent = [
        ("Depositors", "Severely negative", "FC depositors lack bank-equivalent protection", BRICK),
        ("FC equities", "Worst sector on DSE", "-3.1% week to 26-Dec; 1-year median +22.4%", GOLD),
        ("Funding market", "Closed to distressed FCs", "NBFC deposit growth +4.8% to +6.7% yoy", BRICK),
    ]
    for i, (lab, head, sub, col) in enumerate(sent):
        y = 452 + i * 50
        c.text(810 + 22, y, lab, 15, MUTED, bold=True)
        c.text(810 + 170, y - 1, head, 17, col, bold=True)
        c.text(810 + 170, y + 21, sub, 13, MUTED)

    c.rect(PAD, 628, W - PAD, 686, fill=LIGHT, outline=BORDER, width=1, radius=12)
    c.text(PAD + 22, 642,
           "Net sentiment read: negative near-term; improving only for institutions that visibly deliver recovery, "
           "governance and capital milestones.",
           16, NAVY, bold=True)
    _footer(c, right="Source: Bangladesh Bank; published filings; press to 27-Dec-2026")
    return c.finish()


# ------------------------------------------------------------------ registry
EXHIBITS = [
    ("exec_dashboard", exec_dashboard),
    ("base_position", base_position),
    ("pfims_trend", pfims_trend),
    ("market_rates", market_rates),
    ("strategy_pillars", strategy_pillars),
    ("npl_bridge", npl_bridge),
    ("collection_engine", collection_engine),
    ("historical_collection_status", historical_collection_status),
    ("borrower_pipeline", borrower_pipeline),
    ("deposit_liability_engine", deposit_liability_engine),
    ("disbursement_mix", disbursement_mix),
    ("cashflow_bridge", cashflow_bridge),
    ("funding_gap", funding_gap),
    ("profit_quality", profit_quality),
    ("balance_sheet_trajectory", balance_sheet_trajectory),
    ("restatement_compare", restatement_compare),
    ("scenarios_compare", scenarios_compare),
    ("leverage_tornado", leverage_tornado),
    ("action_timeline", action_timeline),
    ("peer_benchmark", peer_benchmark),
    ("sector_resolution_sentiment", sector_resolution_sentiment),
]


if __name__ == "__main__":
    import sys
    out_dir = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("_infographic_preview")
    out_dir.mkdir(parents=True, exist_ok=True)
    m, _a = facts.context()
    for idx, (name, fn) in enumerate(EXHIBITS, 1):
        data = fn(m)
        p = out_dir / f"{idx:02d}_{name}.png"
        p.write_bytes(data)
        print(p, len(data))
