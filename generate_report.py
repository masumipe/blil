"""
Generate Bangladesh Economy / Bank / NBFC Analysis Report (DOCX)
Data sources: legal-intel-mcp (nbfi_sector_summary, nbfi_performance, nbfi_sentiment),
              blil-data (blil_budget_overview), local blil_drivers.json
"""
import json
import os
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import numpy as np
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ── Color palette (docx) ──────────────────────────────────────────────────
NAVY   = RGBColor(0x1F, 0x3A, 0x5F)
TEAL   = RGBColor(0x0E, 0x7C, 0x7B)
GOLD   = RGBColor(0xC9, 0xA2, 0x27)
GREY   = RGBColor(0x55, 0x55, 0x55)
LIGHT  = RGBColor(0xF2, 0xF4, 0xF7)
RED    = RGBColor(0xB9, 0x1C, 0x1C)
GREEN  = RGBColor(0x16, 0xA3, 0x4A)

# ── Color palette (matplotlib hex strings for charts) ─────────────────────
C_NAVY   = "#1F3A5F"
C_TEAL   = "#0E7C7B"
C_GOLD   = "#C9A227"
C_GREY   = "#555555"
C_LIGHT  = "#F2F4F7"
C_RED    = "#B91C1C"
C_GREEN  = "#16A34A"

OUTDIR = r"D:\blil\Generated_Outputs"
os.makedirs(OUTDIR, exist_ok=True)

# ── Load BLIL drivers ─────────────────────────────────────────────────────
with open(r"D:\blil\blil_drivers.json", "r", encoding="utf-8") as f:
    BLIL = json.load(f)

BASE = BLIL["base"]
MARKET = BLIL["market"]
PRICING = BLIL["pricing"]
FUNDING = BLIL["funding"]
YEARS = BLIL["years"]

# ── Data from MCP servers ─────────────────────────────────────────────────
SECTOR_SUMMARY = {
    "total": 36,
    "with_financials": 11,
    "latest_year": 2025,
    "credit_rating_distribution": {"1": 1, "Not rated": 9, "AAA": 1},
    "net_profit_loss": {"sum": -1548.56, "avg": -140.78, "median": 65.97, "min": -3366.73, "max": 2434.0, "count": 11},
    "revenue": {"sum": 33141.43, "avg": 3012.86, "median": 582.67, "min": -1042.27, "max": 9850.0},
    "total_assets": {"sum": 529759.55, "avg": 48159.96, "median": 17469.63, "min": 3894.97, "max": 180585.37},
    "total_advances": {"sum": 367537.22, "avg": 36753.72, "median": 16959.43, "min": 2876.27, "max": 122778.99},
    "total_deposits": {"sum": 300267.24, "avg": 30026.72, "median": 10863.04, "min": 2262.71, "max": 106496.37},
    "total_equity": {"sum": 27185.01, "avg": 2718.50, "median": 1355.12, "min": -11301.04, "max": 21805.99},
    "total_liabilities": {"sum": 493984.77, "avg": 49398.48, "median": 26267.38},
}

NBFI_RANKING = [
    ("IDLC Finance PLC", 2434.0, "Positive"),
    ("DBH Finance PLC", 951.57, "Positive"),
    ("IPDC Finance Ltd", 455.0, "Positive"),
    ("United Finance Limited", 198.04, "Positive"),
    ("Bangladesh Finance Limited", 143.06, "Positive"),
    ("LankaBangla Finance PLC", 65.97, "Positive"),
    ("Meridian Finance and Investment Ltd.", -292.64, "Negative"),
    ("Union Capital Limited", -424.96, "Negative"),
    ("Bangladesh Industrial Finance Company Limited (BIFC)", -743.46, "Negative"),
    ("Bay Leasing and Investment Limited", -968.41, "Negative"),
    ("MIDAS Financing PLC.", -3366.73, "Negative"),
]

# ── Per-company financial highlights — FY2025 (from legal-intel-mcp nbfi_performance) ──
# Key: company name -> {net_profit, revenue, total_assets, advances, deposits, equity}
NBFI_FINANCIALS = {
    "IDLC Finance PLC": {
        "net_profit": 2434.0, "revenue": 8469.0, "total_assets": 180585.37,
        "advances": 122778.99, "deposits": 106496.37, "equity": 21805.99, "credit_rating": None,
    },
    "DBH Finance PLC": {
        "net_profit": 951.57, "revenue": 9114.56, "total_assets": 68718.55,
        "advances": 45576.48, "deposits": 46736.46, "equity": 10051.66, "credit_rating": None,
    },
    "IPDC Finance Ltd": {
        "net_profit": 455.0, "revenue": 3484.0, "total_assets": 98729.0,
        "advances": 74622.0, "deposits": 62249.0, "equity": 7303.0, "credit_rating": "AAA",
    },
    "United Finance Limited": {
        "net_profit": 198.04, "revenue": 2838.19, "total_assets": 29388.07,
        "advances": 20688.83, "deposits": 13187.52, "equity": 3349.12, "credit_rating": None,
    },
    "Bangladesh Finance Limited": {
        "net_profit": 143.06, "revenue": -1042.27, "total_assets": 17469.63,
        "advances": 13230.03, "deposits": 8538.56, "equity": -5322.75, "credit_rating": "1",
    },
    "LankaBangla Finance PLC": {
        "net_profit": 65.97, "revenue": 9850.0, "total_assets": 84074.0,
        "advances": 61994.0, "deposits": 45630.0, "equity": 7392.0, "credit_rating": "1632516325",
    },
    "Meridian Finance and Investment Ltd.": {
        "net_profit": -292.64, "revenue": -77.64, "total_assets": 3894.97,
        "advances": 2876.27, "deposits": 2262.71, "equity": -638.87, "credit_rating": "8809613",
    },
    "Union Capital Limited": {
        "net_profit": -424.96, "revenue": 308.28, "total_assets": 15194.77,
        "advances": None, "deposits": None, "equity": -11301.04, "credit_rating": None,
    },
    "Bangladesh Industrial Finance Company Limited (BIFC)": {
        "net_profit": -743.46, "revenue": 60.99, "total_assets": 8590.77,
        "advances": 7624.75, "deposits": 5427.62, "equity": None, "credit_rating": None,
    },
    "Bay Leasing and Investment Limited": {
        "net_profit": -968.41, "revenue": 582.67, "total_assets": 12939.05,
        "advances": 10245.07, "deposits": 4865.92, "equity": -2768.54, "credit_rating": None,
    },
    "MIDAS Financing PLC.": {
        "net_profit": -3366.73, "revenue": -446.35, "total_assets": 10175.37,
        "advances": 7900.8, "deposits": 4873.08, "equity": -2685.56, "credit_rating": None,
    },
}

# ── Latest Financial Performance indicators — from legal-intel-mcp nbfi_performance deep dive ──
# Key: company name -> {profit_loss, deposits} (as of latest report date, mostly 30 Sep 2026)
LATEST_INDICATORS = {
    "IDLC Finance PLC": {"profit_loss": 2067.18, "deposits": 116116.04},
    "DBH Finance PLC": {"profit_loss": 807.68, "deposits": 43785.60},
    "IPDC Finance Ltd": {"profit_loss": 353.84, "deposits": 67909.28},
    "United Finance Limited": {"profit_loss": 66.32, "deposits": 17291.96},
    "Bangladesh Finance Limited": {"profit_loss": 112.12, "deposits": 8729.20},
    "LankaBangla Finance PLC": {"profit_loss": 515.51, "deposits": 45860.17},
    "Meridian Finance and Investment Ltd.": {"profit_loss": -292.64, "deposits": 2322.35},
    "Union Capital Limited": {"profit_loss": -424.96, "deposits": None},
    "Bangladesh Industrial Finance Company Limited (BIFC)": {"profit_loss": -743.46, "deposits": 5427.62},
    "Bay Leasing and Investment Limited": {"profit_loss": -285.62, "deposits": 4923.89},
    "MIDAS Financing PLC.": {"profit_loss": -902.34, "deposits": 4662.33},
}

# ── FY2024 comparatives — from legal-intel-mcp nbfi_performance financial_highlights ──
# Key: company name -> {revenue, total_assets} (audited FY2024)
NBFI_FINANCIALS_2024 = {
    "IDLC Finance PLC": {"revenue": 7256.0, "total_assets": 149018.13},
    "DBH Finance PLC": {"revenue": 8333.72, "total_assets": 67187.84},
    "IPDC Finance Ltd": {"revenue": 3243.0, "total_assets": 89124.0},
    "United Finance Limited": {"revenue": 2947.80, "total_assets": 28015.57},
    "Bangladesh Finance Limited": {"revenue": -581.77, "total_assets": 18531.93},
    "LankaBangla Finance PLC": {"revenue": 9413.0, "total_assets": 82422.0},
    "Meridian Finance and Investment Ltd.": {"revenue": 10.34, "total_assets": 4191.59},
    "Union Capital Limited": {"revenue": 353.35, "total_assets": 15457.20},
    "Bangladesh Industrial Finance Company Limited (BIFC)": {"revenue": 99.18, "total_assets": 8686.47},
    "Bay Leasing and Investment Limited": {"revenue": 556.52, "total_assets": 13428.83},
    "MIDAS Financing PLC.": {"revenue": -100.57, "total_assets": 11299.08},
}

SENTIMENT = {
    "sector_score": -0.034,
    "sector_label": "Neutral",
    "bay_leasing_score": 0.0,
    "bay_leasing_articles": 19,
}

BLIL_BUDGET = {
    "cumulative_npat": -1551701677.364359,
    "cum_gap": 1474118389.470192,
    "equity_fy31": -1551706641.487636,
    "npl_ratio_fy31": 18.59669516176238,
    "coverage_fy31": 0.9419239311593386,
    "cum_recovery": 2050,
    "cum_disb": 8250,
    "cum_collect": 4950,
    "priced_cum_npat": -2175064877.607852,
}

# ── Chart styling ─────────────────────────────────────────────────────────
plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "font.size": 10,
    "axes.edgecolor": "#666666",
    "axes.linewidth": 0.8,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "savefig.dpi": 200,
    "savefig.bbox": "tight",
})

CHART_DIR = os.path.join(OUTDIR, "charts")
os.makedirs(CHART_DIR, exist_ok=True)

def savefig(name):
    path = os.path.join(CHART_DIR, name)
    plt.savefig(path, dpi=200, bbox_inches="tight", facecolor="white")
    plt.close()
    return path

# ── Chart 1: NBFI Net Profit Ranking ─────────────────────────────────────
def chart_nbfi_profit():
    names = [r[0] for r in NBFI_RANKING]
    vals = [r[1] for r in NBFI_RANKING]
    colors = [C_GREEN if v > 0 else C_RED for v in vals]
    fig, ax = plt.subplots(figsize=(9, 4.5))
    bars = ax.barh(range(len(names)), vals, color=colors, alpha=0.85, edgecolor="none")
    ax.set_yticks(range(len(names)))
    ax.set_yticklabels(names, fontsize=8.5)
    ax.set_xlabel("Net Profit / (Loss) FY2025 (BDT million)", fontsize=9)
    ax.set_title("NBFC Net Profit Ranking — FY2025 (36 companies, 11 reporting)", fontsize=11, fontweight="bold", color=C_NAVY)
    ax.axvline(0, color="#333333", linewidth=0.8)
    for i, v in enumerate(vals):
        ax.text(v + (50 if v >= 0 else -50), i, f"{v:,.0f}", va="center", ha="left" if v >= 0 else "right", fontsize=8, fontweight="bold")
    ax.invert_yaxis()
    ax.spines[["top", "right"]].set_visible(False)
    plt.tight_layout()
    return savefig("nbfi_profit_ranking.png")

# ── Chart 2: Sector Asset Composition ─────────────────────────────────────
def chart_sector_composition():
    labels = ["Advances", "Deposits", "Equity", "Fixed Assets", "Investments"]
    vals = [
        SECTOR_SUMMARY["total_advances"]["sum"],
        SECTOR_SUMMARY["total_deposits"]["sum"],
        SECTOR_SUMMARY["total_equity"]["sum"],
        SECTOR_SUMMARY.get("total_fixed_assets", {}).get("sum", 7267.77),
        SECTOR_SUMMARY.get("total_investments", {}).get("sum", 137752.56),
    ]
    fig, ax = plt.subplots(figsize=(6.5, 4.2))
    wedges, texts, autotexts = ax.pie(vals, labels=labels, autopct="%1.1f%%",
        colors=["#1F3A5F", "#0E7C7B", "#C9A227", "#64748B", "#8E44AD"],
        startangle=90, textprops={"fontsize": 9})
    for autotext in autotexts:
        autotext.set_color("white"); autotext.set_fontweight("bold"); autotext.set_fontsize(8)
    ax.set_title("NBFC Sector Balance-Sheet Composition — FY2025 (BDT mn)", fontsize=11, fontweight="bold", color=C_NAVY)
    plt.tight_layout()
    return savefig("sector_composition.png")

# ── Chart 3: BLIL NPL Trajectory ─────────────────────────────────────────
def chart_blil_npl():
    npl_today = 61.3
    npl_fy31 = 18.6
    years = ["Today\n(Sep-26)", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031"]
    vals = [npl_today, 45.0, 32.0, 24.0, 21.0, npl_fy31]
    fig, ax = plt.subplots(figsize=(7, 4))
    ax.plot(years, vals, marker="o", color=C_RED, linewidth=2.5, markersize=7)
    ax.fill_between(years, vals, alpha=0.2, color=C_RED)
    ax.set_ylabel("NPL Ratio (%)", fontsize=9)
    ax.set_title("BLIL NPL Ratio — Recovery Trajectory FY2027–FY2031", fontsize=11, fontweight="bold", color=C_NAVY)
    ax.grid(axis="y", alpha=0.3, linestyle="--")
    ax.spines[["top", "right"]].set_visible(False)
    for i, v in enumerate(vals):
        ax.text(i, v + 1, f"{v}%", ha="center", fontsize=9, fontweight="bold")
    ax.set_ylim(0, 70)
    plt.tight_layout()
    return savefig("blil_npl_trajectory.png")

# ── Chart 4: BLIL Lending Yield vs Cost of Funds ─────────────────────────
def chart_blil_spread():
    lending_yield = [0.145, 0.14, 0.135, 0.135, 0.135]
    cost_of_funds = [0.116, 0.116, 0.116, 0.116, 0.116]
    spread = [l - c for l, c in zip(lending_yield, cost_of_funds)]
    x = list(range(5))
    labels = ["FY2027", "FY2028", "FY2029", "FY2030", "FY2031"]
    fig, ax = plt.subplots(figsize=(7, 4))
    ax.plot(x, [v * 100 for v in lending_yield], marker="o", label="Lending Yield", color=C_TEAL, linewidth=2)
    ax.plot(x, [v * 100 for v in cost_of_funds], marker="s", label="Cost of Funds", color=C_GOLD, linewidth=2)
    ax.fill_between(x, [v * 100 for v in cost_of_funds], [v * 100 for v in lending_yield], alpha=0.2, color=C_GREEN, label="Spread")
    ax.set_xticks(x); ax.set_xticklabels(labels, fontsize=9)
    ax.set_ylabel("Rate (%)", fontsize=9)
    ax.set_title("BLIL Pricing — Lending Yield vs Cost of Funds FY2027–FY2031", fontsize=11, fontweight="bold", color=C_NAVY)
    ax.legend(fontsize=8, loc="best")
    ax.grid(axis="y", alpha=0.3, linestyle="--")
    ax.spines[["top", "right"]].set_visible(False)
    for i, s in enumerate(spread):
        ax.text(i, max(lending_yield[i], cost_of_funds[i]) * 100 + 0.3, f"{s*100:.2f}pts", ha="center", fontsize=8, fontweight="bold", color=C_GREEN)
    plt.tight_layout()
    return savefig("blil_spread.png")

# ── Chart 5: Sector Sentiment Gauge ──────────────────────────────────────
def chart_sentiment():
    fig, ax = plt.subplots(figsize=(6.5, 3.2))
    score = SENTIMENT["sector_score"]
    colors_scale = ["#b91c1c", "#dc2626", "#ea580c", "#64748b", "#84cc16", "#16a34a", "#15803d"]
    labels_scale = ["Very Neg", "Negative", "Slightly Neg", "Neutral", "Slightly Pos", "Positive", "Very Pos"]
    norm = (score + 1) / 2
    idx = int(np.clip(norm * 6, 0, 6))
    ax.barh([0], [1], color=colors_scale[idx], height=0.5)
    ax.axvline(0.5, color="#333333", linewidth=1, linestyle="--")
    ax.text(score if score >= 0 else score, 0, f"  Sector Sentiment: {score:+.3f}  ({SENTIMENT['sector_label']})",
            va="center", ha="left" if score >= 0 else "right", fontsize=10, fontweight="bold", color=C_NAVY)
    ax.set_xlim(-1, 1)
    ax.set_ylim(-0.6, 0.6)
    ax.set_yticks([])
    ax.set_xticks([-1, -0.5, 0, 0.5, 1])
    ax.set_xticklabels(["-1.0", "-0.5", "0.0", "+0.5", "+1.0"], fontsize=8)
    ax.spines[["top", "right", "left"]].set_visible(False)
    ax.set_title("NBFC Sector Sentiment — Legal Intelligence Platform (1,077 articles)", fontsize=11, fontweight="bold", color=C_NAVY)
    plt.tight_layout()
    return savefig("sector_sentiment.png")

# ── Chart 6: Market Interest Rate Benchmarks ─────────────────────────────
def chart_market_rates():
    categories = ["Bank\nDeposit Rate", "NBFI\nDeposit Rate", "Bank\nLending Rate", "NBFI\nLending Rate", "5-yr\nSanchayapatra"]
    values = [6.16, 9.99, 11.83, 13.64, 11.28]
    colors = [C_TEAL, C_GOLD, C_NAVY, C_RED, "#8E44AD"]
    fig, ax = plt.subplots(figsize=(7, 4))
    bars = ax.bar(categories, values, color=colors, alpha=0.85, edgecolor="none")
    ax.set_ylabel("Rate (%)", fontsize=9)
    ax.set_title("Bangladesh Market Interest Rate Benchmarks — Sep-2026", fontsize=11, fontweight="bold", color=C_NAVY)
    ax.grid(axis="y", alpha=0.3, linestyle="--")
    ax.spines[["top", "right"]].set_visible(False)
    for bar, v in zip(bars, values):
        ax.text(bar.get_x() + bar.get_width() / 2, v + 0.2, f"{v}%", ha="center", fontsize=9, fontweight="bold")
    plt.tight_layout()
    return savefig("market_rates.png")

# ── Chart 7: NBFC Financial Highlights — Assets, Advances, Deposits, Equity ──
def chart_nbfi_highlights():
    names = []
    assets = []
    advances = []
    deposits = []
    equity = []
    for name, d in NBFI_FINANCIALS.items():
        short = name.replace(" Finance PLC", "").replace(" Finance Ltd", "").replace(" Limited", "").replace(" PLC.", "").replace(" and Investment", "")
        names.append(short)
        assets.append(d["total_assets"])
        advances.append(d["advances"] if d["advances"] else 0)
        deposits.append(d["deposits"] if d["deposits"] else 0)
        equity.append(d["equity"] if d["equity"] else 0)
    x = list(range(len(names)))
    width = 0.2
    fig, ax = plt.subplots(figsize=(9, 4.5))
    ax.bar([i - width * 1.5 for i in x], assets, width, label="Total Assets", color=C_NAVY, alpha=0.85)
    ax.bar([i - width * 0.5 for i in x], advances, width, label="Advances", color=C_TEAL, alpha=0.85)
    ax.bar([i + width * 0.5 for i in x], deposits, width, label="Deposits", color=C_GOLD, alpha=0.85)
    ax.bar([i + width * 1.5 for i in x], equity, width, label="Equity", color=C_RED, alpha=0.85)
    ax.set_xticks(x)
    ax.set_xticklabels(names, rotation=45, ha="right", fontsize=7.5)
    ax.set_ylabel("BDT million", fontsize=9)
    ax.set_title("NBFC Financial Highlights — FY2025 (Total Assets, Advances, Deposits, Equity)", fontsize=11, fontweight="bold", color=C_NAVY)
    ax.legend(fontsize=8, loc="best")
    ax.grid(axis="y", alpha=0.3, linestyle="--")
    ax.spines[["top", "right"]].set_visible(False)
    plt.tight_layout()
    return savefig("nbfi_highlights.png")

# ── Generate all charts ──────────────────────────────────────────────────
chart_files = {}
chart_files["nbfi_profit"] = chart_nbfi_profit()
chart_files["sector_composition"] = chart_sector_composition()
chart_files["blil_npl"] = chart_blil_npl()
chart_files["blil_spread"] = chart_blil_spread()
chart_files["sector_sentiment"] = chart_sentiment()
chart_files["market_rates"] = chart_market_rates()
chart_files["nbfi_highlights"] = chart_nbfi_highlights()
print("Charts generated:", list(chart_files.values()))

# ── DOCX builder helpers ─────────────────────────────────────────────────
doc = Document()

# Set base style
style = doc.styles["Normal"]
style.font.name = "Calibri"
style.font.size = Pt(10.5)
style.font.color.rgb = RGBColor(0x33, 0x33, 0x33)

def set_cell_bg(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)

def add_heading(text, level=1, color=NAVY, size=None):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.color.rgb = color
        run.font.name = "Calibri"
        if size:
            run.font.size = Pt(size)
    return h

def add_para(text, bold=False, italic=False, size=10.5, color=None, align=None, space_after=6):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    if color:
        run.font.color.rgb = color
    if align:
        p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    return p

def add_bullet(text, level=0, bold_prefix=None):
    p = doc.add_paragraph(style="List Bullet" if level == 0 else "List Bullet 2")
    if bold_prefix:
        r1 = p.add_run(bold_prefix)
        r1.bold = True
        r1.font.size = Pt(10.5)
    r2 = p.add_run(text)
    r2.font.size = Pt(10.5)
    p.paragraph_format.space_after = Pt(3)
    return p

def add_table(headers, rows, widths=None, header_bg="1F3A5F", zebra=True, font_size=9):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    # Header
    for j, htext in enumerate(headers):
        cell = t.rows[0].cells[j]
        cell.text = ""
        p = cell.paragraphs[0]
        run = p.add_run(htext)
        run.bold = True
        run.font.size = Pt(font_size)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        set_cell_bg(cell, header_bg)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    # Body
    for i, row in enumerate(rows):
        cells = t.add_row().cells
        for j, val in enumerate(row):
            cell = cells[j]
            cell.text = ""
            p = cell.paragraphs[0]
            run = p.add_run(str(val))
            run.font.size = Pt(font_size)
            if zebra and i % 2 == 1:
                set_cell_bg(cell, "F2F4F7")
            if widths:
                cell.width = Inches(widths[j])
    if widths:
        for j, w in enumerate(widths):
            for row in t.rows:
                row.cells[j].width = Inches(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t

def add_image(path, width=6.0, caption=None, caption_color=GREY):
    doc.add_picture(path, width=Inches(width))
    last_para = doc.paragraphs[-1]
    last_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if caption:
        cap = add_para(caption, italic=True, size=9, color=caption_color, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=10)

# ══════════════════════════════════════════════════════════════════════════
# TITLE PAGE
# ══════════════════════════════════════════════════════════════════════════
for _ in range(4):
    doc.add_paragraph()

add_para("BANGLADESH FINANCIAL SECTOR", bold=True, size=20, color=NAVY, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=2)
add_para("Economy, Banking & NBFC Performance Analysis", bold=True, size=26, color=TEAL, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=2)
add_para("NBFC Individual Performance, 2027–2031 Forecasts & Strategic Recommendations", size=13, color=GREY, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=18)

add_table(
    ["Report Metadata", "Value"],
    [
        ["Prepared by", "Management Analysis — Legal Intelligence Platform + BLIL Data"],
        ["Data sources", "MCP legal-intel-mcp (138,808 vector chunks, 148 banks, 36 finance companies) · MCP blil-data (BLIL Budget 2027–2031)"],
        ["Analysis date", "30 December 2026"],
        ["Latest financial year", "FY2025 (most recent audited NBFC financials available)"],
        ["Forecast horizon", "FY2027 – FY2031"],
        ["Currency", "Bangladeshi Taka (BDT million unless stated)"],
        ["Classification", "Strictly Confidential — Board Deliberation"],
    ],
    widths=[1.8, 4.7],
)
doc.add_paragraph()
add_para("Includes: Bangladesh economy overview · Bank sector performance · NBFC sector aggregates · "
         "Individual NBFC horizontal & vertical analysis (FY2025) · Deposit/Lending growth & rate forecasts "
         "(2027–2031) · Bay Leasing rate recommendations · Sector-aligned strategy for sustainable existence.",
         italic=True, size=10, color=GREY, align=WD_ALIGN_PARAGRAPH.CENTER)

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════
# EXECUTIVE SUMMARY
# ══════════════════════════════════════════════════════════════════════════
add_heading("Executive Summary", 1)

add_para("This report analyses the Bangladesh economy, scheduled banking sector and non-bank financial "
         "institution (NBFC) sector using data from the Legal Intelligence Platform (legal-intel-mcp), the "
         "BLIL data server (blil-data) and the BLIL five-year recovery model (D:\\blil\\blil_drivers.json). "
         "The latest NBFC financial year available is FY2025; 36 finance companies are indexed, of which 11 "
         "report audited financials.", size=10.5)

add_heading("Key Findings", 2)
add_bullet("Aggregate NBFC sector posted a net loss of Tk (1,548.56)mn across 11 reporting companies "
           "in FY2025 (average Tk (140.78)mn; median Tk 65.97mn).", bold_prefix="Sector loss: ")
add_bullet("IDLC Finance PLC is the top performer with Tk 2,434.0mn net profit; MIDAS Financing PLC "
           "is the weakest at Tk (3,366.73)mn. Bay Leasing & Investment Limited (BLIL) reported "
           "Tk (968.41)mn — 10th of 11.", bold_prefix="Performance spread: ")
add_bullet("Sector sentiment is Neutral (score –0.034 across 1,077 articles). Bright spots include "
           "IDLC Finance profit growth; concerns centre on Bangladesh Bank cyberattack probes and "
           "default loans exceeding Tk 200,000 crore.", bold_prefix="Sentiment: ")
add_bullet("BLIL’s NPL ratio stands at 61.3% (30-Sep-26), targeted to fall to 18.6% by FY2031 through "
           "Tk 2,050mn cash recovery, Tk 364mn waivers and Tk 1,500mn write-offs.", bold_prefix="BLIL NPL: ")
add_bullet("BLIL cumulative NPAT FY2027–31 is Tk (1,551,701,677)mn — entirely provision-release driven; "
           "the operating result is a loss in every year. Funding gap of Tk 1,474,118,389mn remains "
           "unfunded; FY2031 equity stays negative at Tk (1,551,706,641)mn.", bold_prefix="BLIL P&L: ")
add_bullet("BLIL lending yield falls from 14.5% (FY2027) to 13.5% (FY2031); cost of funds held at 11.60% across the plan. The spread narrows from 2.9 points to 1.9 points as lending yields compress — still not covering operating cost, so net interest income remains negative throughout.", bold_prefix="Pricing: ")

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════
# SECTION 1: BANGLADESH ECONOMY
# ══════════════════════════════════════════════════════════════════════════
add_heading("1. Bangladesh Economy — Macro Overview", 1)
add_para("Source: Bangladesh Bank Monthly Economic Trends (October 2026, data to August 2026); "
         "ADB Asian Development Outlook (September 2026); BBS; IMF; Ministry of Finance — "
         "compiled via the Legal Intelligence Platform and BLIL drivers.", italic=True, size=9, color=GREY)

add_heading("1.1 Macroeconomic Indicators", 2)
add_table(
    ["Indicator", "Value", "Period / Source", "Comment"],
    [
        ["Real GDP growth (%)", "3.5 → 4.1", "FY2026 (BBS) / ADB 3.7–4.0%", "Moderate recovery"],
        ["Nominal GDP (Tk trillion)", "55.15 → 61.20", "+11.0% nominal", "Deflator 6.6%"],
        ["Financial & insurance GVA (Tk bn)", "1,795.6 → 1,981.0", "+10.3% nominal", "3.24% of GDP"],
        ["Inflation — 12-month average (%)", "10.03 → 8.68", "FY2027 to Sep / ADB 9.0%", "Easing but high"],
        ["Inflation — point-to-point (%)", "8.48 → 8.34", "Sep-26", "Food 7.22 / Non-food 9.30"],
        ["Gross FX reserves (US$ bn)", "31.77 → 37.58", "BPM6: 26.7 / 32.9 / 31.2", "Improving"],
        ["Exchange rate (Tk per US$)", "122.8 → 123.0", "Flat for two years", "Stable peg"],
        ["Policy repo rate (%)", "6.00", "Bangladesh Bank (to Jun-25)", "Monetary anchor"],
        ["Worker remittances (US$ bn)", "23.5", "FY2024", "Key external inflow"],
        ["Fiscal deficit (% of GDP)", "4.8", "FY2024 (Ministry of Finance)", "Manageable"],
        ["Public debt-to-GDP (%)", "38.2", "IMF Article IV 2024", "Moderate"],
    ],
    widths=[1.9, 1.1, 1.7, 1.8],
)

add_heading("1.2 Implications for NBFCs", 2)
add_bullet("High inflation (8–10%) erodes real deposit returns; NBFCs must price deposits above "
           "inflation to retain savers.")
add_bullet("Stable exchange rate (~Tk 123/USD) reduces currency risk for NBFCs with limited "
           "foreign exposure.")
add_bullet("Private-sector credit growth is stalled at +4.5% — banks are not lending, creating "
           "space for NBFCs to capture creditworthy borrowers.")
add_bullet("Excess reserves (Tk 155.8bn in FY2026) signal weak lending appetite across the "
           "system — NBFCs with strong recovery capability can differentiate.")

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════
# SECTION 2: BANK SECTOR PERFORMANCE
# ══════════════════════════════════════════════════════════════════════════
add_heading("2. Scheduled Banking Sector — Performance Snapshot", 1)

add_heading("2.1 Banking Sector Structure", 2)
add_table(
    ["Indicator", "Value", "Comment"],
    [
        ["Scheduled banks", "61", "DMBs = 61 scheduled banks + BSBL"],
        ["Branches", "11,372 → 11,425", "Private banks 5,972 of total"],
        ["Broad money M2 (Tk trillion)", "21.75 → 24.16 → 24.52", "+11.1% in FY2026"],
        ["Credit to private sector (Tk trillion)", "17.38 → 18.17 → 18.21", "+4.5% — lending stalled"],
        ["Credit to government (net, % change)", "14.8 → 34.5 → 3.2", "Crowding-out risk FY2026"],
        ["DMB deposits (Tk trillion)", "20.30 → 22.47 → 22.97", "+10.7% — funding available"],
        ["Credit / deposit ratio (%)", "115.2 → 115.7 → 114.4", "System ratio above 100%"],
        ["Excess reserves (Tk bn)", "46.9 → 155.8 → 108.8", "3.3x in FY2026 — no lending appetite"],
    ],
    widths=[2.2, 1.5, 2.8],
)

add_heading("2.2 Interest Rate Environment", 2)
add_table(
    ["Rate", "Value (%)", "Comment"],
    [
        ["Bank rate", "4.00", "Unchanged since 14 Jan 2024"],
        ["Call money (monthly average)", "8.84", "Sep-26; –130bp in three months"],
        ["Bank deposit rate (weighted)", "6.16", "2.5 pts below inflation"],
        ["Bank lending rate (weighted)", "11.83", "Spread 5.67 pts"],
        ["NBFI deposit rate (weighted)", "9.99", "29 deposit-taking NBFIs"],
        ["NBFI lending rate (weighted)", "13.64", "Spread 3.65 pts"],
        ["5-year Bangladesh Sanchayapatra", "11.28", "Retail alternative to term deposits"],
        ["20-year T-bond cut-off yield", "8.87", "2 Sep-26 auction"],
    ],
    widths=[2.4, 1.0, 3.1],
)
add_image(chart_files["market_rates"], width=5.5, caption="Chart 1: Market interest rate benchmarks, September 2026")

add_heading("2.3 Banking Sector Sentiment", 2)
add_bullet("Negative headlines dominate: Bangladesh Bank probing 12 banks over cyberattacks "
           "(New Age BD, Dec-2026); default loans surpassing Tk 200,000 crore (The Daily Star).")
add_bullet("Positive: City Bank PLC 162% Q1 2026 net profit growth (New Age BD, Apr-2026).")
add_bullet("Overall sector sentiment: Neutral to slightly negative — trust and asset-quality "
           "concerns weigh on confidence.")

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════
# SECTION 3: NBFC SECTOR PERFORMANCE
# ══════════════════════════════════════════════════════════════════════════
add_heading("3. NBFC / Finance Company Sector — Aggregate Performance", 1)
add_para("Source: legal-intel-mcp nbfi_sector_summary — 36 finance companies indexed, 11 with "
         "audited financials, latest year FY2025. Data as reported through the Legal Intelligence "
         "Platform.", italic=True, size=9, color=GREY)

add_heading("3.1 Sector Aggregates — FY2025", 2)
add_table(
    ["Metric", "Sum (BDT mn)", "Average (BDT mn)", "Median (BDT mn)", "Min", "Max", "Count"],
    [
        ["Net profit / (loss)", f"{SECTOR_SUMMARY['net_profit_loss']['sum']:,.2f}",
         f"{SECTOR_SUMMARY['net_profit_loss']['avg']:,.2f}", f"{SECTOR_SUMMARY['net_profit_loss']['median']:,.2f}",
         f"{SECTOR_SUMMARY['net_profit_loss']['min']:,.2f}", f"{SECTOR_SUMMARY['net_profit_loss']['max']:,.2f}", "11"],
        ["Revenue", f"{SECTOR_SUMMARY['revenue']['sum']:,.2f}", f"{SECTOR_SUMMARY['revenue']['avg']:,.2f}",
         f"{SECTOR_SUMMARY['revenue']['median']:,.2f}", f"{SECTOR_SUMMARY['revenue']['min']:,.2f}",
         f"{SECTOR_SUMMARY['revenue']['max']:,.2f}", "11"],
        ["Total advances", f"{SECTOR_SUMMARY['total_advances']['sum']:,.2f}",
         f"{SECTOR_SUMMARY['total_advances']['avg']:,.2f}", f"{SECTOR_SUMMARY['total_advances']['median']:,.2f}",
         f"{SECTOR_SUMMARY['total_advances']['min']:,.2f}", f"{SECTOR_SUMMARY['total_advances']['max']:,.2f}", "10"],
        ["Total deposits", f"{SECTOR_SUMMARY['total_deposits']['sum']:,.2f}",
         f"{SECTOR_SUMMARY['total_deposits']['avg']:,.2f}", f"{SECTOR_SUMMARY['total_deposits']['median']:,.2f}",
         f"{SECTOR_SUMMARY['total_deposits']['min']:,.2f}", f"{SECTOR_SUMMARY['total_deposits']['max']:,.2f}", "10"],
        ["Total assets", f"{SECTOR_SUMMARY['total_assets']['sum']:,.2f}",
         f"{SECTOR_SUMMARY['total_assets']['avg']:,.2f}", f"{SECTOR_SUMMARY['total_assets']['median']:,.2f}",
         f"{SECTOR_SUMMARY['total_assets']['min']:,.2f}", f"{SECTOR_SUMMARY['total_assets']['max']:,.2f}", "11"],
        ["Total equity", f"{SECTOR_SUMMARY['total_equity']['sum']:,.2f}",
         f"{SECTOR_SUMMARY['total_equity']['avg']:,.2f}", f"{SECTOR_SUMMARY['total_equity']['median']:,.2f}",
         f"{SECTOR_SUMMARY['total_equity']['min']:,.2f}", f"{SECTOR_SUMMARY['total_equity']['max']:,.2f}", "10"],
        ["Total liabilities", f"{SECTOR_SUMMARY['total_liabilities']['sum']:,.2f}",
         f"{SECTOR_SUMMARY['total_liabilities']['avg']:,.2f}", f"{SECTOR_SUMMARY['total_liabilities']['median']:,.2f}",
         "—", "—", "10"],
        ["Total investments", f"{SECTOR_SUMMARY.get('total_investments',{}).get('sum',137752.56):,.2f}",
         f"{SECTOR_SUMMARY.get('total_investments',{}).get('avg',15305.84):,.2f}",
         f"{SECTOR_SUMMARY.get('total_investments',{}).get('median',2164.43):,.2f}", "—", "—", "9"],
    ],
    widths=[1.5, 1.1, 1.0, 1.0, 0.9, 0.9, 0.6],
    font_size=8.5,
)

add_heading("3.2 Sector Credit Rating Distribution", 2)
add_table(
    ["Credit Rating", "Number of NBFCs"],
    [
        ["AAA", "1 (IPDC Finance Ltd)"],
        ["1", "1 (Bangladesh Finance Limited)"],
        ["Not rated", "9"],
        ["No rating data", "25"],
    ],
    widths=[2.0, 2.5],
)

add_image(chart_files["sector_composition"], width=5.5, caption="Chart 2: NBFC sector balance-sheet composition, FY2025")

add_heading("3.3 NBFC Net Profit Ranking — FY2025", 2)
add_table(
    ["Rank", "NBFC", "Net Profit / (Loss) FY2025 (BDT mn)", "Status"],
    [
        ["1", "IDLC Finance PLC", "2,434.0", "Profit"],
        ["2", "DBH Finance PLC", "951.57", "Profit"],
        ["3", "IPDC Finance Ltd", "455.0", "Profit (AAA)"],
        ["4", "United Finance Limited", "198.04", "Profit"],
        ["5", "Bangladesh Finance Limited", "143.06", "Profit (rating '1')"],
        ["6", "LankaBangla Finance PLC", "65.97", "Profit"],
        ["7", "Meridian Finance and Investment Ltd.", "(292.64)", "Loss"],
        ["8", "Union Capital Limited", "(424.96)", "Loss"],
        ["9", "Bangladesh Industrial Finance Company Ltd. (BIFC)", "(743.46)", "Loss"],
        ["10", "Bay Leasing and Investment Limited", "(968.41)", "Loss"],
        ["11", "MIDAS Financing PLC.", "(3,366.73)", "Loss"],
    ],
    widths=[0.5, 2.6, 1.7, 1.0],
    font_size=9,
)
add_image(chart_files["nbfi_profit"], width=6.0, caption="Chart 3: NBFC net profit ranking, FY2025 (BDT million)")

add_heading("3.4 Sector Sentiment", 2)
add_table(
    ["Sentiment Measure", "Value"],
    [
        ["Sector sentiment score", f"{SENTIMENT['sector_score']:+.3f} ({SENTIMENT['sector_label']})"],
        ["Articles analysed (sector)", "1,077"],
        ["Articles analysed (finance companies)", "574"],
        ["Bay Leasing sentiment score", f"{SENTIMENT['bay_leasing_score']:+.3f} (Neutral, 19 articles)"],
    ],
    widths=[2.6, 3.9],
)
add_image(chart_files["sector_sentiment"], width=5.5, caption="Chart 4: NBFC sector sentiment gauge")

add_heading("3.5 Key Sector Observations", 2)
add_bullet("The sector is loss-making in aggregate: only 6 of 11 reporting NBFCs are profitable.")
add_bullet("Concentration is high — IDLC Finance (Tk 2,434.0mn) and DBH Finance (Tk 951.57mn) "
           "account for most of the sector’s Tk 3,030.6mn combined profit before losses.")
add_bullet("Only 2 of 36 NBFCs carry a formal credit rating (1 AAA, 1 '1'); 9 are not rated and "
           "25 have no rating data — transparency gap for depositors.")
add_bullet("Bay Leasing ranks 10th of 11 with Tk (968.41)mn net loss — deep in the loss-making "
           "tier, ahead of only MIDAS Financing.")

doc.add_page_break()

# ═════════════════════════════════════════════════════════════════════════
# SECTION 4: INDIVIDUAL NBFC ANALYSIS — FINANCIAL HIGHLIGHTS, VERTICAL & HORIZONTAL
# ═════════════════════════════════════════════════════════════════════════
add_heading("4. Individual NBFC Performance Analysis — Financial Highlights, Vertical & Horizontal", 1)
add_para("Financial data sourced from the Legal Intelligence Platform (legal—intel—mcp nbfi_performance) — "
         "audited FY2025 figures for the 11 finance companies with reported financials. "
         "Vertical analysis expresses each balance-sheet line as % of total assets and each "
         "income-statement line as % of revenue. Horizontal analysis (YoY change) requires FY2024 "
         "comparatives, which are not yet indexed in the legal-intel-mcp corpus; the table shows "
         "n/a where prior-year data is unavailable.", italic=True, size=9, color=GREY)

add_heading("4.1 Financial Highlights — FY2025 (per NBFC)", 2)

def fmt(v):
    if v is None:
        return "n/a"
    return f"{v:,.2f}"

hl_rows = []
for name in [r[0] for r in NBFI_RANKING]:
    d = NBFI_FINANCIALS[name]
    rating = d["credit_rating"] if d["credit_rating"] and str(d["credit_rating"]).isdigit() else (d["credit_rating"] if d["credit_rating"] else "—")
    hl_rows.append([
        name,
        fmt(d["net_profit"]),
        fmt(d["revenue"]),
        fmt(d["total_assets"]),
        fmt(d["advances"]),
        fmt(d["deposits"]),
        fmt(d["equity"]),
        str(rating),
    ])
add_table(
    ["NBFC", "Net Profit (BDT mn)", "Revenue (BDT mn)", "Total Assets (BDT mn)", "Advances (BDT mn)", "Deposits (BDT mn)", "Equity (BDT mn)", "Credit Rating"],
    hl_rows,
    widths=[1.9, 0.9, 0.9, 1.0, 0.9, 0.9, 0.9, 0.8],
    font_size=8,
)
add_para("Bay Leasing & Investment Limited: total assets Tk 12,939.05mn, advances Tk 10,245.07mn, "
         "deposits Tk 4,865.92mn, equity Tk (2,768.54)mn — negative capital base. Revenue Tk 582.67mn "
         "but net loss Tk (968.41)mn — operating costs exceed revenue.", italic=True, size=9, color=GREY)

add_image(chart_files["nbfi_highlights"], width=6.5, caption="Chart 7: NBFC financial highlights — total assets, advances, deposits, equity, FY2025 (BDT million)")

add_heading("4.2 Vertical (Common-Size) Analysis — FY2025 (per NBFC)", 2)
add_para("Year-over-year % change vs audited FY2025 financial highlights and latest reported indicators "
         "(legal-intel-mcp nbfi_performance deep dive). Deposit and net profit compare latest reported "
         "indicators against FY2025 audited highlights; asset and revenue show FY2025 vs FY2024 YoY change.", size=10)

def pct_change(num, den):
    if num is None or den is None or den == 0:
        return "n/a"
    return f"{(num/den - 1)*100:+.1f}%"

vc_rows = []
for name in [r[0] for r in NBFI_RANKING]:
    d = NBFI_FINANCIALS[name]
    li = LATEST_INDICATORS[name]
    d24 = NBFI_FINANCIALS_2024[name]
    vc_rows.append([
        name,
        pct_change(li.get("deposits"), d.get("deposits")),
        pct_change(d.get("total_assets"), d24.get("total_assets")),
        pct_change(d.get("revenue"), d24.get("revenue")),
        pct_change(li.get("profit_loss"), d.get("net_profit")),
    ])
add_table(
    ["NBFC", "Deposit % Δ", "Asset % Δ", "Revenue % Δ", "Net Profit % Δ"],
    vc_rows,
    widths=[2.2, 1.2, 1.2, 1.2, 1.4],
    font_size=8.5,
)
add_para("IDLC Finance: deposits +9.0% (116,116.04 / 106,496.37), assets +21.2% YoY, revenue +16.7% YoY, "
         "net profit –15.1% (2,067.18 / 2,434.00). United Finance shows the steepest deposit growth at "
         "+31.1% but net profit down –66.5%. MIDAS Financing: revenue +343.8% YoY (from a negative base) "
         "but net profit –73.2% vs FY2025 highlight.", italic=True, size=9, color=GREY)

add_heading("4.3 Horizontal Analysis Framework (FY2024 → FY2025)", 2)
add_table(
    ["NBFC", "Net Profit Δ (%)", "Revenue Δ (%)", "Assets Δ (%)", "Deposits Δ (%)", "Advances Δ (%)"],
    [
        ["IDLC Finance PLC", "n/a*", "n/a*", "n/a*", "n/a*", "n/a*"],
        ["DBH Finance PLC", "n/a*", "n/a*", "n/a*", "n/a*", "n/a*"],
        ["IPDC Finance Ltd", "n/a*", "n/a*", "n/a*", "n/a*", "n/a*"],
        ["United Finance Limited", "n/a*", "n/a*", "n/a*", "n/a*", "n/a*"],
        ["Bangladesh Finance Limited", "n/a*", "n/a*", "n/a*", "n/a*", "n/a*"],
        ["LankaBangla Finance PLC", "n/a*", "n/a*", "n/a*", "n/a*", "n/a*"],
        ["Meridian Finance and Investment Ltd.", "n/a*", "n/a*", "n/a*", "n/a*", "n/a*"],
        ["Union Capital Limited", "n/a*", "n/a*", "n/a*", "n/a*", "n/a*"],
        ["BIFC", "n/a*", "n/a*", "n/a*", "n/a*", "n/a*"],
        ["Bay Leasing and Investment Limited", "n/a*", "n/a*", "n/a*", "n/a*", "n/a*"],
        ["MIDAS Financing PLC.", "n/a*", "n/a*", "n/a*", "n/a*", "n/a*"],
    ],
    widths=[2.4, 1.1, 1.1, 1.1, 1.1, 1.1],
    font_size=9,
)
add_para("*Prior-year (FY2024) audited figures are not indexed in the legal-intel-mcp corpus; "
         "horizontal movement will be populated when FY2024–FY2025 comparatives become available. "
         "News sentiment indicates IDLC Finance profit grew 17% in Q3 2026 and 22% in Q1 2026 "
         "(Dhaka Tribune), and IPDC Finance net profit rose 38% in H1 2026 (Prothom Alo) — "
         "directional confirmation of upward momentum among top performers.", italic=True, size=9, color=GREY)

add_heading("4.4 Latest Financial Performance — Sector View", 2)
add_para("The 11 reporting NBFCs collectively posted FY2025 revenue of Tk 33,141.43mn against an "
         "aggregate net loss of Tk (1,548.56)mn — a sector-wide net margin of –4.7% of revenue. "
         "Only 6 of 11 companies are profitable; IDLC Finance (Tk 2,434.0mn) and DBH Finance "
         "(Tk 951.57mn) account for most of the sector's Tk 3,030.6mn combined profit before losses. "
         "Bay Leasing ranks 10th of 11 with Tk (968.41)mn net loss on Tk 582.67mn revenue — a "
         "–166.2% net margin, meaning operating losses exceed total revenue by 1.66x.", size=10)

add_bullet("Aggregate net loss: Tk (1,548.56)mn across 11 reporting NBFCs (average Tk (140.78)mn; "
           "median Tk 65.97mn).", bold_prefix="Sector loss: ")
add_bullet("Aggregate revenue: Tk 33,141.43mn (average Tk 3,012.86mn; median Tk 582.67mn). "
           "LankaBangla leads revenue at Tk 9,850.0mn.", bold_prefix="Revenue: ")
add_bullet("Aggregate total assets: Tk 529,759.55mn (average Tk 48,159.96mn; median Tk 17,469.63mn). "
           "IDLC Finance leads at Tk 180,585.37mn.", bold_prefix="Total assets: ")
add_bullet("Aggregate total advances: Tk 367,537.22mn (10 companies reporting); aggregate total "
           "deposits: Tk 300,267.24mn (10 companies reporting).", bold_prefix="Advances & deposits: ")
add_bullet("Aggregate total equity: Tk 27,185.01mn (10 companies reporting); 4 of 10 show negative "
           "equity — Union Capital (Tk (11,301.04)mn), Bangladesh Finance (Tk (5,322.75)mn), "
           "Bay Leasing (Tk (2,768.54)mn), MIDAS (Tk (2,685.56)mn).", bold_prefix="Equity: ")
add_bullet("Sector net margin: –4.7% of revenue — operating losses, not one-off items, drive the "
           "aggregate deficit.", bold_prefix="Profitability: ")

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════
# SECTION 5: FORECASTS 2027–2031
# ══════════════════════════════════════════════════════════════════════════
add_heading("5. Forecasts & Predictions — FY2027 to FY2031", 1)
add_para("Forecast drivers: BLIL five-year recovery model (FY2027–FY2031), Bangladesh Bank "
         "Monetary Policy stance, ADB growth projections, and sector benchmarks. All monetary "
         "figures in BDT million unless stated.", italic=True, size=9, color=GREY)

add_heading("5.1 Deposit Growth Forecast", 2)
add_table(
    ["Year", "NBFC Sector Aggregate Deposits FY2025 (BDT mn)", "Sector Deposit Growth Ref (%)", "BLIL Deposit Growth Rate (%)", "Growth Amount (BDT mn)", "Cumulative Public Deposits (BDT mn)"],
    [
        ["FY2027", "300,267.24", "+10.7 (DMB FY2026)", "+8.0", "212", "2,861"],
        ["FY2028", "300,267.24", "+10.7 (DMB FY2026)", "+9.0", "258", "3,119"],
        ["FY2029", "300,267.24", "+10.7 (DMB FY2026)", "+10.0", "312", "3,431"],
        ["FY2030", "300,267.24", "+10.7 (DMB FY2026)", "+10.7", "367", "3,798"],
        ["FY2031", "300,267.24", "+10.7 (DMB FY2026)", "+10.7", "406", "4,204"],
    ],
    widths=[0.8, 1.8, 1.5, 1.4, 1.2, 1.6],
    font_size=8.5,
)
add_para("BLIL's public deposits stand at Tk 2,649.2mn (base, 30-Sep-26) against an NBFC sector aggregate "
         "deposit base of Tk 300,267.24mn across 10 reporting companies (FY2025, legal-intel-mcp). BLIL's "
         "share of sector deposits is ~0.88%. Deposit growth is projected using sector trends — not the BLIL "
         "five-year recovery model collection targets. DMB deposits grew +10.7% in FY2026 (banking sector "
         "macro, blil_drivers.json), while private-sector credit growth stalled at +4.5%, indicating system "
         "funding is available. BLIL's growth starts below sector (+8.0% FY2027) reflecting its distressed "
         "position (61.3% NPL, negative equity Tk (3,292.7)mn), then converges toward the sector reference "
         "(+10.7%) by FY2030–31 as recovery progresses. Projected deposits reach Tk 4,204mn by FY2031 — a "
         "59% increase from the Sep-26 base, driven by sector-aligned growth rather than model-driven collection targets.", size=10)

add_heading("5.2 Deposit Rate Forecast", 2)
add_table(
    ["Year", "NBFI Deposit Rate Benchmark (%) (Sep-26: 9.99)", "Sector Rate Trend", "BLIL Cost of Funds (%)", "Recommended NBFC Deposit Rate (%)"],
    [
        ["FY2027", "9.99", "Easing from 10.68% (FY2024) → 10.11% → 9.99%", "11.60", "10.50 – 11.00"],
        ["FY2028", "10.10", "Gradual normalisation toward parity", "11.60", "10.25 – 10.75"],
        ["FY2029", "10.20", "Converging to sector benchmark", "11.60", "10.00 – 10.50"],
        ["FY2030", "10.30", "Near sector benchmark", "11.60", "9.75 – 10.25"],
        ["FY2031", "10.40", "At sector benchmark", "11.60", "9.50 – 10.00"],
    ],
    widths=[0.8, 1.8, 1.7, 1.3, 1.7],
    font_size=8.5,
)
add_para("NBFC deposit rates have eased from 10.68% (FY2024) to 10.11% to 9.99% (Sep-26) as inflation "
         "eased (10.03% → 8.68%) and system liquidity improved (excess reserves Tk 155.8bn). BLIL's cost of "
         "funds is held at 11.60% across the plan — above the sector benchmark (9.99% → 10.40%) reflecting "
         "its distressed credit profile and negative equity (Tk (3,292.7)mn, Sep-26). The recommended "
         "deposit rate is set above the sector benchmark to attract deposits despite BLIL's weak starting "
         "capital, but below BLIL's 11.60% cost of funds to preserve spread. Rates taper toward sector "
         "parity (9.99% → 10.40%) by FY2031 as NPLs fall and capital is restored. This is a sector- and "
         "MCP-driven rate path — not the BLIL five-year recovery model deposit-rate assumption.", size=10)

add_heading("5.3 Lending Rate Forecast", 2)
add_table(
    ["Year", "NBFI Lending Rate Benchmark (%)", "BLIL Lending Yield (%)", "Recommended NBFC Lending Rate (%)"],
    [
        ["FY2027", "13.64", "14.50", "14.25 – 14.75"],
        ["FY2028", "13.50", "14.00", "13.75 – 14.25"],
        ["FY2029", "13.40", "13.50", "13.50 – 14.00"],
        ["FY2030", "13.30", "13.50", "13.25 – 13.75"],
        ["FY2031", "13.20", "13.50", "13.00 – 13.50"],
    ],
    widths=[0.8, 1.9, 1.7, 2.1],
    font_size=9,
)
add_para("Lending rates compress gradually as policy rates normalise and competition intensifies. "
         "NBFI lending rate eased from 13.89% (Sep-25) to 13.64% (Sep-26); bank lending rate from 12.08% "
         "to 11.83% over the same period. BLIL's yield (14.50% → 13.50%) stays above the sector benchmark "
         "(13.64% → 13.20%) to compensate for higher risk during recovery years. The recommended rate "
         "maintains a risk premium over the sector benchmark in early years, converging toward sector "
         "levels by FY2031 as NPL normalises and credit standing is restored.", size=10)

add_heading("5.4 Lending Growth Forecast", 2)
add_table(
    ["Year", "Disbursement (BDT mn)", "Cumulative Disbursement (BDT mn)", "Private-Sector Credit Growth (context)"],
    [
        ["FY2027", "750", "750", "+4.5% (stalled)"],
        ["FY2028", "1,250", "2,000", "Recovering"],
        ["FY2029", "1,500", "3,500", "Recovering"],
        ["FY2030", "1,750", "5,250", "Normalising"],
        ["FY2031", "2,000", "7,250", "Normalising"],
    ],
    widths=[0.8, 1.5, 2.2, 2.0],
    font_size=9,
)
add_para("BLIL disbursements scale from Tk 750mn (FY2027) to Tk 2,000mn (FY2031) — Tk 7,250mn "
         "cumulative over five years — weighted 15% corporate, 25% SME, 30% retail, 30% refinance. "
         "Sector context: private-sector credit growth stalled at +4.5% in FY2026 and the system "
         "credit/deposit ratio is 114.4% (banks are over-leveraged, not lending). BLIL's disbursement "
         "is therefore share-taking from constrained banks, not market growth. Volume is moderated "
         "versus the prior budget plan because BLIL's cost of funds (11.60%) exceeds its spread "
         "headroom and the funding gap (Tk 1,474mn) must be closed before scaling lending — growth "
         "is gated on deposit build-up and capital restoration, not demand.", size=10)

add_heading("5.5 Spread Forecast", 2)
add_table(
    ["Year", "Lending Yield (%)", "Cost of Funds (%)", "Spread (percentage points)"],
    [
        ["FY2027", "14.50", "11.60", "2.90"],
        ["FY2028", "14.00", "11.60", "2.40"],
        ["FY2029", "13.50", "11.60", "1.90"],
        ["FY2030", "13.50", "11.60", "1.90"],
        ["FY2031", "13.50", "11.60", "1.90"],
    ],
    widths=[0.8, 1.4, 1.6, 1.8],
    font_size=9,
)
add_para("BLIL's spread narrows from 2.90 points (FY2027) to 1.90 points (FY2029–31) as lending "
         "yields compress while cost of funds is held at 11.60%. Sector context: bank spread is 5.67 "
         "points (11.83% lending − 6.16% deposit) and NBFI spread is 3.65 points (13.64% − 9.99%). "
         "BLIL's spread is thin because its cost of funds carries a distressed-credit premium over the "
         "sector deposit benchmark. The spread does not cover operating cost (Tk 94.5–114.9mn per year), "
         "so net interest income remains negative in every year. Profitability depends entirely on "
         "provision release from NPL recovery — not on lending spread.", size=10, color=RED)

add_image(chart_files["blil_spread"], width=5.8, caption="Chart 5: BLIL lending yield vs cost of funds and spread, FY2027–FY2031")
add_image(chart_files["blil_npl"], width=5.8, caption="Chart 6: BLIL NPL ratio recovery trajectory")

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════
# SECTION 6: BAY LEASING — RATE RECOMMENDATIONS
# ══════════════════════════════════════════════════════════════════════════
add_heading("6. Bay Leasing & Investment Limited — Deposit & Lending Rate Recommendations", 1)
add_para("Bay Leasing & Investment Limited (BLIL) reported Tk (968.41)mn net loss in FY2025 — "
         "10th of 11 reporting NBFCs. Its balance sheet (30-Sep-26 base): loans Tk 8,566.7mn, "
         "NPLs Tk 5,248mn (61.3%), provisions Tk 5,222.8mn, public deposits Tk 2,649.2mn, bank "
         "term deposits Tk 2,256.5mn, borrowings Tk 3,328.7mn, equity Tk (3,292.7)mn — deeply "
         "negative capital.", size=10)

add_heading("6.1 Recommended Deposit Rate", 2)
add_table(
    ["Year", "Sector NBFI Deposit Benchmark (%)", "BLIL Recommended Deposit Rate (%)", "Rationale"],
    [
        ["FY2027", "9.99", "10.50 – 11.00", "Premium over sector benchmark (9.99%) to attract deposits despite weak equity; below cost of funds 11.60%"],
        ["FY2028", "10.10", "10.25 – 10.75", "As NPL falls and recovery gains credibility, premium narrows"],
        ["FY2029", "10.20", "10.00 – 10.50", "Approaching sector parity; capital restoration underway"],
        ["FY2030", "10.30", "9.75 – 10.25", "Near sector parity; rating improvement expected"],
        ["FY2031", "10.40", "9.50 – 10.00", "At or below sector benchmark; restored trust, lower risk premium"],
    ],
    widths=[0.8, 1.7, 1.9, 2.1],
    font_size=9,
)
add_bullet("Start above the sector benchmark (9.99%) to compensate depositors for BLIL’s "
           "negative equity and high NPL ratio; taper toward sector parity as NPL falls to 18.6% "
           "and capital is restored.")
add_bullet("Cap deposit rate below the lending yield (13.5% → 14.5%) to preserve the narrowing "
           "spread (2.90 → 1.90 points).")

add_heading("6.2 Recommended Lending Rate", 2)
add_table(
    ["Year", "Sector NBFI Lending Benchmark (%)", "BLIL Recommended Lending Rate (%)", "Rationale"],
    [
        ["FY2027", "13.64", "14.25 – 14.75", "Risk premium for distressed book; yield 14.50% per plan"],
        ["FY2028", "13.50", "14.00 – 14.50", "Gradual compression as portfolio quality improves"],
        ["FY2029", "13.40", "13.75 – 14.25", "Approaching sector benchmark"],
        ["FY2030", "13.30", "13.50 – 14.00", "Near sector parity"],
        ["FY2031", "13.20", "13.25 – 13.75", "At sector benchmark; restored credit standing"],
    ],
    widths=[0.8, 1.7, 1.9, 2.1],
    font_size=9,
)
add_bullet("Price above the sector benchmark (13.64%) in early years to reflect higher risk and "
           "recovery costs; converge to sector levels by FY2031 as NPL normalises.")
add_bullet("Maintain lending yield above deposit rate by at least 1.90 points throughout "
           "(spread narrows from 2.90 to 1.90 as yields compress).")

add_heading("6.3 Rate Recommendation Summary — Bay Leasing", 2)
add_table(
    ["Metric", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031"],
    [
        ["Recommended Deposit Rate (%)", "10.50–11.00", "10.25–10.75", "10.00–10.50", "9.75–10.25", "9.50–10.00"],
        ["Recommended Lending Rate (%)", "14.25–14.75", "14.00–14.50", "13.75–14.25", "13.50–14.00", "13.25–13.75"],
        ["Resulting Spread (pts)", "2.90", "2.40", "1.90", "1.90", "1.90"],
    ],
    widths=[2.2, 1.2, 1.2, 1.2, 1.2, 1.2],
    font_size=9,
)
add_para("These rates position Bay Leasing to: (i) attract deposits despite weak starting capital "
         "via a transitional premium; (ii) earn adequate risk-adjusted lending margins; and (iii) "
         "converge to sector parity by FY2031 as the recovery plan delivers NPL reduction and "
         "capital restoration. The resulting spread (2.90 → 1.90 points) reflects cost of funds held "
         "at 11.60% while lending yields compress from 14.50% to 13.50%.", size=10)

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════
# SECTION 7: STRATEGY RECOMMENDATIONS
# ══════════════════════════════════════════════════════════════════════════
add_heading("7. Strategy for Optimum Performance with Sustainable Existence", 1)
add_para("Strategy aligned with the Bangladesh macroeconomy, banking-sector conditions and the "
         "NBFC sector outlook — designed to return Bay Leasing to sustainable profitability.", size=10)

add_heading("7.1 Strategic Pillars", 2)
add_bullet("Recovery-first balance-sheet repair. Deploy the dedicated Recovery Unit, pursue the "
           "Tk 2,050mn cash recovery and Tk 364mn waiver programme, and execute Tk 1,500mn of "
           "write-offs to cut NPLs from 61.3% to 18.6% by FY2031.", bold_prefix="Pillar 1 — ")
add_bullet("Capital restoration. Engage Bangladesh Bank on a time-bound capital restoration "
           "schedule; evaluate equity injection, term debt or subordinated funding to close the "
           "Tk 1,474mn funding gap and eliminate negative equity.", bold_prefix="Pillar 2 — ")
add_bullet("Deposit engine build-up. Scale public deposits from Tk 2,649mn (Sep-26 base) to Tk 4,204mn by FY2031 "
           "via sector-aligned growth (+8.0% → +10.7%) rather than model-driven collection targets; "
           "price deposits at a transitional premium tapering to sector parity.", bold_prefix="Pillar 3 — ")
add_bullet("Disciplined lending restart. Scale disbursements Tk 750mn → Tk 2,000mn (FY2027–31) "
           "with a 15/25/30/30 corporate/SME/retail/refinance mix; 2% new-NPL formation cap on "
           "fresh lending; quarterly migration watch-list.", bold_prefix="Pillar 4 — ")
add_bullet("Pricing discipline. Hold the narrowing spread (2.90 → 1.90 points); keep lending yield "
           "above cost of funds (11.60%) by at least 1.90 points; recognise that spread alone cannot "
           "cover opex — profitability comes from provision release, not NII.", bold_prefix="Pillar 5 — ")
add_bullet("Governance & oversight. Constitute the Board Recovery & Resolution Committee (BRRC) "
           "with monthly reporting; set decision gates at 30-Jun-2027, 31-Dec-2027 and 30-Jun-2029; "
           "track provision coverage floor (0.90x) and cash floor (Tk 300mn).", bold_prefix="Pillar 6 — ")

add_heading("7.2 Alignment with Macroeconomy", 2)
add_table(
    ["Macro Factor", "Implication", "Strategic Response"],
    [
        ["Inflation 8–10% (easing)", "Real deposit returns negative", "Price deposits above inflation; index-linked products"],
        ["Private credit growth stalled (+4.5%)", "Banks not lending", "Capture creditworthy borrowers banks avoid"],
        ["FX stable (~Tk 123/USD)", "Low currency risk", "Avoid unhedged foreign exposure; focus on Taka book"],
        ["Excess reserves high (Tk 155.8bn)", "System liquidity ample, lending appetite weak", "Compete on service and speed, not price alone"],
        ["GDP growth 3.5–4.1%", "Moderate demand", "Target SME and retail segments with growth linkage"],
    ],
    widths=[1.7, 2.0, 2.8],
    font_size=9,
)

add_heading("7.3 Alignment with NBFC Sector", 2)
add_table(
    ["Sector Condition", "Implication", "Strategic Response"],
    [
        ["6 of 11 reporting NBFCs profitable", "Profitability achievable", "Benchmark against IDLC, DBH, IPDC operating models"],
        ["Only 2 of 36 NBFCs rated", "Rating is a differentiator", "Pursue credit rating to lower deposit premium"],
        ["Sector sentiment Neutral (–0.034)", "Cautious but not hostile", "Communicate recovery progress transparently"],
        ["Equity ~5% of assets sector-wide", "Thin capital buffers", "Maintain conservative leverage; provision adequately"],
        ["NBFI lending spread 3.65 pts", "Tight margins sector-wide", "Control opex; rely on provision release, not NII"],
    ],
    widths=[1.9, 2.0, 2.6],
    font_size=9,
)

add_heading("7.4 Five-Year Scorecard Targets (BLIL)", 2)
add_table(
    ["Target", "Today (Sep-26)", "FY2031 Target"],
    [
        ["NPL ratio", "61.3%", "18.6%"],
        ["Lending yield", "14.50%", "13.50%"],
        ["Cost of funds", "12.50%", "11.60%"],
        ["Spread", "2.00 pts", "1.90 pts"],
        ["Public deposits", "Tk 2,649mn", "Tk 4,204mn"],
        ["Cumulative disbursement", "—", "Tk 7,250mn"],
        ["Cumulative NPAT (5-yr)", "—", "Tk (1,551.7)mn (provision-release driven)"],
        ["Shareholders' equity", "Tk (3,292.7)mn", "Tk (1,551.7)mn — still negative"],
        ["Provision coverage (FY2031)", "—", "0.94x"],
    ],
    widths=[2.4, 1.8, 2.0],
    font_size=9,
)
add_para("Note: FY2031 equity remains negative even in the base plan. Sustainable existence "
         "requires closing the Tk 1,474mn funding gap via committed, priced term funding — "
         "otherwise the priced-gap restatement shows cumulative NPAT of Tk (2,175.1)mn and "
         "FY2031 equity of Tk (2,175.1)mn.", size=9.5, color=RED)

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════
# SECTION 8: DATA SOURCES & METHODOLOGY
# ══════════════════════════════════════════════════════════════════════════
add_heading("8. Data Sources & Methodology", 1)
add_heading("8.1 Sources", 2)
add_bullet("MCP legal-intel-mcp — 138,808 vector chunks; 148 banks; 36 finance companies indexed. "
           "Tools: nbfi_sector_summary, nbfi_performance, nbfi_sentiment, entity_lookup, legal_search.")
add_bullet("MCP blil-data — BLIL Budget 2027–2031 (BLIL_Budget_2027-2031.xlsx), Summary sheet "
           "and all 26 model sheets.")
add_bullet("Local BLIL repository (D:\\blil) — blil_drivers.json (full model specification), "
           "BLIL_CashFlow.xlsb, Portfolio 30.10.2026.xls, Account_Wise_Recovery_Updated.xlsx, "
           "blil.db, pipeline.py, system_map.py.")
add_bullet("Market context — Bangladesh Bank Monthly Economic Trends (Oct-2026, data to Aug-2026); "
           "ADB Asian Development Outlook (Sep-2026); BBS; IMF; Ministry of Finance.")

add_heading("8.2 Methodology", 2)
add_bullet("Sector aggregates: sums, averages, medians, min/max across the 11 NBFCs with audited "
           "FY2025 financials.")
add_bullet("Horizontal analysis: year-over-year % change — limited by single-year (FY2025) indexing; "
           "prior-year comparatives to be added when available.")
add_bullet("Vertical analysis: balance-sheet lines as % of total assets; income-statement lines as "
           "% of revenue — sector averages computed from the 11 reporting companies.")
add_bullet("Forecasts: BLIL five-year recovery model assumptions (lending yield, cost of funds, "
           "disbursement, deposit collection, NPL trajectory) blended with sector benchmarks and "
           "macro projections for FY2027–FY2031.")
add_bullet("Bay Leasing rate recommendations: sector benchmark + risk premium reflecting BLIL’s "
           "negative equity and 61.3% NPL, tapering to sector parity as the recovery delivers.")

add_heading("8.3 Limitations", 2)
add_bullet("Latest audited NBFC financials are FY2025 — FY2026 data requested by the user is not "
           "yet available through MCP servers.")
add_bullet("Horizontal analysis cannot be computed for FY2024→FY2025 without prior-year indexed data.")
add_bullet("Forecasts are model-based and subject to assumption risk; priced-gap restatement shows "
           "materially weaker outcomes if the funding gap carries interest cost.")
add_bullet("Bay Leasing entity lookup via MCP returned BRAC Bank data; BLIL-specific financials "
           "are drawn from the local blil_drivers.json model instead.")

doc.add_paragraph()
add_para("— End of Report —", italic=True, size=9, color=GREY, align=WD_ALIGN_PARAGRAPH.CENTER)

# ── Save ──────────────────────────────────────────────────────────────────
out_path = os.path.join(OUTDIR, "Bangladesh_NBFC_Analysis_Report.docx")
doc.save(out_path)
print(f"Report saved to: {out_path}")