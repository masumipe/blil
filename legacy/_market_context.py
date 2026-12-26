# -*- coding: utf-8 -*-
"""Market context for the BLIL FY2027-FY2031 budget.

Shared by the workbook build (_build_budget.py) and the deck build
(_add_market_slides.py), so the numbers are written once.

Sources
-------
Bangladesh Bank, Monthly Economic Trends, October 2026
(data to August 2026, FY2026-27 provisional):
    Table IA    money & banking: M2, credit, deposits, branches, bank and
                NBFI weighted-average rates (note: 61 scheduled banks; 29
                deposit-taking NBFIs report the NBFI rate averages)
    Table IB    inflation, foreign trade, FX reserves, exchange rate
    Table VIII  CPI (base 2021-22): food / non-food inflation
    Table IXB   GDP at current and constant prices, GVA by industry
    Table XIIA  government securities: coupon and cut-off yields
    Table XIIB  savings certificates (5-year Bangladesh Sanchayapatra)
    Table XVI   call money market
ADB, Asian Development Outlook, September 2026
    GDP growth 3.7% (FY2026) and 4.0% (FY2027); inflation 8.7% (FY2026)
    and 9.0% (FY2027); high NPLs and weak private credit still drag.
BLIL budget model (_model.py): FY2027 lending yield, cost of funds, NPL
ratio, performing-book share, average funding base.

Units: Tk trillion = thousand billion. FY = July-June.
n/d = not disclosed in these tables.
"""

TITLE = "Market Context - Bangladesh Economy, Banks and NBFIs"
SUBTITLE = (
    "The external assumptions behind the FY2027-FY2031 budget. Bangladesh Bank, Monthly "
    "Economic Trends, October 2026 (data to August 2026); ADB, Asian Development Outlook, "
    "September 2026; BLIL budget model."
)

# (indicator, FY2024-25, FY2025-26, FY2026-27F/latest, note, format)
MACRO = [
    ("Real GDP growth", 3.5, 4.1, 4.0,
     "BBS provisional FY2026; ADB 3.7% FY2026, 4.0% FY2027", "pct1"),
    ("Nominal GDP (Tk trillion)", 55.15, 61.20, None,
     "+11.0% nominal; GDP deflator 6.6%", "num2"),
    ("Financial & insurance GVA (Tk bn)", 1795.6, 1981.0, None,
     "3.24% of GDP; +10.3% nominal, +1.6% real", "num1"),
    ("Inflation - 12-month average", 10.03, 8.68, 9.0,
     "FY2027 to Sep averages 8.66%; ADB forecasts 9.0%", "pct2"),
    ("Inflation - point-to-point", 8.48, 9.16, 8.34,
     "Jun-2025, Jun-2026, Sep-2026; food 7.22 / non-food 9.30", "pct2"),
    ("Exports / imports (US$ bn)", "48.3 / 68.4", "48.4 / 75.2", None,
     "Exports stalled; trade deficit US$26.9bn (FY2025: 20.1)", None),
    ("Gross FX reserves (US$ bn)", 31.77, 37.58, 36.01,
     "BPM6: 26.74 / 32.91 / 31.20; rebuilt on remittances", "num2"),
    ("Exchange rate (Tk per US$)", 122.8, 122.8, 123.0,
     "End-period; broadly flat for two years", "num1"),
]

# (metric, Jun-2025, Jun-2026, Aug-2026, note, format)
BANKS = [
    ("Scheduled banks", 61, 61, 61, "DMBs = 61 scheduled banks + BSBL", "num0"),
    ("Branches", 11372, 11425, 11425, "Private banks 5,972 of the total", "num0"),
    ("Broad money, M2 (Tk trillion)", 21.75, 24.16, 24.52, "+11.1% in FY2026", "num2"),
    ("Credit to private sector (Tk trillion)", 17.38, 18.17, 18.21, "+4.5%: lending is stalled", "num2"),
    ("Credit to government (net, % change)", 14.8, 34.5, 3.2, "FY2026 +34.5%", "pct1"),
    ("DMB deposits (Tk trillion)", 20.30, 22.47, 22.97, "+10.7%: funding is available", "num2"),
    ("Credit / deposit ratio", 115.2, 115.7, 114.4, "BLIL plans 1.57x in FY2027", "pct1"),
    ("Excess reserves (Tk bn)", 46.9, 155.8, 108.8, "3.3x in FY2026: no lending appetite", "num1"),
    ("Deposits per branch (Tk crore)", 176.8, 194.5, 199.1, "Credit per branch 227.9", "num1"),
]

# (metric, Jun-2025, Jun-2026, Aug/Sep-2026, note, format)
RATES = [
    ("Bank rate", 4.00, 4.00, 4.00, "Unchanged since 14 January 2024", "pct2"),
    ("Call money (monthly average)", 10.14, 9.90, 8.84, "Sep-2026; -130bp in three months", "pct2"),
    ("Bank deposit rate (weighted)", 6.26, 6.16, 6.16, "2.5 points below inflation", "pct2"),
    ("Bank lending rate (weighted)", 12.08, 11.86, 11.83, "Spread 5.67 points", "pct2"),
    ("NBFI deposit rate (weighted)", 10.68, 10.11, 9.99, "29 deposit-taking NBFIs", "pct2"),
    ("NBFI lending rate (weighted)", 13.89, 13.76, 13.64, "Spread 3.65 points", "pct2"),
    ("5-year Bangladesh Sanchayapatra", 11.28, 11.28, 11.28, "Retail alternative to term deposits", "pct2"),
    ("20-year T-bond cut-off yield", None, 10.35, 8.87, "10 Jun-26 and 2 Sep-26 auctions", "pct2"),
]


def blil_facts():
    """BLIL figures, read live from the budget model (FY2027)."""
    import _model

    m = _model.build()
    i = 0
    loans = m["loan_close"][i]
    deposits = m["dep_close"][i]
    yield_ = m["lend_yield"][i]
    cost = m["cost_funds"][i]
    avg_fund = m["avg_fund"][i]
    return {
        "cost": cost,
        "yield": yield_,
        "spread": yield_ - cost,
        "npl": _model.base_npl / _model.base_loans,
        "perf_share": m["perf_close"][i] / loans,
        "loans": loans,
        "deposits": deposits,
        "ld": loans / deposits,
        "avg_fund": avg_fund,
        "bp100": avg_fund * 0.01,
        "spread_nok": (yield_ - cost) * avg_fund,
        "opex": m["opex"][i],
        "npl10": loans * 0.10 * yield_,
    }


def compare_rows():
    """Banks vs NBFIs vs BLIL, with the BLIL figures pulled from the model."""
    b = blil_facts()
    return [
        ("Cost of funds", "6.16%", "9.99%", f"{b['cost'] * 100:.2f}%",
         f"+{b['cost'] * 100 - 9.99:.1f} pts vs NBFI; +{b['cost'] * 100 - 6.16:.1f} vs banks"),
        ("Lending yield", "11.83%", "13.64%", f"{b['yield'] * 100:.2f}%",
         "At market - no pricing headroom"),
        ("Spread", "5.67 pts", "3.65 pts", f"{b['spread'] * 100:.2f} pts",
         "A third of the NBFI spread"),
        ("Loans / deposits", "1.16x", "n/d", f"{b['ld']:.2f}x",
         "41 points more geared on deposits"),
        ("Performing book / gross loans", "n/d", "n/d", f"{b['perf_share'] * 100:.0f}%",
         "The rest of the book earns nothing"),
        ("NPL ratio", "n/d", "n/d", f"{b['npl'] * 100:.1f}%",
         "Not published in the ET tables"),
    ]


READ_ACROSS = [
    "Funding is the lever: the 12.50% blended cost is 2.5 points above the NBFI average (9.99%) "
    "and 1.2 points above the 5-year Sanchayapatra (11.28%). Each 100bp on the Tk 8,101m average "
    "funding base is worth Tk 81m a year - 15% of the FY2027 net interest shortfall.",
    "The asset yield is already at market: 14.00% is 36bp above the NBFI average (13.64%) and 2.2 "
    "points above the banks (11.83%). There is no pricing headroom; the recovery has to come from "
    "volume and from NPL resolution, not from rate.",
    "NPLs, not the spread, drive the P&L: only 46% of the FY2027 book earns interest (39% today). "
    "Ten points off the NPL ratio puts Tk 768m back to work, worth Tk 108m of interest at 14%. The "
    "1.50-point spread is Tk 122m, barely above Tk 106m of opex.",
    "No credit tailwind: private-sector credit grew 4.5% in FY2026 while credit to government grew "
    "34.5%, and real GDP growth is 4.0% (ADB). The Tk 9,750m disbursement plan is share-taking - "
    "Tk 750m in FY2027 is 9% of the opening book, but Tk 3,000m in FY2031 is 35% of closing loans.",
    "Deposits are available, but not at 6%: system deposits grew 10.7% in FY2026 and banks pay 6.16% "
    "against 8.66% inflation (a negative real return). NBFIs pay 9.99% and the 5-year NSC pays "
    "11.28%. The Tk 4,950m collection target assumes NBFI/NSC pricing, which is what 12.50% reflects.",
    "Rates are falling, inflation is not: call money fell to 8.84% in September 2026 from 10.14% in "
    "June 2025, and the 20-year T-bond cut-off to 8.87% from 10.35% in June 2026. Refinancing the "
    "Tk 1,200m bank-liability runoff at 9-10% instead of 12.5% saves Tk 25-40m a year.",
]

SOURCE_NOTE = (
    "Bangladesh Bank tables used: IA (money, credit, deposits, branches, bank and NBFI rates), "
    "IB (inflation, trade, reserves, exchange rate), VIII (CPI), IXB (GDP and GVA), XIIA (T-bond "
    "cut-off yields), XIIB (savings certificates), XVI (call money). ADB figures from the Asian "
    "Development Outlook, September 2026. FY = July-June. n/d = not disclosed in these tables. "
    "BLIL figures are FY2027 from the budget model."
)

# ---------------------------------------------------------------------------
# Slide copy (used by _add_market_slides.py)
# ---------------------------------------------------------------------------
SLIDE_TITLES = {
    "economy": ("External context \u00b7 The economy",
                "Growth is 4%, inflation 9%, and credit is not the constraint"),
    "banks": ("External context \u00b7 Banking system",
              "61 banks, Tk 24 trillion of money - and no credit growth"),
    "nbfi": ("External context \u00b7 NBFIs and BLIL",
             "BLIL lends at the NBFI rate, but funds above it"),
}

SLIDE_CALLOUTS = {
    "economy": [
        "4.0% real growth and 4.5% private-credit growth mean no tailwind: Tk 9,750m of "
        "disbursement is share-taking, not market growth.",
        "Inflation of 8.7-9.0% against base opex growth of 5% a year is a 3-4% real cut; the "
        "12% salary line for the deposit team is the honest inflation cost.",
        "Reserves rebuilt to US$37.6bn and the taka has been flat at 123 for two years - FX is "
        "not the risk this plan carries.",
    ],
    "banks": [
        "Deposit growth (10.7%) outran credit (4.5%) by six points: the system has money and no "
        "borrower, so the Tk 4,950m collection target is not market-constrained.",
        "Government borrowing took the credit: +34.5% in FY2026 against +4.5% to the private "
        "sector - crowding out, and why a 14% NBFI yield still finds takers.",
        "NPLs are the missing number: the ET tables do not publish them, and ADB (Sep-2026) "
        "still cites high NPLs as the drag on lending.",
    ],
    "nbfi": [
        "Funding is the gap: 12.50% is 2.5 points above the NBFI average and 1.2 above the "
        "5-year Sanchayapatra. Each 100bp on Tk 8.1bn is Tk 81m a year.",
        "The yield has no headroom: 14.00% is already above the NBFI average (13.64%). Only 46% "
        "of the book earns, so ten points off the NPL ratio is worth Tk 108m.",
        "A 1.50-point spread is Tk 122m against Tk 106m of opex - before any provision. The "
        "recovery, not the spread, carries the P&L.",
    ],
}


# ---------------------------------------------------------------------------
# Excel
# ---------------------------------------------------------------------------
def add_excel_sheet(wb, index=1):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    name = "Market Context"
    if name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(name, index)

    HDR_FONT = Font(bold=True, color="FFFFFF", size=10)
    BAND_FONT = Font(bold=True, color="FFFFFF", size=11)
    BOLD = Font(bold=True)
    FILL_HDR = PatternFill("solid", fgColor="1F4E78")
    FILL_BAND = PatternFill("solid", fgColor="1F3864")
    FILL_ALT = PatternFill("solid", fgColor="F7F4EA")
    FILL_TOTAL = PatternFill("solid", fgColor="FFF2CC")
    thin = Side(style="thin", color="BFBFBF")
    BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
    FMTS = {"pct1": "0.0", "pct2": "0.00", "num0": "#,##0", "num1": "#,##0.0", "num2": "#,##0.00"}

    NC = 5
    ws.column_dimensions["A"].width = 46
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 17
    ws.column_dimensions["E"].width = 58

    def band(row, text):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=NC)
        c = ws.cell(row=row, column=1, value=text)
        c.font = BAND_FONT
        c.fill = FILL_BAND
        c.alignment = Alignment(vertical="center")
        ws.row_dimensions[row].height = 19

    def header(row, labels):
        for j, lab in enumerate(labels, start=1):
            c = ws.cell(row=row, column=j, value=lab)
            c.font = HDR_FONT
            c.fill = FILL_HDR
            c.border = BORDER
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[row].height = 30

    def data(start, rows, bold_first=True):
        r = start
        for i, (label, a, b, c_, note, fmt) in enumerate(rows):
            alt = FILL_ALT if i % 2 else None
            c = ws.cell(row=r, column=1, value=label)
            c.border = BORDER
            if bold_first:
                c.font = BOLD
            if alt:
                c.fill = alt
            for j, v in enumerate((a, b, c_), start=2):
                c = ws.cell(row=r, column=j, value=v if v is not None else "-")
                c.border = BORDER
                c.alignment = Alignment(horizontal="center")
                if fmt and isinstance(v, (int, float)):
                    c.number_format = FMTS[fmt]
                if alt:
                    c.fill = alt
            c = ws.cell(row=r, column=5, value=note)
            c.border = BORDER
            c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="left")
            c.font = Font(size=9.5)
            if alt:
                c.fill = alt
            ws.row_dimensions[r].height = 22
            r += 1
        return r

    def text_row(row, text, bold=False, size=9.5, italic=False, height=None):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=NC)
        c = ws.cell(row=row, column=1, value=text)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        c.font = Font(bold=bold, size=size, italic=italic)
        if height:
            ws.row_dimensions[row].height = height

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=NC)
    c = ws["A1"]
    c.value = TITLE
    c.font = Font(bold=True, size=14, color="FFFFFF")
    c.fill = FILL_HDR
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 26
    text_row(2, SUBTITLE, size=9, italic=True, height=32)

    r = 4
    band(r, "1. THE ECONOMY - the assumptions a financial plan rests on")
    r += 1
    header(r, ["Indicator", "FY2024-25", "FY2025-26", "FY2026-27F / latest", "Note"])
    r = data(r + 1, MACRO)

    r += 1
    band(r, "2. BANKING SYSTEM - 61 scheduled banks, 11,425 branches")
    r += 1
    header(r, ["Metric", "June 2025", "June 2026", "August 2026", "Note"])
    r = data(r + 1, BANKS)

    r += 1
    band(r, "3. INTEREST RATES - banks, NBFIs and the money market")
    r += 1
    header(r, ["Metric (%)", "June 2025", "June 2026", "Aug / Sep 2026", "Note"])
    r = data(r + 1, RATES)

    r += 1
    band(r, "4. BLIL AGAINST THE MARKET - FY2027 budget versus the sector")
    r += 1
    header(r, ["Metric", "Banks", "NBFIs", "BLIL FY2027", "Gap / read-across"])
    r += 1
    for i, (label, banks, nbfis, blil, gap) in enumerate(compare_rows()):
        alt = FILL_ALT if i % 2 else None
        for j, v in enumerate((label, banks, nbfis, blil, gap), start=1):
            c = ws.cell(row=r, column=j, value=v)
            c.border = BORDER
            if j == 1:
                c.font = BOLD
            elif j == 4:
                c.font = BOLD
                c.fill = FILL_TOTAL
            if j <= 4:
                c.alignment = Alignment(horizontal="left" if j == 1 else "center")
            else:
                c.alignment = Alignment(wrap_text=True, horizontal="left")
                c.font = Font(size=9.5)
            if alt and j != 4:
                c.fill = alt
        ws.row_dimensions[r].height = 20
        r += 1

    r += 1
    band(r, "5. WHAT IT MEANS FOR THE BUDGET")
    r += 1
    for i, line in enumerate(READ_ACROSS, 1):
        c = ws.cell(row=r, column=1, value=f"{i}.")
        c.font = BOLD
        c.alignment = Alignment(horizontal="right", vertical="top")
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=NC)
        c2 = ws.cell(row=r, column=2, value=line)
        c2.alignment = Alignment(wrap_text=True, vertical="top")
        c2.font = Font(size=9.5)
        ws.row_dimensions[r].height = 32
        r += 1

    r += 1
    text_row(r, SOURCE_NOTE, size=8.5, italic=True, height=44)

    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A5"
    return ws
