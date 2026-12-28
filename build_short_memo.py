# -*- coding: utf-8 -*-
"""Generate BLIL_Five_Year_Recovery_Action_Plan_short.docx — a short Board memo
(<= 10 pages) built from BLIL_Five_Year_Recovery_Action_Plan.docx.
Emphasis order: recovery data first, then other crucial sections."""
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

DARK = RGBColor(0x1F, 0x38, 0x64)
GREY = RGBColor(0x59, 0x59, 0x59)

doc = Document()

# Base style
normal = doc.styles["Normal"]
normal.font.name = "Calibri"
normal.font.size = Pt(10.5)
normal.paragraph_format.space_after = Pt(4)

def h1(text):
    p = doc.add_heading(text, level=1)
    for run in p.runs:
        run.font.color.rgb = DARK
        run.font.size = Pt(15)
    return p

def h2(text):
    p = doc.add_heading(text, level=2)
    for run in p.runs:
        run.font.color.rgb = DARK
        run.font.size = Pt(12)
    return p

def para(text, size=10.5, bold=False, italic=False, color=None, space_after=4):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.font.size = Pt(size)
    r.bold = bold
    r.italic = italic
    if color:
        r.font.color.rgb = color
    p.paragraph_format.space_after = Pt(space_after)
    return p

def bullet(text, size=10.5, bold_prefix=None):
    p = doc.add_paragraph(style="List Bullet")
    if bold_prefix:
        r = p.add_run(bold_prefix)
        r.bold = True
        r.font.size = Pt(size)
        r2 = p.add_run(text)
        r2.font.size = Pt(size)
    else:
        r = p.add_run(text)
        r.font.size = Pt(size)
    p.paragraph_format.space_after = Pt(2)
    return p

def make_table(headers, rows, widths=None, size=9.5, header_size=9.5):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = t.rows[0].cells
    for j, h in enumerate(headers):
        hdr[j].text = str(h)
        for p in hdr[j].paragraphs:
            for r in p.runs:
                r.font.size = Pt(header_size)
                r.font.bold = True
                r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        # shade header
        tcPr = hdr[j]._tc.get_or_add_tcPr()
        shd = tcPr.makeelement("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}shd",
                               {"val": "clear", "fill": "1F3864"})
        tcPr.append(shd)
    for row in rows:
        cells = t.add_row().cells
        for j, v in enumerate(row):
            cells[j].text = str(v)
            for p in cells[j].paragraphs:
                for r in p.runs:
                    r.font.size = Pt(size)
    if widths:
        for j, w in enumerate(widths):
            for row in t.rows:
                row.cells[j].width = Inches(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(0)
    return t

# ------------------------------------------------------------------ header
para("BAY LEASING & INVESTMENT LTD. (BLIL)", size=16, bold=True, color=DARK,
     space_after=0)
para("Five-Year Recovery Action Plan — Short Memo (FY2027–FY2031)", size=13, bold=True,
     color=DARK, space_after=2)
para("Standalone (non-consolidated)  ·  Prepared for the Board of Directors / Board Recovery & Resolution Committee (BRRC)",
     size=9.5, color=GREY, space_after=2)
para("Date: 27 December 2026   |   Horizon: FY2027–FY2031 (July–June)   |   Units: BDT million unless stated   |   Strictly confidential",
     size=9.5, color=GREY, space_after=8)

para("Purpose: this memo condenses the full Five-Year Recovery Action Plan. Recovery data is presented first, "
     "followed by the other sections the Board needs to decide on: funding, earnings, capital, gates, risks and requested resolutions.",
     size=10, italic=True, space_after=8)

# ------------------------------------------------------------------ recovery data (PRIMARY EMPHASIS)
h1("1. Recovery data — account-wise NPL recovery FY2027–FY2031")
para("Recovery is the principal source of cash and provision release. Tk 2,050m of cash recovery over five years "
     "(600 / 500 / 400 / 400 / 150), plus Tk 1,000m of waivers and Tk 1,500m of write-offs, takes NPLs from Tk 5,248m "
     "(61.3% of gross loans) to Tk 863m (11.6%) by FY2031, releasing Tk 2,014.6m gross / Tk 1,939.6m net of provision.",
     size=10.5)

h2("1.1 NPL recovery budget (BDT million)")
make_table(
    ["", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "5-yr"],
    [
        ["Opening NPL balance", "5,248.0", "4,113.0", "3,093.0", "2,227.0", "1,367.0", "—"],
        ["New NPL formation (2% of disbursement)", "15.0", "30.0", "34.0", "40.0", "46.0", "165.0"],
        ["NPL cash recovery", "(600.0)", "(500.0)", "(400.0)", "(400.0)", "(150.0)", "(2,050.0)"],
        ["NPL waiver", "(250.0)", "(250.0)", "(200.0)", "(200.0)", "(100.0)", "(1,000.0)"],
        ["NPL write-off", "(300.0)", "(300.0)", "(300.0)", "(300.0)", "(300.0)", "(1,500.0)"],
        ["Closing NPL balance", "4,113.0", "3,093.0", "2,227.0", "1,367.0", "863.0", "—"],
        ["NPL % of gross loans", "53.6%", "41.6%", "30.7%", "19.1%", "11.6%", "—"],
        ["Cumulative cash recovery", "600.0", "1,100.0", "1,500.0", "1,900.0", "2,050.0", "2,050.0"],
        ["Net provision release", "587.1", "491.7", "393.7", "366.2", "100.9", "1,939.6"],
        ["Provision cover of NPL (closing)", "0.993x", "0.984x", "0.966x", "0.939x", "0.908x", "—"],
    ],
    widths=[2.5, 0.85, 0.85, 0.85, 0.85, 0.85, 0.85],
)

h2("1.2 Named-borrower pipeline — nine groups plus residual")
make_table(
    ["Borrower", "Outstanding (BDT m)", "% in NPL", "Pipeline (Tk m)", "Action plan (Nov-26 register / Dec-26 updates)"],
    [
        ["Padma Group", "326.2", "4.72%", "370", "Tk 370m by Jun-27 via sale of mortgaged asset; waiver of balance under discussion"],
        ["Aman Group", "481.9", "6.97%", "480", "Tk 480m payable in 8 years by EMI after waiver of interest and charges"],
        ["Fahami Group", "559.3", "8.09%", "150", "Negotiation; client depositing Tk 6m/month; balance waiver under discussion"],
        ["Fazlul Huq", "292.9", "4.24%", "155", "Tk 155m payable within 12 months — flagged slippage risk"],
        ["Shahin Sultana China", "222.3", "3.22%", "200", "Tk 15m in 2027; Tk 185m in 2028"],
        ["R.R. Developers Co Ltd", "206.2", "2.98%", "74", "Tk 74m payable by Jun-27"],
        ["Mahbub Spinning Ltd.", "184.3", "2.67%", "–", "Write-off candidate; recovery handled by separate write-off unit"],
        ["Helvetia Fast Food", "164.7", "2.38%", "–", "Litigation track; execution after judgment"],
        ["Aftab Automobiles", "155.6", "2.25%", "–", "Litigation track; warrant execution monitoring"],
        ["Total — nine named groups", "2,593.4", "37.52%", "1,429", "Plus other named Tk 405m + residual Tk 216m = Tk 2,050m"],
    ],
    widths=[1.7, 0.95, 0.65, 0.75, 3.45],
)
para("Other named accounts (not in the nine-group source list): C & B Corporation Tk 50m, Lucky Feed Tk 150m, Max Tk 80m, "
     "Brothers Plastic Tk 65m, Furnitec Tk 60m — total Tk 405m.", size=9.5, italic=True, space_after=6)

h2("1.3 Live dashboard account-wise match (Nov-26)")
para("The dashboard Recovery — Account Wise report (http://192.168.0.2:8081/loan/dashboard.php, admin / Blil@1234) "
     "covers 139 accounts with Tk 155,997,270 of cash recovery Jul–Nov-26. Each account is joined on Account No (UL ID) / "
     "Old Account to loan_Ac.xls (Account, Old Account, Account Title, Balance, Principal, Interest, Charge, CL, Grade), "
     "to cl_rpt_30.09.26.xlsx CL-Mortgage (outstanding 31-Jan-26, CL status, collateral), and to Top 10 Defaulter Updates.xlsx.",
     size=9.5)
make_table(
    ["Match statistic", "Value"],
    [
        ["Dashboard accounts in recovery report", "139"],
        ["Cash recovery Jul–Nov-26 (Taka)", "155,997,269 (Tk 156.0m)"],
        ["Accounts matched to ledger / CL / Top-10", "114 of 139"],
        ["Unmatched (small personal / employee accounts, not in classified ledger)", "25"],
        ["Accounts flagged for title mismatch (dashboard vs loan_Ac)", "3 (UL IDs 30100000882 / 883 / 884)"],
        ["Top account by recovery", "C & B Corporation Ltd. — Tk 50.0m (UL 30100000919)"],
    ],
    widths=[4.4, 3.1],
)
para("FY2027–FY2031 account-wise prediction: each named group's pipeline is split to accounts pro-rata to outstanding "
     "balance and phased per the borrower's stated action plan (Padma 370 by Jun-27; R.R. 74 by Jun-27; Fazlul 155 within "
     "12 months; Shahin 15 in 2027 + 185 in 2028; Fahami 150 over 2028–2030; Aman 480 as an 8-year EMI 2028–2031). "
     "Yearly account-level recovery ties exactly to the budget control totals 600 / 500 / 400 / 400 / 150 = Tk 2,050m. "
     "Full account-level detail: Account_Wise_Recovery_Updated.xlsx (sheets Account_Recovery, Recovery_2027_2031, Reconciliation).",
     size=9.5, italic=True, space_after=8)

h2("1.4 Collection budget — performing accounts (BDT million)")
make_table(
    ["", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031"],
    [
        ["Interest received (cash)", "473.9", "525.0", "600.9", "693.8", "791.6"],
        ["Performing principal recovered", "492.0", "698.3", "961.8", "1,215.4", "1,474.3"],
        ["Total regular collection", "965.9", "1,223.3", "1,562.7", "1,909.2", "2,265.9"],
        ["NPL cash recovery (from budget above)", "600.0", "500.0", "400.0", "400.0", "150.0"],
        ["Total loan collection", "1,565.9", "1,723.3", "1,962.7", "2,309.2", "2,415.9"],
    ],
    widths=[2.6, 0.9, 0.9, 0.9, 0.9, 0.9],
)
para("Regular collection covers operating expenses (Tk 106–134m a year) but not interest expense; the spread remains "
     "negative on performing accounts alone.", size=9.5, italic=True, space_after=8)

# ------------------------------------------------------------------ other crucial sections
h1("2. Other crucial sections")

h2("2.1 Base position at 30-Sep-2026 (BDT million)")
make_table(
    ["Balance sheet", "BDT m", "P&L — 9M-2026", "BDT m"],
    [
        ["Loans, leases & advances", "8,566.7", "Interest income", "246.7"],
        ["Investments", "677.6", "Interest expense", "427.9"],
        ["Deposits (public + bank)", "4,905.7", "Net interest income", "(181.3)"],
        ["Borrowings", "3,328.7", "Net loss after tax", "(167.9)"],
        ["Other liabilities (incl. provisions)", "7,108.7", "", ""],
        ["Shareholders' equity", "(3,292.7)", "", ""],
        ["Total assets = total L+E", "12,050.4", "", ""],
    ],
    widths=[2.7, 0.9, 2.7, 0.9],
)
para("Base ratios: NPL Tk 5,248m is 61.3% of gross loans; provision stock Tk 5,223m covers it 1.0x; loan/deposit is "
     "174.6%. Classified loan ratio fell from 83.30% (Sep-25) to 74.29% (Jun-26) on PFIMS-3, but Bad/loss is 98.6% of "
     "classified loans.", size=9.5, space_after=6)

h2("2.2 Funding gap (BDT million)")
make_table(
    ["", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "Cum"],
    [
        ["Net cash before funding", "(458.3)", "(673.0)", "(429.5)", "(150.4)", "(183.6)", "(1,894.8)"],
        ["Investment liquidation", "612.5", "65.1", "–", "–", "–", "677.6"],
        ["Funding requirement (to raise)", "–", "607.9", "429.5", "150.4", "183.6", "1,371.5"],
    ],
    widths=[2.3, 0.85, 0.85, 0.85, 0.85, 0.85, 0.85],
)
para("The gap is carried as a zero-cost financing liability under the approved convention. Priced at the plan's funding "
     "curve it adds Tk 484.9m of interest, restates cumulative NPAT from Tk 80.8m to Tk (404.1)m and lifts the gap to "
     "Tk 1,832.1m — the largest disclosed loophole and a required Board decision (approve the convention or fund on a "
     "priced term sheet before FY2028 disbursement).", size=9.5, italic=True, space_after=6)

h2("2.3 Profit & loss analysis (BDT million)")
make_table(
    ["", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "5-yr"],
    [
        ["Total interest income", "498.8", "552.7", "632.6", "730.3", "833.2", "3,247.6"],
        ["Interest expense", "(1,012.6)", "(959.1)", "(935.2)", "(977.2)", "(1,047.6)", "(4,931.8)"],
        ["Net interest income", "(513.8)", "(406.4)", "(302.7)", "(246.9)", "(214.4)", "(1,684.1)"],
        ["Operating profit", "(559.0)", "(441.6)", "(336.4)", "(278.1)", "(243.7)", "(1,858.8)"],
        ["Net provision release", "587.1", "491.7", "393.7", "366.2", "100.9", "1,939.6"],
        ["Net profit after tax", "28.1", "50.1", "57.2", "88.1", "(142.8)", "80.8"],
    ],
    widths=[2.2, 0.85, 0.85, 0.85, 0.85, 0.85, 0.85],
)
para("Reported profit is non-cash and depends entirely on the recovery schedule; the operating result is a loss in "
     "every year. Lending yield 14.50% → 13.50%; cost of funds 12.50% → 11.50%; constant 2.00-point spread. No tax "
     "budgeted (unused loss pool Tk 3,119m at FY2031).", size=9.5, italic=True, space_after=6)

h2("2.4 Projected balance sheet (BDT million)")
make_table(
    ["", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031"],
    [
        ["Net loans", "3,589.0", "4,382.4", "5,114.3", "5,865.2", "6,641.7"],
        ["Deposits", "4,877.1", "5,076.1", "5,455.1", "6,059.4", "6,858.9"],
        ["Shareholders' equity", "(3,264.6)", "(3,214.5)", "(3,157.3)", "(3,069.2)", "(3,211.9)"],
        ["Total assets", "6,639.3", "7,395.3", "8,158.8", "8,946.2", "9,764.4"],
        ["Loan / deposit ratio", "157.4%", "146.3%", "133.2%", "118.0%", "108.3%"],
    ],
    widths=[2.2, 0.9, 0.9, 0.9, 0.9, 0.9],
)
para("Equity remains negative (FY2031: Tk (3,211.9)m); against MCR of Tk 1,000.3m the FY2031 capital shortfall is "
     "Tk 4,212m. Loan/deposit deleverages from 157.4% to 108.3%.", size=9.5, italic=True, space_after=6)

h2("2.5 Strategic pillars and decision gates")
make_table(
    ["Pillar", "Five-year target", "Gate", "Date", "Fallback if missed"],
    [
        ["1. Resolve NPLs", "Recovery Tk 2,050m; waivers Tk 1,000m; write-offs Tk 1,500m; NPL 61.3% → 11.6%", "G1", "30-Jun-27", "Scale FY2027–28 disbursement down to deposit growth"],
        ["2. Rebuild funding", "Public deposits Tk 5,087m; bank liabilities repaid Tk 1,200m", "G2", "31-Dec-27", "Pause disbursement; accelerate asset-sale / settlement"],
        ["3. Re-price and re-cost", "Yield 14.50% → 13.50%; cost of funds 12.50% → 11.50%; spread 2.00pts", "G3", "FY2028 budget", "Cut disbursement by a third; hold cash at floor"],
        ["4. Re-lend selectively", "Disbursement Tk 8,250m (750 / 1,500 / 1,700 / 2,000 / 2,300)", "G4", "30-Jun-29", "Escalate to Bangladesh Bank; asset monetisation"],
        ["5. Restore capital", "Equity Tk (3,264.6)m → (3,211.9)m; capital shortfall Tk 4,212m", "—", "Term sheet before FY2028", "Capital raise is non-negotiable"],
    ],
    widths=[1.25, 2.6, 0.5, 0.75, 2.4],
)

h2("2.6 Risks, sensitivities and leverage points (top levers)")
make_table(
    ["Lever (one-at-a-time)", "Δ cumulative NPAT", "Δ FY2031 equity", "Δ cumulative gap"],
    [
        ["Cost of funds +100 bp", "(418.3)", "(418.3)", "+397.4"],
        ["NPL cash recovery −10%", "(200.0)", "(200.0)", "+205.0"],
        ["Disbursement −20% (scale to funding)", "(327.8)", "(327.8)", "(676.8)"],
        ["Lending yield +100 bp", "+236.6", "+236.6", "(224.7)"],
        ["New NPL formation 2% → 3%", "(32.6)", "(32.6)", "+43.4"],
    ],
    widths=[2.6, 1.15, 1.15, 1.15],
)
para("No scenario restores positive equity: FY2031 equity ranges Tk (3,603.5)m (downside) to Tk (2,558.4)m (upside). "
     "Capital restoration remains a separate, non-negotiable workstream.", size=9.5, italic=True, space_after=6)

h2("2.7 Resolutions requested from the Board")
bullet("Approve this Five-Year Recovery Action Plan (FY2027–FY2031) and its targets, and constitute a Board Recovery "
       "& Resolution Committee (BRRC) with monthly reporting.")
bullet("Mandate management to engage Bangladesh Bank on a time-bound capital restoration schedule and appoint a "
       "financial adviser to run the capital-route process (capital plan brought forward by 12 months).")
bullet("Approve immediate controls: freeze on discretionary share purchases and non-essential spending; all asset sales "
       "and settlements follow Board-approved floors.")
bullet("Adopt the decision gates (G1–G4), including the fallback if no credible capital route exists by 31 December 2027.")
bullet("Approve the integrated five-year financial model as the single basis for Board reporting.")
bullet("Decide on the unpriced funding gap: approve the zero-cost convention on record, or fund on a committed priced "
       "term sheet and restate (cumulative NPAT would fall to Tk (404.1)m).")

para("", space_after=2)
para("Sources: BLIL_Five_Year_Recovery_Action_Plan.docx (full plan); Account_Wise_Recovery_Updated.xlsx (account-level "
     "recovery and prediction); Top 10 Defaulter Updates.xlsx; cl_rpt_30.09.26.xlsx; Case_Status_November_2026_Consolidated.xlsx; "
     "live loan dashboard http://192.168.0.2:8081/loan/dashboard.php. All figures BDT million unless stated.",
     size=8.5, color=GREY, italic=True, space_after=0)

OUT = "D:/blil/BLIL_Five_Year_Recovery_Action_Plan_short.docx"
doc.save(OUT)
print("Saved:", OUT)
