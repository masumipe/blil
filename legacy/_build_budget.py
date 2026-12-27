"""Build D:\\blil\\BLIL_Budget_2027-2031.xlsx - BLIL 5-year budget (parent/standalone)."""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import _model

M = _model.build()
Y = _model.YEARS
FYS = [str(y) for y in Y]
N = len(Y)

# ---------------- styles ----------------
TITLE = Font(bold=True, size=14, color="FFFFFF")
SUBTITLE = Font(bold=True, size=11, color="1F3864")
HDR = Font(bold=True, color="FFFFFF")
BOLD = Font(bold=True)
FILL_HDR = PatternFill("solid", fgColor="1F4E78")
FILL_SUB = PatternFill("solid", fgColor="D9E1F2")
FILL_TOTAL = PatternFill("solid", fgColor="FFF2CC")
FILL_IN = PatternFill("solid", fgColor="E2EFDA")
FILL_OUT = PatternFill("solid", fgColor="FCE4D6")
thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
NUM = '#,##0.0;[Red](#,##0.0);"–"'
PCT = '0.0%'
MONEY = '#,##0.0;[Red](#,##0.0);"@"'

wb = openpyxl.Workbook()

def title_row(ws, text, ncols, row=1):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=text)
    c.font = TITLE; c.fill = FILL_HDR; c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[row].height = 24

def header_row(ws, row, labels):
    for j, lab in enumerate(labels, start=1):
        c = ws.cell(row=row, column=j, value=lab)
        c.font = HDR; c.fill = FILL_HDR; c.border = BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

def write_row(ws, row, label, vals, fmt=NUM, fill=None, bold=False):
    c = ws.cell(row=row, column=1, value=label); c.border = BORDER
    if bold: c.font = BOLD
    if fill: c.fill = fill
    for j, v in enumerate(vals, start=2):
        c = ws.cell(row=row, column=j, value=v)
        c.border = BORDER; c.number_format = fmt
        if bold: c.font = BOLD
        if fill: c.fill = fill

def numfmt_for(vals, pct=False):
    return PCT if pct else NUM

def sheet(wb, name):
    ws = wb.create_sheet(title=name) if name not in wb.sheetnames else wb[name]
    return ws

# ---------------- Sheet: Read Me ----------------
ws = wb.active
ws.title = "Read Me"
title_row(ws, "Bay Leasing & Investment Limited (BLIL)", 7)
ws.merge_cells("A2:G2")
ws["A2"] = "Five-Year Operating Budget (FY2027 - FY2031) - Parent / Standalone (Not Consolidated)"
ws["A2"].font = SUBTITLE
ws["A2"].alignment = Alignment(horizontal="center")
info = [
    ("Scope", "BLIL only (standalone). Subsidiaries (BLI Capital Ltd, BLI Securities Ltd) excluded."),
    ("Base date", "30 September 2026 balance sheet; October 2026 loan & deposit dashboards."),
    ("Units", "BDT million unless stated otherwise."),
    ("Currency", "Bangladeshi Taka (BDT)."),
    ("Sources", "liability_details.xlsx; BLIL_CashFlow.xlsb; BLIL with Subsidiary Accounts 30-09-2026.xls; loan/deposit dashboards (Oct-26)."),
    ("Market context", "Bangladesh Bank, Monthly Economic Trends, October 2026 (data to Aug-2026); ADB, Asian Development Outlook, September 2026 - see the Market Context sheet."),
    ("Nature", "Indicative management budget / turnaround plan, not a statutory forecast."),
]
r = 4
for k, v in info:
    ws.cell(row=r, column=1, value=k).font = Font(bold=True)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=7)
    ws.cell(row=r, column=2, value=v)
    ws.cell(row=r, column=2).alignment = Alignment(wrap_text=True, vertical="top")
    r += 1
ws.column_dimensions["A"].width = 16
for col in "BCDEFG":
    ws.column_dimensions[col].width = 18

# ---------------- Sheet: Assumptions ----------------
ws = wb.create_sheet("Assumptions")
title_row(ws, "Key Assumptions", 4)
header_row(ws, 3, ["Driver", "Assumption", "Rationale / link to base data", ""])
assump = [
    ("Loan book", "Fresh disbursement 750/1,500/1,700/2,000/2,300 (cum 8,250); lending yield 14.50% -> 13.50% on the whole performing book", "User drivers. One blended yield, no pool split; balance-sheet funded. Constant 2.00-point spread over cost of funds."),
    ("NPL ratio path", "61.2% -> 53.6% -> 41.6% -> 30.6% -> 19.1% -> 11.6%", "Cash recovery 2,050m + waiver 1,000m + write-off 1,500m + new formation 165m."),
    ("NPL waiver", "250 / 250 / 200 / 200 / 100 (cum 1,000m)", "Forgiven on settlement; charged to the provision stock, no P&L."),
    ("NPL write-off", "Tk 300m/yr (cum 1,500m): Mahabub Spinning; BLI Capital noted separately", "Charged to provision stock; BLI Capital is a subsidiary (standalone scope)."),
    ("Deposit collection", "500 / 750 / 1,000 / 1,250 / 1,450 (cum 4,950m); 50-member team (41 new) at +Tk 1.0m/month, salary +12% p.a.", "User driver. Replaces the +18% p.a. growth path; renewal ~80%."),
    ("Deposit encashments", "367 / 450 / 520 / 575 / 600 (net growth 133 / 300 / 480 / 675 / 850)", "User driver. Net public deposit build Tk 2,438m over five years."),
    ("Bank liabilities", "Repayment 400 / 250 / 250 / 175 / 125 (cum 1,200m); term deposits and borrowings repaid pro rata, no new drawings", "User driver. 40% term deposits / 60% borrowings split of the opening Tk 5,585m."),
    ("Effective cost of funds", "12.50% -> 12.00% -> 11.50% -> 11.50% -> 11.50%", "User driver. Applied to total deposits + borrowings (average balance)."),
    ("Lending yield", "14.50% -> 14.00% -> 13.50% -> 13.50% -> 13.50%", "User driver. Constant 2.00-point spread over cost of funds (12.50% -> 11.50%)."),
    ("Other income", "1.50% of fresh disbursement", "User driver. 750 / 1,500 / 1,700 / 2,000 / 2,300 base. Collected one-time at disbursement."),
    ("Dividend income", "50 / 55 / 60 / 65 / 70", "User driver. Replaces the earlier Tk 5-7m treasury income."),
    ("Operating expenses", "Base opex 94.5->114.9 + team cost 12.0->18.9 (+12% p.a.)", "9M-2026 opex annualised, + inflation; team 50 (9+41)."),
    ("Provision release on recovery", "Recovery x cover at open: 597 / 497 / 394 / 385 / 139 (cum 2,012, non-cash)", "Recovered NPLs release matched provision to income"),
    ("Provision top-up charge", "Charge 10 / 5 / 0 / 20 / 40 to the provision stock", "Conservative cover on 2% new NPL formation; stock falls on release + waiver + write-off net of this"),
    ("Funding", "No refinance facility; deposits + securities portfolio only", "Tk 1,368m requirement FY2028-31: raise it or scale disbursement."),
    ("Cash", "Operating floor Tk 300m", "Up from Tk 146m (incl. deposit shock buffer)."),
    ("Tax", "Nil (carried forward losses > Tk 3.2bn)", "Cumulative losses exceed profits."),
]
for i, (a, b, c) in enumerate(assump, start=4):
    ws.cell(row=i, column=1, value=a).font = Font(bold=True)
    ws.cell(row=i, column=2, value=b)
    ws.cell(row=i, column=3, value=c)
ws.column_dimensions["A"].width = 28
for col in "BCD":
    ws.column_dimensions[col].width = 30

# ---------------- Sheet: Loans ----------------
ws = wb.create_sheet("Loans")
title_row(ws, "Loan Budget - Gross Book", 7)
header_row(ws, 3, ["Item", "BDT million (FY2027-FY2031)"])
rows = [
    ("Opening gross loans", M["loan_open"], NUM),
    ("Add: fresh disbursement", M["disb_total"], NUM),
    ("Less: NPL cash recovery", [-v for v in M["npl_rec"]], NUM),
    ("Less: performing principal recovery", [-v for v in M["perf_rec"]], NUM),
    ("Less: NPL waiver", [-v for v in M["waiver"]], NUM),
    ("Less: NPL write-off", [-v for v in M["writeoff"]], NUM),
    ("Closing gross loans", M["loan_close"], NUM),
    ("Less: NPL balance", [-v for v in M["npl"]], NUM),
    ("NPL % of gross loans", M["npl_pct"], PCT),
]
for i, (label, vals, fmt) in enumerate(rows):
    r = 4 + i
    write_row(ws, r, label, vals, fmt=fmt, bold=(i == 6))
ws.cell(row=4, column=1).value = "Opening gross loans"
total_row = 4 + len(rows) - 1
ws.cell(row=total_row, column=1, value="Closing gross loans").font = BOLD

# ---------------- Sheet: Deposits ----------------
ws = wb.create_sheet("Deposits")
title_row(ws, "Deposit & Funding Budget", 7)
header_row(ws, 3, ["Item", "BDT million (FY2027-FY2031)"])
rows = [
    ("Public deposits - opening", M["pub_open"], NUM),
    ("Add: fresh public collection", M["dep_collect"], NUM),
    ("Less: encashments", [-v for v in M["encash"]], NUM),
    ("Public deposits - closing", M["pub_close"], NUM),
    ("Bank liabilities - opening (term + borrowings)", M["bank_liab_open"], NUM),
    ("Less: bank liability repayment (total)", [-v for v in M["bank_liab_repay"]], NUM),
    ("   of which: bank term deposits", [-v for v in M["bt_repay"]], NUM),
    ("   of which: borrowings", [-v for v in M["bor_repay"]], NUM),
    ("Bank liabilities - closing", M["bank_liab_close"], NUM),
    ("Total deposits - closing (public + term)", M["dep_close"], NUM),
    ("Borrowings - closing", M["bor_close"], NUM),
]
for i, (label, vals, fmt) in enumerate(rows):
    r = 4 + i
    write_row(ws, r, label, vals, fmt=fmt)

# ---------------- Sheet: Collections ----------------
ws = wb.create_sheet("Collections")
title_row(ws, "Loan Collection Budget", 7)
header_row(ws, 3, ["Item", "BDT million (FY2027-FY2031)"])
rows = [
    ("Interest received (cash)", M["int_receipts"], NUM),
    ("Principal (performing pools) recovered", M["perf_rec"], NUM),
    ("NPL cash recovered", M["npl_rec"], NUM),
    ("Total loan collection", M["collection"], NUM),
    ("Collection as % of opening loans", M["coll_pct"], PCT),
    ("Interest received / opex", M["int_cover_opex"], NUM),
]
for i, (label, vals, fmt) in enumerate(rows):
    r = 4 + i
    write_row(ws, r, label, vals, fmt=fmt)

ws = wb.create_sheet("NPL Recovery Plan")
title_row(ws, "NPL Recovery Plan - Parent (Standalone)", 6)
header_row(ws, 3, ["Borrower", "Recovery (BDT m)", "Share", ""])
r = 4
for name, amt in M["npl_rec_breakup"]:
    ws.cell(row=r, column=1, value=name)
    ws.cell(row=r, column=2, value=amt)
    ws.cell(row=r, column=3, value=amt / M["npl_rec_breakup_total"])
    r += 1
ws.cell(row=r, column=1, value="Total").font = BOLD
ws.cell(row=r, column=2, value=M["npl_rec_breakup_total"]).font = BOLD
ws.cell(row=r, column=3, value="Planned recovery / base NPL").font = BOLD
r += 2
ws.cell(row=r, column=1, value="Note: each recovered Taka releases the matched provision to income - Tk 2,012m over five years (non-cash). Waivers (Tk 1,000m) and write-offs (Tk 1,500m) consume the stock without touching the P&L. Named pipeline Tk 1,680m + residual portfolio Tk 370m = Tk 2,050m.")
r += 1
ws.cell(row=r, column=1, value="Write-off accounts: Mahabub Spinning; BLI Capital (subsidiary - excluded from standalone loan book, shown as memo).")

# ---------------- Sheet: Profit & Loss ----------------
ws = wb.create_sheet("Profit & Loss")
title_row(ws, "Profit & Loss Budget (Parent / Standalone)", 8)
header_row(ws, 3, ["Item", "BDT million (FY2027-FY2031)", ""])
rows = [
    ("Interest income - legacy book", M["int_legacy"], NUM),
    ("Interest income - new lending", M["int_core"], NUM),
    ("Total interest income", M["int_income"], NUM),
    ("Interest expense - deposits/borrow", M["int_dep_bor"], NUM),
    ("Total interest expense", M["int_expense"], NUM),
    ("Net interest income", M["nii"], NUM),
    ("Other operating income (1.5% of disbursement)", M["other_inc"], NUM),
    ("Dividend income", M["inv_income"], NUM),
    ("Total operating income", M["total_op_inc"], NUM),
    ("Operating expenses", M["opex"], NUM),
    ("Operating profit", M["op_profit"], NUM),
    ("Provision release / (charge) - net", M["provision"], NUM),
    ("   of which: release from NPL recovery", M["prov_release"], NUM),
    ("   of which: top-up charge on new NPLs", [-v for v in M["provision_charge"]], NUM),
    ("Profit before tax", M["pbt"], NUM),
    ("Tax", M["tax"], NUM),
    ("Net profit after tax", M["npat"], NUM),
]
for i, (label, vals, fmt) in enumerate(rows):
    r = 4 + i
    ws.cell(row=r, column=1, value=label)
    for j, v in enumerate(vals, start=2):
        c = ws.cell(row=r, column=j, value=v)
        c.number_format = fmt
        if i == len(rows) - 1:
            c.font = Font(bold=True)

# ---------------- Sheet: Cash Flow ----------------
ws = wb.create_sheet("Cash Flow")
title_row(ws, "Cash Flow Budget (Parent / Standalone)", 8)
header_row(ws, 3, ["Item", "BDT million (FY2027-FY2031)", ""])
rows = [
    ("Total cash inflow", M["total_in"], NUM),
    ("Total cash outflow", M["total_out"], NUM),
    ("Net cash before funding", M["net_before"], NUM),
    ("Investment liquidation (to cash)", M["draws"], NUM),
    ("Funding requirement (to raise)", M["funding_req"], NUM),
    ("Closing cash & equivalents", M["cash_close"], NUM),
    ("Memo: provision release (non-cash)", M["prov_release"], NUM),
    ("Memo: bank liabilities repaid", M["bank_liab_repay"], NUM),
]
for i, (label, vals, fmt) in enumerate(rows):
    r = 4 + i
    write_row(ws, r, label, vals, fmt=fmt, bold=(i == 6))

# ---------------- Sheet: Market Context ----------------
import _market_context

_market_context.add_excel_sheet(wb, index=1)

# ---------------- Save ----------------
wb.save(r"D:\blil\BLIL_Budget_2027-2031.xlsx")
print("saved", len(wb.sheetnames), "sheets:", wb.sheetnames)
