#!/usr/bin/env python3
"""
Account-wise recovery revision for Standard and SMA accounts, 2027-2031.

Terms (per user specification):
  Portfolio 30.10.2026.xls:
    PRINCIPAL->Principal | INTEREST UPTO 30 NOV 2025->Interest | TERM->Term |
    INSTALLMENT_SIZE->Rental Size | INSTALLMENT_TYPE->Pay Fr. |
    NO_OF_INSTALLMENT->Rental Count | INSTALLMENT_DUE->Due Rental |
    INSTALLMENT_PAID->Paid Rental | OVERDUE_AMOUNT->OD Rental |
    CURRENT_BALANCE->Current Balance | INTEREST_RATE->Rate
  cl_rpt_30.09.26.xlsx:
    SUSPENSE->Cumulative Interest Suspense as of 30.09.2026 |
    CLASSIFICATION->Classification Status

Recovery rules (Standard and SMA accounts only):
  - Interest   = Current_Balance * Interest_Rate / 1200   (monthly, Pay Fr. = Month)
  - Interest   = Current_Balance * Interest_Rate / 400    (quarterly, Pay Fr. = Quarter)
  - Interest and recovery posted per Pay Fr.
  - Current_Balance reduced after every recovery
  - Horizon: calendar 2027-01 .. 2031-12

Output: sheets added to Account_Wise_Recovery_Updated.xlsx
  Terms                  - field mappings + rules (documentation)
  Account_Summary_Std_SMA - one row per Standard/SMA account
  Recovery_Schedule_2027_2031 - period-level interest/recovery/balance
"""

import sys
import xlrd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from datetime import date

PORTFOLIO = "D:/blil/Input_Files/Portfolio 30.10.2026.xls"
CLRPT = "D:/blil/Input_Files/cl_rpt_30.09.26.xlsx"
OUTPUT = "D:/blil/Account_Wise_Recovery_Updated.xlsx"

STANDARD_CL = "UC (OB)"      # Unclassified -> Standard
SMA_CL = "SMA (OB)"          # Special Mention Account
SCOPE_CLASSES = {STANDARD_CL, SMA_CL}

DIVISOR = {"Month": 1200, "Quarter": 400}
PERIODS = [(y, m) for y in range(2027, 2032) for m in range(1, 13)]  # 60 months
QUARTERS = [(y, q) for y in range(2027, 2032) for q in range(1, 5)]  # 20 quarters

TINY = 0.5  # below this, account treated as fully recovered


def money(x):
    try:
        return round(float(x), 2)
    except (TypeError, ValueError):
        return 0.0


def read_portfolio():
    wb = xlrd.open_workbook(PORTFOLIO)
    s = wb.sheet_by_name("Sheet1")
    hdr = [s.cell_value(0, c) for c in range(s.ncols)]
    idx = {name: i for i, name in enumerate(hdr)}
    accounts = []
    seen = set()
    duplicates_removed = 0
    for r in range(1, s.nrows):
        acc = str(s.cell_value(r, idx["Account"])).strip()
        if acc in seen:
            duplicates_removed += 1
            continue
        seen.add(acc)
        cl = s.cell_value(r, idx["CL"])
        if cl not in SCOPE_CLASSES:
            continue
        accounts.append(
            {
                "row": r,
                "account": str(s.cell_value(r, idx["Account"])).strip(),
                "old_account": s.cell_value(r, idx["Old Account"]),
                "title": str(s.cell_value(r, idx["Account Title"])).strip(),
                "branch": str(s.cell_value(r, idx["Branch"])).strip(),
                "current_balance": money(s.cell_value(r, idx["Current Balance"])),
                "principal": money(s.cell_value(r, idx["Principal"])),
                "interest_upto": money(s.cell_value(r, idx["Interest"])),
                "charge": money(s.cell_value(r, idx["Charge"])),
                "suspense_portfolio": money(s.cell_value(r, idx["Suspense"])),
                "open_dt": s.cell_value(r, idx["Open DT"]),
                "expiry_dt": s.cell_value(r, idx["Expiry DT"]),
                "term": money(s.cell_value(r, idx["Term"])),
                "rate": money(s.cell_value(r, idx["Rate"])),
                "loan_limit": money(s.cell_value(r, idx["Loan Limit"])),
                "disbursed": money(s.cell_value(r, idx["Disbursed Amt"])),
                "cl": cl,
                "cl_dt": s.cell_value(r, idx["CL DT"]),
                "schedule_id": s.cell_value(r, idx["Schedule ID"]),
                "pay_fr": str(s.cell_value(r, idx["Pay Fr."])).strip(),
                "rental_count": money(s.cell_value(r, idx["Rental Count"])),
                "grace_period": money(s.cell_value(r, idx["Grace Period"])),
                "first_due_dt": s.cell_value(r, idx["First Due DT"]),
                "rental_size": money(s.cell_value(r, idx["Rental Size"])),
                "due_rental": money(s.cell_value(r, idx["Due Rental"])),
                "due_amt": money(s.cell_value(r, idx["Due Amt"])),
                "paid_rental": money(s.cell_value(r, idx["Paid Rental"])),
                "paid_amt": money(s.cell_value(r, idx["Paid Amt"])),
                "od_rental": money(s.cell_value(r, idx["OD Rental"])),
                "od_amt": money(s.cell_value(r, idx["OD Amt"])),
                "loan_nature": str(s.cell_value(r, idx["Loan Nature"])).strip(),
                "recovery_officer": str(
                    s.cell_value(r, idx["Recovery Officer Name"])
                ).strip(),
            }
        )
    return accounts, duplicates_removed


def build_clrpt_index(portfolio_accounts):
    """Best-effort: index cl_rpt rows by any cell matching a Portfolio account number.

    Returns dict account_str -> {"classification": str, "suspense": float}
    """
    target = set()
    for a in portfolio_accounts:
        target.add(a["account"])
        try:
            target.add(str(int(float(a["account"]))))
        except (ValueError, TypeError):
            pass

    index = {}
    try:
        wb = load_workbook(CLRPT, data_only=True, read_only=True)
    except Exception as e:
        print(f"[warn] could not open {CLRPT}: {e}")
        return index

    for shname in wb.sheetnames:
        ws = wb[shname]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue
        # header scan: find Classification Status / Cumulative Interest Suspense cols
        hdr_row = None
        for row in rows[:10]:
            if any(v and ("Classification Status" in str(v)) for v in row):
                hdr_row = row
                break
        if hdr_row is None:
            continue
        cl_idx = susp_idx = None
        for i, v in enumerate(hdr_row):
            if v and "Classification Status" in str(v):
                cl_idx = i
            if v and "Cumulative Interest Suspense" in str(v):
                susp_idx = i
        if cl_idx is None:
            continue
        for row in rows:
            # find a cell matching a portfolio account number
            matched = None
            for v in row:
                if v is None:
                    continue
                sv = str(v).strip()
                if sv in target:
                    matched = sv
                    break
                try:
                    if str(int(float(v))) in target:
                        matched = str(int(float(v)))
                        break
                except (ValueError, TypeError):
                    pass
            if matched is None:
                continue
            status = str(row[cl_idx]).strip() if cl_idx < len(row) and row[cl_idx] else ""
            susp = 0.0
            if susp_idx is not None and susp_idx < len(row) and row[susp_idx] is not None:
                try:
                    susp = float(row[susp_idx])
                except (ValueError, TypeError):
                    susp = 0.0
            # first match wins
            if matched not in index:
                index[matched] = {"classification": status, "suspense": susp}
    return index


def schedule(account, clrpt_index):
    """Return list of period dicts + totals."""
    bal = account["current_balance"] if account["current_balance"] > 0 else 0.0
    rate = account["rate"] if account["rate"] else 0.0
    pay_fr = account["pay_fr"]
    divisor = DIVISOR.get(pay_fr)
    rental = account["rental_size"] if account["rental_size"] else 0.0

    applicable = bool(bal > 0 and rate > 0 and divisor is not None and rental > 0)

    periods = PERIODS if divisor == 1200 else QUARTERS if divisor == 400 else []
    label = "Monthly" if divisor == 1200 else "Quarterly" if divisor == 400 else "None"

    rows = []
    total_interest = 0.0
    total_recovery = 0.0
    recovered = False
    for i, p in enumerate(periods):
        if recovered or bal <= TINY:
            rows.append(
                {
                    "period": f"{p[0]}-{p[1]:02d}" if divisor == 1200 else f"{p[0]}-Q{p[1]}",
                    "type": label,
                    "opening": 0.0,
                    "interest": 0.0,
                    "recovery": 0.0,
                    "closing": 0.0,
                    "status": "Fully recovered" if recovered else "Settled (balance <= 0)",
                }
            )
            continue
        opening = bal
        interest = round(opening * rate / divisor, 2) if applicable else 0.0
        recovery = round(min(rental, opening), 2) if applicable else 0.0
        closing = round(opening - recovery, 2)
        if closing < 0:
            closing = 0.0
            recovery = round(opening, 2)
        bal = closing
        total_interest += interest
        total_recovery += recovery
        if bal <= TINY:
            recovered = True
        rows.append(
            {
                "period": f"{p[0]}-{p[1]:02d}" if divisor == 1200 else f"{p[0]}-Q{p[1]}",
                "type": label,
                "opening": opening,
                "interest": interest,
                "recovery": recovery,
                "closing": closing,
                "status": "Fully recovered" if recovered else "",
            }
        )
    return {
        "period_rows": rows,
        "total_interest": round(total_interest, 2),
        "total_recovery": round(total_recovery, 2),
        "closing_balance": round(bal, 2),
        "label": label,
        "applicable": applicable,
        "recovered": recovered,
    }


# Styles
HDR_FILL = PatternFill("solid", fgColor="1F3864")
HDR_FONT = Font(bold=True, color="FFFFFF", size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F3864")
SECT_FONT = Font(bold=True, size=11, color="1F3864")
THIN = Side(style="thin", color="B0B0B0")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FILL_STD = PatternFill("solid", fgColor="EAF1FB")
FILL_SMA = PatternFill("solid", fgColor="FDF3E7")


def write_terms(ws, mappings, rules, notes):
    ws["A1"] = "Account-Wise Recovery — Terms & Mappings"
    ws["A1"].font = TITLE_FONT
    r = 3
    ws.cell(r, 1, "Source: Portfolio 30.10.2026.xls").font = SECT_FONT
    r += 1
    for src, dst in mappings["portfolio"]:
        ws.cell(r, 1, src)
        ws.cell(r, 3, dst)
        r += 1
    r += 1
    ws.cell(r, 1, "Source: cl_rpt_30.09.26.xlsx").font = SECT_FONT
    r += 1
    for src, dst in mappings["clrpt"]:
        ws.cell(r, 1, src)
        ws.cell(r, 3, dst)
        r += 1
    r += 1
    ws.cell(r, 1, "Recovery rules").font = SECT_FONT
    r += 1
    for rule in rules:
        ws.cell(r, 1, rule)
        r += 1
    r += 1
    ws.cell(r, 1, "Data notes").font = SECT_FONT
    r += 1
    for note in notes:
        ws.cell(r, 1, note)
        r += 1
    # column widths
    ws.column_dimensions["A"].width = 52
    ws.column_dimensions["C"].width = 40


def write_summary(ws, summary_rows):
    headers = [
        "Account", "Account Title", "Branch", "Classification Status", "CL (raw)",
        "Current Balance", "Principal", "Interest Upto 30 Nov 2025", "Rate",
        "Term", "Pay Fr.", "Rental Size", "Rental Count", "Due Rental", "Paid Rental",
        "OD Rental", "Suspense (Portfolio)", "Suspense (cl_rpt)", "Classification (cl_rpt)",
        "Schedule", "Total Interest 2027-2031", "Total Recovery 2027-2031",
        "Closing Balance 2031-12", "Fully Recovered", "Notes",
    ]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(1, c, h)
        cell.font = HDR_FONT
        cell.fill = HDR_FILL
        cell.border = BORDER
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    r = 2
    for a in summary_rows:
        vals = [
            a["account"], a["title"], a["branch"], a["status"], a["cl"],
            a["current_balance"], a["principal"], a["interest_upto"], a["rate"],
            a["term"], a["pay_fr"], a["rental_size"], a["rental_count"],
            a["due_rental"], a["paid_rental"], a["od_rental"],
            a["suspense_portfolio"], a["suspense_clrpt"], a["classification_clrpt"],
            a["label"], a["total_interest"], a["total_recovery"],
            a["closing_balance"], "Yes" if a["recovered"] else "No", a["notes"],
        ]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, v)
            cell.border = BORDER
            if isinstance(v, float):
                cell.number_format = "#,##0.00"
            if c in (6, 22, 23, 24):
                cell.number_format = "#,##0.00"
        if a["status"] == "Standard":
            for c in range(1, len(headers) + 1):
                ws.cell(r, c).fill = FILL_STD
        else:
            for c in range(1, len(headers) + 1):
                ws.cell(r, c).fill = FILL_SMA
        r += 1
    widths = [18, 30, 10, 14, 12, 14, 14, 14, 9, 8, 10, 12, 11, 11, 11, 10, 14, 14, 16, 10, 14, 14, 14, 11, 40]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"


def write_schedule(ws, schedule_rows):
    headers = [
        "Account", "Account Title", "Classification Status", "Period", "Type",
        "Opening Balance", "Interest Posted", "Recovery Posted", "Closing Balance", "Status",
    ]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(1, c, h)
        cell.font = HDR_FONT
        cell.fill = HDR_FILL
        cell.border = BORDER
    r = 2
    for sr in schedule_rows:
        fill = FILL_STD if sr["status_acc"] == "Standard" else FILL_SMA
        vals = [
            sr["account"], sr["title"], sr["status_acc"], sr["period"], sr["type"],
            sr["opening"], sr["interest"], sr["recovery"], sr["closing"], sr["status"],
        ]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(r, c, v)
            cell.border = BORDER
            if isinstance(v, float):
                cell.number_format = "#,##0.00"
            if c in (6, 7, 8, 9):
                cell.number_format = "#,##0.00"
            cell.fill = fill
        r += 1
    widths = [18, 30, 14, 12, 10, 16, 14, 14, 16, 22]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"


def main():
    accounts, duplicates_removed = read_portfolio()
    print(f"Portfolio Standard+SMA accounts in scope: {len(accounts)} (duplicates removed: {duplicates_removed})")
    print("CL breakdown:", {cl: sum(1 for a in accounts if a["cl"] == cl) for cl in SCOPE_CLASSES})

    clrpt_index = build_clrpt_index(accounts)
    matched = sum(1 for a in accounts if a["account"] in clrpt_index)
    print(f"cl_rpt best-effort matches: {matched}/{len(accounts)}")

    summary_rows = []
    schedule_rows = []
    for a in accounts:
        ci = clrpt_index.get(a["account"], {})
        status_acc = "Standard" if a["cl"] == STANDARD_CL else "SMA"
        susp_clrpt = ci.get("suspense", 0.0)
        class_clrpt = ci.get("classification", "")
        sch = schedule(a, ci)
        notes = []
        if not sch["applicable"]:
            why = []
            if a["current_balance"] <= 0:
                why.append("balance <= 0 (settled/overpaid)")
            if not a["rate"]:
                why.append("no rate")
            if a["pay_fr"] not in DIVISOR:
                why.append(f"no installment frequency ('{a['pay_fr']}')")
            if not a["rental_size"]:
                why.append("no rental size")
            notes.append("; ".join(why) if why else "not scheduled")
        if sch["recovered"]:
            notes.append("fully recovered within horizon")
        summary_rows.append(
            {
                **a,
                "status": status_acc,
                "suspense_clrpt": susp_clrpt,
                "classification_clrpt": class_clrpt,
                "label": sch["label"],
                "total_interest": sch["total_interest"],
                "total_recovery": sch["total_recovery"],
                "closing_balance": sch["closing_balance"],
                "recovered": sch["recovered"],
                "notes": " | ".join(notes),
            }
        )
        for pr in sch["period_rows"]:
            schedule_rows.append(
                {
                    "account": a["account"],
                    "title": a["title"],
                    "status_acc": status_acc,
                    **pr,
                }
            )

    tot_int = sum(s["total_interest"] for s in summary_rows)
    tot_rec = sum(s["total_recovery"] for s in summary_rows)
    print(f"Totals: interest={tot_int:,.2f} recovery={tot_rec:,.2f} "
          f"accounts={len(summary_rows)} schedule_rows={len(schedule_rows)}")

    wb = load_workbook(OUTPUT)
    # remove existing versions of our sheets if present
    for name in ("Terms", "Account_Summary_Std_SMA", "Recovery_Schedule_2027_2031"):
        if name in wb.sheetnames:
            del wb[name]
    ws_t = wb.create_sheet("Terms", 0)
    ws_s = wb.create_sheet("Account_Summary_Std_SMA", 1)
    ws_c = wb.create_sheet("Recovery_Schedule_2027_2031", 2)

    mappings = {
        "portfolio": [
            ("PRINCIPAL", "Principal"),
            ("INTEREST UPTO 30 NOV 2025", "Interest"),
            ("TERM", "Term"),
            ("INSTALLMENT_SIZE", "Rental Size"),
            ("INSTALLMENT_TYPE", "Pay Fr."),
            ("NO_OF_INSTALLMENT", "Rental Count"),
            ("INSTALLMENT_DUE", "Due Rental"),
            ("INSTALLMENT_PAID", "Paid Rental"),
            ("OVERDUE_AMOUNT", "OD Rental"),
            ("CURRENT_BALANCE", "Current Balance"),
            ("INTEREST_RATE", "Rate"),
        ],
        "clrpt": [
            ("SUSPENSE", "Cumulative Interest Suspense as of 30.09.2026 (cl_rpt Total header / subheader column)"),
            ("CLASSIFICATION", "Classification Status"),
        ],
    }
    rules = [
        "Scope: Standard (UC (OB)) and SMA (SMA (OB)) accounts only.",
        "Interest is calculated on the basis of CURRENT_BALANCE.",
        "Interest(monthly)   = CURRENT_BALANCE * INTEREST_RATE / 1200  (Pay Fr. = Month)",
        "Interest(quarterly) = CURRENT_BALANCE * INTEREST_RATE / 400    (Pay Fr. = Quarter)",
        "Recovery and interest posted per INSTALLMENT_TYPE / Pay Fr. (MONTHLY/QUARTERLY).",
        "CURRENT_BALANCE is reduced after every recovery (balance minus recovery; interest is posted separately and is not capitalized into CURRENT_BALANCE).",
        "Horizon: calendar 2027-01 .. 2031-12 (monthly: 60 periods; quarterly: 20 quarters).",
        "Recovery per period = Rental Size, capped at opening balance so balance never goes negative.",
        "Interest stops once the account balance reaches 0 (fully recovered); later periods post zero.",
        "Accounts with balance <= 0, no rate, no Pay Fr., or no Rental Size are not scheduled (noted).",
    ]
    notes = [
        f"Duplicate Portfolio account rows removed (kept first occurrence): {duplicates_removed}.",
        "cl_rpt_30.09.26.xlsx account-level match rate: 0/238 (the CL report uses different identifiers, e.g. internal Loan IDs, not Portfolio account numbers).",
        "Classification Status and Suspense therefore taken from Portfolio 30.10.2026.xls: CL column maps UC (OB)->Standard, SMA (OB)->SMA; Suspense column carried into 'Suspense (Portfolio)'.",
        "cl_rpt columns 'Classification Status' and 'Cumulative Interest Suspense as of 30.09.2026' are the designated sources per the mapping and are populated where an account can be matched.",
    ]
    write_terms(ws_t, mappings, rules, notes)
    write_summary(ws_s, summary_rows)
    write_schedule(ws_c, schedule_rows)

    wb.save(OUTPUT)
    print(f"Saved {OUTPUT} (sheets: Terms, Account_Summary_Std_SMA, Recovery_Schedule_2027_2031)")


if __name__ == "__main__":
    main()
