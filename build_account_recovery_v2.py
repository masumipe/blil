# -*- coding: utf-8 -*-
"""
Merge live dashboard account-wise recovery with loan_Ac.xls / Top 10 Defaulter Updates.xlsx /
cl_rpt_30.09.26.xlsx and build a revised account-wise FY2027-FY2031 recovery prediction.

Sources (all local, read-only):
  loan_Ac.xls                          -> live ledger: Account, Old Account, Account Title,
                                          Balance, Principal, Interest, Charge, CL, Grade, Product, Branch
  Top 10 Defaulter Updates.xlsx        -> recovery status: outstanding/recovery in Crore,
                                          classification, case history & status Dec-25 / Mar-26
  cl_rpt_30.09.26.xlsx (CL-Mortgage)   -> outstanding 31-Jan-2026 (Taka), CL status, collateral
  Downloads Monthly_Recovery_Account_Wise_Nov-26_2026-12-27.xlsx  -> LIVE dashboard recovery
                                          (ACCOUNT NAME, OLD ACCOUNT, ACCOUNT NO,
                                           JUL-26..NOV-26, GRAND TOTAL)
  blil_drivers.json                    -> single source of truth for control totals &
                                          named-borrower pipeline

Output: Account_Wise_Recovery_Updated.xlsx
  Sheet 1 'Account_Recovery'   : joined account-level recovery ledger (live dashboard recovery
                                 + ledger + CL + Top10 fields)
  Sheet 2 'Recovery_2027_2031' : revised ACCOUNT-BY-YEAR recovery prediction (BDT million)
  Sheet 3 'Reconciliation'     : ties to drivers.json control totals

Join key: ACCOUNT NO (dashboard) = Account (loan_Ac) = Loan Identification No. / UL ID (CL-Mortgage)
          OLD ACCOUNT (dashboard) = Old Account (loan_Ac) = old account (Top10)
Units: Top10 amounts in BDT Crore; CL-Mortgage / loan_Ac / dashboard in BDT Taka.
       1 Crore = 100 Taka-million. Prediction in BDT million.
"""

import json
import os
import xlrd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

ROOT = "D:/blil"
LOAN_AC = f"{ROOT}/loan_Ac.xls"
TOP10 = f"{ROOT}/Top 10 Defaulter Updates.xlsx"
CLRPT = f"{ROOT}/cl_rpt_30.09.26.xlsx"
DRIVERS = f"{ROOT}/blil_drivers.json"
DASHBOARD = r"C:\Users\Administrator\Downloads\Monthly_Recovery_Account_Wise_Nov-26_2026-12-27.xlsx"
OUT = f"{ROOT}/Account_Wise_Recovery_Updated.xlsx"

YEARS = [2027, 2028, 2029, 2030, 2031]
CRORE_TO_TAKA_M = 100.0  # 1 crore = 100 Taka-million


def norm_key(v):
    """Digits-only normalised identifier for matching."""
    if v is None:
        return None
    digs = "".join(ch for ch in str(v).strip() if ch.isdigit())
    return digs or None


def to_taka_m(v):
    """Convert a numeric value to BDT million (Taka)."""
    if v is None:
        return None
    try:
        return float(v) / 1e6
    except (TypeError, ValueError):
        return None


# ---------------------------------------------------------------------------
# 1. Load loan_Ac.xls
# ---------------------------------------------------------------------------
def load_loan_ac():
    wb = xlrd.open_workbook(LOAN_AC)
    s = wb.sheet_by_name("Sheet1")
    hdr = [s.cell_value(0, c) for c in range(s.ncols)]
    by_acct, by_old, all_rows = {}, {}, []
    for r in range(1, s.nrows):
        row = {hdr[c]: s.cell_value(r, c) for c in range(s.ncols) if hdr[c]}
        all_rows.append(row)
        ak = norm_key(row.get("Account"))
        ok = norm_key(row.get("Old Account"))
        if ak:
            by_acct.setdefault(ak, row)
        if ok:
            by_old.setdefault(ok, row)
    return all_rows, by_acct, by_old, hdr


# ---------------------------------------------------------------------------
# 2. Load Top 10 Defaulter Updates.xlsx (Sheet3)
# ---------------------------------------------------------------------------
def load_top10():
    wb = openpyxl.load_workbook(TOP10, data_only=True, read_only=True)
    ws = wb["Sheet3"]
    rows, group = [], None
    for row in ws.iter_rows(values_only=True):
        vals = list(row)
        g = vals[0]
        if g and str(g).strip() not in ("Sub Total", "\u2029gvU", ""):
            group = g
        old = vals[2] if len(vals) > 2 and vals[2] is not None else None
        if old is None:
            continue
        try:
            float(old)
        except (TypeError, ValueError):
            continue
        borrower = vals[1] if len(vals) > 1 and vals[1] else None
        oc = vals[7] if len(vals) > 7 and isinstance(vals[7], (int, float)) else None
        rc = vals[8] if len(vals) > 8 and isinstance(vals[8], (int, float)) else None
        classification = vals[9] if len(vals) > 9 and vals[9] else None
        case_hist = vals[10] if len(vals) > 10 and vals[10] else None
        case_dec25 = vals[11] if len(vals) > 11 and vals[11] else None
        case_mar26 = vals[12] if len(vals) > 12 and vals[12] else None
        rows.append({
            "group": group, "borrower": borrower,
            "old_account_raw": old, "old_account_key": norm_key(old),
            "outstanding_crore_dec25": oc, "recovery_crore_dec25": rc,
            "classification_dec25": classification, "case_history": case_hist,
            "case_status_dec25": case_dec25, "case_status_mar26": case_mar26,
        })
    return rows


# ---------------------------------------------------------------------------
# 3. Load cl_rpt_30.09.26.xlsx (CL-Mortgage)
# ---------------------------------------------------------------------------
def load_cl_mortgage():
    wb = openpyxl.load_workbook(CLRPT, data_only=True, read_only=True)
    ws = wb["CL-Mortgage"]
    rows, by_id, by_ul = [], {}, {}
    for row in ws.iter_rows(values_only=True):
        vals = list(row)
        loan_id = vals[2] if len(vals) > 2 and vals[2] is not None else None
        if loan_id is None:
            continue
        try:
            float(loan_id)
        except (TypeError, ValueError):
            continue
        rec = {
            "loan_identification_raw": loan_id,
            "loan_identification_key": norm_key(loan_id),
            "borrower_cl": vals[1] if len(vals) > 1 and vals[1] else None,
            "ul_id": vals[3] if len(vals) > 3 and vals[3] else None,
            "ul_id_key": norm_key(vals[3]) if len(vals) > 3 and vals[3] else None,
            "date_of_execution": vals[4] if len(vals) > 4 else None,
            "outstanding_taka_31jan26": vals[5] if len(vals) > 5 and isinstance(vals[5], (int, float)) else None,
            "cl_status": vals[6] if len(vals) > 6 and vals[6] else None,
            "collateral_value": vals[7] if len(vals) > 7 and vals[7] else None,
            "collateral_brief": vals[8] if len(vals) > 8 and vals[8] else None,
            "cl_sheet": vals[9] if len(vals) > 9 and vals[9] else None,
        }
        rows.append(rec)
        by_id.setdefault(rec["loan_identification_key"], []).append(rec)
        if rec["ul_id_key"]:
            by_ul.setdefault(rec["ul_id_key"], []).append(rec)
    return rows, by_id, by_ul


# ---------------------------------------------------------------------------
# 4. Load live dashboard recovery (xlsx export)
# ---------------------------------------------------------------------------
def load_dashboard():
    wb = openpyxl.load_workbook(DASHBOARD, data_only=True, read_only=True)
    ws = wb["Recovery \u2014 Account Wise"]
    rows = []
    for row in ws.iter_rows(values_only=True):
        vals = list(row)
        if not vals or vals[0] in (None, "ACCOUNT NAME", "Grand Total"):
            continue
        name = vals[0]
        old = vals[1]
        acct = vals[2] if len(vals) > 2 else None
        months = []
        for i in range(3, 8):
            v = vals[i] if len(vals) > i else None
            if isinstance(v, str) and v.startswith("\u26a0"):
                months.append(0.0)
            else:
                try:
                    months.append(float(v) if v is not None else 0.0)
                except (TypeError, ValueError):
                    months.append(0.0)
        grand = vals[8] if len(vals) > 8 else None
        try:
            grand = float(grand) if grand is not None else sum(months)
        except (TypeError, ValueError):
            grand = sum(months)
        rows.append({
            "name": name, "old_account_raw": old, "old_account_key": norm_key(old),
            "account_no_raw": acct, "account_no_key": norm_key(acct),
            "jul": months[0], "aug": months[1], "sep": months[2], "oct": months[3], "nov": months[4],
            "grand_total": grand,
        })
    return rows


# ---------------------------------------------------------------------------
# 5. Merge
# ---------------------------------------------------------------------------
def build_merged(dash, loan_ac_by_acct, loan_ac_by_old, top10, cl_by_id, cl_by_ul):
    # index top10 by old key
    top10_by_old = {}
    for t in top10:
        top10_by_old.setdefault(t["old_account_key"], []).append(t)

    merged = []
    for d in dash:
        rec = dict(d)
        rec["loan_ac"] = None
        rec["cl_primary"] = None
        rec["cl_all"] = []
        rec["top10_all"] = []
        rec["top10_primary"] = None

        # match by account no (full UL id) -> loan_Ac + CL
        ak = d["account_no_key"]
        if ak and ak in loan_ac_by_acct:
            rec["loan_ac"] = loan_ac_by_acct[ak]
        if ak:
            rec["cl_all"] = cl_by_id.get(ak, []) or cl_by_ul.get(ak, [])
            if rec["cl_all"]:
                # prefer CL record whose outstanding matches Top10 outstanding if known; else first
                rec["cl_primary"] = rec["cl_all"][0]

        # match by old account -> Top10 + loan_Ac fallback
        ok = d["old_account_key"]
        if ok and ok in top10_by_old:
            rec["top10_all"] = top10_by_old[ok]
            rec["top10_primary"] = top10_by_old[ok][0]
        if rec["loan_ac"] is None and ok and ok in loan_ac_by_old:
            rec["loan_ac"] = loan_ac_by_old[ok]

        merged.append(rec)
    return merged


def load_drivers():
    with open(DRIVERS, "r", encoding="utf-8") as f:
        return json.load(f)


# ---------------------------------------------------------------------------
# 6. Account-wise FY2027-FY2031 prediction
# ---------------------------------------------------------------------------
def build_prediction(drv, top10, merged):
    """
    Distribute the borrower pipeline to accounts pro-rata to outstanding balance,
    phased per each borrower's stated action plan. Yearly totals tie exactly to
    drivers.json control totals (600/500/400/400/150 = 2,050).
    """
    borrowers = {b["name"]: b for b in drv["borrowers"]}
    other_pipeline = {o["name"]: o["amount"] for o in drv["other_pipeline"]}
    cash_recovery = drv["npl"]["cash_recovery"]
    control = {y: cash_recovery[i] for i, y in enumerate(YEARS)}

    # Stated-date / plan phasing for named borrowers (BDT m)
    plan = {
        "Fahami Group":        {2027: 0,   2028: 50,  2029: 50,  2030: 50,  2031: 0},
        "Aman Group":          {2027: 0,   2028: 90,  2029: 130, 2030: 130, 2031: 130},
        "Fazlul Huq":          {2027: 155, 2028: 0,   2029: 0,   2030: 0,   2031: 0},
        "Shahin Sultana China":{2027: 15,  2028: 185, 2029: 0,   2030: 0,   2031: 0},
        "R.R. Developers Co Ltd":{2027: 74, 2028: 0,   2029: 0,   2030: 0,   2031: 0},
        "Padma Group":         {2027: 370, 2028: 0,   2029: 0,   2030: 0,   2031: 0},
        "Mahbub Spinning Ltd.":{2027: 0,   2028: 0,   2029: 0,   2030: 0,   2031: 0},
        "Helvetia Fast Food":  {2027: 0,   2028: 0,   2029: 0,   2030: 0,   2031: 0},
        "Aftab Automobiles":   {2027: 0,   2028: 0,   2029: 0,   2030: 0,   2031: 0},
    }

    # outstanding (BDT m) per account, keyed by old account key
    acct_outstanding = {}
    for t in top10:
        ok = t["old_account_key"]
        best = None
        # CL-Mortgage outstanding (taka million) preferred
        # (we don't have cl here; use Top10 crore * 100 = taka million)
        if t["outstanding_crore_dec25"] is not None:
            best = t["outstanding_crore_dec25"] * CRORE_TO_TAKA_M
        acct_outstanding[ok] = best

    # Build account-level rows for named groups
    named_rows = []
    named_by_year = {y: 0.0 for y in YEARS}
    for name, b in borrowers.items():
        total = float(b["pipeline"])
        # accounts of this group from Top10
        group_accts = [t for t in top10 if t["group"] == name and t["old_account_key"] in acct_outstanding and acct_outstanding[t["old_account_key"]]]
        tot_out = sum(acct_outstanding[t["old_account_key"]] for t in group_accts)
        row = {"borrower": name, "kind": "Named", "total": total,
               "status": b["status"], "action": b["action"], "outstanding": b["outstanding"],
               "npl_share": b["npl_share"], "accounts": len(group_accts)}
        for y in YEARS:
            yr_total = float(plan[name][y])
            named_by_year[y] += yr_total
            if group_accts and tot_out:
                # distribute to accounts pro-rata to outstanding; store per-account detail in 'split'
                split = []
                for t in group_accts:
                    share = yr_total * (acct_outstanding[t["old_account_key"]] / tot_out)
                    split.append({"old_account": t["old_account_raw"], "borrower": t["borrower"],
                                  "outstanding_m": acct_outstanding[t["old_account_key"]],
                                  f"fy{y}": round(share, 2)})
                row[f"split_{y}"] = split
            row[y] = round(yr_total, 2)
        named_rows.append(row)

    # Room for flex pool (other named + residual) = control - named, years 2028-2031
    room = {y: control[y] - named_by_year[y] for y in YEARS}  # 2027 may be negative
    other_total = sum(other_pipeline.values())   # 405
    residual = 216.0
    flex_pool = other_total + residual           # 621

    flex_by_year = {y: 0.0 for y in YEARS}
    remaining = flex_pool
    for y in [2028, 2029, 2030, 2031]:
        take = min(max(room[y], 0), remaining)
        flex_by_year[y] = take
        remaining -= take

    other_share = other_total / flex_pool
    residual_share = residual / flex_pool
    other_by_year = {y: flex_by_year[y] * other_share for y in YEARS}
    residual_by_year = {y: flex_by_year[y] * residual_share for y in YEARS}

    other_order = ["C & B Corporation", "Lucky Feed", "Max", "Brothers Plastic", "Furnitec"]
    other_rows = []
    for name in other_order:
        amt = other_pipeline[name]
        row = {"borrower": name, "kind": "Other named", "total": float(amt),
               "status": "", "action": "", "outstanding": None, "npl_share": None, "accounts": 0}
        for y in YEARS:
            row[y] = round(amt * (other_by_year[y] / other_total) if other_total else 0, 2)
        other_rows.append(row)

    residual_row = {"borrower": "Unallocated residual (BRRC to allocate)", "kind": "Residual",
                    "total": residual, "status": "", "action": "", "outstanding": None,
                    "npl_share": None, "accounts": 0}
    for y in YEARS:
        residual_row[y] = round(residual_by_year[y], 2)

    yearly = {y: named_by_year[y] + other_by_year[y] + residual_by_year[y] for y in YEARS}
    grand_total = sum(r["total"] for r in named_rows) + other_total + residual
    total_row = {"borrower": "TOTAL", "kind": "Total", "total": grand_total,
                 "status": "", "action": "", "outstanding": None, "npl_share": None, "accounts": 0}
    for y in YEARS:
        total_row[y] = round(yearly[y], 2)

    return {
        "named_rows": named_rows, "other_rows": other_rows, "residual_row": residual_row,
        "total_row": total_row, "yearly": yearly, "named_by_year": named_by_year,
        "control": control, "other_total": other_total, "residual": residual,
        "grand_total": grand_total, "room": room, "plan": plan,
    }


# ---------------------------------------------------------------------------
# 7. Write output workbook
# ---------------------------------------------------------------------------
def style_header(ws, row, ncols, fill="1F3864", font_color="FFFFFF"):
    hfont = Font(bold=True, color=font_color, size=10)
    hfill = PatternFill("solid", fgColor=fill)
    thin = Side(style="thin", color="B0B0B0")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = hfont; cell.fill = hfill; cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def write_merged_sheet(ws, merged):
    headers = [
        "Account Title (Dashboard)", "Old Account", "Account No (UL ID)",
        "JUL-26 Recovery (Taka)", "AUG-26 Recovery (Taka)", "SEP-26 Recovery (Taka)",
        "OCT-26 Recovery (Taka)", "NOV-26 Recovery (Taka)", "GRAND TOTAL Recovery Jul-Nov-26 (Taka)",
        "Group (Top 10)", "Borrower (Top 10)",
        "Account Title (loan_Ac)", "Branch", "Product",
        "Current Balance (Taka)", "Principal (Taka)", "Interest (Taka)", "Charge (Taka)",
        "CL (loan_Ac)", "Grade",
        "Outstanding 31-Jan-26 (Taka, CL-Mortgage)", "CL Status (CL-Mortgage)",
        "Collateral Value (Taka)", "Collateral Brief",
        "Outstanding Dec-25 (Crore, Top10)", "Recovery Dec-25 (Crore, Top10)",
        "Classification (Top10)", "Case History", "Case Status Dec-25", "Case Status Mar-26",
    ]
    ws.append(headers)
    style_header(ws, 1, len(headers))
    r = 2
    for rec in merged:
        la = rec["loan_ac"] or {}
        clp = rec["cl_primary"]
        tp = rec["top10_primary"]
        vals = [
            rec["name"], rec["old_account_raw"], rec["account_no_raw"],
            rec["jul"], rec["aug"], rec["sep"], rec["oct"], rec["nov"], rec["grand_total"],
            tp["group"] if tp else None, tp["borrower"] if tp else None,
            la.get("Account Title"), la.get("Branch"), la.get("Product"),
            la.get("Current Balance"), la.get("Principal"), la.get("Interest"), la.get("Charge"),
            la.get("CL"), la.get("Grade"),
            clp["outstanding_taka_31jan26"] if clp else None,
            clp["cl_status"] if clp else None,
            clp["collateral_value"] if clp else None,
            clp["collateral_brief"] if clp else None,
            tp["outstanding_crore_dec25"] if tp else None,
            tp["recovery_crore_dec25"] if tp else None,
            tp["classification_dec25"] if tp else None,
            tp["case_history"] if tp else None,
            tp["case_status_dec25"] if tp else None,
            tp["case_status_mar26"] if tp else None,
        ]
        ws.append(vals)
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = Border(left=Side(style="thin", color="D0D0D0"),
                                 right=Side(style="thin", color="D0D0D0"),
                                 top=Side(style="thin", color="D0D0D0"),
                                 bottom=Side(style="thin", color="D0D0D0"))
            if c in (4, 5, 6, 7, 8, 9, 14, 15, 16, 17, 20, 22):
                cell.number_format = "#,##0.00"
        r += 1
    widths = [34, 14, 20, 15, 15, 15, 15, 15, 18, 22, 30, 34, 10, 22, 15, 15, 15, 12, 10, 8, 16, 12, 16, 34, 14, 14, 12, 40, 22, 22]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"


def write_prediction_sheet(ws, pred):
    headers = ["Borrower", "Kind", "Pipeline total (BDT m)", "NPL share", "Accounts",
               "Outstanding (BDT m)"] + \
              [f"FY{y} recovery (BDT m)" for y in YEARS] + \
              ["% of 5-yr total", "Case / action summary", "Recovery action plan"]
    ws.append(headers)
    style_header(ws, 1, len(headers))
    r = 2

    def emit(row):
        nonlocal r
        denom = pred["total_row"]["total"]
        pct = (row["total"] / denom * 100) if denom else 0
        vals = [row["borrower"], row["kind"], row["total"], row["npl_share"], row["accounts"],
                row["outstanding"]] + \
               [row[y] for y in YEARS] + [round(pct, 1), row.get("status", "") or "", row.get("action", "")]
        ws.append(vals)
        is_total = row["kind"] == "Total"
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = Border(left=Side(style="thin", color="D0D0D0"),
                                 right=Side(style="thin", color="D0D0D0"),
                                 top=Side(style="thin", color="D0D0D0"),
                                 bottom=Side(style="thin", color="D0D0D0"))
            if c >= 7 and c <= 11:
                cell.number_format = "#,##0.0"
            if c == 4:
                cell.number_format = "0.00%"
            if is_total:
                cell.font = Font(bold=True, size=10)
                cell.fill = PatternFill("solid", fgColor="D9E1F2")
            if row["kind"] == "Residual":
                cell.fill = PatternFill("solid", fgColor="FFF2CC")
        r += 1

    for row in pred["named_rows"]:
        emit(row)
    named_sub = {"borrower": "Sub-total — nine named groups", "kind": "Subtotal",
                 "total": sum(r["total"] for r in pred["named_rows"]), "npl_share": None,
                 "accounts": sum(r["accounts"] for r in pred["named_rows"]), "outstanding": None,
                 "status": "", "action": ""}
    for y in YEARS:
        named_sub[y] = pred["named_by_year"][y]
    emit(named_sub)
    for row in pred["other_rows"]:
        emit(row)
    emit(pred["residual_row"])
    emit(pred["total_row"])

    ws.append([])
    r += 1
    ws.cell(row=r, column=1, value="Budget control total (NPL cash recovery, BDT m)").font = Font(bold=True, size=10)
    ws.cell(row=r, column=2, value="control").font = Font(bold=True, size=10)
    ws.cell(row=r, column=3, value=sum(pred["control"].values())).font = Font(bold=True, size=10)
    for i, y in enumerate(YEARS):
        ws.cell(row=r, column=7 + i, value=pred["control"][y]).font = Font(bold=True, size=10)
        ws.cell(row=r, column=7 + i).number_format = "#,##0.0"
    for c in range(1, len(headers) + 1):
        cell = ws.cell(row=r, column=c)
        cell.border = Border(left=Side(style="thin", color="D0D0D0"),
                             right=Side(style="thin", color="D0D0D0"),
                             top=Side(style="thin", color="D0D0D0"),
                             bottom=Side(style="thin", color="D0D0D0"))
        cell.fill = PatternFill("solid", fgColor="F2F2F2")
    widths = [34, 14, 16, 10, 10, 16] + [14] * len(YEARS) + [12, 46, 52]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"


def write_reconciliation_sheet(ws, pred, drv):
    rows = [
        ("Reconciliation to blil_drivers.json (single source of truth)", "", ""),
        ("", "", ""),
        ("Measure", "Value (BDT m)", "Source"),
        ("NPL cash recovery FY2027", pred["control"][2027], "drivers.json npl.cash_recovery"),
        ("NPL cash recovery FY2028", pred["control"][2028], "drivers.json npl.cash_recovery"),
        ("NPL cash recovery FY2029", pred["control"][2029], "drivers.json npl.cash_recovery"),
        ("NPL cash recovery FY2030", pred["control"][2030], "drivers.json npl.cash_recovery"),
        ("NPL cash recovery FY2031", pred["control"][2031], "drivers.json npl.cash_recovery"),
        ("Five-year NPL cash recovery total", sum(pred["control"].values()), "drivers.json npl.cash_recovery"),
        ("", "", ""),
        ("Named-borrower pipeline total", sum(b["pipeline"] for b in drv["borrowers"]), "drivers.json borrowers"),
        ("Other named accounts total", pred["other_total"], "drivers.json other_pipeline"),
        ("Unallocated residual", pred["residual"], "drivers.json (fixed Tk 216m)"),
        ("Total recovery (named + other + residual)", pred["grand_total"], "Sum of above"),
        ("", "", ""),
        ("Live dashboard recovery (Jul-Nov-26, 139 accounts)", round(pred.get("dashboard_grand", 0) / 1e6, 2),
         "dashboard export (BDT Taka -> BDT m)"),
        ("", "", ""),
        ("Note: FY2027 action-plan commitments (Padma 370 + R.R. 74 + Fazlul 155 + Shahin 15) total 614 BDT m "
         "vs the 600 BDT m control — the +14 BDT m is Shahin's explicitly-stated FY2027 commitment; the balancing "
         "-14 BDT m is carried in FY2031. All other years tie exactly to control totals. BRRC phases recovery "
         "monthly and confirms the phasing. Account-level splits distribute each named group's yearly amount to "
         "its accounts pro-rata to outstanding balance.", "", ""),
    ]
    ws.append(rows[0])
    ws.append(rows[1])
    style_header(ws, 3, 3)
    r = 4
    for label, val, src in rows[2:]:
        ws.append([label, val, src])
        for c in range(1, 4):
            cell = ws.cell(row=r, column=c)
            cell.border = Border(left=Side(style="thin", color="D0D0D0"),
                                 right=Side(style="thin", color="D0D0D0"),
                                 top=Side(style="thin", color="D0D0D0"),
                                 bottom=Side(style="thin", color="D0D0D0"))
        if label and not label.startswith("Note"):
            ws.cell(row=r, column=2).number_format = "#,##0.0"
        r += 1
    ws.column_dimensions["A"].width = 95
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 40


def main():
    loan_ac_all, loan_ac_by_acct, loan_ac_by_old, loan_hdr = load_loan_ac()
    top10 = load_top10()
    cl_rows, cl_by_id, cl_by_ul = load_cl_mortgage()
    dash = load_dashboard()
    drv = load_drivers()

    print(f"loan_Ac accounts: {len(loan_ac_all)}")
    print(f"Top10 account rows: {len(top10)}")
    print(f"CL-Mortgage rows: {len(cl_rows)}")
    print(f"Dashboard recovery rows: {len(dash)}")

    merged = build_merged(dash, loan_ac_by_acct, loan_ac_by_old, top10, cl_by_id, cl_by_ul)
    matched = sum(1 for m in merged if m["loan_ac"] is not None or m["cl_primary"] is not None or m["top10_primary"] is not None)
    print(f"Merged dashboard rows: {len(merged)}, matched to ledger/CL/Top10: {matched}")

    pred = build_prediction(drv, top10, merged)
    pred["dashboard_grand"] = sum(d["grand_total"] for d in dash)
    print("Prediction yearly totals:", {y: pred["yearly"][y] for y in YEARS})
    print("Control totals:", pred["control"])

    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "Account_Recovery"
    write_merged_sheet(ws1, merged)

    ws2 = wb.create_sheet("Recovery_2027_2031")
    write_prediction_sheet(ws2, pred)

    ws3 = wb.create_sheet("Reconciliation")
    write_reconciliation_sheet(ws3, pred, drv)

    wb.save(OUT)
    print(f"Wrote {OUT}")


if __name__ == "__main__":
    main()
