# -*- coding: utf-8 -*-
"""
Build an account-wise recovery dataset and a revised FY2027-FY2031 recovery
prediction from local BLIL sources, now including interest-suspense income
reversal logic from Portfolio 30.10.2026.xls.

Interest-suspense income rule (per account, amounts in BDT Taka):
  threshold = outstanding - suspense          # clean principal portion
  Case A: recovery < threshold
      Recovery is applied to principal only. No interest income is recognised
      in the current year (current-year P&L income = 0). Suspense is NOT
      cleared (remains = suspense). Any interest income previously booked on
      the account is reversed against retained earnings -> retained earnings
      is reduced by the recovery amount applied to principal.
  Case B: recovery >= threshold
      Excess = recovery + suspense - outstanding
             = recovery - threshold           # interest recovered over principal
      The excess is recognised as current-year income; suspense is cleared to
      nil. Retained earnings is NOT reduced (income flows to profit).

Sources (all local, read-only):
  loan_Ac.xls                 -> live ledger: Account, Old Account, Account Title,
                                 Current Balance, Principal, Interest, Charge, CL, Grade
  Top 10 Defaulter Updates.xlsx -> recovery status (outstanding/recovery in Crore,
                                 classification, case history & status Dec-25 / Mar-26)
  cl_rpt_30.09.26.xlsx (CL-Mortgage) -> outstanding as of 31.01.2026 (Taka), CL status,
                                 collateral value, per Loan Identification No.
  Portfolio 30.10.2026.xls (Sheet1) -> Suspense per account (Taka), matched by Account
  blil_drivers.json           -> single source of truth for budget control totals
                                 and named-borrower pipeline

Outputs (new files; the approved BLIL_Budget_2027-2031.xlsx is NOT touched):
  Account_Wise_Recovery_Updated.xlsx
    Sheet 1 'Account_Recovery'   : joined account-level recovery ledger (+ suspense cols)
    Sheet 2 'Recovery_2027_2031' : revised account-by-year recovery prediction
    Sheet 3 'Reconciliation'     : ties to drivers.json control totals
    Sheet 4 'Suspense_Income'    : interest-suspense income reversal per account

Join key: Old Account (loan_Ac) = Loan Identification No. (Top10 C3 = CL-Mortgage C3)
          Account (full UL id)  = CL-Mortgage C4 = Portfolio Account
Units: Top10 amounts are in BDT Crore; loan_Ac / CL-Mortgage / Portfolio amounts are in BDT Taka.
       1 Crore = 10,000,000 Taka (used only for the NEW suspense income calc;
        the legacy CRORE_TO_TAKA_M=100 convention is retained solely for the
        Top10<->CL-Mortgage matching already in place).
"""

import json
import sqlite3
import xlrd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

import blil_db

from blil_pipeline.npl_cashflow import NAMED_PLAN, compute_npl_from_cashflow, write_computed_into_drivers

ROOT = "D:/blil"
LOAN_AC = f"{ROOT}/loan_Ac.xls"  # kept as fallback only; primary source is blil.db
TOP10 = f"{ROOT}/Input_Files/Top 10 Defaulter Updates.xlsx"
CLRPT = f"{ROOT}/Input_Files/cl_rpt_30.09.26.xlsx"
PORTFOLIO = f"{ROOT}/Input_Files/Portfolio 30.10.2026.xls"
DRIVERS = f"{ROOT}/blil_drivers.json"
OUT = f"{ROOT}/Account_Wise_Recovery_Updated.xlsx"

YEARS = [2027, 2028, 2029, 2030, 2031]
CRORE_TO_TAKA_M = 100.0  # legacy convention, kept for Top10<->CL matching only
CRORE_TO_TAKA = 10_000_000.0  # correct: 1 Crore = 10^7 Taka (used for suspense calc)


def norm_key(v):
    """Normalise an account identifier to digits-only for matching."""
    if v is None:
        return None
    s = str(v).strip()
    digs = "".join(ch for ch in s if ch.isdigit())
    return digs or None


def load_loan_ac_from_sql(db_path: str = blil_db.DEFAULT_DB):
    """
    Load the live ledger from blil.db (accounts table) instead of the missing
    loan_Ac.xls.

    The accounts table (ingested from Portfolio 30.10.2026.xls) carries
    account_number (= Old Account, the join key), account_title, branch and
    current_balance. Fields that loan_Ac.xls used to carry but the SQL schema
    does not (Product, Principal, Interest, Charge, CL, Grade) are returned as
    None; the suspense matcher already falls back from UL Account to Old
    Account, so losing the UL ID only changes the match basis, not the result.

    Returns (loan_ac, header) where loan_ac is keyed by norm_key(account_number)
    and each row keeps the same field names the rest of the pipeline expects
    ("Account Title", "Branch", "Product", "Current Balance", "Principal",
    "Interest", "Charge", "CL", "Grade", "Account", "Old Account").
    """
    con = sqlite3.connect(db_path)
    con.row_factory = sqlite3.Row
    try:
        rows = con.execute(
            "SELECT account_number, account_title, branch, current_balance "
            "FROM accounts ORDER BY position"
        ).fetchall()
    finally:
        con.close()

    out: dict = {}
    for row in rows:
        key = norm_key(row["account_number"])
        if not key:
            continue
        out[key] = {
            "Old Account": row["account_number"],
            "Account": row["account_number"],
            "Account Title": row["account_title"],
            "Branch": row["branch"],
            "Product": None,
            "Current Balance": row["current_balance"],
            "Principal": None,
            "Interest": None,
            "Charge": None,
            "CL": None,
            "Grade": None,
        }
    header = list(out[next(iter(out))].keys()) if out else []
    return out, header


def load_loan_ac():
    """
    Load the live ledger. blil.db (accounts table) is the authoritative
    source; loan_Ac.xls is kept only as a fallback if the database is absent.
    """
    import os

    if os.path.exists(blil_db.DEFAULT_DB):
        return load_loan_ac_from_sql(blil_db.DEFAULT_DB)
    if os.path.exists(LOAN_AC):
        import xlrd  # deferred: only needed for the xls fallback

        wb = xlrd.open_workbook(LOAN_AC)
        s = wb.sheet_by_name("Sheet1")
        hdr = [s.cell_value(0, c) for c in range(s.ncols)]
        out = {}
        for r in range(1, s.nrows):
            row = {hdr[c]: s.cell_value(r, c) for c in range(s.ncols) if hdr[c]}
            old = row.get("Old Account")
            key = norm_key(old)
            if key:
                out[key] = row
        return out, hdr
    raise FileNotFoundError(
        "Neither blil.db (accounts table) nor loan_Ac.xls is available; "
        "cannot build the account-wise recovery ledger."
    )


def load_top10():
    wb = openpyxl.load_workbook(TOP10, data_only=True, read_only=True)
    ws = wb["Sheet3"]
    rows = []
    group = None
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
        outstanding_cr = vals[7] if len(vals) > 7 and isinstance(vals[7], (int, float)) else None
        recovery_cr = vals[8] if len(vals) > 8 and isinstance(vals[8], (int, float)) else None
        classification = vals[9] if len(vals) > 9 and vals[9] else None
        case_hist = vals[10] if len(vals) > 10 and vals[10] else None
        case_dec25 = vals[11] if len(vals) > 11 and vals[11] else None
        case_mar26 = vals[12] if len(vals) > 12 and vals[12] else None
        rows.append({
            "group": group,
            "borrower": borrower,
            "old_account_raw": old,
            "old_account_key": norm_key(old),
            "outstanding_crore_dec25": outstanding_cr,
            "recovery_crore_dec25": recovery_cr,
            "classification_dec25": classification,
            "case_history": case_hist,
            "case_status_dec25": case_dec25,
            "case_status_mar26": case_mar26,
        })
    return rows


def load_cl_mortgage():
    wb = openpyxl.load_workbook(CLRPT, data_only=True, read_only=True)
    ws = wb["CL-Mortgage"]
    rows = []
    for row in ws.iter_rows(values_only=True):
        vals = list(row)
        loan_id = vals[2] if len(vals) > 2 and vals[2] is not None else None
        if loan_id is None:
            continue
        try:
            float(loan_id)
        except (TypeError, ValueError):
            continue
        rows.append({
            "loan_identification_raw": loan_id,
            "loan_identification_key": norm_key(loan_id),
            "borrower_cl": vals[1] if len(vals) > 1 and vals[1] else None,
            "ul_id": vals[3] if len(vals) > 3 and vals[3] else None,
            "date_of_execution": vals[4] if len(vals) > 4 else None,
            "outstanding_taka_31jan26": vals[5] if len(vals) > 5 and isinstance(vals[5], (int, float)) else None,
            "cl_status": vals[6] if len(vals) > 6 and vals[6] else None,
            "collateral_value": vals[7] if len(vals) > 7 and vals[7] else None,
            "collateral_brief": vals[8] if len(vals) > 8 and vals[8] else None,
            "cl_sheet": vals[9] if len(vals) > 9 and vals[9] else None,
        })
    return rows


def load_portfolio_suspense():
    """
    Load Suspense (Taka) from Portfolio 30.10.2026.xls Sheet1.
    Returns two dicts keyed by norm(Account) and norm(Old Account) -> abs(Suspense) Taka.
    Suspense is stored as negative in the source; magnitudes are returned.
    """
    import xlrd  # deferred: only needed for the Portfolio xls read
    wb = xlrd.open_workbook(PORTFOLIO)
    s = wb.sheet_by_name("Sheet1")
    hdr = [s.cell_value(0, c) for c in range(s.ncols)]
    by_acct = {}
    by_old = {}
    for r in range(1, s.nrows):
        row = {hdr[c]: s.cell_value(r, c) for c in range(s.ncols) if hdr[c]}
        susp = row.get("Suspense")
        try:
            susp_val = float(susp) if susp is not None else 0.0
        except (TypeError, ValueError):
            susp_val = 0.0
        susp_abs = abs(susp_val)
        acct = row.get("Account")
        old = row.get("Old Account")
        ak = norm_key(acct)
        ok = norm_key(old)
        if ak:
            by_acct[ak] = susp_abs
        if ok:
            by_old.setdefault(ok, susp_abs)
    return by_acct, by_old, hdr


def load_drivers():
    with open(DRIVERS, "r", encoding="utf-8") as f:
        return json.load(f)


def apply_suspense_income_logic(outstanding_taka, suspense_taka, recovery_taka):
    """
    Interest-suspense income reversal calculation (BDT Taka).

    Parameters
    ----------
    outstanding_taka : float
        Total amount owed on the account (Current Balance magnitude).
    suspense_taka : float
        Interest-suspense balance magnitude.
    recovery_taka : float
        Cash recovery received for the account.

    Returns dict with:
      threshold      = outstanding - suspense  (clean principal portion)
      treatment      = 'REVERSE_INCOME' (case A) or 'RECOGNIZE_INCOME' (case B)
      current_year_income_taka : 0 (case A) or excess recognised as income (case B)
      suspense_after_taka      : suspense (case A, unchanged) or 0 (case B, cleared)
      income_reversed_taka     : recovery applied to principal (case A) else 0
      retained_earnings_reduction_taka : case A -> recovery (principal applied, booked
                                         interest income reversed against RE); case B -> 0
    """
    outstanding_taka = outstanding_taka or 0.0
    suspense_taka = suspense_taka or 0.0
    recovery_taka = recovery_taka or 0.0

    threshold = outstanding_taka - suspense_taka  # clean principal portion
    if threshold < 0:
        threshold = 0.0

    result = {
        "outstanding_taka": outstanding_taka,
        "suspense_taka": suspense_taka,
        "threshold_taka": threshold,
        "recovery_taka": recovery_taka,
    }

    if recovery_taka < threshold:
        # Case A: recovery does not cover the clean principal.
        # All recovery -> principal; no current-year interest income.
        # Suspense stays. Booked interest income reverses against retained earnings.
        result.update({
            "treatment": "REVERSE_INCOME",
            "current_year_income_taka": 0.0,
            "suspense_after_taka": suspense_taka,
            "income_reversed_taka": recovery_taka,
            "retained_earnings_reduction_taka": recovery_taka,
        })
    else:
        # Case B: recovery exceeds clean principal -> excess is interest income.
        excess = recovery_taka + suspense_taka - outstanding_taka  # = recovery - threshold
        if excess < 0:
            excess = 0.0
        result.update({
            "treatment": "RECOGNIZE_INCOME",
            "current_year_income_taka": excess,
            "suspense_after_taka": 0.0,
            "income_reversed_taka": 0.0,
            "retained_earnings_reduction_taka": 0.0,
        })
    return result


def build_joined(loan_ac, top10, cl, susp_by_acct, susp_by_old):
    """Join Top10 -> CL-Mortgage -> loan_Ac on Old Account / Loan Identification No.
    Attach suspense from Portfolio and run the suspense income logic per account."""
    cl_by_key = {}
    for c in cl:
        cl_by_key.setdefault(c["loan_identification_key"], []).append(c)
    ac_by_key = {k: v for k, v in loan_ac.items()}

    joined = []
    for t in top10:
        key = t["old_account_key"]
        rec = dict(t)
        rec["loan_ac"] = None
        rec["cl_matches"] = []
        rec["suspense_taka"] = None
        rec["outstanding_taka"] = None
        rec["suspense_match_basis"] = None
        if key in ac_by_key:
            rec["loan_ac"] = ac_by_key[key]
        if key in cl_by_key:
            rec["cl_matches"] = cl_by_key[key]
            best = None
            for c in cl_by_key[key]:
                ot = t["outstanding_crore_dec25"]
                if ot is not None and c["outstanding_taka_31jan26"] is not None:
                    if abs(c["outstanding_taka_31jan26"] / CRORE_TO_TAKA_M - ot) < 0.01:
                        best = c
                        break
            if best is None:
                best = cl_by_key[key][0]
            rec["cl_primary"] = best
        else:
            rec["cl_primary"] = None

        # --- suspense from Portfolio (match full UL Account first, then Old Account) ---
        la = rec["loan_ac"]
        ul_id = la.get("Account") if la else None
        ul_key = norm_key(ul_id)
        susp = None
        basis = None
        if ul_key and ul_key in susp_by_acct:
            susp = susp_by_acct[ul_key]
            basis = "Account (UL ID)"
        elif key and key in susp_by_old:
            susp = susp_by_old[key]
            basis = "Old Account"
        rec["suspense_taka"] = susp
        rec["suspense_match_basis"] = basis

        # --- outstanding: live ledger Current Balance (fallback CL-Mortgage) ---
        outstanding = None
        if la and la.get("Current Balance") is not None:
            try:
                outstanding = abs(float(la.get("Current Balance")))
            except (TypeError, ValueError):
                outstanding = None
        if outstanding is None and rec["cl_primary"] and rec["cl_primary"].get("outstanding_taka_31jan26") is not None:
            try:
                outstanding = abs(float(rec["cl_primary"]["outstanding_taka_31jan26"]))
            except (TypeError, ValueError):
                outstanding = None
        rec["outstanding_taka"] = outstanding

        # --- recovery: Top10 Dec-25 recovery (Crore -> Taka, correct conversion) ---
        recovery_taka = None
        if t["recovery_crore_dec25"] is not None:
            try:
                recovery_taka = float(t["recovery_crore_dec25"]) * CRORE_TO_TAKA
            except (TypeError, ValueError):
                recovery_taka = None
        rec["recovery_taka"] = recovery_taka

        # --- suspense income logic ---
        if outstanding is not None and recovery_taka is not None:
            rec["suspense_logic"] = apply_suspense_income_logic(
                outstanding, susp if susp is not None else 0.0, recovery_taka)
        else:
            rec["suspense_logic"] = None

        joined.append(rec)
    return joined


# ---------------------------------------------------------------------------
# Revised FY2027-FY2031 account-by-year recovery prediction
# ---------------------------------------------------------------------------
def build_prediction(drv):
    borrowers = {b["name"]: b for b in drv["borrowers"]}
    other_pipeline = {o["name"]: o["amount"] for o in drv["other_pipeline"]}
    cash_recovery = drv["npl"]["cash_recovery"]
    control = {y: cash_recovery[i] for i, y in enumerate(YEARS)}
    other_total = sum(other_pipeline.values())          # 405
    residual = 216.0                                      # unallocated pipeline residual
    flex_pool = other_total + residual                    # 621

    # Committed recovery per named borrower per year (borrower action plans -
    # account-level cash commitments, shared with blil_pipeline.npl_cashflow).
    plan = NAMED_PLAN
    named_order = list(plan.keys())
    named_rows = []
    for name in named_order:
        b = borrowers[name]
        row = {"borrower": name, "kind": "Named",
               "total": float(b["pipeline"]),
               "status": b["status"],
               "action": b["action"],
               "outstanding": b["outstanding"]}
        for y in YEARS:
            row[y] = float(plan[name][y])
        named_rows.append(row)

    named_by_year = {y: sum(r[y] for r in named_rows) for y in YEARS}
    room = {y: control[y] - named_by_year[y] for y in YEARS}  # 2027 is -14

    flex_by_year = {y: 0.0 for y in YEARS}
    remaining = flex_pool
    for y in YEARS:  # FY2027 room is now non-negative (control is bottom-up),
        # so the unallocated pool is distributed from FY2027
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
        row = {"borrower": name, "kind": "Other named",
               "total": float(amt),
               "status": "", "action": "", "outstanding": None}
        for y in YEARS:
            row[y] = round(amt * (other_by_year[y] / other_total) if other_total else 0, 2)
        other_rows.append(row)

    residual_row = {"borrower": "Unallocated residual (BRRC to allocate)", "kind": "Residual",
                    "total": residual, "status": "", "action": "", "outstanding": None}
    for y in YEARS:
        residual_row[y] = round(residual_by_year[y], 2)

    yearly = {y: named_by_year[y] + other_by_year[y] + residual_by_year[y] for y in YEARS}
    grand_total = sum(r["total"] for r in named_rows) + other_total + residual
    total_row = {"borrower": "TOTAL", "kind": "Total", "total": grand_total,
                 "status": "", "action": "", "outstanding": None}
    for y in YEARS:
        total_row[y] = round(yearly[y], 2)

    return {
        "named_rows": named_rows,
        "other_rows": other_rows,
        "residual_row": residual_row,
        "total_row": total_row,
        "yearly": yearly,
        "named_by_year": named_by_year,
        "control": control,
        "room": room,
        "other_total": other_total,
        "residual": residual,
        "grand_total": grand_total,
    }


# ---------------------------------------------------------------------------
# Write output workbook
# ---------------------------------------------------------------------------
def style_header(ws, row, ncols, fill="1F3864", font_color="FFFFFF"):
    hfont = Font(bold=True, color=font_color, size=10)
    hfill = PatternFill("solid", fgColor=fill)
    thin = Side(style="thin", color="B0B0B0")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = hfont
        cell.fill = hfill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _fmt_taka(v):
    return None if v is None else float(v)


def write_joined_sheet(ws, joined):
    headers = [
        "Group", "Borrower (Top 10)", "Old Account", "Account (Full UL ID)",
        "Account Title (loan_Ac)", "Branch", "Product",
        "Current Balance (Taka)", "Principal (Taka)", "Interest (Taka)", "Charge (Taka)",
        "CL (loan_Ac)", "Grade",
        "Suspense (Taka, Portfolio)", "Outstanding (Taka)", "Threshold = Outst - Susp (Taka)",
        "Recovery applied (Taka, Top10 Dec-25)", "Suspense treatment",
        "Current-year P&L income (Taka)", "Suspense after treatment (Taka)",
        "Retained earnings reduction (Taka)",
        "Outstanding 31-Jan-2026 (Taka, CL-Mortgage)", "CL Status (CL-Mortgage)",
        "Collateral Value (Taka)", "Collateral Brief",
        "Outstanding Dec-25 (Crore, Top10)", "Recovery Dec-25 (Crore, Top10)",
        "Classification (Top10)", "Case History", "Case Status Dec-25", "Case Status Mar-26",
    ]
    ws.append(headers)
    style_header(ws, 1, len(headers))
    r = 2
    for rec in joined:
        la = rec["loan_ac"] or {}
        clp = rec["cl_primary"]
        sl = rec["suspense_logic"] or {}
        vals = [
            rec["group"],
            rec["borrower"],
            rec["old_account_raw"],
            clp["ul_id"] if clp else None,
            la.get("Account Title"),
            la.get("Branch"),
            la.get("Product"),
            la.get("Current Balance"),
            la.get("Principal"),
            la.get("Interest"),
            la.get("Charge"),
            la.get("CL"),
            la.get("Grade"),
            rec["suspense_taka"],
            rec["outstanding_taka"],
            sl.get("threshold_taka"),
            rec["recovery_taka"],
            sl.get("treatment"),
            sl.get("current_year_income_taka"),
            sl.get("suspense_after_taka"),
            sl.get("retained_earnings_reduction_taka"),
            clp["outstanding_taka_31jan26"] if clp else None,
            clp["cl_status"] if clp else None,
            clp["collateral_value"] if clp else None,
            clp["collateral_brief"] if clp else None,
            rec["outstanding_crore_dec25"],
            rec["recovery_crore_dec25"],
            rec["classification_dec25"],
            rec["case_history"],
            rec["case_status_dec25"],
            rec["case_status_mar26"],
        ]
        ws.append(vals)
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = Border(left=Side(style="thin", color="D0D0D0"),
                                 right=Side(style="thin", color="D0D0D0"),
                                 top=Side(style="thin", color="D0D0D0"),
                                 bottom=Side(style="thin", color="D0D0D0"))
            # numeric columns (1-based): 8,9,10,11 (loan_Ac amounts), 13-21 (suspense/income),
            # 22 (CL outstanding), 24-25 (crore)
            if c in (8, 9, 10, 11, 13, 14, 15, 16, 19, 20, 21, 22, 24, 25):
                cell.number_format = "#,##0.00"
        r += 1
    widths = [22, 34, 12, 20, 34, 10, 22, 15, 15, 15, 12, 10, 8, 15, 15, 16,
              17, 20, 16, 16, 17, 16, 12, 16, 34, 14, 14, 12, 40, 22, 22]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"


def write_prediction_sheet(ws, pred):
    headers = (["Borrower", "Kind", "Pipeline total (BDT m)"]
               + [f"FY{y} recovery (BDT m)" for y in YEARS]
               + ["% of 5-yr total", "Case / action summary", "Recovery action plan"])
    ws.append(headers)
    style_header(ws, 1, len(headers))
    r = 2

    def emit(row):
        nonlocal r
        denom = pred["total_row"]["total"]
        pct = (row["total"] / denom * 100) if denom else 0
        summary = row.get("status", "") or ""
        vals = ([row["borrower"], row["kind"], row["total"]]
                + [row[y] for y in YEARS]
                + [round(pct, 1), summary, row.get("action", "")])
        ws.append(vals)
        is_total = row["kind"] == "Total"
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = Border(left=Side(style="thin", color="D0D0D0"),
                                 right=Side(style="thin", color="D0D0D0"),
                                 top=Side(style="thin", color="D0D0D0"),
                                 bottom=Side(style="thin", color="D0D0D0"))
            if c >= 4 and c <= 8:
                cell.number_format = "#,##0.0"
            if is_total:
                cell.font = Font(bold=True, size=10)
                cell.fill = PatternFill("solid", fgColor="D9E1F2")
            if row["kind"] == "Residual":
                cell.fill = PatternFill("solid", fgColor="FFF2CC")
        r += 1

    for row in pred["named_rows"]:
        emit(row)
    named_sub = {"borrower": "Sub-total — nine named groups", "kind": "Subtotal",
                 "total": sum(r["total"] for r in pred["named_rows"])}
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
        ws.cell(row=r, column=4 + i, value=pred["control"][y]).font = Font(bold=True, size=10)
        ws.cell(row=r, column=4 + i).number_format = "#,##0.0"
    for c in range(1, len(headers) + 1):
        cell = ws.cell(row=r, column=c)
        cell.border = Border(left=Side(style="thin", color="D0D0D0"),
                             right=Side(style="thin", color="D0D0D0"),
                             top=Side(style="thin", color="D0D0D0"),
                             bottom=Side(style="thin", color="D0D0D0"))
        cell.fill = PatternFill("solid", fgColor="F2F2F2")
    widths = [34, 14, 16] + [14] * len(YEARS) + [12, 46, 52]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"


def write_suspense_sheet(ws, joined):
    """Per-account interest-suspense income reversal summary (BDT Taka unless noted)."""
    headers = [
        "Borrower (Top 10)", "Old Account", "Account (Full UL ID)",
        "Suspense match basis", "Suspense (Taka)", "Outstanding (Taka)",
        "Threshold = Outst - Susp (Taka)", "Recovery applied (Taka)",
        "Suspense treatment", "Current-year P&L income (Taka)",
        "Suspense after treatment (Taka)", "Retained earnings reduction (Taka)",
    ]
    ws.append(headers)
    style_header(ws, 1, len(headers))
    r = 2
    tot_suspense = 0.0
    tot_outstanding = 0.0
    tot_recovery = 0.0
    tot_income = 0.0
    tot_re_reduction = 0.0
    n_reverse = 0
    n_recognize = 0
    for rec in joined:
        sl = rec["suspense_logic"]
        if sl is None:
            continue
        susp = rec["suspense_taka"] or 0.0
        outst = rec["outstanding_taka"] or 0.0
        recvy = rec["recovery_taka"] or 0.0
        tot_suspense += susp
        tot_outstanding += outst
        tot_recovery += recvy
        tot_income += sl.get("current_year_income_taka", 0.0)
        tot_re_reduction += sl.get("retained_earnings_reduction_taka", 0.0)
        if sl.get("treatment") == "REVERSE_INCOME":
            n_reverse += 1
        else:
            n_recognize += 1
        vals = [
            rec["borrower"],
            rec["old_account_raw"],
            rec["loan_ac"].get("Account") if rec["loan_ac"] else None,
            rec["suspense_match_basis"],
            susp,
            outst,
            sl.get("threshold_taka"),
            recvy,
            sl.get("treatment"),
            sl.get("current_year_income_taka"),
            sl.get("suspense_after_taka"),
            sl.get("retained_earnings_reduction_taka"),
        ]
        ws.append(vals)
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = Border(left=Side(style="thin", color="D0D0D0"),
                                 right=Side(style="thin", color="D0D0D0"),
                                 top=Side(style="thin", color="D0D0D0"),
                                 bottom=Side(style="thin", color="D0D0D0"))
            if c in (5, 6, 7, 8, 10, 11, 12):
                cell.number_format = "#,##0.00"
        r += 1
    # totals row
    ws.append([
        "TOTAL (matched accounts)", "", "", "",
        round(tot_suspense, 2), round(tot_outstanding, 2), "",
        round(tot_recovery, 2), "",
        round(tot_income, 2), "",
        round(tot_re_reduction, 2),
    ])
    for c in range(1, len(headers) + 1):
        cell = ws.cell(row=r, column=c)
        cell.font = Font(bold=True, size=10)
        cell.fill = PatternFill("solid", fgColor="D9E1F2")
        cell.border = Border(left=Side(style="thin", color="D0D0D0"),
                             right=Side(style="thin", color="D0D0D0"),
                             top=Side(style="thin", color="D0D0D0"),
                             bottom=Side(style="thin", color="D0D0D0"))
        if c in (5, 6, 7, 8, 10, 11, 12):
            cell.number_format = "#,##0.00"
    r += 2
    # notes
    notes = [
        "Notes:",
        "  - Suspense source: Portfolio 30.10.2026.xls Sheet1 (Suspense column, stored as negative Taka; magnitudes shown).",
        "  - Match: full Account (UL ID) preferred; fallback to Old Account. " + str(n_reverse + n_recognize) +
        " of " + str(len(joined)) + " Top10 accounts have suspense data.",
        "  - Outstanding: live loan_Ac Current Balance (fallback CL-Mortgage 31-Jan-2026).",
        "  - Recovery: Top10 Dec-25 recovery (Crore x 10,000,000 = Taka).",
        "  - Rule: if recovery < outstanding - suspense -> reverse income, reduce retained earnings, "
        "no current-year P&L income (suspense unchanged). If recovery >= outstanding - suspense -> "
        "(recovery + suspense - outstanding) recognised as current-year income; suspense cleared to nil.",
        "  - Case A (reverse income): " + str(n_reverse) + " accounts; Case B (recognise income): " +
        str(n_recognize) + " accounts.",
    ]
    for n in notes:
        ws.append([n])

    widths = [34, 14, 20, 18, 15, 15, 16, 17, 20, 17, 17, 18]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"


def write_reconciliation_sheet(ws, pred, drv):
    rows = [
        ("Reconciliation to blil_drivers.json (single source of truth)", "", ""),
        ("", "", ""),
        ("Measure", "Value (BDT m)", "Source"),
        ("NPL cash recovery FY2027", pred["control"][2027], "computed from account-wise cash flow (npl_cashflow.py)"),
        ("NPL cash recovery FY2028", pred["control"][2028], "computed from account-wise cash flow (npl_cashflow.py)"),
        ("NPL cash recovery FY2029", pred["control"][2029], "computed from account-wise cash flow (npl_cashflow.py)"),
        ("NPL cash recovery FY2030", pred["control"][2030], "computed from account-wise cash flow (npl_cashflow.py)"),
        ("NPL cash recovery FY2031", pred["control"][2031], "computed from account-wise cash flow (npl_cashflow.py)"),
        ("Five-year NPL cash recovery total", sum(pred["control"].values()), "computed from account-wise cash flow (npl_cashflow.py)"),
        ("", "", ""),
        ("Named-borrower pipeline total", sum(b["pipeline"] for b in drv["borrowers"]), "drivers.json borrowers"),
        ("Other named accounts total", pred["other_total"], "drivers.json other_pipeline"),
        ("Unallocated residual", pred["residual"], "drivers.json (fixed Tk 216m)"),
        ("Total recovery (named + other + residual)",
         pred["grand_total"], "Sum of above"),
        ("", "", ""),
        ("Note: NPL cash recovery and NPL waiver are computed from account-wise cash flow - "
         "committed recovery per named Top-10 borrower per year (borrower action plans) plus "
         "other-named pipeline and residual distributed pro rata to the named phasing; waiver is "
         "per Top-10 account (outstanding minus recovery, Tk crore Dec-25 x 10 = BDT m), "
         "recognised in the account's final scheduled recovery year. Yearly totals tie exactly "
         "to the computed control; BRRC phases recovery monthly and confirms the phasing.", "", ""),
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
    drv = load_drivers()

    # --- NPL recovery / waiver from account-wise cash flow (replaces the
    # hard-coded assumption arrays formerly in blil_drivers.json) ----------
    # Runs before the ledger loads so blil_drivers.json is regenerated even
    # if a ledger input file is temporarily unavailable.
    drv, comp = write_computed_into_drivers(drv)
    print("NPL cash recovery from account-wise cash flow:",
          {y: comp["cash_recovery"][i] for i, y in enumerate(YEARS)},
          "total", comp["total_cash_recovery"])
    print("NPL waiver from account-wise cash flow:",
          {y: comp["waiver"][i] for i, y in enumerate(YEARS)},
          "total", comp["total_waiver"])

    loan_ac, loan_hdr = load_loan_ac()
    top10 = load_top10()
    cl = load_cl_mortgage()
    susp_by_acct, susp_by_old, port_hdr = load_portfolio_suspense()
    print(f"Top10 account rows: {len(top10)}")
    print(f"CL-Mortgage rows: {len(cl)}")
    print(f"Portfolio suspense-by-Account: {len(susp_by_acct)}, by-Old-Account: {len(susp_by_old)}")

    joined = build_joined(loan_ac, top10, cl, susp_by_acct, susp_by_old)
    matched = sum(1 for j in joined if j["loan_ac"] is not None or j["cl_primary"] is not None)
    susp_matched = sum(1 for j in joined if j["suspense_taka"] is not None)
    logic_run = sum(1 for j in joined if j["suspense_logic"] is not None)
    print(f"Joined Top10 rows: {len(joined)}, matched to ledger/CL: {matched}")
    print(f"Accounts with suspense matched: {susp_matched}, suspense logic run: {logic_run}")

    pred = build_prediction(drv)
    print("Prediction yearly totals:", {y: pred["yearly"][y] for y in YEARS})
    print("Control totals:", pred["control"])

    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "Account_Recovery"
    write_joined_sheet(ws1, joined)

    ws2 = wb.create_sheet("Recovery_2027_2031")
    write_prediction_sheet(ws2, pred)

    ws3 = wb.create_sheet("Reconciliation")
    write_reconciliation_sheet(ws3, pred, drv)

    ws4 = wb.create_sheet("Suspense_Income")
    write_suspense_sheet(ws4, joined)

    wb.save(OUT)
    print(f"Wrote {OUT}")


if __name__ == "__main__":
    main()
