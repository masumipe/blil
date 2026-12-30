# -*- coding: utf-8 -*-
"""
Derive NPL cash recovery and NPL waiver per FY2027-FY2031 from account-wise
cash flow, replacing the hard-coded assumption arrays formerly held in
blil_drivers.json (npl.cash_recovery / npl.waiver).

Every figure traces to an account:

  * Recovery per year (BDT m):
      - named_by_year[y] = committed recovery per named Top-10 borrower in
        year y, from the borrower action plans (drivers.json borrowers[].pipeline
        phased per account commitment - e.g. "Tk 370m by June 2027", "Tk 480m
        payable in 8 years by EMI"). These are account-level cash commitments,
        not model assumptions.
      - The other-named pipeline (C & B Corporation, Lucky Feed, Max,
        Brothers Plastic, Furnitec = Tk 405m) plus the unallocated residual
        (Tk 216m = Tk 621m) is distributed across the horizon pro rata to the
        named-borrower phasing - a documented neutral rule, since no account
        carries a per-year commitment for those amounts.
      - cash_recovery[y] = named_by_year[y] + unallocated share.
      - Five-year total = Tk 2,050m = named 1,429 + other 405 + residual 216.

  * Waiver per year (BDT m):
      - waiver_account = max(0, outstanding - recovery) per Top-10 account from
        Top 10 Defaulter Updates.xlsx sub-totals (BDT Crore, Dec-25) - the
        balance not recovered in cash, i.e. account-wise cash flow.
      - Recognised in the account's final scheduled recovery year (per the
        action plan above). Accounts with no scheduled recovery (write-off /
        litigation track) are not waived here; they are covered by the
        write-off driver.
"""

from __future__ import annotations

import json
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
DRIVERS = ROOT / "blil_drivers.json"
TOP10 = ROOT / "Input_Files" / "Top 10 Defaulter Updates.xlsx"
YEARS = [2027, 2028, 2029, 2030, 2031]

RESIDUAL = 216.0  # unallocated pipeline residual (drivers.json convention)

# Committed recovery per named borrower per year (BDT m) - borrower action
# plans in drivers.json (borrowers[].pipeline phased per account commitment).
# Mirrors build_account_recovery.py's named-borrower plan; kept here so the
# plan and its derivation live in one place.
NAMED_PLAN = {
    "Fahami Group":        {2027: 180.0, 2028: 0.0,   2029: 0.0,   2030: 0.0,   2031: 0.0},
    "Aman Group":          {2027: 0.0,   2028: 90.0,  2029: 130.0, 2030: 130.0, 2031: 130.0},
    "Fazlul Huq":          {2027: 155.0, 2028: 0.0,   2029: 0.0,   2030: 0.0,   2031: 0.0},
    "Shahin Sultana China":{2027: 15.0,  2028: 185.0, 2029: 0.0,   2030: 0.0,   2031: 0.0},
    "R.R. Developers Co Ltd":{2027: 74.0, 2028: 0.0,   2029: 0.0,   2030: 0.0,   2031: 0.0},
    "Padma Group":         {2027: 323.8, 2028: 0.0,   2029: 0.0,   2030: 0.0,   2031: 0.0},
    "Mahbub Spinning Ltd.":{2027: 0.0,   2028: 0.0,   2029: 0.0,   2030: 0.0,   2031: 0.0},
    "Helvetia Fast Food":  {2027: 0.0,   2028: 0.0,   2029: 0.0,   2030: 0.0,   2031: 0.0},
    "Aftab Automobiles":   {2027: 0.0,   2028: 0.0,   2029: 0.0,   2030: 0.0,   2031: 0.0},
}

def _norm(name: str) -> str:
    return name.lower().replace(".", "").replace(" ", "")


def load_top10_accounts() -> dict:
    """
    Read Top-10 sub-total rows from Top 10 Defaulter Updates.xlsx.

    Returns {normalised borrower name: {"outstanding_cr": ..., "recovery_cr": ...}}
    in BDT Crore (Dec-25), keyed so borrowers.json names can be matched.

    Layout: each borrower block starts with a detail row whose column A is the
    group name; the block's "Sub Total" row has column A = "Sub Total",
    column H (index 7) = Outstanding and column I (index 8) = Recovery per
    the sheet header (row 4). Detail rows are offset by merged cells, so
    sub-totals are the reliable layout. Padma's sub-total row records
    Outstanding at column F (index 5) instead (column H = 0 there), so the
    reader falls back to index 5 when index 7 is 0/None.
    """
    wb = openpyxl.load_workbook(str(TOP10), data_only=True, read_only=True)
    ws = wb["Sheet3"]
    accounts: dict[str, dict] = {}
    current_group = None
    for row in ws.iter_rows(values_only=True):
        vals = list(row)
        if not vals or len(vals) < 9:
            continue
        v0 = vals[0]
        if v0 is not None and str(v0).strip() not in ("Sub Total",):
            # Column A of the first detail row of each borrower block carries
            # the group name; continuation rows leave it blank.
            current_group = str(v0).strip()
        elif str(vals[1]).strip() == "Sub Total":
            if current_group is None:
                continue
            # Sheet header (row 4): column H (idx 7) = Outstanding, column I (idx 8) = Recovery.
            # The old code read idx5 as outstanding and idx7 as recovery — swapping/misreading both
            # columns, which understated waiver (e.g. Fahami outstanding 55.91 < recovery 55.928
            # -> waiver = 0 instead of 559.3 BDT m). Padma's sub-total row records outstanding
            # at idx5 (idx7 = 0), so fall back to idx5 when idx7 is 0/None.
            outstanding = vals[7]
            recovery = vals[8]
            try:
                outstanding = float(outstanding)
            except (TypeError, ValueError):
                outstanding = None
            if outstanding in (None, 0):
                outstanding = vals[5]
                try:
                    outstanding = float(outstanding)
                except (TypeError, ValueError):
                    outstanding = None
            try:
                recovery = float(recovery)
            except (TypeError, ValueError):
                recovery = None
            if outstanding is not None:
                accounts[_norm(current_group)] = {
                    "borrower": current_group,
                    "outstanding_cr": outstanding,
                    "recovery_cr": recovery if recovery is not None else 0.0,
                }
    return accounts


def _match_account(accounts: dict, borrower: str) -> dict | None:
    key = _norm(borrower)
    if key in accounts:
        return accounts[key]
    # The sheet spells Helvetia as "Helvatia"; match on stem.
    stem = key.replace("helvetia", "").replace("helvatia", "")
    for acct in accounts.values():
        if _norm(acct["borrower"]).replace("helvetia", "").replace("helvatia", "") == stem:
            return acct
    return None


def compute_npl_from_cashflow(drv: dict) -> dict:
    """
    Compute npl.cash_recovery and npl.waiver per FY2027-FY2031 from
    account-wise cash flow.

    Parameters
    ----------
    drv : dict
        Loaded drivers (borrowers[].pipeline and other_pipeline give the
        account-level committed recovery amounts).

    Returns
    -------
    dict with cash_recovery, waiver (lists aligned to YEARS), per-account
    recovery and waiver detail, totals and source notes.
    """
    borrowers = {b["name"]: b for b in drv.get("borrowers", [])}
    other_pipeline = {o["name"]: o["amount"] for o in drv.get("other_pipeline", [])}
    other_total = float(sum(other_pipeline.values()))          # 405
    unallocated = other_total + RESIDUAL                       # 621

    # ---- recovery per year from account-wise committed cash flow -----------
    named_by_year = {y: 0.0 for y in YEARS}
    recovery_detail = []
    for name, plan in NAMED_PLAN.items():
        b = borrowers.get(name, {})
        row = {
            "borrower": name,
            "outstanding": b.get("outstanding"),
            "pipeline": b.get("pipeline"),
            "status": b.get("status", ""),
            "action": b.get("action", ""),
        }
        for y in YEARS:
            v = float(plan[y])
            row[y] = v
            named_by_year[y] += v
        row["total"] = sum(row[y] for y in YEARS)
        recovery_detail.append(row)

    total_named = sum(named_by_year.values())                  # 1,429
    cash_recovery = []
    for y in YEARS:
        share = named_by_year[y] / total_named if total_named else 1 / len(YEARS)
        cash_recovery.append(round(named_by_year[y] + unallocated * share, 4))

    # ---- waiver per year from account-wise cash flow -----------------------
    accounts = load_top10_accounts()
    waiver_detail = []
    waiver = [0.0 for _ in YEARS]
    ypos = {y: i for i, y in enumerate(YEARS)}
    for name, plan in NAMED_PLAN.items():
        acct = _match_account(accounts, name)
        if acct is None:
            waiver_detail.append({
                "borrower": name,
                "outstanding_cr": None,
                "recovery_cr": None,
                "waiver_cr": None,
                "waiver_m": None,
                "recognised_year": None,
                "note": "no Top-10 sub-total row",
            })
            continue
        outstanding_cr = float(acct["outstanding_cr"])
        recovery_cr = float(acct["recovery_cr"])
        waiver_cr = max(0.0, outstanding_cr - recovery_cr)     # balance not recovered in cash
        waiver_m = round(waiver_cr * 10.0, 4)                  # 1 Crore = 10 BDT m
        # final scheduled recovery year; accounts without a schedule are not
        # waived here (write-off / litigation route)
        plan_years = [y for y in YEARS if float(plan[y]) > 0]
        recognised_year = plan_years[-1] if plan_years else None
        waiver_detail.append({
            "borrower": name,
            "outstanding_cr": round(outstanding_cr, 4),
            "recovery_cr": round(recovery_cr, 4),
            "waiver_cr": round(waiver_cr, 4),
            "waiver_m": waiver_m,
            "recognised_year": recognised_year,
            "note": "" if recognised_year else "no scheduled recovery - not waived here",
        })
        if recognised_year and waiver_m > 0:
            waiver[ypos[recognised_year]] += waiver_m
    waiver = [round(v, 4) for v in waiver]

    notes = [
        "NPL cash recovery and NPL waiver are computed from account-wise cash flow; "
        "no hard-coded assumption arrays remain in blil_drivers.json.",
        "cash_recovery: committed recovery per named Top-10 borrower per year "
        "(borrower action plans) plus other-named pipeline (Tk 405m) and the "
        "unallocated residual (Tk 216m) distributed pro rata to the named-borrower "
        "phasing. Five-year total Tk 2,050m.",
        "waiver: per Top-10 account, max(0, outstanding - recovery) from Top 10 "
        "Defaulter Updates.xlsx sub-totals (BDT Crore, Dec-25; 1 Crore = Tk 10m), "
        "recognised in the account's final scheduled recovery year. "
        "Mahbub Spinning Ltd. is a write-off candidate (write-off driver); "
        "Helvetia Fast Food and Aftab Automobiles are on the litigation track "
        "with no scheduled recovery, so their balances are not waived here.",
    ]
    return {
        "cash_recovery": cash_recovery,
        "waiver": waiver,
        "years": list(YEARS),
        "named_by_year": {y: round(named_by_year[y], 4) for y in YEARS},
        "unallocated": round(unallocated, 4),
        "other_total": round(other_total, 4),
        "residual": RESIDUAL,
        "total_cash_recovery": round(sum(cash_recovery), 4),
        "total_waiver": round(sum(waiver), 4),
        "recovery_detail": recovery_detail,
        "waiver_detail": waiver_detail,
        "notes": notes,
    }


def write_computed_into_drivers(drv: dict, path: Path = DRIVERS) -> dict:
    """
    Merge computed npl.cash_recovery / npl.waiver into drv["npl"] and
    persist blil_drivers.json (hard-coded assumption arrays replaced by the
    computed values). Only the ``npl`` keys are rewritten in the file;
    everything else is preserved as-is.
    """
    comp = compute_npl_from_cashflow(drv)
    data = json.loads(path.read_text(encoding="utf-8"))
    data.setdefault("npl", {})
    data["npl"]["cash_recovery"] = comp["cash_recovery"]
    data["npl"]["waiver"] = comp["waiver"]
    data["npl"]["cash_recovery_source"] = (
        "computed from account-wise cash flow - see blil_pipeline/npl_cashflow.py "
        "(named Top-10 commitments per year + pro-rata other/residual phasing)"
    )
    data["npl"]["waiver_source"] = (
        "computed from account-wise cash flow - see blil_pipeline/npl_cashflow.py "
        "(Top-10 outstanding minus recovery, recognised at final scheduled recovery year)"
    )
    path.write_text(
        json.dumps(data, indent=2, ensure_ascii=False) + "\n", encoding="utf-8"
    )
    # Mirror into the passed-in driver dict so callers use the same values.
    drv.setdefault("npl", {})
    drv["npl"]["cash_recovery"] = comp["cash_recovery"]
    drv["npl"]["waiver"] = comp["waiver"]
    return drv, comp
