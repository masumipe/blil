# -*- coding: utf-8 -*-
"""
Resolve the November-2026 account-wise cash recovery dashboard
(Monthly_Recovery_Account_Wise_Nov-26_2026-12-27.xlsx) against:
  - loan_Ac.xls
  - Portfolio 30.10.2026.xls
  - cl_rpt_30.09.26.xlsx (CL-Mortgage + all classification sheets)
  - Case_Status_November_2026_Consolidated.xlsx
  - PFIMS_30.06.2026_update format.xlsx (supplementary sanction / disbursement check)

Outputs an auditable Excel workbook: Account_Wise_CashFlow_Resolved_Nov26.xlsx
"""
from __future__ import annotations

import math
import re
from collections import Counter, defaultdict
from difflib import SequenceMatcher
from pathlib import Path

import openpyxl
import xlrd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE = Path(__file__).resolve().parent
DASH = BASE / "Monthly_Recovery_Account_Wise_Nov-26_2026-12-27.xlsx"
LOAN = BASE / "loan_Ac.xls"
PORT = BASE / "Portfolio 30.10.2026.xls"
CLRPT = BASE / "cl_rpt_30.09.26.xlsx"
CASE = BASE / "Case_Status_November_2026_Consolidated.xlsx"
PFIMS = BASE / "PFIMS_30.06.2026_update format.xlsx"
OUT = BASE / "Account_Wise_CashFlow_Resolved_Nov26.xlsx"


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def clean_text(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float):
        if math.isnan(v):
            return ""
        if v.is_integer():
            return str(int(v))
    s = str(v)
    s = s.replace("\ufffd", "").replace("\u00a0", " ").replace("\n", " ").replace("\r", " ")
    s = re.sub(r"\s+", " ", s).strip()
    if s.lower() in ("nan", "none", "-", "—", "??", "n/a"):
        return ""
    return s


def old_key(v) -> str:
    """Canonical old-account key: numeric chunks stripped of leading zeroes, dash-joined."""
    s = clean_text(v).upper()
    if not s:
        return ""
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    s = s.replace("–", "-").replace("—", "-")
    parts = re.findall(r"\d+|[A-Z]+", s)
    return "-".join(str(int(p)) if p.isdigit() else p for p in parts)


def acct_key(v) -> str:
    s = clean_text(v)
    if not s:
        return ""
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    return "".join(ch for ch in s if ch.isdigit())


def to_num(v):
    if v is None:
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        if isinstance(v, float) and math.isnan(v):
            return None
        return float(v)
    s = clean_text(v).replace(",", "")
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def name_norm(s) -> str:
    s = clean_text(s).upper()
    s = s.replace("&", " AND ")
    s = re.sub(r"[^A-Z0-9 ]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def name_agreement(a: str, b: str) -> str:
    na, nb = name_norm(a), name_norm(b)
    if not na or not nb:
        return "n/a"
    if na == nb:
        return "Exact"
    ratio = SequenceMatcher(None, na, nb).ratio()
    ta, tb = set(na.split()), set(nb.split())
    overlap = len(ta & tb) / max(1, min(len(ta), len(tb)))
    if na in nb or nb in na or ratio >= 0.82 or overlap >= 0.82:
        return "Close variant"
    if ratio >= 0.55 or overlap >= 0.5:
        return "Variant"
    return "Different (review)"


def date_str(v) -> str:
    if v is None:
        return ""
    if hasattr(v, "strftime"):
        return v.strftime("%Y-%m-%d")
    return clean_text(v)


def xldate_to_str(wb, v):
    if not isinstance(v, (int, float)):
        return clean_text(v)
    try:
        return xlrd.xldate_as_datetime(v, wb.datemode).strftime("%Y-%m-%d")
    except Exception:
        return clean_text(v)


def best_name_match(rows, dash_name):
    if len(rows) == 1:
        return rows[0]
    scored = sorted(
        rows,
        key=lambda r: (
            SequenceMatcher(None, name_norm(dash_name), name_norm(r.get("name", ""))).ratio(),
            bool(r.get("old_key")),
        ),
        reverse=True,
    )
    return scored[0]


def pick_ledger(rows, dash_name):
    if len(rows) == 1:
        return rows[0]
    scored = sorted(
        rows,
        key=lambda r: SequenceMatcher(None, name_norm(dash_name), name_norm(r.get("name", ""))).ratio(),
        reverse=True,
    )
    return scored[0]


# ---------------------------------------------------------------------------
# Load sources
# ---------------------------------------------------------------------------
def load_dashboard():
    wb = openpyxl.load_workbook(DASH, data_only=True, read_only=True)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    hdr = [clean_text(x) for x in rows[0]]
    # expected: ACCOUNT NAME, OLD ACCOUNT, ACCOUNT NO, JUL-26..NOV-26, GRAND TOTAL
    month_names = ["JUL-26", "AUG-26", "SEPT-26", "OCT-26", "NOV-26"]
    data = []
    for excel_row, r in enumerate(rows[1:], start=2):
        if not r or clean_text(r[0]).upper().startswith("GRAND TOTAL"):
            continue
        rec = {
            "dash_row": excel_row,
            "name": clean_text(r[0]),
            "old_raw": clean_text(r[1]),
            "acct_raw": clean_text(r[2]),
            "old_key": old_key(r[1]),
            "acct_key": acct_key(r[2]),
        }
        notes = []
        total_calc = 0.0
        for j, m in enumerate(month_names):
            v = r[3 + j]
            if isinstance(v, (int, float)) and not (isinstance(v, float) and math.isnan(v)):
                rec[m] = float(v)
                total_calc += float(v)
            else:
                rec[m] = 0.0
                txt = clean_text(v)
                if txt:
                    notes.append(f"{m}: {txt}")
        rec["total"] = to_num(r[8])
        if rec["total"] is None:
            rec["total"] = total_calc
        rec["month_notes"] = "; ".join(notes)
        rec["month_calc"] = total_calc
        data.append(rec)
    return data, [clean_text(x) for x in rows[-1]]


def load_loan_like(path: Path, sheet_name: str):
    wb = xlrd.open_workbook(str(path))
    sh = wb.sheet_by_name(sheet_name)
    headers = [clean_text(sh.cell_value(0, c)) for c in range(sh.ncols)]
    out = []
    for r in range(1, sh.nrows):
        vals = {headers[c]: sh.cell_value(r, c) for c in range(sh.ncols) if headers[c]}
        if not clean_text(vals.get("Account")):
            continue
        rec = {
            "source_file": path.name,
            "sheet": sheet_name,
            "row": r + 1,
            "branch": clean_text(vals.get("Branch")),
            "acct_raw": clean_text(vals.get("Account")),
            "old_raw": clean_text(vals.get("Old Account")),
            "name": clean_text(vals.get("Account Title")),
            "product": clean_text(vals.get("Product")),
            "current_balance": to_num(vals.get("Current Balance")),
            "principal": to_num(vals.get("Principal")),
            "interest": to_num(vals.get("Interest")),
            "charge": to_num(vals.get("Charge")),
            "loan_limit": to_num(vals.get("Loan Limit")),
            "disbursed": to_num(vals.get("Disbursed Amt")),
            "cl": clean_text(vals.get("CL")),
            "grade": clean_text(vals.get("Grade")),
            "ac_status": clean_text(vals.get("Ac\nStatus")) or clean_text(vals.get("Ac Status")),
            "open_dt": xldate_to_str(wb, vals.get("Open DT")),
            "expiry_dt": xldate_to_str(wb, vals.get("Expiry DT")),
            "suspense": to_num(vals.get("Suspense")),
            "loan_nature": clean_text(vals.get("Loan Nature")),
        }
        rec["acct_key"] = acct_key(rec["acct_raw"])
        rec["old_key"] = old_key(rec["old_raw"])
        out.append(rec)
    return out


def load_cl_mortgage():
    wb = openpyxl.load_workbook(CLRPT, data_only=True, read_only=True)
    ws = wb["CL-Mortgage"]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    out = []
    for excel_row, r in enumerate(rows[1:], start=2):
        if len(r) < 7:
            continue
        name = clean_text(r[1])
        lid = r[2]
        ul = r[3]
        if not name or (not clean_text(lid) and not clean_text(ul)):
            continue
        if name.lower() in ("total", "note:", "note"):
            continue
        rec = {
            "row": excel_row,
            "name": name,
            "old_raw": clean_text(lid),
            "acct_raw": clean_text(ul),
            "old_key": old_key(lid),
            "acct_key": acct_key(ul),
            "exec_dt": date_str(r[4]),
            "outstanding": to_num(r[5]),
            "cl_status": clean_text(r[6]),
            "collateral_value": clean_text(r[7]) if len(r) > 7 else "",
            "cl_sheet": clean_text(r[9]) if len(r) > 9 else "",
        }
        out.append(rec)
    return out


def find_header_col(header, predicates, exclude=()):
    for j, h in enumerate(header):
        hl = h.lower().strip()
        if any(e.lower() in hl for e in exclude):
            continue
        if any(p(hl) for p in predicates):
            return j
    return None


def load_cl_other():
    wb = openpyxl.load_workbook(CLRPT, data_only=True, read_only=True)
    sheet_order = [s for s in wb.sheetnames if re.fullmatch(r"CL-[2-7][A-C]?", s)]
    out = []
    sheets_parsed = []
    for sh in sheet_order:
        ws = wb[sh]
        rows = list(ws.iter_rows(values_only=True))
        header_idx = None
        header = None
        for idx, row in enumerate(rows[:30]):
            vals = [clean_text(x) for x in row]
            if any(v.lower().startswith("name of borrower") for v in vals):
                header_idx = idx
                header = vals
                break
        if header_idx is None:
            continue
        name_col = find_header_col(header, [lambda x: x.startswith("name of borrower")])
        lid_col = find_header_col(header, [lambda x: "identification" in x])
        amt_col = find_header_col(
            header,
            [lambda x: bool(re.match(r"^(loan|lease|housing finance)\s+amount\b", x))],
            exclude=("rescheduled", "paid", "suspense", "provision", "eligible", "collateral"),
        )
        out_col = find_header_col(header, [lambda x: "balance outstanding" in x])
        resched_col = find_header_col(header, [lambda x: "rescheduled" in x and "amount" in x])
        cl_col = find_header_col(header, [lambda x: "system cl status" in x]) or find_header_col(
            header, [lambda x: "final classification" in x]
        )
        if lid_col is None:
            continue
        nrows = 0
        for excel_row, r in enumerate(rows[header_idx + 1 :], start=header_idx + 2):
            if len(r) <= max(name_col or 0, lid_col):
                continue
            name = clean_text(r[name_col]) if name_col is not None else ""
            lid = r[lid_col]
            lk = old_key(lid)
            if not name or not lk:
                continue
            if name.lower() in ("total", "note:", "note") or name.lower().startswith("note"):
                continue
            if len(re.sub(r"\D", "", clean_text(lid))) < 2:
                continue
            # Require an amount or outstanding value so total/blank template lines are skipped
            amt = to_num(r[amt_col]) if amt_col is not None and len(r) > amt_col else None
            outv = to_num(r[out_col]) if out_col is not None and len(r) > out_col else None
            if amt is None and outv is None:
                continue
            rec = {
                "sheet": sh,
                "row": excel_row,
                "name": name,
                "old_raw": clean_text(lid),
                "old_key": lk,
                "sanction": amt,
                "sanction_label": clean_text(header[amt_col]) if amt_col is not None else "Loan/Lease/Housing Amount",
                "outstanding": outv,
                "resched": to_num(r[resched_col]) if resched_col is not None and len(r) > resched_col else None,
                "cl_status": clean_text(r[cl_col]) if cl_col is not None and len(r) > cl_col else "",
            }
            out.append(rec)
            nrows += 1
        sheets_parsed.append((sh, nrows))
    wb.close()
    return out, sheets_parsed


def load_pfims():
    wb = openpyxl.load_workbook(PFIMS, data_only=True, read_only=True)
    out = []
    ws = wb["PFIMS-1(A)"]
    rows = list(ws.iter_rows(values_only=True))
    for excel_row, r in enumerate(rows[6:], start=7):
        if len(r) < 19:
            continue
        name = clean_text(r[1])
        lid = r[3]
        lk = old_key(lid)
        if not name or not lk or len(re.sub(r"\D", "", clean_text(lid))) < 2:
            continue
        if name.lower().startswith(("name :", "total", "note")):
            continue
        disb_cr = to_num(r[7])
        rec = {
            "sheet": "PFIMS-1(A)",
            "row": excel_row,
            "name": name,
            "old_raw": clean_text(lid),
            "old_key": lk,
            "loan_type": clean_text(r[4]),
            "disbursed_cr": disb_cr,
            "disbursed_bdt": disb_cr * 1e7 if disb_cr is not None else None,
            "total_paid": to_num(r[17]),
            "outstanding": to_num(r[18]),
            "cl_status": clean_text(r[14]),
            "cib_status": clean_text(r[15]),
            "suit_flag": clean_text(r[16]),
        }
        out.append(rec)
    # PFIMS-1(B) fallback for disbursed amount
    ws = wb["PFIMS-1 (B)"]
    rows = list(ws.iter_rows(values_only=True))
    b_records = []
    for excel_row, r in enumerate(rows[7:], start=8):
        if len(r) < 5:
            continue
        name = clean_text(r[1])
        lid = r[3]
        lk = old_key(lid)
        if not name or not lk or len(re.sub(r"\D", "", clean_text(lid))) < 2:
            continue
        if name.lower().startswith(("name :", "total", "note")):
            continue
        disb_cr = to_num(r[4])
        b_records.append(
            {
                "sheet": "PFIMS-1 (B)",
                "row": excel_row,
                "name": name,
                "old_raw": clean_text(lid),
                "old_key": lk,
                "disbursed_cr": disb_cr,
                "disbursed_bdt": disb_cr * 1e7 if disb_cr is not None else None,
            }
        )
    wb.close()
    return out, b_records


def tokenize_case_accounts(raw: str):
    """Extract account-like tokens from Case_Status 'A/C Number(s)'."""
    s = clean_text(raw)
    if not s:
        return []
    # split on commas, semicolons, ampersands, 'and', slashes with spaces, or whitespace runs
    parts = re.split(r"[,;&]|\band\b", s, flags=re.I)
    tokens = []
    for p in parts:
        p = p.strip(" .")
        if not p:
            continue
        # whitespace-separated multiple accounts in one chunk
        for q in re.split(r"\s+", p):
            q = q.strip(" .()")
            if not q:
                continue
            k = old_key(q)
            # keep tokens that contain at least 2 digits
            if len(re.sub(r"\D", "", q)) >= 2 and k:
                tokens.append(k)
    # unique while preserving order
    seen = set()
    out = []
    for t in tokens:
        if t not in seen:
            seen.add(t)
            out.append(t)
    return out


def load_case_status():
    wb = openpyxl.load_workbook(CASE, data_only=True, read_only=True)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    header_row = None
    for i, r in enumerate(rows):
        if r and clean_text(r[0]).upper() == "S.N":
            header_row = i
            break
    if header_row is None:
        header_row = 3
    headers = [clean_text(x) for x in rows[header_row]]
    records = []
    for excel_row, r in enumerate(rows[header_row + 1 :], start=header_row + 2):
        if not r or not any(clean_text(x) for x in r):
            continue
        vals = {headers[j]: r[j] for j in range(min(len(headers), len(r))) if headers[j]}
        raw_ac = clean_text(vals.get("A/C Number(s)"))
        toks = tokenize_case_accounts(raw_ac)
        if not raw_ac and not clean_text(vals.get("Client Name")):
            continue
        rec = {
            "row": excel_row,
            "sn": clean_text(vals.get("S.N")),
            "officer": clean_text(vals.get("Officer")),
            "client_name": clean_text(vals.get("Client Name")),
            "ac_raw": raw_ac,
            "ac_tokens": toks,
            "court": clean_text(vals.get("Court")),
            "case_number": clean_text(vals.get("Case Number")),
            "case_amount": to_num(vals.get("Case Amount (BDT)")),
            "law_firm": clean_text(vals.get("Law Firm")),
            "case_status": clean_text(vals.get("Case Status")),
            "next_date": clean_text(vals.get("Next Date")),
            "officer_plaintiff": clean_text(vals.get("Officer/Plaintiff")),
            "filing_year": clean_text(vals.get("Filing Year")),
            "notes": clean_text(vals.get("Notes")),
        }
        records.append(rec)
    return records


# ---------------------------------------------------------------------------
# Excel output helpers
# ---------------------------------------------------------------------------
FONT_BASE = Font(name="Calibri", size=10)
FONT_TITLE = Font(name="Calibri", size=15, bold=True, color="FFFFFF")
FONT_SUB = Font(name="Calibri", size=9, italic=True, color="404040")
FONT_HEADER = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
FONT_SECTION = Font(name="Calibri", size=11, bold=True, color="1F3864")
FONT_TOTAL = Font(name="Calibri", size=10, bold=True)
FONT_SMALL = Font(name="Calibri", size=9)

FILL_TITLE = PatternFill("solid", fgColor="1F3864")
FILL_HEADER = PatternFill("solid", fgColor="2F5597")
FILL_SECTION = PatternFill("solid", fgColor="D9E2F3")
FILL_TOTAL = PatternFill("solid", fgColor="E2EFDA")
FILL_AMBER = PatternFill("solid", fgColor="FFF2CC")
FILL_RED = PatternFill("solid", fgColor="FCE4D6")
FILL_GREY = PatternFill("solid", fgColor="EDEDED")
FILL_LIGHT = PatternFill("solid", fgColor="F2F2F2")

THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
ALIGN_WRAP = Alignment(wrap_text=True, vertical="top")
ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
MONEY_FMT = '#,##0;[Red](#,##0);"-"'
INT_FMT = "#,##0"


def setup_sheet(ws, title, subtitle, ncols, header_row=3):
    ws.sheet_view.showGridLines = False
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    c = ws.cell(1, 1, title)
    c.font = FONT_TITLE
    c.fill = FILL_TITLE
    c.alignment = Alignment(vertical="center", horizontal="left", indent=1)
    ws.row_dimensions[1].height = 28
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = FONT_SUB
    c2.alignment = Alignment(vertical="center", horizontal="left", indent=1, wrap_text=False)
    ws.row_dimensions[2].height = 18
    if header_row:
        ws.row_dimensions[header_row].height = 38


def write_header_row(ws, row, headers):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row, j, h)
        c.font = FONT_HEADER
        c.fill = FILL_HEADER
        c.alignment = ALIGN_CENTER
        c.border = BORDER
    ws.row_dimensions[row].height = 40


def set_widths(ws, widths):
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def style_data_cell(c, value, numfmt=None, align=None, fill=None, font=None, bold=False):
    c.value = value
    c.font = font or (FONT_TOTAL if bold else FONT_BASE)
    c.border = BORDER
    c.alignment = align or ALIGN_WRAP
    if numfmt:
        c.number_format = numfmt
    if fill:
        c.fill = fill
    return c


def section_title(ws, row, text, ncols):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row, 1, text)
    c.font = FONT_SECTION
    c.fill = FILL_SECTION
    c.alignment = Alignment(vertical="center", horizontal="left", indent=1)
    for j in range(1, ncols + 1):
        ws.cell(row, j).border = BORDER
    ws.row_dimensions[row].height = 22


def write_bullet(ws, row, text, ncols, height=None):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row, 1, text)
    c.font = FONT_BASE
    c.alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")
    if height:
        ws.row_dimensions[row].height = height


def charge_breakdown(cash):
    return cash


def write_workbook(resolved_rows, unresolved_rows, dash, dash_grand, la, port, clm, clo,
                   cl_sheets_parsed, pfims_a, pfims_b, cases):
    all_rows = sorted(resolved_rows + unresolved_rows, key=lambda r: r["sl"])
    total_cash = sum(r["total"] for r in all_rows)
    res_cash = sum(r["total"] for r in resolved_rows)
    unres_cash = sum(r["total"] for r in unresolved_rows)
    no_sanc_res = [r for r in resolved_rows if r["sanction"] is None]
    no_sanc_unres = [r for r in unresolved_rows if r["sanction"] is None]
    case_rows = [r for r in all_rows if r["case_hits"]]
    unique_case_rows = {}
    for r in case_rows:
        for c in r["case_hits"]:
            unique_case_rows[c["row"]] = c
    unique_case_amount = sum((c["case_amount"] or 0) for c in unique_case_rows.values())
    nonblank_accts = [r for r in all_rows if r["acct_key"]]
    unique_nonblank_accts = len({r["acct_key"] for r in nonblank_accts})
    unique_old_keys = len({r["old_key"] for r in all_rows if r["old_key"]})
    la_unique_accts = len({r["acct_key"] for r in la if r["acct_key"]})
    port_unique_accts = len({r["acct_key"] for r in port if r["acct_key"]})
    name_counts = Counter(r["name_agreement"] for r in resolved_rows)

    # match groups (waterfall)
    g_ledger = [r for r in resolved_rows if r["_ledger"]]
    g_clm_add = [r for r in resolved_rows if not r["_ledger"] and r["_clm"]]
    g_clo_add = [r for r in resolved_rows if not r["_ledger"] and not r["_clm"] and r["_clo"]]
    g_pf_add = [r for r in resolved_rows if not r["_ledger"] and not r["_clm"] and not r["_clo"] and r["_pf"]]
    g_cl = [r for r in all_rows if r["cl_sanction"] is not None]
    g_ledger_sanc = [r for r in all_rows if r["sanction"] is not None and r["sanction_category"].startswith("Ledger")]
    g_pf_sanc = [r for r in all_rows if r["sanction"] is not None and r["sanction_category"].startswith("PFIMS")]

    wb = openpyxl.Workbook()

    # =====================================================================
    # 1. Summary
    # =====================================================================
    ws = wb.active
    ws.title = "Summary"
    ncols = 6
    setup_sheet(
        ws,
        "Account-Wise Cash Flow / Recovery — Resolution Analysis (July–November 2026)",
        "Reconciliation of Monthly_Recovery_Account_Wise_Nov-26_2026-12-27.xlsx using account number, account name, old account number and sanction amount. All amounts in BDT.",
        ncols,
    )
    set_widths(ws, [46, 20, 23, 21, 22, 78])

    def merged_header(row, parts):
        for label, c1, c2 in parts:
            if c1 != c2:
                ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
            cell = ws.cell(row, c1, label)
            cell.font = FONT_HEADER
            cell.fill = FILL_HEADER
            cell.alignment = ALIGN_CENTER
            for j in range(c1, c2 + 1):
                ws.cell(row, j).border = BORDER
                ws.cell(row, j).fill = FILL_HEADER
        ws.row_dimensions[row].height = 24

    def summary_line(row, label, value, note="", numfmt=None, bold=False, fill=None):
        cells = []
        for j in range(1, ncols + 1):
            c = ws.cell(row, j)
            c.border = BORDER
            c.font = FONT_TOTAL if bold else FONT_BASE
            if fill:
                c.fill = fill
            c.alignment = ALIGN_WRAP
            cells.append(c)
        cells[0].value = label
        cells[1].value = value
        if numfmt:
            cells[1].number_format = numfmt
        cells[1].alignment = Alignment(horizontal="right", vertical="top", wrap_text=True)
        ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=ncols)
        cells[2].value = note
        cells[2].font = FONT_SMALL
        cells[2].alignment = ALIGN_WRAP
        ws.row_dimensions[row].height = 26 if len(note) < 80 else 36

    def waterfall_line(row, step, count, cash, note, bold=False, fill=None):
        vals = [step, count, cash]
        for j in range(1, ncols + 1):
            c = ws.cell(row, j)
            c.border = BORDER
            c.font = FONT_TOTAL if bold else FONT_BASE
            if fill:
                c.fill = fill
            c.alignment = ALIGN_WRAP
        ws.cell(row, 1).value = step
        ws.cell(row, 2).value = count
        ws.cell(row, 2).number_format = INT_FMT
        ws.cell(row, 2).alignment = Alignment(horizontal="right", vertical="top")
        ws.cell(row, 3).value = cash
        ws.cell(row, 3).number_format = MONEY_FMT
        ws.cell(row, 3).alignment = Alignment(horizontal="right", vertical="top")
        ws.merge_cells(start_row=row, start_column=4, end_row=row, end_column=ncols)
        ws.cell(row, 4).value = note
        ws.cell(row, 4).font = FONT_SMALL
        ws.cell(row, 4).alignment = ALIGN_WRAP
        ws.row_dimensions[row].height = 26 if len(note) < 80 else 36

    row = 4
    section_title(ws, row, "KEY RESULTS", ncols)
    row += 1
    merged_header(row, [("Metric", 1, 1), ("Value", 2, 2), ("Notes", 3, 6)])
    row += 1
    summary_line(row, "Dashboard accounts (data rows)", len(all_rows), f"{unique_nonblank_accts} unique non-blank account numbers; {unique_old_keys} unique canonical old-account keys", INT_FMT)
    row += 1
    summary_line(row, "Total cash recovery – sum of 139 rows", total_cash, f"Dashboard grand-total row shows {int(dash_grand[8]):,} (difference: {int(dash_grand[8]) - int(total_cash):+,} Taka)", MONEY_FMT)
    row += 1
    summary_line(row, "Resolved accounts (ledger and/or CL match)", len(resolved_rows), f"{len(resolved_rows)/len(all_rows):.1%} of accounts; identifier match in current ledger and/or CL returns", INT_FMT)
    row += 1
    summary_line(row, "Cash recovery – resolved accounts", res_cash, f"{res_cash/total_cash:.2%} of total cash recovery", MONEY_FMT)
    row += 1
    summary_line(row, "Unresolved accounts", len(unresolved_rows), f"{len(unresolved_rows)/len(all_rows):.1%} of accounts; see 'Unmatched_Resolution' sheet", INT_FMT, fill=FILL_RED)
    row += 1
    summary_line(row, "Cash recovery – unresolved accounts", unres_cash, f"{unres_cash/total_cash:.2%} of total cash recovery", MONEY_FMT, fill=FILL_RED)
    row += 1
    summary_line(row, "Resolved accounts with sanction amount", len(resolved_rows) - len(no_sanc_res), "Sanction sourced from detailed CL return, current ledger limit or PFIMS disbursement", INT_FMT)
    row += 1
    summary_line(row, "Resolved accounts without sanction amount", len(no_sanc_res), f"Matched only in CL-Mortgage; absent from loan_Ac/Portfolio/detailed CL/PFIMS; cash {sum(r['total'] for r in no_sanc_res):,.0f} Taka", INT_FMT, fill=FILL_AMBER)
    row += 1
    summary_line(row, "Unresolved accounts without sanction amount", len(no_sanc_unres), f"All unresolved accounts lack sanction amount in supplied files; cash {sum(r['total'] for r in no_sanc_unres):,.0f} Taka", INT_FMT, fill=FILL_RED)
    row += 1
    summary_line(row, "Name check on resolved accounts", f"{name_counts.get('Exact', 0)} exact / {name_counts.get('Close variant', 0)} close", f"Exact or close variant only; material name conflicts: {sum(1 for r in resolved_rows if r['name_agreement'] in ('Different (review)', 'Variant'))}", None)
    row += 1
    summary_line(row, "Dashboard rows linked to Case_Status", len(case_rows), f"{len(unique_case_rows)} unique case rows linked; unique-case claim amount {unique_case_amount:,.0f} Taka (legal claim, not sanction); see 'Case_Status_Matches'", INT_FMT)
    row += 2

    section_title(ws, row, "MATCH WATERFALL (RESOLUTION BASIS)", ncols)
    row += 1
    merged_header(row, [("Step", 1, 1), ("Accounts", 2, 2), ("Cash Recovery (Taka)", 3, 3), ("Notes", 4, 6)])
    row += 1
    waterfall_line(row, "Dashboard total", len(all_rows), total_cash, "All data rows before matching")
    row += 1
    waterfall_line(row, "Matched via current ledger (loan_Ac / Portfolio)", len(g_ledger), sum(r["total"] for r in g_ledger), f"loan_Ac {sum(1 for r in g_ledger if r['_ledger_src'] == 'loan_Ac')}; Portfolio {sum(1 for r in g_ledger if r['_ledger_src'] == 'Portfolio')}")
    row += 1
    waterfall_line(row, "Additional matched via CL-Mortgage", len(g_clm_add), sum(r["total"] for r in g_clm_add), "Not in current ledger; matched on old Loan Identification No. / UL ID (includes dash-formatted old accounts)")
    row += 1
    waterfall_line(row, "Additional matched via detailed CL returns (CL-2..CL-7B)", len(g_clo_add), sum(r["total"] for r in g_clo_add), "Not in ledger or CL-Mortgage; matched on Loan/Lease/Housing Identification No.")
    row += 1
    waterfall_line(row, "Additional matched via PFIMS only", len(g_pf_add), sum(r["total"] for r in g_pf_add), "PFIMS used as sanction corroboration; no account resolved solely by PFIMS")
    row += 1
    waterfall_line(row, "Subtotal – Resolved", len(resolved_rows), res_cash, "134 of 139 accounts; 99.22% of cash", bold=True, fill=FILL_TOTAL)
    row += 1
    waterfall_line(row, "Unresolved – no ledger/CL match", len(unresolved_rows), unres_cash, "See 'Unmatched_Resolution' sheet for evidence and recommended action", bold=True, fill=FILL_RED)
    row += 2

    section_title(ws, row, "MONTHLY CASH RECOVERY RECONCILIATION", ncols)
    row += 1
    merged_header(row, [("Month", 1, 1), ("Total (all 139)", 2, 2), ("Resolved (134)", 3, 3), ("Unresolved (5)", 4, 4), ("Share resolved", 5, 5), ("Observation", 6, 6)])
    row += 1
    month_labels = ["JUL-26", "AUG-26", "SEPT-26", "OCT-26", "NOV-26"]
    for j, m in enumerate(month_labels):
        tot = sum(r["months"][j] for r in all_rows)
        res_m = sum(r["months"][j] for r in resolved_rows)
        unr_m = sum(r["months"][j] for r in unresolved_rows)
        vals = [m, tot, res_m, unr_m, (res_m / tot if tot else 0), "All months include closed-account markers treated as zero"]
        for cidx, v in enumerate(vals, 1):
            c = ws.cell(row, cidx, v)
            c.border = BORDER
            c.font = FONT_BASE
            c.alignment = ALIGN_WRAP
            if cidx in (2, 3, 4):
                c.number_format = MONEY_FMT
                c.alignment = Alignment(horizontal="right", vertical="top")
            if cidx == 5:
                c.number_format = "0.00%"
                c.alignment = Alignment(horizontal="right", vertical="top")
            if cidx == 6:
                c.font = FONT_SMALL
        row += 1
    vals = ["TOTAL", total_cash, res_cash, unres_cash, res_cash / total_cash, "Reconciles to sum of 139 row totals (source grand total shows +1 Taka)"]
    for cidx, v in enumerate(vals, 1):
        c = ws.cell(row, cidx, v)
        c.border = BORDER
        c.font = FONT_TOTAL
        c.fill = FILL_TOTAL
        c.alignment = ALIGN_WRAP
        if cidx in (2, 3, 4):
            c.number_format = MONEY_FMT
            c.alignment = Alignment(horizontal="right", vertical="top")
        if cidx == 5:
            c.number_format = "0.00%"
            c.alignment = Alignment(horizontal="right", vertical="top")
        if cidx == 6:
            c.font = FONT_SMALL
    row += 2

    section_title(ws, row, "SANCTION AMOUNT COVERAGE", ncols)
    row += 1
    merged_header(row, [("Source category", 1, 1), ("Accounts", 2, 2), ("Cash Recovery (Taka)", 3, 3), ("Notes", 4, 6)])
    row += 1
    sanc_groups = [
        ("Detailed CL return – original Loan/Lease/Housing Amount", g_cl, "Sanction amount from CL-2, CL-3A/3B, CL-4A/4B, CL-5A/5B, CL-6C, CL-7A/7B"),
        ("Current ledger Loan Limit – no detailed CL row", g_ledger_sanc, "Loan Limit from loan_Ac/Portfolio; no detailed CL sanction row available"),
        ("PFIMS disbursement – no ledger or detailed CL sanction", g_pf_sanc, "PFIMS-1(A) amount disbursed in crore × 10,000,000"),
        ("Not available – resolved via CL-Mortgage only", no_sanc_res, "Account/old ID verified in CL-Mortgage; no sanction in loan_Ac/Portfolio/detailed CL/PFIMS"),
        ("Not available – unresolved account", no_sanc_unres, "No ledger/CL record; see 'Unmatched_Resolution'"),
    ]
    for label, grp, note in sanc_groups:
        vals = [label, len(grp), sum(r["total"] for r in grp), note]
        for cidx, v in enumerate(vals, 1):
            c = ws.cell(row, cidx, v)
            c.border = BORDER
            c.font = FONT_BASE
            c.alignment = ALIGN_WRAP
            if cidx == 2:
                c.number_format = INT_FMT
                c.alignment = Alignment(horizontal="right", vertical="top")
            if cidx == 3:
                c.number_format = MONEY_FMT
                c.alignment = Alignment(horizontal="right", vertical="top")
            if cidx == 4:
                ws.merge_cells(start_row=row, start_column=4, end_row=row, end_column=ncols)
                c.font = FONT_SMALL
                for jj in range(5, ncols + 1):
                    ws.cell(row, jj).border = BORDER
        ws.row_dimensions[row].height = 30
        row += 1
    vals = ["TOTAL", len(all_rows), total_cash, "Matches dashboard row-level total"]
    for cidx, v in enumerate(vals, 1):
        c = ws.cell(row, cidx, v)
        c.border = BORDER
        c.font = FONT_TOTAL
        c.fill = FILL_TOTAL
        c.alignment = ALIGN_WRAP
        if cidx == 2:
            c.number_format = INT_FMT
            c.alignment = Alignment(horizontal="right", vertical="top")
        if cidx == 3:
            c.number_format = MONEY_FMT
            c.alignment = Alignment(horizontal="right", vertical="top")
        if cidx == 4:
            ws.merge_cells(start_row=row, start_column=4, end_row=row, end_column=ncols)
            c.font = FONT_SMALL
            for jj in range(5, ncols + 1):
                ws.cell(row, jj).border = BORDER
    row += 2

    section_title(ws, row, "UNRESOLVED ACCOUNTS (CASH 0.78%)", ncols)
    row += 1
    merged_header(row, [("Sl", 1, 1), ("Account Name", 2, 2), ("Old Account", 3, 3), ("Account No", 4, 4), ("Cash Recovery (Taka)", 5, 5), ("Category / reason", 6, 6)])
    row += 1
    unres_cat = {
        39: "Closed Sept-2026 account; absent from current extracts",
        74: "Closed Aug-2026 staff/employee account; absent from current extracts",
        77: "Closed Jul-2026 staff/employee account; absent from current extracts",
        88: "Closed Aug-2026 staff/employee account; absent from current extracts",
        90: "Legacy legal case/write-off (old A/C 627); no UL account number",
    }
    for r in sorted(unresolved_rows, key=lambda x: x["sl"]):
        vals = [r["sl"], r["dash_name"], r["old_raw"], r["acct_raw"] or "—", r["total"], unres_cat.get(r["sl"], "No ledger/CL match")]
        for cidx, v in enumerate(vals, 1):
            c = ws.cell(row, cidx, v)
            c.border = BORDER
            c.font = FONT_BASE
            c.alignment = ALIGN_WRAP
            if cidx == 5:
                c.number_format = MONEY_FMT
                c.alignment = Alignment(horizontal="right", vertical="top")
            if cidx == 6:
                c.font = FONT_SMALL
        row += 1
    vals = ["", "TOTAL – 5 unresolved accounts", "", "", unres_cash, "0.78% of total cash recovery"]
    for cidx, v in enumerate(vals, 1):
        c = ws.cell(row, cidx, v)
        c.border = BORDER
        c.font = FONT_TOTAL
        c.fill = FILL_TOTAL
        c.alignment = ALIGN_WRAP
        if cidx == 5:
            c.number_format = MONEY_FMT
            c.alignment = Alignment(horizontal="right", vertical="top")
        if cidx == 6:
            c.font = FONT_SMALL
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=4)
    row += 2

    section_title(ws, row, "KEY FINDINGS & NOTES", ncols)
    row += 1
    bullets = [
        (f"1. 134 of 139 dashboard accounts (96.4%) were resolved; they account for {res_cash:,} Taka (99.22%) of total cash recovery. 5 accounts ({unres_cash:,} Taka; 0.78%) remain unresolved."),
        "2. Matching uses account number (UL ID) and old account number (legacy Loan/Lease/Housing Identification No.) as primary identifiers; account name and sanction amount are used for corroboration and reporting. All matched rows passed identifier-consistency checks; names are exact for 130 resolved accounts and close variants for 4, with no material name conflict.",
        "3. Resolution build-up: 114 accounts matched via current ledger (loan_Ac 108 + Portfolio 6); 15 additional via CL-Mortgage; 5 additional via detailed CL returns. CL-Mortgage matching needed canonical old-account keys that handle dash-formatted IDs (e.g., 103-201-00097) and leading-zero variants (e.g., 103-201-0097).",
        "4. Sanction amounts: 118 accounts from detailed CL returns (original Loan/Lease/Housing Amount); 3 from current ledger Loan Limit where no detailed CL sanction row exists; 2 from PFIMS disbursement (Bashundhara Multi Paper and Bengal Plastics A/C 30200000879). 11 resolved accounts matched only in CL-Mortgage have no sanction amount in the supplied files; their account, old account, CL status and outstanding are verified (see 'Sanction_Reconciliation').",
        "5. CL-Mortgage contains 274 rows versus 253 detail rows across CL-2..CL-7B (CL-6A/CL-6B contain totals only). 14 dashboard rows matched in CL-Mortgage without a corresponding detailed CL row; 3 of these obtain sanction from Portfolio/PFIMS and 11 remain without sanction.",
        "6. Five unresolved accounts: four recently closed accounts (Mrs. Nabin Chowdhury, Nahein Fathema, Tawhidul Anwar, Mohammad Saiful Islam) are absent from loan_Ac, Portfolio, all CL sheets, PFIMS and Case_Status; New Master Daying (old A/C 627, no UL account number) links to Case_Status row 9 for 'NEW MASTER DYEING' (combined old A/Cs including 627; written off 27.06.2012; client paid 41.10 lac against suit value) but has no lending/sanction record in the supplied files.",
        "7. Case_Status is a legal case register, not a ledger or sanction source. 18 dashboard rows link to Case_Status through old-account tokens (some cases cover multiple A/Cs and repeat across rows); unique-case claim amount is shown for context only and should not be treated as sanction or confirmed exposure.",
        "8. Source data: dashboard grand-total row shows 155,997,270 Taka while the sum of 139 row totals is 155,997,269 Taka (+1 Taka difference); this workbook reconciles to the row-level total 155,997,269 Taka. Monthly closed-account text markers (e.g., 'Closed Sept-26') are treated as zero cash for that month and retained in 'Monthly Status Notes'.",
        "9. Supplementary workspace extracts used beyond the five named files: Portfolio 30.10.2026.xls (complementary ledger extract, 6 accounts not in loan_Ac; loan_Ac has 6 accounts not in Portfolio; union 267 accounts) and PFIMS_30.06.2026_update format.xlsx (116 facilities; sanction/disbursement corroboration). Existing Account_Wise_Recovery_Updated.xlsx (32 Top-10 rows) was preserved unchanged; it is not a 139-row reconciliation source.",
    ]
    for b in bullets:
        write_bullet(ws, row, b, ncols, height=34)
        row += 1
    ws.freeze_panes = "A4"

    # =====================================================================
    # 2. Account_CashFlow_Resolved
    # =====================================================================
    ws = wb.create_sheet("Account_CashFlow_Resolved")
    headers = [
        "Sl", "ACCOUNT NAME (Dashboard)", "OLD ACCOUNT (Dashboard)", "ACCOUNT NO (Dashboard)",
        "JUL-26", "AUG-26", "SEPT-26", "OCT-26", "NOV-26", "TOTAL RECOVERY",
        "Monthly Status Notes", "Resolution Status", "Match Basis",
        "Resolved ACCOUNT NO", "Resolved OLD ACCOUNT", "ACCOUNT NAME (Matched Source)",
        "Name Agreement", "SANCTION AMOUNT", "Sanction Source", "Sanction Category",
        "Ledger Loan Limit", "Ledger Disbursed Amt", "CL Sanction Amount", "CL Rescheduled Amount",
        "PFIMS Disbursed Amt", "Ledger Current Balance", "Ledger CL", "CL-Mortgage Outstanding",
        "CL-Mortgage CL Status", "CL Sheet", "Case Status Linked", "Case Amount (BDT)",
        "Resolution Notes", "Source Row Refs",
    ]
    ncols = len(headers)
    setup_sheet(
        ws,
        "Account-Wise Cash Flow / Recovery — Resolved Accounts (139 dashboard rows)",
        "Sorted as in source dashboard. Rows shaded red = unresolved; rows shaded amber = resolved but sanction amount not available in supplied files. All amounts in BDT.",
        ncols,
    )
    set_widths(ws, [5, 34, 17, 15, 10, 10, 10, 10, 10, 14, 26, 12, 34, 15, 17, 28, 14, 15, 31, 24, 15, 15, 15, 15, 15, 16, 12, 16, 13, 11, 11, 14, 42, 40])
    write_header_row(ws, 3, headers)
    r0 = 4
    for i, r in enumerate(all_rows):
        erow = r0 + i
        vals = [
            r["sl"], r["dash_name"], r["old_raw"], r["acct_raw"] or "—",
            r["months"][0], r["months"][1], r["months"][2], r["months"][3], r["months"][4], r["total"],
            r["month_notes"] or "", r["status"], r["match_basis"] or "None",
            r["resolved_acct"] or ("—" if not r["_ledger"] and not r["_clm"] else ""), r["resolved_old"] or "",
            r["resolved_name"] or "", r["name_agreement"] if r["status"] == "Resolved" else "n/a",
            r["sanction"], r["sanction_source"], r["sanction_category"],
            r["ledger_limit"], r["ledger_disb"], r["cl_sanction"], r["cl_resched"],
            r["pfims_disb"], r["ledger_balance"], r["ledger_cl"] or "",
            r["clm_outstanding"], r["clm_cl"] or "", r["cl_sheet"] or "",
            r["case_yes"] or "", r["case_amount"], r["notes"] or "", r["refs"] or "",
        ]
        fill = FILL_RED if r["status"] == "Unresolved" else (FILL_AMBER if r["sanction"] is None else None)
        for cidx, v in enumerate(vals, 1):
            c = ws.cell(erow, cidx)
            c.value = v
            c.font = FONT_BASE
            c.border = BORDER
            c.alignment = ALIGN_WRAP
            if fill:
                c.fill = fill
            if cidx in (5, 6, 7, 8, 9, 10, 18, 21, 22, 23, 24, 25, 26, 28, 32):
                c.number_format = MONEY_FMT
                c.alignment = Alignment(horizontal="right", vertical="top")
            elif cidx == 1:
                c.alignment = Alignment(horizontal="center", vertical="top")
        ws.row_dimensions[erow].height = 30
    total_row = r0 + len(all_rows)
    ws.cell(total_row, 1).value = ""
    ws.cell(total_row, 2).value = "TOTAL – 134 resolved + 5 unresolved"
    for cidx in range(1, ncols + 1):
        c = ws.cell(total_row, cidx)
        c.fill = FILL_TOTAL
        c.font = FONT_TOTAL
        c.border = BORDER
        c.alignment = ALIGN_WRAP
    for j, m_idx in enumerate(range(5, 10)):
        c = ws.cell(total_row, m_idx)
        c.value = sum(r["months"][j] for r in all_rows)
        c.number_format = MONEY_FMT
        c.alignment = Alignment(horizontal="right", vertical="top")
    c = ws.cell(total_row, 10)
    c.value = total_cash
    c.number_format = MONEY_FMT
    c.alignment = Alignment(horizontal="right", vertical="top")
    ws.cell(total_row, 33).value = "Cash total reconciles to sum of 139 dashboard row totals; see Summary for +1 Taka source grand-total display difference."
    ws.merge_cells(start_row=total_row, start_column=33, end_row=total_row, end_column=34)
    ws.cell(total_row, 33).font = FONT_SMALL
    ws.freeze_panes = "E4"
    ws.auto_filter.ref = f"A3:{get_column_letter(ncols)}{total_row - 1}"

    # =====================================================================
    # 3. Unmatched_Resolution
    # =====================================================================
    ws = wb.create_sheet("Unmatched_Resolution")
    headers = [
        "Sl", "Dashboard Row", "ACCOUNT NAME (Dashboard)", "OLD ACCOUNT", "ACCOUNT NO",
        "Category", "JUL-26", "AUG-26", "SEPT-26", "OCT-26", "NOV-26", "TOTAL RECOVERY",
        "Monthly Status Notes", "Evidence Found in Supplied Files", "Assessment / Why Unresolved",
        "Review Lead / Candidate", "Recommended Action", "Status",
    ]
    ncols = len(headers)
    setup_sheet(
        ws,
        "Unresolved Dashboard Accounts — Evidence, Assessment and Action",
        "5 of 139 dashboard accounts (1,220,913 Taka; 0.78% of cash recovery) could not be matched to a ledger/CL account. No forced matches were made.",
        ncols,
    )
    set_widths(ws, [5, 10, 30, 15, 14, 28, 9, 9, 9, 9, 9, 13, 23, 65, 52, 48, 55, 13])
    write_header_row(ws, 3, headers)
    details = {
        39: {
            "category": "Closed account – not in current ledger/extracts",
            "evidence": "Dashboard marks the account '🔒 Closed Sept-26'; cash 200,000 (Aug-26) + 300,000 (Sept-26). No hit for old account 2120, account 35100000637 or name in loan_Ac (261 rows), Portfolio (261), cl_rpt (CL-Mortgage 274 rows + 253 detail rows), PFIMS (116) or Case_Status (159). Nearest ledger account is 35100000638 / old 2122 (Mr. Md. Jahirul Islam Turon).",
            "assessment": "Lending record appears to have been closed and removed from current extracts; none of the supplied files holds its account master or sanction amount.",
            "lead": "Nearest ledger account 35100000638 / old 2122 is a different borrower – do not map. No candidate account in supplied sources.",
            "action": "Obtain closed-loan master / archive ledger for Sept-2026 closure; confirm UL account number, old account, sanction amount and repayment schedule.",
        },
        74: {
            "category": "Closed staff/employee account – not in current ledger/extracts",
            "evidence": "Dashboard marks '🔒 Closed Aug-26'; cash 212,159 in Aug-26. No hit for old 2824, account 40100000051 or name in loan_Ac, Portfolio, all cl_rpt sheets, PFIMS or Case_Status. Old-account series 2820–2832 in loan_Ac sits in 401000000xx / 5030000082x staff/deposit-backed loans (e.g., 2820/40100000048, 2832/50300000824), confirming a gap in the current staff-loan series.",
            "assessment": "Closed employee/staff loan removed from current ledger and CL extracts; no sanction amount available in supplied files.",
            "lead": "Old-account series 2824 lies between existing staff loans 2820 (40100000048) and 2829 (40100000056); no exact candidate.",
            "action": "Obtain archived staff-loan master / HR payroll recovery records for old 2824; confirm UL account number, sanction and closure statement.",
        },
        77: {
            "category": "Closed staff/employee account – not in current ledger/extracts",
            "evidence": "Dashboard marks '🔒 Closed Jul-26'; cash 204,649 in Jul-26. No hit for old 2826, account 40100000053 or name in loan_Ac, Portfolio, all cl_rpt sheets, PFIMS or Case_Status. Same-name borrower exists at account 40100000065 / old 2839 in loan_Ac (Loan Limit 900,000; Disbursed 900,000; Current Balance 910,675; CL-2 UC (OB)) and Portfolio, but both account and old account differ from the dashboard facility.",
            "assessment": "Dashboard facility is not the active loan 40100000065 / old 2839. The dashboard facility (old 2826 / 40100000053) appears to be a second, closed staff facility removed from current extracts.",
            "lead": "Same-name active facility 40100000065 / old 2839 is a separate loan – do not map. Verify whether borrower had a second closed facility old 2826.",
            "action": "Obtain closed staff-loan history for old 2826 / 40100000053; confirm closure date, sanction amount and whether any balance/recovery remains.",
        },
        88: {
            "category": "Closed staff/employee account – not in current ledger/extracts",
            "evidence": "Dashboard marks '🔒 Closed Aug-26'; cash 150,000 (Jul-26) + 4,105 (Aug-26). No hit for old 2825, account 40100000052 or name in loan_Ac, Portfolio, all cl_rpt sheets, PFIMS or Case_Status. Old-account series 2820–2832 in loan_Ac is staff/deposit-backed loans (e.g., 2820, 2829, 2830, 2832), showing the series continues but this facility is absent.",
            "assessment": "Closed employee/staff loan removed from current ledger and CL extracts; no sanction amount available in supplied files.",
            "lead": "No exact candidate in supplied sources; adjacent staff loans are different borrowers.",
            "action": "Obtain closed staff-loan master / HR payroll recovery records for old 2825; confirm UL account number, sanction and closure statement.",
        },
        90: {
            "category": "Legacy legal case / write-off – no lending record in extracts",
            "evidence": "Dashboard shows account number '—' (missing), old account 627; monthly cash 30,000 / 40,000 / 40,000 / 0 / 40,000. Case_Status_November_2026_Consolidated.xlsx row 9 (S.N 5): Client 'NEW MASTER DYEING, PULPAR, KUTUBILE, NARAYANGONJ'; A/C Number(s) '721, 732, 739, 948, 1025, 1149, 627'; Case Number 'SESSION CASENO-7859/12 (CR CASE NO -1609/13), 25.06.2012'; Case Amount 68,486,320; Law Firm 'Azad & Co.'; Case Status 'CASE STATUS-TRAIL; WRITTEN OFF ON 27.06.2012. CLIENT PAID TK.41.10 LAC AGAINST SUIT VALUE'; Filing Year 2013. No record in loan_Ac, Portfolio, cl_rpt (all sheets) or PFIMS.",
            "assessment": "Old account 627 links to a combined legacy suit covering seven old A/Cs (721, 732, 739, 948, 1025, 1149, 627). Name variant Daying/Dyeing is consistent. No UL account number or sanction amount exists in the supplied files.",
            "lead": "Case register row 9; combined old A/Cs 721, 732, 739, 948, 1025, 1149, 627; written off 27.06.2012.",
            "action": "Retrieve legacy write-off/legal file and old loan ledger to map old A/C 627 to its UL account and sanction amount; monitor 2026 receipts against settlement/write-off terms.",
        },
    }
    for i, r in enumerate(sorted(unresolved_rows, key=lambda x: x["sl"])):
        erow = 4 + i
        det = details.get(r["sl"], {})
        vals = [
            r["sl"], r["dash_row"], r["dash_name"], r["old_raw"], r["acct_raw"] or "—",
            det.get("category", "No ledger/CL match"),
            r["months"][0], r["months"][1], r["months"][2], r["months"][3], r["months"][4], r["total"],
            r["month_notes"] or "", det.get("evidence", ""), det.get("assessment", ""),
            det.get("lead", ""), det.get("action", ""), "Unresolved",
        ]
        for cidx, v in enumerate(vals, 1):
            c = ws.cell(erow, cidx, v)
            c.font = FONT_BASE
            c.border = BORDER
            c.alignment = ALIGN_WRAP
            c.fill = FILL_RED if cidx not in (14, 15, 16, 17) else FILL_LIGHT
            if cidx in (7, 8, 9, 10, 11, 12):
                c.number_format = MONEY_FMT
                c.alignment = Alignment(horizontal="right", vertical="top")
            elif cidx in (1, 2):
                c.alignment = Alignment(horizontal="center", vertical="top")
        ws.row_dimensions[erow].height = 110
    total_row = 4 + len(unresolved_rows)
    for j in range(1, ncols + 1):
        c = ws.cell(total_row, j)
        c.fill = FILL_TOTAL
        c.font = FONT_TOTAL
        c.border = BORDER
        c.alignment = ALIGN_WRAP
    ws.cell(total_row, 3).value = "TOTAL – 5 unresolved accounts"
    ws.merge_cells(start_row=total_row, start_column=3, end_row=total_row, end_column=5)
    ws.cell(total_row, 12).value = unres_cash
    ws.cell(total_row, 12).number_format = MONEY_FMT
    ws.cell(total_row, 12).alignment = Alignment(horizontal="right", vertical="top")
    ws.cell(total_row, 14).value = "0.78% of total cash recovery; 3.6% of accounts."
    ws.freeze_panes = "D4"
    ws.auto_filter.ref = f"A3:{get_column_letter(ncols)}{total_row - 1}"

    # =====================================================================
    # 4. Sanction_Reconciliation
    # =====================================================================
    ws = wb.create_sheet("Sanction_Reconciliation")
    headers = [
        "Sl", "ACCOUNT NAME (Dashboard)", "OLD ACCOUNT", "ACCOUNT NO", "Resolution Status",
        "Sanction Amount Used", "Sanction Source", "Sanction Category",
        "CL Sheet (Underlying)", "CL Sanction Amount", "CL Rescheduled Amount",
        "Ledger Loan Limit", "Ledger Disbursed Amt", "PFIMS Disbursed Amt",
        "CL-Mortgage Outstanding", "Variance: Loan Limit − CL Sanction",
        "Variance: Disbursed − CL Sanction", "Variance: PFIMS − CL Sanction", "Sanction Note",
    ]
    ncols = len(headers)
    setup_sheet(
        ws,
        "Sanction Amount Reconciliation — All 139 Dashboard Accounts",
        "Sanction amount used in the main report is the detailed CL return original amount where available; ledger Loan Limit or PFIMS disbursement otherwise. Variances vs original CL sanction are shown for audit.",
        ncols,
    )
    set_widths(ws, [5, 32, 16, 14, 11, 15, 34, 25, 12, 15, 15, 15, 15, 15, 16, 16, 16, 16, 62])
    write_header_row(ws, 3, headers)
    for i, r in enumerate(all_rows):
        erow = 4 + i
        cl = r["cl_sanction"]
        var_limit = (r["ledger_limit"] - cl) if (r["ledger_limit"] is not None and cl is not None) else None
        var_disb = (r["ledger_disb"] - cl) if (r["ledger_disb"] is not None and cl is not None) else None
        var_pf = (r["pfims_disb"] - cl) if (r["pfims_disb"] is not None and cl is not None) else None
        if r["status"] == "Unresolved":
            note = "Unresolved account – no ledger, CL or sanction source in supplied files."
        elif r["sanction"] is None:
            clm_row = r["_clm"]["row"] if r["_clm"] else ""
            note = f"Sanction not available: matched only in CL-Mortgage (row {clm_row}); absent from loan_Ac/Portfolio, detailed CL sheets and PFIMS."
        elif r["cl_sanction"] is not None and r["ledger_limit"] is not None:
            if abs(r["cl_sanction"] - r["ledger_limit"]) < 1:
                note = "CL return sanction and ledger Loan Limit agree."
            elif r["cl_resched"] is not None and abs(r["cl_resched"] - r["ledger_limit"]) < 1:
                note = "Ledger Loan Limit equals CL rescheduled amount; CL Loan/Lease/Housing Amount is the original sanction."
            else:
                note = "CL return sanction differs from ledger Loan Limit; review original vs rescheduled definitions."
        elif r["cl_sanction"] is not None and r["ledger_limit"] is None:
            note = "Sanction from detailed CL return; no current ledger Loan Limit available."
        elif r["sanction_category"].startswith("Ledger"):
            note = "Sanction from current ledger Loan Limit; no detailed CL sanction row available."
        elif r["sanction_category"].startswith("PFIMS"):
            note = "No current ledger or detailed CL sanction row; sanction taken from PFIMS disbursement (crore × 10,000,000)."
        else:
            note = "Sanction source unavailable."
        vals = [
            r["sl"], r["dash_name"], r["old_raw"], r["acct_raw"] or "—", r["status"],
            r["sanction"], r["sanction_source"], r["sanction_category"],
            r["cl_sheet"] or "", r["cl_sanction"], r["cl_resched"],
            r["ledger_limit"], r["ledger_disb"], r["pfims_disb"], r["clm_outstanding"],
            var_limit, var_disb, var_pf, note,
        ]
        fill = FILL_RED if r["status"] == "Unresolved" else (FILL_AMBER if r["sanction"] is None else None)
        for cidx, v in enumerate(vals, 1):
            c = ws.cell(erow, cidx, v)
            c.font = FONT_BASE
            c.border = BORDER
            c.alignment = ALIGN_WRAP
            if fill:
                c.fill = fill
            if cidx in (6, 10, 11, 12, 13, 14, 15, 16, 17, 18):
                c.number_format = MONEY_FMT
                c.alignment = Alignment(horizontal="right", vertical="top")
            elif cidx == 1:
                c.alignment = Alignment(horizontal="center", vertical="top")
            if cidx == 19:
                c.font = FONT_SMALL
        ws.row_dimensions[erow].height = 30
    ws.freeze_panes = "D4"
    ws.auto_filter.ref = f"A3:{get_column_letter(ncols)}{3 + len(all_rows)}"

    # =====================================================================
    # 5. Case_Status_Matches
    # =====================================================================
    ws = wb.create_sheet("Case_Status_Matches")
    headers = [
        "Dashboard Sl", "Dashboard Row", "ACCOUNT NAME (Dashboard)", "OLD ACCOUNT", "ACCOUNT NO",
        "Old Account Key", "Case S.N", "Officer", "Client Name (Case Register)",
        "A/C Number(s) (Case Register)", "Court", "Case Number", "Case Amount (BDT)",
        "Law Firm", "Case Status", "Next Date", "Officer/Plaintiff", "Filing Year",
        "Case Notes", "Name Comparison (informational)", "Match Basis",
    ]
    ncols = len(headers)
    setup_sheet(
        ws,
        "Legal Case Register Linkage — Case_Status_November_2026_Consolidated.xlsx",
        "18 dashboard rows link via old-account tokens. Case amounts are legal claim values, not sanctioned amounts; one case may cover multiple A/Cs and repeats across linked rows.",
        ncols,
    )
    set_widths(ws, [7, 7, 27, 15, 14, 15, 7, 9, 28, 28, 14, 30, 14, 18, 55, 12, 16, 8, 45, 20, 38])
    write_header_row(ws, 3, headers)
    erow = 4
    for r in all_rows:
        if not r["case_hits"]:
            continue
        for c in r["case_hits"]:
            vals = [
                r["sl"], r["dash_row"], r["dash_name"], r["old_raw"], r["acct_raw"] or "—",
                r["old_key"], c["sn"], c["officer"], c["client_name"], c["ac_raw"], c["court"],
                c["case_number"], c["case_amount"], c["law_firm"], c["case_status"], c["next_date"],
                c["officer_plaintiff"], c["filing_year"], c["notes"],
                name_agreement(r["dash_name"], c["client_name"]),
                f"Old-account token {r['old_key']} present in A/C Number(s) list",
            ]
            for cidx, v in enumerate(vals, 1):
                cell = ws.cell(erow, cidx, v)
                cell.font = FONT_BASE
                cell.border = BORDER
                cell.alignment = ALIGN_WRAP
                if cidx == 13:
                    cell.number_format = MONEY_FMT
                    cell.alignment = Alignment(horizontal="right", vertical="top")
                elif cidx in (1, 2, 7):
                    cell.alignment = Alignment(horizontal="center", vertical="top")
                if cidx in (19, 20, 21):
                    cell.font = FONT_SMALL
            ws.row_dimensions[erow].height = 48
            erow += 1
    link_count = erow - 4
    ws.cell(erow + 1, 1).value = (
        f"Summary: {len(case_rows)} dashboard rows linked; {link_count} dashboard–case linkage rows; "
        f"{len(unique_case_rows)} unique case rows; unique-case claim amount {unique_case_amount:,.0f} Taka. "
        "Do not sum the Case Amount column across linkage rows without deduplicating by case row."
    )
    ws.merge_cells(start_row=erow + 1, start_column=1, end_row=erow + 1, end_column=ncols)
    ws.cell(erow + 1, 1).font = FONT_SMALL
    ws.cell(erow + 1, 1).alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[erow + 1].height = 30
    ws.freeze_panes = "D4"
    ws.auto_filter.ref = f"A3:{get_column_letter(ncols)}{erow - 1}"

    # =====================================================================
    # 6. Source_Profile
    # =====================================================================
    ws = wb.create_sheet("Source_Profile")
    headers = ["File", "Sheet", "Records Parsed", "Identifier(s) Used", "Fields / Role", "Notes / Checks"]
    ncols = len(headers)
    setup_sheet(
        ws,
        "Source Files, Matching Method, Normalization Rules and Limitations",
        "Evidence base for the resolution analysis; row references in the main sheet point to these source rows.",
        ncols,
    )
    set_widths(ws, [43, 38, 16, 32, 56, 68])
    write_header_row(ws, 3, headers)
    source_rows = [
        ("Monthly_Recovery_Account_Wise_Nov-26_2026-12-27.xlsx", "Recovery — Account Wise", "139 data rows + 1 grand-total row",
         "ACCOUNT NAME; OLD ACCOUNT; ACCOUNT NO", "Primary account-wise cash-flow source: JUL-26, AUG-26, SEPT-26, OCT-26, NOV-26, GRAND TOTAL.",
         f"Sum of 139 row totals = {total_cash:,.0f} Taka; file grand-total row = {int(dash_grand[8]):,.0f} Taka (+1 Taka difference). Closed-account text markers treated as zero for that month."),
        ("loan_Ac.xls", "Sheet1", f"{len(la)} records",
         "Account; Old Account", "Current lending ledger: Account Title, Product, Branch, Current Balance, Principal, Interest, Charge, Loan Limit, Disbursed Amt, CL, Grade, Ac Status.",
         f"{len(la)} records; {la_unique_accts} unique account numbers and {len({r['old_key'] for r in la})} unique canonical old accounts; 7 duplicate Account values represent multiple old accounts/facilities and were disambiguated by old account/name."),
        ("Portfolio 30.10.2026.xls (supplementary)", "Sheet1", f"{len(port)} records",
         "Account; Old Account", "Complementary current ledger extract: same core fields plus Suspense and Loan Nature.",
         "6 accounts are in Portfolio but not loan_Ac (including Maisha Trading, Ataur Rahman, Hasna Hena); 6 staff accounts are in loan_Ac but not Portfolio; combined union = 267 accounts."),
        ("cl_rpt_30.09.26.xlsx", "CL-Mortgage", f"{len(clm)} rows",
         "Loan Identification No. (old account); UL ID (current account)", "Maps legacy Loan ID ↔ current UL account; carries borrower name, Outstanding as of 31.01.2026, CL Status, Collateral and CL Sheet pointer. Does not carry sanction amount.",
         f"{len({r['old_key'] for r in clm})} unique canonical old-account keys and {len({r['acct_key'] for r in clm})} unique UL IDs; 7 UL IDs are shared by more than one facility, so old account/name was preferred over UL alone. Covers 124 dashboard accounts."),
        ("cl_rpt_30.09.26.xlsx", "CL-2, CL-3A, CL-3B, CL-4A, CL-4B, CL-5A, CL-5B, CL-6C, CL-7A, CL-7B", f"{len(clo)} detail rows",
         "Loan / Lease / Housing Identification No. (old account)", "Detailed regulatory classification returns: Borrower name, Loan/Lease/Housing Amount (sanction), Rescheduled/Restructured Amount, Balance Outstanding, CL status.",
         f"Rows parsed: {', '.join(f'{s}={n}' for s, n in cl_sheets_parsed if n > 0)}. CL-6A and CL-6B contain totals only (no detail rows) and were skipped. Covers 118 dashboard accounts."),
        ("Case_Status_November_2026_Consolidated.xlsx", "Consolidated Register", f"{len(cases)} non-empty rows (162 data rows)",
         "A/C Number(s) tokenized against old account", "Legal case register: Client Name, A/C Number(s), Court, Case Number, Case Amount (BDT), Law Firm, Case Status, Next Date, Filing Year, Notes.",
         f"{sum(1 for c in cases if c['ac_raw'])} rows carry A/C Number(s); 18 dashboard rows linked via old-account tokens; unique case rows linked = {len(unique_case_rows)}. Case amount is a legal claim, not sanction."),
        ("PFIMS_30.06.2026_update format.xlsx (supplementary)", "PFIMS-1(A); PFIMS-1 (B)", f"{len(pfims_a)} facilities each sheet",
         "Loan Account No. (old account)", "Supplementary sanction/disbursement corroboration: Amount of loan disbursed (crore), Total loan outstanding, Amount paid, CL/CIB status, Suit flag.",
         f"{sum(1 for r in all_rows if r['_pf'])} dashboard accounts matched by old account; used as primary sanction source for {len(g_pf_sanc)} accounts (Bashundhara Multi Paper, Bengal Plastics A/C 30200000879)."),
        ("Account_Wise_Recovery_Updated.xlsx (named file)", "Account_Recovery; Recovery_2027_2031; Reconciliation; Suspense_Income", "32 Top-10 rows",
         "Old Account; Account (Full UL ID)", "Existing Top-10 recovery workbook generated earlier from Top 10 Defaulter Updates.xlsx.",
         "Preserved unchanged; it covers only 32 Top-10 borrowers, not the full 139-row dashboard, so it was not used as a matching source. New full reconciliation is this workbook."),
    ]
    erow = 4
    for rec in source_rows:
        for cidx, v in enumerate(rec, 1):
            c = ws.cell(erow, cidx, v)
            c.font = FONT_BASE
            c.border = BORDER
            c.alignment = ALIGN_WRAP
            if cidx == 3:
                c.alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
            if cidx == 6:
                c.font = FONT_SMALL
        ws.row_dimensions[erow].height = 54
        erow += 1
    erow += 1
    section_title(ws, erow, "IDENTIFIER NORMALIZATION & MATCHING RULES", ncols)
    erow += 1
    rules = [
        "Account number (UL ID): digits only after trimming; non-numeric placeholder '—' treated as blank. Example: '35100000911'. Matching ignores spaces/dashes but never matches on a suffix or partial number.",
        "Old account (Loan/Lease/Housing Identification No.): uppercase; decimal '.0' removed; dash/em-dash treated as separators; each numeric segment stripped of leading zeroes and joined with '-', preserving letter suffixes. Examples: '103-201-00097' → '103-201-97'; '103-201-0097' → '103-201-97'; '102-201-00259(A)' → '102-201-259-A'. This aligns dash-formatted old accounts in CL-Mortgage with numeric/dash formats in other sources.",
        "Matching hierarchy per dashboard row: (1) ledger old account (unique), (2) ledger account number (if unique), (3) CL-Mortgage old account, (4) CL-Mortgage UL ID, (5) detailed CL old account, (6) PFIMS old account for sanction corroboration only. Where a UL ID is shared by multiple CL-Mortgage facilities (7 cases), old account and borrower name determine the selection.",
        "Name agreement is informational only (never used to force a match): Exact = normalized strings equal; Close variant = containment or similarity ≥ 0.82; Variant = similarity ≥ 0.55; Different (review) = below threshold. All 134 resolved rows passed identifier consistency checks (dashboard old/account = matched ledger/CL old/account).",
        "Sanction amount priority: (1) detailed CL return original Loan/Lease/Housing Amount; (2) current ledger Loan Limit (loan_Ac then Portfolio); (3) PFIMS amount disbursed in crore × 10,000,000. Rescheduled/Restructured Amount in detailed CL returns is shown separately because it can equal the current ledger Loan Limit after restructuring.",
    ]
    for rule in rules:
        write_bullet(ws, erow, "• " + rule, ncols, height=32)
        erow += 1
    erow += 1
    section_title(ws, erow, "DATA LIMITATIONS & CAVEATS", ncols)
    erow += 1
    caveats = [
        "CL-Mortgage lists 274 facilities, whereas the detailed classification returns contain 253 rows (CL-2..CL-7B, excluding total-only CL-6A/CL-6B). 14 dashboard rows are matched in CL-Mortgage and have no detailed CL row; 3 of these obtain sanction from Portfolio or PFIMS, while 11 have no sanction amount in the supplied files.",
        "Case_Status_November_2026_Consolidated.xlsx is a legal case register, not a loan ledger or sanction source. Case Amount (BDT) is a claim value and may relate to multiple old A/Cs in one combined case (e.g., old 627 is one of seven A/Cs listed for New Master Dyeing).",
        "The 5 unresolved dashboard accounts are absent from loan_Ac, Portfolio, all cl_rpt sheets and PFIMS: four are marked closed between Jul-26 and Sept-26 in the dashboard (Mrs. Nabin Chowdhury, Nahein Fathema, Tawhidul Anwar, Mohammad Saiful Islam) and one is a legacy 2012 write-off (New Master Daying, old 627, no UL account number). Assigning account numbers or sanction amounts for these would require archived/closed-loan records.",
        "Monthly dashboard cells containing text such as '🔒 Closed Aug-26' are non-numeric; they were treated as zero cash for that month and preserved in the 'Monthly Status Notes' column. The total column is used as the authoritative row cash amount and equals the sum of numeric monthly cells for every row.",
        "The source dashboard grand-total row shows 155,997,270 Taka while the sum of its 139 row totals is 155,997,269 Taka (+1 Taka difference, likely display/rounding in source). All reconciliation totals in this workbook use the row-level sum 155,997,269 Taka.",
        "Portfolio 30.10.2026.xls and PFIMS_30.06.2026_update format.xlsx are supplementary workspace extracts, not among the five named source files. They were used transparently to close ledger gaps and corroborate sanction amounts; all affected fields are labelled with their source in the main sheet.",
    ]
    for cav in caveats:
        write_bullet(ws, erow, "• " + cav, ncols, height=32)
        erow += 1
    ws.freeze_panes = "A4"

    # Sheet tab colors
    wb["Summary"].sheet_properties.tabColor = "1F3864"
    wb["Account_CashFlow_Resolved"].sheet_properties.tabColor = "2F5597"
    wb["Unmatched_Resolution"].sheet_properties.tabColor = "C00000"
    wb["Sanction_Reconciliation"].sheet_properties.tabColor = "BF9000"
    wb["Case_Status_Matches"].sheet_properties.tabColor = "548235"
    wb["Source_Profile"].sheet_properties.tabColor = "7F7F7F"

    wb.save(OUT)
    print("Saved", OUT)


# ---------------------------------------------------------------------------
# Build match indexes and resolve each dashboard row
# ---------------------------------------------------------------------------
def main():
    dash, dash_grand = load_dashboard()
    la = load_loan_like(LOAN, "Sheet1")
    port = load_loan_like(PORT, "Sheet1")
    clm = load_cl_mortgage()
    clo, cl_sheets_parsed = load_cl_other()
    pfims_a, pfims_b = load_pfims()
    cases = load_case_status()

    la_old = defaultdict(list)
    la_acct = defaultdict(list)
    for r in la:
        if r["old_key"]:
            la_old[r["old_key"]].append(r)
        if r["acct_key"]:
            la_acct[r["acct_key"]].append(r)

    port_old = defaultdict(list)
    port_acct = defaultdict(list)
    for r in port:
        if r["old_key"]:
            port_old[r["old_key"]].append(r)
        if r["acct_key"]:
            port_acct[r["acct_key"]].append(r)

    clm_old = defaultdict(list)
    clm_acct = defaultdict(list)
    for r in clm:
        if r["old_key"]:
            clm_old[r["old_key"]].append(r)
        if r["acct_key"]:
            clm_acct[r["acct_key"]].append(r)

    clo_old = defaultdict(list)
    for r in clo:
        if r["old_key"]:
            clo_old[r["old_key"]].append(r)

    pf_a_old = defaultdict(list)
    for r in pfims_a:
        if r["old_key"]:
            pf_a_old[r["old_key"]].append(r)
    pf_b_old = defaultdict(list)
    for r in pfims_b:
        if r["old_key"]:
            pf_b_old[r["old_key"]].append(r)

    case_by_token = defaultdict(list)
    for c in cases:
        for t in c["ac_tokens"]:
            case_by_token[t].append(c)

    print("Loaded dashboard", len(dash), "loan_Ac", len(la), "Portfolio", len(port),
          "CL-Mortgage", len(clm), "CL-other", len(clo), "PFIMS-A", len(pfims_a),
          "PFIMS-B", len(pfims_b), "Cases", len(cases))
    print("CL sheets parsed:", cl_sheets_parsed)

    # duplicate checks
    dup_la_old = {k: v for k, v in la_old.items() if len(v) > 1}
    dup_la_acct = {k: v for k, v in la_acct.items() if len(v) > 1}
    dup_port_old = {k: v for k, v in port_old.items() if len(v) > 1}
    dup_clm_old = {k: v for k, v in clm_old.items() if len(v) > 1}
    dup_clm_acct = {k: v for k, v in clm_acct.items() if len(v) > 1}
    dup_clo_old = {k: v for k, v in clo_old.items() if len(v) > 1}
    dup_pfa_old = {k: v for k, v in pf_a_old.items() if len(v) > 1}
    print("dup old keys loan_Ac", len(dup_la_old), "dup acct loan_Ac", len(dup_la_acct))
    print("dup old keys Portfolio", len(dup_port_old), "dup old CLM", len(dup_clm_old),
          "dup acct CLM", len(dup_clm_acct), "dup old CL-other", len(dup_clo_old),
          "dup old PFIMS-A", len(dup_pfa_old))

    # resolve
    resolved_rows = []
    unresolved_rows = []
    match_stats = defaultdict(int)
    for i, d in enumerate(dash, start=1):
        ak, ok, nm = d["acct_key"], d["old_key"], d["name"]
        ev = []  # evidence strings
        # ---- ledger: loan_Ac first, then Portfolio
        ledger = None
        ledger_src = ""
        la_match_type = ""
        if ok and ok in la_old:
            cand = pick_ledger(la_old[ok], nm)
            ledger = cand
            ledger_src = "loan_Ac"
            la_match_type = "Old Account"
            ev.append(f"loan_Ac old-account match (row {cand['row']})")
        elif ak and ak in la_acct:
            cands = la_acct[ak]
            cand = pick_ledger(cands, nm)
            ledger = cand
            ledger_src = "loan_Ac"
            la_match_type = "Account"
            ev.append(f"loan_Ac account match (row {cand['row']})")
        elif ok and ok in port_old:
            cand = pick_ledger(port_old[ok], nm)
            ledger = cand
            ledger_src = "Portfolio"
            la_match_type = "Old Account"
            ev.append(f"Portfolio old-account match (row {cand['row']})")
        elif ak and ak in port_acct:
            cand = pick_ledger(port_acct[ak], nm)
            ledger = cand
            ledger_src = "Portfolio"
            la_match_type = "Account"
            ev.append(f"Portfolio account match (row {cand['row']})")

        # ---- CL-Mortgage: prefer old key then account
        clm_rec = None
        clm_match_type = ""
        if ok and ok in clm_old:
            # prefer same old key; if multiple, pick best name
            cand = pick_ledger(clm_old[ok], nm)
            clm_rec = cand
            clm_match_type = "Old Account"
            ev.append(f"CL-Mortgage old-account match (row {cand['row']})")
        elif ak and ak in clm_acct:
            cands = clm_acct[ak]
            cand = pick_ledger(cands, nm)
            clm_rec = cand
            clm_match_type = "Account"
            ev.append(f"CL-Mortgage account match (row {cand['row']})")

        # ---- non-mortgage CL: match old key, prefer sheet referenced by CL-Mortgage
        clo_rec = None
        if ok and ok in clo_old:
            cands = clo_old[ok]
            if clm_rec and clm_rec.get("cl_sheet"):
                pref = [r for r in cands if r["sheet"] == clm_rec["cl_sheet"]]
                if pref:
                    cands = pref
            clo_rec = pick_ledger(cands, nm)
            ev.append(f"{clo_rec['sheet']} old-ID match (row {clo_rec['row']})")

        # ---- PFIMS supplementary
        pf_rec = None
        if ok and ok in pf_a_old:
            pf_rec = pick_ledger(pf_a_old[ok], nm)
            ev.append(f"PFIMS-1(A) old-ID match (row {pf_rec['row']})")
        elif ok and ok in pf_b_old:
            cand = pick_ledger(pf_b_old[ok], nm)
            pf_rec = {
                **cand,
                "total_paid": None,
                "outstanding": None,
                "cl_status": "",
            }
            ev.append(f"PFIMS-1(B) old-ID match (row {cand['row']})")

        # ---- case status
        case_hits = []
        if ok and ok in case_by_token:
            case_hits = case_by_token[ok]
            ev.append(f"Case_Status A/C token match ({len(case_hits)} case row(s))")

        is_resolved = bool(ledger or clm_rec or clo_rec)
        if is_resolved:
            match_stats["resolved"] += 1
        else:
            match_stats["unresolved"] += 1

        # Choose primary match name/account/old for resolved row
        primary_name = ""
        primary_acct = ""
        primary_old = ""
        primary_old_src = ""
        if ledger:
            primary_name = ledger["name"]
            primary_acct = ledger["acct_raw"]
            primary_old = ledger["old_raw"]
            primary_old_src = ledger_src
        elif clm_rec:
            primary_name = clm_rec["name"]
            primary_acct = clm_rec["acct_raw"]
            primary_old = clm_rec["old_raw"]
            primary_old_src = "CL-Mortgage"
        elif clo_rec:
            primary_name = clo_rec["name"]
            primary_old = clo_rec["old_raw"]
            primary_old_src = clo_rec["sheet"]

        # If ledger and CL-Mortgage both matched, reconcile display identifiers
        # prefer ledger's account/name for primary; old raw from ledger unless blank
        if ledger and not primary_acct:
            primary_acct = clm_rec["acct_raw"] if clm_rec else ""
        if not primary_old and clm_rec:
            primary_old = clm_rec["old_raw"]
        if not primary_name and clm_rec:
            primary_name = clm_rec["name"]
        if not primary_name and clo_rec:
            primary_name = clo_rec["name"]

        # name agreement across matched sources (against dashboard name)
        name_checks = []
        if ledger:
            name_checks.append(("ledger", ledger["name"]))
        if clm_rec:
            name_checks.append(("CL-Mortgage", clm_rec["name"]))
        if clo_rec:
            name_checks.append(("CL sheet", clo_rec["name"]))
        if pf_rec:
            name_checks.append(("PFIMS", pf_rec["name"]))
        if name_checks:
            # pick worst non-exact? better report primary agreement and note if any source disagrees
            primary_agreement = name_agreement(nm, name_checks[0][1])
            disagreements = [
                f"{src}: {name_agreement(nm, n)}" for src, n in name_checks[1:] if name_agreement(nm, n) not in ("Exact", "Close variant", "n/a")
            ]
            if disagreements and primary_agreement not in ("Exact", "Close variant", "n/a"):
                primary_agreement = "Different (review)"
        else:
            primary_agreement = "n/a"

        # Sanction: primary preference non-mortgage CL sheet sanction > loan_Ac/Portfolio limit > CL outstanding? > PFIMS
        cl_sanction = clo_rec["sanction"] if clo_rec else None
        cl_resched = clo_rec["resched"] if clo_rec else None
        ledger_limit = ledger["loan_limit"] if ledger else None
        ledger_disb = ledger["disbursed"] if ledger else None
        # For rows where ledger absent but Portfolio has record (already handled), still fill if loan_Ac exists separately
        # If ledger was Portfolio and loan_Ac also has row, pull loan_Ac values? Usually absent; keep.
        pf_disb = pf_rec["disbursed_bdt"] if pf_rec else None

        if cl_sanction is not None:
            sanction = cl_sanction
            sanction_src = f"{clo_rec['sheet']} – {clo_rec.get('sanction_label', 'Loan/Lease/Housing Amount')}"
            sanction_category = "CL return (original sanction)"
        elif ledger_limit is not None:
            sanction = ledger_limit
            sanction_src = f"{ledger_src} – Loan Limit"
            sanction_category = "Ledger (loan_Ac / Portfolio)"
        elif ledger_disb is not None:
            sanction = ledger_disb
            sanction_src = f"{ledger_src} – Disbursed Amt"
            sanction_category = "Ledger (loan_Ac / Portfolio)"
        elif pf_disb is not None:
            sanction = pf_disb
            sanction_src = "PFIMS-1(A) – Disbursed (crore × 10,000,000)"
            sanction_category = "PFIMS disbursement"
        else:
            sanction = None
            sanction_src = "Not available in provided files"
            sanction_category = "Not available"

        # Source row refs
        refs = []
        if ledger:
            refs.append(f"{ledger_src} {ledger['sheet']} row {ledger['row']}")
        if clm_rec:
            refs.append(f"CL-Mortgage row {clm_rec['row']}")
        if clo_rec:
            refs.append(f"{clo_rec['sheet']} row {clo_rec['row']}")
        if pf_rec:
            refs.append(f"{pf_rec['sheet']} row {pf_rec['row']}")
        if case_hits:
            refs.append("Case_Status row " + ", ".join(str(c["row"]) for c in case_hits))

        # match basis readable
        basis_parts = []
        if ledger:
            basis_parts.append(f"{ledger_src} ({la_match_type})")
        if clm_rec:
            basis_parts.append(f"CL-Mortgage ({clm_match_type})")
        if clo_rec:
            basis_parts.append(f"{clo_rec['sheet']} (Old ID)")
        if pf_rec:
            basis_parts.append(f"{pf_rec['sheet']} (Old ID)")
        match_basis = "; ".join(basis_parts) if basis_parts else "None"

        # resolution notes
        if is_resolved:
            notes_parts = []
            if ledger:
                notes_parts.append(f"Matched to {ledger_src} row {ledger['row']} by {la_match_type.lower()}")
            elif clm_rec:
                notes_parts.append(f"Matched to CL-Mortgage row {clm_rec['row']} by {clm_match_type.lower()}")
            elif clo_rec:
                notes_parts.append(f"Matched to {clo_rec['sheet']} row {clo_rec['row']} by old ID")
            if primary_agreement == "Different (review)":
                notes_parts.append("name differs between dashboard and source - review")
            elif primary_agreement == "Variant":
                notes_parts.append("name variant between dashboard and source")
            if not ledger and clm_rec:
                notes_parts.append("no loan_Ac/Portfolio ledger row; matched via CL-Mortgage")
            notes = "; ".join(notes_parts)
        else:
            notes = "No ledger/CL match on account number or old account; evidence reviewed"

        # case summary
        case_yes = "Yes" if case_hits else ""
        case_amount = sum((c["case_amount"] or 0) for c in case_hits) if case_hits else None
        case_desc = " | ".join(
            f"{c['case_number']} ({c['client_name']}): {c['case_status'][:120]}" for c in case_hits
        ) if case_hits else ""

        row_out = {
            "sl": i,
            "dash_row": d["dash_row"],
            "dash_name": nm,
            "old_raw": d["old_raw"],
            "acct_raw": d["acct_raw"],
            "old_key": ok,
            "acct_key": ak,
            "months": [d[m] for m in ("JUL-26", "AUG-26", "SEPT-26", "OCT-26", "NOV-26")],
            "total": d["total"],
            "month_notes": d["month_notes"],
            "status": "Resolved" if is_resolved else "Unresolved",
            "match_basis": match_basis,
            "resolved_name": primary_name,
            "resolved_acct": primary_acct,
            "resolved_old": primary_old,
            "name_agreement": primary_agreement,
            "sanction": sanction,
            "sanction_source": sanction_src,
            "sanction_category": sanction_category,
            "ledger_limit": ledger_limit,
            "ledger_disb": ledger_disb,
            "cl_sanction": cl_sanction,
            "cl_resched": cl_resched,
            "pfims_disb": pf_disb,
            "ledger_balance": ledger["current_balance"] if ledger else None,
            "ledger_cl": ledger["cl"] if ledger else "",
            "clm_outstanding": clm_rec["outstanding"] if clm_rec else None,
            "clm_cl": clm_rec["cl_status"] if clm_rec else "",
            "cl_sheet": (clm_rec["cl_sheet"] if clm_rec and clm_rec.get("cl_sheet") else (clo_rec["sheet"] if clo_rec else "")),
            "case_yes": case_yes,
            "case_amount": case_amount,
            "case_desc": case_desc,
            "case_hits": case_hits,
            "notes": notes,
            "refs": "; ".join(refs),
            # raw source objects for later sheets/debug
            "_ledger": ledger,
            "_ledger_src": ledger_src,
            "_la_match_type": la_match_type,
            "_clm": clm_rec,
            "_clm_match_type": clm_match_type,
            "_clo": clo_rec,
            "_pf": pf_rec,
            "_month_raw_notes": d["month_notes"],
        }
        if is_resolved:
            resolved_rows.append(row_out)
        else:
            unresolved_rows.append(row_out)

    # ---------------- diagnostics ----------------
    print("\nResolution:", match_stats)
    total_cash = sum(r["total"] for r in dash)
    res_cash = sum(r["total"] for r in resolved_rows)
    unres_cash = sum(r["total"] for r in unresolved_rows)
    print(f"Total cash {total_cash:,.0f}; resolved rows {len(resolved_rows)} cash {res_cash:,.0f}; "
          f"unresolved {len(unresolved_rows)} cash {unres_cash:,.0f}")
    print("Dashboard sum vs grand total:", total_cash, dash_grand[-1])
    print("\nUnresolved rows:")
    for r in unresolved_rows:
        print(" ", r["sl"], r["dash_name"], "|", r["old_raw"], "|", r["acct_raw"], "|", r["total"])
    print("\nName agreement among resolved rows:")
    from collections import Counter
    print(Counter(r["name_agreement"] for r in resolved_rows))
    print("\nDifferent (review) rows:")
    for r in resolved_rows:
        if r["name_agreement"] in ("Different (review)", "Variant"):
            print(" ", r["sl"], r["dash_name"], "=>", r["resolved_name"], "|", r["name_agreement"], "|", r["match_basis"])
    print("\nNo sanction among resolved rows:")
    for r in resolved_rows:
        if r["sanction"] is None:
            print(" ", r["sl"], r["dash_name"], r["old_raw"])
    print("\nSources counts (non-exclusive):")
    for key in ("ledger", "clm", "clo", "pf"):
        print(" ", key, sum(1 for r in resolved_rows + unresolved_rows if r["_" + key]))
    print("  case", sum(1 for r in resolved_rows + unresolved_rows if r["case_hits"]))
    print("\nResolved via what (non-exclusive):")
    print("  only ledger/no CL:", sum(1 for r in resolved_rows if r["_ledger"] and not r["_clm"] and not r["_clo"]))
    print("  ledger+CL:", sum(1 for r in resolved_rows if r["_ledger"] and (r["_clm"] or r["_clo"])))
    print("  CL only (no ledger):", sum(1 for r in resolved_rows if not r["_ledger"] and (r["_clm"] or r["_clo"])))
    print("  Pfims matched:", sum(1 for r in resolved_rows if r["_pf"]))
    print("  Case matched rows:", sum(1 for r in resolved_rows + unresolved_rows if r["case_hits"]))
    print("\nIdentifier consistency checks:")
    bad_la_old = []
    bad_la_acct = []
    bad_clm_old = []
    bad_clm_acct = []
    for r in resolved_rows + unresolved_rows:
        if r["_ledger"]:
            if r["old_key"] and r["_ledger"]["old_key"] != r["old_key"]:
                bad_la_old.append(r)
            if r["acct_key"] and r["_ledger"]["acct_key"] != r["acct_key"]:
                bad_la_acct.append(r)
        if r["_clm"]:
            if r["old_key"] and r["_clm"]["old_key"] != r["old_key"]:
                bad_clm_old.append(r)
            if r["acct_key"] and r["_clm"]["acct_key"] != r["acct_key"]:
                bad_clm_acct.append(r)
    print("  ledger old mismatch", len(bad_la_old), [(x["sl"], x["dash_name"], x["old_raw"], x["_ledger"]["old_raw"], x["_ledger"]["acct_raw"]) for x in bad_la_old])
    print("  ledger acct mismatch", len(bad_la_acct), [(x["sl"], x["dash_name"], x["acct_raw"], x["_ledger"]["acct_raw"], x["_ledger"]["old_raw"]) for x in bad_la_acct])
    print("  CLM old mismatch", len(bad_clm_old), [(x["sl"], x["dash_name"], x["old_raw"], x["_clm"]["old_raw"], x["_clm"]["acct_raw"]) for x in bad_clm_old])
    print("  CLM acct mismatch", len(bad_clm_acct), [(x["sl"], x["dash_name"], x["acct_raw"], x["_clm"]["acct_raw"], x["_clm"]["old_raw"]) for x in bad_clm_acct])
    print("\nNo sanction rows detail:")
    for r in resolved_rows + unresolved_rows:
        if r["sanction"] is None:
            print(" ", r["sl"], r["dash_name"], r["old_raw"], r["acct_raw"], "ledger:", bool(r["_ledger"]), "clm:", bool(r["_clm"]), "clo:", bool(r["_clo"]), "pf:", bool(r["_pf"]))
    print("\nIncremental match flow:")
    only_ledger = sum(1 for r in resolved_rows if r["_ledger"])
    only_clm_after_ledger = sum(1 for r in resolved_rows if not r["_ledger"] and r["_clm"])
    only_clo_after = sum(1 for r in resolved_rows if not r["_ledger"] and not r["_clm"] and r["_clo"])
    only_pf_after = sum(1 for r in resolved_rows if not r["_ledger"] and not r["_clm"] and not r["_clo"] and r["_pf"])
    print("  ledger:", only_ledger, "additional CLM:", only_clm_after_ledger, "additional CL-other:", only_clo_after, "additional PFIMS:", only_pf_after)
    print("  ledger sources:", Counter(r["_ledger_src"] for r in resolved_rows if r["_ledger"]))
    print("  ledger-only rows:", [(r["sl"], r["dash_name"], r["_ledger_src"], r["old_raw"], r["acct_raw"], r["total"]) for r in resolved_rows if r["_ledger"] and not r["_clm"] and not r["_clo"]])
    print("  close-variant rows:", [(r["sl"], r["dash_name"], r["resolved_name"], r["name_agreement"]) for r in resolved_rows if r["name_agreement"] == "Close variant"])
    print("  sanction sources:", Counter(r["sanction_source"] for r in resolved_rows))
    print("  PFIMS-only sanction rows:", [(r["sl"], r["dash_name"], r["sanction"]) for r in resolved_rows if r["sanction"] is not None and not r["cl_sanction"] and not r["ledger_limit"] and not r["ledger_disb"]])
    print("  case matched rows:", [(r["sl"], r["dash_name"], r["old_raw"], [(c["row"], c["client_name"], c["case_number"], c["case_amount"]) for c in r["case_hits"]]) for r in resolved_rows + unresolved_rows if r["case_hits"]])
    print("\nCLM matched rows without underlying CL detail by CL sheet:")
    from collections import Counter
    miss = [r for r in resolved_rows if r["_clm"] and not r["_clo"]]
    print(Counter(r["_clm"]["cl_sheet"] or "(blank)" for r in miss))
    for r in miss:
        print(" ", r["sl"], r["dash_name"], r["old_raw"], r["acct_raw"], r["total"], "sheet:", r["_clm"]["cl_sheet"], "CL status:", r["_clm"]["cl_status"], "outstanding:", r["_clm"]["outstanding"])

    write_workbook(
        resolved_rows, unresolved_rows, dash, dash_grand, la, port, clm, clo,
        cl_sheets_parsed, pfims_a, pfims_b, cases,
    )
    return


if __name__ == "__main__":
    main()
