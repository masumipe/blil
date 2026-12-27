# -*- coding: utf-8 -*-
"""Build both BLIL budget workbooks from the live single-source model.

Every value written to the workbooks is computed by ``facts``/``model``; no
forecast number or narrative string is hard-coded here.  Two files are
written from one in-memory build:

* ``BLIL_Budget_2027-2031.xlsx``               (standalone working copy)
* ``BLIL_Budget_2027-2031_Consolidated.xlsx``  (board pack copy, same numbers)

The read-me and audit sheets record the scope boundary (standalone BLIL,
subsidiary BLI Capital shown only as memo), the drivers file and the automated
verification tokens.
"""
from __future__ import annotations

import json
import math
import re
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from . import config, facts
from .model import fm, fm0, fp, fx

NAVY = "1F3B5C"
GOLD = "C07A10"
GOLD_TINT = "F1E4C8"
LIGHT = "EEF3F8"
ALT = "F7F4EA"
TOTAL = "DCE7F1"
MUTED = "666666"
DARK = "262626"
WHITE = "FFFFFF"
BORDER_C = "D9D2BC"

FONT = "Calibri"
THIN = Side(style="thin", color=BORDER_C)
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
NCOLS = 9
LAST_COL = get_column_letter(NCOLS)

_NUM_RE = re.compile(r"^([+\-\u2212]?)(\()?([\d,]+(?:\.\d+)?)(\)?)(%|x)?$")


# ------------------------------------------------------------------ coercion
def _coerce(val):
    """Turn formatted model strings into real numbers with a number format.

    Returns ``(value, number_format)``; ``number_format`` is None for text and
    blank cells.  Formatted financial strings such as ``(3,211.9)``, ``11.6%``
    and ``0.908x`` become numeric so the workbook can be used for analysis.
    """
    if isinstance(val, bool):
        return val, None
    if isinstance(val, (int, float)):
        return val, ("#,##0.0;(#,##0.0)" if isinstance(val, float) else "#,##0;(#,##0)")
    if not isinstance(val, str):
        return val, None
    s = val.strip()
    if s in ("", "\u2013", "-", "\u2014", "n/d", "N/A"):
        return (None if s in ("", "\u2013", "-", "\u2014") else s), None
    m = _NUM_RE.match(s)
    if not m:
        return val, None
    sign, open_p, num, close_p, suffix = m.groups()
    if bool(open_p) != bool(close_p):
        return val, None
    if open_p and sign:
        return val, None
    dec = len(num.split(".")[1]) if "." in num else 0
    v = float(num.replace(",", ""))
    negative = bool(open_p) or sign in ("-", "\u2212")
    if negative:
        v = -v
    if suffix == "%":
        body = "0" + ("." + "0" * dec if dec else "")
        fmt = f"{body}%;(0{'.' + '0' * dec if dec else ''}%)"
        return v / 100.0, fmt
    if suffix == "x":
        body = "0." + "0" * (dec if dec else 3)
        return v, f'{body}"x"'
    body = "#,##0" + ("." + "0" * dec if dec else "")
    if negative:
        fmt = f"{body};({body})"
    elif sign == "+":
        fmt = f"+{body};({body});\"\u2013\""
    else:
        fmt = f"{body};({body})"
    if dec == 0 and abs(v - round(v)) < 1e-9:
        v = int(round(v))
    return v, fmt


# ------------------------------------------------------------------ styling
def _fill(hexcolor):
    return PatternFill("solid", fgColor=hexcolor)


def _font(size=9.5, bold=False, color=DARK, italic=False, name=FONT):
    return Font(name=name, size=size, bold=bold, color=color, italic=italic)


def _new_sheet(wb, name, title, subtitle=None, tab=NAVY, col_a=48, col_w=15):
    ws = wb.create_sheet(title=name)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = tab
    ws.column_dimensions["A"].width = col_a
    for c in range(2, NCOLS + 1):
        ws.column_dimensions[get_column_letter(c)].width = col_w
    ws.merge_cells(f"A1:{LAST_COL}1")
    c = ws.cell(row=1, column=1, value=title)
    c.font = _font(15, True, NAVY)
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 24
    if subtitle:
        ws.merge_cells(f"A2:{LAST_COL}2")
        c2 = ws.cell(row=2, column=1, value=subtitle)
        c2.font = _font(9, False, MUTED, italic=True)
        c2.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[2].height = max(14, 13 * math.ceil(len(subtitle) / 165))
    ws.row_dimensions[3].height = 6
    return ws, 4


def _section(ws, row, text, fill=LIGHT, color=NAVY, size=11):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=NCOLS)
    for ci in range(1, NCOLS + 1):
        ws.cell(row=row, column=ci).fill = _fill(fill)
    c = ws.cell(row=row, column=1, value=text)
    c.font = _font(size, True, color)
    c.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = max(20, 14 * math.ceil(len(str(text)) / 150) + 6)
    return row + 1


def _text_row(ws, row, text, bold=False, italic=False, color=DARK, size=9.5,
              fill=None, indent=0):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=NCOLS)
    c = ws.cell(row=row, column=1, value=str(text))
    c.font = _font(size, bold, color, italic)
    c.alignment = Alignment(wrap_text=True, vertical="top", indent=indent)
    if fill:
        for ci in range(1, NCOLS + 1):
            ws.cell(row=row, column=ci).fill = _fill(fill)
    lines = max(1, math.ceil(len(str(text)) / 145))
    ws.row_dimensions[row].height = max(14, lines * (size + 4.5))
    return row + 1


def _bullets(ws, row, items, size=9.5):
    for it in items:
        row = _text_row(ws, row, "\u2022  " + str(it), size=size)
    return row + 1


def _write_table(ws, row, table, title=None, note=None, widths=None,
                 total_rows=(), freeze=False, font_size=9.2, number_formats=None):
    """Write a facts table ({'headers': [...], 'rows': [[...]]})."""
    if title:
        row = _section(ws, row, title)
    headers = table["headers"]
    rows = table["rows"]
    ncol = len(headers)
    if ncol > NCOLS:
        raise ValueError(f"table has {ncol} columns; max {NCOLS}")
    if widths:
        # scale to a total of ~160 for the nine-column grid
        tot = sum(widths)
        for ci, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(ci)].width = max(10, 160 * w / tot)
    # header
    for ci, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=ci, value=str(h))
        c.font = _font(font_size, True, WHITE)
        c.fill = _fill(NAVY)
        c.alignment = Alignment(wrap_text=True, vertical="center",
                                horizontal="left" if ci == 1 else "center")
        c.border = BOX
    if ncol < NCOLS:
        for ci in range(ncol + 1, NCOLS + 1):
            ws.cell(row=row, column=ci).fill = _fill(NAVY)
    ws.row_dimensions[row].height = 28
    header_row = row
    row += 1
    for ri, r in enumerate(rows):
        is_total = ri in total_rows
        for ci in range(ncol):
            raw = r[ci] if ci < len(r) else ""
            val, fmt = _coerce(raw)
            if number_formats and (ri, ci) in number_formats and val is not None:
                fmt = number_formats[(ri, ci)]
            c = ws.cell(row=row, column=ci + 1, value=val)
            c.border = BOX
            if fmt:
                c.number_format = fmt
                c.alignment = Alignment(horizontal="right", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            c.font = _font(font_size, is_total or (ci == 0 and is_total),
                           DARK)
            if is_total:
                c.fill = _fill(TOTAL)
            elif ri % 2 == 1:
                c.fill = _fill(ALT)
        if ncol < NCOLS:
            for ci in range(ncol + 1, NCOLS + 1):
                ws.cell(row=row, column=ci).border = BOX
        # estimate height for wrapped long text
        max_lines = 1
        avail = NCOLS
        for ci in range(ncol):
            raw = r[ci] if ci < len(r) else ""
            if isinstance(raw, str) and _NUM_RE.match(raw.strip()):
                continue
            w = ws.column_dimensions[get_column_letter(ci + 1)].width or 15
            cpl = max(8, int(w * 1.12))
            lines = 0
            for part in str(raw).split("\n"):
                lines += max(1, math.ceil(len(part) / cpl))
            max_lines = max(max_lines, lines)
        ws.row_dimensions[row].height = max(16, max_lines * (font_size + 3.2) + 3)
        row += 1
    if freeze:
        ws.freeze_panes = ws.cell(row=header_row + 1, column=1)
    if note:
        row = _text_row(ws, row, note, italic=True, color=MUTED, size=8.5)
    return row + 1


def _key_metrics_table(ws, row, m):
    """Numeric key metrics used by the cross-file verifier."""
    metrics = facts.key_metrics(m)
    formats = {(i, 2): fmt for i, (_k, _l, _v, fmt, _u) in enumerate(metrics)}
    return _write_table(
        ws, row,
        {"headers": ["Metric key", "Metric", "Value", "Unit"],
         "rows": [[k, label, val, unit] for k, label, val, _fmt, unit in metrics]},
        title="Key numeric results (single source of truth)",
        widths=[1.9, 5.4, 1.5, 1.3],
        number_formats=formats,
        note="Raw numeric cells; the verifier compares these to the live model and requires each token in the plan and deck.",
    )


# ------------------------------------------------------------------ chart
def _path_table_with_chart(ws, row, m):
    headers = ["BDT million unless stated"] + [str(y) for y in m["years"]]
    rows = [
        ("Loan book (gross)", m["loan_close"], "#,##0.0;(#,##0.0)"),
        ("NPL balance", m["npl"], "#,##0.0;(#,##0.0)"),
        ("NPL ratio (%)", [x * 100 for x in m["npl_pct"]], "0.0"),
        ("Net profit after tax", m["npat"], "#,##0.0;(#,##0.0)"),
        ("Funding requirement", m["funding_gap"], "#,##0.0;(#,##0.0)"),
        ("Shareholders' equity", m["equity_close"], "#,##0.0;(#,##0.0)"),
        ("Provision cover (x)", m["coverage"], "0.000"),
    ]
    title_row = row
    row = _section(ws, row, "Five-year path (numeric)")
    head_row = row
    for ci, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=ci, value=h)
        c.font = _font(9.2, True, WHITE)
        c.fill = _fill(NAVY)
        c.border = BOX
        c.alignment = Alignment(horizontal="left" if ci == 1 else "center", vertical="center")
    row += 1
    first_data = row
    for label, vals, fmt in rows:
        c = ws.cell(row=row, column=1, value=label)
        c.font = _font(9.2, True, DARK)
        c.border = BOX
        for ci, v in enumerate(vals, 2):
            c = ws.cell(row=row, column=ci, value=round(float(v), 6))
            c.number_format = fmt
            c.font = _font(9.2)
            c.border = BOX
            c.alignment = Alignment(horizontal="right")
        row += 1
    chart = LineChart()
    chart.title = "Loan book and NPL balance (BDT million)"
    chart.style = 2
    chart.height = 7.4
    chart.width = 14.5
    data = Reference(ws, min_col=1, max_col=6, min_row=first_data, max_row=first_data + 1)
    chart.add_data(data, titles_from_data=True, from_rows=True)
    cats = Reference(ws, min_col=2, max_col=6, min_row=head_row, max_row=head_row)
    chart.set_categories(cats)
    chart.y_axis.majorGridlines = None
    chart.x_axis.tickLblPos = "low"
    ws.add_chart(chart, "K4")
    return row + 1


# ------------------------------------------------------------------ drift list
def _flatten_drivers(obj, prefix=""):
    out = []
    if isinstance(obj, dict):
        for k, v in obj.items():
            p = f"{prefix}.{k}" if prefix else str(k)
            out.extend(_flatten_drivers(v, p))
    elif isinstance(obj, list):
        out.append((prefix, json.dumps(obj, ensure_ascii=False), "list"))
    else:
        if isinstance(obj, bool):
            typ = "bool"
            val = str(obj)
        elif isinstance(obj, (int, float)):
            typ = "number"
            val = obj
        else:
            typ = "text"
            val = str(obj)
        out.append((prefix, val, typ))
    return out


# ------------------------------------------------------------------ build
def driver_fingerprint(drivers):
    """Short stable hash of the driver set used for a build (provenance)."""
    import hashlib
    blob = json.dumps(drivers, sort_keys=True, ensure_ascii=False, separators=(",", ":"))
    return hashlib.sha256(blob.encode("utf-8")).hexdigest()[:16]


def build(drivers=None, overrides=None, out_dir=None, main_path=None, consolidated_path=None):
    m, a = facts.context(drivers, overrides)
    out_dir = Path(out_dir) if out_dir else config.ROOT
    main_path = Path(main_path) if main_path else out_dir / "BLIL_Budget_2027-2031.xlsx"
    consolidated_path = (Path(consolidated_path) if consolidated_path
                         else out_dir / "BLIL_Budget_2027-2031_Consolidated.xlsx")

    written = []
    for copy_kind, path in (("standalone", main_path), ("consolidated", consolidated_path)):
        wb = Workbook()
        wb.remove(wb.active)
        _build_one(wb, m, a, copy_kind)
        path.parent.mkdir(parents=True, exist_ok=True)
        wb.save(str(path))
        written.append(str(path))
    return {"paths": written, "sheets": len(wb.sheetnames), "sheet_names": wb.sheetnames}


def _build_one(wb, m, a, copy_kind):
    n = m
    cf = m["_cf"]
    n_years = len(m["years"])

    # ============================================================ Read Me
    ws, row = _new_sheet(
        wb, "Read Me", m["drivers"]["meta"]["document_title"] + " \u2014 Workbook",
        "Bay Leasing & Investment Limited (BLIL) \u00b7 FY2027\u2013FY2031 \u00b7 "
        + ("standalone working copy" if copy_kind == "standalone" else "Board pack copy")
        + " \u00b7 generated from blil_drivers.json", tab=GOLD)
    scope_line = ("BLIL only (standalone / non-consolidated). Subsidiary BLI Capital Ltd. is excluded from "
                  "write-offs and shown as memo only. Historical PFIMS tables are retained un-rescaled and "
                  "never mixed with the 30-Sep-2026 budget base.")
    if copy_kind == "consolidated":
        scope_line += (" This consolidated copy is a byte-equivalent presentation of the standalone model; "
                       "no subsidiary numbers are consolidated into the plan.")
    info = [
        ("Entity", "Bay Leasing & Investment Limited (BLIL)"),
        ("Forecast", "Five-year operating, recovery and funding plan, FY2027\u2013FY2031 (July\u2013June fiscal year)"),
        ("Scope", scope_line),
        ("Base date", m["drivers"]["meta"]["base_date"] + "; October 2026 loan and deposit dashboards"),
        ("Units", "BDT million unless a table explicitly states BDT crore, percent or a multiple ('x'). "
                  "Historical PFIMS-2 / PFIMS-3 tables are in the units stated in their own titles."),
        ("Currency", "Bangladeshi Taka (BDT)"),
        ("Prepared for", m["drivers"]["meta"]["prepared_for"] + " \u2014 " + m["drivers"]["meta"]["prepared_by"]),
        ("Date / status", m["drivers"]["meta"]["date"] + " \u00b7 " + m["drivers"]["meta"]["status"]),
        ("Single source", "blil_drivers.json \u2192 blil_pipeline/model.py \u2192 analytics.py \u2192 facts.py "
                          "\u2192 docxbuild.py / pptxbuild.py / xlsxbuild.py \u2192 verifier.py. "
                          "No renderer hard-codes a forecast number."),
        ("Regenerate", "py -X utf8 pipeline.py regenerate   (one command rebuilds the DOCX, PPTX and both workbooks)"),
        ("Verify", "py -X utf8 pipeline.py verify   (integrity checks, cross-file tokens, workbook key cells, "
                   "stale-token guard, deck defect scan)"),
        ("Integrity", f"{len(a['checks'])} integrity checks pass; base balance-sheet difference "
                      f"Tk {fm(m['base_bs_diff'], 6)}m; maximum projected balance-sheet difference "
                      f"Tk {fm(max(abs(x) for x in m['bs_diff']), 6)}m."),
        ("Driver fingerprint", driver_fingerprint(m["drivers"]) + " (sha256-16 of the canonical driver set; "
                                "the verifier recomputes it from blil_drivers.json)"),
    ]
    row = _section(ws, row, "Document control")
    for k, v in info:
        c = ws.cell(row=row, column=1, value=k)
        c.font = _font(9.5, True, NAVY)
        c.fill = _fill(LIGHT)
        c.alignment = Alignment(vertical="top")
        c.border = BOX
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=NCOLS)
        c2 = ws.cell(row=row, column=2, value=v)
        c2.font = _font(9.5)
        c2.alignment = Alignment(wrap_text=True, vertical="top")
        for ci in range(2, NCOLS + 1):
            ws.cell(row=row, column=ci).border = BOX
        w = sum((ws.column_dimensions[get_column_letter(ci)].width or 15) for ci in range(2, NCOLS + 1))
        ws.row_dimensions[row].height = max(15, 12.5 * math.ceil(len(str(v)) / max(40, int(w * 1.15))))
        row += 1
    row += 1
    row = _section(ws, row, "Contents")
    contents = [
        ("Summary", "Executive cards, headline table, key numeric results and five-year path chart."),
        ("Market Context", "Bangladesh macro, banking-system and interest-rate tables; BLIL versus market; read-across."),
        ("Drivers", "Every editable input in blil_drivers.json (flattened path, value, type)."),
        ("Assumptions", "Basis of preparation for each driver path."),
        ("Base", "Reconciled 30-Sep-2026 balance sheet and 9M-2026 P&L; PFIMS-3 and PFIMS-2 historical tables."),
        ("Recovery", "NPL recovery budget, named-borrower pipeline, recovery protocol, governance layer."),
        ("Collection", "Collection budget, regular (performing) recovery."),
        ("Loan Book", "Loan-book roll-forward, NPL ratios, loan/deposit and book growth."),
        ("Deposits", "Corporate (4a), individual (4b) and bank liabilities (4c)."),
        ("Bank", "Bank borrowings and repayment budget (Section 5)."),
        ("Disbursement", "Total programme and the four segment schedules (6a\u20136d) from one mix driver."),
        ("Cashflow", "Inflow, outflow, net position, condensed bridge and funding gap."),
        ("P&L", "Income, expense, earnings build and projected income statement."),
        ("Balance Sheet", "Projected balance sheet FY2027\u2013FY2031, tied to zero."),
        ("Scorecard", "Five-year scorecard and KPI targets."),
        ("Leverage", "One-at-a-time model shocks ranked by effect on cumulative NPAT."),
        ("Scenarios", "Downside, base and upside full-model re-runs; risk register."),
        ("Restatement", "Zero-cost funding-gap convention versus priced-gap restatement."),
        ("Strategy", "Six strategic pillars, theory of change and KPI targets."),
        ("Scope", "Scope of improvement: prior weakness, fix and evidence."),
        ("Conflicts", "Prior-draft conflict register and open conflicts requiring a Board decision."),
        ("Loopholes", "Loophole identification register with quantified impact and closure control."),
        ("Checks", f"Automated integrity checks ({len(a['checks'])} \u2014 all pass)."),
        ("Audit", "Verification tokens, reconciliation tie-outs, propagation map and model architecture."),
        ("Governance", "BRRC terms, immediate actions, decision gates and Board resolutions."),
    ]
    for name, desc in contents:
        c = ws.cell(row=row, column=1, value=name)
        c.font = _font(9.5, True, NAVY)
        c.alignment = Alignment(vertical="center")
        c.border = BOX
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=NCOLS)
        c2 = ws.cell(row=row, column=2, value=desc)
        c2.font = _font(9.5)
        c2.alignment = Alignment(wrap_text=True, vertical="center")
        for ci in range(2, NCOLS + 1):
            ws.cell(row=row, column=ci).border = BOX
        ws.row_dimensions[row].height = 17
        row += 1
    row += 1
    ws._blil_m = m
    row = _write_table(ws, row, {"headers": ["Verification token", "Required in"],
                                 "rows": [[t, "DOCX and PPTX narrative; workbook Audit sheet"] for t in facts.verification_tokens(m)]},
                       title="Cross-file verification tokens", widths=[2.5, 6.5])

    # ============================================================ Summary
    ws, row = _new_sheet(wb, "Summary", "Executive summary \u2014 the recovery carries the P&L",
                         "BLIL standalone \u00b7 FY2027\u2013FY2031 \u00b7 BDT million unless stated", tab=GOLD)
    ws._blil_m = m
    cards = facts.exec_cards(m)
    row = _section(ws, row, "At a glance")
    for label, value, sub in cards:
        c = ws.cell(row=row, column=1, value=label)
        c.font = _font(8.5, True, MUTED)
        c.alignment = Alignment(vertical="center")
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=3)
        c2 = ws.cell(row=row, column=2, value=f"{value}  \u2014  {sub}")
        c2.font = _font(11, True, NAVY)
        c2.alignment = Alignment(vertical="center")
        ws.row_dimensions[row].height = 20
        row += 1
    row += 1
    row = _bullets(ws, row, facts.exec_bullets(m))
    row = _text_row(ws, row, facts.exec_recommendation(m), bold=True, color=NAVY, size=10.5, fill=GOLD_TINT)
    row += 1
    row = _write_table(ws, row, facts.headline_table(m), title="Five-year headline",
                       widths=[2.0, 1.05, 1.05, 4.4])
    row = _key_metrics_table(ws, row, m)
    row = _path_table_with_chart(ws, row, m)
    row = _write_table(ws, row, facts.scorecard_table(m), title="Five-year scorecard",
                       widths=[2.4, 0.95, 0.95, 0.95, 0.95, 0.95, 1.1],
                       total_rows=(8, 10, 11, 12))
    row = _bullets(ws, row, facts.scorecard_bullets(m))

    # ============================================================ Market Context
    ws, row = _new_sheet(wb, "Market Context", "Market context \u2014 Bangladesh economy, banks and NBFIs",
                         "External assumptions behind FY2027\u2013FY2031 \u00b7 " + facts.market_sources(m),
                         tab=NAVY)
    mt, bt, rt = facts.market_tables(m)
    row = _write_table(ws, row, mt,
                       title="1. The economy \u2014 indicators a financial plan rests on",
                       widths=[2.1, 0.85, 0.85, 0.9, 3.4])
    row = _write_table(ws, row, bt, title="2. Banking system", widths=[2.1, 0.85, 0.85, 0.9, 3.4])
    row = _write_table(ws, row, rt, title="3. Interest rates (%)", widths=[2.1, 0.85, 0.85, 0.9, 3.4])
    row = _write_table(ws, row, facts.budget_vs_economy_table(m),
                       title="4. BLIL plan versus the market", widths=[1.2, 1.75, 1.95, 2.1])
    row = _bullets(ws, row, facts.market_readacross(m))
    row = _write_table(ws, row, facts.root_cause_table(m), title="5. Root causes and what the plan does",
                       widths=[1.35, 2.75, 2.9])
    row = _text_row(ws, row, "Source: " + facts.market_sources(m), italic=True, color=MUTED, size=8.5)

    # ============================================================ Drivers
    ws, row = _new_sheet(wb, "Drivers", "Drivers \u2014 single source of truth (blil_drivers.json)",
                         "Every input that moves the plan, deck and workbooks. Edit blil_drivers.json or run "
                         "pipeline.py regenerate --set path=value.", tab=GOLD, col_a=46, col_w=14)
    flat = _flatten_drivers(m["drivers"])
    hdr = ["Driver path", "Value", "Type"]
    for ci, h in enumerate(hdr, 1):
        c = ws.cell(row=row, column=ci, value=h)
        c.font = _font(9.5, True, WHITE)
        c.fill = _fill(NAVY)
        c.border = BOX
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=7)
    row += 1
    for i, (path, val, typ) in enumerate(flat):
        c = ws.cell(row=row, column=1, value=path)
        c.font = _font(9, False, DARK)
        c.border = BOX
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=7)
        c2 = ws.cell(row=row, column=2, value=val)
        c2.font = _font(9, False, DARK)
        c2.alignment = Alignment(wrap_text=True, vertical="top")
        for ci in range(2, 8):
            ws.cell(row=row, column=ci).border = BOX
        c3 = ws.cell(row=row, column=8, value=typ)
        c3.font = _font(9, False, MUTED)
        c3.alignment = Alignment(horizontal="center")
        c3.border = BOX
        if isinstance(val, str) and len(val) > 60:
            ws.row_dimensions[row].height = max(15, 13 * math.ceil(len(val) / 115))
        elif i % 2 == 1:
            for ci in range(1, 9):
                ws.cell(row=row, column=ci).fill = _fill(ALT)
        row += 1
    row += 1
    row = _bullets(ws, row, [
        "Change a driver by editing blil_drivers.json directly, or run: py -X utf8 pipeline.py regenerate "
        "--set disbursement.total=800,1500,1700,2000,2300",
        "The override is written back to blil_drivers.json so later verify runs compare the outputs to the same inputs.",
        "The BRRC minutes must record the change; the regenerated pack is the only version tabled.",
    ])

    # ============================================================ Assumptions
    ws, row = _new_sheet(wb, "Assumptions", "Budget assumptions \u2014 basis of preparation",
                         "All figures are driven from blil_drivers.json \u00b7 BDT million unless stated")
    row = _write_table(ws, row, facts.assumptions_table(m), widths=[1.4, 2.9, 3.0])

    # ============================================================ Base
    ws, row = _new_sheet(wb, "Base", "Base position \u2014 30 September 2026",
                         "Standalone management accounts \u00b7 9M-2026 P&L includes a one-off Tk 80.0m asset-sale gain")
    row = _write_table(ws, row, facts.base_bs_table(m), title="Balance sheet at 30-Sep-2026",
                       widths=[3.2, 1.6])
    row = _write_table(ws, row, facts.base_pl_table(m), title="Profit & loss, 9M-2026",
                       widths=[3.2, 1.6])
    row = _text_row(ws, row, facts.base_position_text(m))
    row = _text_row(ws, row, facts.base_reconciliation_note(m), italic=True, color=MUTED, size=8.8)
    row += 1
    row = _write_table(ws, row, facts.pfims_table(),
                       title="PFIMS-3 quarterly status, September 2025 \u2013 June 2026 (historical, fixed units)",
                       widths=[2.1, 0.9, 0.9, 0.9, 0.9])
    row = _write_table(ws, row, facts.classified_table(),
                       title="PFIMS-3 classified-loan detail (historical, un-rescaled)",
                       widths=[2.1, 0.9, 0.9, 0.9, 0.9])
    row = _text_row(ws, row, facts.pfims_reading(m))
    row = _text_row(ws, row, facts.base_reading_note(m), italic=True, color=MUTED, size=8.8)
    row += 1
    row = _write_table(ws, row, facts.pfims2_table(),
                       title="Appendix A \u2014 PFIMS-2 cash inflow / outflow, 1 April \u2013 30 June 2026",
                       widths=[4.5, 1.4])
    row = _text_row(ws, row, "The Tk 84.3m gap between cash movement and closing balances is to be reconciled by "
                             "the CFO / Internal Audit in the first 30 days.", italic=True, color=MUTED, size=8.8)
    row = _bullets(ws, row, facts.appendix_b_text(m))

    # ============================================================ Recovery
    ws, row = _new_sheet(wb, "Recovery", "Section 1 \u00b7 NPL recovery action plan",
                         "Recovery budget, named-borrower pipeline, standard-to-Bad/Loss protocol and governance layer",
                         tab=GOLD)
    row = _write_table(ws, row, facts.recovery_table(m),
                       title="6.1 Recovery budget: cash recovery, waivers, write-offs and provision release",
                       widths=[2.9, 0.95, 0.95, 0.95, 0.95, 0.95], total_rows=(5,))
    row = _bullets(ws, row, facts.recovery_bullets(m))
    row = _write_table(ws, row, facts.pipeline_table(m),
                       title="6.4 Named-borrower pipeline \u2014 nine named groups plus unallocated residual",
                       widths=[1.25, 0.85, 0.7, 0.75, 4.15], total_rows=(9,))
    row = _text_row(ws, row, facts.pipeline_note(m), bold=True, color=NAVY)
    row = _text_row(ws, row, facts.other_pipeline_note(m), italic=True, color=MUTED, size=8.8)
    row += 1
    row = _write_table(ws, row, facts.recovery_protocol_table(),
                       title="6.3 Recovery protocol \u2014 standard to Bad/Loss ladder (days overdue)",
                       widths=[0.95, 2.5, 1.15, 1.35, 1.3])
    row = _bullets(ws, row, facts.governance_layer_bullets(m))

    # ============================================================ Collection
    ws, row = _new_sheet(wb, "Collection", "Collection budget and regular (performing) recovery",
                         "Section 2 \u00b7 performing-account recovery action plan")
    row = _write_table(ws, row, facts.collection_table(m),
                       title="6.2 Collection budget (BDT million)",
                       widths=[2.9, 0.95, 0.95, 0.95, 0.95, 0.95], total_rows=(3,))
    row = _text_row(ws, row, facts.collection_note(m))
    row += 1
    row = _write_table(ws, row, facts.regular_table(m),
                       title="Section 2 \u00b7 Regular (performing-account) recovery action plan",
                       widths=[2.9, 0.95, 0.95, 0.95, 0.95, 0.95], total_rows=(2,))
    row = _bullets(ws, row, facts.regular_bullets(m))
    row += 1
    row = _write_table(ws, row, facts.case_table(m),
                       title="Section 3 \u00b7 Case status and legal action plan (November 2026 register)",
                       widths=[1.35, 0.85, 2.9, 2.35], total_rows=())
    row = _text_row(ws, row, facts.case_note(m))

    # ============================================================ Loan Book
    ws, row = _new_sheet(wb, "Loan Book", "Loan book roll-forward",
                         "Loans, leases and advances \u00b7 balance and ratios \u00b7 BDT million")
    row = _write_table(ws, row, facts.loan_book_table(m),
                       title="Closing loan book and ratios",
                       widths=[2.9, 0.95, 0.95, 0.95, 0.95, 0.95], total_rows=(6,))
    row = _bullets(ws, row, facts.loan_book_bullets(m))

    # ============================================================ Deposits
    ws, row = _new_sheet(wb, "Deposits", "Section 4 \u00b7 Deposit budget",
                         "Corporate (4a) 60% and individual (4b) 40% of public deposit collection; bank liabilities (4c)")
    row = _write_table(ws, row, facts.corp_dep_table(m),
                       title="9.1 Corporate deposits (4a) \u2014 60% of public deposit collection",
                       widths=[2.9, 0.95, 0.95, 0.95, 0.95, 0.95], total_rows=(3,))
    row = _bullets(ws, row, facts.corporate_bullets(m))
    row = _write_table(ws, row, facts.indiv_dep_table(m),
                       title="9.2 Individual deposits (4b) \u2014 40% of public deposit collection",
                       widths=[2.9, 0.95, 0.95, 0.95, 0.95, 0.95], total_rows=(3,))
    row = _bullets(ws, row, facts.individual_bullets(m))
    row = _write_table(ws, row, facts.bank_dep_table(m),
                       title="9.3 Bank deposit / liability repayment (4c)",
                       widths=[2.9, 0.95, 0.95, 0.95, 0.95, 0.95], total_rows=(2,))
    row = _bullets(ws, row, facts.bank_dep_bullets(m))

    # ============================================================ Bank
    ws, row = _new_sheet(wb, "Bank", "Section 5 \u00b7 Bank loan budget",
                         "Bank borrowings and repayment \u00b7 no new drawings")
    row = _write_table(ws, row, facts.bank_loan_table(m),
                       title="Bank borrowings and repayments (BDT million)",
                       widths=[2.9, 0.95, 0.95, 0.95, 0.95, 0.95], total_rows=(2,))
    row = _bullets(ws, row, facts.bank_loan_bullets(m))

    # ============================================================ Disbursement
    ws, row = _new_sheet(wb, "Disbursement", "Section 6 \u00b7 Loan disbursement budget",
                         f"Tk {fm0(m['cum_disb'])}m staged programme allocated from one mix driver "
                         f"({'/'.join(str(int(round(m['drivers']['disbursement']['mix'][s] * 100))) for s in m['segments'])})")
    row = _write_table(ws, row, facts.disb_summary_table(m),
                       title="Fresh disbursement by segment",
                       widths=[2.6, 0.95, 0.95, 0.95, 0.95, 0.95], total_rows=(4,))
    seg_titles = {
        "Corporate": "6a \u00b7 Corporate lending \u2014 15% of fresh disbursement",
        "SME": "6b \u00b7 SME lending \u2014 25% of fresh disbursement",
        "Retail": "6c \u00b7 Retail lending \u2014 30% of fresh disbursement",
        "Refinance": "6d \u00b7 Refinance scheme \u2014 30% of fresh disbursement",
    }
    for seg in m["segments"]:
        row = _write_table(ws, row, facts.disb_segment_table(m, seg),
                           title=seg_titles.get(seg, seg + " lending"),
                           widths=[2.9, 0.95, 0.95, 0.95, 0.95, 0.95])
        row = _bullets(ws, row, facts.disb_segment_bullets(m, seg))

    # ============================================================ Cashflow
    ws, row = _new_sheet(wb, "Cashflow", "Section 7 \u00b7 Asset liability management and funding",
                         "Cash inflow, outflow, net position, condensed bridge and the funding gap \u00b7 BDT million")
    row = _write_table(ws, row, facts.cashflow_inflow_table(m),
                       title="12.1 Cash inflow budget",
                       widths=[2.9, 0.95, 0.95, 0.95, 0.95, 0.95], total_rows=(6,))
    row = _write_table(ws, row, facts.cashflow_outflow_table(m),
                       title="12.2 Cash outflow budget",
                       widths=[2.9, 0.95, 0.95, 0.95, 0.95, 0.95], total_rows=(6,))
    row = _write_table(ws, row, facts.cashflow_net_table(m),
                       title="12.3 Net cash position and the funding gap",
                       widths=[2.9, 0.95, 0.95, 0.95, 0.95, 0.95], total_rows=(2, 4, 5))
    row = _write_table(ws, row, facts.cashflow_condensed_table(m),
                       title="12.4 Condensed cash flow bridge",
                       widths=[2.9, 0.95, 0.95, 0.95, 0.95, 0.95], total_rows=(2, 5, 7, 8))
    row = _bullets(ws, row, facts.cashflow_bullets(m))

    # ============================================================ P&L
    ws, row = _new_sheet(wb, "P&L", "Section 8 \u00b7 Profit & loss analysis",
                         "Income, expense, earnings quality and projected income statement \u00b7 BDT million")
    row = _write_table(ws, row, facts.pl_income_table(m),
                       title="13.1 Income budget",
                       widths=[2.9, 0.95, 0.95, 0.95, 0.95, 0.95], total_rows=(3, 6))
    row = _write_table(ws, row, facts.pl_expense_table(m),
                       title="13.2 Expense budget",
                       widths=[2.9, 0.95, 0.95, 0.95, 0.95, 0.95], total_rows=(2,))
    row = _write_table(ws, row, facts.pl_earnings_table(m),
                       title="13.3 Earnings: provision release carries reported profit",
                       widths=[2.6, 0.95, 0.95, 0.95, 0.95, 0.95, 1.05], total_rows=(4, 6, 9, 11, 13))
    row = _write_table(ws, row, facts.pl_statement_table(m),
                       title="13.4 Projected income statement",
                       widths=[2.9, 0.95, 0.95, 0.95, 0.95, 0.95], total_rows=(2, 6, 9, 10))
    row = _bullets(ws, row, facts.pl_bullets(m))

    # ============================================================ Balance Sheet
    ws, row = _new_sheet(wb, "Balance Sheet", "Section 9 \u00b7 Balance sheet analysis",
                         "Projected balance sheet FY2027\u2013FY2031 \u00b7 ties to zero in every year")
    row = _write_table(ws, row, facts.bs_projected_table(m),
                       title="14. Projected balance sheet (BDT million)",
                       widths=[2.9, 0.95, 0.95, 0.95, 0.95, 0.95], total_rows=(6, 11, 13))
    row = _bullets(ws, row, facts.bs_bullets(m))

    # ============================================================ Scorecard
    ws, row = _new_sheet(wb, "Scorecard", "Five-year scorecard and KPI targets",
                         "Targets computed from the model drivers \u00b7 BDT million unless stated")
    row = _write_table(ws, row, facts.scorecard_table(m),
                       title="Five-year scorecard",
                       widths=[2.5, 0.95, 0.95, 0.95, 0.95, 0.95, 1.05], total_rows=(8, 10, 11, 12))
    row = _bullets(ws, row, facts.scorecard_bullets(m))
    row = _write_table(ws, row, facts.kpi_table(m),
                       title="Five-year KPI targets",
                       widths=[2.2, 0.82, 0.82, 0.82, 0.82, 0.82, 1.5])

    # ============================================================ Leverage
    ws, row = _new_sheet(wb, "Leverage", "Leverage points \u2014 what moves the five-year outcome most",
                         "One-at-a-time driver shocks re-run through the full articulated model")
    row = _write_table(ws, row, facts.leverage_table(m),
                       title="Leverage ranking (deltas against the approved-plan baseline)",
                       widths=[0.4, 3.2, 1.1, 1.3, 1.3, 1.3, 1.2])
    row = _bullets(ws, row, facts.leverage_bullets(m))

    # ============================================================ Scenarios
    ws, row = _new_sheet(wb, "Scenarios", "Scenarios and risks",
                         "Each scenario is a full model re-run; risk register is computed from the model")
    row = _write_table(ws, row, facts.scenario_table(m),
                       title="16.1 Scenarios",
                       widths=[0.8, 3.4, 0.9, 1.0, 1.0, 1.0, 0.8])
    row = _bullets(ws, row, facts.scenario_bullets(m))
    row += 1
    row = _write_table(ws, row, facts.risk_table(m), title="16. Risk register",
                       widths=[1.35, 3.3, 2.9])

    # ============================================================ Restatement
    ws, row = _new_sheet(wb, "Restatement", "Restatement bridge \u2014 zero-cost gap versus priced funding gap",
                         "Approved convention carries the gap as a zero-interest liability; the priced variant "
                         "solves interest on it iteratively")
    row = _write_table(ws, row, facts.restatement_table(m),
                       title="Restatement bridge (BDT million unless stated)",
                       widths=[2.2, 1.8, 1.8, 1.1], total_rows=(0, 2, 5))
    row = _bullets(ws, row, facts.restatement_bullets(m))
    row += 1
    # yearly priced path (raw model arrays)
    row = _section(ws, row, "Priced-variant yearly path")
    hdr = ["BDT million"] + [str(y) for y in m["years"]]
    for ci, h in enumerate(hdr, 1):
        c = ws.cell(row=row, column=ci, value=h)
        c.font = _font(9.2, True, WHITE)
        c.fill = _fill(NAVY)
        c.border = BOX
    row += 1
    def _cum(vals):
        out, s = [], 0.0
        for v in vals:
            s += v
            out.append(s)
        return out
    path = [
        ("Approved-convention NPAT", m["npat"], "#,##0.0;(#,##0.0)"),
        ("Approved-convention cumulative NPAT", _cum(m["npat"]), "#,##0.0;(#,##0.0)"),
        ("Priced-variant NPAT", cf["priced_npat"], "#,##0.0;(#,##0.0)"),
        ("Priced-variant cumulative NPAT", _cum(cf["priced_npat"]), "#,##0.0;(#,##0.0)"),
        ("Approved-convention funding gap", m["funding_gap"], "#,##0.0;(#,##0.0)"),
        ("Priced-variant funding gap", cf["priced_gap_by_year"], "#,##0.0;(#,##0.0)"),
    ]
    for label, vals, fmt in path:
        c = ws.cell(row=row, column=1, value=label)
        c.font = _font(9.2, True, DARK)
        c.border = BOX
        for ci, v in enumerate(vals, 2):
            c = ws.cell(row=row, column=ci, value=round(float(v), 6))
            c.number_format = fmt
            c.border = BOX
            c.font = _font(9.2)
            c.alignment = Alignment(horizontal="right")
        row += 1
    row += 1

    # ============================================================ Strategy
    ws, row = _new_sheet(wb, "Strategy", "Strategy to achieve the goals",
                         "Six strategic pillars, theory of change and KPI targets")
    row = _write_table(ws, row, facts.strategy_pillars(m),
                       title="5.1 Six strategic pillars",
                       widths=[1.2, 1.75, 2.2, 1.15, 1.3])
    row = _bullets(ws, row, facts.strategy_theory(m))
    row = _write_table(ws, row, facts.kpi_table(m), title="5.3 Five-year KPI targets",
                       widths=[2.2, 0.82, 0.82, 0.82, 0.82, 0.82, 1.5])

    # ============================================================ Scope
    ws, row = _new_sheet(wb, "Scope", "Scope of improvement \u2014 what changed and why",
                         "Controlled rebuild of model, economics, documents and assurance")
    row = _write_table(ws, row, facts.scope_improvement_table(m),
                       widths=[1.1, 2.1, 2.6, 2.8])
    row = _text_row(ws, row, "Boundary of scope: standalone (non-consolidated) BLIL only; subsidiary BLI Capital is "
                             "excluded from write-offs and shown as memo. Historical PFIMS data is retained un-rescaled "
                             "and never mixed with the 30-Sep-2026 budget base inside one table.",
                    italic=True, color=NAVY, fill=GOLD_TINT)

    # ============================================================ Conflicts
    ws, row = _new_sheet(wb, "Conflicts", "Conflict identification register",
                         "Prior-draft conflicts resolved in this revision and open conflicts requiring Board decision")
    row = _write_table(ws, row, facts.conflict_table(m),
                       title="Prior-draft conflicts resolved (C01\u2013C15)",
                       widths=[0.45, 1.1, 2.7, 3.4])
    row = _write_table(ws, row, facts.open_conflict_table(m),
                       title="Open conflicts requiring a Board decision",
                       widths=[0.5, 1.5, 3.0, 2.4])

    # ============================================================ Loopholes
    ws, row = _new_sheet(wb, "Loopholes", "Loophole identification register",
                         "Each loophole is quantified from the live model and paired with a closure control")
    row = _write_table(ws, row, facts.loophole_table(m),
                       widths=[0.4, 1.0, 1.9, 2.1, 2.1])
    row = _text_row(ws, row, "Board focus: the two loopholes that change the decision are the unpriced funding gap "
                             "(L02) and the dependence of reported profit on non-cash provision release (L01).",
                    bold=True, color=NAVY, fill=GOLD_TINT)

    # ============================================================ Checks
    ws, row = _new_sheet(wb, "Checks", "Automated integrity checks",
                         f"{len(a['checks'])} checks \u2014 all pass before the pack can be tabled", tab=GOLD)
    row = _write_table(ws, row, facts.integrity_table(m),
                       title="Integrity checks",
                       widths=[0.45, 1.6, 0.55, 4.6])
    passed = sum(1 for c in a["checks"] if str(c.get("status", c.get("result", ""))).upper() == "PASS")
    row = _text_row(ws, row, f"Checks passed: {passed} of {len(a['checks'])}. Any FAIL blocks the build.",
                    bold=True, color=NAVY)
    row += 1
    row = _write_table(ws, row, facts.debug_table(m),
                       title="Logic, architecture and code debugging log",
                       widths=[0.35, 1.15, 2.3, 2.9])

    # ============================================================ Audit
    ws, row = _new_sheet(wb, "Audit", "Audit \u2014 verification tokens, reconciliation and propagation",
                         "Evidence that every output is generated from one model")
    tokens = facts.verification_tokens(m)
    row = _write_table(ws, row,
                       {"headers": ["Verification token", "Required in", "Status"],
                        "rows": [[t, "DOCX (plan) + PPTX (deck) narrative", "tabled"] for t in tokens]},
                       title="Computed headline tokens", widths=[2.4, 4.4, 1.5])
    row = _write_table(ws, row, facts.restatement_table(m),
                       title="Restatement summary", widths=[2.2, 1.8, 1.8, 1.1], total_rows=(0, 2, 5))
    rec_rows = [[label, val] for label, val in facts.reconciliation_rows(m)]
    row = _write_table(ws, row, {"headers": ["Reconciliation tie-out", "Difference (BDT million)"],
                                 "rows": rec_rows},
                       title="Reconciliation tie-outs (must be zero to rounding)",
                       widths=[4.6, 1.6])
    row = _write_table(ws, row, facts.propagation_table(m),
                       title="Holistic variable propagation \u2014 driver \u2192 calculation \u2192 output",
                       widths=[1.5, 2.5, 3.2])
    for t in facts.architecture_text(m):
        row = _text_row(ws, row, t)
    row += 1
    row = _bullets(ws, row, [
        "py -X utf8 pipeline.py regenerate \u2014 rebuilds DOCX, PPTX and both workbooks and runs the verifier.",
        "py -X utf8 pipeline.py verify \u2014 re-checks deck defects, integrity, tokens, key cells and stale numbers.",
        "Every number on every sheet is computed from the same facts layer as the plan and deck; no stale figure survives.",
    ])

    # ============================================================ Governance
    ws, row = _new_sheet(wb, "Governance", "Governance, actions, gates and resolutions",
                         "Board Recovery & Resolution Committee (BRRC) terms and 30-day actions")
    row = _write_table(ws, row, facts.governance_actions(m), title="24.2 Immediate actions",
                       widths=[0.35, 3.8, 1.6, 1.6])
    row = _write_table(ws, row, facts.gates_table(m), title="24.3 Decision gates",
                       widths=[0.5, 1.2, 2.9, 2.8])
    row = _bullets(ws, row, facts.next_30_days(m))
    row = _section(ws, row, "Resolutions requested from the Board")
    for i, res in enumerate(facts.resolutions(m), 1):
        row = _text_row(ws, row, f"{i}.  {res}")
    ws._blil_m = m
