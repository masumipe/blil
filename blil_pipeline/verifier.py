# -*- coding: utf-8 -*-
"""Cross-file verifier for the BLIL Board pack.

Checks, against the live single-source model:
  * the DOCX, PPTX and both workbooks exist and carry every required section;
  * the 16 model integrity checks all pass;
  * the deck defect scanner and section-label rules are clean;
  * headline computed tokens appear in the DOCX and PPTX and in the workbook;
  * the Summary key-metric cells in both workbooks equal the live model;
  * the workbook driver fingerprint matches blil_drivers.json;
  * retired/stale numbers are blocked from narrative unless explicitly
    qualified as prior-draft references;
  * no placeholder text survives.
"""
from __future__ import annotations

import re
from pathlib import Path

import openpyxl
from docx import Document
from pptx import Presentation

from . import config, deckops, facts, infographics, readmedoc
from . import xlsxbuild

REQUIRED_DOCX_PHRASES = [
    "Executive Summary", "Scope of improvement", "Strategy to achieve the goals",
    "Loophole identification register", "Conflict identification register",
    "Leverage points", "Holistic variable propagation", "Restatement bridge",
    "Risks and sensitivities", "Budget assumptions", "Five-year scorecard",
    "Appendix A", "Appendix B",
]
EXCLUDED_DOCX_PHRASE = "logic, architecture and code debugging log"
FORBIDDEN_DOCX_PATTERNS = [
    r"\bblil_drivers\.json\b", r"\bblil_pipeline\b", r"\bpipeline\.py\b",
    r"\bpy\s+-X\b", r"\b\w+\.py\b", r"\bregenerat\w*", r"\bverifier\b",
    r"\brenderer\w*", r"\bfacts layer\b", r"\bworkbook\w*", r"\bdeck\b",
    r"\bdocx\b", r"\bpptx\b", r"\bjson\b", r"\bcli\b", r"\bdebug\w*",
    r"\barchitecture\b", r"\bdriver\w*", r"\bsingle[- ]source\b",
    r"\bsingle source of truth\b", r"\blive model\b", r"\bintegrity check\w*",
    r"\bhard-coded\b", r"\btoken\w*", r"\beditable\b",
]

REQUIRED_DECK_PHRASES = [
    "SCOPE OF IMPROVEMENT", "STRATEGY TO ACHIEVE THE GOALS", "LOOPHOLE",
    "CONFLICT", "DEBUG", "LEVERAGE POINTS", "VARIABLE PROPAGATION",
    "RESTATEMENT BRIDGE", "BASE POSITION", "PROJECTED BALANCE SHEET",
    "BUDGET ASSUMPTIONS", "SCENARIOS",
]

REQUIRED_SHEETS = [
    "Read Me", "Summary", "Market Context", "Drivers", "Assumptions", "Base",
    "Recovery", "Collection", "Loan Book", "Deposits", "Bank", "Disbursement",
    "Cashflow", "P&L", "Balance Sheet", "Scorecard", "Leverage", "Scenarios",
    "Restatement", "Strategy", "Scope", "Conflicts", "Loopholes", "Checks",
    "Audit", "Governance",
]

RETIRED_TOKENS = [
    "2,012", "1,680", "1,857", "1,368", "0.88x", "2,336", "9,750", "1,274",
    "82.5", "82.6",
]
RETIRED_PATTERNS = [r"\bten named\b", r"\b10 named\b"]

_QUALIFIER_RE = re.compile(
    r"(prior|legacy|draft|superseded|claimed|quoted|old |previous|earlier|retired|"
    r"replaced|showed|said|was |were |instead of|mismatch|different places|"
    r"corrected|stale|no longer|obsolete|deprecated|not tied|not carried)",
    re.IGNORECASE)

PLACEHOLDERS = ["TODO", "TBD", "LOREM IPSUM", "PLACEHOLDER", "[INSERT", "XXX"]


# ------------------------------------------------------------------ extraction
def _docx_units(path):
    doc = Document(str(path))
    paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    rows = []
    for t in doc.tables:
        for r in t.rows:
            txt = " | ".join(c.text.strip() for c in r.cells if c.text.strip())
            if txt:
                rows.append(txt)
    headings = [p.text.strip() for p in doc.paragraphs
                if p.style and p.style.name.startswith("Heading 1") and p.text.strip()]
    return {"paras": paras, "rows": rows, "headings": headings,
            "text": "\n".join(paras + rows), "tables": len(doc.tables),
            "images": len(doc.inline_shapes)}


def _pptx_units(path):
    prs = Presentation(str(path))
    units = []
    slide_texts = []
    notes_list = []
    missing_notes = []
    for idx, slide in enumerate(prs.slides, 1):
        stext = []
        for sh in slide.shapes:
            if sh.has_text_frame and sh.text_frame.text.strip():
                t = sh.text_frame.text.strip()
                units.append((f"slide {idx} shape", t))
                stext.append(t)
            if getattr(sh, "has_table", False) and sh.has_table:
                for ri, row in enumerate(sh.table.rows):
                    txt = " | ".join(c.text.strip() for c in row.cells if c.text.strip())
                    if txt:
                        units.append((f"slide {idx} table row", txt))
                        stext.append(txt)
            if getattr(sh, "has_chart", False) and sh.has_chart:
                try:
                    tt = sh.chart.chart_title.text_frame.text
                    if tt.strip():
                        stext.append(tt.strip())
                except Exception:
                    pass
        slide_texts.append("\n".join(stext))
        note = ""
        if slide.has_notes_slide:
            note = slide.notes_slide.notes_text_frame.text.strip()
        if note:
            notes_list.append(note)
            units.append((f"slide {idx} notes", note))
        else:
            missing_notes.append(idx)
    return {"prs": prs, "units": units, "slide_texts": slide_texts,
            "text": "\n".join(slide_texts), "all_text": "\n".join(slide_texts + notes_list),
            "missing_notes": missing_notes, "notes_text": "\n".join(notes_list)}


def _xlsx_units(path):
    wb = openpyxl.load_workbook(str(path), data_only=True)
    units = []
    values = []
    string_cells = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            row_vals = []
            for c in row:
                v = c.value
                if v is None:
                    continue
                sv = str(v)
                values.append(sv)
                row_vals.append(sv)
                if isinstance(v, str):
                    string_cells.append((ws.title, c.coordinate, v))
            if row_vals:
                units.append((f"{ws.title} row", " | ".join(row_vals)))
    return {"wb": wb, "units": units, "text": "\n".join(values),
            "string_cells": string_cells, "sheetnames": list(wb.sheetnames)}


def _md_units(path):
    lines = Path(path).read_text(encoding="utf-8").splitlines()
    return [("analysis line", ln) for ln in lines if ln.strip()]


# ------------------------------------------------------------------ helpers
def _stale_hits(units):
    hits = []
    for loc, text in units:
        if _QUALIFIER_RE.search(text):
            continue
        for tok in RETIRED_TOKENS:
            pat = r"(?<![\d.,])" + re.escape(tok) + r"(?![\d,])"
            if re.search(pat, text):
                hits.append((loc, tok, text[:120]))
        for pat in RETIRED_PATTERNS:
            if re.search(pat, text, re.IGNORECASE):
                hits.append((loc, pat, text[:120]))
    return hits


def _key_cells(wb):
    """Read key metric numeric cells from the Summary sheet."""
    ws = wb["Summary"]
    out = {}
    header_row = None
    for r in range(1, ws.max_row + 1):
        if ws.cell(row=r, column=1).value == "Metric key" and ws.cell(row=r, column=3).value == "Value":
            header_row = r
            break
    if header_row is None:
        return out
    r = header_row + 1
    while r <= ws.max_row:
        k = ws.cell(row=r, column=1).value
        if k is None or not isinstance(k, str):
            break
        out[k] = ws.cell(row=r, column=3).value
        r += 1
    return out


def _fingerprint_cell(wb):
    ws = wb["Read Me"]
    for r in range(1, ws.max_row + 1):
        if ws.cell(row=r, column=1).value == "Driver fingerprint":
            v = ws.cell(row=r, column=2).value
            if v:
                return str(v).split(" ")[0].strip()
    return None


# ------------------------------------------------------------------ main
def verify(verbose=True, drivers=None, overrides=None):
    m, a = facts.context(drivers, overrides)
    results = []

    def add(name, ok, detail=""):
        results.append({"name": name, "ok": bool(ok), "detail": detail})

    plan = config.PLAN
    deck = config.DECK
    wb_main = config.WORKBOOK_MAIN
    wb_cons = config.WORKBOOK
    files = [("DOCX plan", plan), ("PPTX deck", deck),
             ("Workbook (standalone)", wb_main), ("Workbook (consolidated)", wb_cons)]
    missing = [str(p) for _n, p in files if not Path(p).exists()]
    add("Required output files exist", not missing,
        "all four present" if not missing else "missing: " + ", ".join(missing))
    if missing:
        return _finish(results, verbose)

    # ---- integrity checks
    failed = [c["name"] for c in a["checks"] if not c.get("passed")]
    add("Model integrity checks", not failed and a.get("all_checks_pass", True),
        f"{len(a['checks']) - len(failed)}/{len(a['checks'])} pass"
        + ("" if not failed else "; failed: " + ", ".join(failed)))

    # ---- extract
    docx = _docx_units(plan)
    pptx = _pptx_units(deck)
    xl_main = _xlsx_units(wb_main)
    xl_cons = _xlsx_units(wb_cons)

    # ---- DOCX structure
    missing_phr = [p for p in REQUIRED_DOCX_PHRASES if p.lower() not in docx["text"].lower()]
    ok = (not missing_phr) and len(docx["headings"]) >= 20 and docx["tables"] >= 40
    add("DOCX structure and required sections", ok,
        f"{len(docx['headings'])} H1 headings, {docx['tables']} tables"
        + ("" if not missing_phr else "; missing: " + ", ".join(missing_phr)))

    # ---- debug log and developer/application instructions kept out of the Board plan
    leak = EXCLUDED_DOCX_PHRASE in docx["text"].lower()
    add("DOCX excludes developer debug log section", not leak,
        "not present in the action plan" if not leak
        else "found removed debug-log heading in DOCX")
    instruction_hits = sorted({
        hit.group(0)
        for pat in FORBIDDEN_DOCX_PATTERNS
        for hit in re.finditer(pat, docx["text"], re.IGNORECASE)
    })
    add("DOCX excludes developer/application instructions", not instruction_hits,
        "no developer or application instructions in the action plan"
        if not instruction_hits
        else "found: " + ", ".join(instruction_hits[:8]))

    # ---- embedded Board infographics and captions
    captions = docx["text"].count("Exhibit ")
    need = infographics.EXHIBIT_COUNT
    add("DOCX embeds Board infographics and captions",
        docx["images"] >= need and captions >= need,
        f"{docx['images']} embedded exhibits, {captions} captions"
        if docx["images"] >= need and captions >= need
        else f"expected {need}; found {docx['images']} images and {captions} captions")

    # ---- PPTX structure
    defects = deckops.scan_defects(prs=pptx["prs"])
    add("Deck defect scan (duplicates, page boxes, stale labels)", not defects,
        "no defects" if not defects else f"{len(defects)} defects: {defects[:3]}")
    rows = deckops.section_map(prs=pptx["prs"])
    n_slides = len(rows)
    missing_sec = [i for i, _nt, sec, _t in rows if 7 <= i <= n_slides - 1 and not sec]
    add("Deck SECTION labels on content slides", not missing_sec,
        f"slides 7-{n_slides - 1} labelled" if not missing_sec else f"missing on {missing_sec}")
    up = pptx["text"].upper()
    missing_deck = [p for p in REQUIRED_DECK_PHRASES if p not in up]
    ok = (not pptx["missing_notes"]) and not missing_deck and n_slides >= 40
    add("Deck structure, required sections and speaker notes", ok,
        f"{n_slides} slides, notes on all"
        + ("" if not pptx["missing_notes"] else f"; notes missing: {pptx['missing_notes']}")
        + ("" if not missing_deck else "; missing: " + ", ".join(missing_deck)))

    # ---- workbook structure
    bad_sheets = []
    for nm, xl in (("standalone", xl_main), ("consolidated", xl_cons)):
        miss = [s for s in REQUIRED_SHEETS if s not in xl["sheetnames"]]
        if miss:
            bad_sheets.append(f"{nm}: {miss}")
    same_sheets = xl_main["sheetnames"] == xl_cons["sheetnames"]
    ok = not bad_sheets and same_sheets
    add("Workbook sheet structure (both copies)", ok,
        f"{len(xl_main['sheetnames'])} sheets" + ("" if ok else "; " + "; ".join(bad_sheets)
                                                   + ("" if same_sheets else "; sheet lists differ")))

    # ---- workbook key cells vs model
    metrics = facts.key_metrics(m)
    km_fail = []
    for nm, xl in (("standalone", xl_main), ("consolidated", xl_cons)):
        cells = _key_cells(xl["wb"])
        for key, label, val, _fmt, unit in metrics:
            got = cells.get(key)
            if not isinstance(got, (int, float)):
                km_fail.append(f"{nm}:{key} missing/non-numeric ({got!r})")
                continue
            tol = 0.051 if unit != "x" else 0.00051
            if abs(float(got) - float(val)) > tol:
                km_fail.append(f"{nm}:{key} got {got} expected {val:.4f}")
    add("Workbook Summary key cells match the live model", not km_fail,
        f"{len(metrics)} metrics x 2 workbooks match" if not km_fail else "; ".join(km_fail[:5]))

    # ---- driver fingerprint
    fp = xlsxbuild.driver_fingerprint(m["drivers"])
    fp_fail = []
    for nm, xl in (("standalone", xl_main), ("consolidated", xl_cons)):
        got = _fingerprint_cell(xl["wb"])
        if got != fp:
            fp_fail.append(f"{nm} has {got!r}")
    add("Workbook provenance fingerprint matches blil_drivers.json", not fp_fail,
        f"fingerprint {fp}" if not fp_fail else f"expected {fp}; " + "; ".join(fp_fail))

    # ---- cross-file tokens
    tokens = facts.verification_tokens(m)
    miss_docx = [t for t in tokens if t not in docx["text"]]
    miss_pptx = [t for t in tokens if t not in pptx["text"]]
    miss_xl_main = [t for t in tokens if t not in xl_main["text"]]
    miss_xl_cons = [t for t in tokens if t not in xl_cons["text"]]
    parts = []
    if miss_docx:
        parts.append("DOCX missing " + ", ".join(miss_docx))
    if miss_pptx:
        parts.append("PPTX missing " + ", ".join(miss_pptx))
    if miss_xl_main:
        parts.append("workbook missing " + ", ".join(miss_xl_main))
    if miss_xl_cons:
        parts.append("consolidated missing " + ", ".join(miss_xl_cons))
    add("Cross-file headline tokens (DOCX / PPTX / workbooks)", not parts,
        f"all {len(tokens)} tokens in all four files" if not parts else "; ".join(parts))

    # ---- stale-token guard
    stale = []
    stale += _stale_hits([("docx", t) for t in docx["paras"] + docx["rows"]])
    stale += _stale_hits(pptx["units"])
    stale += _stale_hits(xl_main["units"])
    stale += _stale_hits(xl_cons["units"])
    md_checked = ""
    if Path(config.ANALYSIS).exists():
        stale += _stale_hits(_md_units(config.ANALYSIS))
        md_checked = " + analysis md"
    add("Stale-token guard (unqualified retired figures)", not stale,
        f"no unqualified retired figures in DOCX, PPTX, workbooks{md_checked}"
        if not stale else "; ".join(f"{loc}: {tok} -> {txt!r}" for loc, tok, txt in stale[:5]))

    # ---- placeholders
    ph_hits = []
    for nm, text in (("docx", docx["text"]), ("pptx", pptx["all_text"]),
                     ("workbook", xl_main["text"]), ("consolidated", xl_cons["text"])):
        U = text.upper()
        for ph in PLACEHOLDERS:
            if ph in U:
                ph_hits.append(f"{nm}:{ph}")
    if Path(config.ANALYSIS).exists():
        U = Path(config.ANALYSIS).read_text(encoding="utf-8").upper()
        for ph in PLACEHOLDERS:
            if ph in U:
                ph_hits.append(f"analysis:{ph}")
    add("No placeholder text in outputs", not ph_hits,
        "none" if not ph_hits else ", ".join(ph_hits))

    # ---- analysis doc carries the live figures
    if Path(config.ANALYSIS).exists():
        md_text = Path(config.ANALYSIS).read_text(encoding="utf-8")
        miss_md = [t for t in tokens if t not in md_text]
        add("Economy analysis carries live headline tokens", not miss_md,
            f"all {len(tokens)} tokens present" if not miss_md else "missing " + ", ".join(miss_md))

    # ---- developer README carries the live debug log
    if not Path(config.README).exists():
        add("Developer README and debugging log", False, "README.MD is missing")
    else:
        readme_text = Path(config.README).read_text(encoding="utf-8")
        expected = readmedoc.render(m, a)
        required = ["## Developer instructions", "## Logic, architecture and code debugging log",
                    "### Defects found in the legacy model and builders",
                    "### Architecture and change control", "### Variable propagation map",
                    "### Automated integrity checks", "### Cross-file verification tokens"]
        missing_readme = [p for p in required if p not in readme_text]
        in_sync = readme_text == expected
        ok = not missing_readme and in_sync
        detail = "README.MD matches the live model"
        if missing_readme:
            detail = "missing sections: " + ", ".join(missing_readme)
        elif not in_sync:
            detail = "README.MD is stale; run pipeline.py regenerate"
        add("Developer README and debugging log", ok, detail)

    return _finish(results, verbose)


def _finish(results, verbose):
    ok = all(r["ok"] for r in results)
    if verbose:
        for r in results:
            print(("PASS  " if r["ok"] else "FAIL  ") + r["name"]
                  + (f" \u2014 {r['detail']}" if r["detail"] else ""))
        n = len(results)
        passed = sum(1 for r in results if r["ok"])
        print(f"\n{'OK' if ok else 'FAILED'}: {passed}/{n} verifier checks pass")
    return {"ok": ok, "results": results,
            "passed": sum(1 for r in results if r["ok"]), "total": len(results)}


if __name__ == "__main__":
    import sys
    res = verify()
    sys.exit(0 if res["ok"] else 1)
