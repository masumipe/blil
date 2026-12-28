# -*- coding: utf-8 -*-
"""Generate README.MD from the live model.

The developer README carries the logic, architecture and code debugging log
that is intentionally kept out of the Board action plan, together with the
working instructions for changing drivers and regenerating the pack.
"""
from __future__ import annotations

from pathlib import Path

from . import config, facts


def _cell(v):
    s = "" if v is None else str(v)
    return s.replace("\r", " ").replace("\n", " ").replace("|", "\\|").strip()


def _md_table(headers, rows):
    lines = ["| " + " | ".join(_cell(h) for h in headers) + " |",
             "|" + "|".join("---" for _ in headers) + "|"]
    for r in rows:
        lines.append("| " + " | ".join(_cell(v) for v in r) + " |")
    return "\n".join(lines)


def _md_fact_table(t):
    return _md_table(t["headers"], t["rows"])


def render(m, a):
    dbg = facts.debug_table(m)
    chk = facts.integrity_table(m)
    arch = facts.architecture_text(m)
    tokens = facts.verification_tokens(m)
    passed = sum(1 for c in a["checks"] if c.get("passed"))
    total = len(a["checks"])

    L = []
    A = L.append
    A("# BLIL Five-Year Recovery Action Plan \u2014 Developer README")
    A("")
    A("This repository generates the BLIL Board pack (action plan, deck, both workbooks and the "
      "economy analysis note) from one authoritative model. The Board action plan intentionally "
      "excludes the logic, architecture and code debugging log; that log and the developer "
      "instructions are maintained here instead. The deck and workbook may still show the "
      "diagnostic registers in their own appendices.")
    A("")
    A("## Outputs")
    A("")
    A("| File | Description |")
    A("|---|---|")
    A("| `BLIL_Five_Year_Recovery_Action_Plan.docx` | Board action plan with 11 embedded infographics (no developer debug log section) |")
    A("| `Budget.pptx` | Board deck |")
    A("| `BLIL_Budget_2027-2031.xlsx` | Standalone working workbook (26 sheets) |")
    A("| `BLIL_Budget_2027-2031_Consolidated.xlsx` | Board-pack workbook copy, same model values |")
    A("| `BUDGET_VS_ECONOMY_ANALYSIS.md` | Empirical budget-versus-economy analysis |")
    A("| `README.MD` | This developer guide and debugging log (generated) |")
    A("")
    A("## Repository layout")
    A("")
    A("| Path | Role |")
    A("|---|---|")
    A("| `blil_drivers.json` | Single source of truth: editable drivers, assumptions, registers and meta |")
    A("| `blil_pipeline/drivers.py` | Driver defaults, load/save, override parsing and deep merge |")
    A("| `blil_pipeline/model.py` | Articulated five-year model: baseline and priced-gap variant |")
    A("| `blil_pipeline/analytics.py` | Integrity checks, conflict/loophole registers, leverage, scenarios |")
    A("| `blil_pipeline/facts.py` | Single computed table and narrative layer consumed by all renderers |")
    A("| `blil_pipeline/docxbuild.py` | Action-plan renderer with embedded exhibits |")
    A("| `blil_pipeline/infographics.py` | Computer-drawn Board infographics rendered from live model arrays |")
    A("| `blil_pipeline/pptxbuild.py` | Board-deck renderer |")
    A("| `blil_pipeline/xlsxbuild.py` | Both workbook renderers |")
    A("| `blil_pipeline/analysisdoc.py` | Economy analysis note renderer |")
    A("| `blil_pipeline/readmedoc.py` | This README renderer |")
    A("| `blil_pipeline/verifier.py` | Cross-file verification suite |")
    A("| `blil_pipeline/deckops.py`, `pptxlib.py` | Deck dump, section map and defect scan |")
    A("| `pipeline.py` | Single CLI entry point |")
    A("")
    A("## Workflow")
    A("")
    A("```powershell")
    A("# Rebuild every output from blil_drivers.json, then verify")
    A("py -X utf8 pipeline.py regenerate")
    A("")
    A("# Change a driver and persist it to blil_drivers.json")
    A("py -X utf8 pipeline.py regenerate --set treasury_and_tax.cash_floor=350")
    A("")
    A("# Example: change the five-year disbursement schedule")
    A("py -X utf8 pipeline.py regenerate --set disbursement.total=800,1500,1700,2000,2300")
    A("")
    A("# Verify existing outputs without rebuilding")
    A("py -X utf8 pipeline.py verify")
    A("")
    A("# Diagnostics (optional)")
    A("py -X utf8 pipeline.py dump --slides 1-10")
    A("py -X utf8 pipeline.py sections")
    A("py -X utf8 pipeline.py defects")
    A("```")
    A("")
    A("`regenerate` copies the current outputs and `blil_drivers.json` into "
      "`backups/<timestamp>/` before overwriting. The backup folder, caches and lock files "
      "are ignored by git.")
    A("")
    A("## Developer instructions")
    A("")
    A("- **Single source of truth.** Change inputs in `blil_drivers.json` (or with "
      "`regenerate --set path=value`); never edit generated outputs or hand-type forecast "
      "figures into a renderer.")
    A("- **No hard-coded forecast numbers.** Renderers import every table, narrative and "
      "headline figure from `facts.context()`. Static prose is allowed only for labels, "
      "definitions and instructions.")
    A("- **Add new content in the facts layer.** Put shared tables, narratives and computed "
      "sentences in `blil_pipeline/facts.py`; keep builders (`docxbuild`, `pptxbuild`, "
      "`xlsxbuild`, `analysisdoc`, `readmedoc`) as layout-only consumers.")
    A("- **Model and analytics changes.** Put calculations in `model.py`, and integrity "
      "checks, conflict/loophole logic, leverage shocks and scenarios in `analytics.py`. "
      "Every integrity check must pass before the pack is released.")
    A("- **Scope and units.** Standalone parent/standalone scope, FY2027\u2013FY2031, BDT "
      "million unless a table explicitly states otherwise (PFIMS/case tables keep their "
      "historical units and are never rescaled or mixed with forecast tables). Subsidiary "
      "BLI Capital is excluded from standalone write-offs and shown as memo only.")
    A("- **Never leave stale figures.** The verifier blocks unqualified retired figures and "
      "placeholder text. Retired values may appear only in qualified register context "
      "(prior/legacy/superseded/draft) when documenting a correction.")
    A("- **Verification gate.** Before releasing or committing, run `py -X utf8 pipeline.py "
      "verify` (or `regenerate`, which runs it automatically). It checks: all integrity "
      "checks; DOCX and PPTX section structure and speaker notes; deck defects; workbook "
      "sheets; Summary key metrics against the live model; driver fingerprint; the 12 "
      "headline tokens across DOCX, PPTX and both workbooks; stale-token guard; "
      "placeholders; the economy analysis note; this README's debug log; and that the DOCX "
      "excludes the developer debug log and all developer/application instructions.")
    A("- **Keep the debugging log live.** Record newly found defects and fixes in "
      "`blil_drivers.json` \u2192 `prior_draft_register.debug_log`, then regenerate. Do not "
      "hand-edit the log table in this README.")
    A("- **Change control.** `blil_drivers.json` is versioned with the Board pack; the BRRC "
      "minutes record each driver change, and only the regenerated pack is tabled.")
    A("- **Do not commit generated transient files.** `__pycache__/`, `backups/`, `*.bak-*`, "
      "`_render/` and lock files are ignored; temporary dump files are diagnostics only.")
    A("")
    A("### Source data files")
    A("")
    A("These authoritative inputs are retained in the repository root and underpin the "
      "reconciled base, pipeline and market tables:")
    A("")
    A("- `BLIL with Subsidiary Accounts 30-09-2026.xls` \u2014 30-Sep-2026 accounts (standalone base)")
    A("- `PFIMS_30.06.2026_update format.xlsx` \u2014 PFIMS-3/PFIMS-2 historical extracts")
    A("- `Case_Status_November_2026_Consolidated.xlsx` \u2014 November 2026 case register")
    A("- `Top 10 Defaulter Updates.xlsx` \u2014 nine named borrower groups (source title retained)")
    A("- `liability_details.xlsx`, `BLIL_CashFlow.xlsb` \u2014 liability detail and cash movement")
    A("- `etoct26.xlsx`, `cl_rpt_30.09.26.xlsx` \u2014 supporting classification / recovery extracts")
    A("")
    A("## Logic, architecture and code debugging log")
    A("")
    A("### Defects found in the legacy model and builders")
    A("")
    A(_md_fact_table(dbg))
    A("")
    A("### Architecture and change control")
    A("")
    for t in arch:
        A(f"- {t}")
    A("")
    A("### Variable propagation map")
    A("")
    A("Each technical driver path and the model calculations and outputs it feeds:")
    A("")
    A(_md_fact_table(facts.technical_propagation_table(m)))
    A("")
    A("### Automated integrity checks")
    A("")
    A(_md_fact_table(chk))
    A("")
    A("### Cross-file verification tokens")
    A("")
    A("The verifier requires these computed tokens to appear in the DOCX, PPTX and both "
      "workbooks: " + ", ".join(tokens) + ".")
    A("")
    A("## Current model snapshot")
    A("")
    A(f"- Integrity checks: **{passed}/{total} pass**")
    A(f"- Debug log entries: **{len(dbg['rows'])}**")
    A(f"- Verification tokens required in the DOCX, PPTX and both workbooks: "
      f"{', '.join(tokens)}")
    A("")
    A("---")
    A("")
    A("*Generated from `blil_drivers.json` by `blil_pipeline/readmedoc.py`; do not hand-edit.*")
    A("")
    return "\n".join(L)


def write(m, a, path=None):
    path = Path(path) if path else config.README
    path.write_text(render(m, a), encoding="utf-8")
    return path
