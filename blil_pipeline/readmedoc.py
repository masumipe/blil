# -*- coding: utf-8 -*-
"""Generate README.MD from the live model.

The developer README carries the logic, architecture and code debugging log
that is intentionally kept out of the Board action plan, together with the
working instructions for changing drivers and regenerating the pack.
"""
from __future__ import annotations

from pathlib import Path

from . import config, facts, _md_table


def _cell(v):
    s = "" if v is None else str(v)
    return s.replace("\r", " ").replace("\n", " ").replace("|", "\\|").strip()


def _md_fact_table(t):
    return _md_table(t["headers"], t["rows"], cell=_cell)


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
    A("This repository generates the BLIL Board pack (action plan, deck, the workbook and the "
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
    A("| `BUDGET_VS_ECONOMY_ANALYSIS.md` | Empirical budget-versus-economy analysis |")
    A("| `README.MD` | This developer guide and debugging log (generated) |")
    A("")
    A("## Repository layout")
    A("")
    A("| Path | Role |")
    A("|---|---|")
    A("| `blil_drivers.json` | Editable driver defaults/spec (assumptions, registers, meta); migration seed if `blil.db` data is missing |")
    A("| `blil_db.py` | SQLite layer: imports `Input_Files/` and reads database drivers back for generation |")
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
    A("| `system_map.py` | Application workflow structure + function registry + agent protocol (read first before any change) |")
    A("| `blil_pipeline/budget_monitor.py` | Budget implementation monitor: variance (allocated vs actual) + improvement suggestions |")
    A("| `blil_pipeline/recovery_monitor.py` | Recovery action plan monitor: plan/action tracking, progress rollup, overdue/blocked + suggestions |")
    A("| `blil_pipeline/task_scheduler.py` | Task scheduler: task creation/tracking with due dates/priorities, reminder alerts, asyncio scheduler |")
    A("")
    A("## Workflow")
    A("")
    A("```powershell")
    A("# Import Input_Files into blil.db and rebuild every output from the database, then verify")
    A("py -X utf8 pipeline.py regenerate")
    A("")
    A("# Change a driver for this run with an override")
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
    A("")
    A("# Monitoring domain")
    A('py -X utf8 pipeline.py budget list')
    A('py -X utf8 pipeline.py budget add "Q1 Marketing" "2026-Q1" Marketing 5000 6000')
    A('py -X utf8 pipeline.py budget actual 1 6500')
    A('py -X utf8 pipeline.py recovery list')
    A('py -X utf8 pipeline.py recovery add "Cost Recovery Q3" "Reduce overspend" "2026-12-31"')
    A('py -X utf8 pipeline.py recovery action 1 "Renegotiate vendor contracts" Procurement "2026-10-15" 30 pending')
    A('py -X utf8 pipeline.py tasks add "Review Q3 budget" "Check variance report" "2026-10-15" "14:00" high 60')
    A('py -X utf8 pipeline.py tasks list')
    A("```")
    A("")
    A("`regenerate` copies the current outputs and `blil_drivers.json` into "
      "`backups/<timestamp>/` before overwriting. The backup folder, caches and lock files "
      "are ignored by git. For a new database, run `py blil_db.py init`; if required "
      "database data is missing, seed it from `blil_drivers.json` with `py blil_db.py load`, "
      "then regenerate.")
    A("")
    A("## Developer instructions")
    A("")
    A("- **Database-backed generation.** The import step loads data from `Input_Files/` into "
      "the `blil.db` SQLite database, and every report and document is generated from that "
      "database (`blil_db.load_drivers_from_db`). If required database data is missing, "
      "migrate it from `blil_drivers.json` first (`py blil_db.py load`); generation always "
      "reads the database, never the JSON file directly. Use `regenerate --set path=value` "
      "for a one-run override; never edit generated outputs or hand-type forecast figures "
      "into a renderer.")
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
      "headline tokens across DOCX, PPTX and the workbook; stale-token guard; "
      "placeholders; the economy analysis note; this README's debug log; and that the DOCX "
      "excludes the developer debug log and all developer/application instructions.")
    A("- **Keep the debugging log live.** Record newly found defects and fixes in "
      "`blil_drivers.json` \u2192 `prior_draft_register.debug_log`, load into `blil.db`, then "
      "regenerate. Do not hand-edit the log table in this README.")
    A("- **Change control.** `blil_drivers.json` is versioned with the Board pack; the BRRC "
      "minutes record each driver change, and only the regenerated pack is tabled.")
    A("- **Do not commit generated transient files.** `__pycache__/`, `backups/`, `*.bak-*`, "
      "`_render/` and lock files are ignored; temporary dump files are diagnostics only.")
    A("")
    A("## Monitoring domain")
    A("")
    A("BLIL implements three monitoring purposes, each backed by pure, unit-testable "
      "functions (no NiceGUI, no network):")
    A("")
    A("### 1. Monitor Budget Implementation (variance + suggestion)")
    A("")
    A("Track allocated vs actual spend, compute variance, and emit improvement "
      "suggestions. Module: `blil_pipeline/budget_monitor.py`.")
    A("")
    A("- Create a budget: name, period, category, allocated amount.")
    A("- Record actual spend: `budget_monitor.set_actual(budgets, id, actual)`.")
    A("- Compute variance: `budget_monitor.budget_variance(budget)` returns allocated, "
      "actual, variance ($ and %), and status (`over_budget` / `on_track` / "
      "`under_budget`).")
    A("- Portfolio summary: `budget_monitor.portfolio_summary(budgets)` gives totals, "
      "variance %, and counts of over / on-track / under budgets.")
    A("- Improvement suggestion: `budget_monitor.portfolio_suggestion(budgets)` emits "
      "status-based guidance (review discretionary items when over budget; "
      "reallocate surplus when under budget; continue monitoring when on track).")
    A("")
    A("CLI: `py -X utf8 pipeline.py budget list | add | actual | suggest`")
    A("")
    A("### 2. Monitor Recovery Action Plan (tracking + improvement)")
    A("")
    A("Track corrective-action plans, per-action progress, flag overdue/blocked "
      "items, and suggest improvements. Module: `blil_pipeline/recovery_monitor.py`.")
    A("")
    A("- Create a plan: name, description, target date.")
    A("- Add actions: description, owner, due date, progress (0-100%), status "
      "(`pending` / `in_progress` / `blocked` / `completed`).")
    A("- Roll up progress per plan: `recovery_monitor.plan_summary(plan, actions)` "
      "returns progress %, completed/total, overdue and blocked counts.")
    A("- Detect overdue/blocked: actions past their due date are flagged; blocked "
      "actions are surfaced.")
    A("- Improvement suggestion: `recovery_monitor.recovery_portfolio_suggestion("
      "plans, actions)` escalates overdue/blocked items and advises on progress.")
    A("")
    A("CLI: `py -X utf8 pipeline.py recovery list | add | action | suggest`")
    A("")
    A("### 3. Schedule Any Task (alert + reminder)")
    A("")
    A("Schedule any task with a due date/priority and receive alert/reminder "
      "notifications. Module: `blil_pipeline/task_scheduler.py`.")
    A("")
    A("- Create a task: title, description, due date, due time, priority, and "
      "reminder lead times (minutes before due).")
    A("- Start the asyncio scheduler: it polls every 30 s and fires reminders when "
      "each reminder's `run_at` arrives.")
    A("- View pending reminders and tasks due today.")
    A("- Complete or delete tasks; add extra reminders.")
    A("")
    A("CLI: `py -X utf8 pipeline.py tasks list | add | remind`")
    A("")
    A("## Agent change protocol")
    A("")
    A("Before every change, read `system_map.py`. It maps every problem to the "
      "exact file and function to open (`QUICK_NAV`, `SYMBOLS`, `WORKFLOW`), so "
      "you never have to read the entire codebase.")
    A("")
    A("Mandatory steps for any change:")
    A("1. Read `system_map.py` → `QUICK_NAV`, `FILES`, `SYMBOLS`, `WORKFLOW`.")
    A("2. Identify the exact file + function to touch (SYMBOLS tells you where).")
    A("3. Read only that file's relevant section, not the whole codebase.")
    A("4. Run `py -X utf8 pipeline.py verify` (or `regenerate`) to establish a green baseline.")
    A("5. Keep functions pure (no NiceGUI, no network) where possible — easy to unit test.")
    A("6. Add per-step try/except with traceback logging.")
    A("7. Update `blil_drivers.json` (and load it into `blil.db`) if you change any driver; never hand-edit generated outputs.")
    A("8. After the change, run `py -X utf8 pipeline.py verify` — must pass.")
    A("9. Run `py -X utf8 system_map.py` — `verify()` must return True.")
    A("10. UPDATE `system_map.py`: add new files to `FILES`/`ARCHITECTURE`, new functions "
      "to `SYMBOLS`, new workflow entries to `WORKFLOW`/`QUICK_NAV`, new dirs to "
      "`_EXPECTED_DIRS`.")
    A("11. UPDATE `Generated_Outputs/README.MD`: document any feature change in the tutorial + feature sections (then regenerate via `readmedoc.py`).")
    A("12. Commit and push.")
    A("")
    A("### Source data files")
    A("")
    A("These authoritative inputs are retained in the repository root and underpin the "
      "reconciled base, pipeline and market tables:")
    A("")
    A("- `Input_Files/BLIL with Subsidiary Accounts 30-09-2026.xls` \u2014 30-Sep-2026 accounts (standalone base)")
    A("- `Input_Files/PFIMS_30.06.2026_update format.xlsx` \u2014 PFIMS-3/PFIMS-2 historical extracts")
    A("- `Input_Files/Case_Status_November_2026_Consolidated.xlsx` \u2014 November 2026 case register")
    A("- `Input_Files/Top 10 Defaulter Updates.xlsx` \u2014 nine named borrower groups (source title retained)")
    A("- `Input_Files/liability_details.xlsx`, `Generated_Outputs/BLIL_CashFlow.xlsx` \u2014 liability detail and cash movement")
    A("- `cl_rpt_30.09.26.xlsx` \u2014 supporting classification / recovery extracts")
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
    A(f"- Verification tokens required in the DOCX, PPTX and the workbook: "
      f"{', '.join(tokens)}")
    A("")
    A("---")
    A("")
    A("*Generated from the `blil.db` SQLite model context by `blil_pipeline/readmedoc.py`; do not hand-edit.*")
    A("")
    return "\n".join(L)


def write(m, a, path=None):
    path = Path(path) if path else config.README
    path.write_text(render(m, a), encoding="utf-8")
    return path
