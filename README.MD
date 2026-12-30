# BLIL Five-Year Recovery Action Plan — Developer README

This repository generates the BLIL Board pack (action plan, deck, the workbook and the economy analysis note) from one authoritative model. The Board action plan intentionally excludes the logic, architecture and code debugging log; that log and the developer instructions are maintained here instead. The deck and workbook may still show the diagnostic registers in their own appendices.

## Outputs

| File | Description |
|---|---|
| `BLIL_Five_Year_Recovery_Action_Plan.docx` | Board action plan with 11 embedded infographics (no developer debug log section) |
| `Budget.pptx` | Board deck |
| `BLIL_Budget_2027-2031.xlsx` | Standalone working workbook (26 sheets) |
| `BUDGET_VS_ECONOMY_ANALYSIS.md` | Empirical budget-versus-economy analysis |
| `Bangladesh_NBFC_Analysis_Report.docx` | Standalone Bangladesh economy / bank / NBFC sector analysis report (MCP-sourced data, 2027–2031 forecasts, Bay Leasing rate recommendations, strategy) |
| `README.MD` | This developer guide and debugging log (generated) |

All generated documents (DOCX, PPTX, XLSX, MD) are written to `Generated_Outputs/`. The standalone economy report and its charts are also written to `Generated_Outputs/`.

## Repository layout

| Path | Role |
|---|---|
| `blil_drivers.json` | Single source of truth: editable drivers, assumptions, registers and meta |
| `blil_pipeline/drivers.py` | Driver defaults, load/save, override parsing and deep merge |
| `blil_pipeline/model.py` | Articulated five-year model: baseline and priced-gap variant |
| `blil_pipeline/analytics.py` | Integrity checks, conflict/loophole registers, leverage, scenarios |
| `blil_pipeline/facts.py` | Single computed table and narrative layer consumed by all renderers |
| `blil_pipeline/docxbuild.py` | Action-plan renderer with embedded exhibits |
| `blil_pipeline/infographics.py` | Computer-drawn Board infographics rendered from live model arrays |
| `blil_pipeline/pptxbuild.py` | Board-deck renderer |
| `blil_pipeline/xlsxbuild.py` | Both workbook renderers |
| `blil_pipeline/analysisdoc.py` | Economy analysis note renderer |
| `blil_pipeline/readmedoc.py` | This README renderer |
| `blil_pipeline/verifier.py` | Cross-file verification suite |
| `blil_pipeline/deckops.py`, `pptxlib.py` | Deck dump, section map and defect scan |
| `pipeline.py` | Single CLI entry point |
| `system_map.py` | Application workflow structure + function registry + agent protocol (read first before any change) |
| `generate_report.py` | Standalone Bangladesh economy / bank / NBFC analysis report generator (MCP-sourced → DOCX) |
| `blil_pipeline/budget_monitor.py` | Budget implementation monitor: variance (allocated vs actual) + improvement suggestions |
| `blil_pipeline/recovery_monitor.py` | Recovery action plan monitor: plan/action tracking, progress rollup, overdue/blocked + suggestions |
| `blil_pipeline/task_scheduler.py` | Task scheduler: task CRUD with due dates/priorities, reminder alerts, asyncio scheduler |

## Workflow

```powershell
# Rebuild every output from blil_drivers.json, then verify
py -X utf8 pipeline.py regenerate

# Change a driver and persist it to blil_drivers.json
py -X utf8 pipeline.py regenerate --set treasury_and_tax.cash_floor=350

# Example: change the five-year disbursement schedule
py -X utf8 pipeline.py regenerate --set disbursement.total=800,1500,1700,2000,2300

# Verify existing outputs without rebuilding
py -X utf8 pipeline.py verify

# Diagnostics (optional)
py -X utf8 pipeline.py dump --slides 1-10
py -X utf8 pipeline.py sections
py -X utf8 pipeline.py defects

# Monitoring domain
py -X utf8 pipeline.py budget list
py -X utf8 pipeline.py budget add "Q1 Marketing" "2026-Q1" Marketing 5000 6000
py -X utf8 pipeline.py budget actual 1 6500
py -X utf8 pipeline.py recovery list
py -X utf8 pipeline.py recovery add "Cost Recovery Q3" "Reduce overspend" "2026-12-31"
py -X utf8 pipeline.py recovery action 1 "Renegotiate vendor contracts" Procurement "2026-10-15" 30 pending
py -X utf8 pipeline.py tasks add "Review Q3 budget" "Check variance report" "2026-10-15" "14:00" high 60
py -X utf8 pipeline.py tasks list
```

`regenerate` copies the current outputs and `blil_drivers.json` into `backups/<timestamp>/` before overwriting. The backup folder, caches and lock files are ignored by git.

## Developer instructions

- **Single source of truth.** Change inputs in `blil_drivers.json` (or with `regenerate --set path=value`); never edit generated outputs or hand-type forecast figures into a renderer.
- **No hard-coded forecast numbers.** Renderers import every table, narrative and headline figure from `facts.context()`. Static prose is allowed only for labels, definitions and instructions.
- **Add new content in the facts layer.** Put shared tables, narratives and computed sentences in `blil_pipeline/facts.py`; keep builders (`docxbuild`, `pptxbuild`, `xlsxbuild`, `analysisdoc`, `readmedoc`) as layout-only consumers.
- **Model and analytics changes.** Put calculations in `model.py`, and integrity checks, conflict/loophole logic, leverage shocks and scenarios in `analytics.py`. Every integrity check must pass before the pack is released.
- **Scope and units.** Standalone parent/standalone scope, FY2027–FY2031, BDT million unless a table explicitly states otherwise (PFIMS/case tables keep their historical units and are never rescaled or mixed with forecast tables). Subsidiary BLI Capital is excluded from standalone write-offs and shown as memo only.
- **Never leave stale figures.** The verifier blocks unqualified retired figures and placeholder text. Retired values may appear only in qualified register context (prior/legacy/superseded/draft) when documenting a correction.
- **Verification gate.** Before releasing or committing, run `py -X utf8 pipeline.py verify` (or `regenerate`, which runs it automatically). It checks: all integrity checks; DOCX and PPTX section structure and speaker notes; deck defects; workbook sheets; Summary key metrics against the live model; driver fingerprint; the 12 headline tokens across DOCX, PPTX and the workbook; stale-token guard; placeholders; the economy analysis note; this README's debug log; and that the DOCX excludes the developer debug log and all developer/application instructions.
- **Keep the debugging log live.** Record newly found defects and fixes in `blil_drivers.json` → `prior_draft_register.debug_log`, then regenerate. Do not hand-edit the log table in this README.
- **Change control.** `blil_drivers.json` is versioned with the Board pack; the BRRC minutes record each driver change, and only the regenerated pack is tabled.
- **Do not commit generated transient files.** `__pycache__/`, `backups/`, `*.bak-*`, `_render/` and lock files are ignored; temporary dump files are diagnostics only.

## Monitoring domain

BLIL implements three monitoring purposes, each backed by pure, unit-testable functions (no NiceGUI, no network):

### 1. Monitor Budget Implementation (variance + suggestion)

Track allocated vs actual spend, compute variance, and emit improvement suggestions. Module: `blil_pipeline/budget_monitor.py`.

- Create a budget: name, period, category, allocated amount.
- Record actual spend: `budget_monitor.set_actual(budgets, id, actual)`.
- Compute variance: `budget_monitor.budget_variance(budget)` returns allocated, actual, variance ($ and %), and status (`over_budget` / `on_track` / `under_budget`).
- Portfolio summary: `budget_monitor.portfolio_summary(budgets)` gives totals, variance %, and counts of over / on-track / under budgets.
- Improvement suggestion: `budget_monitor.portfolio_suggestion(budgets)` emits status-based guidance (review discretionary items when over budget; reallocate surplus when under budget; continue monitoring when on track).

CLI: `py -X utf8 pipeline.py budget list | add | actual | suggest`

### 2. Monitor Recovery Action Plan (tracking + improvement)

Track corrective-action plans, per-action progress, flag overdue/blocked items, and suggest improvements. Module: `blil_pipeline/recovery_monitor.py`.

- Create a plan: name, description, target date.
- Add actions: description, owner, due date, progress (0-100%), status (`pending` / `in_progress` / `blocked` / `completed`).
- Roll up progress per plan: `recovery_monitor.plan_summary(plan, actions)` returns progress %, completed/total, overdue and blocked counts.
- Detect overdue/blocked: actions past their due date are flagged; blocked actions are surfaced.
- Improvement suggestion: `recovery_monitor.recovery_portfolio_suggestion(plans, actions)` escalates overdue/blocked items and advises on progress.

CLI: `py -X utf8 pipeline.py recovery list | add | action | suggest`

### 3. Schedule Any Task (alert + reminder)

Schedule any task with a due date/priority and receive alert/reminder notifications. Module: `blil_pipeline/task_scheduler.py`.

- Create a task: title, description, due date, due time, priority, and reminder lead times (minutes before due).
- Start the asyncio scheduler: it polls every 30 s and fires reminders when each reminder's `run_at` arrives.
- View pending reminders and tasks due today.
- Complete or delete tasks; add extra reminders.

CLI: `py -X utf8 pipeline.py tasks list | add | remind`

## Standalone Bangladesh economy / bank / NBFC analysis report

The report generator `generate_report.py` produces a comprehensive DOCX analysis
covering Bangladesh macroeconomy, scheduled banking sector performance, and NBFC
sector financial performance (latest audited year FY2025), plus FY2027–FY2031
forecasts for deposit growth, deposit rate, lending rate, lending growth and
spread, Bay Leasing deposit/lending rate recommendations, and a sector-aligned
strategy for sustainable existence.

Data sources: MCP `legal-intel-mcp` (nbfi_sector_summary, nbfi_performance,
nbfi_sentiment), MCP `blil-data` (blil_budget_overview), and local
`blil_drivers.json`.

Output: `Generated_Outputs/Bangladesh_NBFC_Analysis_Report.docx`
plus 7 embedded chart PNGs in `Generated_Outputs/charts/`.

Run:
```
python generate_report.py
```
(requires `python-docx`, `matplotlib`, `pandas` — install via
`uv run --with python-docx --with matplotlib --with pandas python generate_report.py`
on this host.)

## Agent change protocol

Before every change, read `system_map.py`. It maps every problem to the exact file and function to open (`QUICK_NAV`, `SYMBOLS`, `WORKFLOW`), so you never have to read the entire codebase.

Mandatory steps for any change:
1. Read `system_map.py` → `QUICK_NAV`, `FILES`, `SYMBOLS`, `WORKFLOW`.
2. Identify the exact file + function to touch (SYMBOLS tells you where).
3. Read only that file's relevant section, not the whole codebase.
4. Run `py -X utf8 pipeline.py verify` (or `regenerate`) to establish a green baseline.
5. Keep functions pure (no NiceGUI, no network) where possible — easy to unit test.
6. Add per-step try/except with traceback logging.
7. Update `blil_drivers.json` if you change any driver; never hand-edit generated outputs.
8. After the change, run `py -X utf8 pipeline.py verify` — must pass.
9. Run `py -X utf8 system_map.py` — `verify()` must return True.
10. UPDATE `system_map.py`: add new files to `FILES`/`ARCHITECTURE`, new functions to `SYMBOLS`, new workflow entries to `WORKFLOW`/`QUICK_NAV`, new dirs to `_EXPECTED_DIRS`.
11. UPDATE `README.MD`: document any feature change in the tutorial + feature sections (then regenerate via `readmedoc.py`).
12. Commit and push.

### Source data files

These authoritative inputs are retained in the repository root and underpin the reconciled base, pipeline and market tables:

- `Input_Files/BLIL with Subsidiary Accounts 30-09-2026.xls` — 30-Sep-2026 accounts (standalone base)
- `Input_Files/PFIMS_30.06.2026_update format.xlsx` — PFIMS-3/PFIMS-2 historical extracts
- `Input_Files/Case_Status_November_2026_Consolidated.xlsx` — November 2026 case register
- `Input_Files/Top 10 Defaulter Updates.xlsx` — nine named borrower groups (source title retained)
- `Input_Files/liability_details.xlsx`, `Generated_Outputs/BLIL_CashFlow.xlsx` — liability detail and cash movement
- `cl_rpt_30.09.26.xlsx` — supporting classification / recovery extracts

## Logic, architecture and code debugging log

### Defects found in the legacy model and builders

| # | Where | Defect found | Fix implemented / verification |
|---|---|---|---|
| D01 | Legacy model | _run(name, o, dec, add, amort_frac) unused signature and dead code. | Removed; pool roll-forwards are explicit and documented in model.py. |
| D02 | Legacy model | tax = min(pb, cum - base_eq_loss) x rate did not maintain a loss ledger and ignored losses in loss years. | Sequential tax-loss carry-forward ledger with losses added and used; unit-checked. |
| D03 | Legacy model | New funding gap omitted from interest expense, borrowings and balance sheet. | New funding tracked as liability; interest accrued at new_funding_cost; iterative solve for interest/gap circularity. |
| D04 | Legacy model | 95% cash conversion on interest not reflected as receivable/payable. | Interest receivable and interest payable rolled forward and included in balance sheet. |
| D05 | Legacy model | Base loans 8,570 vs balance sheet 8,566.7 and cash 145.8 vs 108.4 bank balance. | Base reconciled to 30-Sep-26 accounts; full tie-out check in audit. |
| D06 | Legacy model | Segment split and NPL recovery breakdown not tied to total (1,680 vs nine borrowers 1,274). | Segment mix and borrower pipeline tied to control totals in audit. |
| D07 | Deck builder | S5 comparison cells were overwritten with repeated values and misaligned columns. | Deck rebuilt from scratch from the model; comparison table computed from benchmarks. |
| D08 | Deck builder | S11 duplicated page number and missing page box; S35 duplicated paragraph; S12-S21 missing SECTION headers. | From-scratch renderer emits page numbers, section headers and one body per item; defect scan returns zero. |
| D09 | Deck builder | Speaker notes not updated after driver revisions. | Notes generated from the model as short, computed talking points. |
| D10 | Workbook builder | Consolidated workbook was on a different Tk crore paused-lending basis from the deck. | All workbooks regenerated from the same model on BDT million basis. |
| D11 | Architecture | Numbers duplicated in _build_budget.py, _build_pptx.py, _market_context.py and hand-edited docs. | Single drivers JSON -> model -> audit -> three renderers -> cross-document verifier. |
| D12 | Verifier | pipeline verify only checked textual/format defects, not numerical consistency across outputs. | Added numerical token checks and model integrity assertions. |

### Architecture and change control

- Architecture: blil_drivers.json (editable inputs and meta) → blil_pipeline/model.py (_build_impl) → blil_pipeline/analytics.py (integrity checks, conflicts, loopholes, leverage, scenarios, priced bridge) → blil_pipeline/facts.py (single computed table and narrative layer) → docxbuild.py, pptxbuild.py and xlsxbuild.py → verifier (cross-file token, stale-token, metrics and defect checks).
- To change any variable: edit blil_drivers.json (or run pipeline.py regenerate --set path=value), then run `py -X utf8 pipeline.py regenerate`. The model, diagnostics, workbook, deck and plan are rebuilt in one pass; no renderer holds a hard-coded forecast number.
- Change control: the drivers file is versioned with the Board pack; the BRRC minutes record the driver change and the regenerated pack is the only version tabled. The verifier fails the build if a headline metric in one output disagrees with the model or if a retired number appears in narrative.

### Variable propagation map

Each technical driver path and the model calculations and outputs it feeds:

| Driver path in blil_drivers.json | Model calculation | Every output updated |
|---|---|---|
| disbursement.total | Loan pools; interest income; other income; NPL formation; cash outflow; capital | P&L, balance sheet, cash flow, NPL schedule, collection, loan book, scorecard, leverage, deck notes, workbook |
| disbursement.mix | Segment schedule = share × total | Section 11 tables and narrative; deck 6a-6d; workbook |
| npl.cash_recovery | NPL roll-forward; provision release = recovery × opening cover; cash inflow | Recovery, collection, loan, cash-flow, balance-sheet, P&L tables; leverage; scenarios; summary |
| npl.waiver / npl.write_off | NPL stock; provision stock; NPL ratio; coverage | Recovery schedule, scorecard, risk table, coverage, leverage, workbook |
| funding.public_deposit_collection / public_deposit_encashment | Public deposit roll-forward; 60/40 corporate-individual split; cash flow; funding gap; interest expense | Deposit tables 4a/4b, cash flow, balance sheet, P&L, funding gap, leverage |
| funding.bank_liability_repayment | Term-deposit and borrowing roll-forward on opening shares; interest expense | Sections 9.3 and 10 schedules, balance sheet, P&L, leverage |
| pricing.lending_yield | Interest income on legacy, core and scheme pools; NII | Income, earnings, statement, collection tables; scorecard; leverage; notes |
| pricing.cost_of_funds + funding.new_funding_cost | Interest expense; NII; cash flow; funding gap; priced bridge | Expense, P&L, cash flow, restatement bridge, leverage, scenarios |
| costs.base_opex / team_cost | Operating expenses; operating profit; cash outflow | Expense, P&L, cash flow, leverage, risk table |
| treasury_and_tax | Cash flow waterfall; 95% cash conversion; tax loss ledger | Cash flow, interest receivable/payable, balance sheet, tax line, integrity checks |
| borrowers[*].pipeline / other_pipeline | Bottom-up pipeline and explicit residual | Section 6.4 pipeline table, reconciliation check, summary, deck |
| market.* benchmarks | Bank / NBFI / BLIL comparison and budget-vs-economy read-across | Section 3 market comparison and budget-versus-economy analysis, deck, workbook market sheet |
| scenarios / leverage shocks | Re-run of the full model under each shock | Scenario and leverage tables, risk table, executive narrative, workbook |

### Automated integrity checks

| # | Check | Result | Evidence |
|---|---|---|---|
| V01 | Base balance sheet ties | PASS | assets 12,050.4 vs liabilities + equity 12,050.4 (diff Tk 0.00m) |
| V02 | Projected balance sheet ties every year | PASS | max \|assets - liabilities - equity\| = Tk 0.000000m |
| V03 | Gross loan roll-forward | PASS | max residual Tk 0.0000m |
| V04 | NPL roll-forward (formation = 2% of disbursement) | PASS | max residual Tk 0.0000m; cumulative formation Tk 165.0m |
| V05 | Provision stock roll-forward | PASS | max residual Tk 0.0000m |
| V06 | Public deposit roll-forward | PASS | max residual Tk 0.0000m |
| V07 | Segment mix sums to total disbursement | PASS | max residual Tk 0.000000m; mix Corporate 15% / SME 25% / Retail 30% / Refinance 30% |
| V08 | Corporate + individual deposits equal collection | PASS | max residual Tk 0.000000m |
| V09 | Bank liability split equals repayment schedule | PASS | term deposits 40.4% / borrowings 59.6% (opening balances); max residual Tk 0.000000m |
| V10 | Cash waterfall identity (incl. new funding as liability) | PASS | max residual Tk 0.0000m; cumulative funding raised Tk 1,474,118,389.5m |
| V11 | Equity roll-forward (base + NPAT + capital) | PASS | max residual Tk 0.0000m; FY2031 equity Tk -1,551,706,641.5m |
| V12 | Interest accrual articulated (receivable / payable) | PASS | max residual Tk 0.0000m; FY2031 receivable 162.4m / payable 77,585,352.8m |
| V13 | Recovery pipeline reconciles to recovery budget | PASS | top-nine Tk 1,429m + other named Tk 405m + unallocated residual Tk 216m = Tk 2,050m |
| V14 | Tax charge is non-negative and loss ledger closes | PASS | cumulative tax Tk 0.0m; unused loss pool FY2031 Tk 1,551,704,877m |
| V15 | Provision coverage positive and above 0.90x | PASS | min cover 0.942x in 2031; FY2031 cover 0.942x |
| V16 | Funding gap carried as explicit financing liability | PASS | gross gap Tk 1,474,118,389.5m; cumulative financing liability Tk 1,474,118,389.5m (approved convention: zero interest; restatement variant prices it) |

### Cross-file verification tokens

The verifier requires these computed tokens to appear in the DOCX, PPTX and both workbooks: 2,050, 364, 1,500, (1,551,701,677.4), 1,474,118,389.5, 18.6%, 0.942x, (1,551,706,641.5), 1,429, 216, 623,363,200.2, (2,175,064,877.6).

## Current model snapshot

- Integrity checks: **16/16 pass**
- Debug log entries: **12**
- Verification tokens required in the DOCX, PPTX and the workbook: 2,050, 364, 1,500, (1,551,701,677.4), 1,474,118,389.5, 18.6%, 0.942x, (1,551,706,641.5), 1,429, 216, 623,363,200.2, (2,175,064,877.6)

---

*Generated from `blil_drivers.json` by `blil_pipeline/readmedoc.py`; do not hand-edit.*
