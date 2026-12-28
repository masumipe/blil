# BLIL Five-Year Recovery Action Plan — Developer README

This repository generates the BLIL Board pack (action plan, deck, both workbooks and the economy analysis note) from one authoritative model. The Board action plan intentionally excludes the logic, architecture and code debugging log; that log and the developer instructions are maintained here instead. The deck and workbook may still show the diagnostic registers in their own appendices.

## Outputs

| File | Description |
|---|---|
| `BLIL_Five_Year_Recovery_Action_Plan.docx` | Board action plan with 11 embedded infographics (no developer debug log section) |
| `Budget.pptx` | Board deck |
| `BLIL_Budget_2027-2031.xlsx` | Standalone working workbook (26 sheets) |
| `BLIL_Budget_2027-2031_Consolidated.xlsx` | Board-pack workbook copy, same model values |
| `BUDGET_VS_ECONOMY_ANALYSIS.md` | Empirical budget-versus-economy analysis |
| `README.MD` | This developer guide and debugging log (generated) |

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
```

`regenerate` copies the current outputs and `blil_drivers.json` into `backups/<timestamp>/` before overwriting. The backup folder, caches and lock files are ignored by git.

## Developer instructions

- **Single source of truth.** Change inputs in `blil_drivers.json` (or with `regenerate --set path=value`); never edit generated outputs or hand-type forecast figures into a renderer.
- **No hard-coded forecast numbers.** Renderers import every table, narrative and headline figure from `facts.context()`. Static prose is allowed only for labels, definitions and instructions.
- **Add new content in the facts layer.** Put shared tables, narratives and computed sentences in `blil_pipeline/facts.py`; keep builders (`docxbuild`, `pptxbuild`, `xlsxbuild`, `analysisdoc`, `readmedoc`) as layout-only consumers.
- **Model and analytics changes.** Put calculations in `model.py`, and integrity checks, conflict/loophole logic, leverage shocks and scenarios in `analytics.py`. Every integrity check must pass before the pack is released.
- **Scope and units.** Standalone parent/standalone scope, FY2027–FY2031, BDT million unless a table explicitly states otherwise (PFIMS/case tables keep their historical units and are never rescaled or mixed with forecast tables). Subsidiary BLI Capital is excluded from standalone write-offs and shown as memo only.
- **Never leave stale figures.** The verifier blocks unqualified retired figures and placeholder text. Retired values may appear only in qualified register context (prior/legacy/superseded/draft) when documenting a correction.
- **Verification gate.** Before releasing or committing, run `py -X utf8 pipeline.py verify` (or `regenerate`, which runs it automatically). It checks: all integrity checks; DOCX and PPTX section structure and speaker notes; deck defects; workbook sheets; Summary key metrics against the live model; driver fingerprint; the 12 headline tokens across DOCX, PPTX and both workbooks; stale-token guard; placeholders; the economy analysis note; this README's debug log; and that the DOCX excludes the developer debug log and all developer/application instructions.
- **Keep the debugging log live.** Record newly found defects and fixes in `blil_drivers.json` → `prior_draft_register.debug_log`, then regenerate. Do not hand-edit the log table in this README.
- **Change control.** `blil_drivers.json` is versioned with the Board pack; the BRRC minutes record each driver change, and only the regenerated pack is tabled.
- **Do not commit generated transient files.** `__pycache__/`, `backups/`, `*.bak-*`, `_render/` and lock files are ignored; temporary dump files are diagnostics only.

### Source data files

These authoritative inputs are retained in the repository root and underpin the reconciled base, pipeline and market tables:

- `BLIL with Subsidiary Accounts 30-09-2026.xls` — 30-Sep-2026 accounts (standalone base)
- `PFIMS_30.06.2026_update format.xlsx` — PFIMS-3/PFIMS-2 historical extracts
- `Case_Status_November_2026_Consolidated.xlsx` — November 2026 case register
- `Top 10 Defaulter Updates.xlsx` — nine named borrower groups (source title retained)
- `liability_details.xlsx`, `BLIL_CashFlow.xlsb` — liability detail and cash movement
- `etoct26.xlsx`, `cl_rpt_30.09.26.xlsx` — supporting classification / recovery extracts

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
| V10 | Cash waterfall identity (incl. new funding as liability) | PASS | max residual Tk 0.0000m; cumulative funding raised Tk 1,371.5m |
| V11 | Equity roll-forward (base + NPAT + capital) | PASS | max residual Tk 0.0000m; FY2031 equity Tk -3,211.9m |
| V12 | Interest accrual articulated (receivable / payable) | PASS | max residual Tk 0.0000m; FY2031 receivable 162.4m / payable 246.6m |
| V13 | Recovery pipeline reconciles to recovery budget | PASS | top-nine Tk 1,429m + other named Tk 405m + unallocated residual Tk 216m = Tk 2,050m |
| V14 | Tax charge is non-negative and loss ledger closes | PASS | cumulative tax Tk 0.0m; unused loss pool FY2031 Tk 3,119m |
| V15 | Provision coverage positive and above 0.90x | PASS | min cover 0.908x in 2031; FY2031 cover 0.908x |
| V16 | Funding gap carried as explicit financing liability | PASS | gross gap Tk 1,371.5m; cumulative financing liability Tk 1,371.5m (approved convention: zero interest; restatement variant prices it) |

### Cross-file verification tokens

The verifier requires these computed tokens to appear in the DOCX, PPTX and both workbooks: 2,050, 1,000, 1,500, 80.8, 1,371.5, 11.6%, 0.908x, (3,211.9), 1,429, 216, 484.9, (404.1).

## Current model snapshot

- Integrity checks: **16/16 pass**
- Debug log entries: **12**
- Verification tokens required in the DOCX, PPTX and both workbooks: 2,050, 1,000, 1,500, 80.8, 1,371.5, 11.6%, 0.908x, (3,211.9), 1,429, 216, 484.9, (404.1)

---

*Generated from `blil_drivers.json` by `blil_pipeline/readmedoc.py`; do not hand-edit.*
