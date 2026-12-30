# Refactor Inventory — BLIL Board Pack Pipeline

Date: 2026-12-30
Branch: `refactor/dead-code-cleanup-2026-12-30` (from `main` at `5d172ca`)
Status: **Complete — all approved items executed; see `REFACTOR_REPORT.md` for outcomes and deferred list.**

## Baseline

### Commands run

| Command | Result |
|---|---|
| `.venv\Scripts\python.exe -X utf8 pipeline.py verify` | 17/17 checks pass |
| `.venv\Scripts\python.exe -X utf8 system_map.py` | `system_map OK` |
| Python compile check all tracked `.py` | OK (no syntax errors) |
| Build / lint / typecheck / tests | **None configured in repo** (no `pyproject.toml`, `setup.cfg`, `requirements.txt`, `tests/`, CI config) |

### Baseline metrics

| Metric | Value |
|---|---|
| Tracked files | 77 |
| Tracked Python files | 27 |
| Python LOC | 14,624 |
| Third-party import roots | `PIL`, `docx`, `fastapi`, `matplotlib`, `mcp`, `numpy`, `openpyxl`, `pptx`, `pyxlsb`, `uvicorn`, `xlrd` (no dependency manifest) |
| Test files | 0 |
| Exact duplicate function-body pairs | 4 (see §3) |
| Unused top-level private/public defs found statically | 22 (see §1/§6) |
| Unused imports found statically | 10 (see §1) |

### Pre-existing working-tree state (not touched)

`git status --short` on the new branch shows only pre-existing modifications from `main`:

- `Generated_Outputs/BLIL_Budget_2027-2031.xlsx`
- `Generated_Outputs/BLIL_CashFlow.xlsx`
- `Generated_Outputs/BLIL_Five_Year_Recovery_Action_Plan.docx`
- `Generated_Outputs/Budget.pptx`
- `blil.db`

These will **not** be staged or committed with source refactors.

### Testing gap (must be resolved before changing live modules)

No module has unit tests. The only regression gate is `pipeline.py verify` (17/17) plus `system_map.py`. For pure dead-code removals this is adequate only when the removed code is demonstrably unreachable. For any helper-consolidation change I propose a temporary (non-committed unless approved) characterization snapshot: render analysis note / README to temp paths before and after, compare byte hashes, and run monitoring CLI commands + `py_compile` on changed files. **Decision requested:** approve this lightweight verification, or add committed standard-library characterization tests first, or defer all behavior-touching dedupe refactors.

---

## 1. Dead / unreachable / unused code — proposed removals

Legend: **H** = high confidence (shadowed, private, zero refs, safe); **M** = medium (unused but publicly named or in untested standalone script); **L** = low (cosmetic/uncertain).

### 1a. Unreachable / shadowed code (remove — high confidence)

| Path:line | Symbol | Evidence | Confidence | Proposed action |
|---|---|---|---|---|
| `blil_db.py:625-811` | `load_drivers_from_db` (first definition) | Shadowed by second `load_drivers_from_db` at `blil_db.py:1286-1475`; Python binds only the later definition. Second definition is a superset (adds `"deposits": _deposits_summary(con)`). First block also contains duplicate nested `market_rows` at `:735` (duplicated at `:1398` inside surviving def). | H | Delete lines 625–811 (the entire first function block), keeping `:1286-1475`. Verify `pipeline.py verify` + compile. |
| `blil_pipeline/analytics.py:14` | `_ok` | Zero references repo-wide; private helper. | H | Remove. |
| `blil_pipeline/docxbuild.py:70` | `_set_repeat_on_row` | Zero references repo-wide; private helper. | H | Remove. |
| `blil_pipeline/facts.py:38` | `_seq_raw` | Zero references repo-wide; private helper. | H | Remove. |
| `blil_pipeline/facts.py:55` | `_fdelta_pts` | Zero references repo-wide; private helper. | H | Remove. |
| `blil_pipeline/model.py:623` | `fseq` | Zero references repo-wide (all other symbols listed in system_map/README are live); formatting utility. | H | Remove. |
| `blil_pipeline/pptxbuild.py:228` | `_dsa_flow` | `pass`-only stub; zero references. | H | Remove. |
| `blil_pipeline/budget_monitor.py:17-18` | `datetime`, `Any` imports | Unused in module (`date` is used). | H | Remove from import lines, keeping `date`. |
| `blil_pipeline/recovery_monitor.py:13-14` | `datetime`, `Any` imports | Unused in module (`date` is used). | H | Remove from import lines, keeping `date`. |
| `blil_pipeline/recovery_monitor.py:81` | `_actions_store` | Module-level list assigned, zero reads anywhere; private. | H | Remove. |
| `blil_pipeline/task_scheduler.py:24` | `Any` import | Unused in module. | H | Remove. |
| `blil_pipeline/task_scheduler.py:53,67,76,84,94` | `update_task`, `delete_task`, `get_task`, `list_tasks`, `tasks_due_today` | No callers in repo or docs; part of duplicated CRUD API pattern. **Public-named**; see §6 for defer option. | M | Defer unless user confirms not external API. |
| `blil_pipeline/budget_monitor.py:54,67,76,84,216` | `update_budget`, `delete_budget`, `get_budget`, `list_budgets`, `BudgetStore` | No callers outside module; `BudgetStore` is sole caller of the CRUD helpers. Module docstring says "CRUD" and README describes public monitoring API. | M | Defer unless user confirms not external API. |
| `blil_pipeline/recovery_monitor.py:38,51,64,72,104,119,128,136,141` | `update_recovery_plan`, `delete_recovery_plan`, `get_recovery_plan`, `list_recovery_plans`, `update_recovery_action`, `delete_recovery_action`, `get_recovery_action`, `list_recovery_actions`, `actions_for_plan` | No callers in repo/docs; public-named CRUD surface. | M | Defer unless user confirms not external API. |
| `blil_db.py:49` | `json` import | Unused in module. | H | Remove. |
| `blil_db.py:58` | `YEARS` constant | Unused in module and repo; no `blil_db.YEARS` refs. | H | Remove. |
| `blil_db.py:602-606` | `load_drivers_file` | Zero repo references; convenience wrapper on `drivers.load_drivers` + `load_from_drivers`. Public-named DB API. | M | Defer (or remove if user approves). **Note:** its docstring/name references `blil_drivers.json` legacy path. |
| `blil_db.py:1076-1086,1089-1121,1124-1156` | `load_groups`, `load_customers`, `load_accounts` | Zero repo references; public-named SQL read-back helpers. | M | Defer (or remove if user approves). |
| `blil_pipeline/docxbuild.py:28` | `GOLD` | Unused module constant. | M-H | Remove if not needed for public import. |
| `blil_pipeline/pptxbuild.py:41` | `PAGE_N` | Unused module constant. | M-H | Remove if not needed for public import. |
| `blil_pipeline/infographics.py:23,36` | `NAVY2`, `SLATE_L` | Unused module constants. | M-H | Remove. |
| `blil_pipeline/config.py:15` | `REPORT_DIR` | Defined as `GEN_OUT`, self-unused; `generate_report.py` defines its own `OUTDIR`; no imports of `config.REPORT_DIR`. | M | Defer (public config constant) or remove with approval. |
| `blil_pipeline/npl_cashflow.py:65` | `NO_SCHEDULED_RECOVERY` | Unused constant; no references. | M-H | Remove if not part of external import contract. |
| `blil_pipeline/facts.py:12` | `YEARS` | Unused in module/repo; facts uses `m["years"]`. | M-H | Remove. |
| `build_account_recovery.py:56` | `compute_npl_from_cashflow` import | Imported but unused (module uses `write_computed_into_drivers`). Standalone script outside `verify`. | H (static) | Remove from import; verify by `py_compile` (script writes tracked output if executed, so do not run fully). |
| `build_account_recovery.py:505` | `_fmt_taka` | Zero references; private helper. | H (static) | Remove. |
| `build_account_wise_recovery.py:29,34` | `sys` import, `date` import | Unused imports. | H (static) | Remove. |
| `hermes_chat/app.py:80` | `_require_user` | Thin wrapper around `_current_user`; zero callers/routes. FastAPI app is outside pipeline verification. | M-H | Remove with `py_compile` + import smoke check, or defer. |
| `generate_report.py:11,33,34,45-49,168` | `mtick` import; `GREEN`, `C_GREY`, `C_LIGHT`, `BASE`, `MARKET`, `PRICING`, `FUNDING`, `BLIL_BUDGET`; several locals | Zero refs statically; but module requires `matplotlib`/`numpy`, which are **not installed** in `.venv`, and is a standalone documented generator. | M | Defer cleanup to avoid unverified edits; only `mx`-free static deletion possible if approved. |

### 1b. Dead local assignments (unused locals; cosmetic)

AST scan found these assigned-but-never-read locals. Removing only side-effect-free ones is behaviorally neutral but low value; some are tuple-unpack placeholders (`shape`, `idx`, `ri`, `fiq`) where renaming to `_` is clearer than deleting. Proposed action: **optional batch cleanup** after approval; otherwise defer.

| File | Unused locals (line: function.name) |
|---|---|
| `blil_db.py` | `1256 _deposits_summary.encashed_from_maturing` |
| `blil_pipeline/docxbuild.py` | `386 build.tp` |
| `blil_pipeline/facts.py` | `287 root_cause_table.r`; `803 cashflow_condensed_table.op_cash`; `1073 assumptions_table.d` |
| `blil_pipeline/model.py` | `355 _build_impl.cum_capital` |
| `blil_pipeline/pptxbuild.py` | `192 callout.i`; `233 build.a`; `265 build.idx`; `293 build.shape` |
| `blil_pipeline/verifier.py` | `106 _pptx_units.ri`; `295 verify.label` |
| `blil_pipeline/xlsxbuild.py` | `214 _write_table.avail`; `261 _path_table_with_chart.title_row`; `345 _build_one.n`; `347 _build_one.n_years` |
| `build_account_recovery.py` | `810 main.loan_hdr`; `813 main.port_hdr` |
| `build_account_wise_recovery.py` | `205 schedule.i` |
| `generate_report.py` | `206,207 chart_nbfi_profit.fig/bars`; `230,231 chart_sector_composition.fig/wedges/texts`; `246 chart_blil_npl.fig`; `266 chart_blil_spread.fig`; `283,286 chart_sentiment.fig/labels_scale`; `308 chart_market_rates.fig`; `335 chart_nbfi_highlights.fig`; `451 add_image.cap` |

*Note:* `blil_pipeline/pptxbuild.py:228 _dsa_flow` and other private stubs were already listed in §1a because they are entire dead functions, not just locals.

---

## 2. Duplicate / clone candidates

| Location A | Location B | Evidence | Confidence | Proposed action |
|---|---|---|---|---|
| `blil_db.py:625-811` | `blil_db.py:1286-1475` | Two `load_drivers_from_db` defs + nested duplicate `market_rows`; exact body match on `market_rows` (134 chars). | H | Already covered in §1a: delete shadowed copy. |
| `blil_pipeline/analysisdoc.py:15-26` (`_md_table`, `_md_fact_table`) | `blil_pipeline/readmedoc.py:15-30` (`_cell`, `_md_table`, `_md_fact_table`) | `_md_fact_table` exact AST clone; `_md_table` same structure except readmedoc escapes `|`, CR/LF via `_cell`. | H (dup) / M (refactor) | Extract shared helper accepting `escape=False` (or shared `cell` function) into an existing module (e.g. `blil_pipeline/__init__.py`) so both renderers produce byte-identical output. Verify analysis note + generated README hashes before/after. Defer if no snapshot approval. |
| `blil_pipeline/docxbuild.py:598` (`_cum`) | `blil_pipeline/model.py:29` (`_cum`) | Exact identical function body (113 chars). `facts.py` already imports `_cum` from `model`; `docxbuild` redefines it. `xlsxbuild.py:740` also has a nested `_cum` with same loop logic for `_path_table_with_chart`. | H | Replace local imports with `from .model import _cum` in `docxbuild.py`; optionally reuse in `xlsxbuild.py` nested helper. Behavior identical for list floats. |
| `blil_pipeline/budget_monitor.py:204` (`_portfolio_status`) | `blil_pipeline/budget_monitor.py:196` (`_budget_status`) | Identical body/thresholds (`>10` over, `<-10` under, else on_track). | H | Remove `_portfolio_status`; call `_budget_status`. |
| `blil_pipeline/budget_monitor.py:192` (`_next_id`) | `blil_pipeline/recovery_monitor.py:255`, `blil_pipeline/task_scheduler.py:220` | Same `max((i["id"] ...), default=0) + 1` helper in 3 modules. | M | Defer or consolidate into one shared helper; low value, touches 3 untested modules. |
| `blil_pipeline/infographics.py:499` vs `:615` | nested `_y` | Exact duplicate local helper body (50 chars). | M | Low value; defer. |
| `blil_pipeline/readmedoc.py:20` | `blil_pipeline/analysisdoc.py:15` | covered above. | H | see above. |

No other exact duplicate top-level function bodies were found by AST scan (functions ≥40 chars). `infographics.py` has many top-level functions that look "uncalled" by plain text search, but all are referenced in `EXHIBITS` registry at `:1616-1638` (used by docxbuild/exhibit tests) — **not dead**.

---

## 3. Unreferenced / stale files and artifacts

| Path | Evidence | Confidence | Proposed action |
|---|---|---|---|
| `financial/bangladesh-economy/charts/blil_npl_trajectory.png`, `blil_spread.png`, `market_rates.png`, `nbfi_profit_ranking.png`, `sector_composition.png`, `sector_sentiment.png` | Only references are `system_map.py:236` `_EXPECTED_DIRS`; no Python code reads/writes `financial/`. Four are byte-identical to `Generated_Outputs/charts/`; `blil_spread.png` differs (stale); `nbfi_highlights.png` absent here. | H (unreferenced) / M (deletion) | Proposed delete stale duplicate dir + remove from `_EXPECTED_DIRS` (or keep dir with note if deliverable). Approval needed for data deletion. |
| `Input_Files/cl_rpt_30.09.26.pre_headerfix.bak.xlsx` | Tracked backup (120 KB); zero code refs; active code reads `Input_Files/cl_rpt_30.09.26.xlsx`. | H (unreferenced) / M (deletion) | Proposed delete after approval (backup, not `.gitignore`d because committed). |
| `workspace_web_digest.json` (`{}`) and `workspace_nbi_peers.json` | Zero code/doc refs; workspace snapshot artifacts. | M | Defer or delete after approval. |
| `Generated_Outputs/BLIL_Five_Year_Recovery_Action_Plan_short.docx` | Tracked output; generator `build_short_memo.py` was removed in `5d172ca`; no current code writes it and no docs/refs mention it. | M | Defer (deliverable may be intentional); delete/untrack only if confirmed stale. |
| `README.MD` (root) | 201 lines/hash different from generated `Generated_Outputs/README.MD` (179 lines, `hash 589CA...`); `readmedoc.write()` defaults to `config.README = Generated_Outputs/README.MD`; system_map lists `README.MD` as generated. Root copy appears stale. | M | Needs review: delete root duplicate or replace with pointer; coordinate with docs update. |
| `hermes_chat/hc_jar.txt`, `hermes_chat/hc_jar2.txt`, `hermes_chat/logs/app.log` | Not referenced by app source/static UI; `app.log` is redirect output from `start_chat.bat`. Runtime artifacts in git. | M | Defer (untrack/ignore after approval); `users.json` is live auth data — keep. |
| `1. NPL Recovery Action Plan.txt` | Human design notes ("TO BE DONE..." checklist), modified in latest `5d172ca`; not code. | H (no code refs) | **Keep** (human notes, not dead code). |
| `blil_mcp_server.py` | External MCP server documented in README/system_map role; not imported by pipeline. | — | **Keep** (external runtime). |
| `build_account_recovery.py`, `build_account_wise_recovery.py` | Standalone manual builders; not imported anywhere; `build_account_recovery.py` writes tracked `Account_Wise_Recovery_Updated.xlsx`; both recently maintained (`5d172ca`). | — | **Keep**; only optional unused import/helper cleanup (§1a). |

---

## 4. Stale docs / system_map drift

| Path:line | Observation | Confidence | Proposed action |
|---|---|---|---|
| `system_map.py` `FILES`/`ARCHITECTURE`/`SYMBOLS` | Says "every project file", but omits `blil_db.py`, `blil_pipeline/npl_cashflow.py`, `build_account_recovery.py`, `build_account_wise_recovery.py`, `generate_report.py` is listed, `hermes_chat/app.py` omitted; pipeline.py imports `blil_db` and `npl_cashflow` is imported by `drivers.py`. `SYMBOLS` says `budget_suggestion` (actual: `portfolio_suggestion`), `recovery_plan_summary` (actual: `plan_summary` / `recovery_portfolio_summary`). | H | Update `system_map.py` registry in lockstep with code changes (add real files/symbols, correct stale symbol names); keep `verify()` green. |
| `pipeline.py:9-10` docstring; `README.MD`/`Generated_Outputs/README.MD` text | Says regenerate from `blil_drivers.json` / `blil_drivers.json` is single source of truth; actual `pipeline.py:231-237` loads drivers from SQLite `blil.db` via `blil_db.load_drivers_from_db()` (and `regenerate` writes `blil_drivers.json` at end). | H | Update source text in `pipeline.py` docstring and `readmedoc.py` template (then regenerate README only if approved; avoid touching dirty output files). Braindump: verify docstrings do not affect output hashes. |
| `blil_pipeline/readmedoc.py` generated footer/README claims | Same `blil_drivers.json` source-of-truth wording flows into generated README; also references `Generated_Outputs/README.MD` output vs root README stale. | H | Fix source template; regenerate README to temp and compare diff before deciding whether to commit generated README. |
| `blil_pipeline/npl_cashflow.py:49` comment | Says "Mirrors build_account_recovery.py's named-borrower plan" — factually stale/maintenance note; low priority. | L | Leave or update comment opportunistically; not a code issue. |

---

## 5. Explicitly deferred / needs user review

1. **Public-named monitoring CRUD APIs** (`budget_monitor` update/delete/get/list/`BudgetStore`; `recovery_monitor` update/delete/get/list/`actions_for_plan`; `task_scheduler` update/delete/get/list/`tasks_due_today`): unused internally, but docstrings/README/system_map describe a "pure, unit-testable CRUD" API; deleting could break external scripts. Per instructions, propose keeping and optionally adding `# TODO(refactor): verify unused — public monitoring API` instead of deleting. **Need decision: remove vs keep+TODO.** (If keep, no source edit for these.)
2. **`blil_db.py` read helpers** (`load_drivers_file`, `load_groups`, `load_customers`, `load_accounts`): same external-API uncertainty; defer/TODO.
3. **`generate_report.py`**: standalone documented tool requiring `matplotlib`/`numpy` absent from `.venv`; untested here. Defer cleanup (unused `mtick`/constants/locals) unless approved with static-only verification.
4. **`build_account_recovery.py` / `build_account_wise_recovery.py`**: manual standalone builders writing tracked workbooks; only remove unused import/private helper if you approve touching them.
5. **`hermes_chat/app.py`**: separate FastAPI app outside pipeline verify; `_require_user` removal + tracked runtime artifacts should be confirmed before touching.
6. **Data-file deletions** (`financial/bangladesh-economy/charts`, `workspace_*.json`, `cl_rpt...pre_headerfix.bak.xlsx`, short memo docx, root stale README, hermes jars/log): porcelain-level cleanup; need explicit confirmation and will be separate commit(s), not mixed with code refactor.
7. **No formal tests**: need decision on verification strategy for behavior-touching refactors (temporary snapshot harness vs committed stdlib tests vs dead-code-only scope).

---

## 6. Proposed execution plan (after approval)

Small, reviewable commits, each must keep `.venv\Scripts\python.exe -X utf8 pipeline.py verify` (17/17) and `system_map.py` OK and `py_compile` changed files green; never stage pre-existing dirty outputs.

1. `refactor(db): remove shadowed load_drivers_from_db and unused db symbols` — delete blil_db first duplicate (`625-811`), unused `json` import, unused `YEARS`; optionally constants/helpers if confirmed. (`blil_db.py` is imported by `pipeline.py`; verify runs.)
2. `refactor(pipeline): remove unused private helpers and constants` — analytics/docxbuild/facts/model/pptxbuild/infographics/config/npl_cashflow entries in §1a marked H/M-H (split into a couple of commits if preferred).
3. `refactor(monitors): drop unused imports and dead module state` — budget/recovery/task_scheduler imports; `_actions_store`; dedupe `_portfolio_status` → `_budget_status`. Optional public CRUD `TODO` comments only if approved.
4. `refactor(standalone): remove unused imports/helpers in account builders` — if approved; static compile check only (do not execute scripts that rewrite tracked xlsx).
5. `refactor(dedup): share markdown table helpers and _cum` — analysisdoc/readmedoc + docxbuild/model/xlsxbuild; compare rendered outputs to temp before/after.
6. `docs: refresh steering docs and system_map metadata` — update `system_map.py` FILES/SYMBOLS/dirs + `pipeline.py`/`readmedoc.py` stale wording; regenerate README to temp/diff; only commit generated docs if user approves.
7. Optional data-artifact cleanup commit(s) — only after explicit confirmation of §3 items.

Final verification: `pipeline.py verify`, `system_map.py`, compile all, targeted runtime smoke checks, then write `REFACTOR_REPORT.md` (summary table, per-commit rationale, before/after metrics: LOC/files/duplicate %/dep count/tests-coverage, deferred list, behavioral risk notes, public API confirmation) and `git log --oneline`.

---

## Metrics to compute at final report

- Python LOC / tracked files delta
- Duplicate % via AST exact-body + token-clone scan (same method before/after)
- Third-party dependency root count (11 import roots; no requirements file to prune)
- Test coverage: currently 0 tests; record characterization checks executed and any added tests
- Public API diff: verify no changed signatures/routes/CLI flags/DB schema/event names/env vars/serialized formats except approved deletions of provably unused symbols.
