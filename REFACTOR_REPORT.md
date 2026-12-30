# Refactor Report — BLIL Five-Year Board Pack Pipeline

Date: 2026-12-30
Branch: `refactor/dead-code-cleanup-2026-12-30` (from `main` at `5d172ca`)
Status: **Complete.** Every commit kept the gate green: `pipeline.py verify` 17/17 PASS and `system_map.py` OK.

## 1. Summary

| Metric (baseline `5d172ca` → final) | Value |
|---|---|
| Tracked files | 77 → 63 (−14) |
| Tracked Python files | 27 → 27 |
| Python LOC | 14,624 → 14,124 (−500, −3.4%) |
| Exact duplicate function-body pairs (≥40 chars, name-normalized AST scan) | 4 → 1 (remaining: nested `_y` in `infographics.py`, deliberately deferred) |
| Third-party import roots | 11 → 11 (unchanged; no dependency manifest to prune) |
| Tests | 0 → 0 (none configured; gate = `verify` 17/17 + `system_map` OK) |
| Net diff vs baseline | 44 files changed, +264 / −1,501 |
| Public API signatures / HTTP routes / CLI flags / event names / env vars | Unchanged (see §6) |

Data layer additionally **reconstructed** per user request (typed `deposits` table, natural key, indexes, FK enforcement, unit normalization) and all outputs regenerated from `blil.db`; headline funding/interest tokens corrected accordingly. `blil_drivers.json` is now used only as a migration seed when DB driver data is missing.

## 2. Per-commit rationale

| Commit | Scope | Rationale |
|---|---|---|
| `e6ae3c2` | `blil_db.py` (−280) | Removed the **shadowed first `load_drivers_from_db`** (Python binds only the later, superset definition), plus unused `json` import and `YEARS` constant. Pure dead-code removal; verify + compile green. |
| `3ca8224` | 8 pipeline modules (−44) | Removed zero-reference private helpers (`_ok`, `_set_repeat_on_row`, `_seq_raw`, `_fdelta_pts`, `fseq`, `_dsa_flow` stub) and unused constants (`GOLD`, `PAGE_N`, `NAVY2`, `SLATE_L`, `NO_SCHEDULED_RECOVERY`, `facts.YEARS`) and the duplicate page counter. All statically proven unreferenced. |
| `4f3aa19` | monitors (−217) | Removed unused `datetime`/`Any` imports, dead `_actions_store` module state, and duplicate `_portfolio_status` (identical to `_budget_status`). **Public-named CRUD helpers kept** per deferred decision (§5). |
| `0426033` | standalone scripts (−39) | Removed unused imports/privates in `build_account_recovery.py` / `build_account_wise_recovery.py` (static-only verification; scripts not executed). |
| `8e20e59` | dedup (−17) | Consolidated `_md_table`/`_md_fact_table` into a shared helper and `_cum` into `model`; rendered analysis note and README compared **byte-identical** before/after via temp-path snapshots. |
| `4f132e8` | locals (−15) | Removed assigned-but-never-read locals in builders/verifier/report generator. Side-effect-free only; tuple placeholders retained where renaming was churn. |
| `96b31e3` | docs (+19) | Updated `pipeline.py` docstring, `readmedoc.py` template and `system_map.py` registry to state database-backed generation with `blil_drivers.json` as migration seed; regenerated `Generated_Outputs/README.MD` from `blil.db`. |
| `0b1ed8f` | artifacts (−739) | Deleted stale unreferenced artifacts: duplicate `financial/.../charts/*.png`, `cl_rpt...pre_headerfix.bak.xlsx`, `workspace_*.json` snapshots, short-memo docx, root stale `README.MD`, Hermes jars/logs; trimmed `system_map._EXPECTED_DIRS`. Human notes and live auth data kept. |
| `ad47557` | `blil_db.py` (+95) | **DB reconstruction:** typed `deposits` table (`PRIMARY KEY ("Branch","Account_No")`, REAL numeric/date columns), `idx_deposits_prod_nm` (NOCASE) + `idx_deposits_maturity` indexes, `PRAGMA foreign_keys = ON` on load/import paths, Taka→million normalization in `_deposits_summary`, and auto-migration seeding from `blil_drivers.json` inside `load_drivers_from_db` when any of the 33 driver tables are missing/empty. |
| `0852eea` | data | Committed reconstructed `blil.db` (integrity OK, `foreign_key_check` empty, 4,719 deposit rows) and regenerated all outputs: deposits summary `total_principal` 5,310.655m, `weighted_avg_rate` 8.6919, 1,989 TDR accounts, interest profile `[461.597, 387.687, 332.575, 293.178, 266.442]`; gross funding gap corrected to **Tk 1,595.7m** (was stale `1,474,118,874.8m` token from mis-united Taka sums). |
| (this commit) | docs | `REFACTOR_INVENTORY.md` + `REFACTOR_REPORT.md`. |

## 3. Before/after behavior verification

| Check | Result |
|---|---|
| `py -X utf8 pipeline.py verify` | 17/17 PASS (fingerprint `b547574574666309`) — before and after every commit |
| `py -X utf8 system_map.py` | OK — before and after every commit |
| `py_compile` on all changed Python files | OK at each commit |
| CLI smoke (`init` / `load` / `import` / `dump` on temp DB) | OK |
| DB integrity | `PRAGMA integrity_check` ok; `PRAGMA foreign_key_check` empty |
| Dedup refactors | Rendered DOCX-note/README snapshots byte-identical before/after |
| `git diff --check` | Clean |

## 4. Deferred items (intentionally not done)

1. **Public-named monitoring CRUD APIs** (`budget_monitor`/`recovery_monitor`/`task_scheduler` update/delete/get/list helpers, `BudgetStore`): unused internally but documented as a public API; kept.
2. **`blil_db.py` read-back helpers** (`load_drivers_file`, `load_groups`, `load_customers`, `load_accounts`): same external-API uncertainty; kept.
3. **`generate_report.py` cleanup**: standalone, needs `matplotlib`/`numpy` (not installed); still uses an embedded snapshot rather than the DB — flagged for a follow-up DB wiring task, not touched here.
4. **`build_account_recovery.py`**: still loads `blil_drivers.json` directly; DB-wiring follow-up.
5. **Tuple-unpack placeholders** (`idx` etc.) across ~42 `pptxbuild.build` `content_slide` calls: cosmetic, deferred.
6. **Nested `_y` duplicate** in `infographics.py` (the 1 remaining duplicate pair): low value, deferred.
7. **Verifier wording** still says fingerprint "matches blil_drivers.json" though drivers now come from the DB; left unchanged to avoid output-hash churn.

## 5. Behavioral risk notes

- **Deposit units**: the Taka→million normalization changes headline numbers in all deliverables (funding gap Tk 1,595.7m; interest payable profile). This was the explicit purpose of the reconstruction; all outputs regenerated and the stale-token guard passes.
- **Schema change**: `deposits` is now typed with a natural key; any external consumer reading raw Taka values from `deposits.Principal_Amt` would see the same stored values (normalization happens in `_deposits_summary`, not in storage), but the `PRIMARY KEY`/`NOT NULL` constraints will now reject duplicate/blank branch-account rows on import.
- **Auto-migration**: `load_drivers_from_db` now seeds from `blil_drivers.json` when driver tables are missing — a fresh empty DB will silently populate from JSON rather than failing. This matches the requested "migration seed" semantics.
- No reachable-path ordering, error message, or log format changes were made.

## 6. Public API confirmation

- No changes to function/method signatures of any surviving public symbol, HTTP routes (`hermes_chat/app.py`), CLI flags (`pipeline.py` subcommands unchanged), event names, environment variable names, or serialized output formats.
- Deletions were limited to: shadowed duplicate definitions, zero-reference private helpers/constants, unused imports/locals, and stale artifacts — each proven unreferenced by repo-wide static search before removal.
- The only user-visible behavioral change is the corrected data values from the DB reconstruction (§5), which was an explicit requirement.