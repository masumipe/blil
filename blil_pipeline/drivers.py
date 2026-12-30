# -*- coding: utf-8 -*-
"""Editable single source of truth for the BLIL FY2027-31 turnaround model.

Every number that appears in the DOCX, PPTX or XLSX is derived from
``blil_drivers.json`` (created from ``DEFAULT_DRIVERS`` on first use).  Change a
driver in the JSON file (or pass ``--set path=value`` on the CLI) and run::

    py -X utf8 pipeline.py regenerate

and the model, audit, workbook, deck and action plan are all rebuilt from the
same numbers.  No output generator contains a hard-coded forecast figure.
"""
from __future__ import annotations

import copy
import json
from pathlib import Path

DRIVERS_PATH = Path(__file__).resolve().parent.parent / "blil_drivers.json"


DEFAULT_DRIVERS = {
    "meta": {
        "entity": "Bay Leasing & Investment Limited (BLIL)",
        "short_name": "BLIL",
        "document_title": "BLIL Five-Year Recovery Action Plan",
        "deck_title": "Five-Year Operating Budget",
        "subtitle": "FY2027 - FY2031  |  Standalone (non-consolidated)  |  Recovery, waivers and lending growth",
        "base_date": "30 September 2026",
        "prepared_for": "Board of Directors",
        "prepared_by": "Management",
        "date": "27 December 2026",
        "status": "Strictly confidential - for Board deliberation",
        "unit": "BDT million",
        "currency": "Bangladeshi Taka (BDT)",
        "horizon": "FY2027-FY2031 (July-June fiscal year)",
        "sources": (
            "Budget model and dashboards (30-Sep-2026 accounts; Oct-2026 loan and deposit dashboards); "
            "Input_Files/liability_details.xlsx; Generated_Outputs/BLIL_CashFlow.xlsx; Input_Files/Top 10 Defaulter Updates.xlsx; "
            "Input_Files/Case_Status_November_2026_Consolidated.xlsx; Bangladesh Bank Monthly Economic Trends "
            "(October 2026, data to August 2026); ADB Asian Development Outlook (September 2026)."
        ),
    },
    "years": [2027, 2028, 2029, 2030, 2031],
    "base": {
        "loans": 8566.7,
        "npl": 5248.0,
        "provision": 5222.8,
        "public_deposits": 2649.2,
        "bank_term_deposits": 2256.5,
        "borrowings": 3328.7,
        "cash": 145.8,
        "cash_in_banks": 108.4,
        "cash_in_hand": 37.4,
        "investments": 677.6,
        "fixed_assets": 748.0,
        "other_assets": 1912.3,
        "other_liabilities_incl_provision": 7108.7,
        "equity": -3292.7,
        "tax_loss_carryforward": 3200.0,
        "minimum_capital_requirement": 1000.3,
        "nine_month_pl": {
            "interest_income": 246.7,
            "interest_expense": 427.9,
            "net_interest_income": -181.3,
            "other_operating_income": 81.2,
            "one_off_asset_sale_gain": 80.0,
            "operating_expenses": 67.5,
            "net_loss_after_tax": -167.9,
        },
        "reconciliation_note": (
            "Cash & equivalents of Tk 145.8m = balances with banks Tk 108.4m + cash in hand "
            "Tk 37.4m; cash in hand was reclassified out of 'other assets' so the base balance "
            "sheet ties exactly (prior draft grouped Tk 1,949.7m other assets alongside cash, "
            "overstating assets by Tk 37.4m). Other liabilities are Tk 7,108.7m (Tk 0.1m "
            "rounding difference to the PFIMS extract) so assets equal liabilities plus equity."
        ),
    },
    # ------------------------------------------------------------------ drivers
    "disbursement": {
        "total": [750.0, 1500.0, 1700.0, 2000.0, 2300.0],
        "mix": {"Corporate": 0.15, "SME": 0.25, "Retail": 0.30, "Refinance": 0.30},
        "scheme_disbursement": [0.0, 0.0, 0.0, 0.0, 0.0],
        "legacy_amortisation": 0.12,
        "core_amortisation": 0.25,
        "scheme_amortisation": 0.15,
        "new_npl_formation_pct": 0.02,
    },
    "npl": {
        "write_off": [300.0, 300.0, 300.0, 300.0, 300.0],
        "provision_top_up_charge": [10.0, 5.0, 0.0, 20.0, 40.0],
        "write_off_names": ["Mahbub Spinning Ltd."],
        "write_off_memo": "BLI Capital Ltd. is a subsidiary and sits outside the standalone loan book (memo only).",
    },
    "funding": {
        "public_deposit_collection": [500.0, 750.0, 1000.0, 1250.0, 1450.0],
        "public_deposit_encashment": [367.0, 450.0, 520.0, 575.0, 600.0],
        "corporate_share": 0.60,
        "individual_share": 0.40,
        "bank_liability_repayment": [400.0, 250.0, 250.0, 175.0, 125.0],
        "new_bank_borrowings": [0.0, 0.0, 0.0, 0.0, 0.0],
        "funding_facility_share": 1.0,
        "new_funding_cost": [0.125, 0.120, 0.115, 0.115, 0.115],
        "capital_injection": [0.0, 0.0, 0.0, 0.0, 0.0],
        "refinance_share": 0.80,
        "refinance_cost": 0.050,
        "renewal_rate": 0.80,
        "encashment_rate": 0.10,
    },
    "pricing": {
        "lending_yield": [0.145, 0.140, 0.135, 0.135, 0.135],
        "cost_of_funds": [0.125, 0.120, 0.115, 0.115, 0.115],
        "scheme_yield": 0.0,
        "treasury_yield": 0.07,
        "other_income_pct_of_disbursement": 0.015,
        "dividend_income": [50.0, 55.0, 60.0, 65.0, 70.0],
    },
    "costs": {
        "base_opex": [94.5, 99.2, 104.2, 109.4, 114.9],
        "team_size": 50,
        "team_existing": 9,
        "team_cost_monthly_m": 1.0,
        "team_cost_growth": 0.12,
    },
    "treasury_and_tax": {
        "cash_conversion": 0.95,
        "cash_floor": 300.0,
        "tax_rate": 0.30,
    },
    # --------------------------------------------------------- borrower pipeline
    "borrowers": [
        {"name": "Fahami Group", "outstanding": 559.3, "npl_share": 0.0809, "pipeline": 180.0,
         "status": "Multiple Artha Rin (1596-1601/23) & NI Act (671-691/24); charge hearings Dec-26; warrants Sep-26",
         "action": "Negotiation; client deposited Tk 600,000 on November-December 2026; balance waiver under discussion; committed to pay Tk 180 million within 2027"},
        {"name": "Aman Group", "outstanding": 481.9, "npl_share": 0.0697, "pipeline": 480.0,
         "status": "NI Act 1723/23 witness 25.11.26; Artha Rin 630/2026 written statement 24.11.26; willful defaulter",
         "action": "Tk 480m payable in 8 years by EMI after waiver of interest and charges"},
        {"name": "Fazlul Huq", "outstanding": 292.9, "npl_share": 0.0424, "pipeline": 155.0,
         "status": "NI Act 826/24; warrants transferred Sep-26; SR 15.09.26; Artha Rin 19/2026 expert hearing 14.09.26",
         "action": "Tk 155m payable within 12 months - flagged slippage risk"},
        {"name": "Shahin Sultana China", "outstanding": 222.3, "npl_share": 0.0322, "pipeline": 200.0,
         "status": "Safai witness 31.01.27; judgment 25.11.26; charge hearings Jan-27; trials Jan-Feb-27; two session court transfers",
         "action": "Tk 15m in 2027; Tk 185m in 2028"},
        {"name": "R.R. Developers Co Ltd", "outstanding": 206.2, "npl_share": 0.0298, "pipeline": 74.0,
         "status": "NI Act: Jera 06.09.26; charge 10.01.27; trials 07.10.26 (x2)",
         "action": "Tk 74m payable by June 2027"},
        {"name": "Mahbub Spinning Ltd.", "outstanding": 184.3, "npl_share": 0.0267, "pipeline": 0.0,
         "status": "Stay 16.09.25; judgments 13.09.26 & 30.11.26; Artha Rin 1241 for report 02.08.26",
         "action": "Write-off candidate; recovery handled by separate write-off unit"},
        {"name": "Helvetia Fast Food", "outstanding": 164.7, "npl_share": 0.0238, "pipeline": 0.0,
         "status": "Money Loan Court, Penal Code, NI Act (20+ cases); cross-exams 29.10.26 & 01.12.26",
         "action": "Litigation track; execution after judgment"},
        {"name": "Aftab Automobiles", "outstanding": 155.6, "npl_share": 0.0225, "pipeline": 0.0,
         "status": "NI Act 1610/24 transferred (W.P & A); warrant 09.09.26; Artha Rin 06/26 ex-parte hearing 12.10.26",
         "action": "Litigation track; warrant execution monitoring"},
        {"name": "Padma Group", "outstanding": 326.2, "npl_share": 0.0472, "pipeline": 323.8,
         "status": "NI Act 410 warrant 09.09.26; Artha Rin 1585/25 written statement 17.09.26",
         "action": "Tk 323.8m (Tk 323,800,000) by June 2027 via sale of mortgaged asset; waiver of balance under discussion"},
    ],
    "other_pipeline": [
        {"name": "C & B Corporation", "amount": 50.0},
        {"name": "Lucky Feed", "amount": 150.0},
        {"name": "Max", "amount": 80.0},
        {"name": "Brothers Plastic", "amount": 65.0},
        {"name": "Furnitec", "amount": 60.0},
    ],
    # -------------------------------------------------------------- market data
    "market": {
        "sources": (
            "Bangladesh Bank, Monthly Economic Trends, October 2026 (data to August 2026); "
            "ADB, Asian Development Outlook, September 2026; BBS provisional GDP; "
            "Legal Intelligence Platform (bd_economy_section - Bangladesh Bank / BBS / MoF / IMF)."
        ),
        "macro": [
            ["Real GDP growth (%)", "3.5", "4.1", "4.0", "BBS FY2026; ADB 3.7% / 4.0%"],
            ["Nominal GDP (Tk trillion)", "55.15", "61.20", "-", "+11.0% nominal; deflator 6.6%"],
            ["Financial & insurance GVA (Tk bn)", "1,795.6", "1,981.0", "-", "3.24% of GDP; +10.3% nominal"],
            ["Inflation - 12-month average (%)", "10.03", "8.68", "9.00", "FY2027 to Sep: 8.66%; ADB 9.0%"],
            ["Inflation - point-to-point (%)", "8.48", "9.16", "8.34", "Sep-26; food 7.22, non-food 9.30"],
            ["Exports / imports (US$ bn)", "48.3 / 68.4", "48.4 / 75.2", "-", "Deficit US$26.9bn (FY2025: 20.1)"],
            ["Gross FX reserves (US$ bn)", "31.77", "37.58", "36.01", "BPM6: 26.7 / 32.9 / 31.2"],
            ["Exchange rate (Tk per US$)", "122.8", "122.8", "123.0", "Flat for two years"],
            ["Policy repo rate (%)", "-", "-", "6.00", "Bangladesh Bank (to Jun-2025)"],
            ["Worker remittances (US$ bn)", "-", "-", "23.5", "Bangladesh Bank, FY2024"],
            ["Fiscal deficit (% of GDP)", "-", "-", "4.8", "Ministry of Finance, FY2024"],
            ["Public debt-to-GDP (%)", "-", "-", "38.2", "IMF Article IV, 2024"],
        ],
        "banks": [
            ["Scheduled banks", "61", "61", "61", "DMBs = 61 scheduled banks + BSBL"],
            ["Branches", "11,372", "11,425", "11,425", "Private banks 5,972 of total"],
            ["Broad money M2 (Tk trillion)", "21.75", "24.16", "24.52", "+11.1% in FY2026"],
            ["Credit to private sector (Tk trillion)", "17.38", "18.17", "18.21", "+4.5%: lending stalled"],
            ["Credit to government (net, % change)", "14.8", "34.5", "3.2", "FY2026 +34.5%"],
            ["DMB deposits (Tk trillion)", "20.30", "22.47", "22.97", "+10.7%: funding available"],
            ["Credit / deposit ratio (%)", "115.2", "115.7", "114.4", "System ratio"],
            ["Excess reserves (Tk bn)", "46.9", "155.8", "108.8", "3.3x in FY2026: no lending appetite"],
        ],
        "rates": [
            ["Bank rate", "4.00", "4.00", "4.00", "Unchanged since 14 Jan 2024"],
            ["Call money (monthly average)", "10.14", "9.90", "8.84", "Sep-2026; -130bp in three months"],
            ["Bank deposit rate (weighted)", "6.26", "6.16", "6.16", "2.5 pts below inflation"],
            ["Bank lending rate (weighted)", "12.08", "11.86", "11.83", "Spread 5.67 pts"],
            ["NBFI deposit rate (weighted)", "10.68", "10.11", "9.99", "29 deposit-taking NBFIs"],
            ["NBFI lending rate (weighted)", "13.89", "13.76", "13.64", "Spread 3.65 pts"],
            ["5-year Bangladesh Sanchayapatra", "11.28", "11.28", "11.28", "Retail alternative to term deposits"],
            ["20-year T-bond cut-off yield", "-", "10.35", "8.87", "10 Jun-26 and 2 Sep-26 auctions"],
        ],
        "benchmarks": {
            "bank_deposit": 0.0616,
            "nbfi_deposit": 0.0999,
            "bank_lending": 0.1183,
            "nbfi_lending": 0.1364,
            "nsc_5y": 0.1128,
            "call_money": 0.0884,
            "inflation": 0.0900,
            "repo": 0.0600,
            "private_credit_growth": 0.045,
            "deposit_growth": 0.107,
            "system_credit_deposit": 1.144,
        },
    },
    # -------------------------------------------------------------- governance
    "governance": {
        "actions": [
            ["1", "Constitute the Board Recovery & Resolution Committee (BRRC) with written terms of reference; monthly meetings", "Board", "15 Jan 2027"],
            ["2", "Refresh the baseline: PFIMS to 30 Sep and 31 Dec 2026; validate the 30-Sep-26 base and reconcile the PFIMS-2 cash movement gap", "CFO / Internal Audit", "31 Jan 2027"],
            ["3", "Adopt spending controls: freeze discretionary share purchases, new capex and non-essential spending", "Board", "15 Jan 2027"],
            ["4", "Stand up the dedicated Recovery Unit (named head, case managers, legal support, write-off recovery unit)", "MD / Head of Recovery", "15 Feb 2027"],
            ["5", "Open Bangladesh Bank dialogue: submit the Board-approved plan and request a time-bound capital restoration schedule", "MD / Board", "28 Feb 2027"],
            ["6", "Launch the deposit engine: 41 hires trained, daily scorecard, renewal above 80%", "MD / Deposit Head", "28 Feb 2027"],
            ["7", "Start the 13-week rolling cash forecast with a BRRC-set minimum cash buffer", "Head of Treasury", "15 Jan 2027, then weekly"],
        ],
        "gates": [
            ["G1", "30 June 2027", "Confirm the capital route (equity, term debt or subordinated funding) and the Bangladesh Bank restoration schedule; FY2027 recovery at least 90% of plan", "Scale FY2027-28 disbursement down to deposit growth; BRRC reviews monthly"],
            ["G2", "31 December 2027", "Funding committed for FY2028; recovery within 3 months of plan; capital term sheet signed", "Pause disbursement; accelerate asset-sale and settlement programme"],
            ["G3", "FY2028 budget", "FY2028 funding facility drawn; NPL ratio on plan; provision coverage above floor", "Cut disbursement by a third; hold cash at floor; return to Board"],
            ["G4", "30 June 2029", "Capital restoration plan funded; loan/deposit below 130%; operating loss narrowed as scheduled", "Escalate to Bangladesh Bank; asset monetisation and capital raise"],
        ],
        "resolutions": [
            "Approve this Five-Year Recovery Action Plan (FY2027-FY2031) and its targets, and constitute a Board Recovery & Resolution Committee (BRRC) with monthly reporting.",
            "Mandate management to engage Bangladesh Bank on a time-bound capital restoration schedule and appoint a financial adviser to run the capital-route process; the capital plan is brought forward by 12 months.",
            "Approve immediate controls: a freeze on discretionary share purchases and non-essential spending, and a rule that all asset sales and settlements follow Board-approved floors.",
            "Adopt the decision gates in the governance section, including the fallback if no credible capital route exists by 31 December 2027.",
            "Approve the single-source budget model and require all Board reporting to be regenerated from the same drivers so that any driver change flows through the plan, deck and workbook.",
        ],
    },
    # ------------------------------------------------------- scenario settings
    "scenarios": {
        "base": {"label": "Base plan", "description": "Drivers as approved."},
        "downside": {
            "label": "Downside",
            "description": "Recovery -15%, encashments +10%, deposits -10%, new NPL formation 3%, cost of funds +50bp, opex +8%.",
        },
        "upside": {
            "label": "Upside",
            "description": "Recovery +10%, deposits +10%, encashments -5%, new NPL formation 1.5%, cost of funds -100bp, yield +50bp, opex -5%.",
        },
    },
    "prior_draft_register": {
        "conflicts": [
            ["Borrower count", "Deck and plan said 'ten/10 named borrowers'; source lists 9 groups.", "Standardised to nine named groups; 'Top Ten Defaulter' retained only as source-file title."],
            ["Segment disbursement", "Action-plan text had SME 225->900, Retail 150->600, Refinance 75->300; deck tables used 15/25/30/30 of the total.", "All segment tables and narrative are computed from the mix driver (15/25/30/30)."],
            ["NPL close and ratio", "Prior plan tables mixed Tk 863m / 11.6% with Tk 893m / 10.5%; formation schedule summed to 195 vs 2% of disbursement (165).", "Single roll-forward from drivers: formation = 2% of disbursement; NPL and ratio computed once."],
            ["Five-year NPAT and funding", "Draft showed +Tk 211m NPAT and Tk 2,336m funding in some tables; +Tk 82m and Tk 1,368m in others.", "One computed model now drives both documents; figures in this revision are the model outputs."],
            ["Equity and coverage", "Prior tables showed FY2031 equity of -3,081m and coverage 0.88x, 0.91x and 0.93x in different places.", "Equity rolls forward from base plus NPAT and capital; coverage is one derived series."],
            ["Loan/deposit ratio", "Plan text cited 124% while scorecard/deck showed 108.3%.", "Computed from closing loans over public + bank-term deposits (same definition everywhere)."],
            ["Segment narrative vs tables", "Doc paragraphs quoted old segment amounts while deck 6b-6d tables used the new mix.", "Narrative strings are generated from the same arrays as the tables."],
            ["R.R. Developers amount", "Case status printed 740m payable; borrower table and source say 74m; header also mislabelled BDT cr.", "Standardised to Tk 74m and BDT million on both tables."],
            ["Market comparison table (S5)", "BLIL column repeated market values (yield 13.5%, spread 2.00pts) and banks/NBFIs columns were misaligned.", "Table is computed live from model pricing and market benchmarks."],
            ["Base cash vs balance sheet", "Model started cash at Tk 145.8m while base balance sheet showed bank balances Tk 108.4m and total assets did not tie.", "Cash split disclosed (bank 108.4 + cash in hand 37.4); other assets reduced by 37.4; balance sheet ties."],
            ["Top-nine pipeline total", "Text claimed nine borrowers carried Tk 1,680m, but the nine action plans sum to Tk 1,274m.", "Top-nine pipeline is Tk 1,413m (Aman 480, Padma 323.8, Shahin 200, Fazlul 155, Fahami 180, R.R. 74); other named accounts Tk 405m; residual Tk 232m; total 2,050m."],
            ["Consolidated workbook", "18-sheet consolidated file still held the superseded Tk crore paused-lending plan (different from deck).", "Workbook regenerated from the same single-source model as the deck and this plan."],
            ["Slide notes", "Speaker notes quoted 9,750m disbursement, 14.00->13.25% yield, 1.50-pt spread, 2,336m funding, 10.5% NPL and 0.88x cover.", "Notes regenerated with the same model outputs as the slides."],
            ["Cash-flow line order", "Outflow table showed disbursement 1,500 -> 2,000 -> 1,700 while assumption is 1,500 -> 1,700 -> 2,000.", "Outflow table generated in sequential order; totals recomputed."],
        ],
        "loopholes": [
            ["Earnings quality", "Reported profit is provision release on NPL recovery (non-cash); the operating result is a loss in every year.", "Show operating loss before release separately; require monthly reconciliation of release to cash; Board approves release policy."],
            ["Unpriced funding gap", "Gap was treated as a memo 'requirement' with no liability, no interest cost and no repayment plan.", "Gap is modelled as new funding on the balance sheet with interest cost; funding condition is a decision gate."],
            ["Accrual vs cash", "Model recognised 100% interest income but assumed only 95% cash collection, leaving no interest receivable on the balance sheet.", "Interest receivable and payable are articulated; cash conversion is a driver."],
            ["New NPL formation only on new lending", "2% formation applied only to fresh disbursement; slippage from the legacy/rescheduled book is not in the base case.", "Downside runs 3% formation; monthly migration watch-list and quarterly reclassification audit required."],
            ["Provision stock depletion", "Waivers and write-offs consume provision stock faster than top-up charges; coverage can fall below 0.90x.", "Coverage floor, quarterly provision review and pre-funding provisioning check are Board conditions."],
            ["Write-off scope", "Prior write-off name list mixed BLI Capital (subsidiary) into standalone write-offs.", "Standalone scope excludes subsidiary; BLI Capital carried as a memo only."],
            ["Tax shelter", "Nil tax was hard-coded to a large loss pool without tracking its use.", "Tax loss carry-forward ledger is tracked; tax is computed whenever profits exhaust losses."],
            ["Borrower pipeline arithmetic", "Named pipeline total did not equal the sum of borrower action plans; 740m typo inflated one case 10x.", "Pipeline built bottom-up from borrower drivers; residual is explicit and reconciled to total recovery."],
            ["Hard-coded narrative", "Numerous slide notes and paragraphs held figures from earlier model versions and drifted on revision.", "All narrative numeric tokens are generated from the model; verifier checks key outputs across DOCX and PPTX."],
            ["Funding gap cash plug", "Closing cash was pinned to the Tk 300m floor while the gap was neither funded nor borrowed.", "Balance sheet carries new funding liability; cash waterfall and balance sheet both articulate."],
        ],
        "debug_log": [
            ["Legacy model", "_run(name, o, dec, add, amort_frac) unused signature and dead code.", "Removed; pool roll-forwards are explicit and documented in model.py."],
            ["Legacy model", "tax = min(pb, cum - base_eq_loss) x rate did not maintain a loss ledger and ignored losses in loss years.", "Sequential tax-loss carry-forward ledger with losses added and used; unit-checked."],
            ["Legacy model", "New funding gap omitted from interest expense, borrowings and balance sheet.", "New funding tracked as liability; interest accrued at new_funding_cost; iterative solve for interest/gap circularity."],
            ["Legacy model", "95% cash conversion on interest not reflected as receivable/payable.", "Interest receivable and interest payable rolled forward and included in balance sheet."],
            ["Legacy model", "Base loans 8,570 vs balance sheet 8,566.7 and cash 145.8 vs 108.4 bank balance.", "Base reconciled to 30-Sep-26 accounts; full tie-out check in audit."],
            ["Legacy model", "Segment split and NPL recovery breakdown not tied to total (1,680 vs nine borrowers 1,274).", "Segment mix and borrower pipeline tied to control totals in audit."],
            ["Deck builder", "S5 comparison cells were overwritten with repeated values and misaligned columns.", "Deck rebuilt from scratch from the model; comparison table computed from benchmarks."],
            ["Deck builder", "S11 duplicated page number and missing page box; S35 duplicated paragraph; S12-S21 missing SECTION headers.", "From-scratch renderer emits page numbers, section headers and one body per item; defect scan returns zero."],
            ["Deck builder", "Speaker notes not updated after driver revisions.", "Notes generated from the model as short, computed talking points."],
            ["Workbook builder", "Consolidated workbook was on a different Tk crore paused-lending basis from the deck.", "All workbooks regenerated from the same model on BDT million basis."],
            ["Architecture", "Numbers duplicated in _build_budget.py, _build_pptx.py, _market_context.py and hand-edited docs.", "Single drivers JSON -> model -> audit -> three renderers -> cross-document verifier."],
            ["Verifier", "pipeline verify only checked textual/format defects, not numerical consistency across outputs.", "Added numerical token checks and model integrity assertions."],
        ],
    },
}


def _deep_merge(base, override):
    """Merge override into base (lists replaced wholesale)."""
    out = copy.deepcopy(base)
    for k, v in (override or {}).items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = _deep_merge(out[k], v)
        else:
            out[k] = copy.deepcopy(v)
    return out


def load_drivers(path=DRIVERS_PATH, create=True):
    """Load the driver JSON; create it from defaults if absent.

    ``npl.cash_recovery`` and ``npl.waiver`` are no longer hard-coded
    assumptions: if they are absent from the JSON (defaults or file), they are
    computed from account-wise cash flow (blil_pipeline.npl_cashflow) so the
    model, the SQL layer and the renderers always work from computed values.
    """
    p = Path(path)
    if not p.exists():
        if create:
            p.write_text(json.dumps(DEFAULT_DRIVERS, indent=2, ensure_ascii=False), encoding="utf-8")
        return copy.deepcopy(DEFAULT_DRIVERS)
    data = json.loads(p.read_text(encoding="utf-8"))
    drv = _deep_merge(DEFAULT_DRIVERS, data)
    npl = drv.setdefault("npl", {})
    if "cash_recovery" not in npl or "waiver" not in npl:
        from blil_pipeline.npl_cashflow import compute_npl_from_cashflow

        comp = compute_npl_from_cashflow(drv)
        npl["cash_recovery"] = comp["cash_recovery"]
        npl["waiver"] = comp["waiver"]
    return drv


def save_drivers(drivers, path=DRIVERS_PATH):
    p = Path(path)
    p.write_text(json.dumps(drivers, indent=2, ensure_ascii=False), encoding="utf-8")
    return p


def set_path(obj, path, value):
    """Set a dotted path (list indices allowed) to a JSON-parsed value."""
    keys = []
    for part in path.split("."):
        if "[" in part and part.endswith("]"):
            name, _, rest = part.partition("[")
            keys.append(name)
            keys.append(int(rest[:-1]))
        else:
            keys.append(part)
    cur = obj
    for k in keys[:-1]:
        cur = cur[k]
    cur[keys[-1]] = value


def parse_override(text):
    """Parse ``path=value`` where value is JSON or a plain string."""
    if "=" not in text:
        raise ValueError(f"override must be path=value: {text!r}")
    path, raw = text.split("=", 1)
    try:
        value = json.loads(raw)
    except json.JSONDecodeError:
        value = raw
    return path.strip(), value


def apply_overrides(drivers, overrides):
    out = copy.deepcopy(drivers)
    for item in overrides or []:
        path, value = parse_override(item)
        set_path(out, path, value)
    return out
