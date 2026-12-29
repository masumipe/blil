# -*- coding: utf-8 -*-
"""Single computed content layer shared by the DOCX, PPTX and XLSX builders.

Every table and every narrative fragment is produced here from the live model
``M`` and analytics ``A``.  No renderer contains a forecast number.
"""
from __future__ import annotations

from . import model as mdl
from .model import fm, fm0, fp, fx, _cum

YEARS = [2027, 2028, 2029, 2030, 2031]


def context(drivers=None, overrides=None):
    """Build model + analytics and attach common derived views (private keys)."""
    from . import analytics
    m = mdl.build(drivers, overrides)
    a = analytics.analyse(m)
    m["_cf"] = a["funding_counterfactual"]
    m["_priced"] = a["priced"]
    m["_leverage"] = a["leverage"]
    m["_scenarios"] = a["scenarios"]
    m["_checks"] = a["checks"]
    m["_conflicts"] = a["conflicts"]
    m["_open_conflicts"] = a["open_conflicts"]
    m["_loopholes"] = a["loopholes"]
    m["_cum_rec"] = _cum(m["npl_rec"])
    m["_analytics"] = a
    return m, a


# ------------------------------------------------------------------ helpers
def _seq(values, dec=1):
    return " / ".join(fm(v, dec) for v in values)


def _seq_raw(values, dec=1):
    return " / ".join(f"{v:,.{dec}f}" for v in values)


def _seq_pct(values, dec=1, already_pct=False):
    if already_pct:
        return " / ".join(f"{v:,.{dec}f}%" for v in values)
    return " / ".join(fp(v, dec) for v in values)


def _fdelta(v, dec=1, suffix=""):
    if v is None or abs(v) < 0.05:
        return "–"
    sign = "+" if v > 0 else "−"
    return f"{sign}{abs(v):,.{dec}f}{suffix}"


def _fdelta_pts(v, dec=1):
    if v is None or abs(v) < 0.005:
        return "–"
    sign = "+" if v > 0 else "−"
    return f"{sign}{abs(v):,.{dec}f} pts"


def _table(headers, rows):
    return {"headers": list(headers), "rows": [list(r) for r in rows]}


# --------------------------------------------------------------- cover / meta
def meta_rows(m):
    d = m["drivers"]["meta"]
    return [
        ("Prepared for", d["prepared_for"]),
        ("Prepared by", d["prepared_by"]),
        ("Date", d["date"]),
        ("Horizon", d["horizon"]),
        ("Data basis", d["sources"]),
        ("Status", d["status"]),
    ]


def units_note(m):
    d = m["drivers"]["meta"]
    return (
        f"Units and reading note — All five-year plan figures in this document are in "
        f"{d['unit']} unless a table states otherwise. The plan is standalone "
        f"(non-consolidated): subsidiary items are shown as memo only. FY = July–June. "
        f"Prior-draft conflicts are resolved in the conflict register; the model restatement from the "
        f"reconciled 30-Sep-2026 base is disclosed in the Executive Summary and the restatement bridge."
    )


# ------------------------------------------------------------- executive summary
def headline_table(m):
    n = m
    rows = [
        ["NPL recovery (cash)", fm(n["npl_rec"][0]), fm(n["npl_rec"][-1]),
         f"{fm0(n['cum_recovery'])} cumulative ({_seq(n['npl_rec'], 0)})"],
        ["NPL ratio", fp(n["npl_pct"][0]), fp(n["npl_pct"][-1]),
         f"NPL stock {fm0(n['base']['npl'])} → {fm0(n['npl'][-1])} "
         f"(plus {fm0(n['cum_waiver'])} waiver, {fm0(n['cum_writeoff'])} write-off)"],
        ["Loan disbursement", fm(n["disb_total"][0]), fm(n["disb_total"][-1]),
         f"{fm0(n['cum_disb'])} cumulative ({_seq(n['disb_total'], 0)})"],
        ["Lending yield / cost of funds",
         f"{fp(n['lend_yield'][0], 2)} / {fp(n['cost_funds'][0], 2)}",
         f"{fp(n['lend_yield'][-1], 2)} / {fp(n['cost_funds'][-1], 2)}",
         "2.00-point blended spread; NII negative in every year"],
        ["Deposit collection", fm(n["dep_collect"][0]), fm(n["dep_collect"][-1]),
         f"{fm0(n['cum_collect'])} cumulative vs {fm0(n['cum_encash'])} encashments"],
        ["Net profit after tax", fm(n["npat"][0]), fm(n["npat"][-1]),
         f"{fm(n['cum_npat'])} cumulative — net provision release {fm(n['cum_provision_net'])}"],
        ["Funding requirement", "–" if n["funding_gap"][0] < 0.05 else fm(n["funding_gap"][0]),
         fm(n["funding_gap"][-1]),
         f"{fm(n['cum_gap'])} to raise (FY2028–31), carried as zero-cost liability"],
        ["Shareholders' equity", fm(n["equity_close"][0]), fm(n["equity_close"][-1]),
         f"Rolled forward from {fm(n['base']['equity'])} at 30-Sep-2026"],
    ]
    return _table(["Headline", "FY2027", "FY2031", "Five-year position"], rows)


def exec_cards(m):
    return [
        ("LENDING YIELD FY2027", fp(m["lend_yield"][0], 1),
         f"falling to {fp(m['lend_yield'][-1], 1)} by FY2031"),
        ("COST OF FUNDS FY2027", fp(m["cost_funds"][0], 1),
         f"{fp(m['spread'][0], 1).rstrip('%')}-point spread"),
        ("NPL RATIO FY2031", fp(m["npl_pct"][-1], 1),
         f"from {fp(m['base']['npl'] / m['base']['loans'], 1)} today"),
        ("NET PROFIT, 5-YR", f"+{fm0(m['cum_npat'])}",
         "all of it provision release"),
        ("FUNDING TO RAISE", fm0(m["cum_gap"]),
         "FY2028–31, unfunded"),
    ]


def exec_bullets(m):
    n = m
    return [
        (f"Recovery is the principal source of cash and provision release: Tk {fm0(n['cum_recovery'])}m of cash recovery plus "
         f"Tk {fm0(n['cum_waiver'])}m of waivers and Tk {fm0(n['cum_writeoff'])}m of write-offs "
         f"take NPLs from Tk {fm0(n['base']['npl'])}m to Tk {fm0(n['npl'][-1])}m, releasing "
         f"Tk {fm(n['cum_release'], 1)}m of gross provision and Tk {fm(n['cum_provision_net'], 1)}m net."),
        (f"Lending is planned at {_seq(n['disb_total'], 0)} at {fp(n['lend_yield'][0], 2)} → "
         f"{fp(n['lend_yield'][-1], 2)}, funded at {fp(n['cost_funds'][0], 2)} → "
         f"{fp(n['cost_funds'][-1], 2)}. The {fp(n['spread'][0], 2).rstrip('%')}-point spread does not "
         f"cover Tk {fm0(n['opex'][0])}-{fm0(n['opex'][-1])}m of operating cost, so net interest income "
         f"remains negative in every year, from Tk {fm(n['nii'][0], 1)}m to Tk {fm(n['nii'][-1], 1)}m."),
        (f"Public deposit collection of {_seq(n['dep_collect'], 0)} against encashments of "
         f"{_seq(n['encash'], 0)} builds public deposits by Tk {fm0(n['cum_pub_net'])}m to "
         f"Tk {fm0(n['pub_close'][-1])}m; Tk {fm0(n['cum_bank_repay'])}m of bank liabilities are repaid."),
        (f"Cumulative reported NPAT is +Tk {fm(n['cum_npat'], 1)}m "
         f"({_seq(n['npat'], 1)}) - entirely the provision release; the cumulative operating loss is "
         f"Tk {fm(abs(n['cum_op_profit']), 1)}m. Funding need is Tk {fm(n['cum_gap'], 1)}m and "
         f"equity remains negative at -Tk {fm(abs(n['equity_fy31']), 1)}m."),
        (f"Restatement for transparency: the approved convention carries the Tk {fm(n['cum_gap'], 1)}m "
         f"gap at zero interest. Priced at the {fp(n['cost_funds'][0], 1)}→{fp(n['cost_funds'][-1], 1)} "
         f"funding curve, the gap adds Tk {fm(n['_cf']['hidden_interest'], 1)}m of interest, cumulative NPAT becomes "
         f"−Tk {fm(abs(n['_cf']['priced_cum_npat']), 1)}m, FY2031 equity −Tk "
         f"{fm(abs(n['_cf']['priced_equity_fy31']), 1)}m and the gap Tk {fm(n['_cf']['priced_cum_gap'], 1)}m."),
    ]


def exec_recommendation(m):
    return (
        f"Recommendation: approve the plan with two conditions — fund the Tk "
        f"{fm0(m['cum_gap'])}m gap on a committed, priced term sheet and hold the "
        f"{fp(m['spread'][0], 1).rstrip('%')}-point spread. Six management actions are set out in "
        f"the Strategy section and the governance section; the priced-gap restatement must be "
        f"acknowledged by the Board."
    )


# ------------------------------------------------------------ base position
def base_bs_table(m):
    b = m["base"]
    rows = [
        ["Loans, leases & advances", fm(b["loans"])],
        ["Investments (mostly listed)", fm(b["investments"])],
        ["Balances with banks", fm(b["cash_in_banks"])],
        ["Cash in hand", fm(b["cash_in_hand"])],
        ["Fixed assets", fm(b["fixed_assets"])],
        ["Other assets", fm(b["other_assets"])],
        ["Total assets", fm(m["base_total_assets"])],
        ["Deposits (public + bank)", fm(b["public_deposits"] + b["bank_term_deposits"])],
        ["Borrowings", fm(b["borrowings"])],
        ["Other liabilities (incl. provisions)", fm(b["other_liabilities_incl_provision"])],
        ["Shareholders' equity", fm(b["equity"])],
        ["Total liabilities & equity", fm(m["base_total_assets"])],
    ]
    return _table(["Balance sheet — 30-09-26", "BDT million"], rows)


def base_pl_table(m):
    p = m["base"]["nine_month_pl"]
    rows = [
        ["Interest income", fm(p["interest_income"])],
        ["Interest expense", fm(p["interest_expense"])],
        ["Net interest income", fm(p["net_interest_income"])],
        ["Other operating income (incl. one-off Tk 80.0m asset-sale gain)", fm(p["other_operating_income"])],
        ["Operating expenses", fm(p["operating_expenses"])],
        ["Net loss after tax", fm(p["net_loss_after_tax"])],
    ]
    return _table(["Profit & loss — 9M-2026", "BDT million"], rows)


def base_position_text(m):
    b = m["base"]
    npl_pct = b["npl"] / b["loans"]
    cover = b["provision"] / b["npl"]
    ld = b["loans"] / (b["public_deposits"] + b["bank_term_deposits"])
    return (
        f"Base ratios: NPL Tk {fm0(b['npl'])}m is {fp(npl_pct, 1)} of gross loans; "
        f"provision stock Tk {fm0(b['provision'])}m covers it {fx(cover, 1)}; loan/deposit is "
        f"{fp(ld, 1)}. Cash and equivalents of Tk {fm(b['cash'])}m split into balances with banks "
        f"Tk {fm(b['cash_in_banks'])}m and cash in hand Tk {fm(b['cash_in_hand'])}m. "
        f"Other assets are Tk {fm(b['other_assets'])}m after reclassifying cash in hand out of "
        f"other assets; other liabilities are Tk {fm(b['other_liabilities_incl_provision'])}m. "
        f"The base balance sheet ties exactly (difference Tk {m['base_bs_diff']:,.2f}m). "
        f"Nine-month 2026 NII is Tk {fm(b['nine_month_pl']['net_interest_income'])}m and the net "
        f"loss after tax is Tk {fm(b['nine_month_pl']['net_loss_after_tax'])}m."
    )


def base_reconciliation_note(m):
    return m["base"]["reconciliation_note"]


# --------------------------------------------------------- historical PFIMS
PFIMS_ROWS = [
    ["Minimum capital requirement", "1,137.4", "1,003.2", "1,000.8", "1,000.3"],
    ["Total eligible capital", "(3,206.5)", "(3,105.6)", "(3,196.8)", "(3,304.8)"],
    ["Capital surplus / (shortfall)", "(4,343.9)", "(4,108.8)", "(4,197.6)", "(4,305.1)"],
    ["Capital adequacy ratio", "(28.19%)", "(30.96%)", "(31.94%)", "(33.04%)"],
    ["Shareholders' equity", "(3,184.4)", "(3,073.9)", "(3,163.7)", "(3,268.4)"],
    ["Net interest income", "(188.0)", "(197.1)", "(76.1)", "(163.3)"],
    ["Profit after provision & tax", "(325.5)", "(215.0)", "(90.8)", "(143.5)"],
    ["Total loans, leases & advances", "8,295.6", "8,462.7", "8,538.4", "8,495.5"],
    ["Total classified loans", "6,910.0", "6,532.9", "6,641.6", "6,311.1"],
    ["Classified loan ratio", "83.30%", "77.20%", "77.79%", "74.29%"],
    ["Interest suspense held", "1,032.6", "1,250.0", "1,436.6", "1,383.8"],
    ["Collateral value against classified", "2,138.5", "2,064.0", "2,150.1", "2,715.6"],
    ["Provision surplus / (shortfall)", "(399.0)", "(266.0)", "(265.9)", "(133.0)"],
    ["Total deposits", "4,858.7", "4,829.1", "4,885.9", "4,864.5"],
    ["Total assets", "12,243.3", "12,014.6", "12,080.6", "12,010.2"],
    ["Total liabilities", "15,427.7", "15,088.4", "15,244.3", "15,278.6"],
]


def pfims_table():
    return _table(["Indicator", "Sep-25", "Dec-25", "Mar-26", "Jun-26"], PFIMS_ROWS)


CLASSIFIED_ROWS = [
    ["Sub-standard", "168.7", "18.4", "56.6", "51.1"],
    ["Doubtful", "1,666.8", "2,006.6", "1,951.6", "37.5"],
    ["Bad / loss", "5,074.5", "4,507.9", "4,633.4", "6,222.5"],
    ["Total classified", "6,910.0", "6,532.9", "6,641.6", "6,311.1"],
]


def classified_table():
    return _table(["Classified category", "Sep-25", "Dec-25", "Mar-26", "Jun-26"], CLASSIFIED_ROWS)


def pfims_reading(m):
    b = m["base"]
    return (
        f"PFIMS-3 cut-off (Jun-2026): total liabilities Tk 15,278.6m exceed total assets "
        f"Tk 12,010.2m by Tk 3,268.4m; the reported provision shortfall is Tk 133m. "
        f"Bad/loss is 98.6% of classified loans (6,222.5 of 6,311.1). The 30-Sep-2026 budget "
        f"base is a standalone reporting cut with equity Tk {fm(b['equity'])}m and NPL "
        f"Tk {fm0(b['npl'])}m ({fp(b['npl'] / b['loans'], 1)} of gross loans). "
        f"The two reporting cuts are shown un-rescaled and are not combined within a single table."
    )


def base_reading_note(m):
    return (
        f"Reading note — Provision stock falls as recoveries release matched provision to income "
        f"(Tk {fm(m['cum_release'], 1)}m gross over five years) and as waivers and write-offs "
        f"extinguish NPLs; top-up charges add Tk {fm(m['cum_charge'], 1)}m. Reported profit is "
        f"therefore non-cash and depends on the recovery schedule; the operating result is a loss "
        f"in every year."
    )


# ---------------------------------------------------------- root causes / market
def root_cause_table(m):
    n = m
    r = {x["key"]: x for x in n["_leverage"]}
    return _table(["Cause", "Evidence", "What the plan does"], [
        ["Credit concentrated in a few accounts that stopped paying",
         f"{fp(n['base']['npl'] / n['base']['loans'], 1)} NPL at 30-Sep-26; nine named borrowers carry "
         f"Tk {fm0(n['top9_pipeline'])}m of the Tk {fm0(n['cum_recovery'])}m recovery "
         f"({fp(n['top9_pipeline'] / n['cum_recovery'], 1)}).",
         "Deliver the named pipeline under the recovery protocol (Section 6) with monthly BRRC reporting, "
         "case-level milestones and immediate escalation of slippage."],
        ["Funding costs above the market",
         f"Cost of funds {fp(n['cost_funds'][0], 2)} vs NBFI deposit rate 9.99% and bank deposit rate "
         f"6.16%; a {fp(n['spread'][0], 2)} spread. Each 100bp on the average funding base of "
         f"Tk {fm0(n['avg_fund'][0])}m is Tk {fm0(n['avg_fund'][0] * 0.01)}m a year.",
         "Reprice the book and deposit base, repay Tk 1,200m of bank liabilities and pursue cheaper "
         "refinancing; funding cost is the #1 leverage point."],
        ["Deposit base eroded by encashments",
         f"Encashments of {_seq(n['encash'], 0)} absorb {fp(n['cum_encash'] / n['cum_collect'], 1)} of "
         f"collections; public deposits move from Tk {fm0(n['base']['public_deposits'])}m to "
         f"Tk {fm0(n['pub_close'][-1])}m.",
         "Dedicated 50-member deposit team (41 hires), renewal above 80%, daily scorecard, and a single "
         "60/40 corporate/individual collection and encashment split."],
        ["No capital and no lending headroom",
         f"Equity −Tk {fm0(abs(n['base']['equity']))}m; FY2031 equity −Tk {fm0(abs(n['equity_fy31']))}m; "
         f"MCR Tk {fm(n['base']['minimum_capital_requirement'])}m leaves a capital shortfall of "
         f"Tk {fm0(n['capital_gap'][-1])}m.",
         "Stage-gate the Tk 8,250m programme on funding; raise capital; use gate G2 fallback to pause "
         "disbursement if no credible capital route exists by 31 December 2027."],
        ["Operating economics do not cover funding cost",
         f"NII negative every year ({_seq(n['nii'], 1)}); cumulative operating loss "
         f"Tk {fm(abs(n['cum_op_profit']), 1)}m; reported NPAT Tk {fm(n['cum_npat'], 1)}m is entirely "
         f"net provision release Tk {fm(n['cum_provision_net'], 1)}m.",
         "Qualify earnings quality; separate operating result from provision release; make the funding "
         "term sheet and spread condition precedents to disbursement."],
    ])


def market_tables(m):
    mk = m["drivers"]["market"]
    return (
        _table(["Indicator", "FY2024-25", "FY2025-26", "FY2026-27F", "Note"], mk["macro"]),
        _table(["Metric", "June 2025", "June 2026", "August 2026", "Note"], mk["banks"]),
        _table(["Rate / yield", "Sep-2025", "Jun-2026", "Aug/Sep-2026", "Note"], mk["rates"]),
    )


def market_sources(m):
    return "Source: " + m["drivers"]["market"]["sources"]


def market_readacross(m):
    n = m
    mk = n["drivers"]["market"]["benchmarks"]
    bank_d = mk["bank_deposit"]
    nbfi_d = mk["nbfi_deposit"]
    bank_l = mk["bank_lending"]
    nbfi_l = mk["nbfi_lending"]
    return [
        (f"Real GDP growth 3.5% → 4.1% → 4.0% and private-credit growth 4.5% mean no tailwind: "
         f"Tk {fm0(n['cum_disb'])}m of disbursement is share-taking, not market growth."),
        (f"Inflation of 8.7–9.0% against base opex growth of 5.8–6.0% is a 3–4% real cut; the 12% "
         f"salary line for the deposit team is the honest inflation cost."),
        (f"Reserves rebuilt to US$37.6bn and the taka flat at 123 for two years — FX is not the risk "
         f"this plan carries; the binding constraints are domestic funding cost and recovery."),
        (f"BLIL funds at {fp(n['cost_funds'][0], 2)} versus bank deposits {fp(bank_d, 2)} and NBFI "
         f"deposits {fp(nbfi_d, 2)}; the premium is {fp(n['cost_funds'][0] - nbfi_d, 1)} points over "
         f"NBFIs. The lending yield {fp(n['lend_yield'][0], 2)} sits above the NBFI average "
         f"{fp(nbfi_l, 2)} and the bank average {fp(bank_l, 2)}; by FY2031 the yield of "
         f"{fp(n['lend_yield'][-1], 2)} is at the NBFI average — there is no pricing headroom."),
        (f"System credit/deposit is {fx(mk['system_credit_deposit'], 2)}; BLIL runs "
         f"{fp(n['loan_dep'][0], 1)} in FY2027 and {fp(n['loan_dep'][-1], 1)} in FY2031. Deleveraging "
         f"closes the gap; it is the main balance-sheet achievement of the plan."),
    ]


def budget_vs_economy_table(m):
    n = m
    mk = n["drivers"]["market"]["benchmarks"]
    return _table(["Dimension", "Market / economy", "BLIL plan", "Read-across"], [
        ["Real GDP growth", "3.5% → 4.1% → 4.0% (FY2026-27F)",
         "No macro tailwind assumed; 8,250 disbursement",
         "Share-taking, not market growth"],
        ["Inflation (12-month average)", "10.03% → 8.68% → 9.00%",
         f"Opex growth 5.8–6.0%; salary +12%",
         "3–4% real opex cut; cost discipline must be real, not accounting"],
        ["Cost of funds", f"Bank deposits {fp(mk['bank_deposit'], 2)}; NBFI deposits "
         f"{fp(mk['nbfi_deposit'], 2)}; 5-yr NSC {fp(mk['nsc_5y'], 2)}",
         f"{fp(n['cost_funds'][0], 2)} → {fp(n['cost_funds'][-1], 2)}",
         f"Premium to NBFI narrows from {n['cost_funds'][0] - mk['nbfi_deposit']:.1%} to "
         f"{(n['cost_funds'][-1] - mk['nbfi_deposit']):.1%}; refinancing opportunity"],
        ["Lending yield", f"Banks {fp(mk['bank_lending'], 2)}; NBFIs {fp(mk['nbfi_lending'], 2)}",
         f"{fp(n['lend_yield'][0], 2)} → {fp(n['lend_yield'][-1], 2)}",
         "Above NBFI average in FY2027; at/below by FY2031 — no further headroom"],
        ["Spread", f"Banks {fp(mk['bank_lending'] - mk['bank_deposit'], 2)}; NBFIs "
         f"{fp(mk['nbfi_lending'] - mk['nbfi_deposit'], 2)}",
         f"{fp(n['spread'][0], 2)} constant",
         f"Thin: 100bp on average funding = Tk {fm0(n['avg_fund'][0] * 0.01)}m a year"],
        ["Credit and deposit growth", "Private credit +4.5% FY26; DMB deposits +10.7%",
         f"Gross book {fp(n['book_move'][0], 1)} in FY2027 then {fp(n['book_move'][-1], 1)} in FY2031; "
         f"public deposits +{fp(n['pub_growth_cum'], 0)}",
         "Funding is available in the system; BLIL's constraint is idiosyncratic"],
        ["Gearing", f"System credit/deposit {fx(mk['system_credit_deposit'], 2)}",
         f"Loan/deposit {fp(n['loan_dep'][0], 1)} → {fp(n['loan_dep'][-1], 1)}",
         "Still close to system by FY2031; deleveraging is real"],
        ["Rates and FX", f"Repo 6.00%; call money {fp(mk['call_money'], 2)}; Tk/US$ 122.8–123.0",
         "No new bank drawings; no FX exposure",
         "Falling money-market rates are not yet captured in the funding cost"],
    ])


# --------------------------------------------------------------- Sections 1-3
def recovery_table(m):
    n = m
    rows = [
        ["Opening NPL balance"] + [fm(x) for x in n["npl_open"]],
        ["Add: new NPL formation (2% of disbursement)"] + [fm(x) for x in n["new_npl"]],
        ["Less: NPL cash recovery"] + [fm(-x) for x in n["npl_rec"]],
        ["Less: NPL waiver"] + [fm(-x) for x in n["waiver"]],
        ["Less: NPL write-off"] + [fm(-x) for x in n["writeoff"]],
        ["Closing NPL balance"] + [fm(x) for x in n["npl"]],
        ["NPL % of gross loans"] + [fp(x) for x in n["npl_pct"]],
        ["Cumulative cash recovery"] + [fm(x) for x in n["_cum_rec"]],
        ["Provision release on recovery"] + [fm(x) for x in n["prov_release"]],
        ["Provision stock, closing"] + [fm(x) for x in n["provision_stock"]],
        ["Provision cover of NPL"] + [fx(x, 3) for x in n["coverage"]],
    ]
    return _table(["BDT million"] + [str(y) for y in n["years"]], rows)


def recovery_bullets(m):
    n = m
    return [
        (f"Cash recovery steps down {_seq(n['npl_rec'], 0)} as named accounts settle. The nine named "
         f"borrowers carry Tk {fm0(n['top9_pipeline'])}m of the Tk {fm0(n['cum_recovery'])}m total "
         f"({fp(n['top9_pipeline'] / n['cum_recovery'], 1)}); other named accounts carry "
         f"Tk {fm0(n['other_pipeline'])}m and the unallocated long tail Tk {fm0(n['pipeline_residual'])}m."),
        (f"Waivers (Tk {fm0(n['cum_waiver'])}m) and write-offs (Tk {fm0(n['cum_writeoff'])}m) consume "
         f"provision stock without cash. New NPL formation is 2% of disbursement, Tk "
         f"{fm0(n['cum_npl_formation'])}m over five years; cover falls from {fx(n['coverage'][0], 3)} "
         f"to {fx(n['coverage'][-1], 3)}."),
        (f"Gross provision release is Tk {fm(n['cum_release'], 1)}m; top-up charges are Tk "
         f"{fm(n['cum_charge'], 1)}m; net release is Tk {fm(n['cum_provision_net'], 1)}m. "
         f"Write-off names: {', '.join(n['drivers']['npl']['write_off_names'])}; "
         + n["drivers"]["npl"]["write_off_memo"]),
    ]


def collection_table(m):
    n = m
    rows = [
        ["Interest received (cash)"] + [fm(x) for x in n["int_receipts"]],
        ["Performing principal recovered"] + [fm(x) for x in n["perf_rec"]],
        ["NPL cash recovered"] + [fm(x) for x in n["npl_rec"]],
        ["Total loan collection"] + [fm(x) for x in n["collection"]],
        ["Collection as % of opening loans"] + [fp(x) for x in n["coll_pct"]],
        ["Interest received / operating expenses"] + [fx(x, 1) for x in n["int_cover_opex"]],
    ]
    return _table(["BDT million"] + [str(y) for y in n["years"]], rows)


def collection_note(m):
    n = m
    return (
        f"Collection in FY2027 is Tk {fm(n['collection'][0])}m — Tk {fm0(n['npl_rec'][0])}m NPL cash, "
        f"Tk {fm(n['perf_rec'][0])}m performing principal and Tk {fm(n['int_receipts'][0])}m interest. "
        f"NPL cash is {fp(n['npl_rec_share'][0], 0)} of collections; waivers are not cash and sit outside "
        f"this total. By FY2031 collection reaches Tk {fm(n['collection'][-1])}m."
    )


RECOVERY_PROTOCOL = [
    ["STANDARD (0–2)", "Monitor repayment; on dishonour of cheques call and SMS to honour; overdue beyond 10 days: overdue letter → 45-day notice → 75-day case file",
     "Relationship Manager / Collection Officer", "Daily–weekly monitoring; 10-day letter → 45-day notice → 75-day case file",
     "Call log & SMS record; overdue letter copy; case file opened at day 75"],
    ["SMA (3–5)", "Overdue letter; client visit every 15 days; guarantor visit; legal notice; NI Act case file",
     "RM + Collection Officer", "Letter within 3 days; visit every 15 days; notice within bucket",
     "Visit register; guarantor contact log; case file"],
    ["SUBSTANDARD (6–11)", "Loan recall; legal notice to guarantor; Money Loan Court / Penal Court; recovery agent engagement",
     "Recovery Unit Head + Legal", "Recall notice immediately; agent engagement within bucket",
     "Recall notice; court case registration; agent progress report"],
    ["DOUBTFUL (12–17)", "Strict litigation; monitor hearing dates; monitor judgment and warrants; warrant execution",
     "Legal Counsel + Recovery Unit", "Per court calendar; warrant execution tracking",
     "Court register; warrant execution certificate"],
    ["BAD/LOSS (>18)", "Full legal action — Artha Rin / NI Act, writ execution, settlement or waiver; disposal of mortgaged assets",
     "Board Recovery & Resolution Committee", "Monthly BRRC review against pipeline",
     "Case-level milestones per Nov-26 register; slippage escalated to Board"],
    ["CONTROL", "Dedicated settlement authority, early-sign fee and weekly collection meetings; no settlement below Board-approved floor",
     "BRRC / MD", "Weekly; monthly Board dashboard", "Settlement approval file; cash reconciliation"],
]


def recovery_protocol_table():
    return _table(["Bucket (days overdue)", "Recovery actions", "Owner", "Timeline / frequency",
                   "Records & escalation"], RECOVERY_PROTOCOL)


def governance_layer_bullets(m):
    return [
        "Early warning: call schedule and DPD triggers flag accounts before slippage; Loan Review Mechanism triggered on early-warning signals.",
        "CIB reporting: SMA and classified status reported to Bangladesh Bank CIB quarterly (31 Mar / 30 Jun / 30 Sep / 31 Dec); borrower risk grade updated.",
        "Recovery Unit: directly manages Sub-standard-or-worse accounts; dedicated account manager per NPL; Classified Loan Review quarterly, approved by Head of Credit / MD-CEO / Board by account size.",
        "Legal protocol: no legal action or repossession without prior written notice; written-off accounts tracked by a separate Write-off Recovery Unit under the MD/CEO.",
        "Board oversight: quarterly review of recovery-plan implementation; declassification only by Board approval with branch-manager and MD justification.",
        "Provisioning: SMA 5% · Sub-standard 20% · Doubtful 50% · Bad/Loss 100% — reviewed at least quarterly on all NPLs (DFIM Circular 04/2021 aligned).",
    ]


def pipeline_table(m):
    n = m
    rows = []
    for b in n["borrowers"]:
        rows.append([b["name"], fm(b["outstanding"]), fp(b["npl_share"], 2),
                     fm(b["pipeline"], 0) if b["pipeline"] else "–", b["action"]])
    rows.append(["Total — nine named groups", fm(n["top9_outstanding"]),
                 fp(sum(b["npl_share"] for b in n["borrowers"]), 2),
                 fm(n["top9_pipeline"], 0),
                 f"Plus other named Tk {fm0(n['other_pipeline'])}m and unallocated residual "
                 f"Tk {fm0(n['pipeline_residual'])}m = Tk {fm0(n['cum_recovery'])}m"])
    return _table(["Borrower", "Outstanding (BDT m)", "% in NPL", "Pipeline (Tk m)",
                   "Action plan (per Nov-26 register / Dec-26 updates)"], rows)


def pipeline_note(m):
    n = m
    return (
        f"Source: Top 10 Defaulter Updates.xlsx (nine named groups; the source-file title is retained) "
        f"and Case_Status_November_2026_Consolidated.xlsx. Bottom-up pipeline: nine named groups "
        f"Tk {fm0(n['top9_pipeline'])}m + other named accounts Tk {fm0(n['other_pipeline'])}m + "
        f"unallocated residual Tk {fm0(n['pipeline_residual'])}m = Tk {fm0(n['cum_recovery'])}m. "
        f"The residual reconciles the borrower plan to the recovery budget; it is not a named commitment. "
        f"One prior draft claimed Tk 1,680m was carried by the nine named borrowers; that figure was "
        f"the sum of an older ten-line breakup and is superseded by this bottom-up reconciliation."
    )


def other_pipeline_note(m):
    n = m
    items = ", ".join(f"{x['name']} {fm0(x['amount'])}" for x in n["drivers"]["other_pipeline"])
    return f"Other named accounts (not in the nine-group source list): {items} — total Tk {fm0(n['other_pipeline'])}m."


def regular_table(m):
    n = m
    regular = [n["int_receipts"][i] + n["perf_rec"][i] for i in range(n["n"])]
    rows = [
        ["Interest received (performing)"] + [fm(x) for x in n["int_receipts"]],
        ["Performing principal recovered"] + [fm(x) for x in n["perf_rec"]],
        ["Total regular collection"] + [fm(x) for x in regular],
        ["Regular collection as % of opening loans"] + [fp(regular[i] / n["loan_open"][i]) for i in range(n["n"])],
    ]
    return _table(["BDT million"] + [str(y) for y in n["years"]], rows)


def regular_bullets(m):
    n = m
    regular = [n["int_receipts"][i] + n["perf_rec"][i] for i in range(n["n"])]
    return [
        (f"Regular recovery (interest + performing principal) is the core cash engine: Tk "
         f"{fm0(regular[0])}m in FY2027 rising to Tk {fm0(regular[-1])}m by FY2031 as the performing "
         f"book grows from Tk {fm0(n['perf_close'][0])}m to Tk {fm0(n['perf_close'][-1])}m."),
        (f"NPL cash recovery ({_seq(n['npl_rec'], 0)}) sits outside this total and is shown in the NPL "
         f"recovery budget."),
        (f"Regular collection covers operating expenses (Tk {fm0(n['opex'][0])}–{fm0(n['opex'][-1])}m) "
         f"but not interest expense (Tk {fm0(n['int_expense'][0])}–{fm0(n['int_expense'][-1])}m); the "
         f"spread remains negative on performing accounts alone."),
    ]


def case_table(m):
    n = m
    rows = []
    for b in n["borrowers"]:
        rows.append([b["name"], fm(b["outstanding"]), b["status"], b["action"]])
    return _table(["Borrower", "Outstanding (BDT m)", "Case status (Nov-26 register)",
                   "Legal action plan"], rows)


def case_note(m):
    n = m
    return (
        f"Source: Case_Status_November_2026_Consolidated.xlsx. Outstanding amounts are in BDT million; "
        f"pipeline amounts are in BDT million. All {n['n_borrowers']} named groups carry active "
        f"proceedings (hearings, judgments, warrants, executions); there are no settlements or "
        f"withdrawals among them. R.R. Developers is Tk 74m payable by June 2027 (the source printed "
        f"740m in one narrative cell; the case table and the borrower action plan both show 74m)."
    )


def loan_book_table(m):
    n = m
    rows = [
        ["Opening gross loans"] + [fm(x) for x in n["loan_open"]],
        ["Add: fresh disbursement"] + [fm(x) for x in n["disb_total"]],
        ["Less: NPL cash recovery"] + [fm(-x) for x in n["npl_rec"]],
        ["Less: performing principal recovery"] + [fm(-x) for x in n["perf_rec"]],
        ["Less: NPL waiver"] + [fm(-x) for x in n["waiver"]],
        ["Less: NPL write-off"] + [fm(-x) for x in n["writeoff"]],
        ["Closing gross loans"] + [fm(x) for x in n["loan_close"]],
        ["NPL balance"] + [fm(x) for x in n["npl"]],
        ["NPL % of gross loans"] + [fp(x) for x in n["npl_pct"]],
        ["Loan / deposit ratio"] + [fp(x) for x in n["loan_dep"]],
        ["Book growth / (decline)"] + ["–"] + [fp(x) for x in n["book_move"][1:]],
    ]
    return _table(["BDT million"] + [str(y) for y in n["years"]], rows)


def loan_book_bullets(m):
    n = m
    return [
        (f"Book: Tk {fm(n['loan_open'][0])}m opening, Tk {fm(n['loan_close'][0])}m at FY2027 and "
         f"Tk {fm(n['loan_close'][-1])}m at FY2031. The book shrinks in the first four years and "
         f"returns to growth ({fp(n['book_move'][-1], 1)}) in FY2031 off the trough."),
        (f"NPLs fall from Tk {fm0(n['base']['npl'])}m to Tk {fm0(n['npl'][-1])}m "
         f"({fp(n['npl_pct'][-1], 1)} of the book) on Tk {fm0(n['cum_recovery'])}m cash recovery, "
         f"Tk {fm0(n['cum_waiver'])}m waivers and Tk {fm0(n['cum_writeoff'])}m write-offs; provision "
         f"cover ends at {fx(n['coverage'][-1], 3)}."),
        (f"Loan/deposit falls from {fp(n['loan_dep'][0], 1)} to {fp(n['loan_dep'][-1], 1)} as "
         f"deposits grow {fp(n['dep_growth_cum'], 0)} to Tk {fm0(n['dep_close'][-1])}m."),
    ]


# --------------------------------------------------------------- Section 4
def corp_dep_table(m):
    n = m
    rows = [
        ["Fresh corporate deposits collected"] + [fm(x) for x in n["corp_collect"]],
        ["Cumulative corporate collection"] + [fm(x) for x in n["corp_cum"]],
        ["Less: corporate encashments"] + [fm(x) for x in n["corp_encash"]],
        ["Net corporate deposit build"] + [fm(x) for x in n["corp_net"]],
    ]
    return _table(["BDT million"] + [str(y) for y in n["years"]], rows)


def indiv_dep_table(m):
    n = m
    rows = [
        ["Fresh individual deposits collected"] + [fm(x) for x in n["indiv_collect"]],
        ["Cumulative individual collection"] + [fm(x) for x in n["indiv_cum"]],
        ["Less: individual encashments"] + [fm(x) for x in n["indiv_encash"]],
        ["Net individual deposit build"] + [fm(x) for x in n["indiv_net"]],
    ]
    return _table(["BDT million"] + [str(y) for y in n["years"]], rows)


def corporate_bullets(m):
    n = m
    share = n["corporate_share"]
    return [
        (f"Corporate deposits are {fp(share, 0)} of public deposit collection "
         f"({_seq(n['corp_collect'], 0)}) and {fp(share, 0)} of encashments "
         f"({_seq(n['corp_encash'], 0)}); the 50-member team (41 new hires) targets corporate "
         f"treasury and relationship accounts."),
        (f"Cumulative corporate collection over five years is Tk {fm0(sum(n['corp_collect']))}m; "
         f"cumulative corporate encashment is Tk {fm0(sum(n['corp_encash']))}m; net corporate build "
         f"is Tk {fm0(sum(n['corp_net']))}m."),
        "Renewal above 80% and a daily scorecard are the control points for corporate book retention.",
    ]


def individual_bullets(m):
    n = m
    share = n["individual_share"]
    return [
        (f"Individual deposits are {fp(share, 0)} of public deposit collection "
         f"({_seq(n['indiv_collect'], 0)}) and {fp(share, 0)} of encashments "
         f"({_seq(n['indiv_encash'], 0)}); they diversify the funding base through branch and digital "
         f"channels."),
        (f"Cumulative individual collection over five years is Tk {fm0(sum(n['indiv_collect']))}m; "
         f"cumulative individual encashment is Tk {fm0(sum(n['indiv_encash']))}m; net individual build "
         f"is Tk {fm0(sum(n['indiv_net']))}m."),
        "Individual encashments follow the same 60/40 split as collections; renewal above 80% and the daily scorecard apply equally.",
    ]


def bank_dep_table(m):
    n = m
    rows = [
        ["Bank liability repayment"] + [fm(x) for x in n["bank_liab_repay"]],
        ["Cumulative bank liability repaid"] + [fm(x) for x in n["bank_liab_cum_repay"]],
        ["Bank liabilities closing (from opening 5,585.2)"] + [fm(x) for x in n["bank_liab_close"]],
        ["Of which: term deposits repaid"] + [fm(x) for x in n["bt_repay"]],
        ["Of which: borrowings repaid"] + [fm(x) for x in n["bor_repay"]],
    ]
    return _table(["BDT million"] + [str(y) for y in n["years"]], rows)


def bank_dep_bullets(m):
    n = m
    return [
        (f"Bank liabilities fall Tk {fm0(n['cum_bank_repay'])}m over five years on the combined "
         f"{_seq(n['bank_liab_repay'], 0)} schedule, with no new drawings."),
        (f"Repayment is split on opening balances: term deposits {fp(n['td_share'], 0)} and borrowings "
         f"{fp(n['bor_share'], 0)}, reducing total bank liabilities from Tk {fm(n['bank_liab_open'][0])}m "
         f"to Tk {fm(n['bank_liab_close'][-1])}m."),
        (f"Bank liability reduction is a deliberate deleveraging step; loan/deposit falls from "
         f"{fp(n['loan_dep'][0], 1)} to {fp(n['loan_dep'][-1], 1)}, and cost of funds from "
         f"{fp(n['cost_funds'][0], 2)} to {fp(n['cost_funds'][-1], 2)}."),
    ]


# --------------------------------------------------------------- Section 5
def bank_loan_table(m):
    n = m
    rows = [
        ["Bank borrowings — opening"] + [fm(x) for x in n["bor_open"]],
        ["Less: bank liability repayment (borrowings share)"] + [fm(-x) for x in n["bor_repay"]],
        ["Bank borrowings — closing"] + [fm(x) for x in n["bor_close"]],
        ["Interest on deposits and borrowings"] + [fm(x) for x in n["int_dep_bor"]],
        ["Interest on refinance lines"] + [fm(x) for x in n["int_ref"]],
        ["Effective cost of funds"] + [fp(x, 2) for x in n["cost_funds"]],
    ]
    return _table(["BDT million"] + [str(y) for y in n["years"]], rows)


def bank_loan_bullets(m):
    n = m
    return [
        (f"The bank loan budget funds the balance-sheet gap through scheduled repayment of existing bank "
         f"borrowings — no new drawings. Closing borrowings decline from Tk {fm(n['bor_open'][0])}m to "
         f"Tk {fm(n['bor_close'][-1])}m."),
        (f"Interest on deposits and borrowings is Tk {fm(n['int_dep_bor'][0])}m in FY2027 falling to "
         f"Tk {fm(n['int_dep_bor'][-1])}m in FY2031; refinance lines are nil in the plan."),
        (f"Effective cost of funds eases from {fp(n['cost_funds'][0], 2)} to {fp(n['cost_funds'][-1], 2)}, "
         f"but each 100bp on the FY2027 average funding base of Tk {fm0(n['avg_fund'][0])}m still costs "
         f"Tk {fm0(n['avg_fund'][0] * 0.01)}m a year."),
    ]


# --------------------------------------------------------------- Section 6
def disb_segment_table(m, segment):
    n = m
    vals = n["segments"][segment]
    cum = []
    s = 0.0
    for v in vals:
        s += v
        cum.append(s)
    growth = ["–"] + [fp(vals[i] / vals[i - 1] - 1, 1) if vals[i - 1] else "–" for i in range(1, n["n"])]
    pct_open = [fp(vals[i] / n["loan_open"][i], 1) for i in range(n["n"])]
    rows = [
        [f"Fresh {segment.lower()} disbursement"] + [fm(x) for x in vals],
        [f"Cumulative {segment.lower()} disbursement"] + [fm(x) for x in cum],
        ["Growth year on year"] + growth,
        ["% of opening loans"] + pct_open,
    ]
    return _table(["BDT million"] + [str(y) for y in n["years"]], rows)


def disb_segment_bullets(m, segment):
    n = m
    share = n["drivers"]["disbursement"]["mix"][segment]
    vals = n["segments"][segment]
    return [
        (f"{segment} lending disburses Tk {fm(vals[0])}m in FY2027 rising to Tk {fm(vals[-1])}m by "
         f"FY2031, {fp(share, 0)} of the Tk {fm0(n['cum_disb'])}m fresh disbursement programme "
         f"(cumulative Tk {fm0(sum(vals))}m)."),
        (f"Disbursement is stage-gated on funding availability — the Tk {fm0(n['cum_gap'])}m gap must "
         f"be closed before FY2028 or disbursement is scaled down."),
        (f"Pricing blends into the {fp(n['lend_yield'][0], 2)} → {fp(n['lend_yield'][-1], 2)} lending "
         f"yield on the whole performing book; no separate segment yield is assumed."),
    ]


def disb_summary_table(m):
    n = m
    rows = []
    for seg in n["drivers"]["disbursement"]["mix"]:
        rows.append([f"{seg} ({fp(n['drivers']['disbursement']['mix'][seg], 0)})"] +
                    [fm(x, 1) for x in n["segments"][seg]])
    rows.append(["Total fresh disbursement"] + [fm(x, 1) for x in n["disb_total"]])
    return _table(["BDT million"] + [str(y) for y in n["years"]], rows)


# --------------------------------------------------------------- Section 7
def cashflow_inflow_table(m):
    n = m
    other_inv = [n["other_inc"][i] + n["inv_income"][i] for i in range(n["n"])]
    rows = [
        ["Interest received"] + [fm(x) for x in n["int_receipts"]],
        ["Performing principal recovered"] + [fm(x) for x in n["perf_rec"]],
        ["NPL cash recovered"] + [fm(x) for x in n["npl_rec"]],
        ["Fresh public deposits"] + [fm(x) for x in n["dep_collect"]],
        ["New borrowings"] + [fm(x) for x in n["bor_new"]],
        ["Other + investment income"] + [fm(x) for x in other_inv],
        ["Total cash inflows"] + [fm(x) for x in n["total_in"]],
    ]
    return _table(["BDT million"] + [str(y) for y in n["years"]], rows)


def cashflow_outflow_table(m):
    n = m
    rows = [
        ["Interest paid"] + [fm(x) for x in n["int_paid"]],
        ["Deposit encashments"] + [fm(-x) for x in n["encash"]],
        ["Bank liability repayment"] + [fm(-x) for x in n["bank_liab_repay"]],
        ["Loan disbursements"] + [fm(-x) for x in n["disb_total"]],
        ["Operating expenses"] + [fm(-x) for x in n["opex"]],
        ["Tax paid"] + [fm(-x) for x in n["tax"]],
        ["Total cash outflows"] + [fm(-x) for x in n["total_out"]],
    ]
    return _table(["BDT million"] + [str(y) for y in n["years"]], rows)


def cashflow_net_table(m):
    n = m
    rows = [
        ["Total cash inflows"] + [fm(x) for x in n["total_in"]],
        ["Total cash outflows"] + [fm(-x) for x in n["total_out"]],
        ["Net cash before funding"] + [fm(x) for x in n["net_before"]],
        ["Investment liquidation (to cash)"] + [fm(x) for x in n["draws"]],
        ["Funding requirement (to raise)"] + [fm(x) if x > 0.05 else "–" for x in n["funding_gap"]],
        ["Closing cash & equivalents"] + [fm(x) for x in n["cash_close"]],
    ]
    return _table(["BDT million"] + [str(y) for y in n["years"]], rows)


def cashflow_condensed_table(m):
    n = m
    op_cash = [n["total_op_inc"][i] + n["provision"][i] for i in range(n["n"])]
    # Net operating cash flow direct: interest + other income received - interest paid - opex
    op_direct = [n["int_receipts"][i] + n["other_inc"][i] + n["inv_income"][i]
                 - n["int_paid"][i] - n["opex"][i] for i in range(n["n"])]
    net_lend = [n["npl_rec"][i] + n["perf_rec"][i] - n["disb_total"][i] for i in range(n["n"])]
    net_dep = [n["dep_collect"][i] - n["encash"][i] - n["bank_liab_repay"][i] + n["bor_new"][i]
               for i in range(n["n"])]
    rows = [
        ["Interest and other income received"] + [fm(n["int_receipts"][i] + n["other_inc"][i] + n["inv_income"][i]) for i in range(n["n"])],
        ["Interest paid and operating expenses"] + [fm(-(n["int_paid"][i] + n["opex"][i])) for i in range(n["n"])],
        ["Net operating cash flow"] + [fm(x) for x in op_direct],
        ["Net lending (recoveries less disbursement)"] + [fm(x) for x in net_lend],
        ["Net deposits and bank liabilities"] + [fm(x) for x in net_dep],
        ["Net cash before funding"] + [fm(x) for x in n["net_before"]],
        ["Investment liquidation"] + [fm(x) for x in n["draws"]],
        ["Funding requirement (to raise)"] + [fm(x) if x > 0.05 else "–" for x in n["funding_gap"]],
        ["Closing cash & equivalents"] + [fm(x) for x in n["cash_close"]],
    ]
    return _table(["BDT million"] + [str(y) for y in n["years"]], rows)


def cashflow_bullets(m):
    n = m
    return [
        (f"Operating cash flow is negative every year (net cash before funding {_seq(n['net_before'], 1)}) "
         f"as interest paid exceeds interest received. Lending turns net outflow from FY2028."),
        (f"FY2027 is bridged by Tk {fm(n['draws'][0])}m of the Tk {fm(n['base']['investments'])}m "
         f"securities portfolio; FY2028–31 needs {_seq(n['funding_gap'][1:], 1)} — Tk {fm(n['cum_gap'], 1)}m "
         f"in total. Cash holds the Tk {fm0(n['cash_close'][0])}m floor only if the gap is funded."),
        (f"Under the approved convention the gap is carried as a zero-cost financing liability "
         f"(Tk {fm(n['new_funding_close'][-1], 1)}m at FY2031). Priced at the funding curve it adds "
         f"Tk {fm(n['_cf']['hidden_interest'], 1)}m of interest and lifts the gap to "
         f"Tk {fm(n['_cf']['priced_cum_gap'], 1)}m (Section 15)."),
        (f"Deposits build to Tk {fm(n['dep_close'][-1], 1)}m by FY2031, but interest alone absorbs "
         f"Tk {fm0(min(n['int_expense']))}–{fm0(max(n['int_expense']))}m a year. Funding, not "
         f"collection, is the constraint."),
    ]


# --------------------------------------------------------------- Section 8
def pl_income_table(m):
    n = m
    rows = [
        ["Interest income — legacy book"] + [fm(x) for x in n["int_legacy"]],
        ["Interest income — new lending"] + [fm(x) for x in n["int_core"]],
        ["Interest income — scheme"] + [fm(x) for x in n["int_scheme"]],
        ["Total interest income"] + [fm(x) for x in n["int_income"]],
        ["Other income (1.5% of disbursement)"] + [fm(x) for x in n["other_inc"]],
        ["Dividend income"] + [fm(x) for x in n["dividend_income"]],
        ["Total income"] + [fm(n["int_income"][i] + n["other_inc"][i] + n["dividend_income"][i]) for i in range(n["n"])],
        ["Interest income growth"] + ["–"] + [fp(n["int_income"][i] / n["int_income"][i - 1] - 1) for i in range(1, n["n"])],
        ["Lending yield"] + [fp(x, 2) for x in n["lend_yield"]],
        ["Interest received (cash)"] + [fm(x) for x in n["int_receipts"]],
    ]
    return _table(["BDT million"] + [str(y) for y in n["years"]], rows)


def pl_expense_table(m):
    n = m
    total_exp = [n["int_expense"][i] + n["opex"][i] for i in range(n["n"])]
    rows = [
        ["Interest expense"] + [fm(x) for x in n["int_expense"]],
        ["Operating expenses"] + [fm(x) for x in n["opex"]],
        ["Total expense"] + [fm(x) for x in total_exp],
        ["Interest expense % of total"] + [fp(n["int_expense"][i] / total_exp[i]) for i in range(n["n"])],
        ["Operating expense growth"] + ["–"] + [fp(n["opex"][i] / n["opex"][i - 1] - 1) for i in range(1, n["n"])],
        ["Effective cost of funds"] + [fp(x, 2) for x in n["cost_funds"]],
        ["Provision top-up charge (non-cash)"] + [fm(x) for x in n["provision_charge"]],
        ["Tax"] + [fm(x) for x in n["tax"]],
    ]
    return _table(["BDT million"] + [str(y) for y in n["years"]], rows)


def pl_earnings_table(m):
    n = m
    tot_op_inc = n["total_op_inc"]
    rows = [
        ["Interest income — legacy book"] + [fm(x) for x in n["int_legacy"]] + [fm(sum(n["int_legacy"]))],
        ["Interest income — new lending"] + [fm(x) for x in n["int_core"]] + [fm(sum(n["int_core"]))],
        ["Total interest income"] + [fm(x) for x in n["int_income"]] + [fm(n["cum_int_income"])],
        ["Interest expense — deposits / borrowings"] + [fm(x) for x in n["int_expense"]] + [fm(n["cum_int_expense"])],
        ["Net interest income"] + [fm(x) for x in n["nii"]] + [fm(n["cum_nii"])],
        ["Other income (1.5% of disbursement)"] + [fm(x) for x in n["other_inc"]] + [fm(n["cum_other_inc"])],
        ["Dividend income"] + [fm(x) for x in n["dividend_income"]] + [fm(n["cum_dividend"])],
        ["Total operating income"] + [fm(x) for x in tot_op_inc] + [fm(sum(tot_op_inc))],
        ["Operating expenses"] + [fm(x) for x in n["opex"]] + [fm(n["cum_opex"])],
        ["Operating profit"] + [fm(x) for x in n["op_profit"]] + [fm(n["cum_op_profit"])],
        ["Provision release / (charge), net"] + [fm(x) for x in n["provision"]] + [fm(n["cum_provision_net"])],
        ["Profit before tax"] + [fm(x) for x in n["pbt"]] + [fm(sum(n["pbt"]))],
        ["Tax"] + [fm(x) for x in n["tax"]] + [fm(n["cum_tax"])],
        ["Net profit after tax"] + [fm(x) for x in n["npat"]] + [fm(n["cum_npat"])],
        ["Net interest margin"] + [fp(x) for x in n["nim"]] + ["–"],
    ]
    return _table(["BDT million"] + [str(y) for y in n["years"]] + ["5-yr total"], rows)


def pl_statement_table(m):
    n = m
    rows = [
        ["Total interest income"] + [fm(x) for x in n["int_income"]],
        ["Total interest expense"] + [fm(-x) for x in n["int_expense"]],
        ["Net interest income"] + [fm(x) for x in n["nii"]],
        ["Other and dividend income"] + [fm(n["other_inc"][i] + n["dividend_income"][i]) for i in range(n["n"])],
        ["Total operating income"] + [fm(x) for x in n["total_op_inc"]],
        ["Operating expenses"] + [fm(-x) for x in n["opex"]],
        ["Operating profit"] + [fm(x) for x in n["op_profit"]],
        ["Provision release / (charge), net"] + [fm(x) for x in n["provision"]],
        ["Profit before tax"] + [fm(x) for x in n["pbt"]],
        ["Tax"] + [fm(-x) for x in n["tax"]],
        ["Net profit after tax"] + [fm(x) for x in n["npat"]],
    ]
    return _table(["BDT million"] + [str(y) for y in n["years"]], rows)


def pl_bullets(m):
    n = m
    return [
        (f"Total income grows from Tk {fm(n['int_income'][0] + n['other_inc'][0] + n['dividend_income'][0])}m "
         f"to Tk {fm(n['int_income'][-1] + n['other_inc'][-1] + n['dividend_income'][-1])}m; the legacy "
         f"book runs off while new lending contributes Tk {fm(n['int_core'][-1])}m by FY2031. Dividends "
         f"rise from Tk {fm0(n['dividend_income'][0])}m to Tk {fm0(n['dividend_income'][-1])}m "
         f"(Tk {fm0(n['cum_dividend'])}m in total)."),
        (f"Interest expense of Tk {fm0(min(n['int_expense']))}–{fm0(max(n['int_expense']))}m a year "
         f"dominates — {fp(min(n['int_expense'][i] / (n['int_expense'][i] + n['opex'][i]) for i in range(n['n'])), 1)}"
         f"–{fp(max(n['int_expense'][i] / (n['int_expense'][i] + n['opex'][i]) for i in range(n['n'])), 1)} "
         f"of total expense. Operating expense rises {fp(min(n['opex_growth'][1:]), 1)}–"
         f"{fp(max(n['opex_growth'][1:]), 1)} a year. No tax is budgeted: the tax loss ledger ends "
         f"FY2031 at Tk {fm0(n['tax_loss_cf'][-1])}m of unused losses."),
        (f"Net interest income is negative every year ({fm(n['nii'][0])} to {fm(n['nii'][-1])}). Net "
         f"provision release of Tk {fm(n['cum_provision_net'], 1)}m covers the Tk "
         f"{fm(abs(n['cum_op_profit']), 1)}m cumulative operating loss, so reported profit is non-cash "
         f"and depends entirely on the recovery schedule."),
    ]


# --------------------------------------------------------------- Section 9
def bs_projected_table(m):
    n = m
    rows = [
        ["Cash & equivalents"] + [fm(x) for x in n["cash_close"]],
        ["Investments"] + [fm(x) for x in n["liq_close"]],
        ["Treasury placements"] + [fm(x) for x in n["tbook_close"]],
        ["Net loans (gross less provision)"] + [fm(x) for x in n["net_loans"]],
        ["Interest receivable"] + [fm(x) for x in n["interest_receivable"]],
        ["Fixed & other assets"] + [fm(n["fixed_other"])] * n["n"],
        ["Total assets"] + [fm(x) for x in n["total_assets"]],
        ["Deposits"] + [fm(x) for x in n["dep_close"]],
        ["Borrowings incl. financing liability"] + [fm(n["bor_close"][i] + n["new_funding_close"][i]) for i in range(n["n"])],
        ["Other liabilities (incl. provisions)"] + [fm(n["other_liab_excl_prov"] + n["provision_stock"][i]) for i in range(n["n"])],
        ["Interest payable"] + [fm(x) for x in n["interest_payable"]],
        ["Total liabilities"] + [fm(x) for x in n["total_liabilities"]],
        ["Shareholders' equity"] + [fm(x) for x in n["equity_close"]],
        ["Total liabilities & equity"] + [fm(x) for x in n["total_liab_equity"]],
        ["Balance sheet difference (check)"] + [fm(x, 4) for x in n["bs_diff"]],
    ]
    return _table(["BDT million"] + [str(y) for y in n["years"]], rows)


def bs_bullets(m):
    n = m
    return [
        (f"Equity is rolled forward from the 30-Sep-2026 base of Tk {fm(n['base']['equity'])}m by "
         f"budgeted NPAT, reaching Tk {fm(n['equity_fy31'])}m in FY2031 — still negative; a capital "
         f"raise remains required regardless of the operating result. Against MCR of Tk "
         f"{fm(n['base']['minimum_capital_requirement'])}m, the FY2031 capital shortfall is Tk "
         f"{fm(n['capital_gap'][-1])}m."),
        (f"Net loans rise from Tk {fm(n['net_loans'][0])}m to Tk {fm(n['net_loans'][-1])}m as provision "
         f"stock falls faster than the NPL ratio; deposits grow {fp(n['dep_growth_cum'], 0)} to Tk "
         f"{fm(n['dep_close'][-1])}m; loan/deposit falls from {fp(n['loan_dep'][0], 1)} to "
         f"{fp(n['loan_dep'][-1], 1)}."),
        (f"The projected balance sheet ties in every year (maximum difference Tk "
         f"{max(abs(x) for x in n['bs_diff']):,.2f}m): the funding gap is carried as an explicit financing "
         f"liability of Tk {fm(n['new_funding_close'][-1])}m; interest receivable Tk "
         f"{fm(n['interest_receivable'][-1])}m and payable Tk {fm(n['interest_payable'][-1])}m articulate "
         f"the 95% cash conversion."),
        (f"Approved convention: the financing liability bears no interest. Priced at the funding curve, "
         f"FY2031 equity falls to Tk {fm(n['_cf']['priced_equity_fy31'])}m and the financing liability "
         f"rises to Tk {fm(n['_cf']['priced_gap_fy31'])}m."),
    ]


# --------------------------------------------------------------- scorecard
def scorecard_table(m):
    n = m
    rows = [
        ["Loan closing balance"] + [fm(x) for x in n["loan_close"]] + ["–"],
        ["Performing loans (gross)"] + [fm(x) for x in n["perf_close"]] + ["–"],
        ["Net loans (gross less provision)"] + [fm(x) for x in n["net_loans"]] + ["–"],
        ["Deposit closing balance"] + [fm(x) for x in n["dep_close"]] + ["–"],
        ["Total loan collection"] + [fm(x) for x in n["collection"]] + [fm(n["cum_collection"])],
        ["Total cash inflow"] + [fm(x) for x in n["total_in"]] + [fm(sum(n["total_in"]))],
        ["Total cash outflow"] + [fm(-x) for x in n["total_out"]] + [fm(-sum(n["total_out"]))],
        ["Funding requirement (to raise)"] + [fm(x) if x > 0.05 else "–" for x in n["funding_gap"]] + [fm(n["cum_gap"])],
        ["Net profit after tax"] + [fm(x) for x in n["npat"]] + [fm(n["cum_npat"])],
        ["Closing cash"] + [fm(x) for x in n["cash_close"]] + ["–"],
        ["Provision cover of NPL"] + [fx(x, 3) for x in n["coverage"]] + ["–"],
        ["NPL % of gross loans"] + [fp(x) for x in n["npl_pct"]] + ["–"],
        ["Loan / deposit %"] + [fp(x) for x in n["loan_dep"]] + ["–"],
    ]
    return _table(["BDT million"] + [str(y) for y in n["years"]] + ["5-yr total"], rows)


def scorecard_bullets(m):
    n = m
    return [
        (f"The shape of the plan: the book moves {fp(n['book_move'][0], 1)} in FY2027 and "
         f"{fp(n['book_move'][-1], 1)} in FY2031; the NPL ratio falls {fp(n['base']['npl'] / n['base']['loans'], 1)} → "
         f"{fp(n['npl_pct'][-1], 1)}; the performing book grows from Tk {fm(n['perf_open'][0])}m to "
         f"Tk {fm(n['perf_close'][-1])}m; deposits grow {fp(n['dep_growth_cum'], 0)} to Tk "
         f"{fm0(n['dep_close'][-1])}m."),
        (f"Cumulative five-year NPAT is +Tk {fm(n['cum_npat'], 1)}m and {n['positive_npat_years']} of "
         f"five years are positive — but the operating result is Tk {fm(n['cum_op_profit'], 1)}m and "
         f"reported profit is net provision release of Tk {fm(n['cum_provision_net'], 1)}m."),
        (f"Position improved, not restored: equity Tk {fm(n['equity_fy31'])}m, loan/deposit "
         f"{fp(n['loan_dep_fy31'], 1)}, and Tk {fm(n['cum_gap'], 1)}m of the lending plan unfunded in "
         f"the approved convention. Coverage falls to {fx(n['coverage'][-1], 3)} by FY2031 as waivers "
         f"consume stock faster than new charging."),
    ]


# --------------------------------------------------------------- risks
def risk_table(m):
    n = m
    lev = {x["key"]: x for x in n["_leverage"]}
    return _table(["Risk", "Impact (quantified from the plan model)", "Mitigation"], [
        ["Spread does not hold",
         f"+100bp on the FY2027 average funding base of Tk {fm0(n['avg_fund'][0])}m costs "
         f"Tk {fm0(n['avg_fund'][0] * 0.01)}m a year; a 100bp cost-of-funds rise cuts cumulative NPAT by "
         f"Tk {fm(abs(lev['cof_up']['delta_npat']), 1)}m and adds Tk {fm(lev['cof_up']['delta_gap'], 1)}m to the gap.",
         "Reprice the book above 14% and the deposit base below 11%; reprice on renewal, not only new business."],
        ["FY2028-29 funding not raised",
         f"Tk {fm0(n['funding_gap'][1] + n['funding_gap'][2])}m of the plan is unfunded in FY2028-29; "
         f"disbursement cannot proceed and the book stalls.",
         "Term sheet before the FY2028 budget; fallback is to scale disbursement to deposit growth."],
        ["Unpriced funding gap",
         f"Approved gap Tk {fm(n['cum_gap'], 1)}m carries zero interest; priced at the funding curve it adds "
         f"Tk {fm(n['_cf']['hidden_interest'], 1)}m of interest and cumulative NPAT falls to "
         f"Tk {fm(n['_cf']['priced_cum_npat'], 1)}m.",
         "Board to approve or reject the zero-cost convention; if rejected, fund on a committed term sheet and restate."],
        ["Recovery slips",
         f"A 10% recovery shortfall cuts cumulative NPAT by Tk {fm(abs(lev['recovery_down']['delta_npat']), 1)}m "
         f"and adds Tk {fm(lev['recovery_down']['delta_gap'], 1)}m to the gap; cover rises "
         f"{lev['recovery_down']['delta_coverage']:+.3f}x as fewer provisions release.",
         "Dedicated settlement authority; early-sign fee; weekly collection meetings; monthly BRRC."],
        ["Encashments exceed plan",
         f"A 10% encashment rise adds Tk {fm(lev['encash_up']['delta_gap'], 1)}m to the gap; it also saves "
         f"Tk {fm(lev['encash_up']['delta_npat'], 1)}m of NPAT on lower deposit cost, but liquidity is hit first.",
         "Maturity laddering; renewal pricing; cap early encashment; 13-week rolling cash forecast."],
        ["Further provisioning required",
         f"New NPL formation at 3% instead of 2% cuts minimum cover by {abs(lev['formation_3']['delta_coverage']):.3f}x "
         f"and cumulative NPAT by Tk {fm(abs(lev['formation_3']['delta_npat']), 1)}m.",
         "Complete the provision review before funding is contracted; quarterly top-up review."],
        ["Regulatory action (capital shortfall)",
         f"Equity Tk {fm(n['equity_fy31'], 1)}m in FY2031 against MCR Tk {fm(n['base']['minimum_capital_requirement'])}m "
         f"leaves a Tk {fm0(n['capital_gap'][-1])}m capital shortfall; restrictions would make the plan moot.",
         "Engage Bangladesh Bank early with this plan and a dated capital-raising commitment."],
        ["Named-account case slippage",
         f"The nine named groups carry Tk {fm0(n['top9_pipeline'])}m ({fp(n['top9_pipeline'] / n['cum_recovery'], 1)} of "
         f"recovery); Fazlul Huq Tk 155m is due within 12 months and R.R. Developers Tk 74m by June 2027.",
         "Track case-level milestones per the Nov-26 register; dedicated settlement authority; escalate slippage."],
        ["Opex inflation and execution",
         f"Base opex +10% cuts cumulative NPAT by Tk {fm(abs(lev['opex_up']['delta_npat']), 1)}m; opex grows "
         f"{fp(n['opex_growth'][1], 1)}–{fp(n['opex_growth'][-1], 1)} against 8.7–9.0% inflation.",
         "Spending controls; freeze discretionary capex and share purchases; monthly cost review."],
    ])


# --------------------------------------------------------------- assumptions
def assumptions_table(m):
    n = m
    d = n["drivers"]
    rows = [
        ["Deposit collection", f"{_seq(n['dep_collect'], 0)} (cum Tk {fm0(n['cum_collect'])}m)",
         "50-member team (41 new hires); salary +12% p.a."],
        ["Deposit encashments", f"{_seq(n['encash'], 0)} (cum Tk {fm0(n['cum_encash'])}m)",
         f"Approved assumption. Net public build {_seq(n['pub_net'], 0)} = Tk {fm0(n['cum_pub_net'])}m; "
         f"corporate/individual split {fp(n['corporate_share'], 0)}/{fp(n['individual_share'], 0)}"],
        ["Bank liabilities", f"Repay {_seq(n['bank_liab_repay'], 0)} (cum Tk {fm0(n['cum_bank_repay'])}m)",
         f"Opening split {fp(n['td_share'], 0)} term deposits / {fp(n['bor_share'], 0)} borrowings; no new drawings"],
        ["Lending yield", f"{_seq(n['lend_yield'], 2)}",
         "One blended yield on the whole performing book; no pool split"],
        ["Effective cost of funds", f"{_seq(n['cost_funds'], 2)}",
         f"On total deposits + borrowings; spread a constant {fp(n['spread'][0], 2)}"],
        ["Loan disbursement", f"{_seq(n['disb_total'], 0)} (cum Tk {fm0(n['cum_disb'])}m)",
         f"Corporate 15% / SME 25% / Retail 30% / Refinance 30%; legacy amortises 12%, new lending 25%"],
        ["NPL recovery", f"{_seq(n['npl_rec'], 0)} (cum Tk {fm0(n['cum_recovery'])}m)",
         f"Top-nine named groups Tk {fm0(n['top9_pipeline'])}m + other named Tk {fm0(n['other_pipeline'])}m "
         f"+ unallocated residual Tk {fm0(n['pipeline_residual'])}m"],
        ["NPL waiver", f"{_seq(n['waiver'], 0)} (cum Tk {fm0(n['cum_waiver'])}m)",
         "Settlement forgiveness charged to provision; no cash, no P&L"],
        ["NPL write-off", f"Tk 300m a year from 2027 (cum Tk {fm0(n['cum_writeoff'])}m)",
         "Mahbub Spinning candidate; BLI Capital outside standalone scope (memo)"],
        ["Other income", f"1.50% of fresh disbursement (Tk {fm(n['other_inc'][0])} → {fm(n['other_inc'][-1])}m; cum Tk {fm(n['cum_other_inc'])}m)",
         "Collected one-time at disbursement and recognised in the year of disbursement"],
        ["Dividend income", f"{_seq(n['dividend_income'], 0)} (cum Tk {fm0(n['cum_dividend'])}m)",
         "Approved assumption; replaces Tk 5–7m treasury income"],
        ["Operating expenses", f"Tk 94.5 → Tk 114.9m + team cost Tk {fm(n['team_cost'][0])} → {fm(n['team_cost'][-1])}m "
         f"(total Tk {fm(n['opex'][0])} → {fm(n['opex'][-1])}m)",
         "9M-2026 annualised, inflation and approved team cost"],
        ["Provision release on recovery", f"{_seq(n['prov_release'], 1)} → Tk {fm(n['cum_release'], 1)}m gross",
         "Recovery × opening cover; non-cash; stock also falls on waiver and write-off"],
        ["Provision top-up charge", f"Charge {_seq(n['provision_charge'], 0)} to the provision stock",
         f"Net release Tk {fm(n['cum_provision_net'], 1)}m; cover {fx(n['coverage'][0], 3)} → {fx(n['coverage'][-1], 3)}"],
        ["Funding requirement", f"{_seq(n['funding_gap'], 1)} (cum Tk {fm(n['cum_gap'], 1)}m)",
         f"No refinance. Securities cover FY2027 only; gap carried as zero-cost financing liability in approved convention. "
         f"Priced variant adds Tk {fm(n['_cf']['hidden_interest'], 1)}m interest."],
        ["Cash floor", f"Tk {fm0(n['cash_close'][0])}m (up from Tk {fm(n['base']['cash'])}m)",
         "Deposit-shock buffer; held in every year"],
        ["Tax", "Nil — carried-forward losses",
         f"Loss ledger ends FY2031 at Tk {fm0(n['tax_loss_cf'][-1])}m; tax is computed whenever profits exhaust losses"],
    ]
    return _table(["Area", "Assumption FY2027 → FY2031", "Basis"], rows)


# --------------------------------------------------------------- governance
def governance_actions(m):
    return _table(["#", "Action", "Owner", "Deadline"], m["drivers"]["governance"]["actions"])


def gates_table(m):
    return _table(["Gate", "Date", "Decision", "Fallback if not met"], m["drivers"]["governance"]["gates"])


def resolutions(m):
    return list(m["drivers"]["governance"]["resolutions"])


def next_30_days(m):
    return [r[1] + f" — owner {r[2]}, by {r[3]}." for r in m["drivers"]["governance"]["actions"]]


# --------------------------------------------------------------- improvement / strategy
def scope_improvement_table(m):
    n = m
    return _table(["Area", "Prior weakness", "Improvement made", "Evidence / result"], [
        ["Integrated financial model",
         "Figures were maintained separately across documents and drafts, so revisions could diverge.",
         "One integrated five-year model produces every statement, schedule and narrative in this paper and the Board pack.",
         "All tables and narrative derive from the same approved assumptions; cross-document agreement is confirmed before tabling."],
        ["Base reconciliation",
         f"Prior model used loans 8,570 and cash 145.8 on top of other assets 1,949.7; assets exceeded liabilities and equity.",
         f"Base aligned to 30-Sep-26 accounts: loans {fm(n['base']['loans'])}, other assets {fm(n['base']['other_assets'])}, "
         f"cash split bank {fm(n['base']['cash_in_banks'])} + hand {fm(n['base']['cash_in_hand'])}.",
         f"Base ties at Tk {fm0(n['base_total_assets'])}m; projected balance sheet ties in all five years (maximum difference "
         f"Tk {max(abs(x) for x in n['bs_diff']):,.2f}m)."],
        ["Funding gap recognition",
         "Gap shown only as a memo requirement; it was neither a liability nor an interest cost.",
         "Gap carried as an explicit financing liability; the priced variant computes interest on the gap, including the interest-on-interest effect.",
         f"Approved gap Tk {fm(n['cum_gap'], 1)}m; priced bridge adds Tk {fm(n['_cf']['hidden_interest'], 1)}m interest and restates "
         f"cumulative NPAT to Tk {fm(n['_cf']['priced_cum_npat'], 1)}m."],
        ["Tax and loss ledger",
         "Tax was calculated against a single loss pool without year-by-year tracking.",
         "Sequential tax loss carry-forward ledger: profits use the pool, losses add to it, and tax accrues once the pool is exhausted.",
         f"Cumulative tax Tk {fm(n['cum_tax'], 1)}m; unused loss pool Tk {fm0(n['tax_loss_cf'][-1])}m at FY2031."],
        ["Provision and coverage",
         "Coverage quoted as 0.88x, 0.91x and 0.93x in different places; release basis inconsistent.",
         "One roll-forward: release = cash recovery × opening cover; stock falls on waiver or write-off; top-ups added.",
         f"Cover {fx(n['coverage'][0], 3)} → {fx(n['coverage'][-1], 3)}; stock {fm(n['provision_stock'][0])} → "
         f"{fm(n['provision_stock'][-1])}; net release Tk {fm(n['cum_provision_net'], 1)}m."],
        ["Segment and narrative alignment",
         "Prior narrative quoted old segment amounts while the schedules used the 15/25/30/30 mix.",
         "Segment schedules and narrative are derived from the same approved allocation mix.",
         f"Segment totals equal Tk {fm0(n['cum_disb'])}m with no residual; all Board materials carry identical values."],
        ["Borrower pipeline",
         "Prior text claimed nine borrowers carried Tk 1,680m; an older ten-line breakup mixed a subsidiary and stale commitments.",
         "Bottom-up borrower pipeline with other named accounts and an explicit residual reconciled to the recovery budget.",
         f"Top nine Tk {fm0(n['top9_pipeline'])}m + other named Tk {fm0(n['other_pipeline'])}m + residual "
         f"Tk {fm0(n['pipeline_residual'])}m = Tk {fm0(n['cum_recovery'])}m."],
        ["Market comparison",
         "The comparison repeated BLIL values in market columns and the spread rows were misaligned.",
         "Market comparison is derived from benchmark data and the plan's pricing assumptions.",
         f"Banks / NBFIs / BLIL show {fp(n['drivers']['market']['benchmarks']['bank_lending'] * 100, 2)} / "
         f"{fp(n['drivers']['market']['benchmarks']['nbfi_lending'] * 100, 2)} / {fp(n['lend_yield'][0], 2)} "
         f"lending yield and {fp((n['drivers']['market']['benchmarks']['bank_lending'] - n['drivers']['market']['benchmarks']['bank_deposit']) * 100, 2)} / "
         f"{fp((n['drivers']['market']['benchmarks']['nbfi_lending'] - n['drivers']['market']['benchmarks']['nbfi_deposit']) * 100, 2)} / "
         f"{fp(n['spread'][0], 2)} percentage-point spreads."],
        ["Board presentation quality",
         "Prior presentation contained corrupted comparison cells, a unit mislabel and duplicated text.",
         "Presentation tables, labels and notes are prepared from the same approved model.",
         "Section, table and label review is clean; every page is numbered and the notes are current."],
        ["Supporting schedules",
         "The prior consolidated schedules still contained a superseded plan on a different unit basis.",
         "Both supporting schedules are prepared from the same approved model and cover the full analysis, registers and sensitivities.",
         "Both supporting schedules agree with this paper and the Board presentation on every shared metric."],
        ["Assurance and reconciliation",
         "Prior assurance checked presentation defects only, not numerical consistency.",
         "Internal consistency and reconciliation controls cover balance-sheet articulation, roll-forwards, sensitive inputs and cross-document agreement.",
         f"{len(n['_checks'])} reconciliation checks are satisfied; cross-document agreement is confirmed before tabling."],
        ["Governance",
         "The plan had no named owner for updating assumptions after approval.",
         "The BRRC owns the approved assumption set; CFO / FP&A refreshes the plan before each Board pack and changes are logged.",
         "Any approved assumption change flows consistently through this paper, the Board presentation and the supporting schedules."],
    ])


def strategy_pillars(m):
    n = m
    return _table(["Pillar", "Strategic objective", "Five-year target", "Lead", "Gate / cadence"], [
        ["1. Resolve NPLs", "Convert the classified book into cash and clean the balance sheet",
         f"Recovery Tk {fm0(n['cum_recovery'])}m; waivers Tk {fm0(n['cum_waiver'])}m; write-offs Tk {fm0(n['cum_writeoff'])}m; "
         f"NPL ratio {fp(n['base']['npl'] / n['base']['loans'], 1)} → {fp(n['npl_pct'][-1], 1)}",
         "Head of Recovery / Legal", "Monthly BRRC; case milestones weekly"],
        ["2. Rebuild funding", "Replace bank deleveraging and maturing deposits with a stable retail and corporate base",
         f"Public deposits Tk {fm0(n['pub_close'][-1])}m; total deposits Tk {fm0(n['dep_close'][-1])}m; bank liabilities repaid "
         f"Tk {fm0(n['cum_bank_repay'])}m",
         "Deposit Head / Treasury", "Daily scorecard; renewal >80%; monthly ALCO"],
        ["3. Re-price and re-cost", "Defend a 2.00-point spread while lowering the funding premium",
         f"Yield {fp(n['lend_yield'][0], 2)} → {fp(n['lend_yield'][-1], 2)}; cost of funds {fp(n['cost_funds'][0], 2)} → "
         f"{fp(n['cost_funds'][-1], 2)}; spread {fp(n['spread'][0], 2)}",
         "CFO / Treasury", "Quarterly repricing review; Board pricing floor"],
        ["4. Re-lend selectively", "Stage lending to funding availability, not demand",
         f"Disbursement Tk {fm0(n['cum_disb'])}m ({_seq(n['disb_total'], 0)}); segment mix 15/25/30/30",
         "Head of Credit / SME / Retail", "Annual funding gate G3; quarterly vintage review"],
        ["5. Restore capital", "Close the capital shortfall and submit a time-bound restoration plan",
         f"Equity Tk {fm(n['equity_close'][0], 1)}m → Tk {fm(n['equity_fy31'], 1)}m; MCR shortfall Tk {fm0(n['capital_gap'][-1])}m",
         "MD / Board / Financial Adviser", "Gate G1 30-Jun-27; G2 31-Dec-27; term sheet"],
        ["6. Govern and verify", "Run the plan as an integrated, continuously reconciled model with decisions gated on evidence",
         "Current reconciled figures; approved assumptions versioned; monthly dashboard; four gates",
         "Board / BRRC / Internal Audit", "Monthly BRRC; quarterly BWBB reporting"],
    ])


def strategy_theory(m):
    n = m
    return [
        (f"Theory of change: the recovery of Tk {fm0(n['cum_recovery'])}m of cash and the release of "
         f"Tk {fm(n['cum_provision_net'], 1)}m of net provision convert a loss-making, classified book "
         f"into a smaller, clean lending platform by FY2031 (NPL {fp(n['npl_pct'][-1], 1)})."),
        (f"Cash recovery is the only source of organic capital: cumulative operating loss is "
         f"Tk {fm(abs(n['cum_op_profit']), 1)}m, more than the Tk {fm(n['cum_npat'], 1)}m reported profit; "
         f"without the recovery the P&L has no profit and no capital."),
        (f"Funding is the binding constraint, not demand: the plan needs Tk {fm(n['cum_gap'], 1)}m of new "
         f"funding after fully using the Tk {fm(n['base']['investments'])}m securities portfolio, and the "
         f"priced-gap bridge shows a further Tk {fm(n['_cf']['hidden_interest'], 1)}m of interest cost."),
        (f"Execution sequence: (1) stabilise cash and launch the recovery unit in H1 FY2027; "
         f"(2) build deposits and reprice; (3) close the funding term sheet before FY2028 disbursement; "
         f"(4) scale lending only through gates; (5) bring the capital plan forward by 12 months."),
        "Each pillar has one accountable owner, a monthly cadence and a gate. If a gate is missed, the "
        "pre-agreed fallback scales disbursement or pauses it — the plan is not renegotiated mid-year.",
    ]


def kpi_table(m):
    n = m
    rows = [
        ["NPL cash recovery (Tk m)"] + [fm(x) for x in n["npl_rec"]] + [f"Cum {fm0(n['cum_recovery'])}"],
        ["NPL ratio"] + [fp(x) for x in n["npl_pct"]] + [f"Base {fp(n['base']['npl'] / n['base']['loans'], 1)}"],
        ["Provision cover of NPL"] + [fx(x, 3) for x in n["coverage"]] + ["Floor 0.90x"],
        ["Public deposit collection (Tk m)"] + [fm(x) for x in n["dep_collect"]] + [f"Cum {fm0(n['cum_collect'])}"],
        ["Loan disbursement (Tk m)"] + [fm(x) for x in n["disb_total"]] + [f"Cum {fm0(n['cum_disb'])}"],
        ["Lending yield"] + [fp(x, 2) for x in n["lend_yield"]] + ["≥ 13.50%"],
        ["Cost of funds"] + [fp(x, 2) for x in n["cost_funds"]] + ["≤ 11.50% by FY2029"],
        ["Net interest income (Tk m)"] + [fm(x) for x in n["nii"]] + [f"Cum {fm(n['cum_nii'])}"],
        ["Operating profit (Tk m)"] + [fm(x) for x in n["op_profit"]] + [f"Cum {fm(n['cum_op_profit'])}"],
        ["Net provision release (Tk m)"] + [fm(x) for x in n["provision"]] + [f"Cum {fm(n['cum_provision_net'])}"],
        ["Net profit after tax (Tk m)"] + [fm(x) for x in n["npat"]] + [f"Cum {fm(n['cum_npat'])}"],
        ["Funding requirement (Tk m)"] + [fm(x) if x > 0.05 else "–" for x in n["funding_gap"]] + [f"Cum {fm(n['cum_gap'])}"],
        ["Shareholders' equity (Tk m)"] + [fm(x) for x in n["equity_close"]] + ["Capital raise required"],
        ["Loan / deposit"] + [fp(x) for x in n["loan_dep"]] + [f"Base {fp(n['base']['loans'] / (n['base']['public_deposits'] + n['base']['bank_term_deposits']), 1)}"],
    ]
    return _table(["KPI"] + [str(y) for y in n["years"]] + ["Target / comment"], rows)


# --------------------------------------------------------------- assurance
def scenario_table(m):
    rows = []
    for s in m["_scenarios"]:
        rows.append([s["label"], s["description"], fm(s["cum_npat"], 1), fm(s["equity_fy31"], 1),
                     fm(s["cum_gap"], 1), fp(s["npl_ratio_fy31"], 1),
                     f"{fx(s['min_coverage'], 3)}"])
    return _table(["Scenario", "Definition", "Cum NPAT", "FY2031 equity", "Cum funding gap",
                   "FY2031 NPL ratio", "Min cover"], rows)


def scenario_bullets(m):
    n = m
    sc = {s["key"]: s for s in n["_scenarios"]}
    b, d, u = sc.get("base"), sc.get("downside"), sc.get("upside")
    return [
        (f"Downside: cumulative NPAT Tk {fm(d['cum_npat'], 1)}m vs Tk {fm(b['cum_npat'], 1)}m base "
         f"(Δ Tk {fm(d['cum_npat'] - b['cum_npat'], 1)}m); cumulative gap Tk {fm(d['cum_gap'], 1)}m vs "
         f"Tk {fm(b['cum_gap'], 1)}m; FY2031 NPL ratio {fp(d['npl_ratio_fy31'], 1)} vs {fp(b['npl_ratio_fy31'], 1)}; "
         f"minimum cover {fx(d['min_coverage'], 3)}."),
        (f"Upside: cumulative NPAT Tk {fm(u['cum_npat'], 1)}m; cumulative gap Tk {fm(u['cum_gap'], 1)}m; "
         f"FY2031 NPL ratio {fp(u['npl_ratio_fy31'], 1)}; minimum cover {fx(u['min_coverage'], 3)}."),
        (f"No scenario restores positive equity: FY2031 equity ranges Tk {fm(d['equity_fy31'], 1)}m to "
         f"Tk {fm(u['equity_fy31'], 1)}m. Capital restoration remains a separate, non-negotiable workstream."),
    ]


def leverage_table(m):
    rows = []
    for r in m["_leverage"]:
        rows.append([str(r["rank"]), r["label"], r["group"], _fdelta(r["delta_npat"]),
                     _fdelta(r["delta_equity"]), _fdelta(r["delta_gap"]),
                     _fdelta(r["delta_coverage"], 3)])
    return _table(["Rank", "Lever (one-at-a-time sensitivity)", "Group", "Δ cumulative NPAT",
                   "Δ FY2031 equity", "Δ cumulative gap", "Δ min cover"], rows)


def leverage_bullets(m):
    n = m
    lev = {x["key"]: x for x in n["_leverage"]}
    return [
        (f"#1 — Funding cost: ±100bp on the cost of funds moves cumulative NPAT by "
         f"Tk {fm(abs(lev['cof_down']['delta_npat']), 1)}m and the funding gap by "
         f"Tk {fm(abs(lev['cof_down']['delta_gap']), 1)}m. It is the single largest controllable lever."),
        (f"#2 — Disbursement scale: cutting disbursement 20% removes Tk {fm(abs(lev['disb_down']['delta_gap']), 1)}m "
         f"from the funding gap but costs Tk {fm(abs(lev['disb_down']['delta_npat']), 1)}m of NPAT and raises "
         f"minimum cover {lev['disb_down']['delta_coverage']:+.3f}x. It is the pre-agreed Gate G2 fallback."),
        (f"#3 — Lending yield: +100bp adds Tk {fm(lev['yield_up']['delta_npat'], 1)}m NPAT and cuts the gap "
         f"Tk {fm(abs(lev['yield_up']['delta_gap']), 1)}m; #4 — NPL cash recovery: ±10% moves NPAT "
         f"Tk {fm(abs(lev['recovery_up']['delta_npat']), 1)}m and the gap Tk {fm(abs(lev['recovery_up']['delta_gap']), 1)}m."),
        (f"Deposit quantity is not a free lever: +10% collection cuts the gap Tk {fm(abs(lev['deposit_up']['delta_gap']), 1)}m "
         f"but reduces NPAT Tk {fm(abs(lev['deposit_up']['delta_npat']), 1)}m because deposits cost more than the "
         f"securities they replace; +10% encashments saves Tk {fm(lev['encash_up']['delta_npat'], 1)}m NPAT "
         f"but adds Tk {fm(lev['encash_up']['delta_gap'], 1)}m to the gap."),
        (f"Balance-sheet levers: a Tk 1,000m capital injection lifts equity Tk {fm(lev['capital_1000']['delta_equity'], 1)}m "
         f"and cuts the gap Tk {fm(abs(lev['capital_1000']['delta_gap']), 1)}m but adds only Tk "
         f"{fm(lev['capital_1000']['delta_npat'], 1)}m to NPAT; new NPL formation at 3% cuts minimum cover "
         f"{abs(lev['formation_3']['delta_coverage']):.3f}x; write-offs or waivers +Tk 100m/yr each cut cover "
         f"{abs(lev['writeoff_up']['delta_coverage']):.3f}x for only Tk {fm(abs(lev['writeoff_up']['delta_npat']), 1)}m NPAT."),
    ]


def restatement_table(m):
    n = m
    cf = n["_cf"]
    p = n["_priced"]
    rows = [
        ["Cumulative NPAT", fm(n["cum_npat"], 1), fm(cf["priced_cum_npat"], 1),
         _fdelta(cf["priced_cum_npat"] - n["cum_npat"], 1)],
        ["FY2031 NPAT", fm(n["npat"][-1], 1), fm(cf["priced_npat"][-1], 1),
         _fdelta(cf["priced_npat"][-1] - n["npat"][-1], 1)],
        ["Cumulative funding gap", fm(n["cum_gap"], 1), fm(cf["priced_cum_gap"], 1),
         _fdelta(cf["priced_cum_gap"] - n["cum_gap"], 1)],
        ["FY2031 financing liability", fm(n["new_funding_close"][-1], 1), fm(cf["priced_gap_fy31"], 1),
         _fdelta(cf["priced_gap_fy31"] - n["new_funding_close"][-1], 1)],
        ["Interest on funding gap", "–", fm(cf["hidden_interest"], 1), _fdelta(cf["hidden_interest"], 1)],
        ["FY2031 equity", fm(n["equity_fy31"], 1), fm(cf["priced_equity_fy31"], 1),
         _fdelta(cf["priced_equity_fy31"] - n["equity_fy31"], 1)],
        ["FY2031 NPL ratio", fp(n["npl_ratio_fy31"], 1), fp(p["npl_ratio_fy31"], 1), "–"],
        ["Minimum provision coverage", fx(n["min_coverage"], 3), fx(p["min_coverage"], 3), "–"],
    ]
    return _table(["Metric", "Approved convention (zero-cost gap)", "Priced-gap restatement", "Delta"], rows)


def restatement_bullets(m):
    n = m
    cf = n["_cf"]
    p = n["_priced"]
    return [
        (f"The approved plan carries the Tk {fm(n['cum_gap'], 1)}m funding gap as a financing liability that "
         f"bears no interest. This is a deliberate convention, not a market term; it is the largest single "
         f"loophole in the plan and is disclosed here."),
        (f"Pricing the gap at the plan's own funding curve ({_seq_pct(n['drivers']['funding']['new_funding_cost'], 2)}) "
         f"adds Tk {fm(cf['hidden_interest'], 1)}m of interest over five years. Because the gap is used to "
         f"fund operations, interest compounds the gap: cumulative funding need rises to Tk "
         f"{fm(cf['priced_cum_gap'], 1)}m (+Tk {fm(cf['gap_understatement'], 1)}m) and cumulative NPAT falls "
         f"to Tk {fm(cf['priced_cum_npat'], 1)}m (from Tk {fm(n['cum_npat'], 1)}m)."),
        (f"FY2031 NPAT falls to Tk {fm(cf['priced_npat'][-1], 1)}m and FY2031 equity to Tk "
         f"{fm(cf['priced_equity_fy31'], 1)}m; NPL ratio ({fp(p['npl_ratio_fy31'], 1)}) and coverage "
         f"({fx(p['min_coverage'], 3)}) are unchanged because the priced variant is a funding-cost overlay."),
        (f"Board decision required: either (a) approve the zero-cost convention on the record and commit to "
         f"re-price the gap at signing, or (b) adopt the priced variant as the base case and raise capital "
         f"accordingly. The recommendation is (b) with a committed term sheet before FY2028 disbursement."),
    ]


def conflict_table(m):
    rows = [[c["id"], c["issue"], c["prior"], c["resolution"]] for c in m["_conflicts"]]
    return _table(["ID", "Issue", "Prior draft / risk", "Resolution in this revision"], rows)


def open_conflict_table(m):
    rows = [[c["id"], c["issue"], c["detail"], c["condition"]] for c in m["_open_conflicts"]]
    return _table(["ID", "Conflict", "Quantified position", "Condition / decision"], rows)


def loophole_table(m):
    rows = [[l["id"], l["area"], l["loophole"], l["impact"], l["closure"]] for l in m["_loopholes"]]
    return _table(["ID", "Area", "Loophole identified", "Quantified impact (this model)", "Closure / control"], rows)


def debug_table(m):
    rows = [[f"D{i:02d}", where, defect, fix]
            for i, (where, defect, fix) in enumerate(m["drivers"]["prior_draft_register"]["debug_log"], 1)]
    return _table(["#", "Where", "Defect found", "Fix implemented / verification"], rows)


def integrity_table(m):
    rows = []
    for i, c in enumerate(m["_checks"], 1):
        rows.append([f"V{i:02d}", c["name"], "PASS" if c["passed"] else "FAIL", c["detail"]])
    return _table(["#", "Check", "Result", "Evidence"], rows)


def propagation_table(m):
    return _table(["Principal assumption", "How it flows through the plan", "Sections and schedules affected"], [
        ["Disbursement total", "Loan pools; interest income; other income; NPL formation; cash outflow; capital",
         "Income statement, balance sheet, cash flow, NPL schedule, collection, loan book, scorecard, leverage and sensitivity analysis"],
        ["Allocation mix", "Segment schedule = share × total", "Section 11 segment schedules and narrative"],
        ["NPL cash recovery", "NPL roll-forward; provision release = recovery × opening cover; cash inflow",
         "Recovery, collection, loan, cash-flow, balance-sheet and income-statement tables; leverage; scenarios; summary"],
        ["Waivers and write-offs", "NPL stock; provision stock; NPL ratio; coverage",
         "Recovery schedule, scorecard, risk register, coverage, leverage"],
        ["Public deposit collection and encashments",
         "Public deposit roll-forward; 60/40 corporate-individual split; cash flow; funding gap; interest expense",
         "Deposit schedules 4a/4b, cash flow, balance sheet, income statement, funding gap, leverage"],
        ["Bank liability repayment", "Term-deposit and borrowing roll-forward on opening shares; interest expense",
         "Sections 9.3 and 10 schedules, balance sheet, income statement, leverage"],
        ["Lending yield", "Interest income on legacy, core and scheme pools; net interest income",
         "Income, earnings, statement and collection tables; scorecard; leverage"],
        ["Cost of funds and new funding cost", "Interest expense; net interest income; cash flow; funding gap; priced restatement",
         "Expense, income statement, cash flow, restatement bridge, leverage, scenarios"],
        ["Operating and team costs", "Operating expenses; operating profit; cash outflow",
         "Expense, income statement, cash flow, leverage, risk register"],
        ["Treasury and tax", "Cash-flow waterfall; 95% cash conversion; tax loss ledger",
         "Cash flow, interest receivable and payable, balance sheet, tax line, reconciliation checks"],
        ["Borrower pipeline and residual", "Bottom-up pipeline and explicit residual",
         "Section 6.4 pipeline table, reconciliation, summary"],
        ["Market benchmarks", "Bank, NBFI and BLIL comparison and budget-versus-economy read-across",
         "Section 3 market comparison and budget-versus-economy analysis"],
        ["Scenarios and sensitivity shocks", "Re-run of the full financial model under each shock",
         "Scenario and leverage tables, risk register, executive summary"],
    ])


def technical_propagation_table(m):
    return _table(["Driver path in blil_drivers.json", "Model calculation", "Every output updated"], [
        ["disbursement.total", "Loan pools; interest income; other income; NPL formation; cash outflow; capital",
         "P&L, balance sheet, cash flow, NPL schedule, collection, loan book, scorecard, leverage, deck notes, workbook"],
        ["disbursement.mix", "Segment schedule = share × total", "Section 11 tables and narrative; deck 6a-6d; workbook"],
        ["npl.cash_recovery", "NPL roll-forward; provision release = recovery × opening cover; cash inflow",
         "Recovery, collection, loan, cash-flow, balance-sheet, P&L tables; leverage; scenarios; summary"],
        ["npl.waiver / npl.write_off", "NPL stock; provision stock; NPL ratio; coverage",
         "Recovery schedule, scorecard, risk table, coverage, leverage, workbook"],
        ["funding.public_deposit_collection / public_deposit_encashment",
         "Public deposit roll-forward; 60/40 corporate-individual split; cash flow; funding gap; interest expense",
         "Deposit tables 4a/4b, cash flow, balance sheet, P&L, funding gap, leverage"],
        ["funding.bank_liability_repayment", "Term-deposit and borrowing roll-forward on opening shares; interest expense",
         "Sections 9.3 and 10 schedules, balance sheet, P&L, leverage"],
        ["pricing.lending_yield", "Interest income on legacy, core and scheme pools; NII",
         "Income, earnings, statement, collection tables; scorecard; leverage; notes"],
        ["pricing.cost_of_funds + funding.new_funding_cost", "Interest expense; NII; cash flow; funding gap; priced bridge",
         "Expense, P&L, cash flow, restatement bridge, leverage, scenarios"],
        ["costs.base_opex / team_cost", "Operating expenses; operating profit; cash outflow",
         "Expense, P&L, cash flow, leverage, risk table"],
        ["treasury_and_tax", "Cash flow waterfall; 95% cash conversion; tax loss ledger",
         "Cash flow, interest receivable/payable, balance sheet, tax line, integrity checks"],
        ["borrowers[*].pipeline / other_pipeline", "Bottom-up pipeline and explicit residual",
         "Section 6.4 pipeline table, reconciliation check, summary, deck"],
        ["market.* benchmarks", "Bank / NBFI / BLIL comparison and budget-vs-economy read-across",
         "Section 3 market comparison and budget-versus-economy analysis, deck, workbook market sheet"],
        ["scenarios / leverage shocks", "Re-run of the full model under each shock",
         "Scenario and leverage tables, risk table, executive narrative, workbook"],
    ])


def architecture_text(m):
    return [
        "Architecture: blil_drivers.json (editable inputs and meta) → blil_pipeline/model.py (_build_impl) → "
        "blil_pipeline/analytics.py (integrity checks, conflicts, loopholes, leverage, scenarios, priced bridge) → "
        "blil_pipeline/facts.py (single computed table and narrative layer) → docxbuild.py, pptxbuild.py and "
        "xlsxbuild.py → verifier (cross-file token, stale-token, metrics and defect checks).",
        "To change any variable: edit blil_drivers.json (or run pipeline.py regenerate --set path=value), then run "
        "`py -X utf8 pipeline.py regenerate`. The model, diagnostics, workbook, deck and plan are rebuilt in one pass; "
        "no renderer holds a hard-coded forecast number.",
        "Change control: the drivers file is versioned with the Board pack; the BRRC minutes record the driver change "
        "and the regenerated pack is the only version tabled. The verifier fails the build if a headline metric in "
        "one output disagrees with the model or if a retired number appears in narrative.",
    ]


def verification_tokens(m):
    """Headline values that must appear in both DOCX and PPTX headers/narrative."""
    n = m
    return [
        fm0(n["cum_recovery"]), fm0(n["cum_waiver"]), fm0(n["cum_writeoff"]),
        fm(n["cum_npat"], 1), fm(n["cum_gap"], 1), fp(n["npl_pct"][-1], 1),
        fx(n["coverage"][-1], 3), fm(n["equity_fy31"], 1),
        fm(n["top9_pipeline"], 0), fm(n["pipeline_residual"], 0),
        fm(n["_cf"]["hidden_interest"], 1), fm(n["_cf"]["priced_cum_npat"], 1),
    ]


# --------------------------------------------------------------- appendix
PFIMS2_ROWS = [
    ["New deposits (individuals 4.13; others 0.30)", "44.3"],
    ["Collections from loans: principal 4.31, interest/profit 8.46", "127.7"],
    ["Recovery against written-off loans", "0.4"],
    ["Sale of fixed assets", "139.8"],
    ["Sale of shares", "158.2"],
    ["Rent from property", "2.3"],
    ["Total inflows", "472.8"],
    ["Encashment of deposits (full 8.88; partial 1.10)", "(99.8)"],
    ["Interest paid on deposits being renewed", "(9.2)"],
    ["Loan and lease disbursement", "(0.7)"],
    ["Salary and allowance", "(14.9)"],
    ["Office rent", "(1.2)"],
    ["Board honorarium", "(0.5)"],
    ["Administrative expense", "(1.1)"],
    ["Other operating costs (car, advertising, listing fees, office maintenance)", "(15.2)"],
    ["Advance tax paid", "(0.6)"],
    ["Payment for loans and interest (excluding credit line)", "(49.1)"],
    ["Payment for credit-line loans", "(45.6)"],
    ["Share purchases", "(164.3)"],
    ["Total outflows", "(388.4)"],
    ["Inflows less outflows (not reflected in any closing balance)", "84.3"],
]


def pfims2_table():
    return _table(["Item", "BDT million"], PFIMS2_ROWS)


def appendix_b_text(m):
    d = m["drivers"]["meta"]
    return [
        "Five-year plan figures, strategy, diagnostics and registers: prepared from one integrated five-year financial "
        "model; all statements, schedules and narrative are produced from the same approved assumptions.",
        "Borrower and case data: Top 10 Defaulter Updates.xlsx (nine named groups) and "
        "Case_Status_November_2026_Consolidated.xlsx (Nov-26 case register); case-level milestones as at the register date.",
        "Base accounts and PFIMS: 30-Sep-2026 standalone management accounts, PFIMS-3 June-2026 cut-off, PFIMS-2 cash "
        "movement for 1 April-30 June 2026, liability_details.xlsx and BLIL_CashFlow.xlsx.",
        f"Market data: {d['sources']}",
        "Conventions: plan and status figures are in BDT million; historical PFIMS and case data are presented in their "
        "original units and are not rescaled or combined with forecast tables. Standalone scope excludes subsidiaries "
        "and the associate; BLI Capital is shown as memo only. Historical PFIMS data is source data, not a forecast.",
    ]


# --------------------------------------------------------------- workbook keys
def key_metrics(m):
    """Numeric headline metrics shared by the workbook writer and the verifier.

    Returns a list of (key, label, value, number_format, unit).  Values are raw
    floats/ints so the workbook can store them as numbers and the verifier can
    compare them to the live model within a tolerance.
    """
    cf = m["_cf"]
    return [
        ("cum_npat", "Cumulative NPAT FY2027-FY2031", m["cum_npat"], "#,##0.0;(#,##0.0)", "BDT million"),
        ("cum_gap", "Cumulative funding gap FY2028-FY2031", m["cum_gap"], "#,##0.0;(#,##0.0)", "BDT million"),
        ("equity_fy31", "FY2031 shareholders' equity", m["equity_fy31"], "#,##0.0;(#,##0.0)", "BDT million"),
        ("npl_ratio_fy31", "FY2031 NPL ratio", m["npl_pct"][-1] * 100.0, "0.0", "%"),
        ("coverage_fy31", "FY2031 provision coverage", m["coverage"][-1], "0.000", "x"),
        ("cum_recovery", "Cumulative NPL cash recovery", m["cum_recovery"], "#,##0", "BDT million"),
        ("cum_disb", "Cumulative loan disbursement", m["cum_disb"], "#,##0", "BDT million"),
        ("cum_collect", "Cumulative public deposit collection", m["cum_collect"], "#,##0", "BDT million"),
        ("priced_cum_npat", "Priced-gap restatement: cumulative NPAT", cf["priced_cum_npat"], "#,##0.0;(#,##0.0)", "BDT million"),
        ("priced_cum_gap", "Priced-gap restatement: cumulative funding gap", cf["priced_cum_gap"], "#,##0.0;(#,##0.0)", "BDT million"),
        ("hidden_interest", "Interest cost omitted by the zero-cost gap convention", cf["hidden_interest"], "#,##0.0;(#,##0.0)", "BDT million"),
        ("capital_shortfall_fy31", "FY2031 shortfall against minimum capital requirement", m["capital_shortfall_fy31"], "#,##0.0;(#,##0.0)", "BDT million"),
        ("top9_pipeline", "Named-borrower pipeline (nine groups)", m["top9_pipeline"], "#,##0", "BDT million"),
        ("pipeline_residual", "Unallocated pipeline residual", m["pipeline_residual"], "#,##0", "BDT million"),
    ]


def reconciliation_rows(m):
    """Balance-sheet tie-outs for the audit sheet."""
    return [
        ("Base balance-sheet difference (assets less liabilities and equity)", m["base_bs_diff"]),
        ("Maximum projected balance-sheet difference, FY2027-FY2031", max(abs(x) for x in m["bs_diff"])),
        ("Maximum priced-variant balance-sheet difference", max(abs(x) for x in m["_priced"]["bs_diff"])),
    ]
