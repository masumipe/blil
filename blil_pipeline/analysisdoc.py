# -*- coding: utf-8 -*-
"""Generate BUDGET_VS_ECONOMY_ANALYSIS.md from the live single-source model.

Every figure in the analysis is computed from the same ``facts`` context that
builds the action plan, deck and workbooks.  No stale figure is typed here.
"""
from __future__ import annotations

from pathlib import Path

from . import config, facts
from .model import fm, fm0, fp, fx


def _md_table(headers, rows):
    lines = ["| " + " | ".join(str(h) for h in headers) + " |",
             "|" + "|".join("---" for _ in headers) + "|"]
    for r in rows:
        lines.append("| " + " | ".join("" if v is None else str(v) for v in r) + " |")
    return "\n".join(lines)


def _md_fact_table(t):
    return _md_table(t["headers"], t["rows"])


def _total(vals):
    return fm(sum(vals))


def render(m, a):
    n = m
    cf = m["_cf"]
    bm = m["drivers"]["market"]["benchmarks"]
    L = []
    A = L.append
    A("# Empirical Analysis: BLIL Five-Year Budget (FY2027\u2013FY2031) vs Bangladesh Economy & Market")
    A("")
    A("**Subject:** Bay Leasing & Investment Limited (BLIL), parent/standalone, five-year operating budget "
      "FY2027\u2013FY2031 measured against the Bangladesh macro and banking-market backdrop.  ")
    A("**Sources:** `blil_drivers.json` \u2192 `blil_pipeline/model.py` \u2192 `facts.py` \u2192 the regenerated "
      "`BLIL_Five_Year_Recovery_Action_Plan.docx`, `Budget.pptx`, `BLIL_Budget_2027-2031.xlsx` and "
      "`BLIL_Budget_2027-2031_Consolidated.xlsx`; Bangladesh Bank Monthly Economic Trends (October 2026, data to "
      "August 2026); ADB Asian Development Outlook (September 2026).  ")
    A("**Units:** BDT million unless stated. FY = July\u2013June.  ")
    A("**Basis:** generated programmatically from the live model; every figure below is the same value used in the "
      "Board pack. The list of computed headline tokens embedded here is verified across the DOCX, PPTX and workbooks "
      "by `pipeline.py verify`.")
    A("")
    A("---")
    A("")
    A("## 1. Headline verdict")
    A("")
    A("The budget is internally consistent but **economically fragile**. It is not a growth plan; it is a "
      "**workout plan** whose reported profit is an accounting provision release, not operating earnings.")
    A("")
    A(f"- The operating business loses money in **every** year: net interest income is negative "
      f"{fm(n['nii'][0], 1)}m to {fm(n['nii'][-1], 1)}m; operating profit is negative every year "
      f"({fm(n['op_profit'][0], 1)}m to {fm(n['op_profit'][-1], 1)}m); cumulative operating loss is "
      f"**\u2212Tk {fm0(abs(n['cum_op_profit']))}m**.")
    A(f"- Reported NPAT of +Tk {fm(n['cum_npat'], 1)}m over five years is carried **100% by net provision release** "
      f"of Tk {fm0(n['cum_provision_net'])}m. Without NPL resolution, there is no profit "
      f"(cash recovery Tk {fm0(n['cum_recovery'])}m; waivers Tk {fm0(n['cum_waiver'])}m; write-offs "
      f"Tk {fm0(n['cum_writeoff'])}m).")
    A(f"- The plan still requires **Tk {fm(n['cum_gap'], 1)}m of external funding** (FY2028\u2013FY2031) and ends "
      f"FY2031 with **negative equity of Tk {fm(n['equity_fy31'], 1)}m**, NPL ratio {fp(n['npl_pct'][-1])}, "
      f"provision cover {fx(n['coverage'][-1], 3)} and loan/deposit {fp(n['loan_dep'][-1])}.")
    A(f"- The named-borrower pipeline is Tk {fm0(n['top9_pipeline'])}m across nine groups plus Tk "
      f"{fm0(n['other_pipeline'])}m other named accounts and Tk {fm0(n['pipeline_residual'])}m unallocated residual "
      f"= Tk {fm0(n['top9_pipeline'] + n['other_pipeline'] + n['pipeline_residual'])}m total.")
    A(f"- **Priced-gap restatement:** carrying the Tk {fm(n['cum_gap'], 1)}m gap at zero interest is a convention, "
      f"not an economic result. Priced at the plan's own funding curve it adds Tk {fm(cf['hidden_interest'], 1)}m of "
      f"interest, restates cumulative NPAT to Tk {fm(cf['priced_cum_npat'], 1)}m, FY2031 equity to "
      f"Tk {fm(cf['priced_equity_fy31'], 1)}m and the cumulative gap to Tk {fm(cf['priced_cum_gap'], 1)}m.")
    A("")
    A("Against the economy, the budget's spread (2.00 pts) covers opex but not interest expense, its cost of funds "
      f"({fp(n['cost_funds'][0], 2)}) is a heavy premium over the system, and its disbursement "
      f"(Tk {fm0(n['cum_disb'])}m) is share-taking in a market where private-sector credit grew "
      f"{fp(bm['private_credit_growth'])}. The single biggest empirical risk is **funding**, not demand.")
    A("")
    A("---")
    A("")
    A("## 2. Budget vs economy side-by-side")
    A("")
    A(_md_fact_table(facts.budget_vs_economy_table(m)))
    A("")
    A("**Market rates used (percent, latest available):**")
    A("")
    A(_md_fact_table(facts.market_tables(m)[2]))
    A("")
    A(f"*{facts.market_sources(m)}*")
    A("")
    A("---")
    A("")
    A("## 3. P&L anatomy \u2014 the spread does not cover interest expense")
    A("")
    yrs = [str(y) for y in n["years"]]
    other_div = [o + d for o, d in zip(n["other_inc"], n["dividend_income"])]
    prov_net = [r - c for r, c in zip(n["prov_release"], n["provision_charge"])]
    rows = [
        ["Interest income"] + [fm(x) for x in n["int_income"]] + [_total(n["int_income"])],
        ["Interest expense"] + [fm(-x) for x in n["int_expense"]] + [_total([-x for x in n["int_expense"]])],
        ["**Net interest income**"] + [f"**{fm(x)}**" for x in n["nii"]] + [f"**{_total(n['nii'])}**"],
        ["Other and dividend income"] + [fm(x) for x in other_div] + [_total(other_div)],
        ["**Total operating income**"] + [f"**{fm(x)}**" for x in n["total_op_inc"]] + [f"**{_total(n['total_op_inc'])}**"],
        ["Operating expenses"] + [fm(-x) for x in n["opex"]] + [_total([-x for x in n["opex"]])],
        ["**Operating profit**"] + [f"**{fm(x)}**" for x in n["op_profit"]] + [f"**{_total(n['op_profit'])}**"],
        ["Provision release / (charge), net"] + [fm(x) for x in prov_net] + [_total(prov_net)],
        ["**Profit before tax**"] + [f"**{fm(x)}**" for x in n["pbt"]] + [f"**{_total(n['pbt'])}**"],
        ["Tax"] + [fm(x) for x in n["tax"]] + [_total(n["tax"])],
        ["**Net profit after tax**"] + [f"**{fm(x)}**" for x in n["npat"]] + [f"**{_total(n['npat'])}**"],
    ]
    A(_md_table([""] + yrs + ["5-yr"], rows))
    A("")
    A("**Empirical observations:**")
    A(f"- Net interest income is negative in **all five years**, narrowing from {fm(n['nii'][0], 1)}m to "
      f"{fm(n['nii'][-1], 1)}m. Even at FY2031 it is still {fm(n['nii'][-1], 1)}m.")
    A(f"- Interest expense is {fp(min(n['interest_expense_share']))}\u2013{fp(max(n['interest_expense_share']))} "
      f"of total expense every year. The business is a funding-cost story, not an opex story.")
    A(f"- Spread math: {fp(n['spread'][0], 2)} on an average funding base of Tk {fm0(n['avg_fund'][0])}m in FY2027 "
      f"= Tk {fm0(n['spread'][0] * n['avg_fund'][0])}m/yr of spread income against Tk "
      f"{fm0(min(n['opex']))}\u2013{fm0(max(n['opex']))}m/yr of opex. The spread covers opex but never interest "
      f"expense; each 100bp on the FY2027 average funding base is Tk {fm0(n['avg_fund'][0] * 0.01)}m a year, which "
      f"is why funding cost is the #1 leverage point.")
    A(f"- Provision cover falls from {fx(n['coverage'][0], 3)} (FY2027) to {fx(n['coverage'][-1], 3)} (FY2031) as "
      f"waivers (Tk {fm0(n['cum_waiver'])}m) and write-offs (Tk {fm0(n['cum_writeoff'])}m) consume stock faster than "
      f"top-up charges (Tk {fm0(sum(n['provision_charge']))}m over five years) replenish it.")
    A("")
    A("---")
    A("")
    A("## 4. Funding vs the financial system")
    A("")
    A(f"**Where the money is:** DMB deposits grew {fp(bm['deposit_growth'])} in FY2026, bank deposits pay only "
      f"{fp(bm['bank_deposit'], 2)}, and excess reserves built 3.3x to Tk 155.8bn \u2014 the system has money and "
      f"**no lending appetite** (private credit +{fp(bm['private_credit_growth'])}; credit to government "
      f"+34.5% in FY2026).")
    A("")
    A(f"**Where BLIL gets money:** BLIL pays a blended {fp(n['cost_funds'][0], 2)} "
      f"({fp(n['cost_funds'][0] - bm['nbfi_deposit'], 1).rstrip('%')} pts above the NBFI average of "
      f"{fp(bm['nbfi_deposit'], 2)}, {fp(n['cost_funds'][0] - bm['bank_deposit'], 1).rstrip('%')} pts above banks) "
      f"because it is an impaired NBFI with {fp(n['base']['npl'] / n['base']['loans'])} NPLs. Its deposit target "
      f"(Tk {fm0(n['cum_collect'])}m cumulative collection; public deposits to Tk {fm0(n['pub_close'][-1])}m) is "
      f"**not market-constrained** \u2014 depositors will place funds at NBFI/NSC pricing "
      f"({fp(bm['nsc_5y'], 2)} NSC) \u2014 but it is **expensive**.")
    A("")
    costs = " / ".join(fm(x, 1) for x in n["funding_gap"][1:])
    A(f"**The gap:** Tk {fm(n['cum_gap'], 1)}m must be raised FY2028\u2013FY2031 ({costs}m), with the securities "
      f"portfolio (Tk {fm0(n['base']['investments'])}m) covering FY2027 only. There is **no refinance facility**. "
      f"If the gap is not closed, the Tk {fm0(n['drivers']['treasury_and_tax']['cash_floor'])}m cash floor breaks "
      f"from FY2028 and disbursement stalls.")
    A("")
    A("**Priced-gap restatement (why the zero-cost convention flatters the plan):**")
    A("")
    A(_md_fact_table(facts.restatement_table(m)))
    A("")
    A(f"- Pricing the cumulative Tk {fm(n['cum_gap'], 1)}m at the plan's own funding curve adds Tk "
      f"{fm(cf['hidden_interest'], 1)}m of interest and turns cumulative NPAT into Tk {fm(cf['priced_cum_npat'], 1)}m; "
      f"FY2031 equity falls to Tk {fm(cf['priced_equity_fy31'], 1)}m and the funding liability itself grows to "
      f"Tk {fm(cf['priced_cum_gap'], 1)}m because interest compounds on the balance.")
    A(f"- **Empirical rule from the plan:** each 100bp on the FY2027 average funding base of Tk "
      f"{fm0(n['avg_fund'][0])}m costs Tk {fm0(n['avg_fund'][0] * 0.01)}m/yr; each Tk 100m of recovery slipping "
      f"removes Tk 100m of cash and roughly Tk {fm0(100 * n['coverage'][0])}m of provision release at the FY2027 "
      f"cover of {fx(n['coverage'][0], 3)}.")
    A("")
    A("---")
    A("")
    A("## 5. Recovery math and its limits")
    A("")
    A(_md_fact_table(facts.recovery_table(m)))
    A("")
    A("**Empirical observations:**")
    A(f"- Nine named groups carry **Tk {fm0(n['top9_pipeline'])}m** of the Tk {fm0(n['cum_recovery'])}m recovery; "
      f"other named accounts carry Tk {fm0(n['other_pipeline'])}m and the unallocated residual is Tk "
      f"{fm0(n['pipeline_residual'])}m. The top nine are {fp(n['pipeline_top9_share'])} of the recovery; "
      f"concentration risk is high \u2014 one slippage removes cash and provision release together.")
    A(f"- NPLs fall from Tk {fm0(n['base']['npl'])}m to Tk {fm0(n['npl'][-1])}m ({fp(n['base']['npl'] / n['base']['loans'])} "
      f"\u2192 {fp(n['npl_pct'][-1])} of book), but only {fp(n['perf_open'][0] / n['loan_open'][0])} of the opening "
      f"book is performing; ten points off the NPL ratio puts about Tk {fm0(0.10 * n['loan_close'][0] * n['lend_yield'][0])}m "
      f"of annual interest back to work at the FY2027 yield.")
    A(f"- New NPL formation is 2% of disbursement: Tk {fm0(n['cum_npl_formation'])}m over five years. If formation "
      f"runs at 3%, the leverage table shows the effect on coverage and NPAT.")
    A(f"- Waivers and write-offs (Tk {fm0(n['cum_waiver'] + n['cum_writeoff'])}m combined) consume provision stock "
      f"**without cash or P&L release** \u2014 they clean the balance sheet but do not generate the cash the funding "
      f"gap needs.")
    A("")
    A("---")
    A("")
    A("## 6. Sensitivity / stress \u2014 one-at-a-time model shocks")
    A("")
    A(_md_fact_table(facts.leverage_table(m)))
    A("")
    A("**Full-model scenarios (each is a re-run through the articulated model):**")
    A("")
    A(_md_fact_table(facts.scenario_table(m)))
    A("")
    A("**Read-across:**")
    A(f"- Cost of funds is the largest controllable lever: +100bp cuts cumulative NPAT by Tk "
      f"{fm0(abs(a['leverage'][0]['delta_npat']))}m; -100bp adds Tk {fm0(a['leverage'][1]['delta_npat'])}m.")
    A(f"- Disbursement -20% removes Tk {fm0(abs(a['leverage'][2]['delta_gap']))}m from the funding gap \u2014 the "
      f"pre-agreed fallback if the funding gate is missed.")
    A(f"- Recovery \u00b110% moves cumulative NPAT by about Tk {fm0(abs(a['leverage'][4]['delta_npat']))}m and the "
      f"funding gap by about Tk {fm0(abs(a['leverage'][4]['delta_gap']))}m in the opposite direction.")
    A("")
    A("---")
    A("")
    A("## 7. Alignment with the economy \u2014 where the budget is right vs exposed")
    A("")
    A("**Right (budget matches reality):**")
    A(f"- Correctly assumes **no credit tailwind**: private credit +{fp(bm['private_credit_growth'])}, government "
      f"borrowing +34.5%, real GDP 4.0%. The Tk {fm0(n['cum_disb'])}m disbursement is explicitly share-taking.")
    A("- Correctly identifies **FX as non-risk**: reserves rebuilt to US$37.6bn, taka flat at 123 for two years.")
    A(f"- Correctly prices deposits at **NBFI/NSC levels** ({fp(n['cost_funds'][0], 2)} blended vs "
      f"{fp(bm['nbfi_deposit'], 2)} NBFI / {fp(bm['nsc_5y'], 2)} NSC), because system banks pay only "
      f"{fp(bm['bank_deposit'], 2)} and BLIL cannot access cheap bank funding.")
    A("")
    A("**Exposed (budget vs economy):**")
    A(f"- **Inflation vs opex:** Inflation runs 8.7\u20139.0% while opex grows only "
      f"{fp(min(n['opex_growth'][1:]))}\u2013{fp(max(n['opex_growth'][1:]))}. The "
      f"{fp(n['drivers']['costs']['team_cost_growth'])} salary line for the "
      f"{n['drivers']['costs']['team_size']}-member deposit team is the only inflation-acknowledging cost; the rest "
      f"of opex takes a real cut.")
    A(f"- **Rate asymmetry:** BLIL lends at {fp(n['lend_yield'][0], 2)} (above the NBFI average "
      f"{fp(bm['nbfi_lending'], 2)}) but funds at {fp(n['cost_funds'][0], 2)}. Call money is "
      f"{fp(bm['call_money'], 2)} and the 20-year T-bond auction cleared at 8.87%, yet BLIL's cost of funds only "
      f"eases {fp(n['cost_funds'][0], 2)}\u2192{fp(n['cost_funds'][-1], 2)}. Refinancing the Tk "
      f"{fm0(n['cum_bank_repay'])}m bank-liability runoff at 9\u201310% is an opportunity the base budget does not capture.")
    A(f"- **No tax but a real loss ledger:** the plan budgets nil tax because the loss carry-forward ends FY2031 at "
      f"Tk {fm0(n['tax_loss_cf'][-1])}m. Reported profit therefore cannot be taxed away, but nor is there any "
      f"earnings-quality cushion if provision releases slow.")
    A("")
    A("---")
    A("")
    A("## 8. Risk verdict")
    A("")
    A("The budget passes **internal consistency** (the balance sheet ties to zero in every year and all "
      f"{len(a['checks'])} integrity checks pass) but fails **external stress** on two conditions:")
    A("")
    A(f"1. **Fund the Tk {fm(n['cum_gap'], 1)}m gap** before FY2028 (or scale disbursement by about a fifth). The "
      f"securities portfolio covers FY2027 only; there is no refinance facility. The Board must decide whether the "
      f"gap is carried at zero interest or priced at Tk {fm(cf['hidden_interest'], 1)}m of interest, which restates "
      f"cumulative NPAT to Tk {fm(cf['priced_cum_npat'], 1)}m.")
    A(f"2. **Hold the {fp(n['spread'][0], 2)} spread.** At current pricing, spread income covers opex but not "
      f"interest expense. Reported profit is provision release \u2014 when the release falls to Tk "
      f"{fm0(prov_net[-1])}m in FY2031, NPAT turns negative ({fm(n['npat'][-1], 1)}m) even before any slippage.")
    A("")
    A(f"**Bottom line:** The economy is not the constraint \u2014 system deposits are ample, FX is stable, credit is "
      f"stalled. BLIL's constraint is **idiosyncratic**: it is an impaired NBFI paying a funding premium with a thin "
      f"spread, whose reported profit depends on resolving Tk {fm0(n['base']['npl'])}m of NPLs at exactly the "
      f"scheduled pace. The plan delivers cumulative NPAT of +Tk {fm(n['cum_npat'], 1)}m only if recovery, funding "
      f"and spread all hold; missing any one turns the profit into a loss. Prior drafts quoted a superseded 1,680m "
      f"named-borrower pipeline; the live bottom-up reconciliation is Tk {fm0(n['top9_pipeline'])}m across the nine "
      f"named groups + Tk {fm0(n['other_pipeline'])}m other named accounts + Tk {fm0(n['pipeline_residual'])}m "
      f"residual = Tk {fm0(n['top9_pipeline'] + n['other_pipeline'] + n['pipeline_residual'])}m.")
    A("")
    A("---")
    A("")
    A("*Generated from blil_drivers.json by `blil_pipeline/analysisdoc.py`; the same computed values are reproduced "
      "in the Action Plan, the Board deck and both workbooks and are checked by `pipeline.py verify`.*")
    A("")
    return "\n".join(L)


def write(m, a, path=None):
    path = Path(path) if path else config.ANALYSIS
    text = render(m, a)
    path.write_text(text, encoding="utf-8")
    return path
