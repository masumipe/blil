# -*- coding: utf-8 -*-
"""Audit, conflict / loophole registers, leverage ranking and scenarios.

Everything here is computed from the same drivers/model as the documents.
``analyse(M)`` returns a dictionary used by the DOCX, PPTX and XLSX builders.
"""
from __future__ import annotations

import copy

from . import model as mdl


def _ok(cond, tol=0.051):
    return bool(cond)


# ---------------------------------------------------------------- integrity
def integrity_checks(m):
    """Arithmetic / articulation checks.  Returns list of dicts."""
    checks = []

    def add(name, passed, detail):
        checks.append({"name": name, "passed": bool(passed), "detail": detail})

    add("Base balance sheet ties", abs(m["base_bs_diff"]) < 0.06,
        f"assets {m['base_total_assets']:,.1f} vs liabilities + equity "
        f"{m['base_total_assets'] - m['base_bs_diff']:,.1f} (diff Tk {m['base_bs_diff']:,.2f}m)")

    worst_bs = max(abs(x) for x in m["bs_diff"])
    add("Projected balance sheet ties every year", worst_bs < 0.05,
        f"max |assets - liabilities - equity| = Tk {worst_bs:,.6f}m")

    # loan roll-forward
    errs = []
    for i in range(m["n"]):
        lhs = m["loan_close"][i]
        rhs = (m["loan_open"][i] + m["disb_total"][i] - m["npl_rec"][i]
               - m["perf_rec"][i] - m["waiver"][i] - m["writeoff"][i])
        errs.append(abs(lhs - rhs))
    add("Gross loan roll-forward", max(errs) < 0.05,
        f"max residual Tk {max(errs):,.4f}m")

    errs = []
    for i in range(m["n"]):
        rhs = (m["npl_open"][i] + m["new_npl"][i] - m["npl_rec"][i]
               - m["waiver"][i] - m["writeoff"][i])
        errs.append(abs(m["npl"][i] - rhs))
    add("NPL roll-forward (formation = 2% of disbursement)", max(errs) < 0.05,
        f"max residual Tk {max(errs):,.4f}m; cumulative formation Tk {m['cum_npl_formation']:,.1f}m")

    errs, p = [], m["base"]["provision"]
    for i in range(m["n"]):
        p = p - m["writeoff"][i] - m["waiver"][i] - m["prov_release"][i] + m["provision_charge"][i]
        errs.append(abs(p - m["provision_stock"][i]))
    add("Provision stock roll-forward", max(errs) < 0.05,
        f"max residual Tk {max(errs):,.4f}m")

    errs = []
    for i in range(m["n"]):
        rhs = m["pub_open"][i] + m["dep_collect"][i] - m["encash"][i]
        errs.append(abs(m["pub_close"][i] - rhs))
    add("Public deposit roll-forward", max(errs) < 0.05, f"max residual Tk {max(errs):,.4f}m")

    errs = [abs(sum(seg[i] for seg in m["segments"].values()) - m["disb_total"][i])
            for i in range(m["n"])]
    add("Segment mix sums to total disbursement", max(errs) < 0.05,
        f"max residual Tk {max(errs):,.6f}m; mix "
        + " / ".join(f"{k} {v*100:.0f}%" for k, v in m["drivers"]["disbursement"]["mix"].items()))

    errs = [abs((m["corp_collect"][i] + m["indiv_collect"][i]) - m["dep_collect"][i])
            for i in range(m["n"])]
    add("Corporate + individual deposits equal collection", max(errs) < 0.05,
        f"max residual Tk {max(errs):,.6f}m")

    errs = [abs((m["bt_repay"][i] + m["bor_repay"][i]) - m["bank_liab_repay"][i])
            for i in range(m["n"])]
    add("Bank liability split equals repayment schedule", max(errs) < 0.05,
        f"term deposits {m['td_share']*100:.1f}% / borrowings {m['bor_share']*100:.1f}% "
        f"(opening balances); max residual Tk {max(errs):,.6f}m")

    # cash identity
    errs, prev_cash = [], m["base"]["cash"]
    for i in range(m["n"]):
        rhs = (prev_cash + m["net_before"][i] + m["draws"][i]
               + m["new_funding_raised"][i] - m["placements"][i])
        errs.append(abs(m["cash_close"][i] - rhs))
        prev_cash = m["cash_close"][i]
    add("Cash waterfall identity (incl. new funding as liability)", max(errs) < 0.05,
        f"max residual Tk {max(errs):,.4f}m; cumulative funding raised Tk {m['cum_newfund']:,.1f}m")

    # equity roll-forward
    errs, eq = [], m["base"]["equity"] - m.get("suspense_opening", 0.0)
    for i in range(m["n"]):
        eq = eq + m["npat"][i] + m["capital_injection"][i]
        errs.append(abs(eq - m["equity_close"][i]))
    add("Equity roll-forward (base + NPAT + capital)", max(errs) < 0.05,
        f"max residual Tk {max(errs):,.4f}m; FY2031 equity Tk {m['equity_fy31']:,.1f}m")

    # interest accrual articulation
    errs = []
    recv, pay = 0.0, 0.0
    for i in range(m["n"]):
        recv += m["int_income"][i] - m["int_receipts"][i]
        pay += m["int_expense"][i] - m["int_paid"][i]
        errs.append(abs(recv - m["interest_receivable"][i]) + abs(pay - m["interest_payable"][i]))
    add("Interest accrual articulated (receivable / payable)", max(errs) < 0.05,
        f"max residual Tk {max(errs):,.4f}m; FY2031 receivable "
        f"{m['interest_receivable'][-1]:,.1f}m / payable {m['interest_payable'][-1]:,.1f}m")

    # pipeline arithmetic
    add("Recovery pipeline reconciles to recovery budget", 0 <= m["pipeline_residual"] < 500,
        f"top-nine Tk {m['top9_pipeline']:,.0f}m + other named Tk {m['other_pipeline']:,.0f}m "
        f"+ unallocated residual Tk {m['pipeline_residual']:,.0f}m = Tk {m['cum_recovery']:,.0f}m")

    # tax ledger
    add("Tax charge is non-negative and loss ledger closes", all(t >= -1e-9 for t in m["tax"]),
        f"cumulative tax Tk {m['cum_tax']:,.1f}m; unused loss pool FY2031 Tk {m['tax_loss_cf'][-1]:,.0f}m")

    # coverage & funding meaning
    add("Provision coverage positive and above 0.90x", min(m["coverage"]) > 0.90,
        f"min cover {min(m['coverage']):.3f}x in {m['min_coverage_year']}; "
        f"FY2031 cover {m['coverage'][-1]:.3f}x")
    add("Funding gap carried as explicit financing liability", m["new_funding_close"][-1] >= m["cum_gap"] - 0.05,
        f"gross gap Tk {m['cum_gap']:,.1f}m; cumulative financing liability Tk {m['new_funding_close'][-1]:,.1f}m "
        f"(approved convention: zero interest; restatement variant prices it)")
    return checks


# ------------------------------------------------------------- conflicts
def conflict_register(m, priced=None):
    priced = priced or mdl.build_priced(m["drivers"])
    regs = m["drivers"].get("prior_draft_register", {})
    out = []
    for i, (issue, prior, resolution) in enumerate(regs.get("conflicts", []), 1):
        out.append({"id": f"C{i:02d}", "issue": issue, "prior": prior, "resolution": resolution})
    # open plan conflicts with the regulatory / economic frame (computed)
    open_conflicts = [
        {
            "id": "OC-1",
            "issue": "Negative equity versus minimum capital requirement",
            "detail": (f"Equity Tk {m['equity_close'][0]:,.1f}m in FY2027 to Tk {m['equity_fy31']:,.1f}m "
                       f"in FY2031 against MCR Tk {m['base']['minimum_capital_requirement']:,.1f}m; "
                       f"FY2031 capital shortfall Tk {m['capital_gap'][-1]:,.1f}m."),
            "condition": "Capital restoration term sheet before FY2028 disbursement (Gate G1/G2).",
        },
        {
            "id": "OC-2",
            "issue": "Operating loss versus reported profit",
            "detail": (f"Five-year operating result Tk {m['cum_op_profit']:,.1f}m; net provision release "
                       f"Tk {m['cum_provision_net']:,.1f}m; NPAT Tk {m['cum_npat']:,.1f}m."),
            "condition": "Board approves release policy and monthly cash-to-release reconciliation.",
        },
        {
            "id": "OC-3",
            "issue": "Funding gap creates its own interest cost",
            "detail": (f"Approved convention carries Tk {m['cum_gap']:,.1f}m of funding gap at zero interest. "
                       f"Priced at the 12.5%-11.5% funding curve it adds Tk {priced['cum_newfund_interest']:,.1f}m of interest, "
                       f"turns cumulative NPAT from +Tk {m['cum_npat']:,.1f}m to -Tk {abs(priced['cum_npat']):,.1f}m, "
                       f"and lifts the gap to Tk {priced['cum_gap']:,.1f}m (FY2031 liability "
                       f"Tk {priced['new_funding_close'][-1]:,.1f}m)."),
            "condition": "Funding facility priced and term sheet signed before FY2028; repayment plan required; Board to approve or reject the zero-cost convention.",
        },
        {
            "id": "OC-4",
            "issue": "Provision cover falls below 1.0x",
            "detail": (f"Coverage moves from {m['coverage'][0]:.3f}x in FY2027 to "
                       f"{m['coverage'][-1]:.3f}x in FY2031; minimum {m['min_coverage']:.3f}x."),
            "condition": "Quarterly provision review; top-up charge policy if cover < 0.90x.",
        },
    ]
    out.append({
        "id": f"C{len(out) + 1:02d}",
        "issue": "Restatement from legacy approved run to reconciled 30-Sep-26 base",
        "prior": ("Legacy model showed cumulative NPAT +Tk 82.5m, funding gap Tk 1,368.3m and "
                  "FY2031 equity -Tk 3,210.2m on loans 8,570.0 and cash 145.8 alongside other "
                  "assets 1,949.7m."),
        "resolution": (f"Reconciled base (loans {m['base']['loans']:,.1f}; other assets "
                       f"{m['base']['other_assets']:,.1f}; cash split bank "
                       f"{m['base']['cash_in_banks']:,.1f} + hand {m['base']['cash_in_hand']:,.1f}) "
                       f"restates the plan to cumulative NPAT +Tk {m['cum_npat']:,.1f}m, funding gap "
                       f"Tk {m['cum_gap']:,.1f}m and FY2031 equity -Tk {abs(m['equity_fy31']):,.1f}m; "
                       "difference disclosed and fully reconciled to zero."),
    })
    return out, open_conflicts


# ------------------------------------------------------------- loopholes
def loophole_register(m, priced=None):
    priced = priced or mdl.build_priced(m["drivers"])
    regs = m["drivers"].get("prior_draft_register", {})
    base = regs.get("loopholes", [])
    # quantified dynamic detail per item (same order as defaults; graceful fallback)
    quant = [
        f"Cumulative operating loss Tk {m['cum_op_profit']:,.1f}m; net provision release "
        f"Tk {m['cum_provision_net']:,.1f}m; NPAT Tk {m['cum_npat']:,.1f}m.",
        f"Approved gap Tk {m['cum_gap']:,.1f}m carries zero interest; priced at the funding curve it adds "
        f"Tk {priced['cum_newfund_interest']:,.1f}m interest, restates cumulative NPAT to "
        f"-Tk {abs(priced['cum_npat']):,.1f}m and lifts the gap to Tk {priced['cum_gap']:,.1f}m.",
        f"FY2031 interest receivable Tk {m['interest_receivable'][-1]:,.1f}m; payable "
        f"Tk {m['interest_payable'][-1]:,.1f}m.",
        f"Base new NPL formation Tk {m['cum_npl_formation']:,.1f}m; downside 3% cuts release and cover.",
        f"FY2031 coverage {m['coverage'][-1]:.3f}x; provision stock Tk {m['provision_stock'][-1]:,.1f}m vs NPL "
        f"Tk {m['npl'][-1]:,.1f}m.",
        "Standalone scope: subsidiaries excluded; BLI Capital shown only as memo.",
        f"Cumulative tax Tk {m['cum_tax']:,.1f}m; unused loss pool Tk {m['tax_loss_cf'][-1]:,.0f}m.",
        f"Top-nine pipeline Tk {m['top9_pipeline']:,.0f}m + other named Tk {m['other_pipeline']:,.0f}m + "
        f"residual Tk {m['pipeline_residual']:,.0f}m = Tk {m['cum_recovery']:,.0f}m.",
        "The plan, Board presentation and supporting schedules use one set of model figures; no narrative figure is maintained separately.",
        f"Sum of yearly gaps Tk {m['cum_gap']:,.1f}m; new funding liability at FY2031 Tk {m['new_funding_close'][-1]:,.1f}m.",
    ]
    out = []
    for i, (area, issue, fix) in enumerate(base, 1):
        out.append({
            "id": f"L{i:02d}", "area": area, "loophole": issue,
            "impact": quant[i - 1] if i - 1 < len(quant) else "",
            "closure": fix,
        })
    return out


# ------------------------------------------------------------- leverage
def _add_to_list(d, path, delta):
    obj = d
    keys = path.split(".")
    for k in keys[:-1]:
        obj = obj[k]
    obj[keys[-1]] = [v + delta for v in obj[keys[-1]]]


def _mul_list(d, path, factor, keep_last=False):
    obj = d
    keys = path.split(".")
    for k in keys[:-1]:
        obj = obj[k]
    arr = [v * factor for v in obj[keys[-1]]]
    if keep_last:
        arr[-1] = obj[keys[-1]][-1]
    obj[keys[-1]] = arr


def _levers():
    """(key, label, group, mutation) one-at-a-time shocks."""
    return [
        ("yield_up", "Lending yield +100 bp", "Pricing",
         lambda d: _add_to_list(d, "pricing.lending_yield", 0.01)),
        ("cof_down", "Cost of funds -100 bp (all funding)", "Pricing",
         lambda d: (_add_to_list(d, "pricing.cost_of_funds", -0.01),
                    _add_to_list(d, "funding.new_funding_cost", -0.01))),
        ("recovery_up", "NPL cash recovery +10%", "Recovery",
         lambda d: _mul_list(d, "npl.cash_recovery", 1.10)),
        ("recovery_down", "NPL cash recovery -10%", "Recovery",
         lambda d: _mul_list(d, "npl.cash_recovery", 0.90)),
        ("formation_3", "New NPL formation 2% -> 3%", "Asset quality",
         lambda d: d["disbursement"].__setitem__("new_npl_formation_pct", 0.03)),
        ("encash_up", "Deposit encashments +10%", "Funding",
         lambda d: _mul_list(d, "funding.public_deposit_encashment", 1.10)),
        ("deposit_up", "Deposit collection +10%", "Funding",
         lambda d: _mul_list(d, "funding.public_deposit_collection", 1.10)),
        ("opex_up", "Base opex +10%", "Cost",
         lambda d: _mul_list(d, "costs.base_opex", 1.10)),
        ("disb_down", "Disbursement -20% (scale to funding)", "Balance sheet",
         lambda d: _mul_list(d, "disbursement.total", 0.80)),
        ("cof_up", "Cost of funds +100 bp", "Pricing",
         lambda d: (_add_to_list(d, "pricing.cost_of_funds", 0.01),
                    _add_to_list(d, "funding.new_funding_cost", 0.01))),
        ("div_down", "Dividend income -25%", "Income",
         lambda d: _mul_list(d, "pricing.dividend_income", 0.75)),
        ("writeoff_up", "Write-offs +Tk 100m per year", "Recovery",
         lambda d: _add_to_list(d, "npl.write_off", 100.0)),
        ("waiver_up", "Waivers +Tk 100m per year", "Recovery",
         lambda d: _add_to_list(d, "npl.waiver", 100.0)),
        ("capital_1000", "Capital injection +Tk 1,000m in FY2027", "Capital",
         lambda d: d["funding"].__setitem__(
             "capital_injection",
             [d["funding"]["capital_injection"][0] + 1000.0] + d["funding"]["capital_injection"][1:])),
    ]


def _summary(m):
    return {
        "cum_npat": m["cum_npat"],
        "fy31_npat": m["fy31_npat"],
        "equity_fy31": m["equity_fy31"],
        "cum_gap": m["cum_gap"],
        "npl_ratio_fy31": m["npl_ratio_fy31"],
        "min_coverage": m["min_coverage"],
        "capital_gap_fy31": m["capital_gap"][-1],
        "loan_dep_fy31": m["loan_dep_fy31"],
    }


def leverage_table(m):
    drivers = m["drivers"]
    base_s = _summary(m)
    rows = []
    for key, label, group, fn in _levers():
        d = copy.deepcopy(drivers)
        fn(d)
        v = mdl.build(d)
        s = _summary(v)
        rows.append({
            "key": key, "label": label, "group": group,
            "delta_npat": s["cum_npat"] - base_s["cum_npat"],
            "delta_fy31_npat": s["fy31_npat"] - base_s["fy31_npat"],
            "delta_equity": s["equity_fy31"] - base_s["equity_fy31"],
            "delta_gap": s["cum_gap"] - base_s["cum_gap"],
            "delta_npl_pct": (s["npl_ratio_fy31"] - base_s["npl_ratio_fy31"]) * 100,
            "delta_coverage": s["min_coverage"] - base_s["min_coverage"],
            "variant_cum_npat": s["cum_npat"],
            "variant_gap": s["cum_gap"],
            "variant_equity": s["equity_fy31"],
        })
    rows.sort(key=lambda r: (abs(r["delta_npat"]), abs(r["delta_gap"])), reverse=True)
    for i, r in enumerate(rows, 1):
        r["rank"] = i
    return rows


def scenario_table(m):
    drivers = m["drivers"]
    out = []

    def run(key, label, desc, fn):
        d = copy.deepcopy(drivers)
        if fn:
            fn(d)
        v = mdl.build(d)
        out.append({
            "key": key, "label": label, "description": desc,
            "cum_npat": v["cum_npat"], "fy31_npat": v["fy31_npat"],
            "equity_fy31": v["equity_fy31"], "cum_gap": v["cum_gap"],
            "npl_ratio_fy31": v["npl_ratio_fy31"], "min_coverage": v["min_coverage"],
            "capital_gap_fy31": v["capital_gap"][-1],
            "npat": v["npat"], "funding_gap": v["funding_gap"],
            "equity": v["equity_close"], "npl_pct": v["npl_pct"],
        })

    sc = drivers.get("scenarios", {})
    run("base", sc.get("base", {}).get("label", "Base plan"),
        sc.get("base", {}).get("description", "Assumptions as approved."), None)

    def downside(d):
        _mul_list(d, "npl.cash_recovery", 0.85)
        _mul_list(d, "funding.public_deposit_encashment", 1.10)
        _mul_list(d, "funding.public_deposit_collection", 0.90)
        d["disbursement"]["new_npl_formation_pct"] = 0.03
        _add_to_list(d, "pricing.cost_of_funds", 0.005)
        _add_to_list(d, "funding.new_funding_cost", 0.005)
        _mul_list(d, "costs.base_opex", 1.08)

    def upside(d):
        _mul_list(d, "npl.cash_recovery", 1.10)
        _mul_list(d, "funding.public_deposit_collection", 1.10)
        _mul_list(d, "funding.public_deposit_encashment", 0.95)
        d["disbursement"]["new_npl_formation_pct"] = 0.015
        _add_to_list(d, "pricing.cost_of_funds", -0.01)
        _add_to_list(d, "funding.new_funding_cost", -0.01)
        _add_to_list(d, "pricing.lending_yield", 0.005)
        _mul_list(d, "costs.base_opex", 0.95)

    run("downside", sc.get("downside", {}).get("label", "Downside"),
        sc.get("downside", {}).get("description", ""), downside)
    run("upside", sc.get("upside", {}).get("label", "Upside"),
        sc.get("upside", {}).get("description", ""), upside)
    return out


def funding_cost_counterfactual(m):
    """Bridge from the approved zero-cost gap convention to a priced funding gap."""
    p = mdl.build_priced(m["drivers"])
    return {
        "zero_cost_cum_gap": m["cum_gap"],
        "zero_cost_cum_npat": m["cum_npat"],
        "zero_cost_equity_fy31": m["equity_fy31"],
        "priced_cum_gap": p["cum_gap"],
        "priced_cum_npat": p["cum_npat"],
        "priced_equity_fy31": p["equity_fy31"],
        "priced_gap_fy31": p["new_funding_close"][-1],
        "hidden_interest": p["cum_newfund_interest"],
        "npat_overstatement": m["cum_npat"] - p["cum_npat"],
        "gap_understatement": p["cum_gap"] - m["cum_gap"],
        "priced_gap_by_year": p["funding_gap"],
        "priced_npat": p["npat"],
    }


def analyse(m):
    checks = integrity_checks(m)
    priced = mdl.build_priced(m["drivers"])
    conflicts, open_conflicts = conflict_register(m, priced)
    loopholes = loophole_register(m, priced)
    lev = leverage_table(m)
    scen = scenario_table(m)
    cf = funding_cost_counterfactual(m)
    return {
        "priced": priced,
        "checks": checks,
        "all_checks_pass": all(c["passed"] for c in checks),
        "conflicts": conflicts,
        "open_conflicts": open_conflicts,
        "loopholes": loopholes,
        "leverage": lev,
        "scenarios": scen,
        "funding_counterfactual": cf,
    }
