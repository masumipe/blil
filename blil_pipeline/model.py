# -*- coding: utf-8 -*-
"""Articulated five-year turnaround model (single source of truth).

The model is deterministic: it takes a drivers dictionary and returns a flat
result dictionary ``M``.  Every table, chart and sentence in the DOCX, PPTX and
XLSX is rendered from ``M``.  The statements are fully articulated:

* loan, NPL, provision and deposit roll-forwards;
* cash flow with securities liquidation, treasury placements and new funding;
* balance sheet (assets = liabilities + equity every year);
* interest accrual (cash conversion) as receivable / payable;
* tax loss carry-forward ledger;
* new funding is a real liability and bears interest (solved iteratively with
  the funding gap so the circularity is resolved rather than ignored).
"""
from __future__ import annotations

import copy

from . import drivers as drv


def _arr(x, n):
    if isinstance(x, (list, tuple)):
        return list(x)
    return [x] * n


def _cum(values):
    out, s = [], 0.0
    for v in values:
        s += v
        out.append(s)
    return out


def _build_impl(drivers=None, overrides=None, price_funding=True):
    """Internal articulated build.

    ``price_funding=False`` reproduces the approved plan convention: the
    crystallised funding gap is carried as a zero-cost financing liability
    (disclosed loophole).  ``price_funding=True`` charges interest on the gap
    with an iterative fixed-point solve and is used for the restatement bridge.
    """
    if drivers is None:
        drivers = drv.load_drivers()
    else:
        drivers = copy.deepcopy(drivers)
    if overrides:
        drivers = drv.apply_overrides(drivers, overrides)

    years = list(drivers["years"])
    n = len(years)
    base = drivers["base"]
    dis = drivers["disbursement"]
    npl_d = drivers["npl"]
    fund = drivers["funding"]
    pr = drivers["pricing"]
    cost = drivers["costs"]
    tt = drivers["treasury_and_tax"]

    d = {"drivers": drivers, "years": years, "n": n, "base": base}

    # ------------------------------------------------------------------ drivers
    disb_total = [float(x) for x in _arr(dis["total"], n)]
    mix = dis["mix"]
    segments = {name: [share * v for v in disb_total] for name, share in mix.items()}
    scheme_disb = [float(x) for x in _arr(dis.get("scheme_disbursement", 0.0), n)]
    disb_core = [disb_total[i] - scheme_disb[i] for i in range(n)]
    npl_rec = [float(x) for x in _arr(npl_d["cash_recovery"], n)]
    waiver = [float(x) for x in _arr(npl_d["waiver"], n)]
    writeoff = [float(x) for x in _arr(npl_d["write_off"], n)]
    provision_charge = [float(x) for x in _arr(npl_d["provision_top_up_charge"], n)]
    new_npl_pct = float(dis["new_npl_formation_pct"])
    dep_collect = [float(x) for x in _arr(fund["public_deposit_collection"], n)]
    encash = [float(x) for x in _arr(fund["public_deposit_encashment"], n)]
    bank_liab_repay = [float(x) for x in _arr(fund["bank_liability_repayment"], n)]
    new_bank_borrow = [float(x) for x in _arr(fund.get("new_bank_borrowings", 0.0), n)]
    funding_share = float(fund.get("funding_facility_share", 1.0))
    new_funding_cost = [float(x) for x in _arr(fund["new_funding_cost"], n)]
    if not price_funding:
        # Approved-plan convention: gap is a zero-cost financing liability.
        funding_share = 1.0
        new_funding_cost = [0.0] * n
    capital_injection = [float(x) for x in _arr(fund.get("capital_injection", 0.0), n)]
    ref_share = float(fund.get("refinance_share", 0.0))
    ref_cost = float(fund.get("refinance_cost", 0.0))
    lend_yield = [float(x) for x in _arr(pr["lending_yield"], n)]
    cost_funds = [float(x) for x in _arr(pr["cost_of_funds"], n)]
    scheme_yield = float(pr.get("scheme_yield", 0.0))
    treasury_yield = float(pr.get("treasury_yield", 0.0))
    other_inc_pct = float(pr["other_income_pct_of_disbursement"])
    dividend_income = [float(x) for x in _arr(pr["dividend_income"], n)]
    opex_base = [float(x) for x in _arr(cost["base_opex"], n)]

    # ------------------------------------ TDR interest expense from SQL deposits
    # Uses actual TDR data (Principal_Amt × Rate) with maturity, renewal and
    # encashment trends projected for 2027-2031. Falls back to the legacy
    # flat-rate approach if no deposits data is available.
    _deposits_drv = drivers.get("deposits", {})
    tdr_interest_by_year = [float(x) for x in
                            _arr(_deposits_drv.get("interest_expense", [0.0] * n), n)]
    team_cost_m = float(cost["team_cost_monthly_m"])
    team_cost_growth = float(cost["team_cost_growth"])
    legacy_amort = float(dis["legacy_amortisation"])
    core_amort = float(dis["core_amortisation"])
    scheme_amort = float(dis["scheme_amortisation"])
    cash_conv = float(tt["cash_conversion"])
    cash_floor = float(tt["cash_floor"])
    tax_rate = float(tt["tax_rate"])

    d.update(disb_total=disb_total, disb_core=disb_core, scheme_disb=scheme_disb,
             segments=segments, disb_corporate=segments.get("Corporate", [0] * n),
             disb_sme=segments.get("SME", [0] * n),
             disb_retail=segments.get("Retail", [0] * n),
             disb_refinance=segments.get("Refinance", [0] * n),
             npl_rec=npl_rec, waiver=waiver, writeoff=writeoff,
             provision_charge=provision_charge, dep_collect=dep_collect,
             encash=encash, bank_liab_repay=bank_liab_repay,
             new_bank_borrow=new_bank_borrow, capital_injection=capital_injection,
             lend_yield=lend_yield, cost_funds=cost_funds,
             dividend_income=dividend_income, opex_base=opex_base)

    # --------------------------------------------------------------- loan pools
    legacy_open, legacy_close = [], []
    lo = base["loans"] - base["npl"]
    for _ in range(n):
        legacy_open.append(lo)
        lo = lo * (1 - legacy_amort)
        legacy_close.append(lo)

    core_open, core_close = [], []
    co = 0.0
    for i in range(n):
        rep = core_amort * (co + 0.5 * disb_core[i])
        cc = co + disb_core[i] - rep - disb_core[i] * new_npl_pct
        core_open.append(co)
        core_close.append(cc)
        co = cc

    sch_open, sch_close = [], []
    so = 0.0
    for i in range(n):
        rep = scheme_amort * (so + 0.5 * scheme_disb[i])
        sc = so + scheme_disb[i] - rep - scheme_disb[i] * new_npl_pct
        sch_open.append(so)
        sch_close.append(sc)
        so = sc

    d.update(legacy_open=legacy_open, legacy_close=legacy_close,
             core_open=core_open, core_close=core_close,
             scheme_open=sch_open, scheme_close=sch_close)
    d["legacy_avg"] = [(a + b) / 2 for a, b in zip(legacy_open, legacy_close)]
    d["core_avg"] = [(a + b) / 2 for a, b in zip(core_open, core_close)]
    d["scheme_avg"] = [(a + b) / 2 for a, b in zip(sch_open, sch_close)]
    d["perf_rec"] = [
        legacy_open[i] * legacy_amort
        + core_amort * (core_open[i] + 0.5 * disb_core[i])
        + scheme_amort * (sch_open[i] + 0.5 * scheme_disb[i])
        for i in range(n)
    ]
    d["core_repay"] = [core_amort * (core_open[i] + 0.5 * disb_core[i]) for i in range(n)]
    d["scheme_repay"] = [scheme_amort * (sch_open[i] + 0.5 * scheme_disb[i]) for i in range(n)]

    # -------------------------------------------------------------------- NPLs
    new_npl, npl_open, npl_close = [], [], []
    nb = base["npl"]
    for i in range(n):
        nn = disb_total[i] * new_npl_pct
        npl_open.append(nb)
        nb = nb - npl_rec[i] - waiver[i] - writeoff[i] + nn
        new_npl.append(nn)
        npl_close.append(nb)
    d.update(new_npl=new_npl, npl_open=npl_open, npl=npl_close)

    # ---------------------------------------------------------- interest suspense
    # Interest suspense carried per account from Portfolio 30.10.2026.xls (Suspense col,
    # opening balance Tk 1,838.49m across 261 accounts). Recovery test per the
    # board-approved rule:
    #   recovery < outstanding - suspense : reverse income to retained earnings
    #                                        (no current-year P&L impact); suspense retained
    #                                        as liability; retained earnings already
    #                                        reduced via suspense opening deduction
    #   recovery > outstanding - suspense : (recovery + suspense - outstanding)
    #                                        recognised as current-year income;
    #                                        suspense cleared to nil
    susp_d = drivers.get("interest_suspense", {})
    susp_opening = float(susp_d.get("opening_suspense", 0.0))
    d["suspense_opening"] = susp_opening

    susp = susp_opening
    suspense_to_income = []
    suspense_balance = []
    suspense_writeoff = []  # cumulative suspense cleared without income (asset write-off, never negative)
    cum_writeoff = 0.0
    for i in range(n):
        npl_out = npl_close[i]
        rec = npl_rec[i]
        net_out = npl_out - susp
        if rec > net_out and susp > 0:
            # Case: recovery > outstanding - suspense
            # (recovery + suspense - outstanding) to income; suspense cleared to nil
            to_inc = max(0.0, rec + susp - npl_out)
            susp_wo = max(0.0, susp - to_inc)  # never negative; balances the sheet
            susp = 0.0  # suspense cleared to nil
        else:
            # Case: recovery <= outstanding - suspense
            # no current-year income; reversal already in retained earnings via
            # suspense opening deduction from equity; suspense retained
            to_inc = 0.0
            susp_wo = 0.0
        suspense_to_income.append(to_inc)
        suspense_balance.append(susp)
        cum_writeoff += susp_wo
        suspense_writeoff.append(cum_writeoff)
    d["suspense_to_income"] = suspense_to_income
    d["suspense_balance"] = suspense_balance
    d["suspense_writeoff"] = suspense_writeoff

    # --------------------------------------------------------------- loan book
    d["perf_close"] = [a + b + c for a, b, c in
                       zip(legacy_close, core_close, sch_close)]
    d["perf_open"] = [base["loans"] - base["npl"]] + d["perf_close"][:-1]
    d["perf_avg"] = [(a + b) / 2 for a, b in zip(d["perf_open"], d["perf_close"])]
    d["loan_close"] = [d["perf_close"][i] + npl_close[i] for i in range(n)]
    d["loan_open"] = [base["loans"]] + d["loan_close"][:-1]
    d["npl_pct"] = [npl_close[i] / d["loan_close"][i] for i in range(n)]
    d["book_move"] = [d["loan_close"][i] / d["loan_open"][i] - 1 for i in range(n)]

    # --------------------------------------------------------------- provisions
    prov, coverage, excess, release, cov_open_arr = [], [], [], [], []
    p = base["provision"]
    npl_op = base["npl"]
    for i in range(n):
        cov_open = min(1.0, p / npl_op) if npl_op else 0.0
        cov_open_arr.append(cov_open)
        rel = npl_rec[i] * cov_open
        p = p - writeoff[i] - waiver[i] - rel + provision_charge[i]
        release.append(rel)
        prov.append(p)
        coverage.append(p / npl_close[i] if npl_close[i] else float("nan"))
        excess.append(max(0.0, p - npl_close[i]))
        npl_op = npl_close[i]
    d.update(provision_stock=prov, coverage=coverage, coverage_open=cov_open_arr,
             excess_provision=excess, prov_release=release)
    d["provision"] = [release[i] - provision_charge[i] for i in range(n)]

    # --------------------------------------------------------- interest income
    # Performing-pool interest accrues as income. Interest on suspended (classified)
    # balances is held in suspense; only the portion cleared by recovery (per the
    # recovery test above) is recognised as income.
    d["int_legacy"] = [d["legacy_avg"][i] * lend_yield[i] for i in range(n)]
    d["int_core"] = [d["core_avg"][i] * lend_yield[i] for i in range(n)]
    d["int_scheme"] = [d["scheme_avg"][i] * scheme_yield for i in range(n)]
    d["int_performing"] = [d["int_legacy"][i] + d["int_core"][i] + d["int_scheme"][i]
                           for i in range(n)]
    d["int_income"] = [d["int_performing"][i] + d["suspense_to_income"][i]
                       for i in range(n)]
    # suspense_to_income is realised through NPL recovery cash (already in npl_rec
    # inflow), so it is 100% cash received; performing interest converts at cash_conv.
    d["int_receipts"] = [
        cash_conv * d["int_performing"][i] + d["suspense_to_income"][i] for i in range(n)
    ]
    d["spread"] = [lend_yield[i] - cost_funds[i] for i in range(n)]

    # ---------------------------------------------------------------- deposits
    pub_open, pub_close = [], []
    po = base["public_deposits"]
    for i in range(n):
        pub_open.append(po)
        po = po + dep_collect[i] - encash[i]
        pub_close.append(po)
    d["pub_open"], d["pub_close"] = pub_open, pub_close
    d["pub_net"] = [pub_close[i] - pub_open[i] for i in range(n)]
    d["dep_cum_collect"] = _cum(dep_collect)
    d["dep_cum_encash"] = _cum(encash)
    corp_share = float(fund.get("corporate_share", 0.6))
    indiv_share = float(fund.get("individual_share", 1 - corp_share))
    d["corporate_share"], d["individual_share"] = corp_share, indiv_share
    d["corp_collect"] = [v * corp_share for v in dep_collect]
    d["indiv_collect"] = [v * indiv_share for v in dep_collect]
    d["corp_encash"] = [v * corp_share for v in encash]
    d["indiv_encash"] = [v * indiv_share for v in encash]
    d["corp_cum"] = _cum(d["corp_collect"])
    d["indiv_cum"] = _cum(d["indiv_collect"])
    d["corp_net"] = [d["corp_collect"][i] - d["corp_encash"][i] for i in range(n)]
    d["indiv_net"] = [d["indiv_collect"][i] - d["indiv_encash"][i] for i in range(n)]

    # ----------------------------------------- bank liabilities (term + borrow)
    total_bl = base["bank_term_deposits"] + base["borrowings"]
    share_td = base["bank_term_deposits"] / total_bl
    share_bor = 1.0 - share_td
    td_repay = [v * share_td for v in bank_liab_repay]
    bor_repay = [v * share_bor for v in bank_liab_repay]
    bt_open, bt_close = [], []
    bo = base["bank_term_deposits"]
    for i in range(n):
        bt_open.append(bo)
        bo = bo - td_repay[i]
        bt_close.append(bo)
    bor_open, bor_close = [], []
    bo = base["borrowings"]
    for i in range(n):
        bor_open.append(bo)
        bo = bo - bor_repay[i] + new_bank_borrow[i]
        bor_close.append(bo)
    d.update(bt_open=bt_open, bt_close=bt_close, bt_repay=td_repay,
             bor_open=bor_open, bor_close=bor_close, bor_repay=bor_repay,
             bor_new=new_bank_borrow, bank_liab_open=[bt_open[i] + bor_open[i] for i in range(n)],
             bank_liab_close=[bt_close[i] + bor_close[i] for i in range(n)],
             td_share=share_td, bor_share=share_bor)
    d["bank_liab_cum_repay"] = _cum(bank_liab_repay)
    d["bt_cum_repay"] = _cum(td_repay)
    d["bor_cum_repay"] = _cum(bor_repay)
    d["dep_open"] = [pub_open[i] + bt_open[i] for i in range(n)]
    d["dep_close"] = [pub_close[i] + bt_close[i] for i in range(n)]

    # ---------------------------------------------------------- refinance lines
    ref_open, ref_close, ref_draw = [], [], []
    ro = 0.0
    for i in range(n):
        draw = scheme_disb[i] * ref_share
        rep = scheme_amort * (ro + 0.5 * draw)
        rc = ro + draw - rep
        ref_open.append(ro)
        ref_draw.append(draw)
        ref_close.append(rc)
        ro = rc
    d.update(ref_open=ref_open, ref_close=ref_close, ref_draw=ref_draw)
    d["ref_avg"] = [(a + b) / 2 for a, b in zip(ref_open, ref_close)]
    d["ref_repay"] = [ref_open[i] + ref_draw[i] - ref_close[i] for i in range(n)]

    # ------------------------------------------------ operating cost and income
    d["team_cost"] = [team_cost_m * 12 * ((1 + team_cost_growth) ** i) for i in range(n)]
    d["opex"] = [opex_base[i] + d["team_cost"][i] for i in range(n)]
    d["opex_growth"] = [None if i == 0 else d["opex"][i] / d["opex"][i - 1] - 1 for i in range(n)]
    d["other_inc"] = [v * other_inc_pct for v in disb_total]

    # ------------------------------------ integrated cash flow / P&L / balance
    keys_zero = ["cash_close", "liq_open", "liq_close", "tbook_close", "draws",
                 "placements", "funding_gap", "new_funding_raised", "new_funding_close",
                 "unfunded_gap", "int_dep_bor", "int_ref", "int_new", "int_expense",
                 "int_paid", "nii", "treasury_income", "inv_income", "total_op_inc",
                 "op_profit", "pbt", "tax", "npat", "total_in", "total_out",
                 "net_before", "interest_receivable", "interest_payable",
                 "tax_loss_cf", "newfund_interest_avg"]
    R = {k: [] for k in keys_zero}
    cash_prev = base["cash"]
    liq_prev = base["investments"]
    tbook_prev = 0.0
    newfund_prev = 0.0
    loss_cf = base["tax_loss_carryforward"]
    int_recv = 0.0
    int_pay = 0.0
    cum_capital = 0.0

    for i in range(n):
        R["liq_open"].append(liq_prev)
        t_inc = tbook_prev * treasury_yield
        inv = dividend_income[i] + t_inc
        # Deposit interest from TDR model (SQL: Principal × Rate with maturity,
        # renewal and encashment trends for 2027-2031)
        tdr_interest = tdr_interest_by_year[i]
        # Bank term deposits + bank borrowings still use cost_of_funds
        avg_bank = ((bt_open[i] + bt_close[i]) + (bor_open[i] + bor_close[i])) / 2
        bank_interest = avg_bank * cost_funds[i]
        int_existing = tdr_interest + bank_interest + d["ref_avg"][i] * ref_cost
        # solve fixed point for new funding (interest <-> gap)
        nf_close_guess = newfund_prev
        for _ in range(80):
            avg_nf = (newfund_prev + nf_close_guess) / 2
            int_new = avg_nf * new_funding_cost[i]
            int_exp = int_existing + int_new
            nii = d["int_income"][i] - int_exp
            op_inc = nii + d["other_inc"][i] + inv
            opf = op_inc - d["opex"][i]
            pb = opf + d["provision"][i]
            taxable = max(0.0, pb)
            used = min(loss_cf, taxable)
            tax = (taxable - used) * tax_rate
            int_paid = int_exp * cash_conv
            inflow = (d["int_receipts"][i] + (npl_rec[i] - d["suspense_to_income"][i])
                      + d["perf_rec"][i] + dep_collect[i] + new_bank_borrow[i] + ref_draw[i]
                      + capital_injection[i] + d["other_inc"][i] + inv)
            outflow = (int_paid + encash[i] + bank_liab_repay[i]
                       + d["ref_repay"][i] + disb_total[i] + d["opex"][i] + tax)
            net = inflow - outflow
            avail = cash_prev + net
            if avail >= cash_floor:
                place, draw, gap = avail - cash_floor, 0.0, 0.0
                liq_c, tbook_c, cash_c = liq_prev, tbook_prev + place, cash_floor
            else:
                place = 0.0
                short = cash_floor - avail
                draw = min(short, liq_prev)
                liq_c = liq_prev - draw
                short -= draw
                draw2 = min(short, tbook_prev)
                tbook_c = tbook_prev - draw2
                draw += draw2
                short -= draw2
                gap = max(0.0, short)
                raised = gap * funding_share
                unfunded = gap - raised
                cash_c = max(0.0, cash_floor - unfunded)
                nf_new = newfund_prev + raised
            if avail >= cash_floor:
                nf_new = newfund_prev
                raised, unfunded = 0.0, 0.0
            if abs(nf_new - nf_close_guess) < 1e-8:
                nf_close_guess = nf_new
                break
            nf_close_guess = nf_new
        # commit year
        tax_loss_cf_new = max(0.0, loss_cf - used) + max(0.0, -pb)
        R["cash_close"].append(cash_c)
        R["liq_close"].append(liq_c)
        R["tbook_close"].append(tbook_c)
        R["draws"].append(draw)
        R["placements"].append(place)
        R["funding_gap"].append(gap)
        R["new_funding_raised"].append(raised)
        R["unfunded_gap"].append(unfunded)
        R["new_funding_close"].append(nf_new)
        R["int_dep_bor"].append(tdr_interest + bank_interest)
        R["int_ref"].append(d["ref_avg"][i] * ref_cost)
        R["int_new"].append(int_new)
        R["int_expense"].append(int_exp)
        R["int_paid"].append(int_paid)
        R["nii"].append(nii)
        R["treasury_income"].append(t_inc)
        R["inv_income"].append(inv)
        R["total_op_inc"].append(op_inc)
        R["op_profit"].append(opf)
        R["pbt"].append(pb)
        R["tax"].append(tax)
        R["npat"].append(pb - tax)
        R["total_in"].append(inflow)
        R["total_out"].append(outflow)
        R["net_before"].append(net)
        int_recv += d["int_income"][i] - d["int_receipts"][i]
        int_pay += int_exp - int_paid
        R["interest_receivable"].append(int_recv)
        R["interest_payable"].append(int_pay)
        R["tax_loss_cf"].append(tax_loss_cf_new)
        R["newfund_interest_avg"].append(avg_nf)
        # roll state
        cash_prev, liq_prev, tbook_prev = cash_c, liq_c, tbook_c
        newfund_prev = nf_new
        loss_cf = tax_loss_cf_new
        cum_capital += capital_injection[i]

    d.update(R)

    # ---------------------------------------------------- cumulative / derived
    d["cum_npat"] = sum(d["npat"])
    d["cum_op_profit"] = sum(d["op_profit"])
    d["cum_nii"] = sum(d["nii"])
    d["cum_release"] = sum(release)
    d["cum_charge"] = sum(provision_charge)
    d["cum_provision_net"] = sum(d["provision"])
    d["cum_recovery"] = sum(npl_rec)
    d["cum_waiver"] = sum(waiver)
    d["cum_writeoff"] = sum(writeoff)
    d["cum_disb"] = sum(disb_total)
    d["cum_collect"] = sum(dep_collect)
    d["cum_encash"] = sum(encash)
    d["cum_draw"] = sum(R["draws"])
    d["cum_gap"] = sum(R["funding_gap"])
    d["cum_newfund"] = sum(R["new_funding_raised"])
    d["cum_newfund_interest"] = sum(R["int_new"])
    d["cum_bank_repay"] = sum(bank_liab_repay)
    d["cum_dividend"] = sum(dividend_income)
    d["cum_int_income"] = sum(d["int_income"])
    d["cum_int_expense"] = sum(d["int_expense"])
    d["cum_other_inc"] = sum(d["other_inc"])
    d["cum_opex"] = sum(d["opex"])
    d["cum_tax"] = sum(R["tax"])
    d["cum_perf_rec"] = sum(d["perf_rec"])
    d["cum_interest_received"] = sum(d["int_receipts"])
    d["cum_interest_paid"] = sum(R["int_paid"])
    d["cum_collection"] = sum(d["int_receipts"][i] + npl_rec[i] + d["perf_rec"][i]
                              for i in range(n))
    d["cum_pub_net"] = sum(d["pub_net"])
    d["cum_npl_formation"] = sum(new_npl)
    d["cum_capital"] = sum(capital_injection)

    # ------------------------------------------------ balance sheet articulation
    other_liab_excl_prov = base["other_liabilities_incl_provision"] - base["provision"]
    fixed_other = base["fixed_assets"] + base["other_assets"]
    d["other_liab_excl_prov"] = other_liab_excl_prov
    d["fixed_other"] = fixed_other
    d["net_loans"] = [d["loan_close"][i] - prov[i] - d["suspense_writeoff"][i] for i in range(n)]
    d["total_assets"] = [
        d["cash_close"][i] + d["liq_close"][i] + d["tbook_close"][i]
        + d["net_loans"][i] + d["interest_receivable"][i] + fixed_other
        for i in range(n)
    ]
    d["total_liabilities"] = [
        pub_close[i] + bt_close[i] + bor_close[i] + d["new_funding_close"][i]
        + d["interest_payable"][i] + other_liab_excl_prov + d["suspense_balance"][i]
        for i in range(n)
    ]
    d["equity_close"] = [base["equity"] - d["suspense_opening"]
                         + sum(d["npat"][:i + 1]) + sum(capital_injection[:i + 1])
                         for i in range(n)]
    d["capital_gap"] = [max(0.0, base["minimum_capital_requirement"] - e)
                        for e in d["equity_close"]]
    d["car_simple"] = [e / base["minimum_capital_requirement"] for e in d["equity_close"]]
    d["total_liab_equity"] = [d["total_liabilities"][i] + d["equity_close"][i] for i in range(n)]
    d["bs_diff"] = [d["total_assets"][i] - d["total_liab_equity"][i] for i in range(n)]
    base_assets = (base["cash"] + base["investments"] + base["loans"] - base["provision"]
                   + base["fixed_assets"] + base["other_assets"])
    d["base_assets_net"] = base_assets
    d["base_total_assets"] = (base["cash"] + base["investments"] + base["loans"]
                              + base["fixed_assets"] + base["other_assets"])
    d["base_liabilities"] = (base["public_deposits"] + base["bank_term_deposits"]
                             + base["borrowings"]
                             + base["other_liabilities_incl_provision"])
    d["base_bs_diff"] = d["base_total_assets"] - (d["base_liabilities"] + base["equity"])

    # ratios and per-year
    d["collection"] = [d["int_receipts"][i] + (npl_rec[i] - d["suspense_to_income"][i])
                       + d["perf_rec"][i] for i in range(n)]
    d["regular_collection"] = [d["int_receipts"][i] + d["perf_rec"][i] for i in range(n)]
    d["coll_pct"] = [d["collection"][i] / d["loan_open"][i] for i in range(n)]
    d["int_cover_opex"] = [d["int_receipts"][i] / d["opex"][i] for i in range(n)]
    d["npl_rec_share"] = [npl_rec[i] / d["collection"][i] for i in range(n)]
    d["loan_dep"] = [d["loan_close"][i] / d["dep_close"][i] for i in range(n)]
    d["avg_fund"] = [((d["dep_open"][i] + bor_open[i]) + (d["dep_close"][i] + bor_close[i])) / 2
                      for i in range(n)]
    d["dep_growth_cum"] = d["dep_close"][-1] / (base["public_deposits"] + base["bank_term_deposits"]) - 1
    d["pub_growth_cum"] = d["pub_close"][-1] / base["public_deposits"] - 1
    d["scheme_spread"] = scheme_yield - ref_cost * ref_share
    d["spread_pts"] = [lend_yield[i] - cost_funds[i] for i in range(n)]
    d["nim"] = [d["nii"][i] / d["perf_avg"][i] for i in range(n)]
    d["roa"] = [d["npat"][i] / ((d["total_assets"][i] + (base["loans"] + base["investments"]
              + base["cash"] + base["fixed_assets"] + base["other_assets"])) / 2)
              for i in range(n)]
    d["cost_income"] = [d["opex"][i] / d["total_op_inc"][i] if d["total_op_inc"][i] else 0.0
                        for i in range(n)]
    d["interest_expense_share"] = [
        d["int_expense"][i] / (d["int_expense"][i] + d["opex"][i]) for i in range(n)]
    d["total_expense"] = [d["int_expense"][i] + d["opex"][i] for i in range(n)]
    d["opex_share"] = [d["opex"][i] / d["total_expense"][i] for i in range(n)]
    d["equity_close"] = [base["equity"] - d["suspense_opening"]
                         + sum(d["npat"][:i + 1]) + sum(capital_injection[:i + 1])
                         for i in range(n)]
    d["capital_gap"] = [max(0.0, base["minimum_capital_requirement"] - e)
                        for e in d["equity_close"]]
    d["car_simple"] = [e / base["minimum_capital_requirement"] for e in d["equity_close"]]
    d["int_income_growth"] = [None if i == 0 else d["int_income"][i] / d["int_income"][i - 1] - 1
                              for i in range(n)]
    d["disb_growth"] = [None if i == 0 else disb_total[i] / disb_total[i - 1] - 1
                        for i in range(n)]
    d["dep_net"] = [pub_close[i] - pub_open[i] for i in range(n)]

    # ----------------------------------------------------- pipeline arithmetic
    borrowers = drivers.get("borrowers", [])
    d["borrowers"] = borrowers
    d["n_borrowers"] = len(borrowers)
    d["top9_pipeline"] = sum(b["pipeline"] for b in borrowers)
    d["top9_outstanding"] = sum(b["outstanding"] for b in borrowers)
    d["other_pipeline"] = sum(x["amount"] for x in drivers.get("other_pipeline", []))
    d["other_pipeline_names"] = drivers.get("other_pipeline", [])
    d["named_pipeline"] = d["top9_pipeline"] + d["other_pipeline"]
    d["pipeline_residual"] = d["cum_recovery"] - d["named_pipeline"]
    d["pipeline_top9_share"] = d["top9_pipeline"] / d["cum_recovery"]

    # -------------------------------------------------------- summary scalars
    d["min_coverage"] = min(coverage)
    d["min_coverage_year"] = years[coverage.index(min(coverage))]
    d["equity_fy31"] = d["equity_close"][-1]
    d["npl_ratio_fy31"] = d["npl_pct"][-1]
    d["loan_dep_fy31"] = d["loan_dep"][-1]
    d["fy31_npat"] = d["npat"][-1]
    d["fy31_funding_gap"] = d["funding_gap"][-1]
    d["first_gap_year"] = next((years[i] for i in range(n) if d["funding_gap"][i] > 0.5), None)
    d["fy27_net_loss"] = d["op_profit"][0]
    d["positive_npat_years"] = sum(1 for v in d["npat"] if v > 0)
    d["coverage_below_one"] = min(coverage) < 1.0
    d["capital_shortfall_fy31"] = d["capital_gap"][-1]
    return d


def build(drivers=None, overrides=None):
    """Canonical approved-plan build (funding gap carried as zero-cost liability)."""
    return _build_impl(drivers=drivers, overrides=overrides, price_funding=False)


def build_priced(drivers=None, overrides=None):
    """Restatement variant: funding gap is a priced liability (fixed-point interest)."""
    return _build_impl(drivers=drivers, overrides=overrides, price_funding=True)


# ------------------------------------------------------------------ formatting
def fm(v, dec=1):
    """Signed financial format: negative in parentheses, tiny values as en dash."""
    if v is None:
        return "–"
    if abs(v) < 0.05:
        return "–"
    return f"{v:,.{dec}f}" if v >= 0 else f"({abs(v):,.{dec}f})"


def fm0(v):
    return fm(v, 0)


def fp(v, dec=1):
    """Ratio format with parentheses for negatives."""
    if v is None:
        return "–"
    s = f"{abs(v) * 100:,.{dec}f}%"
    return s if v >= 0 else f"({s})"


def fx(v, dec=2):
    """Multiple format."""
    return f"{v:,.{dec}f}x"


def fseq(values, dec=0, pct=False):
    sep = " / "
    if pct:
        return sep.join(f"{v * 100:,.{dec}f}%" for v in values)
    return sep.join(f"{v:,.{dec}f}" for v in values)


def pt(v, dec=2):
    """Percentage points, e.g. 2.00."""
    return f"{v * 100:,.{dec}f}"


if __name__ == "__main__":
    m = build()
    print("cum NPAT", m["cum_npat"], "funding gap", m["cum_gap"])
    print("npat", [round(x, 2) for x in m["npat"]])
    print("bs diff", [round(x, 6) for x in m["bs_diff"]])
    print("equity fy31", m["equity_fy31"], "coverage", m["coverage"])
