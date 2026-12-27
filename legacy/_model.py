"""BLIL standalone 5-year budget model (single source of truth for Excel + deck).

DRIVERS
-------
Deposits : fresh collection 500 / 750 / 1,000 / 1,250 / 1,450; encashments
           367 / 450 / 520 / 575 / 600, delivered by a 50-member team (41 new
           on top of 9) costing an extra Tk 1.0m/month, salary +12% p.a.
Bank liab: repayments 400 / 250 / 250 / 175 / 125 across term deposits and
           borrowings together; no new drawings.
Lending  : fresh disbursement 750 / 1,500 / 1,700 / 2,000 / 2,300 (cum 8,250),
           split by target  Corporate 15% / SME 25% / Retail 30% / Refinance 30%,
           earning a constant 2.00-point spread over the cost of funds
           (14.50% / 14.00% / 13.50% / 13.50% / 13.50% on the whole performing
           book; one blended yield, no pool split).
Fee      : collection 1.50% of fresh disbursement, taken one-time at disbursement
           (recognised as other income when the loan is disbursed).
NPL      : cash recovery 600 / 500 / 400 / 400 / 150 (2027-31).
           Waiver on NPL accounts 250 / 250 / 200 / 200 / 100 (forgiven on
           settlement, charged to the provision stock, no P&L).
Write-off: Tk 300m per year from 2027 (Mahabub Spinning; BLI Capital noted
           separately as a subsidiary item).
Funding  : no IDCOL / Bangladesh Bank refinance lines - all new lending is
           balance-sheet funded. Growth beyond deposits draws the securities
           portfolio, then reports a funding gap.

CONVENTIONS (disclosed on the assumptions slide)
------------------------------------------------
* Two loan pools by vintage: legacy performing (amortises 12% a year) and
  core new lending (amortises 25%); both carry the single budgeted lending
  yield. Gross book = performing pools + NPLs.
* NPLs: open - cash recovery - waiver - write-off + new formation (2% of
  disbursement).
* Provisions: an NPL cash recovery releases the matching provision to
  income (recovery x opening coverage). Stock also falls on waiver and
  write-off, net of any top-up charge. Coverage disclosed each year.
* Deposits: public deposits move by collection less encashment. Term
  deposits and borrowings are repaid on one combined schedule.
* Interest: lending yield 14.50% -> 13.50% (a constant 2.00-point spread over the
  effective cost of funds 12.50% -> 11.50% on total deposits plus borrowings).
* Fee: 1.50% of fresh disbursement collected one-time at disbursement and recognised
  as other income in the year of disbursement.
* Cash: Tk 300m operating floor (up from Tk 146m). Deficits draw down the
  Tk 678m securities portfolio first, then treasury placements, then are
  reported as a funding gap.
* Tax: nil - accumulated losses of over Tk 3.2bn absorb all budgeted profits.
"""

YEARS = [2027, 2028, 2029, 2030, 2031]
BASE = 2026
N = len(YEARS)
UNIT = "BDT million"

# ---------------- base position (30-Sep-2026 / Oct-26 dashboards) ----------------
base_loans = 8570.0
base_npl = 5248.0
base_provision = 5222.8
base_public = 2649.2
base_bank_td = 2256.5
base_borrow = 3328.7
base_cash = 145.8
base_invest = 677.6
base_equity = -3292.7
base_eq_loss = 3200.0  # opening accumulated losses carried forward
base_bank_bal = 108.4
base_fixed = 748.0
base_other_assets = 1949.7
base_other_liab = 7108.8

# ---------------- user drivers ----------------
disb_core = [750.0, 1500.0, 1700.0, 2000.0, 2300.0]
# Target segment mix of fresh disbursement (Corporate 15% / SME 25% / Retail 30% / Refinance 30%)
disb_corporate = [0.15 * v for v in disb_core]
disb_sme = [0.25 * v for v in disb_core]
disb_retail = [0.30 * v for v in disb_core]
disb_refinance = [0.30 * v for v in disb_core]
scheme_disb = [0.0] * N  # no separate refinance scheme; refinance sits in core lending
npl_rec = [600.0, 500.0, 400.0, 400.0, 150.0]
waiver = [250.0, 250.0, 200.0, 200.0, 100.0]
writeoff = [300.0] * N
new_npl_pct = 0.02

dep_collect = [500.0, 750.0, 1000.0, 1250.0, 1450.0]
encash = [367.0, 450.0, 520.0, 575.0, 600.0]
bank_liab_repay = [400.0, 250.0, 250.0, 175.0, 125.0]
team_size, team_existing = 50, 9
team_cost_m = 1.0
team_cost_growth = 0.12

legacy_amort = 0.12
core_amort = 0.25
scheme_amort = 0.15
lend_yield = [0.145, 0.140, 0.135, 0.135, 0.135]  # constant 2.00-pt spread over cost of funds
scheme_yield = 0.0

refinance_share = 0.80
refinance_cost = 0.050

cost_funds = [0.125, 0.120, 0.115, 0.115, 0.115]
other_inc_pct = 0.015
dividend_income = [50.0, 55.0, 60.0, 65.0, 70.0]
treasury_yield = 0.07
opex_base = [94.5, 99.2, 104.2, 109.4, 114.9]
provision_charge = [10.0, 5.0, 0.0, 20.0, 40.0]  # top-up charge for new NPL formation
cash_conv = 0.95
cash_floor = 300.0
tax_rate = 0.30


def _run(name, o, dec, add, amort_frac=0.5):
    """Declining-balance pool: opening, close, average."""
    return o * (1 - dec)


def build():
    d = {"years": YEARS}

    # ---------------- loan pools ----------------
    legacy_open, legacy_close = [], []
    lo = base_loans - base_npl
    for i in range(N):
        lc = lo * (1 - legacy_amort)
        legacy_open.append(lo)
        legacy_close.append(lc)
        lo = lc

    core_open, core_close = [], []
    co = 0.0
    for i in range(N):
        rep = core_amort * (co + 0.5 * disb_core[i])
        cc = co + disb_core[i] - rep - disb_core[i] * new_npl_pct
        core_open.append(co)
        core_close.append(cc)
        co = cc

    sch_open, sch_close = [], []
    so = 0.0
    for i in range(N):
        rep = scheme_amort * (so + 0.5 * scheme_disb[i])
        sc = so + scheme_disb[i] - rep - scheme_disb[i] * new_npl_pct
        sch_open.append(so)
        sch_close.append(sc)
        so = sc

    d.update(legacy_open=legacy_open, legacy_close=legacy_close,
             core_open=core_open, core_close=core_close,
             scheme_open=sch_open, scheme_close=sch_close,
             disb_core=disb_core, scheme_disb=scheme_disb)
    d["disb_total"] = [disb_core[i] + scheme_disb[i] for i in range(N)]
    d["disb_corporate"] = disb_corporate
    d["disb_sme"] = disb_sme
    d["disb_retail"] = disb_retail
    d["disb_refinance"] = disb_refinance
    d["legacy_avg"] = [(legacy_open[i] + legacy_close[i]) / 2 for i in range(N)]
    d["core_avg"] = [(core_open[i] + core_close[i]) / 2 for i in range(N)]
    d["scheme_avg"] = [(sch_open[i] + sch_close[i]) / 2 for i in range(N)]

    # principal cash recovery = amortisation of the three performing pools
    d["perf_rec"] = [
        legacy_open[i] * legacy_amort
        + core_amort * (core_open[i] + 0.5 * disb_core[i])
        + scheme_amort * (sch_open[i] + 0.5 * scheme_disb[i])
        for i in range(N)
    ]
    d["npl_rec"] = npl_rec
    d["waiver"] = waiver
    d["writeoff"] = writeoff

    # ---------------- NPLs ----------------
    new_npl, npl = [], []
    nb = base_npl
    for i in range(N):
        nn = d["disb_total"][i] * new_npl_pct
        nb = nb - npl_rec[i] - waiver[i] - writeoff[i] + nn
        new_npl.append(nn)
        npl.append(nb)
    d.update(new_npl=new_npl, npl=npl)

    # ---------------- book ----------------
    d["perf_close"] = [legacy_close[i] + core_close[i] + sch_close[i] for i in range(N)]
    d["perf_open"] = ([base_loans - base_npl]
                      + [d["perf_close"][i] for i in range(N - 1)])
    d["perf_avg"] = [(d["perf_open"][i] + d["perf_close"][i]) / 2 for i in range(N)]
    d["loan_close"] = [d["perf_close"][i] + npl[i] for i in range(N)]
    d["loan_open"] = [base_loans] + d["loan_close"][:-1]
    d["npl_pct"] = [npl[i] / d["loan_close"][i] for i in range(N)]
    d["recovery_ratio"] = [npl_rec[i] / o for i, o in
                           enumerate([base_npl] + npl[:-1])]
    d["book_move"] = [d["loan_close"][i] / d["loan_open"][i] - 1 for i in range(N)]

    # ---------------- provisions ----------------
    # cash recovery of an NPL releases the matching provision to income
    prov, coverage, excess, rel = [], [], [], []
    p = base_provision
    npl_open = base_npl
    for i in range(N):
        cov_open = min(1.0, p / npl_open) if npl_open else 0.0
        release = npl_rec[i] * cov_open
        p = p - writeoff[i] - waiver[i] - release + provision_charge[i]
        prov.append(p)
        coverage.append(p / npl[i])
        excess.append(max(0.0, p - npl[i]))
        rel.append(release)
        npl_open = npl[i]
    d.update(provision_stock=prov, coverage=coverage, excess_provision=excess,
             prov_release=rel, provision_charge=provision_charge)
    d["provision"] = [rel[i] - provision_charge[i] for i in range(N)]  # net P&L credit

    # ---------------- interest income ----------------
    d["int_legacy"] = [d["legacy_avg"][i] * lend_yield[i] for i in range(N)]
    d["int_core"] = [d["core_avg"][i] * lend_yield[i] for i in range(N)]
    d["int_scheme"] = [0.0] * N
    d["int_income"] = [d["int_legacy"][i] + d["int_core"][i] + d["int_scheme"][i]
                       for i in range(N)]
    d["int_receipts"] = [v * cash_conv for v in d["int_income"]]
    d["yields"] = lend_yield
    d["lend_yield"] = lend_yield

    # ---------------- deposits ----------------
    pub_open, pub_close = [], []
    po = base_public
    for i in range(N):
        pub_open.append(po)
        pc = po + dep_collect[i] - encash[i]
        pub_close.append(pc)
        po = pc
    d["pub_open"], d["pub_close"] = pub_open, pub_close
    d["dep_collect"] = dep_collect
    d["pub_net"] = [pub_close[i] - pub_open[i] for i in range(N)]
    d["encash"] = encash
    d["renewal"] = [1 - encash[i] / (pub_open[i] + dep_collect[i])
                    for i in range(N)]

    # ---------------- bank liabilities (term deposits + borrowings) ----------------
    share_td = base_bank_td / (base_bank_td + base_borrow)
    share_bor = 1.0 - share_td
    td_repay = [v * share_td for v in bank_liab_repay]
    bor_repay = [v * share_bor for v in bank_liab_repay]

    bt_open, bt_close = [], []
    bo = base_bank_td
    for i in range(N):
        bt_open.append(bo)
        bo = bo - td_repay[i]
        bt_close.append(bo)
    d["bt_open"], d["bt_close"] = bt_open, bt_close
    d["bt_repay"] = td_repay

    bor_open, bor_close = [], []
    bo = base_borrow
    for i in range(N):
        bor_open.append(bo)
        bo = bo - bor_repay[i]
        bor_close.append(bo)
    d["bor_open"], d["bor_close"] = bor_open, bor_close
    d["bor_new"] = [0.0] * N
    d["bor_repay"] = bor_repay
    d["bank_liab_repay"] = bank_liab_repay
    d["bank_liab_open"] = [bt_open[i] + bor_open[i] for i in range(N)]
    d["bank_liab_close"] = [bt_close[i] + bor_close[i] for i in range(N)]
    d["td_share"], d["bor_share"] = share_td, share_bor

    d["dep_open"] = [pub_open[i] + bt_open[i] for i in range(N)]
    d["dep_close"] = [pub_close[i] + bt_close[i] for i in range(N)]

    # ---------------- refinance lines ----------------
    ref_open, ref_close, ref_draw = [], [], []
    ro = 0.0
    for i in range(N):
        draw = scheme_disb[i] * refinance_share
        rep = scheme_amort * (ro + 0.5 * draw)
        rc = ro + draw - rep
        ref_open.append(ro)
        ref_draw.append(draw)
        ref_close.append(rc)
        ro = rc
    d.update(ref_open=ref_open, ref_close=ref_close, ref_draw=ref_draw)
    d["ref_avg"] = [(ref_open[i] + ref_close[i]) / 2 for i in range(N)]
    d["ref_repay"] = [ref_open[i] + ref_draw[i] - ref_close[i] for i in range(N)]

    # ---------------- interest expense ----------------
    dep_bor_open = [d["dep_open"][i] + bor_open[i] for i in range(N)]
    dep_bor_close = [d["dep_close"][i] + bor_close[i] for i in range(N)]
    d["avg_fund"] = [(dep_bor_open[i] + dep_bor_close[i]) / 2 for i in range(N)]
    d["int_dep_bor"] = [d["avg_fund"][i] * cost_funds[i] for i in range(N)]
    d["int_ref"] = [d["ref_avg"][i] * refinance_cost for i in range(N)]
    d["int_expense"] = [d["int_dep_bor"][i] + d["int_ref"][i] for i in range(N)]
    d["int_paid"] = [v * cash_conv for v in d["int_expense"]]
    d["cost_funds"] = cost_funds

    # ---------------- operating cost ----------------
    d["team_cost"] = [team_cost_m * 12 * ((1 + team_cost_growth) ** i) for i in range(N)]
    d["opex_base"] = opex_base
    d["opex"] = [opex_base[i] + d["team_cost"][i] for i in range(N)]
    d["nii"] = [d["int_income"][i] - d["int_expense"][i] for i in range(N)]
    d["other_inc"] = [d["disb_total"][i] * other_inc_pct for i in range(N)]

    # ---------------- cash budget ----------------
    (cash_close, tbook_close, liq_close, draws, places,
     in_all, out_all, net_all) = ([] for _ in range(8))
    (pbt, tax, npat, op_profit, inv_inc, tot_op_inc, treasury_inc,
     gaps) = ([] for _ in range(8))

    cash_prev = base_cash
    liq = base_invest
    tbook = 0.0
    liq_open_yr = []

    for i in range(N):
        liq_open_yr.append(liq)
        t_inc = tbook * treasury_yield
        inv = dividend_income[i] + t_inc
        treasury_inc.append(t_inc)

        op_inc = d["nii"][i] + d["other_inc"][i] + inv
        opf = op_inc - d["opex"][i]
        pb = opf + d["provision"][i]
        cum = sum(pbt) + pb
        tx = max(0.0, min(pb, cum - base_eq_loss)) * tax_rate if pb > 0 else 0.0

        op_profit.append(opf)
        inv_inc.append(inv)
        tot_op_inc.append(op_inc)
        pbt.append(pb)
        tax.append(tx)
        npat.append(pb - tx)

        inflow = (d["int_receipts"][i] + npl_rec[i] + d["perf_rec"][i]
                  + dep_collect[i] + d["bor_new"][i] + ref_draw[i]
                  + d["other_inc"][i] + inv)
        outflow = (d["int_paid"][i] + encash[i] + bank_liab_repay[i]
                   + d["ref_repay"][i] + d["opex"][i]
                   + d["disb_total"][i] + tx)
        nb = inflow - outflow
        in_all.append(inflow)
        out_all.append(outflow)
        net_all.append(nb)

        avail = cash_prev + nb
        draw = place = gap = 0.0
        if avail >= cash_floor:
            place = avail - cash_floor
            tbook += place
            cash_c = cash_floor
        else:
            short = cash_floor - avail
            draw = min(short, liq)
            liq -= draw
            short -= draw
            draw2 = min(short, tbook)
            tbook -= draw2
            short -= draw2
            draw += draw2
            gap = max(0.0, short)
            # unfunded requirement is shown as a funding-gap line, not negative cash
            cash_c = cash_floor if gap > 0 else avail + draw
        draws.append(draw)
        places.append(place)
        gaps.append(gap)
        cash_close.append(cash_c)
        tbook_close.append(tbook)
        liq_close.append(liq)
        cash_prev = cash_c

    d.update(op_profit=op_profit, inv_income=inv_inc, total_op_inc=tot_op_inc,
             treasury_income=treasury_inc, pbt=pbt, tax=tax, npat=npat)
    d.update(total_in=in_all, total_out=out_all, net_before=net_all)
    d.update(cash_close=cash_close, treasury_close=tbook_close,
             liq_open=liq_open_yr, liq_close=liq_close,
             draws=draws, placements=places, funding_gap=gaps)
    d["net_cash"] = net_all

    # ---------------- collections ----------------
    d["collection"] = [d["int_receipts"][i] + npl_rec[i] + d["perf_rec"][i]
                       for i in range(N)]
    d["coll_pct"] = [d["collection"][i] / d["loan_open"][i] for i in range(N)]
    d["int_cover_opex"] = [d["int_receipts"][i] / d["opex"][i] for i in range(N)]
    d["npl_rec_share"] = [npl_rec[i] / d["collection"][i] for i in range(N)]

    # ---------------- ratios ----------------
    d["loan_dep"] = [d["loan_close"][i] / d["dep_close"][i] for i in range(N)]
    d["nim"] = [d["nii"][i] / d["perf_avg"][i] for i in range(N)]
    d["roa"] = [npat[i] / ((d["dep_close"][i] + d["loan_close"][i]) / 2)
                for i in range(N)]
    d["cost_income"] = [d["opex"][i] / d["total_op_inc"][i] for i in range(N)]
    d["scheme_spread"] = scheme_yield - refinance_cost * refinance_share

    # ---------------- scheme economics ----------------
    d["scheme_income"] = d["int_scheme"]
    d["scheme_cost"] = d["int_ref"]
    d["scheme_nii"] = [d["int_scheme"][i] - d["int_ref"][i] for i in range(N)]
    d["scheme_own_fund"] = [d["scheme_close"][i] * (1 - refinance_share)
                            for i in range(N)]
    d["scheme_roe"] = [
        d["scheme_nii"][i] / d["scheme_own_fund"][i] if d["scheme_own_fund"][i] else 0.0
        for i in range(N)
    ]

    # ---------------- derived ----------------
    d.update(base_loans=base_loans, base_npl=base_npl, base_provision=base_provision,
             base_public=base_public, base_bank_td=base_bank_td,
             base_borrow=base_borrow, base_cash=base_cash, base_invest=base_invest,
             base_equity=base_equity, base_dep=base_public + base_bank_td,
             base_perf=base_loans - base_npl,
             base_bank_bal=base_bank_bal, base_fixed=base_fixed,
             base_other_assets=base_other_assets,
             base_other_liab=base_other_liab)
    d["cum_release"] = sum(rel)
    d["cum_charge"] = sum(provision_charge)
    d["cum_npat"] = sum(npat)
    d["cum_recovery"] = sum(npl_rec)
    d["cum_writeoff"] = sum(writeoff)
    d["cum_draw"] = sum(draws)
    d["cum_place"] = sum(places)
    d["cum_gap"] = sum(gaps)
    d["funding_req"] = gaps
    d["team_size"] = team_size
    d["team_new"] = team_size - team_existing
    d["dep_per_head"] = dep_collect[0] / team_size
    d["dividend_income"] = dividend_income
    d["cum_bank_repay"] = sum(bank_liab_repay)
    d["equity_close"] = base_equity + d["cum_npat"]
    d["npl_rec_breakup"] = [
        ("C & B Corporation", 50.0),
        ("Aman Cement Mills Unit 2", 500.0),
        ("Padma", 350.0),
        ("Shahin Sultana, China & Anisur Rahman", 200.0),
        ("Lucky Feed", 150.0),
        ("Max", 80.0),
        ("Brothers Plastic", 65.0),
        ("R R Developer", 75.0),
        ("Fahami Group", 150.0),
        ("Furnitec", 60.0),
    ]
    d["npl_rec_breakup_total"] = 1680.0
    d["npl_residual"] = sum(npl_rec) - 1680.0
    d["writeoff_names"] = ["Mahabub Spinning", "BLI Capital (subsidiary)"]
    return d


if __name__ == "__main__":
    m = build()
    keys = ["loan_open", "disb_total", "npl_rec", "perf_rec", "writeoff",
            "loan_close", "npl", "npl_pct", "provision_stock", "coverage",
            "excess_provision", "perf_close", "int_legacy", "int_core",
            "int_scheme", "int_income", "dep_collect", "encash", "dep_close",
            "bor_close", "ref_close", "int_expense", "team_cost", "opex",
            "nii", "total_op_inc", "op_profit", "pbt", "tax", "npat",
            "total_in", "total_out", "net_before", "draws", "cash_close",
            "liq_close", "treasury_close", "collection", "loan_dep", "nim",
            "scheme_nii"]
    for k in keys:
        print(f"{k:16s}", " ".join(f"{x:9.1f}" for x in m[k]))
    for k in ("cum_npat", "cum_recovery", "cum_writeoff", "cum_draw", "cum_gap",
              "dep_per_head", "team_new", "equity_close", "scheme_spread"):
        print(f"{k:16s}", round(m[k], 3))
