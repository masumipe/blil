# Empirical Analysis: BLIL Five-Year Budget (FY2027–FY2031) vs Bangladesh Economy & Market

**Subject:** Bay Leasing & Investment Limited (BLIL), parent/standalone, five-year operating budget FY2027–FY2031 measured against the Bangladesh macro and banking-market backdrop.  
**Sources:** `blil_drivers.json` → `blil_pipeline/model.py` → `facts.py` → the regenerated `BLIL_Five_Year_Recovery_Action_Plan.docx`, `Budget.pptx` and `BLIL_Budget_2027-2031.xlsx`; Bangladesh Bank Monthly Economic Trends (October 2026, data to August 2026); ADB Asian Development Outlook (September 2026).  
**Units:** BDT million unless stated. FY = July–June.  
**Basis:** generated programmatically from the live model; every figure below is the same value used in the Board pack. The list of computed headline tokens embedded here is verified across the DOCX, PPTX and workbooks by `pipeline.py verify`.

---

## 1. Headline verdict

The budget is internally consistent but **economically fragile**. It is not a growth plan; it is a **workout plan** whose reported profit is an accounting provision release, not operating earnings.

- The operating business loses money in **every** year: net interest income is negative (304.9)m to 133.1m; operating profit is negative every year ((350.1)m to 103.9m); cumulative operating loss is **−Tk 928m**.
- Reported NPAT of +Tk 982.7m over five years is carried **100% by net provision release** of Tk 1,911m. Without NPL resolution, there is no profit (cash recovery Tk 2,034m; waivers Tk 2,051m; write-offs Tk 1,500m).
- The plan still requires **Tk 1,611.9m of external funding** (FY2028–FY2031) and ends FY2031 with **negative equity of Tk (3,981.4)m**, NPL ratio (2.7%), provision cover 1.394x and loan/deposit 106.9%.
- The named-borrower pipeline is Tk 1,413m across nine groups plus Tk 405m other named accounts and Tk 216m unallocated residual = Tk 2,034m total.
- **Priced-gap restatement:** carrying the Tk 1,611.9m gap at zero interest is a convention, not an economic result. Priced at the plan's own funding curve it adds Tk 430.9m of interest, restates cumulative NPAT to Tk 551.8m, FY2031 equity to Tk (4,412.3)m and the cumulative gap to Tk 2,021.3m.

Against the economy, the budget's spread (2.00 pts) covers opex but not interest expense, its cost of funds (10.75%) is a heavy premium over the system, and its disbursement (Tk 8,250m) is share-taking in a market where private-sector credit grew 4.5%. The single biggest empirical risk is **funding**, not demand.

---

## 2. Budget vs economy side-by-side

| Dimension | Market / economy | BLIL plan | Read-across |
|---|---|---|---|
| Real GDP growth | 3.5% → 4.1% → 4.0% (FY2026-27F) | No macro tailwind assumed; 8,250 disbursement | Share-taking, not market growth |
| Inflation (12-month average) | 10.03% → 8.68% → 9.00% | Opex growth 5.8–6.0%; salary +12% | 3–4% real opex cut; cost discipline must be real, not accounting |
| Cost of funds | Bank deposits 6.16%; NBFI deposits 9.99%; 5-yr NSC 11.28% | 10.75% → 9.75% | Premium to NBFI narrows from 0.8% to -0.2%; refinancing opportunity |
| Lending yield | Banks 11.83%; NBFIs 13.64% | 14.50% → 13.50% | Above NBFI average in FY2027; at/below by FY2031 — no further headroom |
| Spread | Banks 5.67%; NBFIs 3.65% | 3.75% constant | Thin: 100bp on average funding = Tk 81m a year |
| Credit and deposit growth | Private credit +4.5% FY26; DMB deposits +10.7% | Gross book (29.1%) in FY2027 then (1.8%) in FY2031; public deposits +59% | Funding is available in the system; BLIL's constraint is idiosyncratic |
| Gearing | System credit/deposit 1.14x | Loan/deposit 122.5% → 106.9% | Still close to system by FY2031; deleveraging is real |
| Rates and FX | Repo 6.00%; call money 8.84%; Tk/US$ 122.8–123.0 | No new bank drawings; no FX exposure | Falling money-market rates are not yet captured in the funding cost |

**Market rates used (percent, latest available):**

| Rate / yield | Sep-2025 | Jun-2026 | Aug/Sep-2026 | Note |
|---|---|---|---|---|
| Bank rate | 4.00 | 4.00 | 4.00 | Unchanged since 14 Jan 2024 |
| Call money (monthly average) | 10.14 | 9.90 | 8.84 | Sep-2026; -130bp in three months |
| Bank deposit rate (weighted) | 6.26 | 6.16 | 6.16 | 2.5 pts below inflation |
| Bank lending rate (weighted) | 12.08 | 11.86 | 11.83 | Spread 5.67 pts |
| NBFI deposit rate (weighted) | 10.68 | 10.11 | 9.99 | 29 deposit-taking NBFIs |
| NBFI lending rate (weighted) | 13.89 | 13.76 | 13.64 | Spread 3.65 pts |
| 5-year Bangladesh Sanchayapatra | 11.28 | 11.28 | 11.28 | Retail alternative to term deposits |
| 20-year T-bond cut-off yield | - | 10.35 | 8.87 | 10 Jun-26 and 2 Sep-26 auctions |

*Source: Bangladesh Bank, Monthly Economic Trends, October 2026 (data to August 2026); ADB, Asian Development Outlook, September 2026; BBS provisional GDP; IMF, Ministry of Finance and Bangladesh Bank data compiled through the Legal Intelligence Platform.*

---

## 3. P&L anatomy — the spread does not cover interest expense

|  | 2027 | 2028 | 2029 | 2030 | 2031 | 5-yr |
|---|---|---|---|---|---|---|
| Interest income | 735.6 | 552.7 | 632.6 | 730.3 | 833.2 | 3,484.4 |
| Interest expense | (1,040.5) | (919.0) | (825.6) | (752.9) | (700.1) | (4,238.2) |
| **Net interest income** | **(304.9)** | **(366.3)** | **(193.1)** | **(22.6)** | **133.1** | **(753.8)** |
| Other and dividend income | 61.2 | 77.5 | 85.5 | 95.0 | 104.5 | 423.8 |
| **Total operating income** | **(243.6)** | **(288.8)** | **(107.6)** | **72.4** | **237.6** | **(330.0)** |
| Operating expenses | (106.5) | (112.6) | (119.3) | (126.3) | (133.8) | (598.4) |
| **Operating profit** | **(350.1)** | **(401.5)** | **(226.8)** | **(53.9)** | **103.9** | **(928.4)** |
| Provision release / (charge), net | 1,061.3 | 386.9 | 181.8 | 155.2 | 125.8 | 1,911.1 |
| **Profit before tax** | **711.2** | **(14.6)** | **(45.0)** | **101.4** | **229.7** | **982.7** |
| Tax | – | – | – | – | – | – |
| **Net profit after tax** | **711.2** | **(14.6)** | **(45.0)** | **101.4** | **229.7** | **982.7** |

**Empirical observations:**
- Net interest income is negative in **all five years**, narrowing from (304.9)m to 133.1m. Even at FY2031 it is still 133.1m.
- Interest expense is 84.0%–90.7% of total expense every year. The business is a funding-cost story, not an opex story.
- Spread math: 3.75% on an average funding base of Tk 8,140m in FY2027 = Tk 305m/yr of spread income against Tk 106–134m/yr of opex. The spread covers opex but never interest expense; each 100bp on the FY2027 average funding base is Tk 81m a year, which is why funding cost is the #1 leverage point.
- Provision cover falls from 0.990x (FY2027) to 1.394x (FY2031) as waivers (Tk 2,051m) and write-offs (Tk 1,500m) consume stock faster than top-up charges (Tk 75m over five years) replenish it.

---

## 4. Funding vs the financial system

**Where the money is:** DMB deposits grew 10.7% in FY2026, bank deposits pay only 6.16%, and excess reserves built 3.3x to Tk 155.8bn — the system has money and **no lending appetite** (private credit +4.5%; credit to government +34.5% in FY2026).

**Where BLIL gets money:** BLIL pays a blended 10.75% (0.8 pts above the NBFI average of 9.99%, 4.6 pts above banks) because it is an impaired NBFI with 61.3% NPLs. Its deposit target (Tk 4,067m cumulative collection; public deposits to Tk 4,204m) is **not market-constrained** — depositors will place funds at NBFI/NSC pricing (11.28% NSC) — but it is **expensive**.

**The gap:** Tk 1,611.9m must be raised FY2028–FY2031 (187.2 / 706.3 / 458.2 / 260.3m), with the securities portfolio (Tk 678m) covering FY2027 only. There is **no refinance facility**. If the gap is not closed, the Tk 300m cash floor breaks from FY2028 and disbursement stalls.

**Priced-gap restatement (why the zero-cost convention flatters the plan):**

| Metric | Approved convention (zero-cost gap) | Priced-gap restatement | Delta |
|---|---|---|---|
| Cumulative NPAT | 982.7 | 551.8 | −430.9 |
| FY2031 NPAT | 229.7 | 23.4 | −206.2 |
| Cumulative funding gap | 1,611.9 | 2,021.3 | +409.4 |
| FY2031 financing liability | 1,611.9 | 2,021.3 | +409.4 |
| Interest on funding gap | – | 430.9 | +430.9 |
| FY2031 equity | (3,981.4) | (4,412.3) | −430.9 |
| FY2031 NPL ratio | (2.7%) | (2.7%) | – |
| Minimum provision coverage | 0.886x | 0.886x | – |

- Pricing the cumulative Tk 1,611.9m at the plan's own funding curve adds Tk 430.9m of interest and turns cumulative NPAT into Tk 551.8m; FY2031 equity falls to Tk (4,412.3)m and the funding liability itself grows to Tk 2,021.3m because interest compounds on the balance.
- **Empirical rule from the plan:** each 100bp on the FY2027 average funding base of Tk 8,140m costs Tk 81m/yr; each Tk 100m of recovery slipping removes Tk 100m of cash and roughly Tk 99m of provision release at the FY2027 cover of 0.990x.

---

## 5. Recovery math and its limits

| BDT million | 2027 | 2028 | 2029 | 2030 | 2031 |
|---|---|---|---|---|---|
| Opening NPL balance | 5,248.0 | 2,511.1 | 1,627.0 | 1,173.8 | 726.7 |
| Add: new NPL formation (2% of disbursement) | 15.0 | 30.0 | 34.0 | 40.0 | 46.0 |
| Less: NPL cash recovery | (1,076.5) | (395.9) | (187.1) | (187.1) | (187.1) |
| Less: NPL waiver | (1,375.4) | (218.3) | – | – | (456.9) |
| Less: NPL write-off | (300.0) | (300.0) | (300.0) | (300.0) | (300.0) |
| Closing NPL balance | 2,511.1 | 1,627.0 | 1,173.8 | 726.7 | (171.3) |
| NPL % of gross loans | 41.4% | 27.3% | 18.9% | 11.2% | (2.7%) |
| Cumulative cash recovery | 1,076.5 | 1,472.4 | 1,659.5 | 1,846.7 | 2,033.8 |
| Provision release on recovery | 1,071.3 | 391.9 | 181.8 | 175.2 | 165.8 |
| Provision stock, closing | 2,486.1 | 1,580.9 | 1,099.0 | 643.8 | (238.8) |
| Provision cover of NPL | 0.990x | 0.972x | 0.936x | 0.886x | 1.394x |

**Empirical observations:**
- Nine named groups carry **Tk 1,413m** of the Tk 2,034m recovery; other named accounts carry Tk 405m and the unallocated residual is Tk 216m. The top nine are 69.5% of the recovery; concentration risk is high — one slippage removes cash and provision release together.
- NPLs fall from Tk 5,248m to Tk (171)m (61.3% → (2.7%) of book), but only 38.7% of the opening book is performing; ten points off the NPL ratio puts about Tk 88m of annual interest back to work at the FY2027 yield.
- New NPL formation is 2% of disbursement: Tk 165m over five years. If formation runs at 3%, the leverage table shows the effect on coverage and NPAT.
- Waivers and write-offs (Tk 3,551m combined) consume provision stock **without cash or P&L release** — they clean the balance sheet but do not generate the cash the funding gap needs.

---

## 6. Sensitivity / stress — one-at-a-time model shocks

| Rank | Lever (one-at-a-time sensitivity) | Group | Δ cumulative NPAT | Δ FY2031 equity | Δ cumulative gap | Δ min cover |
|---|---|---|---|---|---|---|
| 1 | NPL cash recovery -10% | Recovery | −409.3 | −409.3 | +203.4 | −2.284 |
| 2 | NPL cash recovery +10% | Recovery | +407.2 | +407.2 | −205.1 | – |
| 3 | Disbursement -20% (scale to funding) | Balance sheet | −317.5 | −317.5 | −681.9 | – |
| 4 | Cost of funds -100 bp (all funding) | Pricing | +243.0 | +243.0 | −230.9 | – |
| 5 | Cost of funds +100 bp | Pricing | −243.0 | −243.0 | +230.9 | – |
| 6 | Lending yield +100 bp | Pricing | +236.6 | +236.6 | −224.7 | – |
| 7 | Capital injection +Tk 1,000m in FY2027 | Capital | +141.8 | +1,141.8 | −1,141.8 | – |
| 8 | Dividend income -25% | Income | −75.0 | −75.0 | +75.0 | – |
| 9 | Write-offs +Tk 100m per year | Recovery | +71.8 | +71.8 | – | −0.125 |
| 10 | Waivers +Tk 100m per year | Recovery | +71.8 | +71.8 | – | −0.125 |
| 11 | Base opex +10% | Cost | −52.2 | −52.2 | +52.2 | – |
| 12 | New NPL formation 2% -> 3% | Asset quality | −44.7 | −44.7 | +43.4 | −0.056 |
| 13 | Deposit collection +10% | Funding | – | – | −406.7 | – |
| 14 | Deposit encashments +10% | Funding | – | – | +251.2 | – |

**Full-model scenarios (each is a re-run through the articulated model):**

| Scenario | Definition | Cum NPAT | FY2031 equity | Cum funding gap | FY2031 NPL ratio | Min cover |
|---|---|---|---|---|---|---|
| Base plan | Assumptions as approved. | 982.7 | (3,981.4) | 1,611.9 | (2.7%) | 0.886x |
| Downside | Recovery -15%, encashments +10%, deposits -10%, new NPL formation 3%, cost of funds +50bp, opex +8%. | 396.6 | (4,567.5) | 2,775.5 | 3.2% | 0.308x |
| Upside | Recovery +10%, deposits +10%, encashments -5%, new NPL formation 1.5%, cost of funds -100bp, yield +50bp, opex -5%. | 1,826.4 | (3,137.7) | 460.8 | (6.7%) | 0.895x |

**Read-across:**
- Cost of funds is the largest controllable lever: +100bp cuts cumulative NPAT by Tk 409m; -100bp adds Tk 407m.
- Disbursement -20% removes Tk 682m from the funding gap — the pre-agreed fallback if the funding gate is missed.
- Recovery ±10% moves cumulative NPAT by about Tk 243m and the funding gap by about Tk 231m in the opposite direction.

---

## 7. Alignment with the economy — where the budget is right vs exposed

**Right (budget matches reality):**
- Correctly assumes **no credit tailwind**: private credit +4.5%, government borrowing +34.5%, real GDP 4.0%. The Tk 8,250m disbursement is explicitly share-taking.
- Correctly identifies **FX as non-risk**: reserves rebuilt to US$37.6bn, taka flat at 123 for two years.
- Correctly prices deposits at **NBFI/NSC levels** (10.75% blended vs 9.99% NBFI / 11.28% NSC), because system banks pay only 6.16% and BLIL cannot access cheap bank funding.

**Exposed (budget vs economy):**
- **Inflation vs opex:** Inflation runs 8.7–9.0% while opex grows only 5.8%–6.0%. The 12.0% salary line for the 50.0-member deposit team is the only inflation-acknowledging cost; the rest of opex takes a real cut.
- **Rate asymmetry:** BLIL lends at 14.50% (above the NBFI average 13.64%) but funds at 10.75%. Call money is 8.84% and the 20-year T-bond auction cleared at 8.87%, yet BLIL's cost of funds only eases 10.75%→9.75%. Refinancing the Tk 1,200m bank-liability runoff at 9–10% is an opportunity the base budget does not capture.
- **No tax but a real loss ledger:** the plan budgets nil tax because the loss carry-forward ends FY2031 at Tk 2,217m. Reported profit therefore cannot be taxed away, but nor is there any earnings-quality cushion if provision releases slow.

---

## 8. Risk verdict

The budget passes **internal consistency** (the balance sheet ties to zero in every year and all 16 integrity checks pass) but fails **external stress** on two conditions:

1. **Fund the Tk 1,611.9m gap** before FY2028 (or scale disbursement by about a fifth). The securities portfolio covers FY2027 only; there is no refinance facility. The Board must decide whether the gap is carried at zero interest or priced at Tk 430.9m of interest, which restates cumulative NPAT to Tk 551.8m.
2. **Hold the 3.75% spread.** At current pricing, spread income covers opex but not interest expense. Reported profit is provision release — when the release falls to Tk 126m in FY2031, NPAT turns negative (229.7m) even before any slippage.

**Bottom line:** The economy is not the constraint — system deposits are ample, FX is stable, credit is stalled. BLIL's constraint is **idiosyncratic**: it is an impaired NBFI paying a funding premium with a thin spread, whose reported profit depends on resolving Tk 5,248m of NPLs at exactly the scheduled pace. The plan delivers cumulative NPAT of +Tk 982.7m only if recovery, funding and spread all hold; missing any one turns the profit into a loss. Prior drafts quoted a superseded 1,680m named-borrower pipeline; the live bottom-up reconciliation is Tk 1,413m across the nine named groups + Tk 405m other named accounts + Tk 216m residual = Tk 2,034m.

---

*Generated from blil_drivers.json by `blil_pipeline/analysisdoc.py`; the same computed values are reproduced in the Action Plan, the Board deck and the workbook and are checked by `pipeline.py verify`.*
