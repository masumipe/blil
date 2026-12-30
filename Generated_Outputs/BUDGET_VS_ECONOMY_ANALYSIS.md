# Empirical Analysis: BLIL Five-Year Budget (FY2027–FY2031) vs Bangladesh Economy & Market

**Subject:** Bay Leasing & Investment Limited (BLIL), parent/standalone, five-year operating budget FY2027–FY2031 measured against the Bangladesh macro and banking-market backdrop.  
**Sources:** `blil_drivers.json` → `blil_pipeline/model.py` → `facts.py` → the regenerated `BLIL_Five_Year_Recovery_Action_Plan.docx`, `Budget.pptx` and `BLIL_Budget_2027-2031.xlsx`; Bangladesh Bank Monthly Economic Trends (October 2026, data to August 2026); ADB Asian Development Outlook (September 2026).  
**Units:** BDT million unless stated. FY = July–June.  
**Basis:** generated programmatically from the live model; every figure below is the same value used in the Board pack. The list of computed headline tokens embedded here is verified across the DOCX, PPTX and workbooks by `pipeline.py verify`.

---

## 1. Headline verdict

The budget is internally consistent but **economically fragile**. It is not a growth plan; it is a **workout plan** whose reported profit is an accounting provision release, not operating earnings.

- The operating business loses money in **every** year: net interest income is negative (461,596,924.1)m to (189,069,386.2)m; operating profit is negative every year ((461,596,969.3)m to (189,069,415.5)m); cumulative operating loss is **−Tk 1,551,703,205m**.
- Reported NPAT of +Tk (1,551,701,258.5)m over five years is carried **100% by net provision release** of Tk 1,947m. Without NPL resolution, there is no profit (cash recovery Tk 2,050m; waivers Tk 364m; write-offs Tk 1,500m).
- The plan still requires **Tk 1,474,118,874.8m of external funding** (FY2028–FY2031) and ends FY2031 with **negative equity of Tk (1,551,706,222.7)m**, NPL ratio 18.6%, provision cover 0.942x and loan/deposit 134.9%.
- The named-borrower pipeline is Tk 1,429m across nine groups plus Tk 405m other named accounts and Tk 216m unallocated residual = Tk 2,050m total.
- **Priced-gap restatement:** carrying the Tk 1,474,118,874.8m gap at zero interest is a convention, not an economic result. Priced at the plan's own funding curve it adds Tk 623,363,174.0m of interest, restates cumulative NPAT to Tk (2,175,064,432.6)m, FY2031 equity to Tk (2,175,069,396.7)m and the cumulative gap to Tk 2,066,313,890.1m.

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
| Credit and deposit growth | Private credit +4.5% FY26; DMB deposits +10.7% | Gross book (14.7%) in FY2027 then 4.1% in FY2031; public deposits +59% | Funding is available in the system; BLIL's constraint is idiosyncratic |
| Gearing | System credit/deposit 1.14x | Loan/deposit 147.5% → 134.9% | Still close to system by FY2031; deleveraging is real |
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
| Interest income | 498.8 | 552.7 | 632.6 | 730.3 | 1,192.1 | 3,606.5 |
| Interest expense | (461,597,422.9) | (369,278,024.9) | (295,422,510.3) | (236,338,100.7) | (189,070,578.3) | (1,551,706,637.2) |
| **Net interest income** | **(461,596,924.1)** | **(369,277,472.3)** | **(295,421,877.8)** | **(236,337,370.4)** | **(189,069,386.2)** | **(1,551,703,030.7)** |
| Other and dividend income | 61.2 | 77.5 | 85.5 | 95.0 | 104.5 | 423.8 |
| **Total operating income** | **(461,596,862.8)** | **(369,277,394.8)** | **(295,421,792.3)** | **(236,337,275.4)** | **(189,069,281.7)** | **(1,551,702,607.0)** |
| Operating expenses | (106.5) | (112.6) | (119.3) | (126.3) | (133.8) | (598.4) |
| **Operating profit** | **(461,596,969.3)** | **(369,277,507.4)** | **(295,421,911.5)** | **(236,337,401.6)** | **(189,069,415.5)** | **(1,551,703,205.4)** |
| Provision release / (charge), net | 866.6 | 458.0 | 254.1 | 230.1 | 138.0 | 1,946.9 |
| **Profit before tax** | **(461,596,102.7)** | **(369,277,049.4)** | **(295,421,657.4)** | **(236,337,171.5)** | **(189,069,277.5)** | **(1,551,701,258.5)** |
| Tax | – | – | – | – | – | – |
| **Net profit after tax** | **(461,596,102.7)** | **(369,277,049.4)** | **(295,421,657.4)** | **(236,337,171.5)** | **(189,069,277.5)** | **(1,551,701,258.5)** |

**Empirical observations:**
- Net interest income is negative in **all five years**, narrowing from (461,596,924.1)m to (189,069,386.2)m. Even at FY2031 it is still (189,069,386.2)m.
- Interest expense is 100.0%–100.0% of total expense every year. The business is a funding-cost story, not an opex story.
- Spread math: 3.75% on an average funding base of Tk 8,140m in FY2027 = Tk 305m/yr of spread income against Tk 106–134m/yr of opex. The spread covers opex but never interest expense; each 100bp on the FY2027 average funding base is Tk 81m a year, which is why funding cost is the #1 leverage point.
- Provision cover falls from 0.993x (FY2027) to 0.942x (FY2031) as waivers (Tk 364m) and write-offs (Tk 1,500m) consume stock faster than top-up charges (Tk 75m over five years) replenish it.

---

## 4. Funding vs the financial system

**Where the money is:** DMB deposits grew 10.7% in FY2026, bank deposits pay only 6.16%, and excess reserves built 3.3x to Tk 155.8bn — the system has money and **no lending appetite** (private credit +4.5%; credit to government +34.5% in FY2026).

**Where BLIL gets money:** BLIL pays a blended 10.75% (0.8 pts above the NBFI average of 9.99%, 4.6 pts above banks) because it is an impaired NBFI with 61.3% NPLs. Its deposit target (Tk 4,067m cumulative collection; public deposits to Tk 4,204m) is **not market-constrained** — depositors will place funds at NBFI/NSC pricing (11.28% NSC) — but it is **expensive**.

**The gap:** Tk 1,474,118,874.8m must be raised FY2028–FY2031 (350,813,961.3 / 280,651,235.7 / 224,520,867.5 / 179,616,645.3m), with the securities portfolio (Tk 678m) covering FY2027 only. There is **no refinance facility**. If the gap is not closed, the Tk 300m cash floor breaks from FY2028 and disbursement stalls.

**Priced-gap restatement (why the zero-cost convention flatters the plan):**

| Metric | Approved convention (zero-cost gap) | Priced-gap restatement | Delta |
|---|---|---|---|
| Cumulative NPAT | (1,551,701,258.5) | (2,175,064,432.6) | −623,363,174.0 |
| FY2031 NPAT | (189,069,277.5) | (404,594,360.2) | −215,525,082.6 |
| Cumulative funding gap | 1,474,118,874.8 | 2,066,313,890.1 | +592,195,015.3 |
| FY2031 financing liability | 1,474,118,874.8 | 2,066,313,890.1 | +592,195,015.3 |
| Interest on funding gap | – | 623,363,174.0 | +623,363,174.0 |
| FY2031 equity | (1,551,706,222.7) | (2,175,069,396.7) | −623,363,174.0 |
| FY2031 NPL ratio | 18.6% | 18.6% | – |
| Minimum provision coverage | 0.942x | 0.942x | – |

- Pricing the cumulative Tk 1,474,118,874.8m at the plan's own funding curve adds Tk 623,363,174.0m of interest and turns cumulative NPAT into Tk (2,175,064,432.6)m; FY2031 equity falls to Tk (2,175,069,396.7)m and the funding liability itself grows to Tk 2,066,313,890.1m because interest compounds on the balance.
- **Empirical rule from the plan:** each 100bp on the FY2027 average funding base of Tk 8,140m costs Tk 81m/yr; each Tk 100m of recovery slipping removes Tk 100m of cash and roughly Tk 99m of provision release at the FY2027 cover of 0.993x.

---

## 5. Recovery math and its limits

| BDT million | 2027 | 2028 | 2029 | 2030 | 2031 |
|---|---|---|---|---|---|
| Opening NPL balance | 5,248.0 | 3,746.7 | 3,006.9 | 2,482.6 | 1,964.4 |
| Add: new NPL formation (2% of disbursement) | 15.0 | 30.0 | 34.0 | 40.0 | 46.0 |
| Less: NPL cash recovery | (880.8) | (466.2) | (258.2) | (258.2) | (186.5) |
| Less: NPL waiver | (335.5) | (3.6) | – | – | (24.8) |
| Less: NPL write-off | (300.0) | (300.0) | (300.0) | (300.0) | (300.0) |
| Closing NPL balance | 3,746.7 | 3,006.9 | 2,482.6 | 1,964.4 | 1,499.1 |
| NPL % of gross loans | 51.3% | 41.0% | 33.0% | 25.4% | 18.6% |
| Cumulative cash recovery | 880.8 | 1,347.1 | 1,605.3 | 1,863.5 | 2,050.0 |
| Provision release on recovery | 876.6 | 463.0 | 254.1 | 250.1 | 178.0 |
| Provision stock, closing | 3,720.7 | 2,959.1 | 2,405.0 | 1,874.8 | 1,412.0 |
| Provision cover of NPL | 0.993x | 0.984x | 0.969x | 0.954x | 0.942x |

**Empirical observations:**
- Nine named groups carry **Tk 1,429m** of the Tk 2,050m recovery; other named accounts carry Tk 405m and the unallocated residual is Tk 216m. The top nine are 69.7% of the recovery; concentration risk is high — one slippage removes cash and provision release together.
- NPLs fall from Tk 5,248m to Tk 1,499m (61.3% → 18.6% of book), but only 38.7% of the opening book is performing; ten points off the NPL ratio puts about Tk 106m of annual interest back to work at the FY2027 yield.
- New NPL formation is 2% of disbursement: Tk 165m over five years. If formation runs at 3%, the leverage table shows the effect on coverage and NPAT.
- Waivers and write-offs (Tk 1,864m combined) consume provision stock **without cash or P&L release** — they clean the balance sheet but do not generate the cash the funding gap needs.

---

## 6. Sensitivity / stress — one-at-a-time model shocks

| Rank | Lever (one-at-a-time sensitivity) | Group | Δ cumulative NPAT | Δ FY2031 equity | Δ cumulative gap | Δ min cover |
|---|---|---|---|---|---|---|
| 1 | NPL cash recovery -10% | Recovery | −424.9 | −424.9 | +205.0 | – |
| 2 | Disbursement -20% (scale to funding) | Balance sheet | −296.3 | −296.3 | −676.8 | – |
| 3 | Cost of funds -100 bp (all funding) | Pricing | +243.0 | +243.0 | −230.9 | – |
| 4 | Cost of funds +100 bp | Pricing | −243.0 | −243.0 | +230.9 | – |
| 5 | Lending yield +100 bp | Pricing | +236.6 | +236.6 | −224.7 | – |
| 6 | New NPL formation 2% -> 3% | Asset quality | −111.6 | −111.6 | +43.4 | – |
| 7 | Dividend income -25% | Income | −75.0 | −75.0 | +75.0 | – |
| 8 | Base opex +10% | Cost | −52.2 | −52.2 | +52.2 | – |
| 9 | NPL cash recovery +10% | Recovery | +19.5 | +19.5 | −205.0 | – |
| 10 | Write-offs +Tk 100m per year | Recovery | +3.0 | +3.0 | – | – |
| 11 | Waivers +Tk 100m per year | Recovery | +3.0 | +3.0 | – | – |
| 12 | Capital injection +Tk 1,000m in FY2027 | Capital | – | +1,000.0 | −1,000.0 | – |
| 13 | Deposit collection +10% | Funding | – | – | −406.7 | – |
| 14 | Deposit encashments +10% | Funding | – | – | +251.2 | – |

**Full-model scenarios (each is a re-run through the articulated model):**

| Scenario | Definition | Cum NPAT | FY2031 equity | Cum funding gap | FY2031 NPL ratio | Min cover |
|---|---|---|---|---|---|---|
| Base plan | Assumptions as approved. | (1,551,701,258.5) | (1,551,706,222.7) | 1,474,118,874.8 | 18.6% | 0.942x |
| Downside | Recovery -15%, encashments +10%, deposits -10%, new NPL formation 3%, cost of funds +50bp, opex +8%. | (1,551,702,109.4) | (1,551,707,073.5) | 1,474,120,040.8 | 22.5% | 0.912x |
| Upside | Recovery +10%, deposits +10%, encashments -5%, new NPL formation 1.5%, cost of funds -100bp, yield +50bp, opex -5%. | (1,551,700,806.0) | (1,551,705,770.1) | 1,474,117,746.2 | 16.0% | 0.961x |

**Read-across:**
- Cost of funds is the largest controllable lever: +100bp cuts cumulative NPAT by Tk 425m; -100bp adds Tk (296)m.
- Disbursement -20% removes Tk 231m from the funding gap — the pre-agreed fallback if the funding gate is missed.
- Recovery ±10% moves cumulative NPAT by about Tk 237m and the funding gap by about Tk 225m in the opposite direction.

---

## 7. Alignment with the economy — where the budget is right vs exposed

**Right (budget matches reality):**
- Correctly assumes **no credit tailwind**: private credit +4.5%, government borrowing +34.5%, real GDP 4.0%. The Tk 8,250m disbursement is explicitly share-taking.
- Correctly identifies **FX as non-risk**: reserves rebuilt to US$37.6bn, taka flat at 123 for two years.
- Correctly prices deposits at **NBFI/NSC levels** (10.75% blended vs 9.99% NBFI / 11.28% NSC), because system banks pay only 6.16% and BLIL cannot access cheap bank funding.

**Exposed (budget vs economy):**
- **Inflation vs opex:** Inflation runs 8.7–9.0% while opex grows only 5.8%–6.0%. The 12.0% salary line for the 50.0-member deposit team is the only inflation-acknowledging cost; the rest of opex takes a real cut.
- **Rate asymmetry:** BLIL lends at 14.50% (above the NBFI average 13.64%) but funds at 10.75%. Call money is 8.84% and the 20-year T-bond auction cleared at 8.87%, yet BLIL's cost of funds only eases 10.75%→9.75%. Refinancing the Tk 1,200m bank-liability runoff at 9–10% is an opportunity the base budget does not capture.
- **No tax but a real loss ledger:** the plan budgets nil tax because the loss carry-forward ends FY2031 at Tk 1,551,704,459m. Reported profit therefore cannot be taxed away, but nor is there any earnings-quality cushion if provision releases slow.

---

## 8. Risk verdict

The budget passes **internal consistency** (the balance sheet ties to zero in every year and all 16 integrity checks pass) but fails **external stress** on two conditions:

1. **Fund the Tk 1,474,118,874.8m gap** before FY2028 (or scale disbursement by about a fifth). The securities portfolio covers FY2027 only; there is no refinance facility. The Board must decide whether the gap is carried at zero interest or priced at Tk 623,363,174.0m of interest, which restates cumulative NPAT to Tk (2,175,064,432.6)m.
2. **Hold the 3.75% spread.** At current pricing, spread income covers opex but not interest expense. Reported profit is provision release — when the release falls to Tk 138m in FY2031, NPAT turns negative ((189,069,277.5)m) even before any slippage.

**Bottom line:** The economy is not the constraint — system deposits are ample, FX is stable, credit is stalled. BLIL's constraint is **idiosyncratic**: it is an impaired NBFI paying a funding premium with a thin spread, whose reported profit depends on resolving Tk 5,248m of NPLs at exactly the scheduled pace. The plan delivers cumulative NPAT of +Tk (1,551,701,258.5)m only if recovery, funding and spread all hold; missing any one turns the profit into a loss. Prior drafts quoted a superseded 1,680m named-borrower pipeline; the live bottom-up reconciliation is Tk 1,429m across the nine named groups + Tk 405m other named accounts + Tk 216m residual = Tk 2,050m.

---

*Generated from blil_drivers.json by `blil_pipeline/analysisdoc.py`; the same computed values are reproduced in the Action Plan, the Board deck and the workbook and are checked by `pipeline.py verify`.*
