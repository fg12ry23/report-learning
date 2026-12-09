# Test 07: Is the Nifty cheap or expensive against bonds? (equity risk premium)

*Card written 9 Dec 2026 before any data was pulled (sections 1–5); results added after the run on 9 Dec (sections 6–9). Pillar 7 (valuation), linked to pillar 1 (the India premium) and cross-link X8 (the RBI turn). Menu item 7b. A free stand-in for the P/E premium vs growth-gap scatter, which needs broker data.*

**Files:** [test-07-data.xlsx](test-07-data.xlsx) (explained workbook) · [build-test-07.py](build-test-07.py) · [build-charts-test-07.py](build-charts-test-07.py) · [raw/](raw/) · [charts/](charts/)

## Takeaway (one line)
**India did not get cheaper against bonds in 2026. The P/E fell, but the 10-year yield rose just as much, and the November rally put the Nifty back in the bottom quarter of its post-2021 range (earnings yield 4.7% vs bond 7.3%: gap −2.6pp). Low gaps have historically meant weaker, though still usually positive, next-year returns.**

## What we did, step by step (plain English)
1. **Turned the P/E upside down.** Earnings yield = 100 ÷ P/E: what the Nifty earns on its price. At P/E 21.3 that is 4.7%.
2. **Took away the bond yield.** Gap = earnings yield − 10-year government bond yield. Negative is normal in India; what matters is where it sits against its own past.
3. **Compared fairly.** NSE switched to consolidated earnings in March 2021, which lifts the earnings yield on its own. So we compared today with the months since that switch (like for like), and with the full history scaled up as a check.
4. **Looked at what came next.** Split all past months into five groups by the gap and checked the Nifty's return over the following year.
5. **Split 2026 into "P/E moved" and "bond yield moved".**

## Charts that justify the claim

| Chart | What it shows | Claim it supports |
|---|---|---|
| [chart1-gap-since-1999.png](charts/chart1-gap-since-1999.png) | The gap every month since 1999, with the 2021 switch marked | Today (−2.64) is at the 26th percentile of the post-switch months (median −2.47) |
| [chart2-what-changed-2026.png](charts/chart2-what-changed-2026.png) | Change in the gap split into P/E and bond-yield effects | The de-rating (+0.8pp) was cancelled by higher yields (−0.75pp); the rally then cost −0.4pp |
| [chart3-gap-and-next-12m.png](charts/chart3-gap-and-next-12m.png) | Median next-12-month Nifty return by gap group | Lower gaps → weaker returns; today is group 2–4 depending on the 2021 footing |

---

## 1. Question
After the 2026 rate hikes and the November rally, how much extra return does the Nifty offer over a 10-year government bond, compared with its own history since 1999?

## 2. The claim being tested
**Common view:** "India de-rated in 2026, so valuations are now reasonable."
**What would prove it wrong:** the gap between the Nifty's earnings yield and the 10-year G-sec yield is still near the bottom of its history (equities expensive against bonds), especially once the 2021 accounting change is allowed for.

## 3. Data (planned)

| Series | Source | Frequency | Why |
|---|---|---|---|
| Nifty 50 P/E (trailing) and close, month end, Jan 1999–Nov 2026 | NSE, niftyindices.com historical data (P/E, P/B, DY and index levels) | Monthly | Earnings yield = 1 ÷ P/E |
| 10-year G-sec yield, month end | RBI, "Month-end yield of SGL transactions in Government dated securities for various maturities", 10-year row: Handbook of Statistics (editions 2008–2026) to Jun 2026, then the same report in DBIE to Nov 2026. *(As run: FBIL was not needed, since RBI's own series covers the whole period with no splice.)* | Monthly | The risk-free alternative for an Indian investor |
| CPI inflation (optional context) | MoSPI eSankhyiki | Monthly | Only to label periods. *(As run: not used; not needed for the result.)* |

## 4. Why this data
- Earnings yield minus bond yield is the simplest way to put equities and bonds on the same footing. It needs only the official P/E and the official bond yield, no forecasts.
- It uses **trailing** earnings, not forward. Brokers use forward P/E, which makes equities look cheaper when growth is expected. That is fine for a check against history, as long as we compare like with like.
- **The 2021 break.** On 31 Mar 2021 NSE switched the P/E from standalone to consolidated earnings (P/E 40.43 → 33.20 overnight). Consolidated earnings are higher, so the earnings yield after March 2021 is about **0.5pp higher** for the same market. We do not splice or adjust silently. We show the raw series with the break marked, and we compare today with (i) the whole history, and (ii) the post-April 2021 period alone, which is like for like.

## 5. Method (simple, step by step)
1. For each month end: earnings yield = 100 ÷ P/E.
2. Gap (equity risk premium, ERP) = earnings yield − 10-year G-sec yield.
3. Compare today's gap with the history: median, and where today ranks (percentile), for the whole period and for post-2021 only.
4. Look at what the Nifty did over the next 12 months from past months when the gap was as low as today. Simple bucket averages, not a regression, and with the caveat that overlapping 12-month windows mean few truly independent observations.
5. Split today's change in the gap since end-2025 into "P/E moved" and "bond yield moved", to see how much the RBI hikes did.

## 6. Results

**a) Where today sits** (sheet *Where_today_sits*; latest month with both series: Nov 2026, P/E 21.30, 10y 7.34%)

| History used | Months | Median gap | Range | Today | Percentile of today |
|---|---|---|---|---|---|
| Whole history, raw | 335 | −2.73 | −7.10 to +3.07 | −2.64 | 55th |
| **Mar 2021 onwards (consolidated, like for like)** | **69** | **−2.47** | **−3.37 to −1.66** | **−2.64** | **26th** |
| Whole history, pre-2021 scaled to consolidated (sensitivity) | 335 | −2.10 | −6.19 to +4.90 | −2.64 | 24th |

The raw history makes today look middling only because pre-2021 earnings were on the lower standalone basis. Compared fairly, today is in the **bottom quarter**: equities dear against bonds.

**b) By market phase** (sheet *By_period*; medians): 1999–2003 gap −2.9 (P/E 16.8, 10y 9.4%); 2004–07 boom −1.5; 2008–13 −2.9; 2014–19 −3.4 (P/E 23.6 with 10y 7.5%: the dearest phase); Covid −2.9; consolidated era −2.5 (P/E 22.0, 10y 7.0%).

**c) What 2026 did** (sheet *What_changed_2026*)

| | P/E | Earnings yield | 10y | Gap |
|---|---|---|---|---|
| Dec 2025 | 22.75 | 4.40% | 6.66% | −2.26 |
| Oct 2026 (after the de-rating) | 19.30 | 5.18% | 7.41% | −2.23 |
| Nov 2026 (after the rally) | 21.30 | 4.69% | 7.34% | −2.64 |

Dec 2025 → Oct 2026: P/E effect +0.79pp, rates effect −0.75pp, net **+0.03pp**. Oct → Nov: −0.42pp. Whole year: **−0.38pp**. The de-rating was fully absorbed by higher bond yields.

**d) Gap and the next 12 months** (sheet *Gap_and_returns*; Jan 1999–Nov 2025, raw history, five equal groups)

| Group | Gap range | Median Nifty return, next 12m | Share of months up |
|---|---|---|---|
| 1 (dearest) | −7.1 to −3.6 | −3% | 40% |
| 2 | −3.6 to −3.0 | +7% | 64% |
| 3 | −3.0 to −2.6 | +13% | 88% |
| 4 | −2.6 to −1.8 | +12% | 81% |
| 5 (cheapest) | −1.8 to +3.1 | +40% | 89% |

Today's raw gap (−2.64) sits on the border of groups 3 and 4. On the old standalone footing (≈ −3.4, see Worked_example) it would be in group 2. So the history points to positive but below-average returns, not a crash; the dearest group (1) is where losses were common.

## 7. Data notes and caveats
- **The 2021 break is handled, not hidden.** No data are adjusted. The sensitivity uses the one-day P/E jump (40.43 → 33.20, ×1.205); the true standalone/consolidated gap moved over time, so treat that row as a rough check. Both fair comparisons give the same answer (24th–26th percentile).
- **Bond series:** RBI's month-end SGL 10-year yield, one series from 1999 to Nov 2026. Every overlapping value agrees across 16 Handbook editions; DBIE's Mar–Jun 2026 values match the Handbook exactly, so the Jul–Nov 2026 values from DBIE are the same series. These were read off the DBIE report on screen.
- **Trailing, not forward P/E.** Broker forward multiples look cheaper. Fine for history, not for level comparisons with broker notes.
- **Return table:** price only (no dividends); overlapping windows mean ~27 independent years; the groups mix standalone and consolidated eras. Read direction, not decimals.
- **December 2026:** RBI has not published it. On 8 Dec the P/E was 21.13, little changed.

## 8. What it means for the outlook
- **The "India de-rated, so it's reasonable now" claim fails against bonds.** The P/E fell 15% by October, but the RBI's turn lifted the 10-year by 0.75pp, so the gap never improved. After November it is worse than at end-2025. This links X8 (the RBI turn) straight into valuation.
- **Rates are now a valuation lever.** At today's P/E, a 10-year of ~7.15% puts the gap back at its post-2021 median; back at end-2025's 6.66% it would be −2.0, cheaper than usual, with no change in prices. If yields stay above 7.3%, earnings must do the work (and Test 05 says FY28 consensus is already a stretch).
- **Ties to Test 06:** domestic buying (1.5x FPI selling in 2026) is how valuations stayed in the bottom quarter. If that engine slows, valuations have less support.
- **For the hook:** "the year that decides" fits: on bonds, 2027 starts dear, so either yields fall or earnings deliver.

## 9. Open questions / next test
- Same check on Nifty P/B or dividend yield (both on niftyindices), which did not change basis in 2021.
- Real (inflation-adjusted) bond yield version once CPI is added.
- India vs EM premium needs MSCI EM history (not free); parked.

## 10. Sai's reaction
*(awaiting)*
