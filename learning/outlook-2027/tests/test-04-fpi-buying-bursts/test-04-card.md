# Test 04: After past bursts of foreign buying, what usually happened next?

*Card written 9 Dec 2026 before any data was pulled (sections 1–5); run on 9 Dec (sections 6–9). Pillar 1 (India vs EM flows) → the hook. Menu item 1a.*

**Files:** [test-04-data.xlsx](test-04-data.xlsx) (explained workbook) · [build-test-04.py](build-test-04.py) · [build-charts-test-04.py](build-charts-test-04.py) · [raw/](raw/) · [charts/](charts/)

---

## Takeaway (one line)
**Past bursts like November's were followed by more foreign buying, but not by better returns. "Foreigners are back" says something about flows in 2027, and almost nothing about whether India beats EM.**

## What we did, step by step (plain English)
1. **Data.** We took NSDL's monthly record of foreign (FPI) buying and selling of Indian shares since 2002, the Sensex, the rupee, and an emerging-markets index (the EEM fund). All are free.
2. **Dollars.** We converted flows into dollars so 2009 and 2026 can be compared.
3. **What "unusually big" means.** We compared each month with the usual swing in flows over the 3 years before it. A month counts as a **burst** if it is more than 2× the usual swing **and** the 6 months before were net selling. That is the November 2026 pattern.
4. **Found the bursts.** Six past bursts qualify: May 2009, Feb 2012, Mar 2016, Mar 2017, Mar 2019 and Aug 2020. November 2026 qualifies too, and is the biggest of all (3.7× the usual swing).
5. **What happened next.** For each burst we looked at the next 6 and 12 months: foreign flows, the Sensex in dollars, and India minus EM.
6. **Compared with normal.** We set those against an ordinary 12 months (every month from 2009 to 2025), so we know whether a burst means anything special.

## Charts that justify the claim

| Chart | What it shows | Claim it supports |
|---|---|---|
| [chart1-bursts-since-2005.png](charts/chart1-bursts-since-2005.png) | Every month's buying relative to normal, bursts coloured | Nov 2026 is the biggest buying burst after a selling spell in 20 years. It is unusual, not just big because the market is bigger. |
| [chart2-flows-after-bursts.png](charts/chart2-flows-after-bursts.png) | Foreign flows in the 12 months after each burst vs an ordinary year | Foreigners stayed net buyers after all 6, but only half the time by more than usual. |
| [chart3-returns-after-bursts.png](charts/chart3-returns-after-bursts.png) | Sensex in US$ and India minus EM, 12 months after each burst | Returns were a coin toss: from −30% to +48%. India beat EM in 3 of 6, which is no better than a normal year. |

---

## 1. Question
In November 2026 foreigners (FPIs) bought a record ~₹1.56tn of Indian equities, after many months of heavy selling. **When this kind of thing happened before (a big buying month straight after a long selling spell), did the buying continue over the next 6–12 months, and did the market go up in dollars?**

## 2. The claim being tested
**Common view:** "Record FPI buying means foreigners are back, which is good for 2027."
**What would prove it wrong:** after past bursts like this, flows usually faded or reversed within a few months, and returns were no better than normal.

## 3. Data (planned)

| Series | Source | Frequency | Why |
|---|---|---|---|
| FPI net investment in equity (₹ crore) | NSDL FPI monitor, monthly, 2002 to Nov 2026 (+ Dec to date) | Monthly | The official record of foreign flows, the same series the press quotes |
| Nifty 50 index level | niftyindices.com (NSE) | Month-end | The market foreigners mostly buy |
| INR per USD | FRED (EXINUS), already pulled | Monthly | Foreigners care about dollar returns |

## 4. Why this data
- NSDL is the official source and goes back over 20 years, long enough for several episodes (2003, 2009, 2013, 2016, 2020, 2023...).
- Nifty in dollars is what a foreign investor actually earns.
- *Limitation:* flows were much smaller 20 years ago. To compare across time we judge each month against the **typical size of flows in the 3 years before it**, not in rupees. Base rates from a handful of episodes are a guide, not a law.

## 5. Method (simple, step by step)
1. **Define a "burst":** a month where FPI net buying is unusually big (more than 2× the typical monthly swing over the previous 3 years) **and** the previous 6 months added up to net selling. This is the Nov 2026 pattern.
2. List every burst since 2002 and check that Nov 2026 qualifies.
3. For each burst, look at the **next 6 and 12 months**: did FPIs keep buying (cumulative net flows), and what was the Nifty return in dollars?
4. Compare with an ordinary month (the average of all months), so we know whether bursts are actually followed by anything special.
5. Describe, don't forecast: the output is a table of what happened after each past burst, plus a hit rate.

## 6. Results

**a) November 2026 is a genuine burst, and the largest one.** Foreigners bought $16.8bn, **3.7× the usual monthly swing** of the previous 3 years ($4.5bn), after **$10.9bn of net selling** in May–Oct. The biggest earlier burst was 3.1× (Mar 2017).

**b) What followed the 6 past bursts:**

| Burst | Flow (US$ bn) | Next 12m flows (US$ bn) | Sensex US$ next 12m | India − EM next 12m |
|---|---|---|---|---|
| May 2009 | 4.3 | +18.0 | +18% | +3pp |
| Feb 2012 | 5.1 | +25.8 | −3% | −1pp |
| Mar 2016 | 3.2 | +8.6 | +20% | +5pp |
| Mar 2017 | 4.8 | +4.0 | +11% | −12pp |
| Mar 2019 | 4.9 | +1.4 | −30% (Covid) | −9pp |
| Aug 2020 | 6.4 | +25.2 | +48% | +31pp |

**c) Bursts vs an ordinary 12 months (2009–2025):**

| | After a burst (median) | Hit rate | Ordinary 12 months (median) | Hit rate |
|---|---|---|---|---|
| Foreign flows, next 12m | **+$13.3bn** | **6 of 6 positive** | +$8.5bn | 73% |
| Sensex in US$, next 12m | +14% | 4 of 6 | +6% | 66% |
| India − EM, next 12m | +1pp | **3 of 6** | +4pp | 58% |

The flows persist. The returns are all over the place, and India's edge over EM after a burst is, if anything, *smaller* than usual.

## 7. Data notes and caveats
- **Only 6 cases.** This is a base rate, not a law. 2020 alone (post-Covid liquidity) drives the averages, so look at the medians and the hit rates.
- NSDL "equity" includes primary-market buying (IPOs, QIPs). Part of Nov 2026 may be big issues and index events (the LIC MSCI inclusion). The CDSL split in our active/passive file could check this.
- Sensex instead of Nifty: the free Nifty history starts only in 2007, and the two move almost identically. **Checked 9 Dec (Sai asked):** with Nifty, the 12-month US$ returns after the 6 bursts are +16, −4, +21, +10, −32 and +50% (Sensex: +18, −3, +20, +11, −30, +48). India − EM is +2, −1, +6, −13, −11 and +32pp. The gaps are within 2pp, and it's still 3 of 6 beating EM. Flows don't depend on the index. Conclusion unchanged. Nifty columns are now in the workbook (Monthly_data T–Y, Bursts K–L, Summary rows 12–13). These are price returns, with no dividends, for both India and the EEM fund.
- Before Dec 2003 the rupee is FRED's monthly average, not month-end. It doesn't matter: there are no bursts before 2009.
- The threshold (2×, 6 months) is a choice. At 1.5× two more cases appear (Nov 2017, Aug 2022): flows were positive in 1 of the 2, and the conclusion doesn't change.
- 2019's −30% is the Covid crash, which has nothing to do with the burst. Without it the return picture is better, but India − EM is still only 3 of 5.

## 8. What it means for the outlook
- **Flows: lean towards "it continues".** History says a burst like November's is usually followed by a year of net buying, often above normal. That supports pillar 1's "positioning room is large" view.
- **Returns: the burst is not the signal.** Whether India beats EM in 2027 depends on what drove the buying, not on its size. That points straight to pillar 2 (relative earnings revisions) and the AI trade (X3). In the two bad cases (2017, 2019), money kept coming in but other markets did better.
- **For the hook:** "the year that decides the India story" can't be answered from flows alone. The burst tells us foreigners are willing. Earnings will decide whether they're rewarded.

## 9. Open questions / next
- Was Nov 2026 secondary-market buying or primary and index-driven? Check the CDSL fortnightly split (1–15 Dec page).
- What did the "good" bursts (2009, 2016, 2020) have that the bad ones (2017, 2019) didn't? A first guess is an earnings upgrade cycle and a weak dollar. That is pillar 2's job.
- Track Dec 2026–Feb 2027 flows against the base rate. So far, +$1.7bn to 8 Dec.

## 10. Sai's reaction
*(to fill in)*
