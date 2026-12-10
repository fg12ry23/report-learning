# Test 04: After past bursts of foreign buying, what usually happened next?

*Card written 9 Dec 2026 before any data was pulled (sections 1–5); run on 9 Dec (sections 6–9). Pillar 1 (India vs EM flows) → the hook. Menu item 1a.*

**Files:** [test-04-data.xlsx](test-04-data.xlsx) (explained workbook; split in sheets *Split_data*, *Split_bursts*; mean + 2σ re-run in *MeanAdj_data*, *MeanAdj_bursts*) · [build-test-04.py](build-test-04.py) · [build-test-04b-split.py](build-test-04b-split.py) · [build-test-04c-mean-adjusted.py](build-test-04c-mean-adjusted.py) · [build-charts-test-04.py](build-charts-test-04.py) · [raw/](raw/) · [charts/](charts/)

---

## Takeaway (one line)
**Past bursts like November's were followed by more foreign buying, but not by better returns. "Foreigners are back" says something about flows in 2027, and almost nothing about whether India beats EM.**
**Follow-up (§11): November was real exchange buying (93% secondary), not an IPO/QIP rush. But on the exchange alone, buying carried on after only 3 of 5 past bursts, so "flows persist" is weaker than it first looked.**
**Re-run (§12, 10 Dec): measuring bursts from the average month instead of from zero, Nov 2026 is even bigger (4.0σ), but Feb 2012 and Mar 2016 drop out. What is left is weaker: India beat EM in 2 of 4, and both bursts that pass on exchange buying alone (2017, 2019) were followed by a year of exchange selling.**

## What we did, step by step (plain English)
1. **Data.** We took NSDL's monthly record of foreign (FPI) buying and selling of Indian shares since 2002, the Nifty 50 (Sensex as a cross-check), the rupee, and an emerging-markets index (the EEM fund). All are free.
2. **Dollars.** We converted flows into dollars so 2009 and 2026 can be compared.
3. **What "unusually big" means.** We compared each month with the usual swing in flows over the 3 years before it. A month counts as a **burst** if it is more than 2× the usual swing **and** the 6 months before were net selling. That is the November 2026 pattern.
4. **Found the bursts.** Six past bursts qualify: May 2009, Feb 2012, Mar 2016, Mar 2017, Mar 2019 and Aug 2020. November 2026 qualifies too, and is the biggest of all (3.7× the usual swing).
5. **What happened next.** For each burst we looked at the next 6 and 12 months: foreign flows, the Nifty in dollars, and Nifty minus EM.
6. **Compared with normal.** We set those against an ordinary 12 months (every month from 2009 to 2025), so we know whether a burst means anything special.

## Charts that justify the claim

| Chart | What it shows | Claim it supports |
|---|---|---|
| [chart1-bursts-since-2005.png](charts/chart1-bursts-since-2005.png) | Every month's buying relative to normal, bursts coloured | Nov 2026 is the biggest buying burst after a selling spell in 20 years. It is unusual, not just big because the market is bigger. |
| [chart2-flows-after-bursts.png](charts/chart2-flows-after-bursts.png) | Foreign flows in the 12 months after each burst vs an ordinary year | Foreigners stayed net buyers after all 6, but only half the time by more than usual. |
| [chart3-returns-after-bursts.png](charts/chart3-returns-after-bursts.png) | Nifty in US$ and Nifty minus EM, 12 months after each burst | Returns were a coin toss: Nifty in US$ from −32% to +50%. India beat EM in 3 of 6, which is no better than a normal year. |
| [chart4-primary-vs-secondary.png](charts/chart4-primary-vs-secondary.png) | Each burst split into exchange buying and new issues | Nov 2026 is 93% exchange buying. Aug 2020 was the IPO/QIP rush (61% primary). |
| [chart5-flows-after-bursts-secondary.png](charts/chart5-flows-after-bursts-secondary.png) | Next-12-month flows, all vs exchange only | On the exchange, buying continued after 3 of 5 bursts. In 2017 and 2019 only new-issue buying kept the total positive. |
| [chart6-old-vs-new-burst-size.png](charts/chart6-old-vs-new-burst-size.png) | Each burst's size on the old yardstick (from zero) and the new one (from the 3-year average) | Feb 2012 and Mar 2016 are no longer bursts; Nov 2026 gets bigger (3.7× → 4.0σ). |
| [chart8-normal-range-band.png](charts/chart8-normal-range-band.png) | Monthly flows in US$ with the normal range shaded (3-year average ± 2 swings), plus zooms on Feb 2012 and Nov 2026 | A burst is a bar that pokes out above the band. Feb 2012 clears the old line but stays inside the band; Nov 2026 clears it by a mile because the band sat low after years of selling. |
| [chart7-after-bursts-mean-adjusted.png](charts/chart7-after-bursts-mean-adjusted.png) | What followed, with the dropped bursts greyed | Feb 2012, the best flow year, drops out; among the 4 left, India beat EM in 2. |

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

| Burst | Flow (US$ bn) | Next 12m flows (US$ bn) | Nifty US$ next 12m | Nifty − EM next 12m |
|---|---|---|---|---|
| May 2009 | 4.3 | +18.0 | +16% | +2pp |
| Feb 2012 | 5.1 | +25.8 | −4% | −1pp |
| Mar 2016 | 3.2 | +8.6 | +21% | +6pp |
| Mar 2017 | 4.8 | +4.0 | +10% | −13pp |
| Mar 2019 | 4.9 | +1.4 | −32% (Covid) | −11pp |
| Aug 2020 | 6.4 | +25.2 | +50% | +32pp |

*Returns are on the Nifty 50 (Sai, 9 Dec: compare with EM on Nifty, not Sensex). Sensex gives the same picture within 2pp.*

**c) Bursts vs an ordinary 12 months (2009–2025):**

| | After a burst (median) | Hit rate | Ordinary 12 months (median) | Hit rate |
|---|---|---|---|---|
| Foreign flows, next 12m | **+$13.3bn** | **6 of 6 positive** | +$8.5bn | 73% |
| Nifty in US$, next 12m | +13% | 4 of 6 | +6% | 65% |
| Nifty − EM, next 12m | +0pp | **3 of 6** | +4pp | 60% |

The flows persist. The returns are all over the place, and India's edge over EM after a burst is, if anything, *smaller* than usual.

## 7. Data notes and caveats
- **Only 6 cases.** This is a base rate, not a law. 2020 alone (post-Covid liquidity) drives the averages, so look at the medians and the hit rates.
- NSDL "equity" includes primary-market buying (IPOs, QIPs). Part of Nov 2026 may be big issues and index events (the LIC MSCI inclusion). The CDSL split in our active/passive file could check this.
- Index: returns vs EM now use the Nifty 50 (Sai, 9 Dec). Sensex is kept in the workbook as a cross-check. **Checked 9 Dec (Sai asked):** with Nifty, the 12-month US$ returns after the 6 bursts are +16, −4, +21, +10, −32 and +50% (Sensex: +18, −3, +20, +11, −30, +48). India − EM is +2, −1, +6, −13, −11 and +32pp. The gaps are within 2pp, and it's still 3 of 6 beating EM. Flows don't depend on the index. Conclusion unchanged. Nifty columns are now in the workbook (Monthly_data T–Y, Bursts K–L, Summary rows 12–13). These are price returns, with no dividends, for both India and the EEM fund.
- Before Dec 2003 the rupee is FRED's monthly average, not month-end. It doesn't matter: there are no bursts before 2009.
- The threshold (2×, 6 months) is a choice. At 1.5× two more cases appear (Nov 2017, Aug 2022): flows were positive in 1 of the 2, and the conclusion doesn't change.
- 2019's −30% is the Covid crash, which has nothing to do with the burst. Without it the return picture is better, but India − EM is still only 3 of 5.

## 8. What it means for the outlook
- **Flows: lean towards "it continues".** History says a burst like November's is usually followed by a year of net buying, often above normal. That supports pillar 1's "positioning room is large" view.
- **Returns: the burst is not the signal.** Whether India beats EM in 2027 depends on what drove the buying, not on its size. That points straight to pillar 2 (relative earnings revisions) and the AI trade (X3). In the two bad cases (2017, 2019), money kept coming in but other markets did better.
- **For the hook:** "the year that decides the India story" can't be answered from flows alone. The burst tells us foreigners are willing. Earnings will decide whether they're rewarded.

## 9. Open questions / next
- ~~Was Nov 2026 secondary-market buying or primary?~~ Answered in §11: secondary. Whether it was index-driven (LIC MSCI inclusion, passive money) is still open: the CDSL 1–15 Dec page and the active/passive file can check it.
- What did the "good" bursts (2009, 2016, 2020) have that the bad ones (2017, 2019) didn't? A first guess is an earnings upgrade cycle and a weak dollar. That is pillar 2's job.
- Track Dec 2026–Feb 2027 flows against the base rate. So far, +$1.7bn to 8 Dec.

## 10. Sai's reaction
*(to fill in)*

---

## 11. Follow-up (9 Dec, Sai asked): was the burst real secondary buying, or an IPO/QIP rush?

*Written before the data was pulled. An extension of Test 04, not a new test: same bursts, one more question.*

**Question.** How much of each burst (Nov 2026 and the 6 past ones) was foreigners buying listed shares on the exchange (secondary), and how much was new paper from IPOs, QIPs, block allotments and similar (primary)? If we strip out the primary part, is each month still a burst, and does the "what came next" picture change?

**Claim being tested.** "November was a broad return of foreign buyers." It would be wrong if most of the money went into a few large issues: then it is supply being absorbed, not demand for the market.

**Data.** NSDL FPI Monitor > Archive (daily trends). For every trading day NSDL splits equity flows into *Stock Exchange* (secondary) and *Primary market & others* (IPOs, QIPs, preferential allotments, and other off-market deals). We sum the days in each month. Pulled for Jun 2009 to 8 Dec 2026.

**Why this data.** It is the same NSDL source as the rest of Test 04, so the two parts add up exactly to the monthly total we already use. It is the only free official split.

**Limits known in advance.** (1) Before late 2009 NSDL does not show the split, so May 2009 may have to be left out. (2) "Primary & others" is wider than IPOs: it can include buybacks/open offers and some off-market transfers. (3) A big secondary block deal (a promoter selling to foreigners on the exchange) counts as secondary even though it is new supply to the market.

**Method.**
1. Add the daily *Stock Exchange* and *Primary* rows for each month (Rs crore and US$ m, as NSDL gives them).
2. Check the two add up to the monthly total in Test 04.
3. For each burst: primary share of the month's buying, and the secondary-only flow as a multiple of the same "usual swing" used before. Still a burst if it is above 2×.
4. Compare with a normal month: what share of buying is usually primary?

### Results (run 9 Dec)

**Data check.** NSDL's daily archive shows the split from **Dec 2009**, so May 2009 is left out. For every month from Dec 2009 to Nov 2026 the two parts add up to the monthly total used in Test 04 (within Rs 5 crore of rounding).

**a) Nov 2026 was exchange buying.**

| | Rs crore | US$ bn | Share |
|---|---|---|---|
| Secondary (stock exchange) | 146,063 | 15.7 | 93% |
| Primary & others | 10,427 | 1.1 | 7% |
| Total | 156,489 | 16.8 | |

The primary share (7%) is *below* a normal buying month (median 16%). On exchange buying alone, November is still **3.5× the usual swing**, still the biggest burst. And the selling before it was worse than the total showed: **−$16.8bn on the exchange in May–Oct**, partly hidden by $5.9bn of primary buying in those months.

**b) Past bursts, split:**

| Burst | Total, US$ bn | Primary share | Exchange only vs usual swing | Still a burst? | Next 12m total, US$ bn | Next 12m exchange only, US$ bn |
|---|---|---|---|---|---|---|
| May 2009 | 4.3 | n/a (no split) | n/a | n/a | +18.0 | n/a |
| Feb 2012 | 5.1 | 2% | 2.4× | Yes | +25.8 | **+21.9** |
| Mar 2016 | 3.2 | 2% | 1.97× | Borderline | +8.6 | **+6.8** |
| Mar 2017 | 4.8 | 5% | 3.0× | Yes | +4.0 | **−3.6** |
| Mar 2019 | 4.9 | −18% | 3.3× | Yes | +1.4 | **−5.6** |
| Aug 2020 | 6.4 | **61%** | **1.0×** | **No** | +25.2 | **+18.7** |
| **Nov 2026** | **16.8** | **7%** | **3.5×** | **Yes** | not yet | not yet |

- **Aug 2020 was the IPO/QIP rush.** 61% primary, mostly the large bank QIPs of that month (e.g. ICICI Bank, Axis Bank). On the exchange it was an ordinary month.
- **2012, 2016, 2017, 2019 were real exchange buying**, like November.
- Testing exchange buying against its own usual swing (not the total's) gives the same answer: only 2017, 2019 and Nov 2026 pass at 2×; 2016 is at 1.99×.

**c) Does "flows persist" survive?** Only partly.

| Next 12 months | After past bursts (5 with a split) | Ordinary 12 months (Dec 2009–Nov 2025) |
|---|---|---|
| Exchange-only flows, median | +$6.8bn | +$3.9bn |
| Exchange-only flows, positive | **3 of 5** | 62% |
| Total flows, positive (Test 04 view) | 5 of 5 | |

After 2017 and 2019, foreigners were **net sellers on the exchange** over the next year. Only new-issue buying kept the total positive. So "6 of 6 stayed buyers" partly reflects foreigners taking up new paper, not buying more of the market.

**Data notes.**
- "Primary & others" is wider than IPOs and QIPs: it includes preferential allotments, open offers/buybacks (2019's negative primary) and some off-market transfers.
- A block deal on the exchange (a promoter or PE selling to foreigners) counts as secondary, even though it is new supply. Part of November's exchange buying may be blocks. NSDL doesn't show this; the exchange bulk/block deal files would.
- Since 2021 primary buying has been positive every year while exchange flows were mostly negative. Foreigners have been buying new paper and selling old: worth remembering when reading any headline FPI number.

**What it changes.**
- **Sai's question:** the November burst is genuine. It is not an IPO/QIP rush.
- **I14 is weakened:** on the exchange, buying carried on after 3 of 5 bursts, not 6 of 6. The flow call for 2027 moves from "it continues" to "more likely than not, but not a given".
- **I15 is unchanged:** returns still depend on earnings. If anything, the two bad-return cases (2017, 2019) are exactly the two where exchange buying reversed, so flows and returns move together. The burst alone doesn't tell you which you'll get.

---

## 12. Re-run (10 Dec, Sai asked): should a burst be "> 2σ" or "> mean + 2σ"?

*An extension of Test 04, not a new test. No new data: built from the same raw files and sheets (Monthly_data, Split_data). The original version is kept unchanged above; the new one sits beside it in sheets MeanAdj_data and MeanAdj_bursts.*

**What we test.** The original test called a month a burst when its buying was more than 2× the usual swing (standard deviation) of the previous 3 years: **flow ÷ swing > 2**. That measures distance from **zero**. Sai's question: should it be distance from **normal** instead, **(flow − average month) ÷ swing > 2**, i.e. above the 3-year mean + 2σ?

**Why it matters.** A burst means "unusual compared with normal", and normal FPI flows are not zero. If foreigners were buying on average in the 3 years before, the old test sets the bar too low (a month looks big only because every month is positive). If they were selling on average, as in 2023–26, it sets the bar too high. Mean + 2σ is the right definition; the old one is a shortcut that works only when the average month is near zero.

**Data.** Same as §6: NSDL monthly FPI equity flows in US$ (Monthly_data F), and the NSDL exchange/primary split (Split_data). Same settings: 2 swings, 36-month look-back, 6 months of net selling before.

**Method, step by step.**
1. For each month, take the 36 months before it. Work out their **average** (new) and their **usual swing**, i.e. standard deviation (as before).
2. New size = (this month's flow − the average) ÷ the swing. New bar in dollars = average + 2 × swing.
3. Burst if the new size is above 2 **and** the 6 months before were net selling (unchanged).
4. Do the same for exchange (secondary) flows alone, against their own average and swing.
5. Compare which months change, then re-do the "what followed" table on the new set.

### Results

**a) Which bursts change.** No new month qualifies. Two drop out:

| Burst | Flow, US$ bn | Average month before, US$ bn | Usual swing, US$ bn | Old size (×) | **New size (σ)** | Still a burst? |
|---|---|---|---|---|---|---|
| May 2009 | 4.3 | +0.3 | 2.0 | 2.15 | 2.01 | Yes, just |
| Feb 2012 | 5.1 | **+1.4** | 2.1 | 2.49 | **1.82** | **No** |
| Mar 2016 | 3.2 | +0.8 | 1.6 | 2.01 | **1.52** | **No** |
| Mar 2017 | 4.8 | +0.7 | 1.5 | 3.12 | 2.69 | Yes |
| Mar 2019 | 4.9 | +0.3 | 1.8 | 2.76 | 2.59 | Yes |
| Aug 2020 | 6.4 | +0.2 | 2.4 | 2.69 | 2.60 | Yes |
| **Nov 2026** | **16.8** | **−1.1** | **4.5** | **3.75** | **4.00** | **Yes, and bigger** |

- **Feb 2012 drops** because 2009–11 was a strong buying period (+$1.4bn in an average month). A $5.1bn month was only $3.8bn above normal.
- **Mar 2016 drops.** It was already borderline (2.01×).
- **Nov 2026 grows.** The average month before was *selling* (−$1.1bn), so November was $18bn above normal: 4.0 swings. The next biggest is 2.7.

**b) Exchange buying alone.** On the new rule only **Mar 2017 (2.6σ), Mar 2019 (3.3σ) and Nov 2026 (3.9σ)** are bursts. Aug 2020 still isn't (1.2σ, the QIP month), and Mar 2016 falls to 1.6σ.

**c) What followed: old set vs new set.**

| Next 12 months | Old set (6 bursts): median | positive | **New set (4): median** | **positive** | Ordinary 12m: median | positive |
|---|---|---|---|---|---|---|
| Foreign flows (all) | +$13.3bn | 6 of 6 | **+$11.0bn** | **4 of 4** | +$8.5bn | 73% |
| Nifty in US$ | +13% | 4 of 6 | +13% | 3 of 4 | +6% | 65% |
| Nifty − EM | +0pp | 3 of 6 | **−5pp** | **2 of 4** | +4pp | 60% |
| Exchange-only flows | +$6.8bn (5 with a split) | 3 of 5 | **−$4.6bn** (2017, 2019) | **0 of 2** | +$3.9bn | 62% |

### Data notes
- **Very few cases.** 4 past bursts on total flows, 2 on exchange flows. Read these as a warning sign, not a rule. May 2009 only just passes (2.01σ); at 2.05σ it would drop too.
- The average and the swing use the same 36 months, so they move together. A different look-back (Assumptions B6) changes both.
- The trailing average is itself pulled up by past bursts. That is intended: a burst should stand out from the recent regime, not from zero.
- Same price-return, US$ basis as §6. Nothing re-downloaded: every number traces back to raw/ through Monthly_data and Split_data.

### What it changes
- **I13 is stronger.** Nov 2026 is the biggest burst on either yardstick, and by a wider margin on the right one (4.0σ vs 2.7σ).
- **I14 is weaker again.** Total flows still stayed positive after all 4 remaining bursts, but the median falls to $11bn (still above the $8.5bn normal), and the cases dropped include the best one (Feb 2012, +$26bn). On the exchange, the only past bursts left (2017, 2019) were both followed by a year of exchange **selling**. "Flows persist" now rests mostly on 2009 and 2020, which were global liquidity waves.
- **I15 is stronger.** After the 4 remaining bursts, India beat EM in 2 of 4, with a median of −5pp, worse than an ordinary year (+4pp, 60%).
- **For the outlook:** the burst says foreigners are willing, but history gives no reason to expect it to carry on by itself. Whether it does depends on what drove it (a global liquidity wave like 2009/2020, or a rotation like 2017/2019). That is a question for pillar 2 and the dollar, not for the flow data.
