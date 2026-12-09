# Test 03: Are manufacturing margins low, and how much do they recover when crude falls?

*Card written 9 Dec 2026 before any data was pulled (sections 1–5); run on 9 Dec (sections 6–9). Pillar 3 (topline vs margin) → Pillar 2 (earnings). Follows Test 01. Test 02 is parked.*

> **Status after Sai's review (9 Dec):** only the margin-level finding (chart 1) is kept. The crude-to-margin predictions (sections 6d–f, charts 2–3) are dropped as not sound.

**Files:** [test-03-data.xlsx](test-03-data.xlsx) (explained workbook) · [build-test-03.py](build-test-03.py) · [build-charts-test-03.py](build-charts-test-03.py) · [raw/rbi_sectorwise_q.csv](raw/rbi_sectorwise_q.csv) · [charts/](charts/)

---

## Takeaway (one line)
**Manufacturing margins aren't depressed, so there is no "recovery" to bank. Consensus +80bp in FY28 only works if crude falls to about $76, and even then only on the generous reading. The bigger risk is nearer: the usual pattern says a ~1.5pp margin hit is due in H2 FY27, but consensus has +36bp.**

## What we did, step by step (plain English)
1. **Data.** RBI publishes quarterly results for every listed private non-financial company (~1,800 manufacturers, ~200 IT firms). We pulled 50 quarters, from Jun 2014 to Sep 2026, from RBI's DBIE database.
2. **Margin.** Margin = operating profit / sales. We also worked out raw materials, staff costs and power as a share of sales.
3. **Like-for-like change.** The set of companies changes a little every quarter. To compare with a year ago, we used RBI's growth rates, which cover the same companies in both years. These rebuild last year's margin for this year's companies.
4. **Where are we?** We compared today's margin with its 12-year history.
5. **Past episodes.** In the 2014 and 2022 crude spikes, how far did margins fall, and how much did they recover 4 and 8 quarters after the low?
6. **Line of best fit.** We plotted margin change against crude-in-rupees change, using the previous quarter's crude because costs reach margins with a delay. The Covid quarters are left out. IT firms are the control group: they buy no oil, so any "crude effect" in IT is really the business cycle.
7. **Apply it.** We used that line to see what it implies for FY27 so far and for FY28 at $95, $86 and $77, then compared with consensus +80bp.

## Charts that justify the claim

| Chart | What it shows | Claim it supports |
|---|---|---|
| [chart1-margin-vs-raw-materials.png](charts/chart1-margin-vs-raw-materials.png) | Margin and raw-material share of sales, 2014–2026 | Raw materials are at a 12-year high share of sales (58.9%), yet the margin is 14.1%, right at its 12-year median (14.2%). Margins aren't low. |
| [chart2-margin-vs-crude.png](charts/chart2-margin-vs-crude.png) | Each quarter: change in crude vs change in margin | Usually +10% crude takes 0.3pp off margins a quarter later. This year crude rose 68% and margins didn't move: an outlier. |
| [chart3-fy28-margin-scenarios.png](charts/chart3-fy28-margin-scenarios.png) | FY28 margin gain at $95 / $86 / $77 vs consensus | +80bp only appears at about $77 on the full link. It's roughly half that if you strip out the business-cycle part. |

---

## 1. Question
Consensus says manufacturing margins are squeezed by input costs and will recover as commodity costs ease. **Are margins actually low? When input costs fell in the past, how much did margins recover, and how fast?** Is the consensus assumption (+36bp in H2 FY27, +80bp in FY28, per Nomura) normal or a stretch?

## 2. The claim being tested
**Consensus view:** "Margins will recover as commodity costs ease, adding to FY28 earnings."
**What would prove it wrong:** margins aren't low by long-run standards, or past recoveries were small or slow, or the link between crude and margins is weak.

## 3. Data (as used)

| Series | Source | Frequency | Why |
|---|---|---|---|
| Listed private non-financial companies, manufacturing and IT: sales, raw materials, staff, power & fuel, operating profit, and like-for-like growth of each | RBI DBIE "Performance of Listed Non-Government Non-Financial Companies – Sector-wise", Table 2A. 25 report runs, Jun 2014 to Sep 2026 | Quarterly | About 1,800 manufacturers with the same definitions every quarter, independent of any broker's universe |
| Crude in rupees (Brent × INR) | FRED (same files as Test 02) | Monthly → quarterly | The driver of input costs |

## 4. Why this data
- RBI covers nearly all listed manufacturers with the same definitions since 2014, which is better than one broker's universe. Its growth rates are like-for-like.
- Manufacturing is where crude bites, because raw materials are 50–60% of sales. IT is the control group because it buys almost nothing crude-linked.
- *Limitation:* the history starts in mid-2014, so it covers the 2014–16 crash and the 2022 spike but not 2008. Margin *levels* use whichever companies reported that quarter. *Changes* are like-for-like.

## 5. Method
As in the step-by-step above. The base case uses crude from 1 quarter earlier, which gave the best fit (R² 53% vs 21% for the same quarter). The Covid quarters (Apr 2020 to Sep 2021) are excluded.

## 6. Results

**a) Margins are not low.** The manufacturing margin in Q2 FY27 is **14.1%**, against a 12-year median of **14.2%** (range 10.8–18.0%). It ranks 23rd of 50 quarters. Like-for-like, it is **+0.1pp** vs a year ago.

**b) Costs did rise. Margins held anyway.** Raw materials are **58.9% of sales, the highest in 12 years** (up from 55.4% a year ago). The offset came from other costs falling as a share of sales: sales grew 25% (prices passed on), while staff costs grew only 12%. Staff/sales fell from 5.8% to 5.2%. So companies passed costs on to customers.

**c) Past recoveries started from a low.**

| Episode | Margin at low | Low vs median | +4 qtrs | +8 qtrs |
|---|---|---|---|---|
| 2014 crude crash (low Q3 FY15) | 10.8% | −3.4pp | +1.8pp | +3.4pp |
| 2022 spike (low Q2 FY23) | 12.0% | −2.2pp | +2.5pp | +2.0pp |
| Today (Q2 FY27) | 14.1% | −0.1pp | – | – |

Both recoveries were margins **returning to normal (~14%)** from 2–3pp below. Today there is no gap to close.

**d) Sensitivity (line of best fit).**

| | pp of margin per +10% crude in Rs | R² |
|---|---|---|
| Manufacturing, crude 1 qtr earlier (**base**) | **−0.32** | 53% |
| Manufacturing, same quarter | −0.21 | 21% |
| IT (control), crude 1 qtr earlier | −0.16 | 21% |
| Manufacturing minus IT ("pure oil-cost" effect) | −0.16 | – |
| Raw-material share of sales, same quarter | +0.75pp | 80% |

Crude clearly reaches costs: the raw-material share moves tightly with it. Only part of that reaches margins. About half of the margin link also shows up in IT, which has no oil costs, so it is the business cycle rather than oil.

**e) FY27 so far vs the line.** Crude in rupees was up 68% yoy in Q1 FY27, so the line said Q2 margins should fall about **2.0pp**. They rose **0.1pp**. For Q3 FY27 (crude +53% in Q2), the line says about **−1.5pp**, against consensus **+36bp for H2 FY27**.

**f) FY28 scenarios** (FY27 crude ≈ $100 at INR ~94. FY28 at INR 93):

| FY28 crude | Crude in Rs vs FY27 | Margin gain, full link | Margin gain, oil-cost only | Consensus |
|---|---|---|---|---|
| $95 | −6% | +20bp | +10bp | +80bp |
| $86 | −15% | +49bp | +24bp | +80bp |
| $77 | −24% | +78bp | +39bp | +80bp |

Break-even for +80bp: **Brent ≈ $76** on the full link, **≈ $51** on the oil-cost-only link.

## 7. Data notes and caveats
- Our raw-material share (58.9%) is slightly below RBI's own ratio in Table 2B (59.5%), probably because of a stock-change adjustment. It doesn't change any conclusion.
- "Manufacturing" includes refiners and metals, whose sales swing with commodity prices. A higher sales base mechanically lowers margin %. That is part of why margin % held while absolute profits rose 26%.
- The line leaves out the intercept (+0.2pp a year average drift when crude is flat). Adding it lifts each FY28 scenario by ~20bp, so $86 becomes ~+70bp. That's still short of +80bp.
- These are associations, not proof. Only two big episodes exist in the data, so the episode table is illustrative.
- The base case uses a 1-quarter delay. If the delay this time is longer (inventory, hedges, contracts), the FY27 hit is still coming. If firms passed costs through, it may never come.

## 8. What it means for the outlook
- **Reframe the margin debate.** The question isn't "how much do margins recover". They haven't fallen. It's whether companies can **keep** today's prices when crude falls. History says they partly give it back: falling crude lowers sales prices too.
- **Near-term risk to H2 FY27 numbers.** If the usual delay holds, Q3/Q4 FY27 manufacturing margins face about −1.5pp, against consensus +36bp. That's a concrete thing to watch in the Feb 2027 results season.
- **FY28 +80bp is a crude call in disguise.** It needs Brent in the mid-$70s on generous assumptions. Combined with Test 01 (below ~$75 the government, not consumers or companies, keeps the windfall), the FY28 earnings bridge leans on a crude assumption that also decides the excise question.
- Pillar 2 link: if consensus FY28 EPS growth relies on ~80bp of margin, it relies on crude ≤$77. Make that explicit in the earnings scenarios (S1–S5).

## 9. Open questions / next
- Split manufacturing by industry (RBI Table 3, industry-wise) to see who passed costs through. Refiners, metals, autos and FMCG likely differ a lot.
- Check H2 FY27 when RBI publishes Q3 (around Mar 2027). Score the prediction: line says −1.5pp, consensus +36bp.
- Gross-margin view: does the BSE/NSE aggregate (ex-financials, ex-oil) tell the same story?

**Predictions to score:** (P-T03a) Q3 FY27 like-for-like manufacturing margin change is below 0 (line: −1.5pp). (P-T03b) Consensus FY28 margin assumption is cut by mid-2027 unless Brent averages under $80.

## 10. Sai's reaction
**9 Dec 2026:** "Not seeing the use of tests 2 and 3. Maybe the margin-at-what-level chart, but the predictions are not sound."
**Outcome:** keep result (a) and chart 1 (margins at their 12-year median while raw materials are at a 12-year high share of sales, I10). The sensitivity, FY27 check and FY28 scenarios (results d–f, charts 2–3, I11–I12) are dropped.
