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

---

## 11. Follow-up (9 Dec): output prices vs input prices (menu item 3b)
*Sai, 9 Dec: "3b, can you add in the relevant test folder?" Card part (a–d) written before the numbers were run; results (e–h) after.*

**a) Question.** Are the prices manufacturers *charge* rising faster or slower than the prices they *pay* for raw materials and fuel? And is the +80bp FY28 margin gain that consensus assumes already showing up in prices?

**b) Why this matters.** Test 03 found margins are at their 12-year median. The wholesale price spread comes out every month, two months before company results, so it is the earliest free read on which way margins are being pushed. This is a description of what prices are doing, not a forecast model.

**c) Data.**

| Series | Source | Frequency | Why |
|---|---|---|---|
| WPI manufactured products index | eSankhyiki (MoSPI) WPI API, major groups. Base 2011-12 (Apr 2012 to Apr 2026, where it ends) and base 2022-23 (Apr 2023 to Oct 2026) | Monthly | What factories charge |
| WPI primary articles and WPI fuel & power index | Same | Monthly | What they pay for raw materials and energy |
| Manufacturing operating margin (~1,800 listed companies) | RBI, already in this test | Quarterly, Jun 2014 to Sep 2026 | The thing the spread should explain |

*Why this data:* WPI is the only free, long, monthly price series split into outputs and inputs. *Limits:* it is a price index for the whole economy, not the costs of listed companies; it leaves out staff costs; the input mix is our choice (below); the new 2022-23 base has a back series from Apr 2023, so it gives growth rates from Apr 2024; we use it from then on, and the 2011-12 base before (that series stops at Apr 2026).

**d) Method.**
1. Take each group's inflation rate (% vs a year ago) for every month; average the months of each quarter.
2. **Input inflation** = primary articles and fuel & power, mixed by their official weights in the WPI basket of the base each month comes from (2011-12 base: 22.62 and 13.15; 2022-23 base: 22.76 and 14.11).
3. **Spread** = manufactured products inflation − input inflation. Positive = selling prices rising faster than costs (margins pushed up). Negative = costs rising faster (margins squeezed).
4. Put the spread next to the change in the RBI margin vs a year earlier, and count what happened to margins in quarters when the spread was deeply negative (−5pp or worse) or clearly positive (+3pp or better).

**e) Results.** Files: sheets *Spread_monthly*, *Spread_quarterly*, *Spread_summary* in [test-03-data.xlsx](test-03-data.xlsx) · [build-test-03b-spread.py](build-test-03b-spread.py) · [build-charts-test-03b.py](build-charts-test-03b.py) · [raw/wpi_groups_monthly_index_esankhyiki.csv](raw/wpi_groups_monthly_index_esankhyiki.csv) (official indices) · [raw/wpi_groups_monthly_yoy.csv](raw/wpi_groups_monthly_yoy.csv) (growth rates)

| Chart | What it shows | Claim it supports |
|---|---|---|
| [chart4-price-spread-vs-margin.png](charts/chart4-price-spread-vs-margin.png) | Quarterly price spread (bars) and margin change vs a year ago (line), FY15 to now | Costs are outrunning selling prices again, as in 2021–22. In 2021–23 that came with margins 2–5pp lower; this time margins have held so far. |
| [chart5-output-vs-input-prices.png](charts/chart5-output-vs-input-prices.png) | Monthly output vs input price inflation since 2019 | Factories are raising prices at ~9–10%, the fastest since 2022, but input costs (~15–18%) are rising faster. |

- **Where we are now:** output prices +9.5% (Oct 2026), inputs ~+18% (fuel +33%, primary +9%). Spread **−6.5pp in Q1 FY27, −5.0pp in Q2 (fuel eased in July) and −8.7pp in October**. The last time it was this negative was 2022 (−18pp at the worst, Q1 FY23).
- **What happened before:** in quarters with a spread of −5pp or worse, margins were lower than a year earlier in 7 of 9 (6 of the 8 before 2026, by ~2.5pp in the 2022 episode). In quarters with a spread of +3pp or better, margins rose or held in 8 of 11.
- **The exceptions matter:** FY26 had a clear tailwind (+3.4 to +5.5pp) and margins did *not* rise (−0.9 to +0.2pp). FY27 so far has a deep squeeze and margins have *not* fallen (−0.1pp). So in the last two years the margin has moved much less than prices did, both ways.

**f) Data notes.** *Redone 9 Dec on the primary series (Sai: "take primary series from eSankhyiki, why rely on random sources").* All WPI data now comes from MoSPI's eSankhyiki API, pulled through the browser on Sai's computer; growth rates are computed from the official indices, with no gaps. The two bases are joined as growth rates, never levels, at Apr 2024 (the first month the new base has a year-ago figure), and each base uses its own official weights. *Second fix (Sai, 9 Dec):* the first redo used the old base until Apr 2026 and the old weights throughout; now the new base and its weights are used wherever they exist. The weights are from OEA's June 2026 release (Annex I) and check out: refitting the headline index from its three groups gives the same weights for both bases. Where the bases overlap they differ a little (Apr 2026 output prices +4.6% old vs +6.7% new). The input mix (63% primary, 37% fuel) is a choice; it is an orange cell on *Spread_monthly* and can be changed. WPI is economy-wide prices, not listed companies' costs, and leaves out staff costs.

**g) What it means for the outlook.**
- **Consensus +80bp in FY28 is not showing in prices.** The spread is moving the wrong way: in every past margin gain in this data (FY16–17, FY21), the spread was clearly positive first. That needs input inflation, mostly fuel, to fall below ~9–10%.
- **It supports I10 (margins aren't depressed) with a twist:** companies are passing costs on (output prices at a 4-year high), which is why margins have held. That also means sales growth is being flattered by price, a pillar 3 point (topline vs margin) and a link to Test 02's nominal-growth story.
- No forecast here: the last two years show margins moving much less than the spread, so the size of any squeeze is unknowable from this.

**h) Sai's reaction:** *(to add)*


## 12. Follow-up 3c (9 Dec 2026): is it just manufacturing? All listed companies

**a) Question.** Sai: does RBI only give manufacturing? No: the same report has Services (non-IT) and IT. Does "margins are at the 12-year median" hold for all listed non-financial companies?

**b) Data and why.** RBI DBIE, "Performance of Listed Non-Government Non-Financial Companies – Sector-wise" (Table 2A), all 50 quarters from Q1 FY15 to Q2 FY27, pulled from RBI directly. Manufacturing and IT were re-pulled and matched our existing file exactly; services ex-IT is new (`raw/rbi_services_nonit_q.csv`). RBI publishes no total, so all companies = M + S + IT (sales and operating profit summed, then divided).

**c) Steps.** (1) Margin = operating profit / sales for each group and the total. (2) Median over 50 quarters. (3) Latest minus median, and where the latest ranks. Sheet *All_companies*; build script `build-test-03c-allcos.py`; chart `build-charts-test-03c.py`.

**d) Results** (Q2 FY27 vs median since FY15):

| Group | Latest | Median | Gap |
|---|---|---|---|
| All companies | 15.7% | 15.9% | −0.2pp |
| Manufacturing | 14.1% | 14.2% | −0.1pp |
| Services ex-IT | 18.5% | 19.6% | −1.1pp (Q1 FY27 was 20.9%) |
| IT | 22.8% | 24.8% | −2.0pp (flat at 21–23% since FY23) |

Chart: [chart6-margins-all-companies.png](charts/chart6-margins-all-companies.png): margins are at their 12-year median across all listed companies; only IT sits clearly below its history.

**e) Data notes.** The company sample changes every quarter (services from ~450 to ~1,000 companies), so levels across years are not strictly like-for-like. Services' share of total sales rose from ~10% to ~16%; services earn higher margins, so the mix alone lifts the total a little. Services ex-IT is volatile: telecom AGR provisions took it to −16% in Q2 FY20.

**f) Meaning.** The kept finding (I10) now holds for the broad market (I22): no depressed margins to recover for FY28. IT is the only group below its history, and that is structural (since FY23), not a cyclical dip.

**g) Sai's reaction:** *(to add)*


## 13. Follow-up 3d (10 Dec 2026): the new official Output PPI and trial Input PPI vs our 3b construction
*Sai, 10 Dec: "What are output producer price index and trial input producer price index introduced recently, add those time series and evaluate if those are more relevant than the construction we did ... rely on official docs only".*

**a) What they are (official docs only).** With the move of WPI to base 2022-23 (2026), the Office of the Economic Adviser (OEA, DPIIT) launched Producer Price Indices (PIB release PRID 2272872; monthly releases e.g. PRID 2323098; files and notes at eaindustry.nic.in/download_data_2223.asp).
- **Output PPI (OPPI):** prices producers *receive* for what they make, at basic prices (no taxes), weighted by the Supply Table of 2022-23. Monthly from Apr 2023. Groups follow the industry code (NIC): manufacturing is 69.94 of 100 and *includes coke & refined petroleum (7.15)*, which WPI puts in "fuel & power".
- **Trial Input PPI (IPPI):** prices manufacturers *pay* for everything they use, at purchaser prices (incl. taxes, transport), weighted by the Use Table of 2022-23. Manufacturing only. OEA: "published on an experimental basis March 2026 onwards to examine the data quality and also receive feedback". Revisions are real (Aug 2026: 104.2 provisional, 105.1 now).
- OEA's stated purpose: having both "gives a better understanding of the price movements of output produced vis-a-vis inputs being used in an industry". WPI runs in parallel for 5 years, then stops.

**b) Data.** `raw/oea_output_ppi_monthly_2223.csv` (OPPI all, agriculture, mining, manufacturing, coke & refined petroleum, electricity; Apr 2023–Oct 2026) and `raw/oea_trial_input_ppi_mfg_monthly_2223.csv` (IPPI manufacturing plus coke, basic metals, food, chemicals; Mar–Oct 2026), from OEA's Nov 2026 files, pulled through the browser on Sai's computer. Sheets *PPI_vs_WPI* and *PPI_worked_example*; script `build-test-03d-ppi.py`; chart `build-charts-test-03d.py`.

**c) Method.** IPPI has only 8 months, so no year-on-year rate yet. Compare the change from Mar to Oct 2026 for both pairs: official (OPPI mfg vs IPPI mfg) and ours (WPI manufactured vs WPI primary + fuel at 2022-23 weights).

**d) Results.** Chart: [chart7-official-ppi-vs-wpi-split.png](charts/chart7-official-ppi-vs-wpi-split.png)

| Mar → Oct 2026 | Output | Input | Spread |
|---|---|---|---|
| Official pair (OPPI mfg / IPPI mfg) | +8.0% | +7.2% | **+0.8pp** |
| Our 3b (WPI mfg / primary + fuel) | +5.3% | +13.6% | **−8.3pp** |
| Official, ex refined petroleum (approx.) | +5.4% | +7.5% | **≈ −2pp** |

- The gap is almost all **refined fuel**: OPPI counts refiners as manufacturers, and their prices rose +34% (92.7 → 124.2). Take them out and OPPI manufacturing (+5.4%) matches WPI manufactured (+5.3%).
- On the input side, IPPI rose half as fast as our composite because factories mostly buy *other factories' output* (steel +6.6%, chemicals +13.5%, food products +8.7%, refined fuel +5.0%), not raw crude and farm goods. Our composite is 37% fuel & power, which rose +24% over the period.
- OPPI manufacturing is +12.9% y/y in Oct 2026 vs WPI manufactured +9.5%; again, the difference is refined petroleum.

**e) Are they more relevant? Verdict.**
- **For the concept, yes.** IPPI is built for exactly our question (what manufacturers pay, weighted by what they actually buy), and the OPPI/IPPI pair is the official output-vs-input comparison. Our 3b input proxy is a choice we made; it overweights raw fuel and ignores intermediate goods.
- **For use today, not yet on its own.** IPPI is trial, revised, 8 months long, and has no year-on-year rate until Mar 2027, so it cannot be tested against RBI margins (our 3b spread can, from 2012). Basic vs purchaser prices also means the pair is not an exact margin measure.
- **What changes:** our −5 to −9pp squeeze likely *overstates* the pressure on the average manufacturer. The official pair says about flat (whole manufacturing) to about −2pp (non-oil manufacturing). So the 3b sign (costs at least keeping pace with prices, no tailwind for +80bp in FY28) holds, but the size of the squeeze shrinks a lot. That fits RBI margins holding flat (−0.1pp) in FY27 so far better than our 3b number did.
- **Plan:** keep 3b as the long-history tool; track the official pair monthly (14th of each month) as the primary read on the current spread; switch to IPPI y/y from Mar 2027.

**f) Data notes.** The ex-refined-petroleum figures remove one group from a fixed-weight index (approximate, assumes IPPI group weights sum to 100). OEA's methodology manual and metadata PDFs could not be read as text in the browser; definitions above are from the PIB releases and the OEA download page.

**g) Sai's reaction:** *(to add)*


## 14. Follow-up 3e (10 Dec 2026): refined fuel moved from input to output
*Sai, 10 Dec: "try it but keep both analyses in the excel the old and the new". The 3b sheets are unchanged; 3e sits next to them.*

**a) Question.** Refiners are manufacturers. If refined fuel (WPI "Mineral oils") is counted as factory output instead of a cost, does the spread still explain RBI margins, and what does it say now?

**b) Data and why.** WPI "Fuel & power" sub-groups from eSankhyiki: Coal, Mineral oils (petrol, diesel, LPG, ATF, naphtha, furnace oil, bitumen…), Electricity; in the 2022-23 base also Crude petroleum & natural gas (in the 2011-12 base crude sits inside primary articles). File `raw/wpi_fuel_subgroups_monthly_esankhyiki.csv`. Weights: 2022-23 from PIB PRID 2272872 (coal 0.741, mineral oils 8.192, electricity 4.463, crude & NG 0.717); 2011-12 coal 2.138, mineral oils 7.950, electricity 3.064 (a refit of the fuel index from its sub-groups gives the same weights for both bases).

**c) Steps.** Output = manufactured + mineral oils; Input = primary + coal + electricity (+ crude & NG in the new base), each at official weights; same splice (Apr 2024), quarters and thresholds as 3b. Sheets *Spread3e_monthly*, *Spread3e_quarterly*, *Spread3e_summary*; script `build-test-03e-refined-fuel.py`; chart `build-charts-test-03e.py`.

**d) Results.** Chart: [chart8-refined-fuel-as-output.png](charts/chart8-refined-fuel-as-output.png)

| | 3b (fuel = input) | 3e (refined fuel = output) |
|---|---|---|
| Spread Q1 / Q2 FY27 / Oct 2026 | −6.5 / −5.0 / −8.7pp | **+6.5 / +4.6 / +3.0pp** |
| Worst of 2022 (Q1 FY23) | −17.8pp | −0.1pp |
| Deep squeeze quarters: margin fell | 7 of 9 | 4 of 12 |
| Tailwind quarters: margin rose/held | 8 of 11 | 7 of 13 |
| Correlation with margin change | 0.51 | 0.00 |

- 3e turns today's squeeze into a tailwind and says 2022 was harmless, when RBI margins fell 2–5pp. It has no link to margins over 12 years.
- **Why it fails:** WPI weights measure what India *produces*, not what factories *buy*. Crude is mostly imported, so it barely appears in WPI (0.7 of 100 in the new base). Once refined fuel moves to output, an oil shock shows up only as higher selling prices and almost not at all as a cost.

**e) What this means (the defence of 3b).** The "right" sector boundary (refiners as manufacturers) gives the wrong answer with WPI weights, because the true external cost (imported crude) is missing. Counting refined fuel as an input is, in effect, our proxy for imported crude reaching factories. That is why 3b tracks margins (0.51) and 3e does not (0.00). So 3b stays, and the defence is now empirical as well as conceptual. The size caveat from 3d stands: the official PPIs say the squeeze on the average manufacturer is smaller (about flat, or −2pp ex-oil), because 3b's fuel share (37%) is higher than factories' real fuel cost share.

**f) Sai's reaction:** *(to add)*


## 15. Follow-up 3f (10 Dec 2026): manufacturing margins without refiners
*Sai, 10 Dec: "see if petroleum products line is there". It is.*

**a) Question.** For refiners oil is a product; for every other manufacturer it is a cost. RBI's manufacturing total includes refiners, so does 3b still track margins once they are taken out?

**b) Data and why.** RBI DBIE, "Performance of Listed Non-Government Non-Financial Companies according to Industry", row *Petroleum Products*: sales (Table 5A) and operating profits to sales (Table 5B), all 50 quarters Q1 FY15 to Q2 FY27 (`raw/rbi_industry_petroleum_q.csv`). The manufacturing totals in this table match the sector-wise file used in 3b exactly in every quarter. Government refiners (IOC, BPCL, HPCL) are not in RBI's non-government sample, so the line is 15–24 private refiners, 10–22% of manufacturing sales (about 12% now).

**c) Steps.** Refiners' profit = sales × margin; ex-refiner margin = (manufacturing profit − refiners' profit) / (manufacturing sales − refiners' sales); change vs a year ago; same 3b test. Sheet *Spread_vs_exRefiners*; script `build-test-03f-ex-refiners.py`; chart [chart4a-price-spread-vs-margin-ex-refiners.png](charts/chart4a-price-spread-vs-margin-ex-refiners.png) (`build-charts-test-03f.py`), the same as chart 4 with the margin line ex-refiners.

**d) Results.**

| | All manufacturing (3b) | Manufacturing ex-refiners |
|---|---|---|
| Deep squeeze quarters: margin fell | 7 of 9 (avg −1.2pp) | **7 of 9** (avg −1.2pp) |
| Tailwind quarters: margin rose/held | 8 of 11 | 7 of 11 |
| Correlation, spread vs margin change | 0.50 | 0.43 |
| Margin, Q2 FY27 vs 12-yr median | 14.1% vs 14.2% | 14.3% vs 14.2% |
| Margin change, Q1 / Q2 FY27 | −0.05 / −0.07pp | −0.13 / −0.25pp |

- 3b's squeeze signal holds ex-refiners: same 7 of 9 hit rate, same average fall. The fit is a little looser (0.43), but still clearly positive.
- Refiners have flattered the FY27 total slightly: without them margins fell a bit more (−0.25pp in Q2). Still small; companies are still passing costs on.
- The kept finding (I10, margins at their 12-year median) holds ex-refiners too.

**e) Meaning for the defence.** 3b now holds up three ways: it tracks margins (0.50), the "correct" refined-fuel-as-output version does not (3e, 0.00), and it still works on manufacturers who buy fuel rather than sell it (3f, 7 of 9). The open caveat is size (3d): the official PPIs say the current squeeze is smaller than 3b shows.

**f) Sai's reaction (10 Dec):** "Yeah lets take this as the outcome from the test." Kept: the 3b spread on manufacturing ex-refiners (chart 4a) is the outcome of 3b–3f. Deep squeezes have come with lower margins (7 of 9 quarters); the spread is negative now and ex-refiner margins are slipping slightly; no price tailwind for the FY28 +80bp. Size caveat from 3d stays.


## 16. Follow-up 3g (11 Dec 2026): the spread and ex-refiner margins by fiscal year
*Sai, 11 Dec: use annual data; quarterly only as a data point.* Sheet *Spread_annual_exRef*; scripts `build-test-03g-annual.py`, `build-charts-test-03g.py`; chart [chart9-annual-spread-vs-margin-ex-refiners.png](charts/chart9-annual-spread-vs-margin-ex-refiners.png).
- Spread = average of the 12 monthly spreads; margin = 4-quarter sums; FY27 = H1 vs H1 FY26.
- Annual data shows the link in the big years only: FY21 (+4.6pp spread, margin +3.0pp) and FY22–23 (−7.3pp then −11.6pp; margins −0.1pp then −3.2pp). In small-spread years margins often move the other way (FY17, FY19, FY26).
- FY27 so far: −6.2pp, the third-widest gap since FY15; ex-refiner margin −0.2pp vs H1 FY26.
- Used as Exhibit 1 in the earnings section draft.
