# Test 05: Is 16–18% EPS growth in FY28 a stretch?

*Card written 9 Dec 2026 before the numbers were run (sections 1–5); results added after the run on 9 Dec (sections 6–9). Pillar 2 (earnings and consensus), linked to pillar 5 (nominal GDP). Menu items 2a and 2b, plus profit share of GDP (Sai, 9 Dec).*


**Files:** [test-05-data.xlsx](test-05-data.xlsx) (explained workbook) · [build-test-05.py](build-test-05.py) · [build-charts-test-05.py](build-charts-test-05.py) · [raw/](raw/) · [charts/](charts/)

## Takeaway (one line)
**Yes, it is a stretch. Outside rebounds, 16%+ EPS growth has only happened in the 2003–07 boom (and once, barely, in 2014). And profits are already a record 5.2% of GDP, so FY28 consensus needs them to take an even bigger slice of the economy, for a 7th year running.**

## What we did, step by step (plain English)
1. **EPS from the P/E.** P/E = price ÷ earnings, so earnings = price ÷ P/E. We did this for every December since 1999 using the Nifty 50 and its official P/E.
2. **Growth each year.** We compared each December's EPS with the one before.
3. **Took out the easy years.** A year right after a fall (2010, 2016, 2021) is a rebound and is easy, so we set those aside.
4. **Counted.** How many years reached 16%+? Then only years that followed a normal 10%+ year, which is FY28's position (FY27 is expected at ~14%).
5. **Compared with the economy.** EPS growth against nominal GDP growth, in 5-year blocks.
6. **Profit share.** Nifty 500 total profit ÷ nominal GDP, for the 6 years NSE publishes. Then plain arithmetic: where consensus would take that share by FY28.

## Charts that justify the claim

| Chart | What it shows | Claim it supports |
|---|---|---|
| [chart1-eps-growth-by-year.png](charts/chart1-eps-growth-by-year.png) | Nifty EPS growth each year, 16%+ years in orange, rebounds in grey | 16%+ is rare outside rebounds and the 2003–07 boom. Since 2008, no year after a 10%+ year reached 16%. |
| [chart2-eps-vs-gdp.png](charts/chart2-eps-vs-gdp.png) | EPS growth vs nominal GDP growth, 5-year blocks | Over 26 years EPS grew about as fast as GDP (11.9% vs 11.7%). Beating GDP is the exception (early 2000s, since Covid). |
| [chart3-profit-share-of-gdp.png](charts/chart3-profit-share-of-gdp.png) | Nifty 500 profit as % of GDP, plus FY28 if consensus is right | Profits are at a record 5.2% of GDP; consensus needs ~5.7% by FY28. |

---

## 1. Question
Consensus expects Nifty EPS to grow ~14% in FY27 and **16–18% in FY28**. Three simple checks:
- **(a) Base rate.** Over the last 26 years, how often did Nifty EPS grow 16% or more, and how often when it was *not* just bouncing back from a bad year?
- **(b) EPS vs the economy.** How fast has Nifty EPS grown compared with nominal GDP, and for how long can the gap last?
- **(c) Profit share of GDP.** Where are listed-company profits as a share of GDP today, compared with history, and how did EPS growth behave when that share was high?

## 2. The claim being tested
**Common view:** "FY28 at 16–18% is achievable: profits have outgrown GDP since Covid and the cycle is turning up."
**What would prove it a stretch:** 16%+ growth is rare outside rebound years, and profits are already a record share of GDP, so they would have to grab an even bigger slice of the economy.

## 3. Data (planned)

| Series | Source | Frequency | Why |
|---|---|---|---|
| Nifty 50 P/E at each December end, 1999–2025 | NSE, niftyindices.com historical data (P/E, P/B, dividend yield) | Yearly | P/E = price ÷ trailing EPS, so EPS = level ÷ P/E |
| Nifty 50 closing level, December end | NSE, niftyindices.com historical data | Yearly | The other half of the EPS sum |
| Nominal GDP, FY00–FY26 | MoSPI national accounts via eSankhyiki: 2011-12 base incl. its back series to FY23, 2022-23 base from FY23 (growth used from FY24) | Yearly | What profits are compared with |
| Nifty 500 total profit (PAT), FY00, 05, 10, 15, 20, 26 | NSE "Corporate India's Evolution" (Jul 2026), Table 10 | 6 points | The broad profit pool, for profit share of GDP |
| Published profit-to-GDP ratios | Motilal Oswal (via Business Standard / Business Today) | A few years | Cross-check of our own ratio |

## 4. Why this data
- The P/E route gives a free, official EPS series back to 1999 with no broker data. It is the same EPS the market is priced on.
- Nominal GDP is the right yardstick: profits are in current rupees.
- **Limits:** (i) Nifty's members change, so "Nifty EPS" is not the same companies over time. (ii) NSE moved the P/E from standalone to **consolidated** earnings in 2021, which lifts EPS that year on its own. We flag it. (iii) December trailing EPS covers roughly Oct–Sep, about half a year off the April–March fiscal year. So we compare over 5-year blocks as well as single years. (iv) We have Nifty 500 profits for only 6 years; Motilal's published numbers fill the gaps as a check.

## 5. Method (simple, step by step)
1. **EPS.** For each December: EPS = Nifty level ÷ P/E.
2. **Growth.** EPS growth = this December's EPS ÷ last December's − 1.
3. **Rebound years.** A year counts as a rebound if EPS fell the year before (or the year before that was hit by Covid). These are the easy years.
4. **Base rate (a).** Count the years with growth of 16%+: all years, then excluding rebounds, then only years that came right after a year of 10%+ growth (FY28's set-up, since FY27 is expected at ~14%).
5. **EPS vs GDP (b).** Set EPS growth against nominal GDP growth for the matching fiscal year (Dec 2025 ↔ FY26), and in 5-year blocks.
6. **Profit share (c).** Nifty 500 profit ÷ nominal GDP for the 6 years we have, alongside the published ratios. Then simple arithmetic: what share of GDP FY28 consensus implies. This is arithmetic, not a forecast.

## 6. Results

**a) Base rate: how often did Nifty EPS grow 16%+?** (sheet *Base_rate*)

| Group of years | Years | 16%+ | Hit rate | 14%+ hit rate |
|---|---|---|---|---|
| All years, 2000–2025 | 26 | 6 | 23% | 35% |
| Excluding rebound years | 23 | 5 | 22% | 35% |
| Excluding rebounds and the 2003–07 boom | 18 | 1 (2014, 16.1%) | 6% | 22% |
| **After a 10%+ year (FY28 set-up), all** | 13 | 3 (2004, 05, 07) | 23% | 46% |
| **After a 10%+ year, since 2008** | 9 | **0** | **0%** | 33% |

- The six 16%+ years: 2003, 2004, 2005, 2007 (the boom), 2014 (16.1%, then −5.5% the next year) and 2021 (Covid rebound plus the switch to consolidated earnings).
- Median EPS growth outside rebounds: **7.1%** (6.1% since 2008).
- Near misses: 2022 (15.4%) and 2024 (15.7%). So 14–16% has happened recently; 16–18% has not, outside a boom.

**b) EPS vs the economy** (sheet *EPS_vs_GDP*)

| Block | EPS, % a year | Nominal GDP, % a year | Gap, pp |
|---|---|---|---|
| 1999–2004 | 17.2 | 9.9 | +7.3 |
| 2004–2009 | 10.6 | 14.9 | −4.3 |
| 2009–2014 | 11.8 | 14.4 | −2.6 |
| 2014–2019 | 1.9 | 10.0 | −8.1 |
| 2019–2025 | 17.8 | 9.9 | +7.9 |
| **1999–2025** | **11.9** | **11.7** | **+0.2** |

Over 26 years, Nifty EPS grew no faster than the economy (11.9% vs 11.7%). FY28 at 16–18% with nominal GDP at ~10% means a gap of +6–8pp, the size only seen in the two boom blocks.

**c) Profit share of GDP** (sheet *Profit_share*)

| FY | Nifty 500 profit, ₹ lakh cr | Nominal GDP, ₹ lakh cr | Profit / GDP |
|---|---|---|---|
| FY00 | 0.28 | 19.9 | 1.4% |
| FY05 | 1.14 | 31.9 | 3.6% |
| FY10 | 3.01 | 63.7 | 4.7% |
| FY15 | 4.36 | 124.7 | 3.5% |
| FY20 | 4.91 | 201.0 | 2.4% |
| **FY26** | **17.99** | **345.4** (2022-23 base) | **5.2%** (5.0% on the old base) |

- **Trend vs EPS growth:** while the share rose (FY00–10), EPS grew 13.8% a year vs GDP 12.3%; while it fell (FY10–20), EPS grew only 6.7% vs GDP 12.2%; since FY20 it has risen again and EPS grew 17.8% vs 9.9% (about 14% a year without the 2021 accounting switch). **Fast EPS growth has always come with a rising profit share.**
- **FY28 arithmetic:** profits +14% in FY27 and +17% in FY28, nominal GDP +10% a year → profit share **5.74%** (5.64–5.85% with GDP at 11–9%). That is +0.5pp on top of a record.
- Cross-check: Motilal Oswal puts Nifty 500 profit at 5.2% of GDP in FY26, a record for that index (Business Today, Jun 2026). The FY08 peak of 7.8% is for all listed companies, a wider universe, so it is not a like-for-like ceiling.

## 7. Data notes and caveats
- **Trailing December EPS, not fiscal-year EPS.** Consensus talks in fiscal years; ours runs roughly Oct–Sep. The 5-year blocks remove most of that difference, and the base-rate picture does not depend on it.
- **Membership changes.** Nifty EPS is not the same 50 companies throughout. Nifty 500 total profit grew faster (17.4% a year, NSE) than Nifty EPS (11.9%) because more and bigger companies listed. This is also why the profit share rose from 1.4% in FY00: some of it is "more companies listed", not "companies got more profitable".
- **2021 accounting switch.** NSE moved the P/E to consolidated earnings in April 2021. It sits inside 2021, which we already exclude as a rebound. **Check (Sai, 9 Dec: does the switch matter?):** the base rate is unaffected, because years before 2021 compare standalone with standalone and 2022–25 compare consolidated with consolidated. The profit share uses NSE's total profit, not the P/E, so it is unaffected too. The only thing it bends is multi-year growth across 2021: the 2019–25 EPS figure of 17.8% a year includes the one-off jump. On a clean consolidated basis (Dec 2021 to Dec 2025), EPS grew **12.4% a year vs nominal GDP 10.7%** (FY22–FY26), so EPS beat GDP by under 2pp a year since the rebound. *Size of the switch (NSE data):* on 31 Mar 2021 the P/E fell from 40.43 to 33.20 while the index barely moved, so EPS jumped ~20.5% overnight. Strip that out and 2019–25 EPS growth is ~14% a year, not 17.8%. That makes FY28's +6–8pp ask look even bigger.
- **Sources (redone 9 Dec on primary series, Sai's call).** Nifty P/E and levels: NSE (niftyindices.com), pulled through the browser on Sai's computer; every value matched what we had used, so the EPS results are unchanged. GDP: MoSPI via eSankhyiki; the old 2011-12 base (with its back series) up to FY23 and the new 2022-23 base from FY24, joined as growth rates. That lowers recent GDP a little, so the FY26 profit share is 5.2% (was 5.0%) and the FY28 arithmetic gives ~5.7% (was 5.55%). Nifty 500 profits: NSE, only 6 years published. Published ratios (Motilal Oswal via press) are kept only as a cross-check.
- **Consensus** (~14% FY27, 16–18% FY28) is from secondary reports in the baseline; check against Bloomberg/FactSet at work.

## 8. What it means for the outlook
- **Pillar 2:** FY28 at 16–18% is a boom-year number. History says a normal year after a good year is more like 6–15%. That is a base rate, not a forecast: it says how much has to go right.
- **What would have to go right:** profits keep taking share from the economy for a 7th year. Test 03 already showed margins are at their median (no recovery to bank), so the extra share must come from volume and mix (PSUs, financials, oil), not margin repair.
- **Link to the hook:** if FY28 is cut towards ~12–14%, it is a "normal" year, not a disaster. The question for 2027 is whether the market prices India for a boom (19–20x forward) when the earnings path is ordinary.
- **Cross-links:** pillar 3 (margins, Test 03), pillar 5 (nominal GDP ~10%), pillar 4 (oil and gas profits are a big part of the share: Motilal puts oil and gas at 0.68% of GDP).

## 9. Open questions / next test
- Split the profit share by sector (BFSI, oil and gas, PSUs): how much of the record is cyclical?
- The same base rate for FY27's ~14% after FY26's ~9% (a "re-acceleration" year).
- Compare with consensus at the start of past years: how often was FY+2 consensus of 16%+ actually delivered? (Needs Bloomberg/FactSet, at work.)

## 10. Sai's reaction
*(to add)*
