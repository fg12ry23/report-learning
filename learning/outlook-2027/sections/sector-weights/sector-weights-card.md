# Sector weights for 2027: draft calls and the reasoning behind them

*14 Dec 2026. For the sector section of the Jan 2027 India outlook. Draft for Sai's review; nothing here is final.*

**Update, 12:30 IST (v3 table).** Sai updated the sheet: index weights, FY16-24 history, FY27-29 growth and the P/E columns. Re-run on the new numbers: **no stance or tilt changed.** Some scores moved (cement now grows 16% a year instead of 3%, metals and energy ex-OMCs look less cheap, discretionary growth slipped below the +3pp line) but every net score stayed on the same side. The P/E and growth columns now agree, and NSE100 and NSE200 now agree on cement. Draft v1 is kept as sector-weights_v1_14dec.xlsx and charts_v1_14dec/; sheet Compare_v1 in the main workbook shows both side by side. Numbers below are v3.

**Correction, 13:00 IST (benchmark).** Sai's NSE100 sheet ([photo](../inputs/nse100-sheet-14dec.jpg)) shows the sector rows are bottom-up (sum of net income; P/E = current market cap / net income, 12M fwd on BF net income, a ~30/70 FY27/FY28 blend). The SectorWts index row's growth (5.0 / 14.5 / 14.7%) and FY27-29 P/Es (21.6 / 18.9 / 16.6) come instead from index BEST EPS. The bottom-up NSE100 is FY27E +12.3%, FY28E +12.3%, FY29E +11.5% (CAGR 11.9%, not 14.6%), P/E 20.7 / 18.4 / 16.5; its 12M fwd 19.0x matches. So the growth and P/E-to-growth checks now use the bottom-up 11.9% and 1.6x. Effect: cement goes from Under to Equal, chemicals from Equal to Over, telecom from Equal to Over; Core IT stays Over but its tilt falls to +0.7, utilities goes to −1.0 and metals to −0.6. The pre-correction workbook is kept as sector-weights_v2_14dec.xlsx. Side point for the earnings section: NSE100 bottom-up FY28 is +12.3% vs +15.2% for NSE200; worth reconciling before both appear in the outlook.

**Files:** [sector-weights.xlsx](sector-weights.xlsx) (README, one sheet per check, Calls, DataChecks, worked example) · [build-sector-weights.py](build-sector-weights.py) · [build-charts-sector-weights.py](build-charts-sector-weights.py) · [charts/](charts/) · photos of Sai's sheet: [v3](../inputs/sectorwts-v3-14dec.jpg) (current), [v2](../inputs/sectorwts-v2-14dec.jpg), [v1](../inputs/sectorwts-v1-14dec.jpg)

## What we test, with what, and why
- **Question.** Sai's SectorWts sheet has this year's NSE100 numbers but last year's Weight Stance and Reco Weight. For each sector: Over, Equal or Under, and by how much?
- **Data.** The sheet itself (NSE100 index weights, consensus EPS growth FY25-29, P/E history and forward). Margins from NSE200 (Test 08, v2), because the NSE100 sheet has none.
- **Why this way.** Last year's rationales were mostly one line each ("no catalyst", "good momentum"). This time each call goes through the same four checks, so the reader can see what drives it and where we overrode the numbers.

## Method (four checks, then judgment)
1. **Growth.** FY27-29 earnings CAGR vs the NSE100 bottom-up (11.9%). +/− at ±3pp.
2. **Valuation.** 12M forward P/E vs the sector's own FY16-24 average, minus the same gap for the index (−17.7%). +/− at ±5pp. Not used where loss years distort the average (banks, telecom, digital, OMCs).
3. **Estimate risk.** − if FY28 growth is 8pp+ above the sector's FY16-24 CAGR, or if consensus needs the FY28 EBITDA margin 1pp+ above FY26. This links the calls to the earnings section: if FY28 gets cut, these are the likeliest places.
4. **Macro fit.** Crude, RBI tightening, rupee, consumers absorbing price hikes, govt capex room. Judgment, one line.

Net score: +1 or more = Over, 0 = Equal, −1 or less = Under. Three overrides, each explained below. Tilts are sized so the Unders (−2.8pp) fund the Overs (+2.8pp); no tilt is more than a third of the sub-sector weight.

## Draft calls

| Sector | Index wt | Last year | 2027 | Reco wt | Scores (G / V / R / M) |
|---|---|---|---|---|---|
| **IT** | 9.4 | Over | **Over** | 9.7 | |
| Core IT | 6.7 | Over | Over | 7.4 | − / + / 0 / + |
| Digital | 2.7 | Over | Under* | 2.3 | (+) / n/a / − / 0 |
| **Energy** | 7.5 | Equal | **Under** | 7.1 | |
| OMCs | 0.7 | Over | Equal* | 0.7 | (+) / n/a / 0 / 0 |
| Ex-OMCs | 6.7 | Under | Under | 6.3 | − / 0 / 0 / − |
| **Financials** | 36.4 | Equal | **Equal** | 36.6 | |
| Banks | 27.5 | Equal | Equal | 27.5 | 0 / n/a / 0 / 0 |
| Real estate | 0.6 | Over | Over | 0.8 | + / + / + / − |
| Other financials | 8.3 | Under | Equal | 8.3 | 0 / 0 / + / − |
| **Staples** | 6.3 | Under | **Over** | 6.9 | 0 / 0 / + / 0 |
| **Industrials** | 9.0 | Over | **Equal*** | 9.0 | + / − / − / 0 |
| **Discretionary** | 9.4 | Under | **Equal** (split) | 9.6 | |
| Autos | 6.8 | Under | Under | 6.4 | + / 0 / − / − |
| Disc. ex-autos | 2.6 | Under/Over | Over | 3.2 | + / + / + / − |
| **Telecom** | 4.2 | Equal | **Over** | 4.6 | + / + / − / 0 |
| **Materials** | 7.8 | Under | **Under** (split) | 7.5 | |
| Cement | 2.6 | Under | Equal | 2.6 | + / − / 0 / 0 |
| Chemicals | 1.7 | Under | Over | 2.0 | + / + / 0 / 0 |
| Metals | 3.5 | Equal | Under | 2.9 | − / 0 / − / 0 |
| **Utilities** | 4.5 | Equal | **Under** | 3.5 | − / − / − / − |
| **Health care** | 5.6 | Over | **Equal** | 5.6 | + / − / − / + |

\* override of the net score. Sector-level calls for discretionary and materials are the sum of their sub-sector calls. Reco weights add to 100.1 because Sai's index weights round to 100.1.

## Sector by sector (numbers first, then the call)
- **Core IT: Over (+0.7).** Slowest growth in the index (5.5% CAGR), but FY28 needs no margin rebound (+0.7pp vs FY26, within our line) and it trades at 17.3x vs 22.8x history, 7pp more de-rated than the market. Rupee weakness helps. In a year we expect FY28 to be cut, this is earnings we can see. Tilt cut from +1.3 after the benchmark correction, to fund chemicals and telecom.
- **Digital: Under (−0.4), override.** FY28 +82% is losses turning to profits at 110x FY28 earnings. We don't count that as growth, which leaves the margin ask (+4pp) as the only signal.
- **OMCs: Equal, override, downgrade from Over.** FY28 +89% is a bounce after FY27 −73%, and FY29 profits are still about half of FY26. The bounce depends on fuel pricing; Test 01 showed the government takes the first slice of a crude fall.
- **Energy ex-OMCs: Under (−0.4).** 0.9% CAGR. 12.4x vs 15.8x, de-rated about as much as the market; lower crude cuts upstream realisations.
- **Banks: Equal.** Growth in line (14.5%), no margin ask, 0.71x the index P/E. But financials carry about a third of FY28 index growth in a tightening year. Hikes cut both ways for banks: floating-rate loans reprice up first, credit growth slows later. No edge either way on a 27% weight.
- **Real estate: Over (+0.2, capped).** 22% CAGR, 22pp more de-rated than the market. Rates are the risk.
- **Other financials: Equal, upgrade.** Growth close to the index (13%), de-rated a little more than the market, and FY28 (+11%) asks less than history. NBFC funding costs rise with hikes. Nets to 0.
- **Staples: Over (+0.6), upgrade from Under.** Consensus has FY28 margins *below* FY26 (−1.2pp), so there is little to downgrade, and the P/E has de-rated in line with the market (36.2x vs 44.1x). Cheaper inputs help if crude falls; the risk is volumes after a year of price hikes.
- **Industrials: Equal, override, downgrade from Over.** Scores net to −1: its premium to the market widened from 1.52x to 1.73x, and FY28 +27% is 11pp above its history. Not Under because the growth is sales-led (sales +16%, margin +0.2pp), so it is less exposed to the margin risk.
- **Autos: Under (−0.4).** FY28 +21% is 9pp above history; rate hikes hit auto loans after a buying cycle helped by tax cuts.
- **Discretionary ex-autos: Over (+0.6).** The second most de-rated group after real estate (57x vs 86x, −33%), and consensus has margins *falling* in FY28. Demand is the risk.
- **Telecom: Over (+0.4), upgrade.** Highest growth (27% CAGR) at the lowest P/E-to-growth (1.0x vs 1.6x for the bottom-up index). Against it, FY28 needs tariff hikes (margin +2pp, growth 20pp above history). Nets to +1.
- **Cement: Equal, upgrade from Under.** Growth above the bottom-up index (16% vs 12% CAGR, FY28 +21%), but at 38x it has barely de-rated (−5% vs its history, against −18% for the market). Nets to 0.
- **Chemicals: Over (+0.3), upgrade from Under.** Growth above the bottom-up index (15% vs 12%), de-rated a little more than the market (5.1pp, just past the line), FY28 asks no more than history. Nets to +2.
- **Metals: Under (−0.6), downgrade.** The low P/E (11x vs 13.8x) sits on peak profits: FY27 +69%, margins the highest in the series, FY28-29 growth near zero.
- **Utilities: Under (−1.0), downgrade.** All four checks negative. 8.4% CAGR; 16% above its own P/E history while the market is 18% below (0.97x the market vs 0.69x); the biggest FY28 margin ask of any sector (+3.1pp); higher rates raise the cost of capital for leveraged capex.
- **Health care: Equal, downgrade from Over.** Last year's laggard trade worked: it now trades at 2.0x the market vs 1.4x historically (1.39x). FY28 +27% is close to three times its 10% history. Growth and rupee for, valuation and estimate risk against. Closest call between Equal and Under (worked example in the workbook).

## What it adds up to
Compared with last year the book moves away from capex and re-rated growth (industrials, health care, utilities) and towards earnings that don't need a margin rebound (core IT, staples, discretionary ex-autos) and cheap growth (telecom, chemicals). Financials stay at index weight. That matches the earnings section's conclusion: pay for visible earnings rather than an assumed recovery.

## Data notes and open points for Sai
1. **NSE100 index row in SectorWts** uses index BEST EPS (growth 5.0 / 14.5 / 14.7%, P/E 21.6 / 18.9 / 16.6), not the bottom-up sum the sector rows use (12.3 / 12.3 / 11.5%, 20.7 / 18.4 / 16.5). The table should show the bottom-up row next to the sectors. It is index-level EPS on a trailing base (rows 30-44 of the sheet), not the sector sum; NSE200 aggregate is +13.8%. Don't quote it.
2. **P/E vs growth columns** now agree in v3, except other financials FY29 (P/Es imply +10%, growth column +15%).
3. **Distorted P/E averages:** banks 44.6x, telecom 73.8x, digital 120.3x (loss or trough years). Not used.
4. **Universes:** NSE100 for weights, growth and P/E; NSE200 only for margins. They now agree on cement FY28 (+21% vs +22%).
5. **Missing:** 2026 sector price performance and estimate revisions. Would sharpen the valuation check (what's priced in). Can come from Bloomberg.

## Sai's reaction
*(to add)*
