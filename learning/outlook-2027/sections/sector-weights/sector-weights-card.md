# Sector weights for 2027: draft calls and the reasoning behind them

*14 Dec 2026. For the sector section of the Jan 2027 India outlook. Draft for Sai's review; nothing here is final.*

**Files:** [sector-weights.xlsx](sector-weights.xlsx) (README, one sheet per check, Calls, DataChecks, worked example) · [build-sector-weights.py](build-sector-weights.py) · [build-charts-sector-weights.py](build-charts-sector-weights.py) · [charts/](charts/) · photos of Sai's sheet: [v2](../inputs/sectorwts-v2-14dec.jpg) (updated P/E), [v1](../inputs/sectorwts-v1-14dec.jpg)

## What we test, with what, and why
- **Question.** Sai's SectorWts sheet has this year's NSE100 numbers but last year's Weight Stance and Reco Weight. For each sector: Over, Equal or Under, and by how much?
- **Data.** The sheet itself (NSE100 index weights, consensus EPS growth FY25-29, P/E history and forward). Margins from NSE200 (Test 08, v2), because the NSE100 sheet has none.
- **Why this way.** Last year's rationales were mostly one line each ("no catalyst", "good momentum"). This time each call goes through the same four checks, so the reader can see what drives it and where we overrode the numbers.

## Method (four checks, then judgment)
1. **Growth.** FY27-29 EPS CAGR vs the index (14.6%). +/− at ±3pp.
2. **Valuation.** 12M forward P/E vs the sector's own FY16-24 average, minus the same gap for the index (−17.7%). +/− at ±5pp. Not used where loss years distort the average (banks, telecom, digital, OMCs).
3. **Estimate risk.** − if FY28 growth is 8pp+ above the sector's FY16-24 CAGR, or if consensus needs the FY28 EBITDA margin 1pp+ above FY26. This links the calls to the earnings section: if FY28 gets cut, these are the likeliest places.
4. **Macro fit.** Crude, RBI tightening, rupee, consumers absorbing price hikes, govt capex room. Judgment, one line.

Net score: +1 or more = Over, 0 = Equal, −1 or less = Under. Four overrides, each explained below. Tilts are sized so the Unders (−2.7pp) fund the Overs (+2.7pp); no tilt is more than a third of the sub-sector weight.

## Draft calls

| Sector | Index wt | Last year | 2027 | Reco wt | Scores (G / V / R / M) |
|---|---|---|---|---|---|
| **IT** | 9.4 | Over | **Over** | 10.3 | |
| Core IT | 6.7 | Over | Over | 8.0 | − / + / 0 / + |
| Digital | 2.7 | Over | Under* | 2.3 | (+) / n/a / − / 0 |
| **Energy** | 7.5 | Equal | **Under** | 7.1 | |
| OMCs | 0.7 | Over | Equal* | 0.7 | (+) / n/a / 0 / 0 |
| Ex-OMCs | 6.7 | Under | Under | 6.3 | − / + / 0 / − |
| **Financials** | 36.2 | Equal | **Equal** | 36.4 | |
| Banks | 27.4 | Equal | Equal | 27.4 | 0 / n/a / 0 / 0 |
| Real estate | 0.6 | Over | Over | 0.8 | + / + / + / − |
| Other financials | 8.2 | Under | Equal | 8.2 | − / + / + / − |
| **Staples** | 6.3 | Under | **Over** | 6.9 | 0 / 0 / + / 0 |
| **Industrials** | 9.0 | Over | **Equal*** | 9.0 | + / − / − / 0 |
| **Discretionary** | 9.8 | Under | **Equal** (split) | 10.0 | |
| Autos | 7.2 | Under | Under | 6.8 | + / 0 / − / − |
| Disc. ex-autos | 2.6 | Under/Over | Over | 3.2 | + / + / + / − |
| **Telecom** | 4.2 | Equal | **Equal** | 4.2 | + / 0 / − / 0 |
| **Materials** | 7.7 | Under | **Under** | 7.0 | |
| Cement | 2.6 | Under | Under | 2.3 | − / − / 0 / 0 |
| Chemicals | 1.7 | Under | Equal* | 1.7 | 0 / + / 0 / 0 |
| Metals | 3.5 | Equal | Under | 3.1 | − / + / − / 0 |
| **Utilities** | 4.5 | Equal | **Under** | 3.7 | − / − / − / − |
| **Health care** | 5.5 | Over | **Equal** | 5.5 | + / − / − / + |

\* override of the net score. Reco weights add to 100.1 because Sai's index weights round to 100.1.

## Sector by sector (numbers first, then the call)
- **Core IT: Over (+1.3).** Slowest growth in the index (5.5% CAGR), but FY28 needs no margin rebound (+0.7pp vs FY26, within our line) and it trades at 17.3x vs 23.0x history, 7pp more de-rated than the market. Rupee weakness helps. In a year we expect FY28 to be cut, this is earnings we can see. It is the largest Over, so it funds most of the Unders.
- **Digital: Under (−0.4), override.** FY28 +86% is losses turning to profits at 110x FY28 earnings. We don't count that as growth, which leaves the margin ask (+4pp) as the only signal.
- **OMCs: Equal, override, downgrade from Over.** FY28 +54% is a bounce after FY27 −67%, and FY29 profits are still about half of FY26. The bounce depends on fuel pricing; Test 01 showed the government takes the first slice of a crude fall.
- **Energy ex-OMCs: Under (−0.4).** 0.9% CAGR. Cheap (12.4x vs 16.1x), but lower crude cuts upstream realisations.
- **Banks: Equal.** Growth in line (13.5%), no margin ask, 0.71x the index P/E. But financials carry about a third of FY28 index growth in a tightening year. Hikes cut both ways for banks: floating-rate loans reprice up first, credit growth slows later. No edge either way on a 27% weight.
- **Real estate: Over (+0.2, capped).** 22% CAGR, 20pp more de-rated than the market. Rates are the risk.
- **Other financials: Equal, upgrade.** Growth below the index (11.4%), but cheaper than usual vs the market and FY28 (+8%) asks less than history. NBFC funding costs rise with hikes. Nets to 0.
- **Staples: Over (+0.6), upgrade from Under.** Consensus has FY28 margins *below* FY26 (−1.2pp), so there is little to downgrade, and the P/E has de-rated in line with the market (36.2x vs 44.5x). Cheaper inputs help if crude falls; the risk is volumes after a year of price hikes.
- **Industrials: Equal, override, downgrade from Over.** Scores net to −1: its premium to the market widened from 1.52x to 1.73x, and FY28 +26% is 8pp above its history. Not Under because the growth is sales-led (sales +16%, margin +0.2pp), so it is less exposed to the margin risk.
- **Autos: Under (−0.4).** FY28 +22% is 8pp above history; rate hikes hit auto loans after a buying cycle helped by tax cuts.
- **Discretionary ex-autos: Over (+0.6).** The most de-rated group (57x vs 88x, −35%), and consensus has margins *falling* in FY28. Demand is the risk.
- **Telecom: Equal, no change.** Highest growth (27% CAGR) at the lowest P/E-to-growth (1.0x vs index 1.3x), but FY28 needs tariff hikes (margin +2pp, growth 18pp above history). Nets to 0.
- **Cement: Under (−0.3).** 3% CAGR at 38x, de-rated less than the market.
- **Chemicals: Equal, override, upgrade from Under.** Nets to +1, but the valuation + only just clears the line (5.1pp vs 5pp) and growth is only in line.
- **Metals: Under (−0.4), downgrade.** The low P/E (11x) sits on peak profits: FY27 +71%, margins the highest in the series, FY28-29 growth near zero.
- **Utilities: Under (−0.8), downgrade.** All four checks negative. 8.4% CAGR; one of three sectors above its own P/E history while the market is 18% below (now 0.97x the market vs 0.71x); the biggest FY28 margin ask of any sector (+3.1pp); higher rates raise the cost of capital for leveraged capex.
- **Health care: Equal, downgrade from Over.** Last year's laggard trade worked: it now trades at 2.0x the market vs 1.4x historically. FY28 +27% is more than double its 12% history. Growth and rupee for, valuation and estimate risk against. Closest call between Equal and Under (worked example in the workbook).

## What it adds up to
Compared with last year the book moves away from capex and re-rated growth (industrials, health care, utilities) and towards earnings that don't need a margin rebound (core IT, staples, discretionary ex-autos). Financials stay at index weight. That matches the earnings section's conclusion: pay for visible earnings rather than an assumed recovery.

## Data notes and open points for Sai
1. **NSE100 total row FY27 = 5.0%.** It is index-level EPS on a trailing base (rows 30-44 of the sheet), not the sector sum; NSE200 aggregate is +13.8%. Don't quote it.
2. **P/E vs growth columns disagree** for banks, financials, other financials, industrials, discretionary and autos (sheet DataChecks). E.g. banks: FY27/FY28 P/E implies +28%, growth column says +13%. The calls only use 12M forward P/E and growth, but the published table should be fixed.
3. **Distorted P/E averages:** banks 44.6x, telecom 75.3x, digital 133.6x (loss or trough years). Not used.
4. **Universes:** NSE100 for weights, growth and P/E; NSE200 only for margins. They disagree on cement FY28 (−5% vs +22%).
5. **Missing:** 2026 sector price performance and estimate revisions. Would sharpen the valuation check (what's priced in). Can come from Bloomberg.

## Sai's reaction
*(to add)*
