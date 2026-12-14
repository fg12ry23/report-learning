# Sector weights for 2027: proposed calls and the reasoning behind them

*14 Dec 2026, revised 13:45 IST. For the sector section of the Jan 2027 India outlook. Proposals for Sai to push back on; nothing here is final. The stance and weight columns in Sai's SectorWts sheet are last year's (Jan 2026) calls and are used only as the "last year" comparison.*

**Files:** [sector-weights.xlsx](sector-weights.xlsx) (README, Inputs, one sheet per check, Calls, DataChecks, Worked_example, Compare_v1) · [build-sector-weights.py](build-sector-weights.py) · [build-charts-sector-weights.py](build-charts-sector-weights.py) · [charts/](charts/) · photos: [SectorWts v3](../inputs/sectorwts-v3-14dec.jpg), [NSE100 sheet](../inputs/nse100-sheet-14dec.jpg), earlier [v2](../inputs/sectorwts-v2-14dec.jpg), [v1](../inputs/sectorwts-v1-14dec.jpg)

## The idea in plain terms
Each sector has a weight in the NSE100. Over = hold more than that, Under = less, Equal = the same. Reco weight = index weight + a small tilt; tilts add to zero. For each sector we ask whether it should do better or worse than the market in 2027, using four checks on numbers in Sai's sheet.

## The four checks
1. **Growth.** Two-year profit growth, FY27-29 (CAGR), vs the market measured the same way: NSE100 bottom-up (sum of sector net income) 11.9%. + if 3pp or more above, − if 3pp or more below.
2. **Valuation.** Today's price on FY27 profit (current-year P/E) vs the sector's own FY16-24 average, compared with the same gap for the market (bottom-up 20.7x vs 23.1x, −10.4%). + if 5pp or more cheaper than the market's gap, − if 5pp or more dearer. Like for like: each FY16-24 P/E is the March price on that same year's profit. Not used where loss years distort the average (banks, telecom, digital, OMCs); telecom uses 12M fwd P/E ÷ growth vs the market's 1.6x.
3. **Estimate risk.** − if FY28 growth is 8pp+ above the sector's FY16-24 growth, or if consensus needs the FY28 EBITDA margin 1pp+ above FY26 (NSE200, the only margin data). + if neither and margins are flat or lower. Ties the calls to the earnings section: if FY28 gets cut, it is likeliest here.
4. **Macro.** Crude, RBI hikes, rupee, consumers paying for price hikes, govt capex room. Judgment, one line each.

Each check scores +1, 0 or −1; the total sets the stance (positive Over, zero Equal, negative Under). Overrides are stated. Tilt size: −0.4pp for a net −1, −0.6pp for −2, −1.0pp for utilities (−4). The Unders add to −3.0pp; the Overs share +3.0pp. No tilt is more than a third of the sub-sector's weight.

## Proposed calls

| Sector | Index wt | Last year | 2027 | Tilt, pp | Reco wt | Scores (G / V / R / M) | Net |
|---|---|---|---|---|---|---|---|
| **IT** | 9.4 | Over | **Over** | +0.2 | 9.6 | − / 0 / + / + | +1 |
| Core IT | 6.7 | Over | Over | +0.6 | 7.3 | − / + / 0 / + | +1 |
| Digital Services | 2.7 | Over | Under | -0.4 | 2.3 | + / n/a / − / 0 | +0 |
| **Energy** | 7.5 | Equal | **Under** | -0.4 | 7.1 | − / 0 / + / − | -1 |
| OMCs | 0.7 | Over | Equal | +0.0 | 0.7 | + / n/a / 0 / 0 | +1 |
| Ex-OMCs | 6.7 | Under | Under | -0.4 | 6.3 | − / + / 0 / − | -1 |
| **Financials** | 36.4 | Equal | **Equal** | +0.5 | 36.9 | 0 / n/a / 0 / 0 | +0 |
| Banks | 27.5 | Equal | Equal | +0.0 | 27.5 | 0 / n/a / 0 / 0 | +0 |
| Real Estate | 0.6 | Over | Over | +0.2 | 0.8 | + / + / + / − | +2 |
| Other financials | 8.3 | Under | Over | +0.3 | 8.6 | 0 / + / + / − | +1 |
| **Consumer Staples** | 6.3 | Under | **Over** | +0.6 | 6.9 | 0 / 0 / + / 0 | +1 |
| **Industrials** | 9 | Over | **Equal** | +0.0 | 9.0 | + / − / − / 0 | -1 |
| **Consumer Discretionary** | 9.4 | Under | **Equal** | +0.0 | 9.4 | + / 0 / 0 / − | +0 |
| Autos | 6.8 | Under | Under | -0.6 | 6.2 | + / − / − / − | -2 |
| Discretionary ex-autos (incl. durables) | 2.6 | Under / Over | Over | +0.6 | 3.2 | + / + / + / − | +2 |
| **Media/Telecom** | 4.2 | Equal | **Over** | +0.4 | 4.6 | + / + / − / 0 | +1 |
| **Materials** | 7.8 | Under | **Under** | -0.3 | 7.5 | − / + / − / 0 | -1 |
| Cement | 2.6 | Under | Equal | +0.0 | 2.6 | + / − / 0 / 0 | +0 |
| Chemicals | 1.7 | Under | Over | +0.3 | 2.0 | + / 0 / 0 / 0 | +1 |
| Metals | 3.5 | Equal | Under | -0.6 | 2.9 | − / + / − / 0 | -1 |
| **Utilities** | 4.5 | Equal | **Under** | -1.0 | 3.5 | − / − / − / − | -4 |
| **Health Care** | 5.6 | Over | **Equal** | +0.0 | 5.6 | + / − / − / + | +0 |

Reco weights add to 100.1 because the index weights round to 100.1. Sector rows are the sum of their sub-sectors.

## Sector by sector
- **Core IT: Over (+0.6).** Slowest growth (5.5% CAGR), but FY28 needs no margin rebound and it has de-rated more than the market (18.0x FY27 vs 22.8x history, −21% vs the market's −10%). Rupee weakness helps. Visible earnings in a year we expect FY28 to be cut.
- **Digital: Under (−0.4), override.** FY28 +82% is losses turning to profits at 110x FY28. We don't count that as growth, which leaves the +4pp margin ask.
- **OMCs: Equal, override, from Over.** FY28 +89% is a bounce after FY27 −73%; it depends on fuel pricing (Test 01: the government takes the first slice of a crude fall).
- **Energy ex-OMCs: Under (−0.4).** 0.9% CAGR. Cheap (12.1x vs 15.8x) but lower crude hurts upstream.
- **Banks: Equal.** Growth in line (14.5%), no margin ask, 0.72x the market's P/E. But financials carry about a third of FY28 growth in a tightening year. Hikes cut both ways: floating-rate loans reprice up first, credit slows later.
- **Real estate: Over (+0.2, capped).** 22% CAGR, cheaper than usual vs the market. Rates are the risk.
- **Other financials: Over (+0.3), from Under.** Growth slightly above the market (13%), de-rated more than the market (15.4x vs 18.4x, −16%), FY28 (+11%) asks less than history. Against: NBFC funding costs rise with hikes.
- **Staples: Over (+0.6), from Under.** Consensus has FY28 margins below FY26, so little to downgrade; valuation in line with the market's de-rating (39.7x vs 44.1x, −10%).
- **Industrials: Equal, override, from Over.** Scores net to −1: dearer than its history while the market is cheaper (39.3x FY27 vs 35.2x; 1.90x the market vs 1.52x), FY28 +27% is 11pp above history. Not Under because growth is sales-led (margin +0.2pp).
- **Autos: Under (−0.6).** Barely de-rated (31.3x vs 32.3x), FY28 +21% is 9pp above history and needs margins up; rate hikes hit auto loans after a tax-cut buying cycle.
- **Discretionary ex-autos: Over (+0.6).** 17.5% CAGR, de-rated well beyond the market (63.7x vs 85.5x), consensus has margins falling in FY28. Demand is the risk.
- **Telecom: Over (+0.4), from Equal.** Highest growth (27% CAGR) at the lowest P/E-to-growth (1.0x vs 1.6x). Against: FY28 needs tariff hikes (margin +2pp).
- **Cement: Equal, from Under.** Growth above the market (16%) but dearer than its own history (44.0x vs 40.5x) while the market is 10% below.
- **Chemicals: Over (+0.3), from Under.** Growth above the market (15%), valuation in its usual place, FY28 asks no more than history.
- **Metals: Under (−0.6), from Equal.** Scores −1, sized like −2: the "cheap" score is a low P/E (11.2x) on peak profits (FY27 +69%, record margin); FY28-29 growth near zero.
- **Utilities: Under (−1.0), from Equal.** All four negative: 8.4% CAGR, 20% above its own P/E history while the market is 10% below, the biggest FY28 margin ask (+3.1pp), and hikes raise the cost of capital for leveraged capex.
- **Health care: Equal, from Over.** Fast growth (21% CAGR) and rupee help, but it is now 42% above its own P/E history (45.6x vs 32.1x) and FY28 +27% is nearly three times its 10% history. Closest call between Equal and Under.

## What changed today, and why (versions kept side by side)
1. **v1 (morning table):** first draft. Workbook sector-weights_v1_14dec.xlsx, charts_v1_14dec/.
2. **v2 (12:30 table):** Sai's updated numbers. No call changed. sector-weights_v2_14dec.xlsx.
3. **v3 (benchmark fix):** the SectorWts index row uses index BEST EPS (growth 5.0 / 14.5 / 14.7%), while sector rows are sums of company net income. Same basis for the market: 12.3 / 12.3 / 11.5% (CAGR 11.9%). Cement to Equal, chemicals and telecom to Over. sector-weights_v3_14dec.xlsx.
4. **v4 (P/E fix, Sai's point):** the FY16-24 average is a trailing-type multiple (March price on that year's profit), so comparing it with a 12M forward P/E flatters fast growers. Now today's price on FY27 profit. Other financials to Over; autos sized −0.6; Core IT tilt +0.6. This file.

## Data notes and open points
1. The SectorWts NSE100 row should show the bottom-up numbers next to the sectors (growth 12.3 / 12.3 / 11.5%, P/E 20.7 / 18.4 / 16.5x).
2. We assume the FY16-24 average P/E is the average of each year's March market cap ÷ that year's net income (as in the NSE100 sheet's FY2016A column). If it is computed differently, Check 2 needs redoing.
3. NSE100 bottom-up FY28 is +12.3%, NSE200 +15.2%: reconcile before both appear in the outlook.
4. P/E averages distorted by loss years: banks 44.6x, telecom 73.8x, digital 120.3x. Not used.
5. Missing: 2026 sector returns and estimate revisions (Bloomberg).

## Sai's reaction
*(to add)*
