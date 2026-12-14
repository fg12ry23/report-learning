# Sector weights for 2027: how the calls are made (v5, company level)

*Draft, 14 Dec 2026. These are proposals for Sai to push back on. Workbook: `sector-weights.xlsx`. Charts: `charts/chart1-4`. Earlier versions are kept as `sector-weights_v1..v4_14dec.xlsx` and `sector-weights-card_v4_14dec.md`.*

## What we are deciding

The NSE100 gives each sector a weight. Banks are 27.5% of the index, utilities 4.5%. For each of the 17 sub-sector rows in Sai's SectorWts sheet, we decide whether to hold more than the index (Over), the same (Equal) or less (Under), and by how much. Reco weight is the index weight plus a tilt. The tilts add to zero, because every point we add somewhere has to come out of somewhere else.

## Where the numbers come from

Everything starts from the 99 companies in Sai's Earnings Driver_2027 sheet. We map each company to one of the 17 rows and add up profit and market cap. The sums match Sai's NSE100 sector totals exactly, once Tata Motors PV (Incld = 0) is left out.

Growth for each year uses only the companies that have a number in both years. That matters. IRFC has no FY29 forecast, and leaving it in would cut other financials' FY29 growth from 15.4% to 9.9%.

## The four checks

Each check gives a sector +1, 0 or -1.

**Growth.** Does profit grow faster than the market from FY27 to FY29? The market grows 12.3% a year. A sector scores +1 if it is 3pp or more above that and -1 if 3pp or more below.

We test it twice: on full profits, and on profits times free float, which is how the index actually holds the stocks. The two can differ a lot. ONGC is 30% of energy profit but only 6% of its weight. LIC is 35% of other financials' profit but 5% of its weight. The score counts only if both agree.

That is why autos, cement and chemicals score 0 on growth. They are more than 3pp above the market on full profits. On free-float profits, where the market grows 13.9%, they are within 3pp.

**Valuation.** Has the sector de-rated more or less than the market, against its own history? We use today's market cap on FY27 profit (the year ending March 2027) against the sector's FY16-24 average P/E. Both are price on that year's profit, so they are like for like.

The market is 10% below its history. A sector scores +1 if it is 5pp or more further below than that, and -1 if 5pp or more above. We also run the same test against FY24-26 history from the company data, and the score counts only if both windows agree. For banks, telecom, digital and OMCs, loss years distort the FY16-24 average, so FY24-26 is used there.

**Estimate risk.** Does FY28 ask for more than the sector has shown? It scores -1 if either of these holds:

- FY28 growth is 8pp or more above the sector's FY16-24 growth.
- Consensus needs the FY28 EBITDA margin more than 1pp above FY26.

It scores +1 if neither holds and the margin is flat or lower. Our earnings section expects FY28 numbers to come down, and they should come down where they ask the most.

**Macro.** Does our 2027 view help or hurt? We set five views:

- The RBI keeps hiking.
- The rupee stays weak.
- Crude eases.
- Consumers push back after the price hikes.
- Government capex is constrained. There is no view on this yet.

Each sector gets a +1, 0 or -1 exposure to each view, with a reason, and its score is the sign of the total.

## Company factors

Some sector numbers are really about one company. Eternal is 91% of digital's profit growth, DLF 69% of real estate's and UltraTech 60% of cement's (chart 3). Four rules handle these cases:

- **One-name test.** If the growth score changes when we remove the company that adds the most profit, the score doesn't count. This catches digital and real estate.
- **Base effect.** If FY27 profit is more than 30% below the FY24-26 average, growth, P/E and the FY28 test mean nothing, so they score 0. This catches OMCs, whose FY27 profit is 65% below.
- **Peak.** If FY27 profit jumped more than 50% and growth then falls below the market, a low P/E is a peak-profit P/E and doesn't count as cheap. This catches metals, which jump 69% and then grow 2.5% and 5.8%.
- **Ramp.** If the P/E is above 80x, a growth +1 doesn't count, because it reflects losses turning into profits rather than a trend. Only digital trips it.

These rules replace the three judgment overrides in v4 (digital, OMCs, industrials) and the hand-sizing of metals. No overrides are used now.

## From score to weight

The net score is the sum of the four checks. +1 or more means Over, -1 or less means Under, and 0 means Equal.

The tilt depends on the size of the net score: 0.4pp for a net of 1, 0.6pp for 2, and 1.0pp for 3 or 4. No tilt can be bigger than a third of the sector's weight, which matters for real estate. The Unders came to 3.9pp against 3.2pp of Overs, so the Unders are scaled down to match.

## The calls (chart 1 scorecard, chart 4 tilts)

| | Stance | Tilt, pp | Last year |
|---|---|---|---|
| Discretionary ex-autos | Over | +0.6 | Under / Over |
| Core IT | Over | +0.4 | Over |
| Other financials | Over | +0.4 | Under |
| Staples | Over | +0.4 | Under |
| Telecom | Over | +0.4 | Equal |
| Cement | Over | +0.4 | Under |
| Chemicals | Over | +0.4 | Under |
| Real estate | Over | +0.2 | Over |
| Banks | Equal | 0 | Equal |
| Industrials | Equal | 0 | Over |
| Health care | Equal | 0 | Over |
| OMCs | Equal | 0 | Over |
| Ex-OMCs | Under | -0.3 | Under |
| Metals | Under | -0.5 | Equal |
| Digital | Under | -0.7 | Over |
| Utilities | Under | -0.8 | Equal |
| Autos | Under | -0.9 | Under |

The Calls sheet gives the reason for each call, with the numbers behind it. The For_SectorWts sheet has the calls in the row order of Sai's sheet, ready to paste in.

## How robust the calls are (Sensitivity sheet)

We changed one parameter at a time and recalculated the whole workbook. The crude view matters most:

- **No view on crude:** ex-OMCs, staples, cement and chemicals all go to Equal.
- **Crude stays high:** ex-OMCs flips to Over, and cement and chemicals flip to Under.

Four other settings each move a stance:

- **Government capex constrained:** industrials go to Under and cement to Equal.
- **Banks and other financials fail the margin test** (they have no EBITDA): banks go to Under and other financials to Equal.
- **Valuation on the FY16-24 window alone:** industrials go to Under and cement to Equal.
- **Rupee view removed:** core IT goes to Equal and health care to Under.

The growth threshold, the free-float rule, the one-name rule and the tilt sizes change how big the tilts are, but no stance.

## For Sai to decide

- The government capex view, once pillar 6 is done.
- The crude view.
- Whether the FY16-24 average P/E is the March market cap on that year's profit. The valuation check assumes it is.

## What is not here

The data has no 2026 sector price moves and no estimate revisions. It has no margin data for lenders. The margins come from NSE200 and are mapped onto NSE100 rows.
