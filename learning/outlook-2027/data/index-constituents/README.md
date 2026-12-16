# Index constituent data (NSE200, NSE100, Nifty 50)

Raw sums of Revenue, EBITDA and PAT by sub-sector from Sai's Bloomberg file (Nifty.xlsx), kept here so analyses can use the companies actually in each index at the time instead of one fixed set of today's constituents. Units: INR bn (Bloomberg INR mn / 1,000).

## What's here

| Set | Constituents as of | Years | Added | Files |
|---|---|---|---|---|
| Historical constituents | end-Mar 2024, 2025, 2026 | FY23-FY26 in year pairs | 16 Dec 2026 | `historical-constituents.xlsx`, `raw/*_historical_constituents_16dec.csv` |
| Current constituents, history + projections | (to come from Sai) | | | |

## How the historical pairs work

Each pair (e.g. FY24-25) uses the constituents at the end of the later year (Mar-2025). The earlier-year column sums companies whose next-year number is not NA; the later-year column sums companies whose previous-year number is not NA. Growth = later / earlier - 1 is therefore on the same companies.

## Files

- `historical-constituents.xlsx`: README sheet, one sheet per index (Sai's numbers plus formula growth), Checks sheet (our sums vs the photo totals; all within ±3, rounding).
- `raw/historical_constituents_long_16dec.csv`: one row per index / sub-sector / metric / year (best for analysis).
- `raw/<index>_historical_constituents_16dec.csv`: same layout as Sai's sheet.
- `raw/transcribed_historical_constituents.py`: the hand transcription; `build-constituent-sums.py` rebuilds everything from it.
- `raw/screenshots/`: the original photos.

## Data notes

- NSE100 photo has no Total row, so its totals are unchecked.
- Banks and Insurance have no EBITDA, so EBITDA totals are effectively ex-banks and insurance.
- Same-year values differ across pairs (e.g. NSE200 Insurance revenue FY25: 12,101 in FY24-25 vs 2,505 in FY25-26) because the constituent list changed.
