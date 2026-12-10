# Test 08: What does NSE200 consensus bake in for FY27–29, and who carries it?

*11 Dec 2026. Pillar 2 (earnings and consensus), linked to pillar 3 (topline vs margin) and Test 03. Built for the earnings section of the Jan 2027 outlook. Earnings only, no index targets.*

**Files:** [test-08-data.xlsx](test-08-data.xlsx) (explained workbook, one sheet per step) · [build-test-08.py](build-test-08.py) · [build-charts-test-08.py](build-charts-test-08.py) · [raw/](raw/) · [charts/](charts/)

## Takeaway (one line)
**The 15% FY28 headline hides two stories: a third comes from financials, 2pp from an OMC bounce, and the rest asks the "core" companies to double their profit growth, from +8% in FY26 to +18% and +20%. They get there on decent sales (~12.6%, above GDP), margins back at the top of their range, and lower costs below EBITDA.**

## What we test, with what, and why
- **Question.** Consensus has NSE200 PAT +13.9% (FY27E), +15.3% (FY28E), +12.5% (FY29E). Who carries it, and is it sales, margin or below-EBITDA?
- **Data.** Sai's Bloomberg workbook "Earnings Driver_2026" (NSE200, BEST consensus, consolidated, INR mn): PAT, sales and EBITDA by 21 sub-sectors, FY19–FY29E. Transcribed from photos; every column ties to the file's totals within ±3 (rounding).
- **Why.** Our own evidence (Test 03) is about margins up to Q2 FY27. To say whether consensus is reasonable we first need to know where in consensus the growth sits, so we only argue about the parts that matter.

## Steps (plain English), each with a chart

| Step | What we did | Result | Chart |
|---|---|---|---|
| 1 | Total sales growth vs total profit growth | FY28E profits +15.3% on sales +7.7%; FY29E +12.5% on +8.4% | [chart1](charts/chart1-sales-vs-profit-growth.png) |
| 2 | Points of growth by sector group = group's increase ÷ total base PAT | Financials 5.5pp (36%), OMCs 2.0pp (a bounce after an FY27E crash), core 8.1pp, energy ex-OMCs −0.5pp | [chart2](charts/chart2-who-carries-fy28.png) |
| 3 | PAT growth in three slices: financials, commodities (energy, OMCs, metals), core | Core +7.8% FY26 → +17.7% FY27E → +20.2% FY28E → +15.7% FY29E | [chart3](charts/chart3-profit-growth-by-slice.png) |
| 4 | Sales growth in the same slices | Total sales look weak only because commodity sales fall (−1.2% FY28E); core sales +12.6%, above nominal GDP | [chart4](charts/chart4-sales-growth-by-slice.png) |
| 5 | Core PAT growth = sales × margin effect × below-EBITDA effect | FY28E: sales 12.6% + margin 4.2% + below-EBITDA 2.5% (compounded) = 20.2%. Margins took growth away in FY26 and FY27E | [chart5](charts/chart5-core-profit-bridge.png) |
| 6 | EBITDA margin history vs consensus | Core 20.8% FY28E (median 20.4%, peak 21.9% FY21). Goods-making core 14.9% → 16.0% → 16.4%, back to the FY24–25 high | [chart6](charts/chart6-core-margins.png) |

Worked example in the workbook: Automobiles FY28E, +27.8%, adds 1.3pp.

## What it means for the earnings section
- The debate is about the core, not the headline. Financials (~14% a year) and the OMC bounce are separate checks.
- Consensus doesn't need a record margin. It needs margins to **reverse the FY26–27 dip** and get back to the top of their range, while sales keep growing above GDP and interest/depreciation/tax fall relative to EBITDA.
- Test 03 (RBI, to Q2 FY27) says margins are at their median and costs are outrunning prices, so there is no tailwind yet. It does not make the consensus margin impossible.

## Data notes
- Growth uses Sai's file's convention: END sum (companies with the previous year) ÷ BASE sum (companies with the next year). EBITDA blocks use EBITDA availability, so the Step 5 split is approximate by a few tenths.
- NSE200 is today's membership applied back in time.
- Telecom and digital swing from losses to profits; read their points, not their growth rates.
- Consensus snapshot: early Dec 2026.

## Sai's reaction
*(to add)*
