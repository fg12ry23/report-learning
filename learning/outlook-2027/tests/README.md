# Tests folder (Jan 2027 outlook)

*Started 9 Dec 2026. Each analysis we run lives here as one folder. The test card (the .md file) comes first and is written **before** any data is pulled. Results are added only after the run.*

## The rule (Sai, 9 Dec 2026)
Go slowly. Before starting a test, be clear on: **what we want to test, what data we use, why that data, then the results and notes on the data.** One test at a time. Sai reacts before we move to the next one.

## Test card template
1. **Question**: one sentence, and which pillar and cross-link it serves
2. **The claim being tested**: what most people assume, and what would prove it wrong
3. **Data**: each series with source, frequency, units and the date it was checked
4. **Why this data**: why it answers the question, and what better data we don't have
5. **Method**: steps simple enough to redo by hand
6. **Results**: numbers first, then what they say
7. **Data notes and caveats**: anything that could bend the result
8. **What it means for the outlook**: which pillars move, and which way it pushes the hook
9. **Open questions / next test**
10. **Sai's reaction**: in Sai's words

**Conclusions from all tests are collected in [insights-log.md](insights-log.md). One-page summary of the crude chain: [summary-crude-chain.md](summary-crude-chain.md) / [.pdf](summary-crude-chain.pdf).**

## Index

| # | Test | Pillar | Status | Folder |
|---|---|---|---|---|
| 01 | Who absorbed the 2026 oil shock, and who gets the benefit if crude falls? | 4 → 6, 5, 2 | **Done, reviewed by Sai** | [test-01-oil-shock-absorption](test-01-oil-shock-absorption/) |
| 02 | If crude falls, does nominal growth (and so company sales) slow? | 5 → 3, 2, 6 | **Parked by Sai (9 Dec): relevance unclear** | [test-02-crude-and-nominal-growth](test-02-crude-and-nominal-growth/) |
| 03 | Are manufacturing margins low, and what does falling crude do to them? (RBI listed-company data). **Follow-up §11 (3b):** output vs input prices (WPI spread). **§12 (3c):** margins for all listed companies. **§13 (3d):** new official Output PPI and trial Input PPI vs our WPI split. **§14 (3e):** refined fuel moved to output (fails, which defends 3b). **§15 (3f):** margins without refiners (3b still holds) | 3 → 2 | **Done 9 Dec.** Sai: keep only the margin-level finding (chart 1); predictions dropped. 3b added 9 Dec; 3c (all listed companies, §12) added 9 Dec; 3d, 3e, 3f added 10 Dec; Sai kept 3f / chart 4a as the outcome | [test-03-margin-cycle](test-03-margin-cycle/) |
| 04 | After past bursts of foreign buying (like Nov 2026), what usually happened next? (NSDL, Nifty). **Follow-up §11:** primary vs secondary split. **§12:** bursts re-defined as mean + 2σ | 1 → hook | **Done 9 Dec**, split added 9 Dec, mean + 2σ re-run 10 Dec; awaiting Sai's review | [test-04-fpi-buying-bursts](test-04-fpi-buying-bursts/) |
| 05 | Is 16–18% FY28 EPS growth a stretch? Base rate of 16%+ Nifty EPS growth (P/E route), EPS vs nominal GDP, profit share of GDP | 2 → 5, 3 | **Done 9 Dec**; awaiting Sai's review | [test-05-eps-growth-base-rate](test-05-eps-growth-base-rate/) |
| 06 | Who absorbed whom? Mutual fund buying vs FPI selling, SIP growth and stoppage ratio (NSDL, SEBI, AMFI) | 7 → 1 | **Done 9 Dec**; awaiting Sai | [test-06-domestic-vs-foreign-flows](test-06-domestic-vs-foreign-flows/) |
| 07 | Is the Nifty cheap against bonds? Earnings yield minus 10-year G-sec since 1999 (NSE, RBI) | 7 → 1, 2 | **Done 9 Dec**; awaiting Sai | [test-07-equity-risk-premium](test-07-equity-risk-premium/) |
| 08 | What NSE200 consensus bakes in for FY27–29 and who carries it (Bloomberg via Sai) | 2 → 3 | **Done 11 Dec**; awaiting Sai | [test-08-consensus-profit-pool](test-08-consensus-profit-pool/) |

Tests 01 → 02 → 03 are the **crude chain**: together they test the baseline's claim that crude is the master variable for 2027.

---

## Draft cards for the next two (to confirm before running)

**Test 02: Falling crude, nominal growth and sales.**
- *Question:* if crude falls to $77, how much does the GDP deflator fall, and so how much does nominal GDP growth (what company sales track) slow, even if real growth holds?
- *Claim tested:* "lower crude is good news for earnings". It is for margins, but it may slow the topline.
- *Data:* MOSPI quarterly GDP and deflator (real and nominal), WPI and CPI fuel and core (Office of the Economic Adviser, MOSPI), Indian crude basket (PPAC). Test 01's result that pump prices barely move matters here: the CPI channel is weak, so the WPI/deflator channel carries most of it.
- *Method:* regress the quarterly deflator on crude in rupees and core WPI (2012–2026); plug in $77 / $86 / $95.

**Test 03: The long margin cycle.**
- *Question:* is today's "four-year-low" core margin low by long-run standards, and how fast did margins recover after past cost shocks (2008, 2014, 2022)?
- *Claim tested:* consensus assumes +80bp of margin in FY28. Has that happened before at this stage of a cost cycle?
- *Data:* RBI Bulletin, "Performance of private corporate business sector" (quarterly, ~3,000 listed non-financial firms): sales, raw-material cost, staff cost, operating profit.
- *Method:* operating margin series, marked with crude episodes; measure margin change in the 4 quarters after crude peaked.
