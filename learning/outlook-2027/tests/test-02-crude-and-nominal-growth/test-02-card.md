# Test 02: If crude falls, does nominal growth (and so company sales) slow?

*Card written 9 Dec 2026 before any data was pulled; run the same day. Workbook: [test-02-data.xlsx](test-02-data.xlsx) (every sheet explains itself; start with *Worked_example*). Raw pulls in [raw/](raw/). Pillar 5 (macro) → 3 (topline), 2 (earnings), 6 (tax revenue). Follows Test 01.*

---

## Does it still make sense after Test 01? Yes, and Test 01 sharpens it
Test 01 showed that **pump prices hardly move when crude falls**, so lower crude won't show up much in CPI. That leaves a different question. India's GDP deflator (the price part of nominal GDP) tracks **wholesale prices (WPI)** more than CPI, and WPI *does* move with crude: industrial fuels, chemicals, plastics and metals are priced off global markets. So lower crude could still cut nominal GDP growth, through WPI, even while pump prices stay put.

That matters because **company sales, tax revenue and the budget maths all grow with nominal GDP, not real GDP.** The Q2 FY27 numbers were real 7.9% and nominal 12.5%, so ~4.2pp of the nominal number was prices, up from ~2.3pp a year ago. If crude falls, part of that 4.2pp goes away.

## The message, stated precisely (revised 9 Dec after Sai's question)
**Lower crude in FY28 will make the *real* growth headline look good while *nominal* growth (what drives sales, earnings and taxes) slows by ~2.5–3.5pp.**
Why: crude falls → fuel, chemical and metal prices fall (WPI) → companies get fewer rupees for the same output, so nominal growth slows. Real GDP is derived as nominal ÷ deflator, and the deflator falls too, so measured real growth holds up or even looks better. Precedents in our data: FY2015-16 (crude crash) real 8.0% vs nominal 10.5%; FY2025-26 (crude ~$65) real 7.8% vs nominal 8.6%. The reverse is FY27 (crude up): real 7.9%, nominal 12.5% in Q2.

## In plain English: what we did, step by step

**The idea.** Nominal GDP growth = real growth (more stuff made) + price growth (the same stuff costing more). The price part is called the **GDP deflator**. Company sales and tax collections grow with *nominal* GDP. So if crude drives the deflator, falling crude slows sales growth even when the real economy is fine.

**The data (all free):** quarterly GDP, real and nominal, from MOSPI (2013 to Sep 2026); wholesale prices (WPI) and consumer prices (CPI) from MOSPI; Brent crude and the rupee from FRED.

**The steps:**
1. **Work out the deflator** for each quarter: nominal GDP ÷ real GDP. Then its growth vs the same quarter a year earlier.
2. **Does it follow WPI or CPI?** Fit a simple line of each against the deflator, and see which explains more of its ups and downs.
3. **How much does WPI move with crude?** Multiply Brent by the rupee to get crude in rupees, take its growth vs a year earlier, and fit a line against WPI inflation.
4. **Combine:** crude in rupees → deflator. (We also fit this directly; both routes give the same answer, 0.046.)
5. **Apply to FY28:** FY27 crude averages ~$100 (+52% in rupees vs FY26). Work out how much cheaper crude is in FY28 at $95, $86 and $77, and what that does to the deflator, and so to nominal growth.

**The conclusion it supports:** the deflator follows wholesale prices, and wholesale prices follow crude. Because FY27 had a huge crude jump, **FY28 nominal growth slows by ~2.5–3.5pp from crude alone, even if crude stays at $95.** Lower crude helps margins (Test 01, Test 03) but takes the wind out of sales growth.

## The charts (in [charts/](charts/))

| Chart | What it shows | The one-line message |
|---|---|---|
| [chart1-deflator-follows-wpi.png](charts/chart1-deflator-follows-wpi.png) | Deflator growth vs WPI and CPI inflation, quarterly since 2013 | "The economy's price growth follows wholesale prices (explains 58%), not consumer prices (19%)." |
| [chart2-wpi-vs-crude.png](charts/chart2-wpi-vs-crude.png) | Each quarter: crude-in-rupees growth vs WPI inflation | "Every 10% rise in crude in rupees adds ~1.1pp to wholesale inflation (explains 80%)." |
| [chart3-fy28-swing.png](charts/chart3-fy28-swing.png) | Crude's contribution to price growth: FY27 vs FY28 scenarios | "Crude's contribution swings from +2.4pp to between −0.3 and −1.1pp: nominal growth loses 2.6–3.4pp." |

*If only one chart goes in the outlook, use chart 3, with chart 2 as the backup that shows the link is real.*

---

## 1. Question
If crude falls from ~$95 to ~$77 in 2027, how much does the GDP deflator fall, and so how much slower does nominal GDP grow, even if real growth holds?

## 2. The claim being tested
**Common view:** "Lower crude is good for Indian earnings."
**What would prove it wrong (or half-wrong):** if the deflator is strongly linked to crude through WPI, then lower crude cuts nominal growth by 1–2pp. Sales growth for the market slows, so lower crude helps **margins** (pillar 3) but hurts **topline** (pillar 3) and **nominal tax growth** (pillar 6). The net effect on earnings depends on which is bigger.

## 3. Data (planned)

| Series | Source | Frequency | Why |
|---|---|---|---|
| Real and nominal GDP (deflator = nominal ÷ real) | MOSPI eSankhyiki API: 2011-12 base (2011–2025) spliced with the new 2022-23 base (2022–2026) | Quarterly | The thing we want to explain |
| WPI: all commodities, fuel & power, manufactured products | Office of the Economic Adviser (eaindustry.nic.in) | Monthly → quarterly | The channel from crude to the deflator |
| CPI headline (and fuel) | MOSPI | Monthly → quarterly | To show the CPI channel is weaker (Test 01) |
| Indian crude basket ($/bbl) × INR | PPAC (have it), FRED | Monthly → quarterly | The driver |

## 4. Why this data
- The deflator is the cleanest "price" part of nominal GDP. WPI is the bridge from crude to it: it's what businesses pay and charge each other.
- *Limitation:* MOSPI changed the GDP base year to 2022-23. The new series only starts in 2022, so we splice the YoY deflator growth from the old series (to 2022-23) onto the new one. That's standard practice, but it's a judgment call, and we'll say so.
- *Better data we don't have:* an official breakdown of the deflator by component. We infer the link statistically instead.

## 5. Method (simple, step by step)
1. Work out the deflator growth each quarter: (nominal ÷ real) this year vs the same quarter last year.
2. Chart it against WPI inflation and CPI inflation. Which one does it follow?
3. Measure how much WPI inflation moves when crude in rupees moves (simple regression of WPI YoY on crude-in-INR YoY).
4. Combine: crude falls X% → WPI falls Y pp → deflator falls Z pp → nominal GDP growth falls Z pp (holding real growth).
5. Scenarios for FY28: crude $95 / $86 / $77 at INR 93, real growth held at ~7%.

## 6. Results

| Relationship (FY2013-14 to FY2026-27 Q2, 54 quarters) | Slope | R-squared | Plain English |
|---|---|---|---|
| Deflator growth vs WPI inflation | 0.41 | **58%** | The deflator follows wholesale prices |
| Deflator growth vs CPI inflation | 0.72 | 19% | ...much less so consumer prices |
| WPI inflation vs crude-in-rupees growth | 0.113 | **80%** | +10% crude in Rs → +1.1pp WPI |
| Deflator growth vs crude-in-rupees growth (direct) | 0.046 | 45% | +10% crude in Rs → +0.46pp deflator (two-step check: 0.41 × 0.113 = 0.046) |

**FY28 scenarios (INR 93):**

| | FY27 | FY28 at $95 | FY28 at $86 | FY28 at $77 |
|---|---|---|---|---|
| Crude in Rs, change vs previous year | +52% | −6% | −15% | −24% |
| Crude's contribution to deflator growth | +2.4pp | −0.3pp | −0.7pp | −1.1pp |
| **Swing vs FY27** | | **−2.6pp** | **−3.0pp** | **−3.4pp** |
| Model deflator growth (non-crude part 1.2%) | 3.6% | 0.9% | 0.5% | 0.1% |
| Model nominal GDP growth (real 7.5% FY27, 7% FY28) | 11.3% | 8.0% | 7.6% | 7.1% |

- *Reality check:* the model's FY27 deflator (3.6%) is close to the H1 FY27 actuals (2.3% in Q1, 4.2% in Q2).
- **The robust number is the swing (−2.6 to −3.4pp).** The nominal growth levels depend on the "non-crude" deflator, which has been unusually low lately (1.2% on average over the last 8 quarters) and could be higher with CPI above 6%.

## 7. Data notes and caveats
- **Series breaks.** MOSPI moved GDP to a 2022-23 base and WPI to a 2022-23 base in 2026. We splice *growth rates*: old GDP series to FY2022-23, new from FY2023-24; old WPI to FY2023-24, new from FY2024-25. Levels are never mixed.
- **CPI** uses the old 2012 base and stops in Dec 2025 (the new 2024-base series wasn't pulled). It's only used to compare against WPI, so this doesn't affect the scenarios.
- **Brent, not India's crude basket**, is used for history (the free long monthly series). The two move together.
- **Same-quarter lines, no lags.** Crude can feed into prices with a lag of a quarter or two. That would change the timing within FY28, but not the full-year swing much.
- **Association, not proof.** Other things move with crude (global goods prices, metals). The 0.046 is "crude plus what moves with it", which is the right thing for a scenario, but it isn't a pure crude effect.
- **2026 pass-through was weaker at the pump** (Test 01: pump prices held), but WPI still jumped ~10%, so the industrial channel worked as usual.

## 8. What it means for the outlook
- **Pillar 3 (topline vs margin): lower crude is a trade-off, not a free lunch.** It helps margins but takes ~2.5–3.5pp off the nominal growth that sales track. Aggregate sales growth, now running well above nominal GDP (core sales +24% in Q2), would lose a similar 2.5–3.5pp of support.
- **Pillar 2 (earnings): FY28 consensus of 16–18% EPS growth on ~7–8% nominal GDP** needs a lot of margin expansion. So consensus is a crude bet twice over: it needs crude low enough for margins (Test 01, Test 03), but that same fall slows the topline.
- **Pillar 6 (fiscal): the Budget's nominal GDP assumption matters.** Recent budgets have assumed ~10–10.5% nominal growth. If FY28 comes in nearer 8%, tax growth disappoints, unless excise is restored (Test 01 says ~$75 crude allows that). The two tests offset each other partly.
- **Pillar 5 (macro): "8% growth" headlines will be real growth.** Watch nominal: it's what drives earnings and tax, and it's set to slow even in a good year.
- **On the hook:** this is a quiet risk to "2027 decides the India story". Real growth can stay strong while the nominal numbers investors feel (sales, earnings, taxes) slow.

## 9. Open questions / next
- Test 03 should check how much margin expansion has historically followed a crude fall, to see whether it offsets the topline loss.
- Check listed-company sales growth against nominal GDP (RBI listed-company data, also Test 03) to confirm the link to earnings.
- Pull the new CPI (2024 base) to see whether the non-crude deflator is rising with core inflation.

## 10. Sai's reaction
- *9 Dec:* "I'm not clear why falling crude is slowing growth. Nominal growth may increase, but the deflator will also increase, slowing real growth, because real growth is the derived number, right?"
  - *Answer:* Yes, real is derived (nominal ÷ deflator). That's why lower crude *flatters* real growth while nominal slows. Rising deflator + slower real is the rising-crude case (FY27). The card's message was reworded to say "nominal slows, real looks fine" (see top).
