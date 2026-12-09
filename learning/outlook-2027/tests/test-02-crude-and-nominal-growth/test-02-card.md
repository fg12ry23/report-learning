# Test 02: If crude falls, does nominal growth (and so company sales) slow?

*Card written 9 Dec 2026, before any data was pulled. Pillar 5 (macro) → 3 (topline), 2 (earnings), 6 (tax revenue). Follows Test 01.*

---

## Does it still make sense after Test 01? Yes, and Test 01 sharpens it
Test 01 showed that **pump prices hardly move when crude falls**, so lower crude won't show up much in CPI. That leaves a different question. India's GDP deflator (the price part of nominal GDP) tracks **wholesale prices (WPI)** more than CPI, and WPI *does* move with crude: industrial fuels, chemicals, plastics and metals are priced off global markets. So lower crude could still cut nominal GDP growth, through WPI, even while pump prices stay put.

That matters because **company sales, tax revenue and the budget maths all grow with nominal GDP, not real GDP.** The Q2 FY27 numbers were real 7.9% and nominal 12.5%, so ~4.2pp of the nominal number was prices, up from ~2.3pp a year ago. If crude falls, part of that 4.2pp goes away.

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
*(after the run)*

## 7. Data notes and caveats
*(after the run)*

## 8. What it means for the outlook
*(after the run)*

## 9. Open questions / next
*(after the run)*

## 10. Sai's reaction
*(to fill in)*
