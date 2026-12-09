# Test 01: Who absorbed the 2026 oil shock, and who gets the benefit if crude falls?

*Run 9 Dec 2026. Pillar 4 (crude) → 6 (fiscal), 5 (inflation/RBI), 2 (earnings). Tests cross-link X9. Workbook: [test-01-data.xlsx](test-01-data.xlsx). Each sheet opens with a grey box (what the sheet does) and a yellow row (how each column is calculated). The *Worked_example* sheet does petrol, Oct 2026 by hand, step by step. Blue = typed from source, black = formula. Build script: [build-test-01.py](build-test-01.py).*

## In plain English: what we did, step by step

**The idea.** Every litre of petrol or diesel you buy in Delhi is made of four slices: (1) the cost of the fuel itself, (2) what the oil company keeps, (3) central excise, (4) Delhi's VAT. When the cost of the fuel jumps, someone has to pay. Either the pump price goes up (consumers), the government cuts its tax (the budget), or the oil company eats it (the oil companies). We measured how big each slice was.

**The data (all free, all public):**
- *What the fuel costs:* the international price of petrol and diesel in dollars per barrel, every month (PPAC, the oil ministry's data cell).
- *The exchange rate:* rupees per dollar, every month (FRED, the US Fed's database).
- *The pump price in Delhi:* every day (PPAC).
- *The excise tax per litre,* and the date it changed (PPAC, plus news reports of the 27 March cut).
- *How much fuel India sells,* to turn per-litre numbers into rupees a year (PPAC).

**The steps:**
1. **Put everything in rupees per litre.** Dollar price × exchange rate ÷ 159 (litres in a barrel).
2. **Work out what the oil company gets per litre.** Start with the pump price, remove Delhi's VAT, then remove central excise. What's left goes to the oil company (and the petrol pump dealer).
3. **Pick a "before" point.** Jan–Feb 2026, before the war.
4. **For each month after, compare with "before":**
   - How much did the fuel cost go up? (the total bill)
   - How much did the pump price go up, after VAT? (consumers' share)
   - How much did excise fall? (the government's share, a flat Rs10)
   - Whatever is left over was absorbed by the oil companies.
5. **Run it backwards.** Suppose crude falls to $95, $86, $77, $70, $65 or $60. At today's pump price and today's excise, how much money per litre would be freed up? Multiply by litres sold in a year to get rupees a year. Then ask: is that enough to put the Rs10 excise back? Is anything left over to cut pump prices?

**The conclusion it supports:** consumers paid the least for the shock and will get the least when crude falls. At the $77 crude that 2027 forecasts point to, the money freed up (~Rs1.6tn a year) goes first to the budget (taking back the excise cut) or to the oil companies (recovering losses). Pump prices only come down if crude falls below ~$64.

## The charts (in [charts/](charts/))

| Chart | What it shows | The one-line message |
|---|---|---|
| [chart1-cost-vs-realisation.png](charts/chart1-cost-vs-realisation.png) | Two lines per fuel: what the fuel costs vs what the oil company gets, monthly. The shaded gap is the loss. | "Fuel cost jumped; the pump price barely moved, so the oil companies took the hit." |
| [chart2-who-paid.png](charts/chart2-who-paid.png) | One bar per fuel and period, split into consumers / central govt / oil companies. | "Consumers paid ~10–20%, the budget ~25–35%, oil companies the rest." |
| [chart3-if-crude-falls.png](charts/chart3-if-crude-falls.png) | Money freed up per year at different crude prices, with a line for what restoring the excise needs. | "At $77, the gain isn't even enough to restore the excise, so there's nothing left for consumers." |

*If only one chart goes in the outlook, use chart 3. It's the forward-looking one, and it changes how readers think about "crude falls = good for India".*

---

## Takeaway for chart 3 (draft wording, 9 Dec)
**Headline:** "Cheaper crude in 2027 is a gift to the budget, not to the consumer."
**Caption:** At the ~$77 crude that 2027 forecasts imply, falling oil frees up ~Rs1.6tn a year. That's just short of what the centre gave up by cutting excise in March 2026 (~Rs1.8tn). So the first use of cheaper oil is rebuilding the government's tax take and the oil companies' margins, not lower pump prices, which only fall if crude drops below ~$64.
**So what:** (1) Fiscal: the FY28 budget gets up to ~0.4% of GDP of room from excise, which can fund the pay commission or capex. (2) Inflation and rates: no direct fuel disinflation, so don't count on crude to let the RBI cut. (3) Earnings: any gain shows up in oil marketing companies, not consumer demand.

## 1. Question
When crude jumped in 2026, who paid for it: consumers at the pump, the central government (through an excise cut), or the oil marketing companies (IOC, BPCL, HPCL)? And if crude falls to the 2027 forecasts (~$77), who gets the benefit?

## 2. The claim being tested
**Common view:** "If crude falls in 2027, everything gets better at once: inflation, margins, the fiscal and the rupee." (Our own baseline says this: crude is the master variable.)
**What would prove it wrong:** if the shock was mostly absorbed by the budget and the oil companies, then a fall in crude first goes back to them (excise restored, oil company losses repaid), and consumers and CPI see little of it.

## 3. Data

| Series | Source | Frequency, units | Checked |
|---|---|---|---|
| Indian crude basket | PPAC, International prices | Monthly avg, $/bbl, Apr 2025 to Dec 2026 MTD | 9 Dec, updated 8 Dec |
| Petrol (92RON Singapore), diesel (10ppm Arab Gulf gasoil) | PPAC, International prices | Monthly avg, $/bbl | 9 Dec |
| INR per USD | FRED (EXINUS) | Monthly avg (Nov provisional; Dec uses Nov) | 9 Dec |
| Delhi pump prices of petrol and diesel | PPAC daily metro prices (PDF to 8 Dec) | Daily, Rs/litre | 9 Dec |
| Central excise on petrol and diesel | PPAC excise tariff table (27 Mar 2026); Business Today 27 Mar | Rs/litre, by date | 9 Dec |
| Petrol and diesel sales volumes | PPAC consumption, Apr–Nov FY27 | Thousand tonnes, converted to litres | 9 Dec |

## 4. Why this data
- A litre of fuel at the pump splits cleanly into four parts: **product cost, oil company realisation, central excise and state VAT.** Prices and tax rates are public, so we can see who moved.
- International product prices (not crude alone) are what the oil companies benchmark their costs to. We also run it on crude, which is the right view for an integrated refiner-retailer.
- Delhi is the standard reference city in the price build-up.
- *Better data we don't have:* the companies' actual marketing margins and pricing formula (they use lagged averages and trade-parity prices), and monthly excise collections by product.

## 5. Method
1. Convert $/bbl to Rs/litre: price × INR ÷ 158.987.
2. Oil company realisation before taxes = pump price ÷ (1 + Delhi VAT) − central excise. (This still includes the dealer commission and freight, so only its *change* is used, not its level.)
3. Base = pre-war Jan–Feb 2026 average. For each later period: rise in cost = **consumers' share** (pump price rise, ex-VAT) + **centre's share** (excise cut) + **oil companies' share** (the rest). The extra VAT that states collected is shown separately.
4. Reverse: at $60–95 crude (INR 93, cracks back to pre-war), how much per litre is freed up vs the pre-war position, at today's pump prices and today's excise? Is it enough to restore the Rs10 excise? Is there anything left for a pump price cut?

## 6. Results

**What happened (Rs per litre, vs the pre-war base; fuel-retailing view):**

| | Rise in cost | Consumers | Centre (excise cut) | Oil companies |
|---|---|---|---|---|
| Petrol, Apr–Jun 2026 | 30.6 | 2.9 (9%) | 10.0 (33%) | 17.7 (58%) |
| Petrol, Oct 2026 | 41.9 | 6.2 (15%) | 10.0 (24%) | 25.7 (61%) |
| Diesel, Apr–Jun 2026 | 43.7 | 3.0 (7%) | 10.0 (23%) | 30.8 (70%) |
| Diesel, Oct 2026 | 45.9 | 6.5 (14%) | 10.0 (22%) | 29.4 (64%) |
| Petrol, Dec 2026 MTD | 15.2 | 6.2 | 10.0 | −1.0 |
| Diesel, Dec 2026 MTD | 23.3 | 6.5 | 10.0 | 6.9 |

On the crude-cost view (integrated companies, so refining gains count), the oil companies' share is smaller, ~40–50% at the peak, but the order is the same.

1. **Consumers paid the least.** Pump prices went up once, by ~Rs7.4–7.5 (15–25 May 2026), and haven't moved since. That covered only ~10–20% of the rise in cost.
2. **The centre paid about a quarter to a third** through the Rs10 excise cut on 27 Mar. Our volume maths puts that at **~Rs1.8tn a year**, matching the Rs1.75tn reported at the time.
3. **The oil companies paid the most**, 45–70%. This matches the reported Rs2.19tn of under-recoveries to June.
4. **States came out ahead:** ad valorem VAT on a higher pump price gave Delhi about Rs1.1–1.2 more per litre.
5. **By December the shock has mostly unwound for petrol** (oil companies are back to about their pre-war margin), **but not for diesel** (still ~Rs7/l short).

**The reverse test (if crude falls, cracks back to pre-war, INR 93):**

| Crude $/bbl | Freed up per litre (petrol / diesel) | Rs tn a year | Can the Rs10 excise be fully restored? | Pump price cut possible after that? |
|---|---|---|---|---|
| 95 | −1.8 / −1.6 | −0.3 | No | No |
| 86 | 3.5 / 3.7 | 0.6 | No | No |
| **77** | **8.7 / 8.9** | **1.6** | **Not quite** | **No** |
| 70 | 12.8 / 13.0 | 2.3 | Yes | ~Rs3.4/l |
| 65 | 15.8 / 15.9 | 2.8 | Yes | ~Rs6.9/l |

- **Break-even for full excise restoration with no pump price change: ~$75 crude.**
- **Pump prices only get back to pre-war levels (with excise restored) below ~$64.**

**In one line:** at the $77 that 2027 forecasts point to, the fall in crude is worth ~Rs1.6tn a year, and it goes to the budget or the oil companies, not to consumers.

## 7. Data notes and caveats
- **Level vs change.** Our "realisation" includes dealer commission (~Rs3–4/l) and freight, so we only use changes. We assume those were flat.
- **Our losses look bigger than ICRA's.** ICRA put October under-recoveries at ~Rs9/l on petrol and ~Rs12/l on diesel. Our measure implies more (~Rs14–22/l after dealer commission). The likely reasons: the companies price off lagged, trade-parity benchmarks, and the pre-war margin was itself high. The direction is the same, but treat our per-litre loss as an upper bound.
- **Pre-war margins were fat** (on our measure, ~Rs13–17/l on petrol and ~Rs7–16/l on diesel in FY26, with crude in the $60s). The government may not let them go back that high, which would leave more room for consumers.
- **Cracks matter a lot.** In December the petrol crack is ~zero and the diesel crack is ~$22. The scenarios assume pre-war cracks (petrol ~$7, diesel ~$16).
- **Not counted:** LPG losses (~Rs68k cr to September), export duties on diesel and ATF (a revenue gain for the centre, booked as customs), and other states' VAT rates.
- **A puzzle to check:** news reports say excise collections were down ~21% in Apr–Oct. The rate cut alone implies a bigger fall (~Rs1tn over seven months). We need CGA's monthly excise figures to reconcile this (pillar 6).
- **Timing:** monthly averages miss within-month moves. Mar 2026 carries the old excise rate because the cut came on the 27th.

## 8. What it means for the outlook
- **Pillar 6 (fiscal): crude is a budget lever.** At $75–77 the government can take back almost the full Rs10 excise (~Rs1.6–1.8tn, roughly 0.4% of GDP). That's a large chunk of the 8th Pay Commission cost (Rs2.8–3tn). **The 1 Feb budget's FY28 excise assumption is effectively a crude call.**
- **Pillar 5/7 (inflation and the RBI): don't expect fuel disinflation.** Pump prices are sticky downward until crude is in the low $60s. Lower crude helps CPI only through indirect channels (freight, inputs), so the RBI's path depends less on crude than our baseline implied.
- **Pillar 2 (earnings): the oil companies are a swing factor.** If the government lets them keep the gain to repay losses, it shows up as oil and gas earnings, which already drove 65% of the Q2 beat (X11). That's "low-quality" beat again, not broad earnings.
- **On the hook:** this tempers "falling crude fixes everything". It fixes the budget and the oil companies first. The consumer and the RBI only benefit if crude falls a lot further.
- **Cross-link X9 updated:** confirmed, and it runs in reverse too (4 → 6: crude down = excise restored).

## 9. Open questions / next
- Reconcile the excise collections puzzle with CGA monthly data.
- Has the government ever cut pump prices quickly when crude fell (2015–16, 2022–23)? Last time (2014–16) it raised excise nine times instead. That's a precedent to check.
- Feeds test 02: if pump prices are sticky, the crude-to-deflator link runs through WPI and industry costs, not CPI fuel.

## 10. Sai's reaction
- *9 Dec:* "So crude above 75 means there won't be any reversal of the excise cut, so the centre has to bear the burden. Also this depends on Delhi prices, is that ok?"
  - *Answer:* Mostly right, with one correction. Above ~$75 the reversal is **partial, not zero** (at $77 about Rs8.7 of the Rs10 can come back; at $86 about Rs3.5). And it's a choice, not a rule: the centre could restore the full excise anyway by squeezing oil-company margins (pre-war margins were fat) or raising pump prices. The ~$75 is where it can do so painlessly.
  - *On Delhi:* it's fine for the centre-vs-oil-company split. Excise is the same Rs/litre everywhere, oil companies charge dealers almost the same base price nationally, and the May hikes were similar across cities. What differs by state is VAT, so the consumer's share including VAT, and the states' VAT windfall, would vary. A robustness check across the four metros is possible (they're in the same PPAC table).
