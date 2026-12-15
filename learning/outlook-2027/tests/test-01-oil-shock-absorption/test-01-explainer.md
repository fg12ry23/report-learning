# Test 01, explained from scratch

*15 Dec 2026. A script for walking someone through Test 01 who knows nothing about fuel pricing. Each step has three parts: the idea in plain words, the assumption we make, and where to point in [test-01-data.xlsx](test-01-data.xlsx). Numbers use petrol and October 2026 throughout, so the listener follows one litre from start to finish. Every number has its calculation in [brackets].*

---

## Step 0. The question

In March 2026 crude oil shot up because of the war. Fuel got much more expensive to make. Somebody had to pay for that. There are only three candidates: the person filling up at the pump, the central government (through lower tax), or the oil companies (by keeping less per litre). We want to know who paid how much. Then we run it backwards: if crude falls in 2027, who gets the money back first?

**Workbook:** README sheet, top paragraph.

---

## Step 1. What is inside the price of a litre of petrol

When you pay at the pump in Delhi, that money goes to four places:

1. **The cost of the fuel itself.**
2. **The oil company** (IOC, BPCL, HPCL), which also pays the petrol pump dealer and the freight out of this.
3. **Central excise**, a fixed number of rupees per litre that goes to the central government.
4. **Delhi VAT**, a percentage that goes to the Delhi state government.

Before the war a litre of petrol cost Rs94.77 in Delhi. It splits like this:
- Delhi VAT: Rs15.40 [94.77 − 94.77 ÷ 1.194]
- Central excise: Rs21.90
- Left for the oil company and dealer: Rs57.47 [94.77 ÷ 1.194 − 21.90]
- of which the fuel itself cost about Rs41.90 (step 3 explains this number)

**Assumption:** Delhi stands in for India. Excise and the oil companies' base price are almost the same across the country. Only state VAT differs, and VAT only changes the consumer and state slices, not the centre-vs-oil-company split.

**Workbook:** Monthly_inputs, row 20–21 (Jan and Feb 2026): column F pump price, column H excise. Constants B6 (VAT 19.4%).

---

## Step 2. Getting everything into the same unit

Oil is priced in **dollars per barrel**. Pump prices are in **rupees per litre**. To compare them we convert:

> Rs per litre = $ per barrel × rupees per dollar ÷ 158.987 (litres in one barrel)

Example: in Oct 2026 Indian refiners paid $119.91 a barrel for crude and the rupee was 95.52 to the dollar. One litre of crude cost Rs72.04 [119.91 × 95.52 ÷ 158.987].

**Assumption:** monthly averages are fine. Within-month swings are lost, but the story is about months and quarters.

**Workbook:** Constants B5 (158.987). Monthly_inputs columns B–E (dollar prices, rupee). Monthly_calc columns B–D do the conversion. Click Monthly_calc B29 to see the formula.

---

## Step 3. What does the fuel "cost"? Two answers

This is the step people get confused on, so go slowly.

**Crude** is the raw material. A refinery turns it into petrol and diesel. The extra value a refinery adds is called the **crack** (petrol price minus crude price). Before the war the petrol crack was about $7.3 a barrel [average of (71.43 − 63.08) and (75.28 − 69.01)].

So we can measure "cost" two ways:

- **Product view:** cost = the international price of petrol (Singapore 92 RON) or diesel (Arab Gulf gasoil). This is how Indian fuel is officially benchmarked, and it is what the fuel is worth on the world market. India exports petrol and diesel, so a litre sold cheaply at home is a litre that could have been sold abroad at that price. **Use this view to answer: how much were consumers spared?**
- **Crude view:** cost = the price of crude. IOC, BPCL and HPCL refine most of what they sell. When the crack widens, the refinery side earns more, and that gain lands inside the same company. Measuring against crude nets that gain off. **Use this view to answer: how much cash did the oil companies actually lose?**

Pre-war cost per litre: Rs41.90 on product [average of Jan 40.84 and Feb 42.97], Rs37.73 on crude [average of 36.07 and 39.39]. The gap between them, about Rs4, is the crack.

**Assumptions:** product view: oil companies' cost is the spot international price with no freight or lags (they actually use lagged averages, so our product-view loss is an upper bound). Crude view: the companies refine everything they sell and a barrel of crude makes a barrel of fuel (they actually buy some product and yields are mixed, so it is a lower bound). The truth sits between them.

**Workbook:** README, "Two views of cost" and assumption f. Monthly_calc column B (crude) vs column C (petrol).

---

## Step 4. What did the oil company get per litre?

Start from the pump price and peel off the taxes.

- First take out VAT. VAT is charged as a percentage **on top of** everything else, so you divide, not subtract: price before VAT = pump price ÷ 1.194.
- Then take out excise, which is a flat amount.

> What the oil company got = pump price ÷ (1 + VAT) − excise

Oct 2026: Rs73.63 [102.12 ÷ 1.194 − 11.90]. Pre-war: Rs57.47 [94.77 ÷ 1.194 − 21.90].

**Assumption:** this number still includes the dealer's commission (~Rs3–4) and freight, so its **level** is not a profit. We only use how it **changes**, and assume dealer commission, freight and the VAT rate did not change during 2026.

**Workbook:** Monthly_calc column E (petrol), F (diesel). Constants B6–B7 (VAT).

---

## Step 5. Pick a "before" point

Everything is compared with **January–February 2026**, the last two clean months before the war.

**Assumption:** the pre-war position is a fair "normal". It may not be: pre-war margins were fat, so "back to pre-war" is a generous target for the oil companies.

**Workbook:** the green rows (20 and 21) in Monthly_inputs and Monthly_calc.

---

## Step 6. How big was the bill?

> Rise in cost = cost now − cost before

Oct 2026, petrol: Rs41.89 on product [83.80 − 41.90]. Rs34.31 on crude [72.04 − 37.73].

This is the total extra amount per litre that someone had to pay.

**Workbook:** Worked_example row 7 (column B product, column C crude). Decomposition row 14, columns C and K.

---

## Step 7. What did the consumer pay?

The pump price went up once, by Rs7.35 (from 94.77 to 102.12, in May). But part of that rise went straight to Delhi as extra VAT, because VAT is a percentage. So the consumer's real contribution to the bill is the rise without VAT:

> Consumers paid = pump price rise ÷ (1 + VAT) = Rs6.16 [7.35 ÷ 1.194]

The other Rs1.19 [7.35 − 6.16] is extra VAT for Delhi. Delhi gained from the shock.

**Workbook:** Worked_example rows 8–11. Decomposition column D (consumers) and G (Delhi's extra VAT).

---

## Step 8. What did the central government pay?

On 27 March the centre cut excise by Rs10 a litre (petrol 21.90 to 11.90, diesel 17.80 to 7.80). That Rs10 is money the centre gave up to keep pump prices down.

> Centre paid = excise before − excise now = Rs10.00 [21.90 − 11.90]

Over a year that is about Rs1.78tn [Rs10 × (61bn litres petrol + 117bn litres diesel) ÷ 1000], close to the Rs1.75tn reported at the time.

**Assumption:** March carries the old excise because the cut came on the 27th.

**Workbook:** Worked_example rows 12–14. Decomposition column E. Constants B8–B9 (volumes), B11 (the Rs10).

---

## Step 9. What did the oil companies pay?

Whatever is left. The bill has to be paid by someone, and we've accounted for the other two.

> Oil companies paid = rise in cost − consumers − centre

Oct 2026, petrol: Rs25.74 on product [41.89 − 6.16 − 10.00], Rs18.16 on crude [34.31 − 6.16 − 10.00].

As shares of the bill: consumers 15%, centre 24%, oil companies 61% on product [6.16, 10.00, 25.74 each ÷ 41.89]. On crude: 18%, 29%, 53% [each ÷ 34.31].

**Check to show:** the three always add up to the rise in cost, because the last one is the leftover.

**Workbook:** Worked_example rows 15–18. Decomposition columns F, H–J (product) and N, O–Q (crude).

---

## Step 10. Why the two views differ

Consumers and centre paid the same in both views (steps 7 and 8 don't use the cost at all). Only the oil companies' share changes, and it changes by exactly how much the crack widened since pre-war:

> Gap = product-view loss − crude-view loss = Rs7.58 [25.74 − 18.16] = rise in petrol cost − rise in crude cost [41.89 − 34.31]

That Rs7.58 is the refining gain. In the product view it counts as the retail business's loss. In the crude view it is cancelled by the refinery's gain. On diesel the gap was much bigger (Rs21.2 in Apr–Jun) because diesel cracks blew out more.

**Workbook:** Worked_example row 19. Decomposition column R. Chart 4.

---

## Step 11. Run it backwards: if crude falls, how much money is freed up?

Now the forward question. Suppose crude drops to $77 in 2027 and pump prices and excise stay where they are today. How much better off is the oil company than before the war?

Two pieces:
- **It gets more per litre than pre-war**, because the pump price is higher and excise lower: Rs16.16 more [Dec 73.63 − pre-war 57.47].
- **Its fuel costs more than pre-war**, because $77 is above the pre-war crude price and the rupee is weaker.
  - Product view: Rs7.41 more [(77 + 7.31 crack) × 93 ÷ 158.987 = 49.32, minus pre-war 41.90]
  - Crude view: Rs7.31 more [77 × 93 ÷ 158.987 = 45.04, minus pre-war 37.73]

> Freed up = extra it gets − extra it costs = Rs8.74 product [16.16 − 7.41], Rs8.84 crude [16.16 − 7.31]

**Assumptions:** rupee at 93 to the dollar; pump prices and excise frozen at today's level; in the product view, the crack goes back to its pre-war size.

**Workbook:** Worked_example rows 22–27. Constants B10 (INR 93).

---

## Step 12. Turn per litre into rupees a year

Multiply by how many litres India sells: about 61bn litres of petrol and 117bn of diesel a year (PPAC sales, converted from tonnes).

> At $77: Rs1.58tn a year product [(8.74 × 61 + 8.91 × 117) ÷ 1000], Rs1.61tn crude [(8.84 × 61 + 9.14 × 117) ÷ 1000]

**Workbook:** Scenarios row 14, column D (product) and K (crude). Change A14 to any crude price and the row updates.

---

## Step 13. Who gets the freed-up money first?

The order matters. The first Rs10 a litre is what the centre needs to undo its excise cut (Rs1.78tn a year). Only what is left over can go into a lower pump price.

At $77, freed up is Rs8.7–8.8 on petrol, less than Rs10. So the excise can't even come back fully, and nothing is left for consumers [8.74 − 10 = −1.26].

If something is left (say crude at $70: Rs12.84 freed up on petrol), the pump price could fall by the leftover plus the VAT on it: Rs3.39 [(12.84 − 10) × 1.194].

**Assumption:** the government restores the excise before cutting pump prices. That's a policy choice, not a rule; it is what happened in 2014–16.

**Workbook:** Scenarios columns E–H (product) and L–O (crude).

---

## Step 14. Break-even crude prices

Solve the step 11 formula backwards: at what crude price is freed up exactly Rs10?

- **Full excise back, no pump change:** ~$75 [petrol: (16.16 − 10 + 41.90) × 158.987 ÷ 93 − 7.31 = 74.9 product; (16.16 − 10 + 37.73) × 158.987 ÷ 93 = 75.0 crude]
- **Pump price all the way back to pre-war, with excise restored:** ~$64–65 [petrol: 41.90 × 158.987 ÷ 93 − 7.31 = 64.3 product; 37.73 × 158.987 ÷ 93 = 64.5 crude]. This is the crude price at which fuel costs the same in rupees as before the war.

**Workbook:** Scenarios rows 19–22, column B (product) and C (crude).

---

## Step 15. Why the two views agree going forward but not looking back

Looking back, cracks blew out, so the views differ by the refining gain (step 10). Going forward, the product view assumes cracks return to pre-war. Then the crack is added to both the $77 cost and the pre-war cost, and cancels out. What's left is tiny: the crack × the rupee move [7.31 × (93 − 90.8) ÷ 158.987 ≈ Rs0.1 a litre, ~Rs0.03tn a year].

So the forward conclusion holds either way. The views only split if cracks stay away from pre-war levels.

**Workbook:** Worked_example row 29 (note). Scenarios column P (difference, Rs0.03tn on every row).

---

## Step 16. The conclusion, and what it does not tell you

**What it says:** consumers paid the least for the shock (roughly 10–20%) and will get the least back. At ~$77 crude, the money freed up goes to the budget and the oil companies first. Pump prices only fall if crude goes below ~$64–65. The oil companies' real cash hit was smaller than the market-value view suggests (about 40–50% at the peak on crude vs 60–70% on product).

**What it does not tell you:**
- The companies' actual formula (they use lagged prices), so per-litre losses are bounds, not exact.
- Dealer commission, freight and LPG losses are left out.
- Other states' VAT. Only Delhi is used.
- What the government will choose. The break-evens show what is painless, not what will happen.

---

## Assumption list in one place

| # | Assumption | Where it bites | Workbook |
|---|---|---|---|
| a | Pre-war base = Jan–Feb 2026 average | Every comparison | Green rows 20–21 |
| b | Delhi represents India | Consumer and VAT slices only | README |
| c | Delhi VAT, dealer commission, freight unchanged in 2026 | Step 4 | Constants B6–B7 |
| d | Product view: cost = spot international product price, no lags or freight | Upper bound on loss | README d |
| e | Scenarios: INR 93, pump price and excise frozen, cracks back to pre-war | Steps 11–14 | Constants B10 |
| f | Crude view: PSUs refine all they sell, 1 barrel crude = 1 barrel fuel | Lower bound on loss | README f |
| g | Excise restored before any pump cut | Step 13 | Scenarios E–H, L–O |
| h | Annual volumes: 61bn litres petrol, 117bn diesel | Rs tn figures | Constants B8–B9 |

## Suggested order for showing the workbook

README (the idea and colour code) → Constants (the fixed numbers) → Monthly_inputs (raw data, green pre-war rows) → Monthly_calc (dollars to rupees, what the oil company got) → **Worked_example** (one litre, every step, both views side by side) → Decomposition (same thing for every period and both fuels) → Scenarios (the backwards test) → chart 4 and chart 3.

If the listener only has five minutes, use Worked_example alone. It has every step from 6 to 14 on one sheet.
