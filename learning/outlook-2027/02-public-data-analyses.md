# Analyses we can run with free public data (no Bloomberg)

*9 Dec 2026. A menu, not a plan: Sai picks, we run them one at a time. Starred (★) = best ratio of simplicity to differentiated insight. Source checks were done on 9 Dec (✓ = opened and saw current data; ~ = site opens but needs the browser or a manual download; ? = not confirmed).*

**Rule for every analysis:** it must answer the pillar's question, and the result has to be able to go either way. If we already know the answer, skip it.

---

## Pillar 1: India vs EM flows

| # | Analysis | What it shows | Source | Why it could be differentiated |
|---|---|---|---|---|
| 1a ★ | **"What happened after past buying bursts?"** Find every month where FPIs bought far above normal after 6+ months of selling (like Nov 2026). Track the next 6 and 12 months of flows and Nifty in USD. | Whether Nov 2026 is a trade or a turn, as a base rate | NSDL monthly FPI, 2002 to now ✓ (Nov 2026 +₹1.56tn equity; Dec +₹0.16tn to 8 Dec). Nifty from niftyindices ✓, INR from FRED ✓ | Everyone says "record buying". Nobody shows what usually follows it. |
| 1b | **Primary vs secondary split** of FPI equity flows, monthly | Whether the buying is conviction in the market (secondary) or IPOs and block deals (primary) | NSDL daily, "stock exchange" vs "primary and others" ✓ | Headline flow numbers mix the two; a heavy 2027 IPO pipeline makes this matter |
| 1c | **Where returning money goes:** sector share of FPI holdings now vs Sep 2024 peak | Which sectors are most under-owned, so would get the inflow | CDSL fortnightly ~ (works via the desktop browser; already used for the Nov test) | Extends the Nov active/passive test we already built |

*Out for today:* the P/E premium vs growth-gap scatter (needs IBES history). A partial stand-in is 7b below.

## Pillar 2: Earnings and consensus

| # | Analysis | What it shows | Source | Why it could be differentiated |
|---|---|---|---|---|
| 2a ★ | **Base rate for 16–18% EPS growth.** Back out Nifty trailing EPS (index level ÷ P/E) since 1999, then count how often it grew 16%+ outside rebound years | Whether FY28 consensus is a normal year or a stretch | niftyindices P/E history ✓ (free download, also by sector index) | Puts a number on "high bar" without needing consensus data |
| 2b | **EPS growth vs nominal GDP gap** over time | Whether profits can keep outgrowing the economy, or are already a high share of it | 2a's EPS series + MOSPI nominal GDP ~ (eSankhyiki portal opens) | Simple, and ties pillar 2 to pillar 5 |

## Pillar 3: Topline vs margin

| # | Analysis | What it shows | Source | Why it could be differentiated |
|---|---|---|---|---|
| 3a ★ | **Long margin cycle from RBI's listed-company data.** Sales growth, raw-material cost growth and operating margin for ~3,000 listed non-financial firms, quarterly, 10+ years | Where today's "four-year-low" margin sits in the full cycle, and how fast margins recovered after past cost shocks (2008, 2014, 2022) | RBI Bulletin, "Performance of private corporate business sector" ✓ (Nov 2026 bulletin is live) | Independent of broker "core" definitions; longer history than broker data |
| 3b | **Output price vs input price spread.** WPI manufactured products vs WPI fuel and primary inputs | A leading signal for margin direction before results come out | Office of the Economic Adviser WPI ✓ (latest Sep 2026) | Tests whether consensus' +80bp FY28 margin assumption is already showing in prices |

## Pillar 4: Crude, commodities, geopolitics

| # | Analysis | What it shows | Source | Why it could be differentiated |
|---|---|---|---|---|
| 4a ★ | **Who absorbed the oil shock?** Split the 2026 crude rise between consumers (pump prices), the budget (excise cuts) and oil companies (marketing margins). Then run it in reverse for $77 crude | Whether a 2027 crude fall reaches consumers and margins, or gets taken back as excise | Brent and INR from FRED ✓; Indian basket, retail prices, excise rates from PPAC ✓; excise collections from CGA (already in our files) | Answers cross-link X9. The common view "lower crude = good for everyone" may be wrong if the government restores excise first |
| 4b | **Oil bill as % of GDP vs past shocks** (2008, 2013, 2022, 2026) | How much CAD and INR room falling crude gives | PPAC import volumes and prices ✓, MOSPI GDP | Standard, but needed as the base for 1 and 7 |

## Pillar 5: Macro and high-frequency indicators

| # | Analysis | What it shows | Source | Why it could be differentiated |
|---|---|---|---|---|
| 5a ★ | **Nominal vs real growth, and what falling crude does to it.** GDP deflator path under $77 vs $95 crude | Falling crude helps margins but cuts nominal GDP, and nominal is what sales track. 12.5% nominal could become ~10% | MOSPI GDP and deflator ~, WPI ✓ | Counter-intuitive: the good-news scenario for margins is a bad-news scenario for topline. Links 3, 4 and 5 |
| 5b | **Breadth index of ~10 monthly indicators** (GST, e-way bills, vehicle sales, power demand, diesel use, bank credit, IIP, core sector, air traffic, cement): share accelerating on a 3-month basis | Whether 7.9% growth is broad or narrow | Mostly free: PPAC ✓, RBI ✓, MOSPI ~, GST/SIAM/Vahan ? | Breadth instead of cherry-picked prints |

## Pillar 6: Government finances and elections

| # | Analysis | What it shows | Source | Why it could be differentiated |
|---|---|---|---|---|
| 6a ★ | **Budget arithmetic for FY28.** Project FY27 tax shortfall from the CGA run-rate, add pay commission cost (₹2.8–3tn), then solve for the capex growth that fits a given deficit target | Whether capex or the deficit target gives way on 1 Feb | CGA data already in our files ✓ | A pre-budget number of our own instead of quoting brokers |
| 6b | **Pre-election state spending.** UP and other poll states' spending in the months before past elections (2017, 2022) | Whether there is a predictable consumption bump in early 2027 | CAG monthly state accounts ? (site slow on 9 Dec), RBI State Finances (annual) as fallback | Few people look at state-level patterns |

## Pillar 7: Rates, INR, domestic flows and valuation

| # | Analysis | What it shows | Source | Why it could be differentiated |
|---|---|---|---|---|
| 7a ★ | **Who absorbed whom.** Monthly SIP and domestic equity fund inflows vs FPI flows, plus the SIP stoppage ratio | How strong the domestic floor is, and whether it is tiring | AMFI monthly ✓ (Oct 2026 latest), NSDL ✓ | Tests X4: domestic money kept India expensive |
| 7b ★ | **Equity risk premium.** Nifty earnings yield minus 10-year G-sec yield, since 2000 | Where valuation sits after 75bp of hikes, vs history. Also a free stand-in for the blocked scatter | niftyindices P/E ✓, FRED India 10y ✓ (7.38% Oct 2026) | Puts the RBI turn (X8) into the valuation directly |
| 7c | **Supply vs domestic demand.** IPO, QIP, OFS and promoter selling vs domestic inflows | How much new paper soaks up flows, so the index lags the flow headlines | SEBI ~ (site opens; find the right page), NSE/BSE ~ | Sets the ceiling side of the multiple |

---

## Suggested order if Sai wants a default
**4a → 5a → 3a**: the crude chain. It tests the baseline's "crude is the master variable" and produces the most counter-intuitive finding. Then **1a and 7b** for the flows and valuation side. Then **6a** before the budget.

## Source notes
- Cloud tools can't reach several Indian sites (CDSL, SEBI, MOSPI portal). They open in Sai's desktop browser, so pulls go through that.
- MSCI's free India factsheet gives a single current India vs EM P/E (30 Nov 2026), not history. Its EM forward P/E reading (8.1x) looks wrong; check the PDF by eye before using it.

## Sai's picks
*(to fill in)*
