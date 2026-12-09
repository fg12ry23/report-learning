# Test 06: Who absorbed whom? Domestic fund buying vs foreign selling

*Card written 9 Dec 2026 before any data was pulled (sections 1–5); results added after the run on 9 Dec (sections 6–9). Pillar 7 (domestic flows, supply, valuation), linked to pillar 1 (FPI flows). Menu item 7a. Cross-link X4 (domestic money kept India expensive).*

**Files:** [test-06-data.xlsx](test-06-data.xlsx) (explained workbook) · [build-test-06.py](build-test-06.py) · [build-charts-test-06.py](build-charts-test-06.py) · [raw/](raw/) · [charts/](charts/)

## Takeaway (one line)
**The domestic floor is real but its engine is slowing. Since 2016, mutual funds were net buyers in 55 of the 57 months foreigners sold, and since 2023 they bought 1.2x what FPIs sold. But SIP money has been flat at ~₹31–32.5k crore a month for a year, more SIPs were stopped than started in October, and in November funds were net sellers (−₹22k crore) while FPIs bought ₹156k crore.**

## What we did, step by step (plain English)
1. **Put the two buyers side by side.** Each month since April 2016: what foreign investors (FPIs) bought or sold (NSDL), and what Indian mutual funds bought or sold (SEBI). Both count shares actually traded, so they are like for like.
2. **Looked only at the months FPIs sold.** In each, we divided fund buying by FPI selling. 100% means funds bought back all of it.
3. **Added up by period and by year**, to see whether the floor got stronger or weaker.
4. **Checked the engine.** SIP inflow for the same April–October months each year, and how many SIPs are being stopped compared with started (AMFI).
5. **Cross-checked** SEBI's fund buying against AMFI's equity-fund inflows for the 16 months we could read.

## Charts that justify the claim

| Chart | What it shows | Claim it supports |
|---|---|---|
| [chart1-funds-vs-fpi-by-year.png](charts/chart1-funds-vs-fpi-by-year.png) | FPI, mutual fund and SIP totals by calendar year | Since 2024 funds have bought ~3x what FPIs sold (2025: ₹4.9 lakh crore vs ₹1.7 lakh crore) |
| [chart2-monthly-since-2024.png](charts/chart2-monthly-since-2024.png) | Monthly FPI vs fund buying, Jan 2024 to Nov 2026 | Funds bought in every FPI-selling month, then sold into November's foreign buying |
| [chart3-sip-engine.png](charts/chart3-sip-engine.png) | SIP growth (Apr–Oct) and the stoppage ratio | Growth fell 49% → 23% → 14%; stops ≈ starts, 117% in Oct 2026 |

---

## 1. Question
When foreign investors (FPIs) sold Indian equities, how much of it did domestic mutual funds buy back, and is the domestic money (SIPs) still growing or starting to tire?

## 2. The claim being tested
**Common view:** "Domestic SIP money is a floor under the market. It absorbed the 2024–26 foreign selling and kept India expensive."
**What would prove it wrong (or weaker than thought):** (a) mutual fund buying covered only a small share of foreign selling in big selling months; or (b) SIP inflows have stopped growing in real terms, or more SIPs are being stopped than started (a rising stoppage ratio).

## 3. Data (planned)

| Series | Source | Frequency | Why |
|---|---|---|---|
| FPI net investment in equity, ₹ cr | NSDL FPI monthly (already pulled in Test 04: raw/nsdl_fpi_monthly.csv, refreshed to Nov 2026) | Monthly | The foreign side |
| Mutual fund net investment in equity, ₹ cr | SEBI, Statistics > Mutual Funds > Trends (archive by month; daily custodian figures summed) | Monthly (Jan 2014–5 Dec 2026 pulled) | The domestic side, measured the same way as NSDL (net purchases of equity, from the custodians' reports) |
| SIP contribution, ₹ cr | AMFI monthly data note | Monthly (from Apr 2016) | The sticky retail money |
| SIP accounts: new registrations and discontinued/matured | AMFI monthly data note | Monthly | Stoppage ratio = discontinued ÷ new |
| Net inflow into equity-oriented schemes, ₹ cr | AMFI monthly data note | Monthly | Cross-check of the SEBI series (AMFI counts money from investors, SEBI counts stock bought) |

## 4. Why this data
- NSDL and SEBI both count **net purchases of equity by an investor class**, so the two sides are like for like. AMFI inflows are money arriving at funds, which funds may hold as cash for a while; that is why it is a cross-check, not the main series.
- **What we don't have for free:** insurance companies (LIC), pension funds (NPS/EPFO) and banks. Together with MFs these make up "DIIs". NSE publishes DII buying daily but not as a clean monthly history. So this test covers MFs only and **understates** the domestic floor. We say so in every chart.
- SIP data starts in April 2016 (AMFI's first monthly SIP figure); the stoppage ratio needs the discontinued count, which AMFI has published since about 2019. We use whatever AMFI's own files have and state the start date.

## 5. Method (simple, step by step)
1. Put FPI net equity and MF net equity side by side, month by month, from 2016.
2. **Absorption ratio:** in each month FPIs sold, MF buying ÷ FPI selling. Above 100% means funds bought more than foreigners sold.
3. Group by selling spells (e.g. 2022, Oct 2024–Feb 2025, 2026) and add up each side.
4. **SIP trend:** SIP contribution each month, and its growth on a year earlier. Also SIP ÷ nominal GDP is out (no monthly GDP), so we use growth only.
5. **Stoppage ratio:** discontinued ÷ new SIP registrations each month, plotted over time. Flag any change in how AMFI counts "discontinued" (there was a clean-up of matured SIPs in 2025; we check the AMFI notes).
6. No forecasting. Results are counts and ratios only.

## 6. Results

**a) How often did funds absorb FPI selling?** (sheet *Absorption*; FPI = NSDL total equity incl. IPOs)

| Period | FPI-selling months | Funds net buyers too | Funds covered all of it | Fund buying ÷ FPI selling |
|---|---|---|---|---|
| Apr 2016–Dec 2019 | 16 | 16 | 13 | 1.23x |
| 2020–2022 | 17 | 15 | 6 | 0.77x |
| **2023–Nov 2026** | **24** | **24** | **17** | **1.23x** |
| Whole period | 57 | 55 | 36 | 1.11x |

The two months funds also sold were in 2020 (Covid redemptions). 2020–22 was the weak patch: funds were sellers from mid-2020 to Feb 2021.

**Selling spells:** 2022 sell-off (Oct 2021–Jun 2022): FPIs −₹2.56 lakh crore, funds +₹2.11 lakh crore (0.82x). Oct 2024–Feb 2025: −₹2.13 vs +₹2.57 (1.21x). Jan–Oct 2026: −₹2.95 vs +₹4.50 (1.52x).

**b) By calendar year** (sheet *By_year*, ₹ lakh crore): 2024: FPI 0.0 (exchange only −1.2), funds +4.3. 2025: FPI −1.7, funds +4.9, SIP 3.3. 2026 to Nov: FPI −1.4, funds +4.3, SIP 3.2. Fund buying has been well above SIP money since 2024, so lump sums, NFOs and hybrid/arbitrage funds matter too.

**c) November flipped.** FPIs +₹1.56 lakh crore; mutual funds **−₹22,220 crore**, their first net-selling month since April 2023. Funds sold into the foreign buying.

**d) The SIP engine** (sheet *SIP_engine*)
- SIP inflow, April–October, growth on a year earlier: FY23 30%, FY24 23%, **FY25 49%, FY26 23%, FY27 14%**. Oct 2026 alone: +8.9%.
- Monthly SIP inflow has been flat at ₹31.0–32.5k crore since December 2025.
- Stoppage ratio (stopped or matured ÷ new): FY24 52%, FY25 76%, FY26 95%; FY27 by month 101, 95, 91, 82, 81, 79, **117% (Oct)**. Outstanding SIP accounts are flat at ~1,045–1,089 lakh.

**e) Cross-check** (sheet *Cross_check*): for Jul 2025–Oct 2026, SEBI fund buying (₹7.1 lakh crore) exceeded AMFI open-ended equity-scheme inflows (₹5.0 lakh crore). Same direction every month; the gap is hybrid, arbitrage and index funds, which also buy shares.

## 7. Data notes and caveats
- **Mutual funds only.** Insurance, pension funds and banks are not in this test: no free official monthly history (NSE publishes DII daily, not as a clean archive). The domestic floor is bigger than shown.
- **SEBI** figures are daily custodian reports summed by month; a few months list weekend dates with zero trades, which do not change the sums.
- **NSDL "total"** includes IPOs and QIPs. On exchange-only flows (Test 04 split) FPI selling looks larger (2025: −₹2.4 vs −₹1.7 lakh crore), so funds covered a little less of it.
- **"Stopped" SIPs** include those that simply reached their end date, and since 2025 SEBI treats 3 failed instalments as a stop. AMFI restated the legacy data on 14 May 2025. Monthly stop counts before Apr 2026 are not on AMFI's page; FY24–FY26 are full-year figures. Monthly ratios are noisy (Oct 2026 may include a batch of term-end maturities).
- **AMFI cross-check** covers only Jul 2025–Oct 2026: older AMFI monthly files are in a format our in-browser reader could not open.
- No splices: each series is one source end to end.

## 8. What it means for the outlook
- **X4 ("domestic money kept India expensive") holds for 2023–26.** Funds bought more than FPIs sold in most months, and the 2026 sell-off was absorbed 1.5x. That is why valuations did not reset much (Test 07).
- **But the marginal domestic rupee is slowing.** SIP growth has dropped from ~50% to ~14%, and flat monthly SIPs in a year of 12% nominal GDP growth means SIPs are shrinking as a share of the economy. Fund buying above SIP depends on lump sums and NFOs, which follow returns.
- **November's role swap matters for pillar 1.** If FPIs are back, domestic funds may become the sellers or slow buyers, so the index can rise less than the FPI headline suggests. Combined FPI + fund buying in Nov was +₹1.34 lakh crore, smaller than the FPI number alone.
- **For the hook:** the 2024–26 story was "domestic money replaces foreign money". 2027 may need foreign money to come back, because domestic money is no longer accelerating.

## 9. Open questions / next test
- Add insurance and pension flows (NSE DII daily archive, or LIC annual reports) to see the full domestic side.
- 7c: new share supply (IPOs, QIPs, OFS, promoter selling) vs domestic inflows: how much of fund buying was soaked up by new paper?
- Watch the Nov 2026 AMFI note (due ~10 Dec): was November's fund selling redemptions, or funds raising cash?

## 10. Sai's reaction
*(awaiting)*
