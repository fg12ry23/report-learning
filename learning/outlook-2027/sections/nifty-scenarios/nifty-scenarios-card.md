# Nifty Dec-2027: bear / base / bull from the index-constituent profit data (first cut, 17 Dec 2026)

**What we test.** How much of consensus Nifty profit growth for FY27-28 depends on commodities and on a recovery in the core margin, and what the Nifty is worth in Dec-2027 if those pieces come through or don't.

**Data.** Sai's Bloomberg Nifty.xlsx (16 Dec 2026). History uses the index members at each March end, and FY27E-29E uses today's members. NSE gives the Nifty close of 25,935 and trailing P/E of 21.13 on 8 Dec 2026. NSE200 December P/E on next-year profit, Dec-16 to Dec-26, comes from Sai's SectorWts sheet. Workbook: `nifty-scenarios-dec27.xlsx`.

**Dashboard check.** Sections 1-3 of Sai's dashboard for NSE200, NSE100 and Nifty 50 (point-in-time and today's members) match our recomputation within 0.1 (rounding). Spot checks of sub-sector rows also match. One label to watch: "Financials" in section 2 includes Real Estate (group), while in Step 3 it excludes it (sector).

**Results.**
1. Consensus FY27 Nifty PAT growth is 21.4%. Commodities add 7.7pp of that (energy 4.7, metals 3.0), more than in any of the last three years (5.0, -0.3, 2.4) [contribution = change in group PAT / FY26 total PAT of 7,983].
2. FY28 consensus of 12.5% needs the core EBITDA margin to rise 74bps [core = ex financials and commodities; 22.20% vs 21.46%, same companies]. The best of the last three years was +71bps (FY24). The margin fell 95bps in FY26 and consensus has it falling 81bps in FY27.
3. Today's index list flatters past NSE100 PAT growth by 2.8pp in FY24 and 2.7pp in FY26. For Nifty 50 the gap stays under 1pp, so comparing Nifty consensus with Nifty history is fair.
4. On consensus FY28E EPS (1,521), the Nifty today trades at 17.0x, which is exactly the 2016-19 average multiple.

| | Bear | Base | Bull |
|---|---|---|---|
| FY27 PAT growth | 16.1% | 21.4% | 21.4% |
| FY28 core margin change | -88bps | 0 | +74bps (consensus) |
| FY28 PAT growth | 9.5% | 10.9% | 12.5% |
| FY28E EPS | 1,448 | 1,500 | 1,521 |
| P/E (Dec-27, on FY28) | 17.0x (2016-19 avg) | 19.2x (today) | 21.3x (2020-25 avg) |
| **Dec-2027 Nifty** | **24,700 (-5%)** | **28,800 (+11%)** | **32,400 (+25%)** |

[FY27E EPS = 25,935 / 21.13 x (1 + FY27 growth)^0.5, because the trailing 12 months to Sep-26 sit halfway between FY26 and FY27. Target = FY28E EPS x P/E.]

**Data notes.** These are total-profit sums, not free-float EPS, so the growth rates are a proxy. The NSE200 P/E history stands in for the Nifty (19.1x vs our 19.2x today). The bear FY27 commodity haircut may be harsh because H1 FY27 is already reported. Banks and NBFCs carry EBITDA quirks, but they sit outside the core.

**Charts** (`charts/`): 1 where profit growth comes from; 2 core margin must turn; 3 today's list flatters history; 4 P/E history and case multiples; 5 Nifty path and Dec-27 cases.
