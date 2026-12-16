# Free-float vs full-profit growth, Nifty 50 members (17 Dec 2026)

**What we test.** Whether weighting each company's profit by its free float, as the index does, changes consensus Nifty profit growth compared with the full-profit sums behind Sai's dashboard.

**Data.** Company net income FY26-FY29E and free-float % from Sai's Earnings Driver_2027 (sections/sector-weights/raw/nse100_companies_14dec.csv, 14 Dec 2026).

**Nifty list.** The file has no Nifty flag, so the list is the Sep-2025 Nifty 50 without Wipro. Check: by sub-sector these names reproduce Sai's Nifty sums (Prev block) exactly, except NBFC, which is about 24bn short in FY26 (one member is not identified). The total is 8,009 vs 8,033 in FY26. Adani Enterprises has no estimates, so 48 names are used. Full-profit growth on them is 21.4 / 12.4 / 12.7%, against Sai's 21.4 / 12.5 / 12.7%.

**Method.** Growth(t) = sum of (NI(t) - NI(t-1)) / sum of NI(t-1). The free-float version multiplies each NI by its free-float %. Group contribution is the same, with the numerator limited to the group.

Output: ffcheck-output-17dec.txt. Script: ffcheck.py.
