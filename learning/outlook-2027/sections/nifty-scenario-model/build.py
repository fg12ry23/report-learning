"""Nifty 50 scenario model (17 Dec 2026). Baseline = avg of FY24-28 and FY25-28 PAT CAGR (today's members);
sector bull/base/bear adjustments vs consensus, weighted by Nifty PAT share. History reference = NSE200 sector growth."""
import sys
sys.path.insert(0, '/mnt/project-files/learning/outlook-2027/data/index-constituents')
from raw.transcribed_historical_constituents import D, SEC as HSEC
from raw.transcribed_latest_constituents import L
from hist_data import PHOTO, YRS
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as CL

BLUE = Font(color="0000FF"); B = Font(bold=True); HDR = PatternFill("solid", fgColor="DDE3EA")
INP = PatternFill("solid", fgColor="FFF2CC"); WR = Alignment(wrap_text=True, vertical="top")
wb = Workbook()

# ---------------- README
ws = wb.active; ws.title = "README"
lines = [
 "Nifty 50 scenario model (17 Dec 2026)",
 "",
 "What it does: Nifty 50 PAT growth for FY27-29 = a baseline growth rate, plus or minus sector adjustments for bull, base and bear macro scenarios.",
 "1. Baseline: average of the FY24-28 and FY25-28 PAT CAGR (today's Nifty 50 members, consensus for FY27E-28E). Applied to FY26 EPS for FY27, FY28, FY29.",
 "2. History: NSE200 sector PAT growth FY07-FY26 (FY07-22 from Sai's sheet, FY24-26 from our point-in-time constituent sums). Flags sectors whose FY24-26 growth was below (or above) their long-run median in all three years.",
 "3. Scenarios: for each sector, a bull and bear FY28 growth rate with what happens. For the six big sectors the rate is what the sector did in a named past year, or a named company event; the rest stay at consensus with a plain story. Base = consensus.",
 "   Nifty impact of a sector = its share of FY27E Nifty PAT x (scenario growth - consensus growth), also shown in Nifty EPS points.",
 "4. Output: FY28 growth = baseline + sum of sector impacts; FY29 grows at the baseline; EPS path for each scenario.",
 "",
 "Assumptions: PAT growth is used as EPS growth (no free-float adjustment). FY27 and FY29 are not adjusted (baseline only). Sector weights = consensus PAT share in FY27E.",
 "Gaps: FY23 sector growth is not in our data (column left blank in History - paste from your sheet). Communication FY24-26 NSE200 growth is not meaningful (losses in the base) and is left blank.",
]
for i, t in enumerate(lines, 1):
    ws.cell(i, 1, t).font = B if i == 1 else Font()
ws.column_dimensions["A"].width = 150

# ---------------- Baseline
ws = wb.create_sheet("Baseline")
YE = ["FY23", "FY24", "FY25", "FY26", "FY27E", "FY28E", "FY29E"]
nx = L["Nifty50"]["next"]["total"][14:21]; pv = L["Nifty50"]["prev"]["total"][14:21]
ws["A1"] = "Baseline: Nifty 50 total PAT (today's members, INR bn) and growth"; ws["A1"].font = B
ws["A2"] = "Growth(t) = Prev block PAT(t) / Next block PAT(t-1) - 1, so each year compares the same companies."
for j, y in enumerate(YE):
    ws.cell(4, 2 + j, y).font = B; ws.cell(4, 2 + j).fill = HDR
ws["A5"] = "PAT, Next block (has next-year data)"; ws["A6"] = "PAT, Prev block (has prior-year data)"; ws["A7"] = "PAT growth"
for j in range(7):
    ws.cell(5, 2 + j, nx[j]); ws.cell(6, 2 + j, pv[j])
    if j:
        c = ws.cell(7, 2 + j, f"={CL(2+j)}6/{CL(1+j)}5-1"); c.number_format = "0.0%"
ws["A9"] = "FY24-28 CAGR (4 growth years FY25-28)"; ws["B9"] = "=((1+D7)*(1+E7)*(1+F7)*(1+G7))^(1/4)-1"
ws["A10"] = "FY25-28 CAGR (3 growth years FY26-28)"; ws["B10"] = "=((1+E7)*(1+F7)*(1+G7))^(1/3)-1"
ws["A11"] = "Baseline growth = average of the two"; ws["B11"] = "=AVERAGE(B9:B10)"; ws["A11"].font = B
for r in (9, 10, 11): ws.cell(r, 2).number_format = "0.0%"
ws["A12"] = "Check: same CAGRs on raw totals (no like-for-like)"; ws["B12"] = "=AVERAGE((G5/C5)^(1/4)-1,(G5/D5)^(1/3)-1)"; ws["B12"].number_format = "0.0%"
ws["A14"] = "FY26 Nifty EPS (input, before XO)"; ws["B14"] = 1163; ws["B14"].font = BLUE; ws["B14"].fill = INP
ws["A15"] = "Baseline EPS FY27"; ws["B15"] = "=B14*(1+B11)"
ws["A16"] = "Baseline EPS FY28"; ws["B16"] = "=B15*(1+B11)"
ws["A17"] = "Baseline EPS FY29"; ws["B17"] = "=B16*(1+B11)"
for r in (15, 16, 17): ws.cell(r, 2).number_format = "#,##0"
ws.column_dimensions["A"].width = 46
for j in range(7): ws.column_dimensions[CL(2 + j)].width = 10

# ---------------- History
ws = wb.create_sheet("History")
ws["A1"] = "NSE200 sector PAT growth (%), members at the time. FY07-22 from Sai's sheet; FY24-26 from point-in-time constituent sums."; ws["A1"].font = B
hdr = ["Sector", "FY15-20 CAGR"] + YRS + ["FY23", "FY24", "FY25", "FY26", "Median, all years", "25th pct", "75th pct",
       "Avg FY24-26", "FY24-26 years above median", "Flag", "Nifty cons FY27E", "Nifty cons FY28E", "Nifty cons FY29E", "FY28E vs NSE200 history"]
for j, h in enumerate(hdr, 1):
    c = ws.cell(3, j, h); c.font = B; c.fill = HDR; c.alignment = WR
SECTORS = list(PHOTO)[:15]
r200 = D["NSE200"]["rows"]
def h_growth(s, k):
    a = sum(x[12 + 2 * k] or 0 for x, ss in zip(r200, HSEC) if ss == s); b = sum(x[13 + 2 * k] or 0 for x, ss in zip(r200, HSEC) if ss == s)
    return None if a <= 0 or s == "Communication" else round((b / a - 1) * 100, 1)
NROW = {}
nN = L["Nifty50"]["next"]["rows"]; nP = L["Nifty50"]["prev"]["rows"]
def nifty(s, idx, blk):
    rows = nN if blk == "n" else nP
    return sum((x[14 + idx] or 0) for x, ss in zip(rows, HSEC) if ss == s)
for i, s in enumerate(SECTORS):
    r = 4 + i; NROW[s] = r
    cagr, vals = PHOTO[s]
    ws.cell(r, 1, s)
    ws.cell(r, 2, cagr)
    for j, v in enumerate(vals): ws.cell(r, 3 + j, v)
    for k in range(3): ws.cell(r, 20 + k, h_growth(s, k))
    ws.cell(r, 23, f'=IF(COUNT(C{r}:V{r})=0,"",MEDIAN(C{r}:V{r}))')
    ws.cell(r, 24, f'=IF(COUNT(C{r}:V{r})<4,"",QUARTILE(C{r}:V{r},1))')
    ws.cell(r, 25, f'=IF(COUNT(C{r}:V{r})<4,"",QUARTILE(C{r}:V{r},3))')
    ws.cell(r, 26, f'=IF(COUNT(T{r}:V{r})=0,"",AVERAGE(T{r}:V{r}))')
    ws.cell(r, 27, f'=IF(COUNT(T{r}:V{r})<3,"",COUNTIF(T{r}:V{r},">"&W{r}))')
    ws.cell(r, 28, f'=IF(COUNT(T{r}:V{r})<3,"n.a.",IF(AA{r}=0,"Below median 3 of 3: recovery candidate",IF(AA{r}=3,"Above median 3 of 3: fall risk","Mixed")))')
    for k, idx in enumerate((4, 5, 6)):
        base = nifty(s, idx - 1, "n")
        if base > 0:
            ws.cell(r, 29 + k, round((nifty(s, idx, "p") / base - 1) * 100, 1))
    ws.cell(r, 32, f'=IF(OR(AD{r}="",W{r}=""),"",IF(AD{r}>Y{r},"Above 75th pct",IF(AD{r}<X{r},"Below 25th pct","Within range")))')
    for c in range(23, 27): ws.cell(r, c).number_format = "0.0"
tr = 4 + len(SECTORS) + 1
for lbl in ("Total", "Total ex-Financial"):
    ws.cell(tr, 1, lbl).font = B; cagr, vals = PHOTO[lbl]; ws.cell(tr, 2, cagr)
    for j, v in enumerate(vals): ws.cell(tr, 3 + j, v)
    tr += 1
t = D["NSE200"]["total"]
for k in range(3): ws.cell(tr - 2, 20 + k, round((t[13 + 2 * k] / t[12 + 2 * k] - 1) * 100, 1))
ws.cell(tr + 1, 1, "How to read: 'FY24-26 years above median' counts how many of the last three years beat the sector's own long-run median. 0 = consistently below (recovery candidate), 3 = consistently above (fall risk). The last column puts Nifty consensus FY28E against the NSE200 range.")
ws.column_dimensions["A"].width = 18
for c in range(2, 33): ws.column_dimensions[CL(c)].width = 8
for c in (28, 32): ws.column_dimensions[CL(c)].width = 30
ws.freeze_panes = "B4"

# ---------------- Scenarios (v2: real-year anchors for big sectors, plain stories for the rest)
ws = wb.create_sheet("Scenarios")
ws["A1"] = "FY28 scenarios by sector. Each bull/bear growth rate is something the sector actually did in a past year, or a named company event. Yellow = inputs."; ws["A1"].font = B
ws["A2"] = "The scenario is a one-year shift in FY28; FY29 then grows at the baseline rate, so the FY28 gain or loss carries into FY29 EPS."
R0 = 4
cols = ["Sector", "Share of Nifty PAT (FY27E)", "Consensus FY28E growth", "Bull FY28 growth", "Bull: what happens", "Base FY28 growth", "Bear FY28 growth", "Bear: what happens",
        "Bull vs consensus (pp of Nifty growth)", "Bear vs consensus (pp of Nifty growth)", "Bull: Nifty EPS points", "Bear: Nifty EPS points"]
for j, h in enumerate(cols, 1):
    c = ws.cell(R0, j, h); c.font = B; c.fill = HDR; c.alignment = WR
# (bull growth %, bull story, bear growth %, bear story); None = stays at consensus
P = {
"Financials": (30, "Credit grows fast and bad loans stay low, as in FY24, when NSE200 financials' profit rose 30%.",
               9, "Lending margins stay squeezed and unsecured-loan stress lingers, so growth stays at FY26's pace (9% for NSE200 financials)."),
"Energy": (3.4, "Crude holds up, so ONGC keeps its FY27 profit (564bn) instead of dropping to 436bn as consensus expects. Reliance and Coal India as consensus.",
           -6.5, "ONGC falls as expected and Reliance's profit stays flat at its FY27 level, as in FY25, when weak refining margins offset growth in retail and Jio."),
"IT": (16, "Clients step up spending, as in FY22, when IT profits rose 16%.",
       4, "Clients keep holding back, as in FY18, IT's weakest year in the table (4%)."),
"Metals": (10, "Steel prices hold and coking coal stays cheap, as in FY25 (metals profit +10%).",
           -10, "Chinese exports push steel prices down, as in FY24 (metals profit -10%). Base metal prices are already 7-16% below their FY27 average."),
"Autos": (None, "Consensus already assumes Tata Motors PV (JLR) more than doubles profit (67bn to 146bn); hard to see more.",
          17, "JLR's recovery takes another year, so Tata Motors PV stays at its FY27 profit; Maruti, M&M, Bajaj and Eicher grow as consensus."),
"Industrials": (None, "Consensus 30% is already above the sector's usual range.",
                6, "With government capex flat, order execution slows and growth falls to the sector's long-run median (6%)."),
"Utilities": (None, "A hot summer and strong industrial demand lift power use; new NTPC capacity starts on time.", None, "A mild summer and weak demand, as in FY25, when utilities' profit barely moved (-1%)."),
"Communication": (None, "Another round of tariff increases.", None, "No tariff increase, so growth comes only from more users and more data."),
"Staples": (None, "Rural demand improves and input costs ease, so volumes and margins rise together.", None, "Demand stays where it is and profits grow 3-10%, as in FY24-26."),
"Healthcare": (None, "US generics prices hold and the domestic market grows steadily.", None, "US price erosion returns; growth slowed to 7% in FY26."),
"Cement": (None, "Housing and roads keep demand strong and prices hold.", None, "New capacity leads to a price war."),
"Discretionary": (None, "Urban spending recovers on the back of income tax cuts.", None, "Urban spending stays weak."),
"Materials": (None, "Chinese competition in chemicals eases.", None, "Chinese dumping continues."),
"Digital": (None, "Too small to move the index.", None, ""),
"Real Estate": (None, "Not in Nifty 50.", None, ""),
}
order = sorted(SECTORS, key=lambda s: -nifty(s, 4, "n"))
first = R0 + 1; last = R0 + len(order)
tot27 = sum(nifty(s, 4, "n") for s in SECTORS)
for i, s in enumerate(order):
    r = first + i; hr = NROW[s]; bu, bus, be, bes = P[s]
    ws.cell(r, 1, s)
    ws.cell(r, 2, nifty(s, 4, "n") / tot27).number_format = "0.0%"
    ws.cell(r, 3, f'=IF(History!AD{hr}="",0,History!AD{hr}/100)').number_format = "0.0%"
    c = ws.cell(r, 4, bu / 100 if bu is not None else f"=C{r}"); c.font = BLUE; c.fill = INP; c.number_format = "0.0%"
    ws.cell(r, 5, bus).alignment = WR
    ws.cell(r, 6, f"=C{r}").number_format = "0.0%"
    c = ws.cell(r, 7, be / 100 if be is not None else f"=C{r}"); c.font = BLUE; c.fill = INP; c.number_format = "0.0%"
    ws.cell(r, 8, bes).alignment = WR
    ws.cell(r, 9, f"=B{r}*(D{r}-C{r})").number_format = "+0.0%;-0.0%;0.0%"
    ws.cell(r, 10, f"=B{r}*(G{r}-C{r})").number_format = "+0.0%;-0.0%;0.0%"
    ws.cell(r, 11, f"=I{r}*Baseline!$B$15").number_format = "+0;-0;0"
    ws.cell(r, 12, f"=J{r}*Baseline!$B$15").number_format = "+0;-0;0"
tr = last + 1; TOT = tr
ws.cell(tr, 1, "Total").font = B
for c, f in ((2, "0.0%"), (9, "+0.0%;-0.0%"), (10, "+0.0%;-0.0%"), (11, "+0;-0"), (12, "+0;-0")):
    x = ws.cell(tr, c, f"=SUM({CL(c)}{first}:{CL(c)}{last})"); x.font = B; x.number_format = f
ws.cell(tr + 2, 1, "Nifty EPS points = pp of Nifty growth x baseline FY27 EPS. Base = consensus for every sector, so the base case is the 12.2% baseline.")
ws.column_dimensions["A"].width = 14
for c in "BCDFGIJKL": ws.column_dimensions[c].width = 10
ws.column_dimensions["E"].width = 55; ws.column_dimensions["H"].width = 55
ws.freeze_panes = f"B{first}"

# ---------------- Output
ws = wb.create_sheet("Output")
ws["A1"] = "Nifty 50 EPS by scenario"; ws["A1"].font = B
for j, h in enumerate(["", "Bull", "Base", "Bear", "Consensus"], 1):
    c = ws.cell(3, j, h); c.font = B; c.fill = HDR
rows = [("Baseline growth (avg of FY24-28 and FY25-28 CAGR)", ["=Baseline!$B$11"] * 3 + [""]),
        ("FY27 growth", ["=Baseline!$B$11"] * 3 + ["=Baseline!F7"]),
        ("FY28 sector shifts vs consensus (Scenarios sheet)", [f"=Scenarios!I{TOT}", 0, f"=Scenarios!J{TOT}", ""]),
        ("FY28 growth", ["=B4+B6", "=C4+C6", "=D4+D6", "=Baseline!G7"]),
        ("FY29 growth", ["=B4", "=C4", "=D4", "=Baseline!H7"]),
        ("", ["", "", "", ""]),
        ("EPS FY26", ["=Baseline!$B$14"] * 4),
        ("EPS FY27", ["=B10*(1+B5)", "=C10*(1+C5)", "=D10*(1+D5)", "=E10*(1+E5)"]),
        ("EPS FY28", ["=B11*(1+B7)", "=C11*(1+C7)", "=D11*(1+D7)", "=E11*(1+E7)"]),
        ("EPS FY29", ["=B12*(1+B8)", "=C12*(1+C8)", "=D12*(1+D8)", "=E12*(1+E8)"]),
        ("FY26-29 EPS CAGR", ["=(B13/B10)^(1/3)-1", "=(C13/C10)^(1/3)-1", "=(D13/D10)^(1/3)-1", "=(E13/E10)^(1/3)-1"])]
for i, (lbl, f) in enumerate(rows):
    r = 4 + i; ws.cell(r, 1, lbl)
    for j, v in enumerate(f):
        c = ws.cell(r, 2 + j, v); c.number_format = "#,##0" if 10 <= r <= 13 else "0.0%"
ws["A16"] = "Consensus column = Nifty consensus PAT growth (today's members) on the same FY26 EPS, for comparison only."
ws.column_dimensions["A"].width = 50
for c in "BCDE": ws.column_dimensions[c].width = 11
wb.move_sheet("Output", offset=-3)
wb.save("nifty-scenario-model.xlsx")
print("saved")
