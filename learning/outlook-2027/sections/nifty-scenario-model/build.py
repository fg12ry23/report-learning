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
 "3. Scenarios: for each sector, a bull and bear FY28 growth rate with what happens. For the six big sectors the rate is what the sector did in a named past year, or its long-run median/25th percentile; the rest stay at consensus with a plain story. Base = consensus.",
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

# ---------------- Scenarios (v4: macro bull/bear, pp vs consensus, FY28 and FY29 separately)
ws = wb.create_sheet("Scenarios")
ws["A1"] = "Macro scenarios and sector adjustments: pp added to (or taken from) each sector's consensus PAT growth. Yellow = inputs. Base = consensus (0)."; ws["A1"].font = B
MAC = [("Driver", "Bull", "Bear"),
 ("Crude and input costs", "Fall and stay low", "Rise; costs run ahead of selling prices"),
 ("Interest rates", "RBI cuts; loans get cheaper", "RBI hikes further"),
 ("Domestic demand", "Above trend; consumption broadens", "Below trend; urban demand weak"),
 ("Government capex", "Rises", "Cut to meet fiscal targets"),
 ("Global demand", "US and China recover", "Global slowdown")]
for i, row in enumerate(MAC):
    for j, v in enumerate(row):
        c = ws.cell(3 + i, 1 + j, v); c.alignment = WR
        if i == 0: c.font = B; c.fill = HDR
        elif j: c.font = BLUE; c.fill = INP
R0 = 10
cols = ["Sector", "Weight FY28 (FY27E PAT share)", "Weight FY29 (FY28E PAT share)", "Consensus FY28E", "Consensus FY29E",
        "Bull FY28", "Bull FY29", "Base FY28", "Base FY29", "Bear FY28", "Bear FY29",
        "Why (bull)", "Why (bear)",
        "Impact bull FY28", "Impact bull FY29", "Impact base FY28", "Impact base FY29", "Impact bear FY28", "Impact bear FY29"]
for j, h in enumerate(cols, 1):
    c = ws.cell(R0, j, h); c.font = B; c.fill = HDR; c.alignment = WR
# (bull28, bull29, bear28, bear29, why bull, why bear) in pp vs consensus
P = {
"Financials": (2, 3, -3, -4, "Rate cuts revive loan demand and bad loans stay low; loan growth builds into the second year.",
               "Hikes slow lending and push up bad loans, mostly in unsecured loans; bad loans usually peak a year later."),
"Energy": (-2, -2, 2, 2, "Lower crude cuts oil and gas producers' earnings; better refining only partly offsets it.",
           "Higher crude lifts oil and gas producers' earnings."),
"IT": (3, 4, -2, -3, "US clients spend again; new deals turn into revenue over the following year.",
       "A global slowdown makes clients cut discretionary projects, and the hit grows as deals dry up."),
"Metals": (5, 3, -8, -5, "Stronger China demand lifts prices, though the gain is hard to hold for two years.",
           "A global slowdown cuts metal prices quickly; profits fall sharply in the first year."),
"Autos": (2, 3, -5, -4, "Lower fuel prices and cheaper loans help car and two-wheeler demand.",
          "Higher rates and fuel prices hurt demand; consensus already expects a strong year."),
"Industrials": (3, 5, -5, -7, "More government capex means more orders, which show up in profits over one to two years.",
                "Capex cuts slow new orders first and execution after, so the hit grows in FY29."),
"Utilities": (1, 1, -1, -1, "Stronger demand lifts power use; returns are largely regulated, so the effect is small.",
              "Weaker demand; again a small effect because returns are regulated."),
"Communication": (0, 0, -2, -2, "Little link to the cycle; growth comes from tariffs already taken.",
                  "Weak demand makes another tariff increase harder."),
"Staples": (2, 2, -2, -3, "Cheaper inputs and better rural demand lift both volumes and margins.",
            "Costlier inputs and weak demand squeeze margins."),
"Healthcare": (0, 0, 0, 0, "Driven by US generics, not the Indian cycle.", "Same: little link to Indian macro."),
"Cement": (4, 4, -5, -5, "Capex and housing lift demand, and lower fuel costs help margins.",
           "Capex cuts and costlier fuel hit both volumes and margins."),
"Discretionary": (3, 3, -3, -3, "Urban spending broadens.", "Urban spending stays weak."),
"Materials": (2, 2, -3, -3, "Cheaper inputs help chemical margins.", "Costlier inputs and weak demand."),
"Digital": (0, 0, 0, 0, "Too small to matter.", ""),
"Real Estate": (0, 0, 0, 0, "Not in Nifty 50.", ""),
}
order = sorted(SECTORS, key=lambda s: -nifty(s, 4, "n"))
first = R0 + 1; last = R0 + len(order)
for i, s in enumerate(order):
    r = first + i; hr = NROW[s]; p = P[s]
    ws.cell(r, 1, s)
    ws.cell(r, 2, nifty(s, 4, "n")); ws.cell(r, 3, nifty(s, 5, "n"))
    ws.cell(r, 4, f'=IF(History!AD{hr}="",0,History!AD{hr}/100)'); ws.cell(r, 5, f'=IF(History!AE{hr}="",0,History!AE{hr}/100)')
    vals = (p[0], p[1], 0, 0, p[2], p[3])
    for k, v in enumerate(vals):
        c = ws.cell(r, 6 + k, v / 100); c.font = BLUE; c.fill = INP; c.number_format = "+0%;-0%;0%"
    for k in range(2):
        c = ws.cell(r, 12 + k, p[4 + k]); c.font = BLUE; c.fill = INP; c.alignment = WR
    for k in range(6):
        w = "$W" if k % 2 == 0 else "$X"
        c = ws.cell(r, 14 + k, f"={CL(6+k)}{r}*{'B' if k%2==0 else 'C'}{r}/SUM({'B' if k%2==0 else 'C'}${first}:{'B' if k%2==0 else 'C'}${last})")
        c.number_format = "+0.00%;-0.00%;0.00%"
    for c in (4, 5): ws.cell(r, c).number_format = "0.0%"
    for c in (2, 3): ws.cell(r, c).number_format = "#,##0"
tr = last + 1; TOT = tr
ws.cell(tr, 1, "Total").font = B
for c in (2, 3): ws.cell(tr, c, f"=SUM({CL(c)}{first}:{CL(c)}{last})").number_format = "#,##0"
for c in range(14, 20):
    x = ws.cell(tr, c, f"=SUM({CL(c)}{first}:{CL(c)}{last})"); x.font = B; x.number_format = "+0.0%;-0.0%;0.0%"
ws.cell(tr + 2, 1, "Impact = adjustment x sector's share of Nifty PAT (columns B/C are consensus PAT, INR bn, today's members). Total impact is added to the baseline growth on the Output sheet.")
ws.column_dimensions["A"].width = 14
for c in range(2, 12): ws.column_dimensions[CL(c)].width = 9
ws.column_dimensions["L"].width = 48; ws.column_dimensions["M"].width = 48
for c in range(14, 20): ws.column_dimensions[CL(c)].width = 9
ws.column_dimensions["B"].width = 12; ws.column_dimensions["C"].width = 12
ws.freeze_panes = f"B{first}"

# ---------------- Output
ws = wb.create_sheet("Output")
ws["A1"] = "Nifty 50 EPS by scenario"; ws["A1"].font = B
for j, h in enumerate(["", "Bull", "Base", "Bear", "Consensus"], 1):
    c = ws.cell(3, j, h); c.font = B; c.fill = HDR
rows = [("Baseline growth (avg of FY24-28 and FY25-28 CAGR)", ["=Baseline!$B$11"] * 3 + [""]),
        ("FY27 growth (baseline)", ["=Baseline!$B$11"] * 3 + ["=Baseline!F7"]),
        ("FY28 sector adjustments", [f"=Scenarios!N{TOT}", f"=Scenarios!P{TOT}", f"=Scenarios!R{TOT}", ""]),
        ("FY28 growth", ["=B4+B6", "=C4+C6", "=D4+D6", "=Baseline!G7"]),
        ("FY29 sector adjustments", [f"=Scenarios!O{TOT}", f"=Scenarios!Q{TOT}", f"=Scenarios!S{TOT}", ""]),
        ("FY29 growth", ["=B4+B8", "=C4+C8", "=D4+D8", "=Baseline!H7"]),
        ("", ["", "", "", ""]),
        ("EPS FY26", ["=Baseline!$B$14"] * 4),
        ("EPS FY27", ["=B11*(1+B5)", "=C11*(1+C5)", "=D11*(1+D5)", "=E11*(1+E5)"]),
        ("EPS FY28", ["=B12*(1+B7)", "=C12*(1+C7)", "=D12*(1+D7)", "=E12*(1+E7)"]),
        ("EPS FY29", ["=B13*(1+B9)", "=C13*(1+C9)", "=D13*(1+D9)", "=E13*(1+E9)"]),
        ("FY26-29 EPS CAGR", ["=(B14/B11)^(1/3)-1", "=(C14/C11)^(1/3)-1", "=(D14/D11)^(1/3)-1", "=(E14/E11)^(1/3)-1"])]
for i, (lbl, f) in enumerate(rows):
    r = 4 + i; ws.cell(r, 1, lbl)
    for j, v in enumerate(f):
        c = ws.cell(r, 2 + j, v); c.number_format = "#,##0" if 11 <= r <= 14 else "0.0%"
ws["A17"] = "Consensus column = Nifty consensus PAT growth (today's members) on the same FY26 EPS, for comparison only."
ws.column_dimensions["A"].width = 50
for c in "BCDE": ws.column_dimensions[c].width = 11
wb.move_sheet("Output", offset=-3)
wb.save("nifty-scenario-model.xlsx")
print("saved")
