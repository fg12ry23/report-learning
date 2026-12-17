"""Nifty EPS model: three buckets, free-float profit shares, Dec-27 target = P/E x FY29 EPS.
Blue cells are inputs or data Sai can link to the Bloomberg sheet. Everything else is a formula."""
import csv, os, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "../../data/index-constituents"))
from raw.transcribed_latest_constituents import L, YEARS
from raw.transcribed_historical_constituents import SUB, GRP

BLUE = Font(color="0000FF"); BOLD = Font(bold=True); H1 = Font(bold=True, size=13)
NOTE = Font(italic=True, color="666666"); INFILL = PatternFill("solid", fgColor="FFF2CC")
HEAD = PatternFill("solid", fgColor="DDEBF7"); WRAP = Alignment(wrap_text=True, vertical="top")
thin = Side(style="thin", color="BBBBBB")
PCT = '0.0%'; BN = '#,##0'; X = '0.0"x"'
wb = Workbook()

def inp(c, v, fmt=None):
    c.value = v; c.font = BLUE; c.fill = INFILL
    if fmt: c.number_format = fmt
def box(ws, r, text, width=10):
    ws.cell(r, 1, text).alignment = WRAP; ws.cell(r, 1).font = NOTE
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=width)
    ws.row_dimensions[r].height = 15 * (1 + len(text) // 120)

# ---------------- README ----------------
ws = wb.active; ws.title = "README"
lines = [
 ("Nifty 50 EPS model: three buckets, free-float weighted, Dec-27 target = P/E x FY29 EPS", H1),
 ("", None),
 ("How it works, step by step", BOLD),
 ("1. Data_BBG holds Bloomberg sub-sector sums for today's Nifty members (INR bn): Revenue, EBITDA, PAT in two blocks. 'Next' = companies with next-year data (the growth base). 'Prev' = companies with prior-year data. Growth(t) = Prev(t) / Next(t-1) - 1. Paste or link your Bloomberg 'Nifty Data' cells over the blue cells.", None),
 ("2. Data_FF holds company net income (INR bn) and free-float % for the Nifty members. It gives each bucket's free-float profit in FY26, which is the starting weight. Link your company sheet over the blue cells; the Include column (1/0) controls membership.", None),
 ("3. Inputs: starting FY26 EPS, and for each case (Base, Bear, Bull) adjustments to consensus for five levers. All adjustments start at 0, so every case equals consensus until you change them. The P/E for each case is left blank for you to fill.", None),
 ("4. Model: consensus lever values come from Data_BBG. Each case = consensus + your adjustment. Financials grow at a PAT growth rate. Commodities move by an INR bn profit change. Core PAT growth = (1 + sales growth) x (new margin / old margin) x (1 + below-EBITDA effect) - 1.", None),
 ("5. Each bucket's free-float profit is rolled forward at its growth rate. Index EPS growth = total free-float profit(t) / total free-float profit(t-1) - 1. This is the same as summing (free-float profit share x bucket growth). EPS(t) = EPS(t-1) x (1 + growth).", None),
 ("6. Target: Dec-27 Nifty = P/E (your input) x FY29 EPS. A grid shows FY29 EPS against a range of P/Es so you can see the spread without picking a number.", None),
 ("", None),
 ("Why free-float profit share and not index weight", BOLD),
 ("Index EPS = sum of (free-float factor x PAT) / divisor. So EPS growth weights each bucket by its share of free-float profit. Index weight = profit share x (bucket P/E / index P/E), which over-weights high-P/E buckets. Index weights belong to returns, not EPS.", None),
 ("", None),
 ("Assumptions and caveats", BOLD),
 ("a. Bucket growth rates come from Bloomberg full-profit sums and are applied to free-float profit. This assumes that, within a bucket, free-float and full profit grow at the same rate. The Checks sheet compares this with company-level free-float growth; the gap is the cost of that shortcut.", None),
 ("b. Free-float factors and members are held fixed from FY26 to FY29.", None),
 ("c. Starting EPS: FY26 approx 1,160 [Nifty 23,865.75 / trailing P/E 20.58 at end-June 2026, NSE]. The end-June trailing figure takes in most Q4 FY26 results, so it stands in for FY26. Replace it if you have a cleaner figure.", None),
 ("d. P/E reference: Bloomberg BEST forward P/E for NSE200, December of each year, where Dec Y uses FY(Y+2) earnings. Dec-27 on FY29 is therefore the same basis. The model's EPS is NSE free-float trailing-basis EPS; the reference P/E is Bloomberg consensus. They are not exactly the same series.", None),
 ("e. Below-EBITDA effect (depreciation, interest, other income, tax) is kept at consensus unless you adjust it.", None),
 ("", None),
 ("Colour code: blue text on yellow = input or linked data. Black = formula.", BOLD),
]
for i, (t, f) in enumerate(lines, 1):
    c = ws.cell(i, 1, t); c.alignment = WRAP
    if f: c.font = f
ws.column_dimensions["A"].width = 140

# ---------------- Data_BBG ----------------
d = wb.create_sheet("Data_BBG")
d["A1"] = "Bloomberg sub-sector sums, today's Nifty 50 members, INR bn (source: Sai's 'Nifty Data' sheet, 16 Dec 2026)"; d["A1"].font = H1
box(d, 2, "What this sheet does: holds the raw sums. Next block = companies with next-year data (growth base). Prev block = companies with prior-year data. Replace or link the blue cells. Group column decides the bucket (Financials, Commodities, Core).", 30)
blocks = [("Next", "Revenue"), ("Next", "EBITDA"), ("Next", "PAT"), ("Prev", "Revenue"), ("Prev", "EBITDA"), ("Prev", "PAT")]
col0 = 3
COLS = {}  # (block, metric, year) -> column letter
for b, (blk, met) in enumerate(blocks):
    c1 = col0 + b * 7
    d.cell(4, c1, f"{blk} | {met}").font = BOLD
    for y in range(7):
        c = c1 + y; COLS[(blk, met, YEARS[y])] = CL(c)
        h = d.cell(5, c, YEARS[y]); h.font = BOLD; h.fill = HEAD
d.cell(5, 1, "Sub-sector").font = BOLD; d.cell(5, 2, "Group").font = BOLD
R0 = 6; R1 = R0 + len(SUB) - 1
mi = {"Revenue": 0, "EBITDA": 7, "PAT": 14}
for i, (s, g) in enumerate(zip(SUB, GRP)):
    r = R0 + i
    d.cell(r, 1, s); inp(d.cell(r, 2), g)
    for b, (blk, met) in enumerate(blocks):
        row = L["Nifty50"]["next" if blk == "Next" else "prev"]["rows"][i]
        for y in range(7):
            v = row[mi[met] + y]
            inp(d.cell(r, col0 + b * 7 + y), v, BN)
TR = R1 + 1
d.cell(TR, 1, "Total").font = BOLD
for c in range(col0, col0 + 42):
    d.cell(TR, c, f"=SUM({CL(c)}{R0}:{CL(c)}{R1})").number_format = BN
    d.cell(TR, c).font = BOLD
d.cell(TR + 1, 1, "Check vs photo total").font = NOTE
for b, (blk, met) in enumerate(blocks):
    tot = L["Nifty50"]["next" if blk == "Next" else "prev"]["total"]
    for y in range(7):
        v = tot[mi[met] + y]
        c = col0 + b * 7 + y
        if v is not None:
            d.cell(TR + 1, c, f"={CL(c)}{TR}-{v}").number_format = BN
d.column_dimensions["A"].width = 22; d.freeze_panes = "C6"
GR = f"Data_BBG!$B${R0}:$B${R1}"
def bbg(blk, met, yr, grp):  # SUMIF formula for a bucket
    c = COLS[(blk, met, yr)]
    return f'SUMIF({GR},"{grp}",Data_BBG!${c}${R0}:${c}${R1})'

# ---------------- Data_FF ----------------
f = wb.create_sheet("Data_FF")
f["A1"] = "Company net income and free float, Nifty 50 members (INR bn)"; f["A1"].font = H1
box(f, 2, "What this sheet does: gives each bucket's free-float profit. Free-float profit = free-float % x net income. Include = 1 for members used (Wipro left the index, Adani Ent has no estimates, so both are 0). Source: Sai's Earnings Driver_2027 Sheet5, typed 14 Dec 2026. Link the blue cells to your company sheet.", 14)
hdr = ["Ticker", "Name", "Sector", "Group", "Include", "Free float %", "NI FY26", "NI FY27E", "NI FY28E", "NI FY29E", "FF NI FY26", "FF NI FY27E", "FF NI FY28E", "FF NI FY29E"]
for j, h in enumerate(hdr, 1):
    c = f.cell(4, j, h); c.font = BOLD; c.fill = HEAD
box(f, 3, "How each column is calculated: columns A-J are data. K-N = F x G..J (free-float % x net income).", 14)
NIFTY = "ADE ADSEZ APHS APNT AXSB BJAUT BAF BJFIN BHE BHARTI CIPLA COAL DRRD EIM ETERNAL GRASIM HCLT HDFCB HDFCLIFE HNDL HUVR ICICIBC INDIGO INFO ITC JIOFIN JSTL KMB LT MM MSIL MAXHEALT NEST NTPC ONGC PWGR RELIANCE SBILIFE SHFL SBIN SUNP TCS TATACONS TMPV TATA TECHM TTAN TRENT UTCEM WPRO".split()
rows = {x["ticker"]: x for x in csv.DictReader(open(os.path.join(HERE, "../sector-weights/raw/nse100_companies_14dec.csv")))}
gmap = dict(zip(SUB, GRP)); smap = {"Transport": "Transport & Logistics"}
fv = lambda v: float(v) / 1000 if v not in ("", None) else None
F0 = 5
for i, t in enumerate(NIFTY):
    r = F0 + i; x = rows[t]; sec = smap.get(x["sector"], x["sector"])
    ni = [fv(x[k]) for k in ("ni26", "ni27", "ni28", "ni29")]
    incl = 0 if (t == "WPRO" or any(v is None for v in ni)) else 1
    f.cell(r, 1, t); f.cell(r, 2, x["name"]); f.cell(r, 3, sec)
    inp(f.cell(r, 4), gmap[sec]); inp(f.cell(r, 5), incl); inp(f.cell(r, 6), float(x["ff_pct"]) / 100, '0%')
    for k in range(4):
        inp(f.cell(r, 7 + k), ni[k], '#,##0.0')
        f.cell(r, 11 + k, f"=IF(ISNUMBER({CL(7+k)}{r}),$F{r}*{CL(7+k)}{r},0)").number_format = '#,##0.0'
F1 = F0 + len(NIFTY) - 1
f.column_dimensions["B"].width = 28; f.column_dimensions["C"].width = 20; f.freeze_panes = "E5"
FFG = f"Data_FF!$D${F0}:$D${F1}"; FFI = f"Data_FF!$E${F0}:$E${F1}"
def ff(col, grp=None):  # free-float NI for a bucket (or all), included names
    rng = f"Data_FF!${col}${F0}:${col}${F1}"
    if grp: return f'SUMIFS({rng},{FFG},"{grp}",{FFI},1)'
    return f'SUMIFS({rng},{FFI},1)'

# ---------------- Inputs ----------------
p = wb.create_sheet("Inputs")
p["A1"] = "Inputs"; p["A1"].font = H1
box(p, 2, "What this sheet does: every assumption in one place. Adjustments are added to consensus; leave them at 0 to keep consensus. Nothing here is a view until you change it.", 8)
p["A4"] = "Starting FY26 Nifty EPS (NSE basis)"; inp(p["C4"], 1160, BN)
p["D4"] = "[23,865.75 / 20.58, end-June 2026 trailing, NSE]"; p["D4"].font = NOTE
p["A5"] = "Today's Nifty (for upside %)"; inp(p["C5"], 25935.35, '#,##0')
p["D5"] = "[NSE close, 8 Dec 2026; update]"; p["D5"].font = NOTE
LEVERS = [("Financials: PAT growth, +/- pp", PCT), ("Commodities: profit change, +/- INR bn", BN),
          ("Core: sales growth, +/- pp", PCT), ("Core: EBITDA margin, +/- bps", '0'),
          ("Core: below-EBITDA effect, +/- pp", PCT)]
CASES = ["Base", "Bear", "Bull"]
ADJ = {}  # (case, lever_idx, year) -> cell ref
r = 7
for case in CASES:
    p.cell(r, 1, f"{case} case: adjustments to consensus").font = BOLD
    for k, yr in enumerate(["FY27E", "FY28E", "FY29E"]):
        h = p.cell(r, 3 + k, yr); h.font = BOLD; h.fill = HEAD
    for li, (name, fmt) in enumerate(LEVERS):
        rr = r + 1 + li; p.cell(rr, 1, name)
        for k, yr in enumerate(["FY27E", "FY28E", "FY29E"]):
            inp(p.cell(rr, 3 + k), 0, fmt); ADJ[(case, li, yr)] = f"Inputs!${CL(3+k)}${rr}"
    rr = r + 1 + len(LEVERS); p.cell(rr, 1, "Dec-27 P/E on FY29 EPS (x)")
    inp(p.cell(rr, 3), None, X); ADJ[(case, "pe")] = f"Inputs!$C${rr}"
    p.cell(rr, 4, "[blank until chosen; see Target sheet for history]").font = NOTE
    r = rr + 2
p.column_dimensions["A"].width = 42; p.column_dimensions["D"].width = 14

# ---------------- Model ----------------
m = wb.create_sheet("Model")
m["A1"] = "Model: consensus levers, then each case"; m["A1"].font = H1
box(m, 2, "What this sheet does: part A works out consensus for each lever from Data_BBG. Part B adds your adjustments and rolls free-float profit forward to get EPS for each case. Every cell is a formula; the 'How' column says what it does.", 9)
YR = ["FY27E", "FY28E", "FY29E"]; PRV = {"FY27E": "FY26", "FY28E": "FY27E", "FY29E": "FY28E"}
def hdr_row(r, label):
    m.cell(r, 1, label).font = BOLD
    for k, y in enumerate(YR):
        h = m.cell(r, 3 + k, y); h.font = BOLD; h.fill = HEAD
    h = m.cell(r, 7, "How it's calculated"); h.font = BOLD; h.fill = HEAD
REF = {}
def row(r, key, label, fn, fmt, how):
    m.cell(r, 1, label)
    for k, y in enumerate(YR):
        c = m.cell(r, 3 + k, "=" + fn(y, CL(3 + k))); c.number_format = fmt
        REF[(key, y)] = f"{CL(3+k)}{r}"
    m.cell(r, 7, how).font = NOTE
r = 4; hdr_row(r, "A. Consensus (Bloomberg sums, today's members)")
cons = [
 ("cF", "Financials PAT growth", lambda y, c: f"{bbg('Prev','PAT',y,'Financials')}/{bbg('Next','PAT',PRV[y],'Financials')}-1", PCT, "Prev PAT(t) / Next PAT(t-1) - 1, Financials rows"),
 ("cCd", "Commodities profit change, INR bn", lambda y, c: f"{bbg('Prev','PAT',y,'Commodities')}-{bbg('Next','PAT',PRV[y],'Commodities')}", BN, "Prev PAT(t) - Next PAT(t-1), Commodities rows"),
 ("cCb", "Commodities profit base, INR bn", lambda y, c: f"{bbg('Next','PAT',PRV[y],'Commodities')}", BN, "Next PAT(t-1), Commodities rows"),
 ("cS", "Core sales growth", lambda y, c: f"{bbg('Prev','Revenue',y,'Core')}/{bbg('Next','Revenue',PRV[y],'Core')}-1", PCT, "Prev revenue(t) / Next revenue(t-1) - 1, Core rows"),
 ("cM0", "Core EBITDA margin, prior year", lambda y, c: f"{bbg('Next','EBITDA',PRV[y],'Core')}/{bbg('Next','Revenue',PRV[y],'Core')}", PCT, "Next EBITDA(t-1) / Next revenue(t-1)"),
 ("cM1", "Core EBITDA margin, this year", lambda y, c: f"{bbg('Prev','EBITDA',y,'Core')}/{bbg('Prev','Revenue',y,'Core')}", PCT, "Prev EBITDA(t) / Prev revenue(t)"),
 ("cB", "Core below-EBITDA effect", lambda y, c: f"({bbg('Prev','PAT',y,'Core')}/{bbg('Next','PAT',PRV[y],'Core')})/({bbg('Prev','EBITDA',y,'Core')}/{bbg('Next','EBITDA',PRV[y],'Core')})-1", PCT, "(1 + PAT growth) / (1 + EBITDA growth) - 1"),
 ("cCore", "Core PAT growth (check)", lambda y, c: f"{bbg('Prev','PAT',y,'Core')}/{bbg('Next','PAT',PRV[y],'Core')}-1", PCT, "Prev PAT(t) / Next PAT(t-1) - 1; the case block must give this when adjustments are 0"),
]
for i, (k, lab, fn, fmt, how) in enumerate(cons): row(r + 1 + i, k, lab, fn, fmt, how)
r = r + 2 + len(cons)
m.cell(r, 1, "Free-float profit FY26, INR bn (from Data_FF)").font = BOLD; r += 1
FF26 = {}
for g in ("Financials", "Commodities", "Core"):
    m.cell(r, 1, g); c = m.cell(r, 3, "=" + ff("K", g)); c.number_format = BN; FF26[g] = f"$C${r}"
    m.cell(r, 4, f"=C{r}/SUM($C${r - ['Financials','Commodities','Core'].index(g)}:$C${r - ['Financials','Commodities','Core'].index(g) + 2})").number_format = PCT
    m.cell(r, 7, "Sum of free-float % x NI FY26 for included names; column D = share of total").font = NOTE
    r += 1
r += 1
EPS = {}
for case in CASES:
    hdr_row(r, f"B. {case} case"); r += 1
    A = lambda li, y: ADJ[(case, li, y)]
    s = r
    lines_ = [
     ("gF", "Financials PAT growth", lambda y, c: f"{REF[('cF',y)]}+{A(0,y)}", PCT, "Consensus + adjustment"),
     ("dC", "Commodities profit change, INR bn", lambda y, c: f"{REF[('cCd',y)]}+{A(1,y)}", BN, "Consensus + adjustment"),
     ("gC", "Commodities PAT growth", lambda y, c: f"{c}{s+1}/{REF[('cCb',y)]}", PCT, "Profit change / prior-year base"),
     ("gS", "Core sales growth", lambda y, c: f"{REF[('cS',y)]}+{A(2,y)}", PCT, "Consensus + adjustment"),
     ("m1", "Core EBITDA margin", lambda y, c: f"{REF[('cM1',y)]}+{A(3,y)}/10000", PCT, "Consensus margin + bps adjustment / 10,000"),
     ("gE", "Core EBITDA growth", lambda y, c: f"(1+{c}{s+3})*{c}{s+4}/{REF[('cM0',y)]}-1", PCT, "(1 + sales growth) x new margin / prior margin - 1"),
     ("gB", "Core below-EBITDA effect", lambda y, c: f"{REF[('cB',y)]}+{A(4,y)}", PCT, "Consensus + adjustment"),
     ("gCo", "Core PAT growth", lambda y, c: f"(1+{c}{s+5})*(1+{c}{s+6})-1", PCT, "(1 + EBITDA growth) x (1 + below-EBITDA effect) - 1"),
     ("fF", "FF profit: Financials", lambda y, c: (f"{FF26['Financials']}" if y == "FY27E" else f"{CL(ord(c)-65)}{s+8}") + f"*(1+{c}{s})", BN, "Prior-year free-float profit x (1 + growth)"),
     ("fC", "FF profit: Commodities", lambda y, c: (f"{FF26['Commodities']}" if y == "FY27E" else f"{CL(ord(c)-65)}{s+9}") + f"*(1+{c}{s+2})", BN, "Prior-year free-float profit x (1 + growth)"),
     ("fO", "FF profit: Core", lambda y, c: (f"{FF26['Core']}" if y == "FY27E" else f"{CL(ord(c)-65)}{s+10}") + f"*(1+{c}{s+7})", BN, "Prior-year free-float profit x (1 + growth)"),
     ("fT", "FF profit: total", lambda y, c: f"SUM({c}{s+8}:{c}{s+10})", BN, "Sum of the three"),
     ("gEPS", "Nifty EPS growth", lambda y, c: f"{c}{s+11}/" + (f"SUM({FF26['Financials']}:{FF26['Core']})" if y == "FY27E" else f"{CL(ord(c)-65)}{s+11}") + "-1", PCT, "Total FF profit(t) / total FF profit(t-1) - 1"),
     ("EPS", "Nifty EPS", lambda y, c: ("Inputs!$C$4" if y == "FY27E" else f"{CL(ord(c)-65)}{s+13}") + f"*(1+{c}{s+12})", BN, "Prior EPS x (1 + EPS growth); FY26 from Inputs"),
     ("cF_", "Contribution: Financials, pp", lambda y, c: (f"({c}{s+8}-{FF26['Financials']})/SUM({FF26['Financials']}:{FF26['Core']})" if y == "FY27E" else f"({c}{s+8}-{CL(ord(c)-65)}{s+8})/{CL(ord(c)-65)}{s+11}"), PCT, "Change in bucket FF profit / prior total FF profit"),
     ("cC_", "Contribution: Commodities, pp", lambda y, c: (f"({c}{s+9}-{FF26['Commodities']})/SUM({FF26['Financials']}:{FF26['Core']})" if y == "FY27E" else f"({c}{s+9}-{CL(ord(c)-65)}{s+9})/{CL(ord(c)-65)}{s+11}"), PCT, "As above"),
     ("cO_", "Contribution: Core, pp", lambda y, c: (f"({c}{s+10}-{FF26['Core']})/SUM({FF26['Financials']}:{FF26['Core']})" if y == "FY27E" else f"({c}{s+10}-{CL(ord(c)-65)}{s+10})/{CL(ord(c)-65)}{s+11}"), PCT, "As above; the three add to EPS growth"),
    ]
    for i, (k, lab, fn, fmt, how) in enumerate(lines_): row(s + i, case + k, lab, fn, fmt, how)
    for k2 in ("gEPS", "EPS"):
        for cc in range(1, 4): m.cell(s + [x[0] for x in lines_].index(k2), cc).font = BOLD
    EPS[case] = REF[(case + "EPS", "FY29E")]
    r = s + len(lines_) + 1
m.column_dimensions["A"].width = 40; m.column_dimensions["G"].width = 60
for cc in "CDE": m.column_dimensions[cc].width = 11

# ---------------- Target ----------------
t = wb.create_sheet("Target")
t["A1"] = "Dec-27 target = P/E x FY29 EPS"; t["A1"].font = H1
box(t, 2, "What this sheet does: multiplies each case's FY29 EPS by the P/E you enter on Inputs. Below, a grid of FY29 EPS x P/E, and the December forward P/E history for reference (no number is chosen here).", 8)
for j, h in enumerate(["Case", "FY29 EPS", "P/E (x)", "Dec-27 target", "vs today"], 1):
    c = t.cell(4, j, h); c.font = BOLD; c.fill = HEAD
for i, case in enumerate(CASES):
    rr = 5 + i; t.cell(rr, 1, case)
    t.cell(rr, 2, f"=Model!{EPS[case]}").number_format = BN
    t.cell(rr, 3, f'=IF(ISNUMBER({ADJ[(case,"pe")]}),{ADJ[(case,"pe")]},"")').number_format = X
    t.cell(rr, 4, f'=IF(ISNUMBER({ADJ[(case,"pe")]}),B{rr}*{ADJ[(case,"pe")]},"enter P/E")').number_format = '#,##0'
    t.cell(rr, 5, f'=IF(ISNUMBER(D{rr}),D{rr}/Inputs!$C$5-1,"")').number_format = PCT
t["A9"] = "Grid: Dec-27 Nifty for FY29 EPS x P/E"; t["A9"].font = BOLD
t["A10"] = "P/E"
for i, case in enumerate(CASES):
    t.cell(10, 2 + i, case).font = BOLD; t.cell(10, 2 + i).fill = HEAD
for j, pe in enumerate(range(14, 25)):
    rr = 11 + j; t.cell(rr, 1, pe).number_format = X
    for i in range(3): t.cell(rr, 2 + i, f"=$A{rr}*$B${5+i}").number_format = '#,##0'
pe = {x["sector"]: x for x in csv.DictReader(open(os.path.join(HERE, "../sector-weights/raw/nse200_sector_fwd_pe_dec16-26.csv")))}
t["A24"] = "Reference: NSE200 forward P/E each December (Bloomberg BEST; Dec Y on FY(Y+2) earnings)"; t["A24"].font = BOLD
yrs = [k for k in pe["Total"] if k != "sector"]
for j, k in enumerate(yrs):
    t.cell(25, 2 + j, k.capitalize()).font = BOLD
    t.cell(26, 2 + j, float(pe["Total"][k])).number_format = X
    t.cell(27, 2 + j, float(pe["Total ex-Financials"][k])).number_format = X
t["A26"] = "NSE200 total"; t["A27"] = "NSE200 ex-financials"
n = len(yrs); last = CL(1 + n)
t["A29"] = "Average Dec16-Dec26"; t["B29"] = f"=AVERAGE(B26:{last}26)"; t["B29"].number_format = X
t["A30"] = "Min / Max"; t["B30"] = f"=MIN(B26:{last}26)"; t["C30"] = f"=MAX(B26:{last}26)"
t["B30"].number_format = t["C30"].number_format = X
t["A31"] = "Average Dec21-Dec26 (post consolidated switch)"; t["B31"] = f"=AVERAGE({CL(2+5)}26:{last}26)"; t["B31"].number_format = X
t.column_dimensions["A"].width = 44

# ---------------- Checks ----------------
k = wb.create_sheet("Checks")
k["A1"] = "Checks"; k["A1"].font = H1
box(k, 2, "1) With all adjustments at 0, the Base case core PAT growth must equal consensus core PAT growth (difference 0). 2) Model EPS growth (bucket growth from Bloomberg sums applied to free-float profit) vs company-level free-float growth from Data_FF: the gap shows the cost of using bucket-level growth.", 8)
for j, y in enumerate(YR): k.cell(4, 3 + j, y).font = BOLD
k["A5"] = "Base core PAT growth minus consensus"
k["A6"] = "Model Base EPS growth"
k["A7"] = "Company-level free-float NI growth (Data_FF)"
k["A8"] = "Gap, pp"
for j, y in enumerate(YR):
    c = CL(3 + j)
    k[f"{c}5"] = f"=Model!{REF[('BasegCo',y)]}-Model!{REF[('cCore',y)]}"; k[f"{c}5"].number_format = '0.0000%'
    k[f"{c}6"] = f"=Model!{REF[('BasegEPS',y)]}"; k[f"{c}6"].number_format = PCT
    k[f"{c}7"] = f"={ff('LMN'[j])}/{ff('KLM'[j])}-1"; k[f"{c}7"].number_format = PCT
    k[f"{c}8"] = f"=({c}6-{c}7)*100"; k[f"{c}8"].number_format = '0.0'
k.column_dimensions["A"].width = 46

wb.save(os.path.join(HERE, "nifty-eps-model.xlsx")); print("saved")
