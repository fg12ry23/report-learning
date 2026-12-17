"""Input / Model / Target sheets that reference Sai's Nifty.xlsx layout directly:
'Nifty Data' Next block rows 30-50, Prev block rows 57-77; col B Group, C Sub-sector;
Revenue D:J, EBITDA K:Q, PAT R:X (FY23..FY29E). PFY27: A Include (index switch), F Final Sector,
L = Mar-2026 PAT, AH = free float %, rows 3-231.
Placeholder 'Nifty Data' and 'PFY27' sheets hold our transcribed data in the same cells so the file works on its own."""
import csv, os, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as CL
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "../../data/index-constituents"))
from raw.transcribed_latest_constituents import L, YEARS
from raw.transcribed_historical_constituents import SUB, GRP

BLUE = Font(color="0000FF"); BOLD = Font(bold=True); H1 = Font(bold=True, size=13)
NOTE = Font(italic=True, color="666666"); INFILL = PatternFill("solid", fgColor="FFF2CC")
HEAD = PatternFill("solid", fgColor="DDEBF7"); GREY = PatternFill("solid", fgColor="EEEEEE")
WRAP = Alignment(wrap_text=True, vertical="top")
PCT = '0.0%'; BN = '#,##0'; X = '0.0"x"'
# ---- Sai's layout (change here if rows move) ----
NX0, NX1, PV0, PV1 = 30, 50, 57, 77
MCOL = {"Revenue": 3, "EBITDA": 10, "PAT": 17}      # 0-based offset+1 -> D=4 for FY23
P0, P1 = 3, 231
YIDX = {y: i for i, y in enumerate(YEARS)}
def col(met, yr): return CL(MCOL[met] + 1 + YIDX[yr])
def nd(blk, met, yr, grp):
    a, b = (NX0, NX1) if blk == "Next" else (PV0, PV1)
    c = col(met, yr)
    return f"SUMIF('Nifty Data'!$B${a}:$B${b},\"{grp}\",'Nifty Data'!${c}${a}:${c}${b})"

wb = Workbook()
def inp(c, v, fmt=None):
    c.value = v; c.font = BLUE; c.fill = INFILL
    if fmt: c.number_format = fmt
def box(ws, r, text, width=8):
    c = ws.cell(r, 1, text); c.alignment = WRAP; c.font = NOTE
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=width)
    ws.row_dimensions[r].height = 15 * (1 + len(text) // 110)

# ================= Input =================
p = wb.active; p.title = "Input"
p["A1"] = "Input"; p["A1"].font = H1
box(p, 2, "Every assumption sits here. Adjustments are added to consensus from 'Nifty Data'; at 0 a case equals consensus. The index is whatever you selected on the Nifty sheet, so update starting EPS and index level to match it.")
p["A4"] = "Starting FY26 EPS (NSE basis, selected index)"; inp(p["C4"], 1160, BN)
p["D4"] = "[Nifty: 23,865.75 / 20.58, end-June 2026 trailing, NSE]"; p["D4"].font = NOTE
p["A5"] = "Index level today"; inp(p["C5"], 25935.35, '#,##0')
p["D5"] = "[Nifty close 8 Dec 2026, NSE]"; p["D5"].font = NOTE
LEVERS = [("Financials: PAT growth, +/- pp", PCT), ("Commodities: profit level vs consensus, +/- %", PCT),
          ("Core: sales growth, +/- pp", PCT), ("Core: EBITDA margin, +/- bps", '0'),
          ("Core: below-EBITDA effect, +/- pp", PCT)]
CASES = ["Base", "Bear", "Bull"]; YR = ["FY27E", "FY28E", "FY29E"]
ADJ = {}; r = 7
for case in CASES:
    p.cell(r, 1, f"{case} case: adjustment to consensus").font = BOLD
    for k, y in enumerate(YR):
        h = p.cell(r, 3 + k, y); h.font = BOLD; h.fill = HEAD
    for li, (name, fmt) in enumerate(LEVERS):
        rr = r + 1 + li; p.cell(rr, 1, name)
        for k, y in enumerate(YR):
            inp(p.cell(rr, 3 + k), 0, fmt); ADJ[(case, li, y)] = f"Input!${CL(3+k)}${rr}"
    rr = r + 1 + len(LEVERS); p.cell(rr, 1, "Dec-27 P/E on FY29 EPS (x)")
    inp(p.cell(rr, 3), None, X); ADJ[(case, "pe")] = f"Input!$C${rr}"
    p.cell(rr, 4, "[blank until chosen; history on Target]").font = NOTE
    r = rr + 2
p.column_dimensions["A"].width = 44; p.column_dimensions["D"].width = 12

# ================= Model =================
m = wb.create_sheet("Model")
m["A1"] = "Model"; m["A1"].font = H1
box(m, 2, "Part A pulls consensus for each lever from 'Nifty Data' (SUMIF on the Group column). Part B gets free-float profit by bucket from PFY27. Part C adds your adjustments and rolls free-float profit forward to EPS for each case. No inputs on this sheet.", 9)
PRV = {"FY27E": "FY26", "FY28E": "FY27E", "FY29E": "FY28E"}
REF = {}
def hdr(r, label):
    m.cell(r, 1, label).font = BOLD
    for k, y in enumerate(YR):
        h = m.cell(r, 3 + k, y); h.font = BOLD; h.fill = HEAD
    h = m.cell(r, 7, "How it's calculated"); h.font = BOLD; h.fill = HEAD
def row(r, key, label, fn, fmt, how, bold=False):
    m.cell(r, 1, label).font = BOLD if bold else Font()
    for k, y in enumerate(YR):
        c = m.cell(r, 3 + k, "=" + fn(y, CL(3 + k), CL(2 + k))); c.number_format = fmt
        if bold: c.font = BOLD
        REF[(key, y)] = f"{CL(3+k)}{r}"
    m.cell(r, 7, how).font = NOTE
r = 4; hdr(r, "A. Consensus from 'Nifty Data'")
cons = [
 ("cF", "Financials PAT growth", lambda y, c, pc: f"{nd('Prev','PAT',y,'Financials')}/{nd('Next','PAT',PRV[y],'Financials')}-1", PCT, "Prev PAT(t) / Next PAT(t-1) - 1"),
 ("cCd", "Commodities profit change, INR bn", lambda y, c, pc: f"{nd('Prev','PAT',y,'Commodities')}-{nd('Next','PAT',PRV[y],'Commodities')}", BN, "Prev PAT(t) - Next PAT(t-1)"),
 ("cCb", "Commodities profit base, INR bn", lambda y, c, pc: nd('Next','PAT',PRV[y],'Commodities'), BN, "Next PAT(t-1)"),
 ("cS", "Core sales growth", lambda y, c, pc: f"{nd('Prev','Revenue',y,'Core')}/{nd('Next','Revenue',PRV[y],'Core')}-1", PCT, "Prev revenue(t) / Next revenue(t-1) - 1"),
 ("cM0", "Core EBITDA margin, prior year", lambda y, c, pc: f"{nd('Next','EBITDA',PRV[y],'Core')}/{nd('Next','Revenue',PRV[y],'Core')}", PCT, "Next EBITDA(t-1) / Next revenue(t-1)"),
 ("cM1", "Core EBITDA margin, this year", lambda y, c, pc: f"{nd('Prev','EBITDA',y,'Core')}/{nd('Prev','Revenue',y,'Core')}", PCT, "Prev EBITDA(t) / Prev revenue(t)"),
 ("cB", "Core below-EBITDA effect", lambda y, c, pc: f"({nd('Prev','PAT',y,'Core')}/{nd('Next','PAT',PRV[y],'Core')})/({nd('Prev','EBITDA',y,'Core')}/{nd('Next','EBITDA',PRV[y],'Core')})-1", PCT, "(1 + PAT growth) / (1 + EBITDA growth) - 1"),
 ("cCore", "Core PAT growth (check)", lambda y, c, pc: f"{nd('Prev','PAT',y,'Core')}/{nd('Next','PAT',PRV[y],'Core')}-1", PCT, "Base case must equal this when adjustments are 0"),
]
for i, (k, lab, fn, fmt, how) in enumerate(cons): row(r + 1 + i, k, lab, fn, fmt, how)
r += len(cons) + 2

# Part B: free-float profit FY26 by sub-sector from PFY27, then by bucket
m.cell(r, 1, "B. Free-float PAT FY26 from PFY27, INR bn").font = BOLD
for j, h in enumerate(["Sub-sector", "Group", "FF PAT FY26", "Share"], 1):
    c = m.cell(r + 1, j, h); c.font = BOLD; c.fill = HEAD
m.cell(r + 1, 7, "How it's calculated").font = BOLD; m.cell(r + 1, 7).fill = HEAD
SB0 = r + 2
for i in range(len(SUB)):
    rr = SB0 + i
    m.cell(rr, 1, f"='Nifty Data'!C{NX0+i}"); m.cell(rr, 2, f"='Nifty Data'!B{NX0+i}")
    m.cell(rr, 3, f"=SUMPRODUCT(IFERROR(PFY27!$A${P0}:$A${P1}*(PFY27!$F${P0}:$F${P1}=A{rr})*PFY27!$AH${P0}:$AH${P1}*PFY27!$L${P0}:$L${P1},0))/1000").number_format = '#,##0.0'
SB1 = SB0 + len(SUB) - 1
for i in range(len(SUB)):
    rr = SB0 + i; m.cell(rr, 4, f"=C{rr}/SUM($C${SB0}:$C${SB1})").number_format = PCT
m.cell(SB0, 7, "Include (col A, your index switch) x free float (AH) x Mar-26 PAT (L), summed by Final Sector (F); /1000 to INR bn").font = NOTE
r = SB1 + 1
FF26 = {}
for g in ("Financials", "Commodities", "Core"):
    m.cell(r, 1, g).font = BOLD
    m.cell(r, 3, f'=SUMIF($B${SB0}:$B${SB1},"{g}",$C${SB0}:$C${SB1})').number_format = BN
    m.cell(r, 4, f'=C{r}/SUM($C${SB0}:$C${SB1})').number_format = PCT
    FF26[g] = f"$C${r}"; r += 1
m.cell(r - 3, 7, "Bucket totals; column D is the free-float profit share used as the weight").font = NOTE
FFT = f"({FF26['Financials']}+{FF26['Commodities']}+{FF26['Core']})"
r += 1

EPS = {}
for case in CASES:
    hdr(r, f"C. {case} case"); s = r + 1
    A = lambda li, y: ADJ[(case, li, y)]
    prev = lambda c, rr, first: first if c == "C" else f"{chr(ord(c)-1)}{rr}"
    L_ = [
     ("gF", "Financials PAT growth", lambda y, c, pc: f"{REF[('cF',y)]}+{A(0,y)}", PCT, "Consensus + adjustment"),
     ("dC", "Commodities profit level vs consensus", lambda y, c, pc: f"{A(1,y)}", PCT, "Your % above/below consensus profit this year (FY26 actual = 0%)"),
     ("gC", "Commodities PAT growth", lambda y, c, pc: f"(1+{REF[('cCd',y)]}/{REF[('cCb',y)]})*(1+{c}{s+1})/(1+" + ("0" if c == "C" else f"{chr(ord(c)-1)}{s+1}") + ")-1", PCT, "(1 + consensus growth) x (1 + this year's %) / (1 + last year's %) - 1"),
     ("gS", "Core sales growth", lambda y, c, pc: f"{REF[('cS',y)]}+{A(2,y)}", PCT, "Consensus + adjustment"),
     ("m1", "Core EBITDA margin", lambda y, c, pc: f"{REF[('cM1',y)]}+{A(3,y)}/10000", PCT, "Consensus margin + bps / 10,000"),
     ("gE", "Core EBITDA growth", lambda y, c, pc: f"(1+{c}{s+3})*{c}{s+4}/" + (REF[('cM0',y)] if c == "C" else f"{chr(ord(c)-1)}{s+4}") + "-1", PCT, "(1 + sales growth) x this year's margin / this case's prior-year margin - 1 (FY27 uses consensus FY26 margin)"),
     ("gB", "Core below-EBITDA effect", lambda y, c, pc: f"{REF[('cB',y)]}+{A(4,y)}", PCT, "Consensus + adjustment"),
     ("gCo", "Core PAT growth", lambda y, c, pc: f"(1+{c}{s+5})*(1+{c}{s+6})-1", PCT, "(1 + EBITDA growth) x (1 + below-EBITDA) - 1"),
     ("fF", "FF PAT: Financials", lambda y, c, pc: f"{prev(c, s+8, FF26['Financials'])}*(1+{c}{s})", BN, "Prior FF PAT x (1 + growth)"),
     ("fC", "FF PAT: Commodities", lambda y, c, pc: f"{prev(c, s+9, FF26['Commodities'])}*(1+{c}{s+2})", BN, "Prior FF PAT x (1 + growth)"),
     ("fO", "FF PAT: Core", lambda y, c, pc: f"{prev(c, s+10, FF26['Core'])}*(1+{c}{s+7})", BN, "Prior FF PAT x (1 + growth)"),
     ("fT", "FF PAT: total", lambda y, c, pc: f"SUM({c}{s+8}:{c}{s+10})", BN, "Sum of the three"),
     ("gEPS", "EPS growth", lambda y, c, pc: f"{c}{s+11}/{prev(c, s+11, FFT)}-1", PCT, "Total FF PAT(t) / total FF PAT(t-1) - 1"),
     ("EPS", "EPS", lambda y, c, pc: f"{prev(c, s+13, 'Input!$C$4')}*(1+{c}{s+12})", BN, "Prior EPS x (1 + growth); FY26 from Input"),
     ("kF", "Contribution: Financials", lambda y, c, pc: f"({c}{s+8}-{prev(c, s+8, FF26['Financials'])})/{prev(c, s+11, FFT)}", PCT, "Change in bucket FF PAT / prior total FF PAT"),
     ("kC", "Contribution: Commodities", lambda y, c, pc: f"({c}{s+9}-{prev(c, s+9, FF26['Commodities'])})/{prev(c, s+11, FFT)}", PCT, "As above"),
     ("kO", "Contribution: Core", lambda y, c, pc: f"({c}{s+10}-{prev(c, s+10, FF26['Core'])})/{prev(c, s+11, FFT)}", PCT, "The three add up to EPS growth"),
    ]
    for i, (k, lab, fn, fmt, how) in enumerate(L_): row(s + i, case + k, lab, fn, fmt, how, bold=k in ("gEPS", "EPS"))
    EPS[case] = REF[(case + "EPS", "FY29E")]
    r = s + len(L_) + 1
m.cell(r, 1, "Check: Base core PAT growth minus consensus (should be 0 with no adjustments)").font = NOTE
for k, y in enumerate(YR):
    m.cell(r, 3 + k, f"={REF[('BasegCo',y)]}-{REF[('cCore',y)]}").number_format = '0.00%'
m.column_dimensions["A"].width = 40; m.column_dimensions["G"].width = 62
for cc in "CDE": m.column_dimensions[cc].width = 11

# ================= Target =================
t = wb.create_sheet("Target")
t["A1"] = "Target: Dec-27 index = P/E x FY29 EPS"; t["A1"].font = H1
box(t, 2, "Multiplies each case's FY29 EPS by the P/E on Input. The grid shows the spread across P/Es without picking one.")
for j, h in enumerate(["Case", "FY27 EPS", "FY28 EPS", "FY29 EPS", "FY27-29 CAGR", "P/E (x)", "Dec-27 target", "vs today"], 1):
    c = t.cell(4, j, h); c.font = BOLD; c.fill = HEAD
for i, case in enumerate(CASES):
    rr = 5 + i; t.cell(rr, 1, case)
    for k, y in enumerate(YR): t.cell(rr, 2 + k, f"=Model!{REF[(case+'EPS', y)]}").number_format = BN
    t.cell(rr, 5, f"=(D{rr}/Input!$C$4)^(1/3)-1").number_format = PCT
    pe = ADJ[(case, "pe")]
    t.cell(rr, 6, f'=IF(ISNUMBER({pe}),{pe},"")').number_format = X
    t.cell(rr, 7, f'=IF(ISNUMBER({pe}),D{rr}*{pe},"enter P/E")').number_format = '#,##0'
    t.cell(rr, 8, f'=IF(ISNUMBER(G{rr}),G{rr}/Input!$C$5-1,"")').number_format = PCT
t["E9"] = "CAGR here is FY26 to FY29 (three years)"; t["E9"].font = NOTE
t["A10"] = "Grid: Dec-27 index for FY29 EPS x P/E"; t["A10"].font = BOLD
t["A11"] = "P/E"; t["A11"].font = BOLD
for i, case in enumerate(CASES):
    c = t.cell(11, 2 + i, case); c.font = BOLD; c.fill = HEAD
for j, pe in enumerate(range(14, 25)):
    rr = 12 + j; t.cell(rr, 1, pe).number_format = X
    for i in range(3): t.cell(rr, 2 + i, f"=$A{rr}*$D${5+i}").number_format = '#,##0'
pe = {x["sector"]: x for x in csv.DictReader(open(os.path.join(HERE, "../sector-weights/raw/nse200_sector_fwd_pe_dec16-26.csv")))}
t["A25"] = "Reference: NSE200 forward P/E each December (Bloomberg BEST; Dec Y on FY(Y+2) earnings, so Dec-27 on FY29 is the same basis)"; t["A25"].font = BOLD
ys = [k for k in pe["Total"] if k != "sector"]
for j, k in enumerate(ys):
    t.cell(26, 2 + j, k.capitalize()).font = BOLD
    inp(t.cell(27, 2 + j), float(pe["Total"][k]), X); inp(t.cell(28, 2 + j), float(pe["Total ex-Financials"][k]), X)
t["A27"] = "NSE200 total"; t["A28"] = "NSE200 ex-financials"
last = CL(1 + len(ys))
t["A30"] = "Average Dec16-Dec26"; t["B30"] = f"=AVERAGE(B27:{last}27)"
t["A31"] = "Min / Max"; t["B31"] = f"=MIN(B27:{last}27)"; t["C31"] = f"=MAX(B27:{last}27)"
t["A32"] = "Average Dec21-Dec26"; t["B32"] = f"=AVERAGE(G27:{last}27)"
for a in ("B30", "B31", "C31", "B32"): t[a].number_format = X
t.column_dimensions["A"].width = 30
for cc in "BCDEFGH": t.column_dimensions[cc].width = 12

# ================= placeholders in Sai's layout =================
d = wb.create_sheet("Nifty Data"); d.sheet_properties.tabColor = "999999"
d["A1"] = "PLACEHOLDER in the same cells as your Nifty Data sheet (Nifty 50, typed from photos 16 Dec). Delete after relinking."; d["A1"].font = NOTE
for blk, a, src in (("Next", NX0, "next"), ("Prev", PV0, "prev")):
    d.cell(a - 2, 1, f"Latest constituents | {blk}").font = BOLD
    for i, (s_, g) in enumerate(zip(SUB, GRP)):
        rr = a + i; d.cell(rr, 2, g); d.cell(rr, 3, s_)
        for met, off in MCOL.items():
            for y in range(7):
                v = L["Nifty50"][src]["rows"][i][{"Revenue": 0, "EBITDA": 7, "PAT": 14}[met] + y]
                if v is not None: d.cell(rr, off + 1 + y, v)
for met, off in MCOL.items():
    for y in range(7): d.cell(NX0 - 1, off + 1 + y, f"{met[:3]} {YEARS[y]}").font = BOLD
pf = wb.create_sheet("PFY27"); pf.sheet_properties.tabColor = "999999"
pf["A1"] = "PLACEHOLDER: Nifty names only, PAT in INR mn, in your PFY27 columns (A Include, B Ticker, C Name, F Final Sector, I-O Mar-23..Mar-29, AH free float). Delete after relinking."; pf["A1"].font = NOTE
for j, h in {1: "Include", 2: "Ticker", 3: "Security", 6: "Final Sector", 12: "Mar 2026", 34: "Free float"}.items(): pf.cell(2, j, h).font = BOLD
NIFTY = "ADE ADSEZ APHS APNT AXSB BJAUT BAF BJFIN BHE BHARTI CIPLA COAL DRRD EIM ETERNAL GRASIM HCLT HDFCB HDFCLIFE HNDL HUVR ICICIBC INDIGO INFO ITC JIOFIN JSTL KMB LT MM MSIL MAXHEALT NEST NTPC ONGC PWGR RELIANCE SBILIFE SHFL SBIN SUNP TCS TATACONS TMPV TATA TECHM TTAN TRENT UTCEM WPRO".split()
rows = {x["ticker"]: x for x in csv.DictReader(open(os.path.join(HERE, "../sector-weights/raw/nse100_companies_14dec.csv")))}
smap = {"Transport": "Transport & Logistics"}
for i, tk in enumerate(NIFTY):
    x = rows[tk]; rr = P0 + i
    pf.cell(rr, 1, 0 if tk in ("WPRO", "ADE") else 1); pf.cell(rr, 2, tk); pf.cell(rr, 3, x["name"])
    pf.cell(rr, 6, smap.get(x["sector"], x["sector"]))
    for k, key in enumerate(("ni26", "ni27", "ni28", "ni29")):
        if x[key]: pf.cell(rr, 12 + k, float(x[key]))
    pf.cell(rr, 34, float(x["ff_pct"]) / 100)

wb.save(os.path.join(HERE, "nifty-eps-template.xlsx")); print("saved")
