"""Build workbook + CSVs for latest-constituent sums (history + consensus FY27E-FY29E), Sai's Bloomberg 'Nifty Data' sheet, photographed 16 Dec 2026."""
import csv, sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from raw.transcribed_latest_constituents import L, YEARS
from raw.transcribed_historical_constituents import D, SUB, SEC, GRP
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as CL

OUT = sys.argv[1]
MET = ["Revenue", "EBITDA", "PAT"]
SHOT = {"NSE200": "nse200-latest-constituents-16dec.jpg", "NSE100": "nse100-latest-constituents-16dec.jpg", "Nifty50": "nifty50-latest-constituents-16dec.jpg"}

with open(f"{OUT}/raw/latest_constituents_long_16dec.csv", "w", newline="") as f:
    w = csv.writer(f)
    w.writerow(["index", "block", "sector", "group", "sub_sector", "metric", "fiscal_year", "inr_bn"])
    for idx in L:
        for blk in ("next", "prev"):
            for s, g, sub, r in zip(SEC, GRP, SUB, L[idx][blk]["rows"]):
                for k, x in enumerate(r):
                    w.writerow([idx, blk, s, g, sub, MET[k // 7], YEARS[k % 7], "" if x is None else x])
for idx in L:
    with open(f"{OUT}/raw/{idx.lower()}_latest_constituents_16dec.csv", "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["block", "sector", "group", "sub_sector"] + [f"{m}_{y}" for m in MET for y in YEARS])
        for blk in ("next", "prev"):
            for s, g, sub, r in zip(SEC, GRP, SUB, L[idx][blk]["rows"]):
                w.writerow([blk, s, g, sub] + ["" if x is None else x for x in r])
            w.writerow([blk, "", "", "Total (as shown in screenshot)"] + ["" if x is None else x for x in L[idx][blk]["total"]])

H = Font(bold=True, color="FFFFFF"); HF = PatternFill("solid", fgColor="1F3A5F")
NOTE = PatternFill("solid", fgColor="FFF2CC"); B = Font(bold=True); NF = '#,##0;(#,##0)'
wb = Workbook(); ws = wb.active; ws.title = "README"
readme = [
 ("Latest index constituents: Revenue, EBITDA, PAT sums, FY23 to FY29E (NSE200, NSE100, Nifty 50)", True),
 ("", False),
 ("What this is", True),
 ("Sub-sector sums for the companies in each index today (Sai's 'Latest constituents'), for actuals FY23-FY26 and Bloomberg consensus FY27E-FY29E. Source: Sai's Bloomberg file (Nifty.xlsx, sheet 'Nifty Data'), photographed 16 Dec 2026 and typed in by hand. Units: INR bn (INR mn / 1,000).", False),
 ("", False),
 ("The two blocks", True),
 ("Next: each year's sum covers companies whose next-year number is not NA. Use it as the base (denominator) of growth.", False),
 ("Prev: each year's sum covers companies whose previous-year number is not NA. Use it as the numerator of growth. Prev has no FY23 because there is no FY22 in the file.", False),
 ("Growth in year t = Prev(t) / Next(t-1) - 1. Both sides cover the same companies, so companies with missing years do not distort growth.", False),
 ("", False),
 ("Worked example", True),
 ("NSE200 PAT FY27E growth = Prev FY27E 16,388 / Next FY26 14,220 - 1 = 15.2%.", False),
 ("", False),
 ("Sheets", True),
 ("NSE200 / NSE100 / Nifty50: Next block, Prev block, then a Growth block built with formulas. Blank growth means the base is NA, zero or negative.", False),
 ("Compare: total growth on the latest constituents vs the point-in-time (historical) constituents for FY24-FY26, from historical-constituents.xlsx. The gap shows how much using today's index list changes past growth.", False),
 ("Checks: our sum of the 21 sub-sectors vs the Total row in each photo. All within ±3 (rounding of displayed cells).", False),
 ("", False),
 ("Data notes", True),
 ("1. Banks EBITDA is NA for FY23-FY26 but shows numbers for FY27E-FY29E (NSE200 Next: 2,203 / 982 / 1,081). A few banks seem to carry an EBITDA estimate. This lifts EBITDA totals from FY27E; total EBITDA growth for FY28E onward includes these banks. Safer to read EBITDA ex-financials.", False),
 ("2. NBFC EBITDA drops sharply in FY27E (NSE200 Next 4,290 in FY26 to 2,444 in FY27E): fewer NBFCs have EBITDA estimates than actuals. Same caution.", False),
 ("   Because of notes 1 and 2, total EBITDA growth for FY27E is understated (NSE200 3.2%). Ex-financials (Group = Financials removed) EBITDA growth, Prev(t)/Next(t-1)-1: NSE200 FY27E 14.9% (19,304/16,807), FY28E 13.7% (21,978/19,326), FY29E 10.4% (24,271/21,978); NSE100 15.9%, 12.0%, 9.9%; Nifty 50 17.9%, 10.1%, 9.5%.", False),
 ("3. Insurance EBITDA is tiny or NA; Insurance PAT on NSE200 is 646 in FY26 and is small next to its revenue.", False),
 ("4. Nifty 50 has no Auto Comps, OMCs, Real Estate or Utility Equipment among current members; NSE100 has no Utility Equipment.", False),
 ("5. The rightmost columns in the photos were faint (last PAT columns). Totals reconcile, but re-check any single cell you quote.", False),
 ("6. Next FY29E and Prev FY29E are identical in every photo (no FY30 in the file), so FY29E 'Next' is not a strict next-year filter.", False),
]
for i, (t, b) in enumerate(readme, 1):
    c = ws.cell(i, 1, t); c.alignment = Alignment(wrap_text=True, vertical="top")
    if b: c.font = Font(bold=True, size=12 if i == 1 else 11)
ws.column_dimensions["A"].width = 130

def header(ws, r, label):
    ws.cell(r, 1, label).font = Font(bold=True, size=11)
    hdr = ["Sector", "Group", "Sub-sector"] + [f"{m} {y}" for m in MET for y in YEARS]
    for j, t in enumerate(hdr, 1):
        c = ws.cell(r + 1, j, t); c.font = H; c.fill = HF; c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.row_dimensions[r + 1].height = 30

info = {}
for idx in L:
    ws = wb.create_sheet(idx)
    ws["A1"] = f"{idx}, latest constituents (INR bn). Photo: raw/screenshots/{SHOT[idx]}"; ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = ("Plain English: block 1 (Next) is the base for growth, block 2 (Prev) is the numerator. Block 3 divides Prev in year t by Next in year t-1, "
                "so each growth rate compares the same companies. Columns run Revenue FY23-FY29E, then EBITDA, then PAT.")
    ws["A2"].fill = NOTE; ws["A2"].alignment = Alignment(wrap_text=True); ws.merge_cells("A2:X2"); ws.row_dimensions[2].height = 32
    rows = {}
    r0 = 4
    for blk, label in (("next", "Block 1: Next (companies with next-year data)"), ("prev", "Block 2: Prev (companies with prior-year data)")):
        header(ws, r0, label)
        for i, (s, g, sub, row) in enumerate(zip(SEC, GRP, SUB, L[idx][blk]["rows"])):
            r = r0 + 2 + i
            ws.cell(r, 1, s); ws.cell(r, 2, g); ws.cell(r, 3, sub)
            for j, x in enumerate(row): ws.cell(r, 4 + j, x).number_format = NF
        tr = r0 + 2 + 21
        ws.cell(tr, 3, "Total (our sum)").font = B
        for j in range(21):
            col = CL(4 + j); c = ws.cell(tr, 4 + j, f"=SUM({col}{r0+2}:{col}{tr-1})"); c.font = B; c.number_format = NF
        rows[blk] = (r0 + 2, tr); r0 = tr + 3
    header(ws, r0, "Block 3: Growth = Prev(t) / Next(t-1) - 1")
    ws.cell(r0 + 1, 4, "FY23 (n/a)")
    nx0, ntr = rows["next"]; pv0, ptr = rows["prev"]
    for i in range(22):
        r = r0 + 2 + i; nr = nx0 + i; pr = pv0 + i
        if i < 21:
            ws.cell(r, 1, SEC[i]); ws.cell(r, 2, GRP[i]); ws.cell(r, 3, SUB[i])
        else:
            ws.cell(r, 3, "Total").font = B
        for m in range(3):
            for y in range(1, 7):
                j = 4 + m * 7 + y; n = CL(j - 1); p = CL(j)
                c = ws.cell(r, j, f'=IF(AND(ISNUMBER({n}{nr}),ISNUMBER({p}{pr}),N({n}{nr})>0),{p}{pr}/{n}{nr}-1,"")')
                c.number_format = '0.0%'
                if i == 21: c.font = B
    info[idx] = (ntr, ptr, r0 + 2 + 21)
    ws.freeze_panes = "D4"
    ws.column_dimensions["A"].width = 14; ws.column_dimensions["B"].width = 12; ws.column_dimensions["C"].width = 20
    for j in range(4, 25): ws.column_dimensions[CL(j)].width = 10

# Compare sheet (values computed here; formulas shown in words)
ws = wb.create_sheet("Compare")
ws["A1"] = "Total growth: latest constituents vs point-in-time (historical) constituents"; ws["A1"].font = Font(bold=True, size=12)
ws["A2"] = ("Plain English: 'Latest' = Prev(t)/Next(t-1)-1 from this workbook. 'Point-in-time' = later/earlier-1 within each year pair from historical-constituents.xlsx "
            "(index members at end of year t). Gap = latest minus point-in-time, in percentage points. A positive gap means today's index list makes past growth look better than the index actually delivered.")
ws["A2"].fill = NOTE; ws["A2"].alignment = Alignment(wrap_text=True); ws.merge_cells("A2:L2"); ws.row_dimensions[2].height = 45
hdr = ["Index", "Metric", "Year", "Latest: Next(t-1)", "Latest: Prev(t)", "Latest growth", "Point-in-time: earlier", "Point-in-time: later", "Point-in-time growth", "Gap (pp)"]
for j, t in enumerate(hdr, 1):
    c = ws.cell(4, j, t); c.font = H; c.fill = HF; c.alignment = Alignment(wrap_text=True, horizontal="center")
ws.row_dimensions[4].height = 30
r = 5; cmp = []
for idx in L:
    hist = D[idx]["rows"]
    for m in range(3):
        for y, yr in ((1, "FY24"), (2, "FY25"), (3, "FY26")):
            nx = sum(x[m * 7 + y - 1] or 0 for x in L[idx]["next"]["rows"])
            pv = sum(x[m * 7 + y] or 0 for x in L[idx]["prev"]["rows"])
            k = m * 6 + (y - 1) * 2
            he = sum(x[k] or 0 for x in hist); hl = sum(x[k + 1] or 0 for x in hist)
            g1 = pv / nx - 1; g2 = hl / he - 1
            vals = [idx, MET[m], yr, nx, pv, f"=E{r}/D{r}-1", he, hl, f"=H{r}/G{r}-1", f"=(F{r}-I{r})*100"]
            for j, v in enumerate(vals, 1):
                c = ws.cell(r, j, v)
                c.number_format = '0.0%' if j in (6, 9) else ('0.0' if j == 10 else NF)
            cmp.append((idx, MET[m], yr, g1, g2)); r += 1
ws["A" + str(r + 1)] = "Totals are our sums of the 21 sub-sectors (within ±3 of Sai's totals). EBITDA excludes banks and insurance in both sets for FY24-FY26."
for j, wdt in enumerate([10, 9, 7, 14, 14, 11, 16, 16, 14, 10], 1): ws.column_dimensions[CL(j)].width = wdt

ws = wb.create_sheet("Checks")
ws["A1"] = "Check: our sum of 21 sub-sectors vs the Total row in the photo (INR bn)"; ws["A1"].font = Font(bold=True, size=12)
ws["A2"] = "Plain English: differences within a few units are rounding. Bigger gaps would mean a typing error."; ws["A2"].fill = NOTE
ws.cell(4, 1, "Index"); ws.cell(4, 2, "Block"); ws.cell(4, 3, "Row")
for j in range(21): ws.cell(4, 4 + j, f"{MET[j//7][0]} {YEARS[j%7]}")
for c in ws[4]: c.font = H; c.fill = HF
r = 5
for idx in L:
    ntr, ptr, _ = info[idx]
    for blk, tr in (("next", ntr), ("prev", ptr)):
        tot = L[idx][blk]["total"]
        for lab in ("Our sum", "Photo total", "Difference"): ws.cell(r + ["Our sum", "Photo total", "Difference"].index(lab), 1, idx); ws.cell(r + ["Our sum", "Photo total", "Difference"].index(lab), 2, blk); ws.cell(r + ["Our sum", "Photo total", "Difference"].index(lab), 3, lab)
        for j in range(21):
            ws.cell(r, 4 + j, f"='{idx}'!{CL(4+j)}{tr}").number_format = NF
            if tot[j] is not None:
                ws.cell(r + 1, 4 + j, tot[j]).number_format = NF
                ws.cell(r + 2, 4 + j, f"={CL(4+j)}{r}-{CL(4+j)}{r+1}")
        r += 4
wb.save(f"{OUT}/latest-constituents.xlsx")
for c in cmp: print(c[0], c[1], c[2], f"latest {c[3]*100:.1f}% pit {c[4]*100:.1f}% gap {(c[3]-c[4])*100:.1f}")
