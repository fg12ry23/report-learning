"""Build raw CSVs and the workbook for historical index-constituent sums (Sai's Bloomberg file, photographed 16 Dec 2026)."""
import csv, sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from raw.transcribed_historical_constituents import D, SUB, SEC, GRP, COLS
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L

OUT = sys.argv[1]
os.makedirs(f"{OUT}/raw", exist_ok=True)
SHOT = {"NSE200": "nse200-historical-constituents-16dec.jpg", "NSE100": "nse100-historical-constituents-16dec.jpg", "Nifty50": "nifty50-historical-constituents-16dec.jpg"}

# long CSV
with open(f"{OUT}/raw/historical_constituents_long_16dec.csv", "w", newline="") as f:
    w = csv.writer(f)
    w.writerow(["index", "constituents_as_of", "sector", "group", "sub_sector", "metric", "pair", "fiscal_year", "inr_bn"])
    for idx, v in D.items():
        for s, g, sub, r in zip(SEC, GRP, SUB, v["rows"]):
            for (m, p, y), x in zip(COLS, r):
                asof = {"FY23-24": "Mar-2024", "FY24-25": "Mar-2025", "FY25-26": "Mar-2026"}[p]
                w.writerow([idx, asof, s, g, sub, m, p, y, "" if x is None else x])
# wide CSV per index (same layout as Sai's sheet)
for idx, v in D.items():
    with open(f"{OUT}/raw/{idx.lower()}_historical_constituents_16dec.csv", "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["sector", "group", "sub_sector"] + [f"{m[0]}{p}_{y}" for m, p, y in COLS])
        for s, g, sub, r in zip(SEC, GRP, SUB, v["rows"]):
            w.writerow([s, g, sub] + ["" if x is None else x for x in r])
        if v["total"]:
            w.writerow(["", "", "Total (as shown in screenshot)"] + v["total"])

H = Font(bold=True, color="FFFFFF"); HF = PatternFill("solid", fgColor="1F3A5F")
NOTE = PatternFill("solid", fgColor="FFF2CC"); B = Font(bold=True)
wb = Workbook(); ws = wb.active; ws.title = "README"
readme = [
 ("Historical index constituents: Revenue, EBITDA, PAT sums (NSE200, NSE100, Nifty 50)", True),
 ("", False),
 ("What this is", True),
 ("Sector and sub-sector sums of Revenue, EBITDA and PAT for the companies that were in each index at three dates: end-March 2024, 2025 and 2026. Source: Sai's Bloomberg file (Nifty.xlsx, 'Historical constituents'), photographed 16 Dec 2026 and transcribed by hand from the photos.", False),
 ("Units: INR bn (Bloomberg source units of INR mn divided by 1,000, as noted on Sai's sheet).", False),
 ("", False),
 ("Why it exists", True),
 ("Earlier work used one fixed set of companies (today's constituents) for every year. That flatters or distorts history, because the index then contained different companies. This data uses the companies actually in the index at each March end, so each year's growth is measured on the index as it stood then.", False),
 ("", False),
 ("How the two columns per pair work", True),
 ("Each block (for example Revenue FY24-25) has two columns. Both use the constituents at the end of the later year (here Mar-2025).", False),
 ("Earlier year (FY24): sum over companies whose next-year (FY25) number is not NA.", False),
 ("Later year (FY25): sum over companies whose previous-year (FY24) number is not NA.", False),
 ("So growth = later / earlier - 1 compares the same companies in both years. The FY24 value in the FY23-24 block and the FY24 value in the FY24-25 block differ because the constituent list changed.", False),
 ("", False),
 ("Worked example", True),
 ("NSE200 Revenue, Insurance: FY24-25 block shows 12,023 (FY24) and 12,101 (FY25), growth 0.6%. The FY25-26 block shows 2,505 (FY25) and 2,720 (FY26). The drop from 12,101 to 2,505 for the same year FY25 is a constituent change (LIC or a large insurer leaving the Mar-2026 list, or a reclassification), not a fall in revenue. Check this with Sai.", False),
 ("", False),
 ("Sheets", True),
 ("NSE200 / NSE100 / Nifty50: the numbers as on Sai's sheet, plus a growth block computed with formulas (later/earlier - 1). Growth is left blank where the earlier value is NA, zero or negative.", False),
 ("Checks: our sum of the 21 sub-sectors against the Total row in the photo. Differences of up to 3 are rounding (Excel shows rounded cells but sums the unrounded ones).", False),
 ("", False),
 ("Data notes", True),
 ("1. NSE100 photo does not show the Total row, so its totals here are our own sums and could not be checked against the sheet.", False),
 ("2. Index labels come from the order Sai listed them (NSE200, NSE100, Nifty 50) and the photo order. Cross-checks fit: the Nifty 50 sheet has no Auto Comps or Real Estate, OMCs vanish after Mar-2024 (BPCL left in Mar-2025), Digital appears from Mar-2025 (Zomato/Eternal joined) and Transport jumps in Mar-2026 (IndiGo joined).", False),
 ("3. Banks and Insurance have no EBITDA (shown blank), so EBITDA totals are effectively ex-banks and insurance; Revenue and PAT totals include them.", False),
 ("4. Digital (EBITDA, PAT) and Chemicals (PAT) are small or negative, so their growth rates are noisy.", False),
 ("5. Some numbers in the last PAT column were faint in the photos (e.g. NSE200 Transport 123, Utilities 761; NSE100 Transport 95). Totals reconcile, but re-check against the source file if any of these matter.", False),
 ("6. Raw CSVs (long and wide) are in raw/. The photos are in raw/screenshots/.", False),
]
for i, (t, b) in enumerate(readme, 1):
    c = ws.cell(i, 1, t); c.alignment = Alignment(wrap_text=True, vertical="top")
    if b: c.font = Font(bold=True, size=12 if i == 1 else 11)
ws.column_dimensions["A"].width = 130

chk = []
for idx, v in D.items():
    ws = wb.create_sheet(idx)
    ws["A1"] = f"{idx}: sums for index constituents at each March end (INR bn). Photo: raw/screenshots/{SHOT[idx]}"; ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = ("Plain English: each pair of columns is one year-on-year comparison on the same companies. Columns D-U are as on Sai's sheet. "
                "Columns W onward compute growth = later year / earlier year - 1 for each pair. Blank growth means the base was NA, zero or negative.")
    ws["A2"].fill = NOTE; ws["A2"].alignment = Alignment(wrap_text=True); ws.merge_cells("A2:AE2"); ws.row_dimensions[2].height = 32
    ws["A3"] = "Row 5 = metric and pair (constituents at end of later year). Row 6 = fiscal year. Earlier year uses companies with next-year data; later year uses companies with prior-year data."
    ws["A3"].font = Font(italic=True)
    hdr5 = ["Sector", "Group", "Sub-sector"] + [f"{m} {p}" for m, p, y in COLS] + [""] + [f"{m} {p} growth" for m in ("Revenue", "EBITDA", "PAT") for p in ("FY23-24", "FY24-25", "FY25-26")]
    hdr6 = ["", "", ""] + [y for m, p, y in COLS] + [""] + [f"FY{p[-2:]} yoy" for m in range(3) for p in ("FY23-24", "FY24-25", "FY25-26")]
    for j, (a, b) in enumerate(zip(hdr5, hdr6), 1):
        for r, t in ((5, a), (6, b)):
            c = ws.cell(r, j, t)
            if t: c.font = H; c.fill = HF; c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.row_dimensions[5].height = 30
    for i, (s, g, sub, row) in enumerate(zip(SEC, GRP, SUB, v["rows"])):
        r = 7 + i
        ws.cell(r, 1, s); ws.cell(r, 2, g); ws.cell(r, 3, sub)
        for j, x in enumerate(row):
            c = ws.cell(r, 4 + j, x); c.number_format = '#,##0;(#,##0)'
    tr = 7 + 21
    ws.cell(tr, 3, "Total (our sum)").font = B
    for j in range(18):
        col = L(4 + j); c = ws.cell(tr, 4 + j, f"=SUM({col}7:{col}{tr-1})"); c.font = B; c.number_format = '#,##0;(#,##0)'
    # growth
    for r in range(7, tr + 1):
        for k in range(9):
            e, l = L(4 + 2 * k), L(5 + 2 * k)
            c = ws.cell(r, 23 + k, f'=IF(AND(ISNUMBER({e}{r}),ISNUMBER({l}{r}),N({e}{r})>0),{l}{r}/{e}{r}-1,"")')
            c.number_format = '0.0%'
            if r == tr: c.font = B
    ws.cell(tr + 2, 1, "Worked example").font = B
    ws.cell(tr + 3, 1, f"Total revenue growth for FY25 is cell X{tr} = G{tr}/F{tr}-1. F (FY24) and G (FY25) both cover the Mar-2025 constituents, so the growth compares the same companies.")
    ws.freeze_panes = "D7"
    ws.column_dimensions["A"].width = 14; ws.column_dimensions["B"].width = 12; ws.column_dimensions["C"].width = 20
    for j in range(4, 33): ws.column_dimensions[L(j)].width = 10
    ws.column_dimensions["V"].width = 2
    chk.append((idx, v["total"], tr))

ws = wb.create_sheet("Checks")
ws["A1"] = "Check: our sum of the 21 sub-sectors vs the Total row in the photo (INR bn)"; ws["A1"].font = Font(bold=True, size=12)
ws["A2"] = "Plain English: if the transcription is right, the difference should be within a few units (rounding). NSE100 has no total in the photo, so it cannot be checked."; ws["A2"].fill = NOTE
ws.cell(4, 1, "Index"); ws.cell(4, 2, "Row")
for j, (m, p, y) in enumerate(COLS): ws.cell(4, 3 + j, f"{m[0]} {p} {y}")
for c in ws[4]: c.font = H; c.fill = HF
r = 5
for idx, tot, tr in chk:
    ws.cell(r, 1, idx); ws.cell(r, 2, "Our sum")
    for j in range(18): ws.cell(r, 3 + j, f"='{idx}'!{L(4+j)}{tr}").number_format = '#,##0'
    ws.cell(r + 1, 1, idx); ws.cell(r + 1, 2, "Photo total")
    ws.cell(r + 2, 1, idx); ws.cell(r + 2, 2, "Difference")
    for j in range(18):
        if tot:
            ws.cell(r + 1, 3 + j, tot[j]).number_format = '#,##0'
            ws.cell(r + 2, 3 + j, f"={L(3+j)}{r}-{L(3+j)}{r+1}")
        else:
            ws.cell(r + 1, 3 + j, "n/a")
    r += 4
ws.column_dimensions["A"].width = 10; ws.column_dimensions["B"].width = 12
wb.save(f"{OUT}/historical-constituents.xlsx")
print("ok")
