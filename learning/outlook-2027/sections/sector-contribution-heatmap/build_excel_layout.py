import os, sys, numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
HERE = os.path.dirname(os.path.abspath(__file__))
sys.argv = [sys.argv[0], "3"]
exec(open(os.path.join(HERE, "build_area.py")).read().split("fig, axes")[0])
GA, GB = grp(A), grp(B)
wb = Workbook(); ws = wb.active; ws.title = "Chart data"
ws.append(["Year", "Basis", "Financials", "Core", "Commodities", "Total PAT growth", "Label height (helper)"])
for c in ws[1]: c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="DDEBF7")
def put(year, basis, v):
    r = ws.max_row + 1
    ws.append([year, basis] + [round(float(x), 1) for x in v])
    ws.cell(r, 6, f"=SUM(C{r}:E{r})")
    ws.cell(r, 7, f"=SUMIF(C{r}:E{r},\">0\")+1")
for j, y in enumerate(YRS):
    if j < 3:
        put(y, "At the time", GA[:, j]); put(None, "Today's", GB[:, j])
    else:
        put(y, None, GB[:, j])
    if j < 5: ws.append([])
for col, w in zip("ABCDEFG", (8, 12, 11, 9, 13, 16, 20)): ws.column_dimensions[col].width = w
ws["I1"] = "Steps"; ws["I1"].font = Font(bold=True)
steps = ["1. Select A1:E15 (both label columns + three buckets). Insert > Column > Stacked Column.",
         "2. Excel reads columns A and B as a two-level axis: FY24 with 'At the time' and 'Today's' under it. Blank rows become the gaps between years.",
         "3. Format any bar > Gap Width about 10-20%. Negative values stack below zero automatically.",
         "4. Totals on top: right-click chart > Select Data > Add series 'Label height' = G2:G15. Change its chart type to Line, set No line and No marker.",
         "5. Add data labels to that series > Format labels > Label contains: Value From Cells = F2:F15; untick Value; position Above.",
         "6. Colours: Financials blue, Core green, Commodities orange. Add labels inside bars (Data Labels > Center) if wanted.",
         "7. Divider: Insert > Shapes > line, dashed, between FY26 and FY27E."]
for i, s in enumerate(steps, 2): ws.cell(i, 9, s)
ws.column_dimensions["I"].width = 110
wb.save(os.path.join(HERE, "nse200-contribution-excel-chart-data.xlsx")); print(ws.max_row)
