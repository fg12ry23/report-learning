import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from data import *
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
H = Font(bold=True, color='FFFFFF'); HF = PatternFill('solid', fgColor='1F3A5F'); NOTE = PatternFill('solid', fgColor='FFF2CC')
def sheet(wb, name, title, how, hdr, rows, fmt=None):
    ws = wb.create_sheet(name); ws['A1'] = title; ws['A1'].font = Font(bold=True, size=12)
    ws['A2'] = how; ws['A2'].fill = NOTE; ws['A2'].alignment = Alignment(wrap_text=True, vertical='top'); ws.merge_cells('A2:H2'); ws.row_dimensions[2].height = 75
    for j, v in enumerate(hdr): c = ws.cell(4, 1 + j, v); c.font = H; c.fill = HF; c.alignment = Alignment(wrap_text=True, horizontal='center')
    for i, r in enumerate(rows):
        for j, v in enumerate(r):
            c = ws.cell(5 + i, 1 + j, v)
            if fmt and j < len(fmt) and fmt[j]: c.number_format = fmt[j]
    ws.column_dimensions['A'].width = 24
    for col in 'BCDEFGH': ws.column_dimensions[col].width = 14
wb = Workbook(); ws = wb.active; ws.title = 'README'
for i, t in enumerate([
 'Decomposition visuals A-D (Nifty), 17 Dec 2026',
 'Data: Sai\'s Bloomberg Nifty.xlsx sums (data/index-constituents/). FY24-26 = index members at each March end (point-in-time pairs). FY27E-29E = today\'s members, consensus, growth = Prev(t) vs Next(t-1). Full profits, INR bn.',
 'Framing (agreed with Sai): history shows how profit growth evolved for the index as it was; consensus shows how it is expected to evolve for the index as it is now. For the Nifty the switch of member list moves past growth by under 1pp a year.',
 'Profit change of a sub-sector in a year = its later-year PAT minus its earlier-year PAT, same companies (history: within the year pair; consensus: Prev(t) - Next(t-1)).',
 'Sheets: A_delivered_vs_expected, B_next50, B_next50_FY27_bridge, C_heatmap, D_narrowness. Each sheet has a box saying how each column is calculated.',
 'Limits: full profits, not free-float (free-float check in sections/nifty-scenarios/free-float-check/ moves group shares by ~2pp). NSE100 history total row was not in the photo, so Next 50 history rests on our sum of NSE100 sub-sectors.'], 1):
    c = ws.cell(i, 1, t); c.alignment = Alignment(wrap_text=True); c.font = Font(bold=(i == 1), size=12 if i == 1 else 11)
ws.column_dimensions['A'].width = 140
a, h, f = chart_a()
sheet(wb, 'A_delivered_vs_expected', 'Chart A: each sub-sector\'s share of the Nifty profit increase, FY24-26 actual vs FY27E-29E consensus',
      f'Hist change = sum of the sub-sector\'s profit change over FY24, FY25, FY26. Hist share = hist change / total hist change ({h:,} bn). Consensus change = sum over FY27E, FY28E, FY29E; share = / total ({f:,} bn). Worked example: Banks 882 / 2,396 = 36.8%; 1,299 / 4,310 = 30.1%.',
      ['Sub-sector', 'Group', 'Hist change FY24-26, bn', 'Consensus change FY27-29E, bn', 'Hist share', 'Consensus share', 'Shift, pp'],
      [(s, g, hv, fv, hs, fs, (fs - hs) * 100) for s, g, hv, fv, hs, fs in sorted(a, key=lambda z: -z[5])], [None, None, '#,##0', '#,##0', '0.0%', '0.0%', '0.0'])
b = chart_b()
sheet(wb, 'B_next50', 'Chart B: Nifty 50 vs Next 50 (NSE100 minus Nifty 50) PAT growth',
      'Next 50 earlier/later = NSE100 sum minus Nifty 50 sum for the same year pair (history) or Prev/Next block (consensus). Growth = later / earlier - 1. Worked example FY27E: Next 50 = (13,165 - 9,692) / (11,413 - 7,983) - 1 = 3,473 / 3,430 - 1 = 1.3%.',
      ['Year', 'Nifty earlier', 'Nifty later', 'Nifty growth', 'Next 50 earlier', 'Next 50 later', 'Next 50 growth'],
      [(y, a0, a1, a1 / a0 - 1, b0, b1, b1 / b0 - 1) for y, a0, a1, b0, b1 in b], [None, '#,##0', '#,##0', '0.0%', '#,##0', '#,##0', '0.0%'])
sheet(wb, 'B_next50_FY27_bridge', 'Chart B right panel: Next 50 profit change in FY27E by sub-sector',
      'Next 50 change = NSE100 sub-sector change (Prev FY27E - Next FY26) minus Nifty 50 sub-sector change. OMCs: NSE100 has BPCL/IOCL-type names that are not in the Nifty, and consensus has their FY27 profit falling.',
      ['Sub-sector', 'Next 50 change FY27E, bn'], sorted(chart_b_subs('FY27E'), key=lambda z: z[1]), [None, '#,##0'])
c = chart_c()
sheet(wb, 'C_heatmap', 'Chart C: contribution to Nifty PAT growth by sub-sector, pp',
      'Contribution = sub-sector profit change / last year\'s total Nifty PAT x 100. Columns add up to total PAT growth. Same numbers as Sai\'s dashboard "Each sub-sector\'s contribution" (point-in-time for FY24-26, today\'s members for FY27E-29E).',
      ['Sub-sector'] + ALLY, [(s, *[round(v, 2) for v in c[s]]) for s in sorted(c, key=lambda s: -sum(c[s]))])
rows = []
for idx in ('Nifty50', 'NSE200'):
    for y, g, net, n, t3, ng in chart_d(idx): rows.append((idx, y, g, net, ng, n, t3))
sheet(wb, 'D_narrowness', 'Chart D: how many sub-sectors make up 80% of the year\'s profit gains',
      'Gross gains = sum of profit changes of sub-sectors whose profit rose. Sort them biggest first and count until the running total reaches 80% of gross gains. Top-3 share = three biggest gains / gross gains. Uses gross gains, not net change, because in weak years (FY25) gains and losses offset.',
      ['Index', 'Year', 'Gross gains, bn', 'Net change, bn', 'Sub-sectors with gains', 'Needed for 80%', 'Top-3 share'], rows, [None, None, '#,##0', '#,##0', '0', '0', '0%'])
wb.save(os.path.dirname(os.path.abspath(__file__)) + '/decomposition-visuals.xlsx'); print('ok')
