import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from model import *
from decomp import pit, lat
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as CL
HERE = os.path.dirname(os.path.abspath(__file__))
H = Font(bold=True, color='FFFFFF'); HF = PatternFill('solid', fgColor='1F3A5F'); NOTE = PatternFill('solid', fgColor='FFF2CC'); INP = PatternFill('solid', fgColor='DDEBF7'); B = Font(bold=True)
def hdr(ws, r, vals, c0=1):
    for j, v in enumerate(vals):
        c = ws.cell(r, c0 + j, v); c.font = H; c.fill = HF; c.alignment = Alignment(horizontal='center', wrap_text=True)
def note(ws, cell, text, rng, h=45):
    ws[cell] = text; ws[cell].fill = NOTE; ws[cell].alignment = Alignment(wrap_text=True, vertical='top'); ws.merge_cells(rng); ws.row_dimensions[ws[cell].row].height = h
wb = Workbook(); ws = wb.active; ws.title = 'README'
txt = [
 ('Nifty Dec-2027 bear / base / bull, built from the index-constituent profit data', True), ('', False),
 ('What we test', True), ('How much of consensus Nifty profit growth for FY27-28 rests on commodities and on a core-margin recovery, and what the Nifty is worth in Dec-2027 if those pieces do or do not come through.', False), ('', False),
 ('Data used', True),
 ('1. Sai\'s Bloomberg Nifty.xlsx (16 Dec 2026): Revenue/EBITDA/PAT sums by sub-sector. History = index members at each March end (point-in-time); FY27E-29E = today\'s members (consensus). Folder learning/outlook-2027/data/index-constituents/.', False),
 ('2. NSE: Nifty 50 close 25,935.35 and trailing P/E 21.13 on 8 Dec 2026 (tests/test-07 raw).', False),
 ('3. NSE200 P/E each December on next fiscal year\'s consensus profit, Dec-16 to Dec-26 (Sai\'s SectorWts sheet; sections/sector-weights/raw).', False), ('', False),
 ('Method, step by step', True),
 ('Step 1. Split Nifty PAT growth each year into financials, commodities (energy, OMCs, metals) and core (everything else). Contribution = change in that group\'s PAT / last year\'s total PAT. Same companies in both years.', False),
 ('Step 2. Split core PAT growth into sales growth x margin effect x below-EBITDA effect: (1+sales)(1+margin)(1+below)-1 = core PAT growth.', False),
 ('Step 3. FY27E EPS: NSE trailing EPS = 25,935 / 21.13 = 1,227. Trailing 12 months to Sep-26 sit about halfway between FY26 and FY27, so FY27E EPS = 1,227 x (1 + FY27 growth)^0.5 = 1,352 on consensus.', False),
 ('Step 4. FY28E EPS = FY27E EPS x (1 + FY28 PAT growth). Each case changes only the pieces named below; everything else is consensus.', False),
 ('Step 5. Dec-2027 target = FY28E EPS x P/E. P/E convention matches the history: each December on the following fiscal year (Dec-26 on FY27, Dec-27 on FY28).', False), ('', False),
 ('The three cases', True)] + [(f'{n}: {SCEN[n]["why"]}.', False) for n in SCEN] + [('', False),
 ('Sheets', True),
 ('Scenarios: inputs (blue cells can be changed), the calculation with formulas, and a sensitivity grid of target vs P/E.', False),
 ('Decomposition: sections 1-3 of Sai\'s dashboard recomputed for all three indices (point-in-time FY24-26 and today\'s members FY24-FY29E). Use it to check the dashboard.', False),
 ('Subsector_contrib: each sub-sector\'s contribution to PAT growth, in pp, same layout as the dashboard.', False),
 ('PE_history: the multiples behind the bear/base/bull P/E.', False), ('', False),
 ('Data notes and limits', True),
 ('1. Index EPS is free-float weighted; these sums are total profits. Growth rates are used as a proxy for Nifty EPS growth. The FY27E level is anchored to NSE\'s own trailing EPS, which limits the error to growth, not level.', False),
 ('2. The NSE200 P/E history is used for the Nifty: NSE200 is 19.1x on FY27 today vs our 19.2x for the Nifty, so the two are close now, but they may not have been in every year.', False),
 ('3. Banks carry EBITDA estimates only from FY27E, and NBFC EBITDA coverage drops in FY27E. Neither touches the core, so the core margin numbers here are clean.', False),
 ('4. The bear case haircut on FY27 commodities assumes the second half of FY27 can still disappoint; half of FY27 is already reported, so this may be too harsh for FY27 and is better read as "commodity profit gives back gains by FY28".', False),
 ('5. The cases use levels already seen in the data (margin falls like FY26-27, P/E averages of past runs). They are not forecasts of commodity prices or rates.', False),
]
for i, (t, b) in enumerate(txt, 1):
    c = ws.cell(i, 1, t); c.alignment = Alignment(wrap_text=True, vertical='top')
    if b: c.font = Font(bold=True, size=12 if i == 1 else 11)
ws.column_dimensions['A'].width = 140

# Scenarios
ws = wb.create_sheet('Scenarios')
ws['A1'] = 'Nifty Dec-2027 target: bear / base / bull'; ws['A1'].font = Font(bold=True, size=12)
note(ws, 'A2', 'Plain English: blue cells are inputs. Everything below row 20 is a formula, so changing a blue cell updates the target. INR bn for profits; EPS in index points.', 'A2:F2', 30)
inputs = [
 ('Nifty 50 close, 8 Dec 2026 (NSE)', NIFTY_NOW), ('Nifty trailing P/E (NSE)', PE_TTM), ('Trailing EPS = close / P/E', '=B5/B6'),
 ('FY26 PAT, Nifty, base for FY27 growth (Next FY26)', cons['pat26_next']), ('FY27E PAT consensus (Prev FY27E)', cons['pat27']), ('FY28E PAT consensus (Prev FY28E)', cons['pat28']),
 ('Commodities PAT FY26 (Next FY26)', cons['comm26']), ('Commodities PAT FY27E (Prev FY27E)', cons['comm27']),
 ('Commodities contribution, FY24-26 average (point-in-time), share of prior PAT', COMM_HIST_AVG),
 ('Core revenue FY28E', cons['core_rev28']), ('Core EBITDA margin FY27E (Next FY27E)', m27), ('Core EBITDA margin FY28E consensus', m28c),
 ('Core PAT / core EBITDA, FY28E consensus', pat_to_ebitda28), ('Core PAT FY28E consensus', cons['core_pat28'])]
hdr(ws, 4, ['Input', 'Value'])
for i, (lab, v) in enumerate(inputs):
    r = 5 + i; ws.cell(r, 1, lab); c = ws.cell(r, 2, v); c.fill = INP if not str(v).startswith('=') else PatternFill()
    c.number_format = '0.0%' if r in (13, 15, 16, 17) else '#,##0.00' if r in (5, 6, 7) else '#,##0'
hdr(ws, 21, ['Scenario choice', 'Bear', 'Base', 'Bull'])
ws.cell(22, 1, 'FY28 core margin change, bps')
for j, v in enumerate([-88, 0, '=(B16-B15)*10000']): c = ws.cell(22, 2 + j, v); c.fill = INP; c.number_format = '0'
ws.cell(23, 1, 'FY27 commodity profit at FY24-26 average? (1 = yes, 0 = consensus)')
for j, v in enumerate([1, 0, 0]): ws.cell(23, 2 + j, v).fill = INP
ws.cell(24, 1, 'P/E in Dec-27 on FY28E')
for j, v in enumerate([PE_PRE, '=B5/(B7*(1+B9/B8-1)^0.5)', PE_POST]): c = ws.cell(24, 2 + j, v); c.fill = INP; c.number_format = '0.0'
ws.cell(25, 1, 'Why'); [ws.cell(25, 2 + j, SCEN[n]['why']) for j, n in enumerate(SCEN)]
for j in range(3): ws.cell(25, 2 + j).alignment = Alignment(wrap_text=True, vertical='top')
ws.row_dimensions[25].height = 75
hdr(ws, 27, ['Calculation', 'Bear', 'Base', 'Bull'])
calc = [
 ('FY27 commodity cut, INR bn = flag x ((comm FY27E - comm FY26) - avg x FY26 PAT)', '={c}23*(($B$12-$B$11)-$B$13*$B$8)', '#,##0'),
 ('FY27 PAT', '=$B$9-{c}28', '#,##0'), ('FY27 PAT growth', '={c}29/$B$8-1', '0.0%'),
 ('FY28 core EBITDA margin = FY27 margin + change', '=$B$15+{c}22/10000', '0.00%'),
 ('FY28 core PAT = core revenue x margin x PAT/EBITDA', '=$B$14*{c}31*$B$17', '#,##0'),
 ('FY28 PAT = consensus - core shortfall - FY27 commodity cut', '=$B$10-($B$18-{c}32)-{c}28', '#,##0'),
 ('FY28 PAT growth', '={c}33/{c}29-1', '0.0%'),
 ('FY27E EPS = trailing EPS x (1+FY27 growth)^0.5', '=$B$7*(1+{c}30)^0.5', '#,##0'),
 ('FY28E EPS', '={c}35*(1+{c}34)', '#,##0'),
 ('Dec-2027 target = FY28E EPS x P/E', '={c}36*{c}24', '#,##0'),
 ('Change from 8 Dec 2026 close', '={c}37/$B$5-1', '0.0%')]
for i, (lab, f, nf) in enumerate(calc):
    r = 28 + i; ws.cell(r, 1, lab)
    for j, c in enumerate('BCD'):
        x = ws.cell(r, 2 + j, f.format(c=c)); x.number_format = nf
        if r in (37, 38): x.font = B
ws.cell(40, 1, 'Worked example (base): FY28 core PAT = 37,708 x 21.46% x 0.537 = 4,348 vs consensus 4,499, so FY28 PAT = 10,902 - 151 = 10,751, growth 10.9%. EPS 1,352 x 1.109 = 1,500; x 19.2 = 28,800.')
ws.cell(41, 1, 'Check: today\'s Nifty on consensus FY28E EPS (bull EPS) = 25,935 / 1,521 = 17.0x, the 2016-19 average. If consensus is right, the market already prices the bear multiple.')
hdr(ws, 43, ['Sensitivity: Dec-27 target', 'Bear EPS', 'Base EPS', 'Bull EPS'])
ws.cell(44, 1, 'FY28E EPS'); [ws.cell(44, 2 + j, f'={c}36') for j, c in enumerate('BCD')]
for j in range(3): ws.cell(44, 2 + j).number_format = '#,##0'
for i, pe in enumerate(range(16, 24)):
    r = 45 + i; ws.cell(r, 1, pe).number_format = '0.0"x"'
    for j, c in enumerate('BCD'): ws.cell(r, 2 + j, f'={c}$44*$A{r}').number_format = '#,##0'
ws.column_dimensions['A'].width = 70
for c in 'BCD': ws.column_dimensions[c].width = 32

# Decomposition
ws = wb.create_sheet('Decomposition')
ws['A1'] = 'Sai\'s dashboard, sections 1-3, recomputed from the typed-in data (%, contributions in pp)'; ws['A1'].font = Font(bold=True, size=12)
note(ws, 'A2', 'Plain English: point-in-time = members at each March end (FY24 = Mar-24 members, FY24 over FY23). Today\'s members: growth = Prev(t)/Next(t-1)-1. Financials and Core contributions use the Group column (Real Estate is in Financials here). Compare cell by cell with the dashboard: all agree within 0.1 (rounding).', 'A2:K2', 45)
keys = [('PAT', 'PAT growth'), ('Financials', 'Financials, pp'), ('Commodities', 'Commodities, pp'), ('Core', 'Core, pp'), ('CorePAT', 'Core PAT growth'), ('CoreSales', 'Core sales growth'), ('Margin', 'Core margin effect'), ('BelowEBITDA', 'Core below-EBITDA effect'), ('MarginChg_bps', 'Core margin change, bps')]
r = 4
for idx in ('NSE200', 'NSE100', 'Nifty50'):
    p, l = pit(idx), lat(idx)
    hdr(ws, r, [idx, 'FY24 PIT', 'FY25 PIT', 'FY26 PIT', '', 'FY24', 'FY25', 'FY26', 'FY27E', 'FY28E', 'FY29E'])
    ws.cell(r + 1, 6, 'Today\'s members →').font = Font(italic=True)
    for i, (k, lab) in enumerate(keys):
        rr = r + 2 + i; ws.cell(rr, 1, lab)
        for j, y in enumerate(['FY24', 'FY25', 'FY26']):
            v = p[y][k]; ws.cell(rr, 2 + j, round(v, 1) if k == 'MarginChg_bps' else round(v * 100, 1))
        for j, y in enumerate(['FY24', 'FY25', 'FY26', 'FY27E', 'FY28E', 'FY29E']):
            v = l[y][k]; ws.cell(rr, 6 + j, round(v, 1) if k == 'MarginChg_bps' else round(v * 100, 1))
    r += 13
ws.column_dimensions['A'].width = 26
ws2 = wb.create_sheet('Subsector_contrib')
ws2['A1'] = 'Each sub-sector\'s contribution to PAT growth, pp of prior-year total PAT'; ws2['A1'].font = Font(bold=True, size=12)
r = 3
for idx in ('NSE200', 'NSE100', 'Nifty50'):
    p, l = pit(idx), lat(idx)
    hdr(ws2, r, [idx, 'FY24 PIT', 'FY25 PIT', 'FY26 PIT', '', 'FY24', 'FY25', 'FY26', 'FY27E', 'FY28E', 'FY29E'])
    for i, sub in enumerate(SUB):
        rr = r + 1 + i; ws2.cell(rr, 1, sub)
        for j, y in enumerate(['FY24', 'FY25', 'FY26']): ws2.cell(rr, 2 + j, round(p[y]['sub'][i] * 100, 1))
        for j, y in enumerate(['FY24', 'FY25', 'FY26', 'FY27E', 'FY28E', 'FY29E']): ws2.cell(rr, 6 + j, round(l[y]['sub'][i] * 100, 1))
    r += 24
ws2.column_dimensions['A'].width = 24
ws3 = wb.create_sheet('PE_history')
ws3['A1'] = 'NSE200 P/E each December on next fiscal year\'s consensus profit (Sai\'s SectorWts sheet)'; ws3['A1'].font = Font(bold=True, size=12)
hdr(ws3, 3, ['December', 'P/E, x'])
for i, y in enumerate(sorted(PE_HIST)): ws3.cell(4 + i, 1, y); ws3.cell(4 + i, 2, PE_HIST[y])
ws3.cell(16, 1, '2016-19 average (bear)'); ws3.cell(16, 2, '=AVERAGE(B4:B7)')
ws3.cell(17, 1, '2020-25 average (bull)'); ws3.cell(17, 2, '=AVERAGE(B8:B13)')
ws3.column_dimensions['A'].width = 26
wb.save(HERE + '/nifty-scenarios-dec27.xlsx'); print('ok')
