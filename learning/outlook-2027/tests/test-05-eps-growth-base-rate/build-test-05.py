# Test 05 workbook: is 16-18% FY28 EPS growth a stretch? Built 9 Dec 2026.
# Run, then recalculate with LibreOffice headless so the charts script can read cached values:
#   soffice --headless --convert-to xlsx --outdir /tmp/recalc test-05-data.xlsx && cp /tmp/recalc/test-05-data.xlsx .
import csv, os, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
HERE=os.path.dirname(os.path.abspath(__file__)); RAW=HERE+'/raw/'; OUT=HERE+'/test-05-data.xlsx'
B=Font(bold=True); H=PatternFill('solid',fgColor='DDEBF7'); IN=Font(color='0000FF')
NOTE=PatternFill('solid',fgColor='FFF2CC'); BOX=PatternFill('solid',fgColor='F2F2F2'); ASSUME=PatternFill('solid',fgColor='FCE4D6')
KEY=PatternFill('solid',fgColor='E2EFDA'); WRAP=Alignment(wrap_text=True,vertical='top')
def box(ws,lines,w=10):
    for i,t in enumerate(lines,1):
        c=ws.cell(i,1,t); c.fill=BOX; c.alignment=WRAP
        if i==1: c.font=Font(bold=True,size=12)
        ws.merge_cells(start_row=i,start_column=1,end_row=i,end_column=w)
        ws.row_dimensions[i].height=15 if len(t)<130 else 30
def explain(ws,r,texts,h=90):
    for j,t in enumerate(texts,1):
        if t.startswith('='): t='Calc: '+t[1:].strip()
        c=ws.cell(r,j,t); c.fill=NOTE; c.alignment=WRAP; c.font=Font(italic=True,size=9)
    ws.row_dimensions[r].height=h
def header(ws,r,texts):
    for j,t in enumerate(texts,1):
        c=ws.cell(r,j,t); c.font=B; c.fill=H; c.alignment=Alignment(wrap_text=True,vertical='center')
    ws.row_dimensions[r].height=45
def widths(ws,w):
    for i,x in enumerate(w): ws.column_dimensions[chr(65+i)].width=x

nse=list(csv.DictReader(open(RAW+'nifty_nse_dec.csv')))
pe={int(r['year']):float(r['pe']) for r in nse}
lv={int(r['year']):(float(r['nifty_close']),'NSE') for r in nse}
gdp={int(r['fy'][2:])+2000:(float(r['gdp_linked_cr'])/1e5, r['gdp_2022_23_base_cr'], float(r['gdp_2011_12_base_cr'])/1e5) for r in csv.DictReader(open(RAW+'gdp_nominal_fy.csv'))}
pat=[r for r in csv.DictReader(open(RAW+'nifty500_pat_nse.csv'))]
pub=[r for r in csv.DictReader(open(RAW+'published_profit_gdp.csv'))]
NOTES={2003:'Start of the 2003-07 boom',2004:'Boom; commodity and bank profits surge',2005:'Boom',2007:'Boom peak',2008:'Global financial crisis',
       2009:'GFC hit', 2010:'Rebound year', 2014:'Borderline 16.1%', 2015:'Commodity bust, bank bad loans',2016:'Rebound year (from a fall), still weak',
       2020:'Covid', 2021:'Rebound year. Also NSE switched P/E to consolidated earnings (Apr 2021), which lifts EPS on its own',
       2024:'Just short of 16%', 2025:'Slowdown'}

wb=openpyxl.Workbook()
# ---------------- README
ws=wb.active; ws.title='README'
lines=[('Test 05: Is 16-18% Nifty EPS growth in FY28 a stretch?',1),
('Built 9 Dec 2026 for the Jan 2027 India outlook, pillar 2 (earnings and consensus), linked to pillar 5 (nominal GDP).',0),
('',0),
('THE QUESTION',1),
('Consensus expects Nifty EPS growth of ~14% in FY27 and 16-18% in FY28. (a) How often has Nifty EPS grown 16%+? (b) How fast has EPS grown compared with the economy? (c) What share of GDP are listed-company profits today, and what would FY28 consensus take that share to?',0),
('',0),
('THE ANSWER IN ONE LINE',1),
('16%+ growth happened in 6 of 26 years, but outside rebounds and the 2003-07 boom only once (2014, at 16.1%). Since 2008, it never happened in a year that followed a normal 10%+ year. And profits are already a record 5.2% of GDP (MoSPI 2022-23 base); FY28 consensus would take them to ~5.6-5.9%.',0),
('',0),
('THE SHEETS',1),
('1. README: this page.',0),
('2. EPS_data: one row per December, 1999-2025. Nifty level, P/E, EPS (= level / P/E), EPS growth, flags, and matching nominal GDP growth.',0),
('3. Base_rate: counts how often EPS grew 16%+ (all years, excluding rebounds, after a 10%+ year, since 2008).',0),
('4. EPS_vs_GDP: EPS growth vs nominal GDP growth in 5-year blocks.',0),
('5. Profit_share: Nifty 500 profits as % of GDP, published cross-checks, and the FY28 arithmetic.',0),
('6. Worked_example: one year (2024) and one profit-share point (FY26) done by hand.',0),
('7. Sources.',0),
('',0),
('ASSUMPTIONS AND DEFINITIONS',1),
('a) EPS = Nifty 50 closing level at end-December / Nifty 50 P/E at end-December. This is trailing 12-month EPS, roughly the Oct-Sep year just reported. Not consensus, not forward.',0),
('b) Each December is matched with the fiscal year ending the March after it (Dec 2025 <-> FY26). The EPS window is about half a year earlier than the fiscal year, so single years can be off; the 5-year blocks remove most of that.',0),
('c) Rebound year = the year after EPS fell. In those years high growth is easy (2010, 2016, 2021).',0),
('d) "After a 10%+ year" = the year before grew at least 10%. This is the FY28 set-up: consensus FY27 is ~14%, so FY28 has no easy base.',0),
('e) Nominal GDP = MoSPI national accounts from eSankhyiki. Growth rates: 2011-12 base (with its back series to FY00) up to FY23, then the new 2022-23 base from FY24 (its series starts in FY23; no earlier back series is published). The EPS_data column is a linked series: FY23 level on the old base, grown at the new base rates after. Profit share uses the official level of the base in use (FY26 on the new base, 345.4 lakh crore).',0),
('f) Profit share = Nifty 500 total profit after tax (NSE) / nominal GDP. NSE published only 6 years; Motilal Oswal ratios are shown as a cross-check, but their universe differs.',0),
('g) Orange cells on Profit_share are assumptions for simple arithmetic (FY27 and FY28 profit growth, nominal GDP growth). They are not forecasts; change them and the sheet updates.',0),
('',0),
('CAVEATS',1),
('- Nifty members change over time, so Nifty EPS is not the same companies throughout.',0),
('- NSE moved the Nifty P/E from standalone to consolidated earnings in April 2021. That jump sits inside 2021, which we already treat as a rebound year.',0),
('- Nifty level and P/E: NSE (niftyindices.com historical data, P/E-P/B-Div and price), last trading day of each December, pulled 9 Dec 2026. On 31 Mar 2021, when NSE switched to consolidated earnings, P/E fell from 40.43 to 33.20 with the index barely moving: EPS jumped ~20.5% overnight.',0),
('- 2026 is left out: the year is not finished.',0),
('',0),
('COLOUR KEY',1),('Blue text = typed from a source. Black = formula. Yellow row = how each column is calculated. Grey box = what the sheet does. Orange fill = an assumption. Green = key result.',0)]
for i,(t,b) in enumerate(lines,1):
    c=ws.cell(i,1,t); c.alignment=WRAP
    if b: c.font=Font(bold=True,size=12 if i==1 else 11)
ws.column_dimensions['A'].width=150

# ---------------- EPS_data
ed=wb.create_sheet('EPS_data')
box(ed,['WHAT THIS SHEET DOES','One row per December, 1999-2025. Blue = typed from a source (Nifty level, P/E, nominal GDP). Everything else is a formula.',
 'EPS is backed out from the P/E: if the index trades at 22x earnings at 26,130, earnings per index unit are 26,130 / 22 = ~1,149.',
 'Each December is lined up with the fiscal year that ends the next March (Dec 2025 <-> FY26).','Rebound years are flagged so they can be left out of the base rate.'],14)
explain(ed,6,['Calendar year (December end)','Nifty 50 closing level, last trading day of December','Nifty 50 P/E (trailing, NSE) on that day','= B / C: trailing EPS in index points','= D / previous D - 1: EPS growth, %',
 '= 1 if EPS fell the year before (easy base), else 0','= 1 if growth is 16% or more','= 1 if the year before grew 10% or more (the FY28 set-up)','Fiscal year matched to this December','Nominal GDP, Rs lakh crore, linked series (MoSPI): 2011-12 base to FY23, then 2022-23 base growth',
 '= J / previous J - 1: nominal GDP growth, %','= E - K: EPS growth minus GDP growth, pp','= E, but blank in rebound years (used for the median)','What was going on'])
header(ed,7,['Year (Dec)','Nifty 50','P/E','EPS (index pts)','EPS growth, %','Rebound year? (1/0)','16%+? (1/0)','Prior year 10%+? (1/0)','Matching FY','Nominal GDP, Rs lakh cr','GDP growth, %','EPS minus GDP growth, pp','Growth excl. rebounds, %','Context'])
r0=8; years=sorted(pe)
for i,y in enumerate(years):
    r=r0+i
    ed.cell(r,1,y); c=ed.cell(r,2,lv[y][0]); c.font=IN; c.number_format='#,##0.00'
    c=ed.cell(r,3,pe[y]); c.font=IN; c.number_format='0.00'
    ed.cell(r,4,f'=B{r}/C{r}').number_format='#,##0.0'
    ed.cell(r,9,f'FY{(y+1)%100:02d}')
    c=ed.cell(r,10,round(gdp[y+1][0],2)); c.font=IN; c.number_format='#,##0.0'
    if i>0:
        ed.cell(r,5,f'=(D{r}/D{r-1}-1)*100').number_format='0.0'
        ed.cell(r,6,f'=IF(E{r-1}="",0,IF(E{r-1}<0,1,0))' if i>1 else 0)
        ed.cell(r,7,f'=IF(E{r}>=16,1,0)')
        ed.cell(r,8,f'=IF(E{r-1}="",0,IF(E{r-1}>=10,1,0))' if i>1 else 0)
        ed.cell(r,11,f'=(J{r}/J{r-1}-1)*100').number_format='0.0'
        ed.cell(r,12,f'=E{r}-K{r}').number_format='0.0'
        ed.cell(r,13,f'=IF(F{r}=1,"",E{r})').number_format='0.0'
    ed.cell(r,14,NOTES.get(y,''))
LAST=r0+len(years)-1   # row of 2025
widths(ed,[9,11,8,11,10,10,9,10,9,12,10,12,12,60]); ed.freeze_panes='B8'
FR,LR=r0+1,LAST   # 2000..2025

# ---------------- Base_rate
br=wb.create_sheet('Base_rate')
box(br,['WHAT THIS SHEET DOES','Counts how often Nifty EPS grew 16% or more, from the EPS_data sheet. All cells are formulas.',
 'Row by row it narrows the comparison towards the FY28 set-up: leave out rebound years, then keep only years that followed a normal 10%+ year.',
 'Read the green rows: they are the base rate for "16-18% growth in a year that follows ~14%".'],8)
explain(br,6,['Which years are counted','= number of years in that group','= how many of them grew 16% or more','= C / B, %','= same test at 14%+ (a looser bar)','= E / B, %'],60)
header(br,7,['Group of years','Years','16%+ years','Hit rate, %','14%+ years','Hit rate at 14%, %'])
E=f'EPS_data!$E${FR}:$E${LR}'; F=f'EPS_data!$F${FR}:$F${LR}'; Hh=f'EPS_data!$H${FR}:$H${LR}'; A=f'EPS_data!$A${FR}:$A${LR}'
groups=[('All years, 2000-2025',f'=COUNT({E})',f'=COUNTIF({E},">=16")',f'=COUNTIF({E},">=14")'),
 ('Excluding rebound years',f'=COUNTIFS({F},0)',f'=COUNTIFS({E},">=16",{F},0)',f'=COUNTIFS({E},">=14",{F},0)'),
 ('Excluding rebounds AND the 2003-07 boom',f'=COUNTIFS({F},0)-COUNTIFS({F},0,{A},">=2003",{A},"<=2007")',f'=COUNTIFS({E},">=16",{F},0)-COUNTIFS({E},">=16",{F},0,{A},">=2003",{A},"<=2007")',f'=COUNTIFS({E},">=14",{F},0)-COUNTIFS({E},">=14",{F},0,{A},">=2003",{A},"<=2007")'),
 ('After a 10%+ year (FY28 set-up), all',f'=COUNTIFS({Hh},1)',f'=COUNTIFS({E},">=16",{Hh},1)',f'=COUNTIFS({E},">=14",{Hh},1)'),
 ('After a 10%+ year, since 2008',f'=COUNTIFS({Hh},1,{A},">=2008")',f'=COUNTIFS({E},">=16",{Hh},1,{A},">=2008")',f'=COUNTIFS({E},">=14",{Hh},1,{A},">=2008")'),
 ('Since 2008, excluding rebounds',f'=COUNTIFS({F},0,{A},">=2008")',f'=COUNTIFS({E},">=16",{F},0,{A},">=2008")',f'=COUNTIFS({E},">=14",{F},0,{A},">=2008")')]
for i,(g,n,h16,h14) in enumerate(groups):
    r=8+i; br.cell(r,1,g); br.cell(r,2,n); br.cell(r,3,h16); br.cell(r,4,f'=C{r}/B{r}*100').number_format='0'
    br.cell(r,5,h14); br.cell(r,6,f'=E{r}/B{r}*100').number_format='0'
    if i in (3,4):
        for j in range(1,7): br.cell(r,j).fill=KEY
br.cell(15,1,'Median EPS growth, excluding rebounds, %').font=B; br.cell(15,2,f'=MEDIAN(EPS_data!$M${FR}:$M${LR})').number_format='0.0'
br.cell(16,1,'Median EPS growth since 2008, excluding rebounds, %').font=B
s08=r0+years.index(2008); br.cell(16,2,f'=MEDIAN(EPS_data!$M${s08}:$M${LR})').number_format='0.0'
br.cell(18,1,'The 16%+ years, and why').font=B
for i,(y,t) in enumerate([(2003,'Start of the 2003-07 boom'),(2004,'Boom (+50%): commodities, banks'),(2005,'Boom'),(2007,'Boom peak'),(2014,'16.1%, borderline; then -5.5% in 2015'),(2021,'Covid rebound plus the switch to consolidated earnings')]):
    br.cell(19+i,1,y); br.cell(19+i,2,t)
br.cell(26,1,'Plain English: 16%+ is not unheard of, but outside a rebound it has only happened in the 2003-07 boom and once, barely, in 2014. Since 2008, no year that followed a normal 10%+ year reached 16%. FY28 consensus asks for exactly that.').alignment=WRAP
br.merge_cells('A26:F26'); br.row_dimensions[26].height=45
widths(br,[44,10,12,12,12,14])

# ---------------- EPS_vs_GDP
eg=wb.create_sheet('EPS_vs_GDP')
box(eg,['WHAT THIS SHEET DOES','Compares Nifty EPS growth with nominal GDP growth over 5-year blocks, which smooths out the half-year timing gap and one-off years.',
 'CAGR = (end / start)^(1/years) - 1. Both sides use the same window (Dec 1999 to Dec 2004 <-> FY00 to FY05, and so on).',
 'If EPS beats GDP for a long time, profits take a bigger share of the economy. That cannot go on for ever, which is what the Profit_share sheet checks.'],8)
explain(eg,6,['Block (December to December)','Years in the block','= EPS CAGR, % a year','= nominal GDP CAGR over the matching fiscal years, % a year','= C - D, pp','= C / D: EPS growth as a multiple of GDP growth','What drove it'],60)
header(eg,7,['Block','Years','EPS CAGR, %','Nominal GDP CAGR, %','Gap, pp','EPS / GDP growth (x)','Context'])
row=lambda y:r0+years.index(y)
blocks=[(1999,2004,'Boom begins'),(2004,2009,'Boom, then GFC'),(2009,2014,'Post-GFC, high inflation'),(2014,2019,'Bad loans, commodity bust, demonetisation, GST'),(2019,2025,'Covid crash then profit boom (includes the 2021 consolidation switch)'),(1999,2025,'Whole period')]
for i,(a,b,t) in enumerate(blocks):
    r=8+i; n=b-a
    eg.cell(r,1,f'{a}-{b}'); eg.cell(r,2,n)
    eg.cell(r,3,f'=((EPS_data!D{row(b)}/EPS_data!D{row(a)})^(1/B{r})-1)*100').number_format='0.0'
    eg.cell(r,4,f'=((EPS_data!J{row(b)}/EPS_data!J{row(a)})^(1/B{r})-1)*100').number_format='0.0'
    eg.cell(r,5,f'=C{r}-D{r}').number_format='0.0'; eg.cell(r,6,f'=C{r}/D{r}').number_format='0.0'; eg.cell(r,7,t)
eg.cell(15,1,'Plain English: over 26 years Nifty EPS grew about as fast as nominal GDP. It beat GDP in the 2003-07 boom and again since Covid, and lagged badly in 2009-19. The recent run of EPS beating GDP is the exception, not the rule.').alignment=WRAP
eg.merge_cells('A15:G15'); eg.row_dimensions[15].height=40
widths(eg,[14,8,12,16,10,14,60])

# ---------------- Profit_share
ps=wb.create_sheet('Profit_share')
box(ps,['WHAT THIS SHEET DOES','Part 1: Nifty 500 profits (NSE) divided by nominal GDP, for the 6 years NSE publishes. Part 2: published ratios from other sources, as a cross-check.',
 'Part 3: simple arithmetic. If profits grow as consensus expects and GDP grows at the orange rate, what share of GDP would profits reach in FY28? Change the orange cells to test.',
 'Part 4: the EPS growth that went with each phase of the profit share (rising, falling, rising).'],8)
explain(ps,6,['Fiscal year','Nifty 500 profit after tax, Rs lakh crore (NSE)','Nominal GDP, Rs lakh crore: official level on the base in use (2011-12 base to FY20; 2022-23 base for FY26). MoSPI via eSankhyiki','= B / C: profit share of GDP, %','For comparison: FY26 on the old 2011-12 base','= B / E: share on the old base, %'],60)
header(ps,7,['FY','Nifty 500 PAT, Rs lakh cr','Nominal GDP, Rs lakh cr','Profit / GDP, %','GDP, old base (check)','Profit / GDP, old base, %'])
fyrow={y+1:row(y) for y in years}
for i,p in enumerate(pat):
    r=8+i; fy=int(p['fy'][2:])+2000
    ps.cell(r,1,p['fy']); c=ps.cell(r,2,float(p['nifty500_pat_lakh_cr'])); c.font=IN
    lvl=float(gdp[fy][1])/1e5 if gdp[fy][1] else gdp[fy][2]
    c=ps.cell(r,3,round(lvl,2)); c.font=IN; c.number_format='0.0'

    ps.cell(r,4,f'=B{r}/C{r}*100').number_format='0.00'
    if gdp[fy][1]:
        c=ps.cell(r,5,round(gdp[fy][2],2)); c.font=IN; ps.cell(r,6,f'=B{r}/E{r}*100').number_format='0.00'
for j in range(1,7): ps.cell(13,j).fill=KEY
ps.cell(15,1,'Part 2: published profit-to-GDP ratios (cross-check; different universes)').font=B
header(ps,16,['FY','Profit / GDP, %','Universe','Source'])
for i,p in enumerate(pub):
    r=17+i; ps.cell(r,1,p['fy']); c=ps.cell(r,2,float(p['profit_to_gdp_pct'])); c.font=IN; ps.cell(r,3,p['universe']); ps.cell(r,4,p['source'])
r=24; ps.cell(r,1,'Part 3: what FY28 consensus implies for the profit share (arithmetic, not a forecast)').font=B
rows3=[('FY26 Nifty 500 profit, Rs lakh cr','=B13',None),('FY27 profit growth, % (consensus ~14%)',14,'a'),('FY28 profit growth, % (consensus 16-18%, midpoint)',17,'a'),
 ('FY27 nominal GDP growth, %',10,'a'),('FY28 nominal GDP growth, %',10,'a'),('FY28 profit, Rs lakh cr','=B25*(1+B26/100)*(1+B27/100)',None),
 ('FY28 nominal GDP, Rs lakh cr','=C13*(1+B28/100)*(1+B29/100)',None),('FY28 profit / GDP, %','=B30/B31*100','k'),('Change vs FY26, pp','=B32-D13',None),
 ('Same, if nominal GDP grows 9% a year','=B30/(C13*1.09^2)*100',None),('Same, if nominal GDP grows 11% a year','=B30/(C13*1.11^2)*100',None)]
for i,(lab,v,kind) in enumerate(rows3):
    rr=25+i; ps.cell(rr,1,lab); c=ps.cell(rr,2,v); c.number_format='0.00'
    if kind=='a': c.fill=ASSUME
    if kind=='k': c.fill=KEY; ps.cell(rr,1).fill=KEY
ps.cell(37,1,'Part 4: EPS growth in each phase of the profit share').font=B
header(ps,38,['Phase','Profit share, start, %','Profit share, end, %','Nifty EPS CAGR, %','Nominal GDP CAGR, %'])
ph=[('FY00-FY10: share rising',8,10,1999,2009),('FY10-FY20: share falling',10,12,2009,2019),('FY20-FY26: share rising',12,13,2019,2025)]
for i,(lab,a,b,ya,yb) in enumerate(ph):
    rr=39+i; ps.cell(rr,1,lab); ps.cell(rr,2,f'=D{a}').number_format='0.0'; ps.cell(rr,3,f'=D{b}').number_format='0.0'
    ps.cell(rr,4,f'=((EPS_data!D{row(yb)}/EPS_data!D{row(ya)})^(1/{yb-ya})-1)*100').number_format='0.0'
    ps.cell(rr,5,f'=((EPS_data!J{row(yb)}/EPS_data!J{row(ya)})^(1/{yb-ya})-1)*100').number_format='0.0'
ps.cell(43,1,'Plain English: Nifty 500 profits are 5.2% of GDP (5.0% on the old GDP base), the highest of the six years NSE publishes and a record on Motilal Oswal\'s series. EPS grew fast only while that share was rising. FY28 consensus needs it to rise again, to ~5.6-5.9%. Not impossible (India Inc reached 7.8% in FY08, on a wider universe), but it means profits keep taking share from the rest of the economy for a 7th year.').alignment=WRAP
ps.merge_cells('A43:F43'); ps.row_dimensions[43].height=60
widths(ps,[52,16,18,16,16,18])

# ---------------- Worked_example
we=wb.create_sheet('Worked_example')
ex=[('WORKED EXAMPLE: one year by hand (2024)',1),('',0),
('Step 1. Nifty closed December 2024 at 23,644.80 and its P/E was 21.79.',0),('        EPS = 23,644.80 / 21.79 = 1,085.1 index points.',0),
('Step 2. December 2023: 21,731.40 / 23.17 = 937.9.',0),('Step 3. Growth = 1,085.1 / 937.9 - 1 = +15.7%. Just short of 16%, so it does not count as a 16%+ year.',0),
('Step 4. 2023 grew 12.9% (10%+), so 2024 is a "FY28 set-up" year: it had no easy base. It is one of the 9 such years since 2008, and like all of them, it stayed below 16%.',0),
('Step 5. Matching fiscal year FY25: nominal GDP grew 9.4% (MoSPI 2022-23 base: 290.7 to 318.0 lakh crore). EPS beat GDP by 6.3pp.',0),('',0),
('WORKED EXAMPLE: profit share (FY26)',1),('Nifty 500 profit after tax in FY26 = Rs 17.99 lakh crore (NSE). Nominal GDP FY26 = Rs 345.4 lakh crore (2022-23 base, provisional, MoSPI).',0),
('Profit share = 17.99 / 345.4 = 5.21%, the number Motilal Oswal quotes. On the old 2011-12 base (357.1) it would be 5.04%.',0),
('FY28 arithmetic: 17.99 x 1.14 x 1.17 = 23.99 lakh crore of profit. GDP 345.4 x 1.10 x 1.10 = 417.9. Share = 5.74%.',0)]
for i,(t,b) in enumerate(ex,1):
    c=we.cell(i,1,t)
    if b: c.font=Font(bold=True,size=12)
we.column_dimensions['A'].width=150

# ---------------- Sources
so=wb.create_sheet('Sources')
header(so,1,['Series','Source','Notes'])
src=[('Nifty 50 P/E, December end','NSE: niftyindices.com historical data (P/E, P/B and dividend yield), last trading day of December, pulled 9 Dec 2026','Trailing P/E. Standalone earnings to Mar 2021, consolidated after (NSE methodology change). niftyindices.com P/E download is blocked from our machine.'),
('Nifty 50 level, December end','NSE: niftyindices.com historical data (index closing values), same dates as the P/E','Identical to the values used before (Yahoo/typed); now taken from the official source.'),
('Nominal GDP','MoSPI national accounts via eSankhyiki (api.mospi.gov.in/api/nas/getNASData, indicator 5 = GDP, annual): 2011-12 base current + back series (FY00-FY23, latest revision of each year), 2022-23 base FY23-FY26','Old base FY24-26 not used for growth (superseded). FY26 new base is the provisional estimate.'),
('Nifty 500 PAT and market cap','NSE Market Pulse special, "Corporate India\'s Evolution" (Jul 2026), Table 10 and Table 1','FY aggregates use available interim financials (CMIE Prowess, LSEG, NSE EPR).'),
('Published profit/GDP','Business Standard (31 Jan 2021; 11 Jun 2024), Business Today (11 Jun 2026), citing Motilal Oswal','Universes differ: "India Inc" (all listed) vs Nifty 500.'),
('Consensus FY27/FY28','01-baseline.md: ~14% FY27, 16-18% FY28 (HSBC, Nomura)','Secondary reports; check against Bloomberg/FactSet consensus at work.')]
for i,(a,b,c) in enumerate(src,2):
    for j,t in enumerate((a,b,c),1): so.cell(i,j,t).alignment=WRAP
widths(so,[28,80,80])
wb.save(OUT); print('saved')
