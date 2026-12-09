# Test 06 workbook: domestic mutual fund buying vs foreign (FPI) selling, and SIP momentum. Built 9 Dec 2026.
# Run, then recalculate with LibreOffice headless so cached values exist:
#   soffice --headless --convert-to xlsx --outdir /tmp/recalc test-06-data.xlsx && cp /tmp/recalc/test-06-data.xlsx .
import csv, os, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
HERE=os.path.dirname(os.path.abspath(__file__)); RAW=HERE+'/raw/'; OUT=HERE+'/test-06-data.xlsx'
B=Font(bold=True); H=PatternFill('solid',fgColor='DDEBF7'); IN=Font(color='0000FF')
NOTE=PatternFill('solid',fgColor='FFF2CC'); BOX=PatternFill('solid',fgColor='F2F2F2'); KEY=PatternFill('solid',fgColor='E2EFDA'); WRAP=Alignment(wrap_text=True,vertical='top')
def box(ws,lines,w=10):
    for i,t in enumerate(lines,1):
        c=ws.cell(i,1,t); c.fill=BOX; c.alignment=WRAP
        if i==1: c.font=Font(bold=True,size=12)
        ws.merge_cells(start_row=i,start_column=1,end_row=i,end_column=w)
        ws.row_dimensions[i].height=15 if len(t)<130 else 30
def explain(ws,r,texts,h=80):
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
rd=lambda f:list(csv.DictReader(open(RAW+f)))
fpi={r['month']:float(r['equity_inr_cr']) for r in rd('nsdl_fpi_monthly.csv')}
fse={r['month']:float(r['se_net_inr_cr']) for r in rd('nsdl_split_monthly.csv')}
mf={r['month']:float(r['net_investment_inr_cr']) for r in rd('sebi_mf_equity_monthly.csv')}
sip={r['month']:float(r['sip_contribution_inr_cr']) for r in rd('amfi_sip_contribution_monthly.csv')}
amfi={r['month']:float(r['net_inflow_inr_cr']) for r in rd('amfi_equity_scheme_netflow_monthly.csv')}
months=[m for m in sorted(mf) if '2016-04'<=m<='2026-11']

wb=openpyxl.Workbook(); ws=wb.active; ws.title='README'
lines=[('Test 06: Who absorbed whom? Domestic mutual fund buying vs foreign selling, and is SIP money tiring?',1),
('Built 9 Dec 2026 for the Jan 2027 India outlook, pillar 7 (domestic flows), linked to pillar 1 (FPI flows) and cross-link X4 (domestic money kept India expensive).',0),('',0),
('THE QUESTION',1),('When foreign investors sold Indian shares, how much did domestic mutual funds buy back? And is the SIP money behind the funds still growing, or starting to tire?',0),('',0),
('THE ANSWER IN ONE LINE',1),('The floor held: in 55 of the 57 months since Apr 2016 when FPIs sold, mutual funds were net buyers, and since 2023 they bought 1.2x what FPIs sold. But the engine is slowing: monthly SIP money has been flat at ~Rs 31-32.5k crore for a year (Apr-Oct growth 14%, down from 23% a year earlier and 49% the year before), more SIPs are now stopped than started (Oct 2026: 117%), and in Nov 2026 funds were net sellers (-Rs 22k crore) while FPIs bought Rs 156k crore.',0),('',0),
('THE SHEETS',1),('1. README.',0),
('2. Monthly: one row per month, Apr 2016 to Nov 2026. FPI net equity (NSDL, total and exchange-only), mutual fund net equity (SEBI), SIP inflow (AMFI), and the absorption ratio in FPI-selling months.',0),
('3. Absorption: how often and how much funds covered FPI selling, in three periods.',0),
('4. By_year: calendar-year totals.',0),('5. SIP_engine: SIP growth, accounts started and stopped, stoppage ratio.',0),
('6. Cross_check: SEBI fund buying vs AMFI equity-scheme net inflows (Jul 2025 to Oct 2026).',0),('7. Worked_example: Oct 2026 by hand.',0),('8. Sources.',0),('',0),
('ASSUMPTIONS AND DEFINITIONS',1),
('a) FPI net equity = NSDL monthly net investment in equity, Rs crore. "Total" includes IPOs, QIPs and other primary buying; "exchange" is stock-exchange (secondary) trades only (NSDL split, see Test 04).',0),
('b) Mutual fund net equity = SEBI, net investment in equity by mutual funds, compiled from custodian reports; summed from daily figures for each month.',0),
('c) Absorption ratio = fund buying / FPI selling, only in months when FPIs sold (total equity). 100% = funds bought exactly what FPIs sold.',0),
('d) SIP inflow and accounts = AMFI. Stoppage ratio = SIPs discontinued or matured / new SIPs registered. Above 100% means more stopped than started.',0),
('e) Dec 2026 is left out (month not finished).',0),('',0),
('CAVEATS',1),
('- Mutual funds are only part of domestic institutions. Insurance (LIC), pension funds (EPFO/NPS) and banks are missing: no free official monthly history. So this understates the domestic floor.',0),
('- "Discontinued" includes SIPs that simply reached the end of their term, and since 2025 SEBI counts 3 failed instalments as a stop. AMFI restated the legacy data on 14 May 2025. Monthly stop counts before Apr 2026 are not on AMFI\'s page, so FY24-FY26 are shown as full years.',0),
('- SEBI fund buying includes money from lump sums, NFOs and hybrid/arbitrage schemes, not only SIPs, so it can be bigger or smaller than SIP inflow in any month.',0),('',0),
('COLOUR KEY',1),('Blue text = typed from a source. Black = formula. Yellow row = how each column is calculated. Grey box = what the sheet does. Green = key result.',0)]
for i,(t,b) in enumerate(lines,1):
    c=ws.cell(i,1,t); c.alignment=WRAP
    if b: c.font=Font(bold=True,size=12 if i==1 else 11)
ws.column_dimensions['A'].width=150

md=wb.create_sheet('Monthly')
box(md,['WHAT THIS SHEET DOES','One row per month, Apr 2016 to Nov 2026, Rs crore. Blue = typed from a source; the rest are formulas.',
 'Column F flags months when FPIs sold. Column G shows how much of that selling mutual funds bought back (the absorption ratio).',
 'Column H marks months where funds bought at least as much as FPIs sold.'],10)
explain(md,6,['Month','FPI net equity, total incl. IPOs/QIPs (NSDL)','FPI net equity, exchange trades only (NSDL)','Mutual fund net equity (SEBI)','SIP inflow (AMFI)','= 1 if B < 0 (FPIs sold)','= D / -B, % (only if F = 1)','= 1 if F = 1 and D >= -B','= D - SIP: fund buying beyond SIP money','= B + D: FPI + funds combined'])
header(md,7,['Month','FPI total','FPI exchange only','Mutual funds','SIP inflow','FPIs sold? (1/0)','Absorption, %','Funds covered all? (1/0)','Funds minus SIP','FPI + funds'])
R0=8
for i,m in enumerate(months):
    r=R0+i; md.cell(r,1,m)
    for j,src in [(2,fpi),(3,fse),(4,mf),(5,sip)]:
        if m in src: c=md.cell(r,j,src[m]); c.font=IN; c.number_format='#,##0'
    md.cell(r,6,f'=IF(B{r}<0,1,0)')
    md.cell(r,7,f'=IF(F{r}=1,D{r}/-B{r}*100,"")').number_format='0'
    md.cell(r,8,f'=IF(AND(F{r}=1,D{r}>=-B{r}),1,0)')
    md.cell(r,9,f'=IF(E{r}="","",D{r}-E{r})').number_format='#,##0'
    md.cell(r,10,f'=B{r}+D{r}').number_format='#,##0'
LR=R0+len(months)-1; widths(md,[9,12,12,12,11,10,12,12,12,12]); md.freeze_panes='B8'
rng=lambda col:f'Monthly!${col}${R0}:${col}${LR}'

ab=wb.create_sheet('Absorption')
box(ab,['WHAT THIS SHEET DOES','Adds up the FPI-selling months in three periods. Coverage = total fund buying in those months / total FPI selling in them.',
 'Read the green row: 2023 onwards, funds bought 1.2x what FPIs sold, and covered the whole sale in 71% of selling months. 2020-22 was weaker: funds themselves sold in late 2020.'],7)
explain(ab,5,['Period','From','To','= number of months FPIs sold','= months funds were net buyers too','= months funds covered all the selling','= sum of fund buying / sum of FPI selling in those months'],55)
header(ab,6,['Period','From','To','FPI-selling months','Funds bought too','Funds covered all','Coverage, x'])
A=rng('A'); Bc=rng('B'); D=rng('D'); F=rng('F'); Hh=rng('H')
for k,(lab,a,b) in enumerate([('Apr 2016 to Dec 2019','2016-04','2019-12'),('2020 to 2022','2020-01','2022-12'),('2023 to Nov 2026','2023-01','2026-11'),('Whole period','2016-04','2026-11')]):
    r=7+k; ab.cell(r,1,lab); ab.cell(r,2,a); ab.cell(r,3,b)
    w=f'({A}>=B{r})*({A}<=C{r})*({F}=1)'
    ab.cell(r,4,f'=SUMPRODUCT({w})'); ab.cell(r,5,f'=SUMPRODUCT({w}*({D}>0))'); ab.cell(r,6,f'=SUMPRODUCT({w}*({Hh}=1))')
    ab.cell(r,7,f'=SUMPRODUCT({w}*{D})/-SUMPRODUCT({w}*{Bc})').number_format='0.00'
    if k==2:
        for j in range(1,8): ab.cell(r,j).fill=KEY
ab.cell(12,1,'Selling spells, Rs crore').font=B
header(ab,13,['Spell','From','To','FPI total','Mutual funds','Coverage, x',''])
for k,(lab,a,b) in enumerate([('2022 sell-off','2021-10','2022-06'),('Oct 2024 - Feb 2025','2024-10','2025-02'),('2026 to October','2026-01','2026-10'),('November 2026 (FPIs buy)','2026-11','2026-11')]):
    r=14+k; ab.cell(r,1,lab); ab.cell(r,2,a); ab.cell(r,3,b); w=f'({A}>=B{r})*({A}<=C{r})'
    ab.cell(r,4,f'=SUMPRODUCT({w}*{Bc})').number_format='#,##0'; ab.cell(r,5,f'=SUMPRODUCT({w}*{D})').number_format='#,##0'
    ab.cell(r,6,f'=IF(D{r}<0,E{r}/-D{r},"n/a")').number_format='0.00'
widths(ab,[28,10,10,14,14,14,14])

by=wb.create_sheet('By_year')
box(by,['WHAT THIS SHEET DOES','Calendar-year totals from the Monthly sheet, Rs crore. 2016 is Apr-Dec; 2026 is Jan-Nov.',
 'The last two years stand out: funds bought ~Rs 4.3-4.9 lakh crore a year while FPIs sold. SIP inflow alone was ~Rs 3.2-3.3 lakh crore.'],7)
explain(by,5,['Year','= sum of FPI total','= sum of FPI exchange only','= sum of fund buying','= sum of SIP inflow','= D / -B when FPIs sold over the year'],45)
header(by,6,['Year','FPI total','FPI exchange only','Mutual funds','SIP inflow','Funds / FPI selling, x'])
for k,y in enumerate(range(2016,2027)):
    r=7+k; by.cell(r,1,str(y))
    for j,col in [(2,'B'),(3,'C'),(4,'D'),(5,'E')]:
        by.cell(r,j,f'=SUMPRODUCT((LEFT({A},4)=A{r})*{rng(col)})').number_format='#,##0'
    by.cell(r,6,f'=IF(B{r}<0,D{r}/-B{r},"")').number_format='0.0'
widths(by,[8,13,15,13,12,18])

se=wb.create_sheet('SIP_engine')
box(se,['WHAT THIS SHEET DOES','Is the SIP money still growing? Top: SIP inflow for April-October of each fiscal year (same months, fair comparison). Bottom: SIP accounts started and stopped (AMFI).',
 'Read the green cells: Apr-Oct growth fell from 49% (FY25) to 23% (FY26) to 14% (FY27); the stoppage ratio rose from 52% to ~91-95%, and passed 100% in Oct 2026.'],8)
explain(se,5,['Fiscal year','= SIP inflow Apr-Oct, Rs crore (AMFI)','= growth on the same months a year earlier, %','Latest month: SIP inflow, Rs crore','= growth on same month a year earlier, %'],45)
header(se,6,['Fiscal year','SIP Apr-Oct','Growth, %','',''])
for k,fy in enumerate(range(2017,2028)):
    r=7+k; se.cell(r,1,f'FY{fy%100:02d}')
    s=sum(sip.get(f'{fy-1}-{m:02d}',0) for m in range(4,11)); c=se.cell(r,2,s); c.font=IN; c.number_format='#,##0'
    if k>0: se.cell(r,3,f'=(B{r}/B{r-1}-1)*100').number_format='0'
for r in (15,16,17): se.cell(r,3).fill=KEY
se.cell(19,1,'Oct 2026 vs Oct 2025 (single month)').font=B; se.cell(19,4,sip['2026-10']).font=IN; se.cell(19,5,f"=(D19/{sip['2025-10']}-1)*100").number_format='0.0'
explain(se,21,['Period','Outstanding SIP accounts, lakh','New SIPs, lakh','Stopped or matured, lakh','= D / C: stoppage ratio, %','SIP inflow, Rs crore','',''],45)
header(se,22,['Period','Outstanding, lakh','New, lakh','Stopped, lakh','Stoppage ratio, %','SIP inflow, Rs cr','',''])
for k,r_ in enumerate(rd('amfi_sip_accounts.csv')):
    r=23+k; se.cell(r,1,r_['period'])
    for j,key in [(2,'outstanding_sip_accounts_lakh'),(3,'new_sips_lakh'),(4,'discontinued_or_matured_lakh'),(6,'sip_contribution_inr_cr')]:
        c=se.cell(r,j,float(r_[key])); c.font=IN; c.number_format='#,##0.0' if j<6 else '#,##0'
    se.cell(r,5,f'=D{r}/C{r}*100').number_format='0'
    if r_['period'] in ('2026-10',) or r_['period'].startswith('FY26'): se.cell(r,5).fill=KEY
widths(se,[22,16,12,14,16,16])

cc=wb.create_sheet('Cross_check')
box(cc,['WHAT THIS SHEET DOES','SEBI counts shares funds bought; AMFI counts money investors put into equity schemes. They should move together but need not match.',
 'Only Jul 2025 to Oct 2026 are here (older AMFI files use a format we could not read automatically). Hybrid, index and arbitrage funds also buy shares, so SEBI can exceed AMFI.'],6)
explain(cc,5,['Month','AMFI: net inflow into open-ended equity schemes','SEBI: mutual fund net equity buying','= C - B'],45)
header(cc,6,['Month','AMFI equity schemes','SEBI fund buying','Difference'])
for k,m in enumerate(sorted(amfi)):
    r=7+k; cc.cell(r,1,m); c=cc.cell(r,2,amfi[m]); c.font=IN; c.number_format='#,##0'; c=cc.cell(r,3,mf[m]); c.font=IN; c.number_format='#,##0'
    cc.cell(r,4,f'=C{r}-B{r}').number_format='#,##0'
r=7+len(amfi); cc.cell(r,1,'Total').font=B
for j in (2,3,4): cc.cell(r,j,f'=SUM({chr(64+j)}7:{chr(64+j)}{r-1})').number_format='#,##0'
widths(cc,[10,18,16,14])

we=wb.create_sheet('Worked_example')
box(we,['WORKED EXAMPLE: October 2026, by hand'],4)
steps=[('FPI net equity, total (NSDL)','-Rs 34,843 crore (FPIs sold)'),('Mutual fund net equity (SEBI)','+Rs 38,918 crore'),
 ('Step 1. Did FPIs sell?','Yes (negative), so this month counts.'),('Step 2. Absorption = fund buying / FPI selling','38,918 / 34,843 = 112%: funds bought back all of it, and more.'),
 ('SIP inflow (AMFI)','Rs 32,160 crore. So ~Rs 6,800 crore of fund buying came from other money (lump sums, hybrid and arbitrage funds).'),
 ('Step 3. SIP momentum','Oct 2025 SIP was Rs 29,529 crore: growth 32,160 / 29,529 - 1 = 8.9%.'),
 ('Step 4. Stoppage ratio','59.12 lakh SIPs stopped or matured / 50.68 lakh new = 117%.'),
 ('Contrast: November 2026','FPIs +Rs 156,489 crore; mutual funds -Rs 22,220 crore. The roles flipped: funds sold into the foreign buying.')]
for i,(a,b) in enumerate(steps):
    r=3+i; we.cell(r,1,a).font=B; we.cell(r,2,b).alignment=WRAP
we.column_dimensions['A'].width=48; we.column_dimensions['B'].width=100

so=wb.create_sheet('Sources')
src=[('Series','Source','Detail'),
 ('FPI net equity','NSDL FPI Monitor, monthly (total) and daily reports archive (stock exchange vs primary split)','Pulled for Test 04 up to 8 Dec 2026. raw/nsdl_fpi_monthly.csv, raw/nsdl_split_monthly.csv.'),
 ('Mutual fund net equity','SEBI, Statistics > Mutual Funds > Trends (archive by month, compiled from custodian reports)','Daily figures summed by month, Jan 2014 to 5 Dec 2026. Pulled 9 Dec 2026. raw/sebi_mf_equity_monthly.csv.'),
 ('SIP inflow, monthly','AMFI, SIP page (amfiindia.com/mutual-fund): month-wise SIP contribution FY2016-17 onwards','raw/amfi_sip_contribution_monthly.csv.'),
 ('SIP accounts','AMFI, same page: new, discontinued/matured, outstanding; FY24-FY26 totals and Apr-Oct 2026 monthly','raw/amfi_sip_accounts.csv.'),
 ('Equity scheme net inflow','AMFI Monthly Data (portal.amfiindia.com/spages/amMMMYYYYrepo.xls), open-ended equity schemes sub-total','Jul 2025 to Oct 2026 only. raw/amfi_equity_scheme_netflow_monthly.csv.')]
for i,row in enumerate(src,1):
    for j,v in enumerate(row,1):
        c=so.cell(i,j,v); c.alignment=WRAP
        if i==1: c.font=B; c.fill=H
widths(so,[24,70,80]); wb.save(OUT); print('saved',len(months))
