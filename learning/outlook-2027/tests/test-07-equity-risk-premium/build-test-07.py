# Test 07 workbook: Nifty earnings yield vs 10-year G-sec (equity risk premium). Built 9 Dec 2026.
# Run, then recalculate with LibreOffice headless so cached values exist:
#   soffice --headless --convert-to xlsx --outdir /tmp/recalc test-07-data.xlsx && cp /tmp/recalc/test-07-data.xlsx .
import csv, os, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.formula import ArrayFormula
HERE=os.path.dirname(os.path.abspath(__file__)); RAW=HERE+'/raw/'; OUT=HERE+'/test-07-data.xlsx'
B=Font(bold=True); H=PatternFill('solid',fgColor='DDEBF7'); IN=Font(color='0000FF')
NOTE=PatternFill('solid',fgColor='FFF2CC'); BOX=PatternFill('solid',fgColor='F2F2F2'); ASSUME=PatternFill('solid',fgColor='FCE4D6')
KEY=PatternFill('solid',fgColor='E2EFDA'); WRAP=Alignment(wrap_text=True,vertical='top')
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

# --- data
nifty={r['month']:r for r in csv.DictReader(open(RAW+'nifty_monthend_pe_nse.csv'))}
g10={}
MC=['apr','may','jun','jul','aug','sep','oct','nov','dec','jan','feb','mar']; MN=[4,5,6,7,8,9,10,11,12,1,2,3]
for r in csv.DictReader(open(RAW+'rbi_hbs_10y_sgl_monthend.csv')):
    fy0=int(r['fy'][:4])
    for c,m in zip(MC,MN):
        v=r[c].strip()
        if v and v!='-': g10[f"{fy0 if m>=4 else fy0+1}-{m:02d}"]=float(v)
months=[m for m in sorted(nifty) if m in g10]   # Jan 1999 .. Nov 2026
EVENTS={'1999-12':'Dot-com peak','2000-02':'Dot-com peak','2003-05':'Bottom before the 2003-07 boom','2004-05':'Election shock: highest gap on record',
 '2007-12':'Pre-GFC peak','2008-10':'GFC','2008-12':'RBI cuts; 10y at 5.3%','2013-08':'Taper tantrum','2020-03':'Covid crash',
 '2021-02':'Last month on standalone P/E','2021-03':'NSE switches P/E to consolidated (31 Mar 2021)','2022-06':'2022 low','2025-02':'Post-2021 high',
 '2026-03':'Mar 2026 sell-off','2026-10':'Before the November rally','2026-11':'Latest month with both series'}

wb=openpyxl.Workbook()
ws=wb.active; ws.title='README'
lines=[('Test 07: Is the Nifty cheap or expensive against bonds? (equity risk premium)',1),
('Built 9 Dec 2026 for the Jan 2027 India outlook, pillar 7 (valuation), linked to pillar 1 (the India premium) and cross-link X8 (the RBI turn).',0),('',0),
('THE QUESTION',1),
('After the 2026 rate hikes and the November rally, how much extra does the Nifty earn over a 10-year government bond, compared with its own history since 1999?',0),('',0),
('THE ANSWER IN ONE LINE',1),
('The gap is -2.6pp (Nov 2026): the Nifty earns 4.7% on its price, the 10-year bond pays 7.3%. Against the like-for-like history since the Mar 2021 switch that is the bottom quarter (26th percentile): the 2026 de-rating was cancelled out by higher bond yields, and the November rally made the gap worse than at end-2025.',0),('',0),
('THE SHEETS',1),
('1. README: this page.',0),
('2. Monthly: one row per month-end, Jan 1999 to Nov 2026. Nifty level and P/E (NSE), 10-year G-sec yield (RBI), earnings yield, the gap, and the next 12 months of Nifty price return.',0),
('3. Where_today_sits: today\'s gap against the whole history, the post-2021 history, and a sensitivity that puts pre-2021 on a consolidated footing.',0),
('4. By_period: median P/E, bond yield and gap in each market phase.',0),
('5. Gap_and_returns: past months split into five equal groups by the gap, with the Nifty\'s price return over the next 12 months.',0),
('6. What_changed_2026: Dec 2025 vs Oct and Nov 2026, split into "P/E moved" and "bond yield moved".',0),
('7. Worked_example: Nov 2026 done by hand.',0),('8. Sources.',0),('',0),
('ASSUMPTIONS AND DEFINITIONS',1),
('a) Earnings yield = 100 / P/E. It is what the Nifty earns on its price over the past 12 months (trailing, not forecast).',0),
('b) 10-year yield = RBI, month-end yield of SGL transactions in government securities with 10 years to maturity. Same RBI series from 1999 to Nov 2026, no splice.',0),
('c) Gap (equity risk premium, ERP) = earnings yield - 10-year yield, in percentage points. Negative is normal in India: earnings grow, bond coupons do not. What matters is where the gap sits against its own history.',0),
('d) The 2021 break. NSE moved the Nifty P/E from standalone to consolidated earnings on 31 Mar 2021 (40.43 -> 33.20 on the same index level). Consolidated earnings are ~20.5% higher, so the earnings yield after March 2021 is higher for the same market. We do NOT adjust the data. We compare today with (i) the whole raw history, (ii) Mar 2021 onwards only, the consolidated months (like for like), and (iii) a sensitivity (orange cell) that scales pre-2021 earnings up by 20.5%. That scaling uses the gap on one day; the true gap varied over time.',0),
('e) Next-12-month return = Nifty 50 price index 12 months later / now - 1 (no dividends). Months overlap, so 330 months hold only about 27 independent years.',0),
('f) Latest month is Nov 2026: RBI has not yet published December. Nifty P/E on 8 Dec 2026 was 21.13 (Nov-end 21.30).',0),('',0),
('CAVEATS',1),
('- Trailing P/E, not forward. Brokers use forward P/E, which looks cheaper when growth is expected. Fine for a check against history, not for a level comparison with broker numbers.',0),
('- Nifty members change over time.',0),
('- This is a valuation gauge, not a timing tool. The return table shows tendencies with wide ranges.',0),('',0),
('COLOUR KEY',1),('Blue text = typed from a source. Black = formula. Yellow row = how each column is calculated. Grey box = what the sheet does. Orange fill = an assumption. Green = key result.',0)]
for i,(t,b) in enumerate(lines,1):
    c=ws.cell(i,1,t); c.alignment=WRAP
    if b: c.font=Font(bold=True,size=12 if i==1 else 11)
ws.column_dimensions['A'].width=150

# --- Monthly
md=wb.create_sheet('Monthly')
box(md,['WHAT THIS SHEET DOES','One row per month-end, Jan 1999 to Nov 2026. Blue = typed from a source. Everything else is a formula.',
 'Earnings yield is the P/E turned upside down: at a P/E of 21.3 the Nifty earns 100 / 21.3 = 4.7% on its price.',
 'Gap = earnings yield minus the 10-year government bond yield. More negative = equities expensive against bonds.',
 'Column I flags the 2021 accounting break. Column J is filled in only after the break (used for the like-for-like comparison).'],11)
explain(md,7,['Month','Last trading day (NSE)','Nifty 50 close (NSE)','Nifty 50 trailing P/E (NSE)','10-year G-sec yield, % (RBI, month-end)','= 100 / D: earnings yield, %','= F - E: gap (ERP), pp','= Nifty close 12 months later / C - 1, % (blank for the last 12 months)','1 = before 31 Mar 2021 (standalone P/E); 0 = after','= G if after the break, else blank','What was going on'])
header(md,8,['Month','Date','Nifty 50','P/E','10y G-sec, %','Earnings yield, %','Gap (ERP), pp','Nifty return next 12m, %','Standalone era? (1/0)','Gap, post-2021 only','Context'])
R0=9
for i,m in enumerate(months):
    r=R0+i; n=nifty[m]
    md.cell(r,1,m); md.cell(r,2,n['date'])
    c=md.cell(r,3,float(n['nifty_close'])); c.font=IN; c.number_format='#,##0.00'
    c=md.cell(r,4,float(n['pe'])); c.font=IN; c.number_format='0.00'
    c=md.cell(r,5,g10[m]); c.font=IN; c.number_format='0.00'
    md.cell(r,6,f'=100/D{r}').number_format='0.00'
    md.cell(r,7,f'=F{r}-E{r}').number_format='0.00'
    if i+12<len(months): md.cell(r,8,f'=(C{r+12}/C{r}-1)*100').number_format='0.0'
    md.cell(r,9,1 if m<'2021-03' else 0)
    md.cell(r,10,f'=IF(I{r}=0,G{r},"")').number_format='0.00'
    md.cell(r,11,EVENTS.get(m,''))
LR=R0+len(months)-1
widths(md,[9,13,11,8,10,11,11,12,10,11,46]); md.freeze_panes='B9'
G=f'Monthly!$G${R0}:$G${LR}'; J=f'Monthly!$J${R0}:$J${LR}'; CUR=f'Monthly!$G${LR}'

# --- Where_today_sits
wt=wb.create_sheet('Where_today_sits')
box(wt,['WHAT THIS SHEET DOES','Puts the latest gap (Nov 2026) against history three ways. Percentile = share of past months with a lower (more expensive) gap.',
 'Row 1 uses the raw data, which mixes standalone (before 2021) and consolidated (after) earnings. Row 2 is like for like. Row 3 is a sensitivity: pre-2021 earnings scaled up by the orange factor.',
 'Read the green row: like for like, today is in the bottom quarter.'],7)
c=wt.cell(6,1,'Scale factor for pre-2021 earnings (sensitivity):'); c.font=B
c=wt.cell(6,3,40.43/33.20); c.fill=ASSUME; c.number_format='0.000'
wt.cell(6,4,'= 40.43 / 33.20, the P/E drop on 31 Mar 2021 with the index unchanged')
explain(wt,8,['Which history','Months','Median gap, pp','Lowest gap, pp','Highest gap, pp','Latest gap (Nov 2026), pp','= share of months with a lower gap than today, %'],55)
header(wt,9,['History used','Months','Median gap','Lowest','Highest','Today','Percentile of today'])
# sensitivity column on Monthly: L
md.cell(8,12,'Gap if pre-2021 earnings were consolidated (sensitivity), pp').font=B; md.cell(8,12).fill=H; md.cell(8,12).alignment=Alignment(wrap_text=True)
md.cell(7,12,'= IF standalone era, F x scale factor - E, else G').fill=NOTE
for r in range(R0,LR+1): md.cell(r,12,f'=IF(I{r}=1,F{r}*Where_today_sits!$C$6-E{r},G{r})').number_format='0.00'
md.column_dimensions['L'].width=16
L=f'Monthly!$L${R0}:$L${LR}'
rows=[('Whole history, raw (1999-2026)',G),('Mar 2021 onwards only (consolidated, like for like)',J),('Whole history, pre-2021 scaled to consolidated (sensitivity)',L)]
for k,(lab,rng) in enumerate(rows):
    r=10+k; wt.cell(r,1,lab)
    wt.cell(r,2,f'=COUNT({rng})'); wt.cell(r,3,f'=MEDIAN({rng})').number_format='0.00'
    wt.cell(r,4,f'=MIN({rng})').number_format='0.00'; wt.cell(r,5,f'=MAX({rng})').number_format='0.00'
    wt.cell(r,6,f'={CUR}').number_format='0.00'
    wt.cell(r,7,f'=COUNTIF({rng},"<"&{CUR})/COUNT({rng})*100').number_format='0'
    if k==1:
        for j in range(1,8): wt.cell(r,j).fill=KEY
wt.cell(14,1,'How to read it: in the raw history today looks middling (55th percentile), but that history is on lower, standalone earnings. Compared like for like, or with pre-2021 scaled up, today is around the 24th-26th percentile: only a quarter of months were more expensive against bonds.').alignment=WRAP
wt.merge_cells('A14:G14'); wt.row_dimensions[14].height=45
widths(wt,[52,9,12,10,10,10,14])

# --- By_period
bp=wb.create_sheet('By_period')
box(bp,['WHAT THIS SHEET DOES','Median P/E, 10-year yield and gap in each market phase. Phases are calendar ranges chosen by us (column A); all numbers are formulas on the Monthly sheet.',
 'It shows why the gap moves: in 2014-19 P/E rose while bond yields stayed high, pushing the gap to its most negative; since 2021 consolidated earnings lift the earnings yield.'],6)
explain(bp,5,['Phase','From','To','= median P/E in the phase','= median 10y yield, %','= median gap, pp'],45)
header(bp,6,['Phase','From','To','Median P/E','Median 10y, %','Median gap, pp'])
PH=[('Dot-com and after','1999-01','2003-12'),('2003-07 boom','2004-01','2007-12'),('GFC to taper tantrum','2008-01','2013-12'),('2014-19: high P/E, high yields','2014-01','2019-12'),('Covid and low rates','2020-01','2021-02'),('Consolidated P/E era','2021-04','2026-11')]
A=f'Monthly!$A${R0}:$A${LR}'
for k,(lab,a,b) in enumerate(PH):
    r=7+k; bp.cell(r,1,lab); bp.cell(r,2,a); bp.cell(r,3,b)
    for j,col in [(4,'D'),(5,'E'),(6,'G')]:
        ref=f'{chr(64+j)}{r}'; bp[ref]=ArrayFormula(ref,f'=MEDIAN(IF((Monthly!$A${R0}:$A${LR}>=B{r})*(Monthly!$A${R0}:$A${LR}<=C{r}),Monthly!${col}${R0}:${col}${LR}))'); bp[ref].number_format='0.00'
widths(bp,[34,10,10,11,12,13])

# --- Gap_and_returns
gr=wb.create_sheet('Gap_and_returns')
box(gr,['WHAT THIS SHEET DOES','Splits every month that has a next-12-month return (Jan 1999 to Nov 2025) into five equal groups by the gap, then looks at what the Nifty did over the following 12 months.',
 'Raw history, so pre-2021 months are on standalone earnings (see README d). Overlapping 12-month windows mean far fewer independent observations than months: read the direction, not the decimals.',
 'Where does today fall? Raw gap -2.64 sits at the border of groups 3 and 4. Put on the old standalone footing (gap about -3.4), it falls in group 2.'],8)
explain(gr,6,['Group (1 = most expensive against bonds)','= lower bound of the gap in the group','= upper bound','Months in the group','= median Nifty price return over the next 12 months, %','= share of months with a positive next-12m return, %'],55)
header(gr,7,['Group','Gap from, pp','Gap to, pp','Months','Median next-12m return, %','Share positive, %'])
H8=f'Monthly!$H${R0}:$H${LR}'
gr.cell(15,1,'Helper: gap only where a next-12m return exists'); gr.cell(15,1).font=B
for k in range(5):
    r=8+k; gr.cell(r,1,['1 (lowest gap: most expensive)','2','3','4','5 (highest gap: cheapest)'][k])
    lo=f'PERCENTILE($N$9:$N$400,{k*0.2})'; hi=f'PERCENTILE($N$9:$N$400,{(k+1)*0.2})'
    gr.cell(r,2,f'={lo}').number_format='0.00'; gr.cell(r,3,f'={hi}').number_format='0.00'
    cond=f'($N$9:$N$400>=B{r})*($N$9:$N$400{"<=" if k==4 else "<"}C{r})'
    gr.cell(r,4,f'=SUMPRODUCT({cond}*($N$9:$N$400<>""))')
    gr[f'E{r}']=ArrayFormula(f'E{r}',f'=MEDIAN(IF({cond}*($N$9:$N$400<>""),$O$9:$O$400))'); gr[f'E{r}'].number_format='0.0'
    gr.cell(r,6,f'=SUMPRODUCT({cond}*($N$9:$N$400<>"")*($O$9:$O$400>0))/D{r}*100').number_format='0'
gr.cell(8,14,'Gap (helper)').font=B; gr.cell(8,15,'Next-12m return (helper)').font=B
for i in range(len(months)-12):
    r=R0+i; gr.cell(9+i,14,f'=Monthly!G{r}').number_format='0.00'; gr.cell(9+i,15,f'=Monthly!H{r}').number_format='0.0'
widths(gr,[30,12,12,9,16,14])

# --- What_changed_2026
wc=wb.create_sheet('What_changed_2026')
box(wc,['WHAT THIS SHEET DOES','Compares end-2025 with Oct 2026 (after the de-rating) and Nov 2026 (after the rally). Splits the change in the gap into the part from the P/E and the part from the bond yield.',
 'Gap change = earnings-yield change (P/E effect) - bond-yield change (rates effect).'],6)
explain(wc,5,['Month','P/E (NSE)','= 100 / P/E','10y yield, % (RBI)','= C - D'],40)
header(wc,6,['Month','P/E','Earnings yield, %','10y yield, %','Gap, pp'])
for k,m in enumerate(['2025-12','2026-10','2026-11']):
    r=7+k; rr=R0+months.index(m); wc.cell(r,1,m)
    wc.cell(r,2,f'=Monthly!D{rr}').number_format='0.00'; wc.cell(r,3,f'=Monthly!F{rr}').number_format='0.00'
    wc.cell(r,4,f'=Monthly!E{rr}').number_format='0.00'; wc.cell(r,5,f'=Monthly!G{rr}').number_format='0.00'
header(wc,11,['Change','P/E effect (earnings yield), pp','Rates effect (minus bond-yield change), pp','Total change in gap, pp',''])
for k,(lab,a,b) in enumerate([('Dec 2025 -> Oct 2026 (de-rating)',7,8),('Oct -> Nov 2026 (rally)',8,9),('Dec 2025 -> Nov 2026 (whole year)',7,9)]):
    r=12+k; wc.cell(r,1,lab)
    wc.cell(r,2,f'=C{b}-C{a}').number_format='+0.00;-0.00'; wc.cell(r,3,f'=-(D{b}-D{a})').number_format='+0.00;-0.00'; wc.cell(r,4,f'=B{r}+C{r}').number_format='+0.00;-0.00'
    if k==2:
        for j in range(1,5): wc.cell(r,j).fill=KEY
wc.cell(16,1,'Read: the P/E fell from 22.75 to 19.30 by October (earnings yield +0.8pp), but the 10-year yield rose 0.75pp, so the gap did not improve. The November rally then took the P/E back to 21.3 with yields still high: the gap is now 0.4pp worse than at end-2025.').alignment=WRAP
wc.merge_cells('A16:E16'); wc.row_dimensions[16].height=45
widths(wc,[36,18,22,18,10])

# --- Worked example
we=wb.create_sheet('Worked_example')
box(we,['WORKED EXAMPLE: November 2026, by hand'],6)
steps=[('Nifty 50 close, 30 Nov 2026 (NSE)','26,150.55'),('Nifty 50 P/E that day (NSE)','21.30'),
 ('Step 1. Earnings yield = 100 / P/E','100 / 21.30 = 4.69%'),
 ('In words','For every Rs 100 of Nifty bought, the companies earned Rs 4.69 over the past year.'),
 ('10-year G-sec yield, Nov 2026 month-end (RBI)','7.34%'),
 ('Step 2. Gap = earnings yield - bond yield','4.69 - 7.34 = -2.64pp'),
 ('Step 3. Compare (Mar 2021 onwards, consolidated earnings: 69 months)','Median -2.47, range -3.37 to -1.66. 26% of months had a lower gap: today is in the bottom quarter.'),
 ('Step 4. Same month on the old footing (rough)','Earnings yield on standalone earnings would be about 4.69 / 1.205 = 3.89%, gap about -3.45pp. In the raw pre-2021 history that is the 2nd of five groups.'),
 ('Check','Monthly sheet, last row: F = 4.69, G = -2.64.')]
for i,(a,b) in enumerate(steps):
    r=3+i; we.cell(r,1,a).font=B; c=we.cell(r,2,b); c.alignment=WRAP
we.column_dimensions['A'].width=55; we.column_dimensions['B'].width=95

# --- Sources
so=wb.create_sheet('Sources')
src=[('Series','Source','Detail'),
 ('Nifty 50 P/E and close','NSE, niftyindices.com, Reports > Historical data (P/E, P/B & Div. Yield; Price)','Last trading day of each month, Jan 1999 to 8 Dec 2026. Pulled 9 Dec 2026. File raw/nifty_monthend_pe_nse.csv.'),
 ('10-year G-sec yield','RBI, Handbook of Statistics on the Indian Economy, table "Month-end Yield of SGL Transactions in Government Dated Securities for Various Maturities", 10-year row','Editions 2008-2026 (table number changes: 192, 190, 183, 187, 181, 179, 176, 180, 177, 178). Overlapping values agree in every edition. Jul-Nov 2026 from the same report in RBI DBIE. File raw/rbi_hbs_10y_sgl_monthend.csv.'),
 ('2021 P/E switch','NSE P/E on 30 Mar 2021 (40.43) and 31 Mar 2021 (33.20); see Test 05 raw/nifty_pe_switch_mar2021.csv','Used only for the README note and the sensitivity factor.')]
for i,row in enumerate(src,1):
    for j,v in enumerate(row,1):
        c=so.cell(i,j,v); c.alignment=WRAP
        if i==1: c.font=B; c.fill=H
widths(so,[24,70,90])
wb.save(OUT); print('saved',OUT,len(months),'months')
