# Test 04 workbook: what followed past bursts of FPI buying. Built 9 Dec 2026.
import csv, os, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L
HERE=os.path.dirname(os.path.abspath(__file__)); RAW=HERE+'/raw/'; OUT=HERE+'/test-04-data.xlsx'
B=Font(bold=True); H=PatternFill('solid',fgColor='DDEBF7'); IN=Font(color='0000FF')
NOTE=PatternFill('solid',fgColor='FFF2CC'); BOX=PatternFill('solid',fgColor='F2F2F2'); ASSUME=PatternFill('solid',fgColor='FCE4D6')
KEY=PatternFill('solid',fgColor='E2EFDA'); WRAP=Alignment(wrap_text=True,vertical='top')
def box(ws,lines,w=10):
    for i,t in enumerate(lines,1):
        c=ws.cell(i,1,t); c.fill=BOX; c.alignment=WRAP
        if i==1: c.font=Font(bold=True,size=12)
        ws.merge_cells(start_row=i,start_column=1,end_row=i,end_column=w)
        ws.row_dimensions[i].height=15 if len(t)<140 else 30
def explain(ws,r,texts,h=110):
    for j,t in enumerate(texts,1):
        if t.startswith('='): t='Calc: '+t[1:].strip()
        c=ws.cell(r,j,t); c.fill=NOTE; c.alignment=WRAP; c.font=Font(italic=True,size=9)
    ws.row_dimensions[r].height=h
def header(ws,r,texts):
    for j,t in enumerate(texts,1):
        c=ws.cell(r,j,t); c.font=B; c.fill=H; c.alignment=Alignment(wrap_text=True,vertical='center')
    ws.row_dimensions[r].height=48
rd=lambda f:{r['month']:r for r in csv.DictReader(open(RAW+f))}
fpi=rd('nsdl_fpi_monthly.csv'); mk=rd('markets_monthly.csv'); fx=rd('inr_monthly.csv'); nf=rd('nifty_monthly.csv')
months=sorted(set(fpi)|set(mk))
months=[m for m in months if m>='2001-12' and m<='2026-11']   # Dec 2026 is a partial month, left out

wb=openpyxl.Workbook()
ws=wb.active; ws.title='README'
lines=[('Test 04: After past bursts of foreign buying, what usually happened next?',1),
('Built 9 Dec 2026. Each sheet opens with a grey box (what it does) and a yellow row (how each column is calculated). Blue = typed from a source. Black = formula. Orange = an assumption you can change. Green = a headline result.',0),
('',0),('THE IDEA IN ONE PARAGRAPH',1),
('In Nov 2026 foreign investors (FPIs) bought a record ~$17bn of Indian shares after months of selling. We look for every earlier month that looked like this (unusually big buying straight after a selling spell) and record what happened over the next 6 and 12 months: did foreigners keep buying, did the Indian market rise in dollars, and did it beat other emerging markets? Then we compare with an ordinary month, so we know whether a burst tells us anything special.',0),
('',0),('SHEETS, IN ORDER',1),
('1. Assumptions: what counts as a "burst" (change the orange cells and the burst list updates).',0),
('2. Monthly_data: one row per month, Dec 2001 to Nov 2026: flows, rupee, Nifty, Sensex, EM index, and every calculation.',0),
('3. Bursts: the burst months found, and what followed each one.',0),
('4. Summary: bursts vs an ordinary month (averages, medians, hit rates).',0),
('5. Worked_example: the Nov 2026 test done by hand.',0),
('6. Sources.',0),
('',0),('KEY ASSUMPTIONS',1),
('a) Flows are converted to US dollars at the month\'s rupee rate, so 2003 and 2026 can be compared.',0),
('b) "Unusually big" is judged against the previous 3 years, not in absolute terms: a month counts if buying is more than 2 x the usual monthly swing (standard deviation) of the previous 36 months. This stops recent years always looking biggest just because the market is bigger.',0),
('c) "After a selling spell" = the 6 months before added up to net selling.',0),
('d) Market return = Nifty 50 in US dollars (Nifty / INR), month-end to month-end (Sai, 9 Dec: compare with EM on Nifty). Nifty history starts Oct 2007, which covers every burst (all after 2009). Sensex is kept as a cross-check; the two are within ~2pp. Price return, no dividends.',0),
('e) Emerging markets = the iShares MSCI Emerging Markets ETF (EEM) price in USD, from May 2003. "India vs EM" = Nifty USD return minus EEM return.',0),
('f) "Ordinary month" = the average or median over all months from Jan 2009 to Nov 2025 (all past bursts fall after 2009, and a full 12-month outcome needs to be known).',0),
('g) Only 6 past bursts: a base rate, not a law. Read the table, not just the averages.',0)]
for i,(t,b) in enumerate(lines,1):
    c=ws.cell(i,1,t); c.alignment=WRAP
    if b: c.font=Font(bold=True,size=13 if i==1 else 11)
ws.column_dimensions['A'].width=160

a=wb.create_sheet('Assumptions')
box(a,['WHAT THIS SHEET DOES','The rules for what counts as a "burst". Change an orange cell and Monthly_data, Bursts and Summary all update.'],4)
header(a,4,['Assumption','Value','Why','Used in'])
rows=[('Burst size: flows above this many x the usual monthly swing',2,'2 standard deviations = roughly the top 2-3% of months in a normal spread. Strict enough to catch only real bursts.','Monthly_data col J'),
('Look-back for "usual swing" (months)',36,'3 years: long enough to be stable, short enough to adjust as the market grows.','Monthly_data col G'),
('Selling spell before (months)',6,'The Nov 2026 pattern: the 6 months before were net selling.','Monthly_data col I'),
('"Ordinary month" comparison starts',2009,'All past bursts fall after 2009; using 2009+ avoids the 2003-07 boom flattering the comparison.','Summary')]
for i,x in enumerate(rows):
    for j,v in enumerate(x,1): c=a.cell(5+i,j,v); c.alignment=WRAP
    a.cell(5+i,2).fill=ASSUME
for c_,w_ in zip('ABCD',[52,10,80,22]): a.column_dimensions[c_].width=w_
A={'K':'Assumptions!$B$5','LB':'Assumptions!$B$6','P6':'Assumptions!$B$7','Y0':'Assumptions!$B$8'}

md=wb.create_sheet('Monthly_data')
box(md,['WHAT THIS SHEET DOES','One row per month, Dec 2001 to Nov 2026. Columns B-E and T are raw data (blue). Everything else is a formula. Nifty columns T-Y start Oct 2007.',
 'Flows: NSDL equity net investment by FPIs, Rs crore, turned into US$ million. Burst test: column J = 1 when this month is a burst.',
 'Forward-looking columns (next 6 / 12 months) are blank where the future is not known yet.'],20)
explain(md,6,['Month','FPI net equity investment, Rs crore (NSDL)','Rupees per US$ (month-end; FRED monthly average before Dec 2003)','Sensex, month-end close','EM ETF (EEM) price, US$, month-end',
 '= B x 10 / C. Flows in US$ million (1 crore = 10 million)',
 '= standard deviation of F over the previous 36 months (the "usual swing")','= F / G: how many usual swings this month is','= sum of F over the previous 6 months',
 '= 1 if H > burst size AND I < 0, else 0','= sum of F over the next 6 months','= sum of F over the next 12 months',
 '= D / C: Sensex in US$','= Sensex US$ return over the next 6 months, %','= over the next 12 months, %','= EEM return over the next 12 months, %','= O - P: India minus EM over the next 12 months, pp','= EEM return over the next 6 months, %','= N - R: India minus EM, next 6 months, pp','Nifty 50, month-end close (from Oct 2007)','= T / C: Nifty in US$','= Nifty US$ return over the next 12 months, %','= V - P: India (Nifty) minus EM, next 12 months, pp','= Nifty US$ return over the next 6 months, %','= X - R: India (Nifty) minus EM, next 6 months, pp'],130)
header(md,7,['Month','FPI equity, Rs cr','INR per US$','Sensex','EEM (US$)','Flow, US$ m','Usual swing (sd, 36m)','Size vs usual swing (x)','Prior 6m flows, US$ m','Burst? (1/0)','Next 6m flows, US$ m','Next 12m flows, US$ m','Sensex in US$','Next 6m return, % (US$)','Next 12m return, % (US$)','EM next 12m, %','India - EM, next 12m (pp)','EM next 6m, %','India - EM, next 6m (pp)','Nifty 50','Nifty in US$','Nifty next 12m, % (US$)','Nifty - EM, next 12m (pp)','Nifty next 6m, % (US$)','Nifty - EM, next 6m (pp)'])
R0=8; N=len(months); RL=R0+N-1; ROW={}
for i,mo in enumerate(months):
    r=R0+i; ROW[mo]=r
    md.cell(r,1,mo)
    if mo in fpi: md.cell(r,2,float(fpi[mo]['equity_inr_cr'])).font=IN
    md.cell(r,3,float(fx[mo]['inr_per_usd'])).font=IN
    if mk.get(mo,{}).get('sensex'): md.cell(r,4,float(mk[mo]['sensex'])).font=IN
    if mk.get(mo,{}).get('eem_usd'): md.cell(r,5,float(mk[mo]['eem_usd'])).font=IN
    md.cell(r,6,f'=IF(B{r}="","",B{r}*10/C{r})')
    # sd over previous LB months, using OFFSET so the look-back is an assumption
    md.cell(r,7,f'=IF(ROW()-{R0}<{A["LB"]},"",STDEV(OFFSET(F{r},-{A["LB"]},0,{A["LB"]},1)))')
    md.cell(r,8,f'=IF(OR(G{r}="",F{r}=""),"",F{r}/G{r})')
    md.cell(r,9,f'=IF(ROW()-{R0}<{A["P6"]},"",SUM(OFFSET(F{r},-{A["P6"]},0,{A["P6"]},1)))')
    md.cell(r,10,f'=IF(OR(H{r}="",I{r}=""),0,IF(AND(H{r}>{A["K"]},I{r}<0),1,0))')
    md.cell(r,11,f'=IF({RL}-ROW()<6,"",SUM(F{r+1}:F{r+6}))')
    md.cell(r,12,f'=IF({RL}-ROW()<12,"",SUM(F{r+1}:F{r+12}))')
    md.cell(r,13,f'=IF(D{r}="","",D{r}/C{r})')
    md.cell(r,14,f'=IF(OR({RL}-ROW()<6,M{r}=""),"",(M{r+6}/M{r}-1)*100)' if i+6<N else '')
    md.cell(r,15,f'=IF(OR({RL}-ROW()<12,M{r}=""),"",(M{r+12}/M{r}-1)*100)' if i+12<N else '')
    md.cell(r,16,f'=IF(OR(E{r}="",E{r+12}=""),"",(E{r+12}/E{r}-1)*100)' if i+12<N else '')
    md.cell(r,17,f'=IF(OR(O{r}="",P{r}=""),"",O{r}-P{r})' if i+12<N else '')
    md.cell(r,18,f'=IF(OR(E{r}="",E{r+6}=""),"",(E{r+6}/E{r}-1)*100)' if i+6<N else '')
    md.cell(r,19,f'=IF(OR(N{r}="",R{r}=""),"",N{r}-R{r})' if i+6<N else '')
    if mo in nf: md.cell(r,20,float(nf[mo]['nifty'])).font=IN
    md.cell(r,21,f'=IF(T{r}="","",T{r}/C{r})')
    md.cell(r,22,f'=IF(OR(U{r}="",U{r+12}=""),"",(U{r+12}/U{r}-1)*100)' if i+12<N else '')
    md.cell(r,23,f'=IF(OR(V{r}="",P{r}=""),"",V{r}-P{r})' if i+12<N else '')
    md.cell(r,24,f'=IF(OR(U{r}="",U{r+6}=""),"",(U{r+6}/U{r}-1)*100)' if i+6<N else '')
    md.cell(r,25,f'=IF(OR(X{r}="",R{r}=""),"",X{r}-R{r})' if i+6<N else '')
    for j in (21,22,23,24,25): md.cell(r,j).number_format='0.0'
    for j,fmt in [(6,'#,##0'),(7,'#,##0'),(8,'0.0'),(9,'#,##0'),(11,'#,##0'),(12,'#,##0'),(13,'0.0'),(14,'0.0'),(15,'0.0'),(16,'0.0'),(17,'0.0'),(18,'0.0'),(19,'0.0')]:
        md.cell(r,j).number_format=fmt
for i in range(1,26): md.column_dimensions[L(i)].width=11
md.freeze_panes='B8'

# Bursts: static list of months the flag picks out at the default settings (the flag column is the live test)
import pandas as pd
bursts=['2009-05','2012-02','2016-03','2017-03','2019-03','2020-08','2026-11']
bs=wb.create_sheet('Bursts')
box(bs,['WHAT THIS SHEET DOES','Every month that passes the burst test (Monthly_data column J = 1) at the default settings, and what followed. Values are pulled from Monthly_data with INDEX/MATCH.',
 'If you change the Assumptions, check column J on Monthly_data for the new list (this sheet lists the default 2x / 6-month result).'],12)
bs.cell(5,1,'Count of bursts found by the live test (all months, incl. Nov 2026):'); bs.cell(5,6,f'=SUM(Monthly_data!J{R0}:J{RL})').fill=KEY
explain(bs,6,['Burst month','= flow that month, US$ m','= size vs usual swing (x)','= prior 6 months flows, US$ m','= next 6m flows','= next 12m flows','= Nifty US$ return, next 6m','= Nifty US$ return, next 12m','= Nifty - EM, next 6m','= Nifty - EM, next 12m','= cross-check: Sensex US$ return, next 12m','= cross-check: Sensex - EM, next 12m','What was going on (context)'],80)
header(bs,7,['Month','Flow, US$ m','Size (x usual)','Prior 6m, US$ m','Next 6m flows, US$ m','Next 12m flows, US$ m','Nifty return next 6m, % (US$)','Nifty return next 12m, % (US$)','Nifty - EM next 6m, pp','Nifty - EM next 12m, pp','Sensex return next 12m, % (check)','Sensex - EM next 12m, pp (check)','Context'])
ctx={'2009-05':'Post-Lehman recovery; general election result (stable majority)','2012-02':'Euro-crisis relief (ECB LTRO); then 2012 policy paralysis and the 2013 taper tantrum','2016-03':'Recovery after the China/commodity sell-off of early 2016','2017-03':'UP state election win; rally continued but EM did better','2019-03':'Pre-election rally; 12 months later = Covid crash (Mar 2020)','2020-08':'Post-Covid liquidity wave; India and EM both soared','2026-11':'Record buying after the 2026 AI-trade outflow. Outcome unknown.'}
look=lambda col,mo:f'=INDEX(Monthly_data!${col}${R0}:${col}${RL},MATCH("{mo}",Monthly_data!$A${R0}:$A${RL},0))'
for i,mo in enumerate(bursts):
    r=8+i; bs.cell(r,1,mo)
    for j,col in enumerate(['F','H','I','K','L','X','V','Y','W','O','Q'],2):
        c=bs.cell(r,j,look(col,mo) if (mo!='2026-11' or j<5) else 'not yet'); c.number_format='#,##0' if j in (2,4,5,6) else '0.0'
    bs.cell(r,13,ctx[mo]).alignment=WRAP
    if mo=='2026-11':
        for j in range(1,14): bs.cell(r,j).fill=KEY
past=f'8:13'
for i,w in enumerate([10,11,10,12,12,12,11,11,11,11,11,11,60],1): bs.column_dimensions[L(i)].width=w

su=wb.create_sheet('Summary')
box(su,['WHAT THIS SHEET DOES','Compares what followed the 6 past bursts with what follows an ordinary month (all months from Jan 2009 to Nov 2025).',
 'Hit rate = share of cases where the number was above zero. Medians are shown because with 6 cases one extreme (2020) moves the average a lot.'],5)
explain(su,4,['Measure','= average over the 6 past bursts (Bursts rows 8-13)','= median over the 6 past bursts','= share of the 6 bursts above zero','= average over all months 2009-Nov 2025 (Monthly_data)','= median over those months','= share of those months above zero'],70)
header(su,5,['Measure','Bursts: average','Bursts: median','Bursts: hit rate','Ordinary month: average','Ordinary month: median','Ordinary month: hit rate'])
meas=[('Foreign flows, next 6 months (US$ m)','E','K','#,##0'),('Foreign flows, next 12 months (US$ m)','F','L','#,##0'),('Nifty in US$, next 6 months (%)','G','X','0.0'),('Nifty in US$, next 12 months (%)','H','V','0.0'),('Nifty minus EM, next 6 months (pp)','I','Y','0.0'),('Nifty minus EM, next 12 months (pp)','J','W','0.0'),('Cross-check: Sensex in US$, next 12 months (%)','K','O','0.0'),('Cross-check: Sensex minus EM, next 12 months (pp)','L','Q','0.0')]
cond=f'Monthly_data!$A${R0}:$A${RL},">="&{A["Y0"]}&"-01",Monthly_data!$A${R0}:$A${RL},"<=2025-11"'
for i,(lab,bc,mc,fmt) in enumerate(meas):
    r=6+i; su.cell(r,1,lab)
    br=f'Bursts!{bc}8:{bc}13'
    su.cell(r,2,f'=AVERAGE({br})'); su.cell(r,3,f'=MEDIAN({br})'); su.cell(r,4,f'=COUNTIF({br},">0")/COUNT({br})')
    rng=f'Monthly_data!${mc}${R0}:${mc}${RL}'
    su.cell(r,5,f'=AVERAGEIFS({rng},{cond})')
    # median and hit rate over the window: rows for 2009-01..2025-11 are a fixed block
    r1=ROW['2009-01']; r2=ROW['2025-11']
    su.cell(r,6,f'=MEDIAN(Monthly_data!{mc}{r1}:{mc}{r2})'); su.cell(r,7,f'=COUNTIF(Monthly_data!{mc}{r1}:{mc}{r2},">0")/COUNT(Monthly_data!{mc}{r1}:{mc}{r2})')
    for j in (2,3,5,6): su.cell(r,j).number_format=fmt
    for j in (4,7): su.cell(r,j).number_format='0%'
for r in (7,9,11):
    for j in (3,4,6,7): su.cell(r,j).fill=KEY
su.cell(14,1,'Note: the median and hit rate for ordinary months use the fixed block Jan 2009 to Nov 2025 (changing the start year on Assumptions only moves the averages).').font=Font(italic=True,size=9)
su.cell(16,1,'Reading').font=B
su.cell(17,1,'Foreigners kept buying after every past burst (6 of 6 positive over the next 12 months, and about 1.5x a normal year). But the market did not reliably do better than usual: Nifty dollar returns ranged from -32% to +50%, and the Nifty beat EM in only 3 of 6. Flows persist; outperformance is not promised.')
su.cell(17,1).alignment=WRAP; su.merge_cells('A17:G17'); su.row_dimensions[17].height=45
su.column_dimensions['A'].width=42
for c_ in 'BCDEFG': su.column_dimensions[c_].width=15

we=wb.create_sheet('Worked_example')
box(we,['WHAT THIS SHEET DOES','The burst test for Nov 2026, by hand, one step per row.'],4)
header(we,4,['Step','What we do','Number','How'])
r=ROW['2026-11']
steps=[('1','FPI equity flow, Nov 2026 (Rs crore)',f'=Monthly_data!B{r}','NSDL'),
('2','Rupee per US$, end Nov 2026',f'=Monthly_data!C{r}',''),
('3','Flow in US$ million','=C5*10/C6','x 10 (1 crore = 10 million), / INR'),
('4','Usual monthly swing over Nov 2023-Oct 2026 (US$ m)',f'=Monthly_data!G{r}','Standard deviation of the 36 monthly flows before'),
('5','Size vs usual swing (x)','=C7/C8','Burst if above 2'),
('6','Flows in the 6 months before (US$ m)',f'=Monthly_data!I{r}','May-Oct 2026. Burst needs this below 0'),
('7','Burst?','=IF(AND(C9>2,C10<0),"Yes","No")','Both conditions met'),
('8','Biggest earlier burst size (x)','=MAX(Bursts!C8:C13)','Nov 2026 is the largest burst in 25 years')]
for i,(s,w,v,h) in enumerate(steps):
    rr=5+i; we.cell(rr,1,s); we.cell(rr,2,w); c=we.cell(rr,3,v); we.cell(rr,4,h); c.number_format='#,##0.0'
for i,w in enumerate([6,55,14,60],1): we.column_dimensions[L(i)].width=w

so=wb.create_sheet('Sources')
header(so,1,['Source','Detail'])
src=[('NSDL','FPI Monitor > Reports > FPI Net Investment Details (Calendar Year), monthly, equity column (Rs crore), 2002 to 8 Dec 2026. fpi.nsdl.co.in. Equity includes primary-market purchases (IPOs, QIPs).'),
('Sensex, EEM, INR','Yahoo Finance monthly closes (^BSESN, EEM, INR=X). INR before Dec 2003 from FRED EXINUS monthly averages (rupee was stable then).'),
('Nifty and Sensex','Nifty 50 (Yahoo ^NSEI) is the main series for returns (from Oct 2007, covers every burst). Sensex (Yahoo ^BSESN) goes back to 1997 and is kept as a cross-check.'),
('Pulled','9 Dec 2026. Dec 2026 (partial month: +Rs15,780 crore to 8 Dec) is not used in the calculations.')]
for i,(x,y) in enumerate(src,2):
    so.cell(i,1,x); c=so.cell(i,2,y); c.alignment=WRAP
so.column_dimensions['A'].width=20; so.column_dimensions['B'].width=140
wb.save(OUT); print('saved')
