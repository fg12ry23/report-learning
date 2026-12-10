# Test 04 follow-up 4c (10 Dec 2026): redefine a burst as flow above the trailing 3-year AVERAGE + 2 x the usual swing.
# The original test (kept unchanged) asks "flow / usual swing > 2", which quietly treats a normal month as zero.
# Run AFTER build-test-04.py and build-test-04b-split.py: opens test-04-data.xlsx and adds MeanAdj_data and MeanAdj_bursts.
# No new data: uses only the columns already in Monthly_data and Split_data (raw/ CSVs). Recalculate with LibreOffice afterwards.
import os, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L
HERE=os.path.dirname(os.path.abspath(__file__)); OUT=HERE+'/test-04-data.xlsx'
B=Font(bold=True); H=PatternFill('solid',fgColor='DDEBF7')
NOTE=PatternFill('solid',fgColor='FFF2CC'); BOX=PatternFill('solid',fgColor='F2F2F2'); KEY=PatternFill('solid',fgColor='E2EFDA')
DROP=PatternFill('solid',fgColor='F8CBAD'); WRAP=Alignment(wrap_text=True,vertical='top')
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

wb=openpyxl.load_workbook(OUT)
for n in ('MeanAdj_data','MeanAdj_bursts'):
    if n in wb.sheetnames: del wb[n]
md=wb['Monthly_data']; sp=wb['Split_data']
K='Assumptions!$B$5'; LB='Assumptions!$B$6'
R0=8; ROW={}; r=R0
while md.cell(r,1).value: ROW[md.cell(r,1).value]=r; r+=1
RL=r-1
SROW={}; r=8
while sp.cell(r,1).value: SROW[sp.cell(r,1).value]=r; r+=1

# ---------- MeanAdj_data: same rows as Monthly_data ----------
ma=wb.create_sheet('MeanAdj_data',index=wb.sheetnames.index('Worked_example'))
box(ma,['WHAT THIS SHEET DOES',
 'Re-runs the burst test with a different yardstick. OLD (Test 04): a burst is a month whose buying is more than 2 x the usual swing, i.e. flow / swing > 2. That measures distance from ZERO. NEW (4c): a burst is a month whose buying is more than 2 swings above the AVERAGE month of the previous 3 years, i.e. (flow - average) / swing > 2. That measures distance from NORMAL.',
 'Why it matters: when foreigners were buying on average in the 3 years before, the new bar is higher (fewer bursts). When they were selling on average (as in 2023-26), the new bar is lower and the month looks even more unusual.',
 'Rows line up exactly with Monthly_data (row 8 = Dec 2001). Columns A-C and F, H, I are pulled from Monthly_data; D, E, G, J, K are new. Columns L-R do the same for exchange (secondary) buying only, using Split_data (from Dec 2012, when 36 months of split exist). Same 2x and 36-month settings as Assumptions (change B5 or B6 there and this sheet follows). The 6-month selling-spell rule is unchanged.'],18)
explain(ma,6,['Month','= Monthly_data F: FPI equity flow, US$ m','= Monthly_data G: usual swing (standard deviation of the previous 36 months), US$ m',
 '= average of the previous 36 months of flows (Monthly_data F), US$ m. NEW','= D + 2 x C: the new burst bar, US$ m. NEW',
 '= Monthly_data H = B / C: OLD size, swings above zero','= (B - D) / C: NEW size, swings above the average month','= Monthly_data I: flows in the 6 months before, US$ m',
 '= Monthly_data J: OLD burst flag','= 1 if G > 2 AND H < 0. NEW burst flag','= "Dropped" if old=1 and new=0, "Added" if the reverse',
 '= Split_data H: exchange (secondary) flow, US$ m','= average of the previous 36 months of exchange flows','= Split_data N: usual swing of exchange flows',
 '= (L - M) / N: NEW size, exchange only','= Split_data M: exchange flows in the 6 months before','= 1 if O > 2 AND P < 0: NEW exchange-only burst','= Split_data P: OLD exchange-only flag (L / N > 2)'],120)
header(ma,7,['Month','Flow, US$ m','Usual swing, US$ m','Average month (prior 36m), US$ m','New burst bar = avg + 2 swings, US$ m','OLD size: flow / swing (x)','NEW size: (flow - avg) / swing (σ)','Prior 6m flows, US$ m','OLD burst? (1/0)','NEW burst? (1/0)','Changed?',
 'Exchange flow, US$ m','Exchange avg (prior 36m), US$ m','Exchange swing, US$ m','NEW exchange size (σ)','Exchange prior 6m, US$ m','NEW exchange burst? (1/0)','OLD exchange burst? (1/0)'])
for mo,r in ROW.items():
    i=r-R0
    ma.cell(r,1,f'=Monthly_data!A{r}'); ma.cell(r,2,f'=Monthly_data!F{r}'); ma.cell(r,3,f'=Monthly_data!G{r}')
    ma.cell(r,4,f'=IF(ROW()-{R0}<{LB},"",AVERAGE(OFFSET(Monthly_data!F{r},-{LB},0,{LB},1)))')
    ma.cell(r,5,f'=IF(OR(C{r}="",D{r}=""),"",D{r}+{K}*C{r})')
    ma.cell(r,6,f'=Monthly_data!H{r}')
    ma.cell(r,7,f'=IF(OR(C{r}="",D{r}=""),"",(B{r}-D{r})/C{r})')
    ma.cell(r,8,f'=Monthly_data!I{r}'); ma.cell(r,9,f'=Monthly_data!J{r}')
    ma.cell(r,10,f'=IF(OR(G{r}="",H{r}=""),0,IF(AND(G{r}>{K},H{r}<0),1,0))')
    ma.cell(r,11,f'=IF(I{r}=J{r},"",IF(I{r}=1,"Dropped","Added"))')
    s=SROW.get(mo)
    if s and s-8>=36:
        ma.cell(r,12,f'=Split_data!H{s}'); ma.cell(r,13,f'=AVERAGE(Split_data!H{s-36}:H{s-1})'); ma.cell(r,14,f'=Split_data!N{s}')
        ma.cell(r,15,f'=(L{r}-M{r})/N{r}'); ma.cell(r,16,f'=Split_data!M{s}')
        ma.cell(r,17,f'=IF(AND(O{r}>{K},P{r}<0),1,0)'); ma.cell(r,18,f'=Split_data!P{s}')
    for j,fmt in [(2,'#,##0'),(3,'#,##0'),(4,'#,##0'),(5,'#,##0'),(6,'0.00'),(7,'0.00'),(8,'#,##0'),(12,'#,##0'),(13,'#,##0'),(14,'#,##0'),(15,'0.00'),(16,'#,##0')]:
        ma.cell(r,j).number_format=fmt
    if mo=='2026-11':
        for j in range(1,19): ma.cell(r,j).fill=KEY
ma.cell(5,1,'Counts (all months to Nov 2026):').font=B
ma.cell(5,6,'Old bursts:'); ma.cell(5,7,f'=SUM(I{R0}:I{RL})').fill=KEY
ma.cell(5,8,'New bursts:'); ma.cell(5,9,f'=SUM(J{R0}:J{RL})').fill=KEY
ma.cell(5,12,'New exchange-only bursts:'); ma.cell(5,15,f'=SUM(Q{R0}:Q{RL})').fill=KEY
for i in range(1,19): ma.column_dimensions[L(i)].width=12
ma.column_dimensions['A'].width=10; ma.freeze_panes=f'B{R0}'

# ---------- MeanAdj_bursts ----------
bs=wb.create_sheet('MeanAdj_bursts',index=wb.sheetnames.index('Worked_example'))
box(bs,['WHAT THIS SHEET DOES',
 'Side by side: the 7 bursts found by the OLD test, scored on both yardsticks, and what followed each one. No month that failed the old test passes the new one, so this list covers every burst under either rule (check MeanAdj_data col K).',
 'Green = still a burst. Red = dropped by the new rule. The summary below compares the old set (6 past bursts), the new set, and an ordinary 12 months (2009 to Nov 2025).'],15)
explain(bs,5,['Burst month (old test)','= flow that month, US$ m','= average month over the previous 36, US$ m','= usual swing, US$ m','= new bar = avg + 2 swings, US$ m',
 '= OLD size, flow / swing','= NEW size, (flow - avg) / swing','= burst on the new rule?','= next 12m FPI flows, US$ m (Monthly_data L)','= Nifty US$ return, next 12m, % (Monthly_data V)',
 '= Nifty minus EM, next 12m, pp (Monthly_data W)','= next 12m EXCHANGE flows, US$ m (Split_data Q)','= NEW exchange-only size, σ (MeanAdj_data O)','= exchange-only burst on the new rule?','Why it changed'],100)
header(bs,6,['Month','Flow, US$ m','Average month, US$ m','Usual swing, US$ m','New bar, US$ m','OLD size (x)','NEW size (σ)','Burst on new rule?','Next 12m flows, US$ m','Nifty next 12m, % (US$)','Nifty - EM next 12m, pp','Next 12m exchange flows, US$ m','NEW exchange size (σ)','Exchange-only burst, new rule?','Why it changed'])
bursts=['2009-05','2012-02','2016-03','2017-03','2019-03','2020-08','2026-11']
why={'2009-05':'Survives, just (2.01σ). Average month before was near zero (+$0.3bn), so the two rules nearly agree.',
 '2012-02':'DROPPED (1.8σ). In 2009-11 foreigners bought ~$1.4bn in an average month, so a $5.1bn month was less unusual than it looked against zero.',
 '2016-03':'DROPPED (1.5σ). It was already borderline (2.01x); the +$0.8bn average month pushes it under.',
 '2017-03':'Survives (2.7σ), on both total and exchange-only flows.',
 '2019-03':'Survives (2.6σ), on both total and exchange-only flows.',
 '2020-08':'Survives on total flows (2.6σ). On the exchange alone still a normal month: the QIP rush.',
 '2026-11':'Gets BIGGER (3.75x to 4.0σ): the average month before was SELLING (-$1.1bn), so the distance from normal is larger than the distance from zero.'}
B0=7
for i,mo in enumerate(bursts):
    r=B0+i; m=ROW[mo]; bs.cell(r,1,mo)
    for j,f in [(2,f'MeanAdj_data!B{m}'),(3,f'MeanAdj_data!D{m}'),(4,f'MeanAdj_data!C{m}'),(5,f'MeanAdj_data!E{m}'),(6,f'MeanAdj_data!F{m}'),(7,f'MeanAdj_data!G{m}')]:
        bs.cell(r,j,'='+f)
    bs.cell(r,8,f'=IF(MeanAdj_data!J{m}=1,"Yes","No")')
    if mo!='2026-11':
        bs.cell(r,9,f'=Monthly_data!L{m}'); bs.cell(r,10,f'=Monthly_data!V{m}'); bs.cell(r,11,f'=Monthly_data!W{m}')
        bs.cell(r,12,f'=Split_data!Q{SROW[mo]}' if mo in SROW else 'n/a')
    else:
        for j in (9,10,11,12): bs.cell(r,j,'not yet')
    if ma.cell(m,15).value: bs.cell(r,13,f'=MeanAdj_data!O{m}'); bs.cell(r,14,f'=IF(MeanAdj_data!Q{m}=1,"Yes","No")')
    else: bs.cell(r,13,'n/a'); bs.cell(r,14,'n/a')
    bs.cell(r,15,why[mo]).alignment=WRAP; bs.row_dimensions[r].height=45
    for j,fmt in [(2,'#,##0'),(3,'#,##0'),(4,'#,##0'),(5,'#,##0'),(6,'0.00'),(7,'0.00'),(9,'#,##0'),(10,'0.0'),(11,'0.0'),(12,'#,##0'),(13,'0.00')]: bs.cell(r,j).number_format=fmt
    bs.cell(r,8).fill=DROP if mo in ('2012-02','2016-03') else KEY
# helper columns Q-T: the outcome only if the month passes the new rule (MEDIAN/COUNT ignore the blanks)
bs.cell(6,17,'Helper: next 12m flows if new burst').font=B; bs.cell(6,18,'Helper: Nifty 12m if new burst').font=B
bs.cell(6,19,'Helper: Nifty-EM 12m if new burst').font=B; bs.cell(6,20,'Helper: exchange 12m if new exchange burst').font=B
for i in range(6):
    r=B0+i
    bs.cell(r,17,f'=IF(H{r}="Yes",I{r},"")'); bs.cell(r,18,f'=IF(H{r}="Yes",J{r},"")'); bs.cell(r,19,f'=IF(H{r}="Yes",K{r},"")')
    bs.cell(r,20,f'=IF(N{r}="Yes",L{r},"")')
# summary
s0=B0+len(bursts)+2; P1,P2=B0,B0+5   # rows of the 6 past bursts
bs.cell(s0,1,'SUMMARY: what followed, OLD set vs NEW set vs an ordinary 12 months').font=B
explain(bs,s0+1,['Measure','= median over the 6 past bursts (old rule)','= of the 6, how many above zero','= median over past bursts that pass the new rule','= of those, how many above zero','= median, all months Jan 2009-Nov 2025','= share of those months above zero'],60)
header(bs,s0+2,['Measure','OLD set: median','OLD set: positive','NEW set: median','NEW set: positive','Ordinary 12m: median','Ordinary 12m: positive'])
sm=wb['Summary']
rows=[('Foreign flows, next 12m (US$ m)','I','Q',7,'#,##0'),('Nifty in US$, next 12m (%)','J','R',9,'0.0'),('Nifty minus EM, next 12m (pp)','K','S',11,'0.0')]
for k,(lab,oc,nc,srow,fmt) in enumerate(rows):
    r=s0+3+k; bs.cell(r,1,lab)
    bs.cell(r,2,f'=MEDIAN({oc}{P1}:{oc}{P2})'); bs.cell(r,3,f'=COUNTIF({oc}{P1}:{oc}{P2},">0")&" of "&COUNT({oc}{P1}:{oc}{P2})')
    bs.cell(r,4,f'=MEDIAN({nc}{P1}:{nc}{P2})'); bs.cell(r,5,f'=COUNTIF({nc}{P1}:{nc}{P2},">0")&" of "&COUNT({nc}{P1}:{nc}{P2})')
    bs.cell(r,6,f'=Summary!F{srow}'); bs.cell(r,7,f'=Summary!G{srow}')
    for j in (2,4,6): bs.cell(r,j).number_format=fmt
    bs.cell(r,7).number_format='0%'
    for j in (4,5): bs.cell(r,j).fill=KEY
r=s0+6; bs.cell(r,1,'Exchange-only flows, next 12m (US$ m)')
bs.cell(r,2,f'=MEDIAN(L{P1+1}:L{P2})'); bs.cell(r,3,f'=COUNTIF(L{P1+1}:L{P2},">0")&" of "&COUNT(L{P1+1}:L{P2})')
bs.cell(r,4,f'=MEDIAN(T{P1}:T{P2})'); bs.cell(r,5,f'=COUNTIF(T{P1}:T{P2},">0")&" of "&COUNT(T{P1}:T{P2})')
bs.cell(r,6,"=Split_bursts!B23"); bs.cell(r,7,"=Split_bursts!B24")
for j in (2,4,6): bs.cell(r,j).number_format='#,##0'
bs.cell(r,7).number_format='0%'
for j in (4,5): bs.cell(r,j).fill=KEY
bs.cell(r+1,1,'Exchange-only row: OLD set = the 5 past bursts with a split (2012-2020, all flows test); NEW set = past months that are bursts on exchange buying alone under the new rule (2017, 2019). Ordinary = Dec 2009-Nov 2025.').font=Font(italic=True,size=9)
bs.cell(r+2,1,'Reading').font=B
c=bs.cell(r+3,1,'Nov 2026 is still the biggest burst, and by more (4.0σ vs 2.7σ for the next one). Two past bursts drop out (2012, 2016): both came after years in which foreigners were already buying, so they were less unusual. Feb 2012 was the best flow year in the set (+$26bn), so the remaining cases look weaker: total flows stayed positive after all 4, but India beat EM in only 2 of 4, and in the two cases that are bursts on exchange buying alone (2017, 2019) foreigners were net SELLERS on the exchange over the next year. Very few cases: read as a warning, not a rule.')
c.alignment=WRAP; bs.merge_cells(start_row=r+3,start_column=1,end_row=r+3,end_column=11); bs.row_dimensions[r+3].height=60
# worked example
w0=r+5
bs.cell(w0,1,'WORKED EXAMPLE: the two yardsticks, by hand, for Nov 2026 (gets bigger) and Feb 2012 (drops out)').font=B
header(bs,w0+1,['Step','Nov 2026','Feb 2012','How'])
n,f=ROW['2026-11'],ROW['2012-02']
we=[('1. Flow in the month, US$ m','B','Monthly_data F'),('2. Average month over the previous 36, US$ m','D','Average of the 36 monthly flows before'),
 ('3. Usual swing, US$ m','C','Standard deviation of those 36 flows'),('4. OLD size = step 1 / step 3 (x)',None,'Distance from zero, in swings'),
 ('5. NEW size = (step 1 - step 2) / step 3 (σ)',None,'Distance from the average month, in swings'),('6. New bar = step 2 + 2 x step 3, US$ m',None,'Buying must clear this'),
 ('7. Prior 6 months, US$ m','H','Must be below 0 (unchanged)'),('8. Burst on old rule?',None,'Step 4 > 2 and step 7 < 0'),('9. Burst on new rule?',None,'Step 5 > 2 and step 7 < 0')]
for k,(lab,col,how) in enumerate(we):
    rr=w0+2+k; bs.cell(rr,1,lab); bs.cell(rr,4,how)
    for j,m in ((2,n),(3,f)):
        cl=L(j); a=w0+2
        if col: v=f'=MeanAdj_data!{col}{m}'
        elif k==3: v=f'={cl}{a}/{cl}{a+2}'
        elif k==4: v=f'=({cl}{a}-{cl}{a+1})/{cl}{a+2}'
        elif k==5: v=f'={cl}{a+1}+2*{cl}{a+2}'
        elif k==7: v=f'=IF(AND({cl}{a+3}>2,{cl}{a+6}<0),"Yes","No")'
        else: v=f'=IF(AND({cl}{a+4}>2,{cl}{a+6}<0),"Yes","No")'
        c=bs.cell(rr,j,v); c.number_format='0.00' if k in (3,4) else '#,##0'
for i,wd in enumerate([40,11,11,11,11,9,9,10,11,10,10,12,10,11,60,4,10,10,10,10],1): bs.column_dimensions[L(i)].width=wd

# README addition
rd=wb['README']; r=rd.max_row+2
for t,b in [('FOLLOW-UP 4c (10 Dec 2026): BURST = ABOVE AVERAGE + 2 SWINGS',1),
 ('Sai asked whether a burst should be "more than 2 sigma" (flow / swing > 2, distance from zero, the original test) or "more than mean + 2 sigma" (distance from the average month). The second is the right idea: a burst means unusual compared with normal, and normal FPI flows are not zero. Both are kept. Sheets MeanAdj_data (every month, both yardsticks) and MeanAdj_bursts (side by side, what followed, summary, worked example).',0),
 ('j) Average month = simple average of the previous 36 monthly flows (the same window as the usual swing). Burst size 2 and look-back 36 come from Assumptions B5 and B6. The 6-month selling-spell rule is unchanged. No new data: built from Monthly_data and Split_data.',0)]:
    c=rd.cell(r,1,t); c.alignment=WRAP
    if b: c.font=Font(bold=True,size=11)
    r+=1
wb.save(OUT); print('saved')
