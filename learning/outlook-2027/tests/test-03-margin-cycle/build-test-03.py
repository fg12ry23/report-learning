# Test 03 workbook: manufacturing margin cycle vs crude (RBI listed companies). Built 9 Dec 2026.
import csv, os, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L
HERE=os.path.dirname(os.path.abspath(__file__))
RAW=HERE+'/raw/'; T2=HERE+'/../test-02-crude-and-nominal-growth/raw/'
OUT=HERE+'/test-03-data.xlsx'
B=Font(bold=True); H=PatternFill('solid',fgColor='DDEBF7'); IN=Font(color='0000FF')
NOTE=PatternFill('solid',fgColor='FFF2CC'); BOX=PatternFill('solid',fgColor='F2F2F2'); ASSUME=PatternFill('solid',fgColor='FCE4D6')
KEY=PatternFill('solid',fgColor='E2EFDA')
WRAP=Alignment(wrap_text=True,vertical='top')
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
def fq_of(y,m):
    fy=y if m>=4 else y-1; q=1 if 4<=m<=6 else 2 if 7<=m<=9 else 3 if m>=10 else 4
    return f"{fy}-{str(fy+1)[2:]} Q{q}"
def num(x):
    return None if x in ('-','','@','$') else float(x)

rbi={}
for r in csv.DictReader(open(RAW+'rbi_sectorwise_q.csv')): rbi[(r['fq'],r['sector'])]=r
QS=sorted({k[0] for k in rbi})                      # 2014-15 Q1 .. 2026-27 Q2 (50 quarters)
brent={r['date'][:7]:float(r['brent']) for r in csv.DictReader(open(T2+'brent.csv'))}
inr={r['date'][:7]:float(r['inr']) for r in csv.DictReader(open(T2+'inr.csv'))}
COVID={'2020-21 Q1','2020-21 Q2','2020-21 Q3','2020-21 Q4','2021-22 Q1','2021-22 Q2'}

wb=openpyxl.Workbook()
# ---------- README
ws=wb.active; ws.title='README'
lines=[
 ('Test 03: Are manufacturing margins low, and how much do they move when crude moves?',1),
 ('Built 9 Dec 2026. Each sheet opens with a grey box (what it does) and a yellow row (how each column is calculated). Blue = typed from a source. Black = formula. Orange fill = an assumption, not data. Green = a headline result.',0),
 ('',0),('THE IDEA IN ONE PARAGRAPH',1),
 ('Consensus expects manufacturing margins to recover (+36bp in H2 FY27, +80bp in FY28) as commodity costs ease. We check three things with RBI data on ~1,800 listed manufacturing companies: (1) are margins actually low today compared with the last 12 years? (2) after past crude spikes, how much did margins recover? (3) how many bp of margin does a 10% move in crude (in rupees) take off or add, and what does that give for FY28 at $95 / $86 / $77? IT companies are used as a control group: they buy almost no raw materials, so crude should not affect their margins.',0),
 ('',0),('SHEETS, IN ORDER',1),
 ('1. Assumptions: every assumption in one place.',0),
 ('2. Monthly_crude: Brent ($/bbl) x INR = crude in rupees, monthly.',0),
 ('3. RBI_inputs: RBI quarterly numbers as published (sales, raw materials, staff, power & fuel, operating profit, and the year-on-year growth rates RBI computes on a common set of companies).',0),
 ('4. Quarterly_calc: margins and cost ratios, the like-for-like change in margin vs a year ago, and crude in rupees.',0),
 ('5. Episodes: the two past crude spikes (2014 and 2022): margin at the low point, 4 and 8 quarters later.',0),
 ('6. Sensitivity: line of best fit, change in margin vs change in crude in rupees (manufacturing, and IT as the control).',0),
 ('7. FY27_check: what the line says FY27 margins should have done so far, vs what they did.',0),
 ('8. Scenarios_FY28: crude $95 / $86 / $77 -> margin change, compared with consensus +80bp.',0),
 ('9. Worked_example: one quarter and one scenario by hand, one step per row. Start here if the formulas are confusing.',0),
 ('10. Sources.',0),
 ('',0),('KEY ASSUMPTIONS',1),
 ('a) "Margin" = operating profit / sales (RBI\'s "operating profits to sales"). Operating profit is before other income, depreciation and interest, so it is closest to EBITDA margin excluding other income.',0),
 ('b) The set of companies changes a little each quarter (1,600-1,900 manufacturing companies). Margin LEVELS are therefore approximate. For CHANGES we use RBI\'s growth rates, which RBI computes on the same companies in both years (like-for-like).',0),
 ('c) Like-for-like change in margin = margin now - margin now x (1 + sales growth) / (1 + operating profit growth). This rebuilds last year\'s margin for this year\'s companies.',0),
 ('d) The lines of best fit leave out Apr 2020-Sep 2021 (Covid lockdowns and the rebound) because sales collapsed and recovered for reasons unrelated to crude. Result with all quarters is shown alongside.',0),
 ('e) Crude affects margins with a delay (inventory, contracts, price resets). We use a 1-quarter delay as the base case: margin change this quarter vs crude change last quarter. This had the best fit. 0 and 2 quarters are shown too.',0),
 ('f) FY28 scenarios: crude flat at the scenario price all year, INR 93. FY27 average uses actual months to Nov 2026 plus Dec 2026-Mar 2027 at $95 and INR 93.',0),
 ('g) Associations, not proof: crude moves with the global cycle, so part of the link may be the cycle rather than oil costs. The IT control group is there to show how big that part might be.',0),
]
for i,(t,b) in enumerate(lines,1):
    c=ws.cell(i,1,t); c.alignment=WRAP
    if b: c.font=Font(bold=True,size=13 if i==1 else 11)
ws.column_dimensions['A'].width=160

# ---------- Assumptions
a=wb.create_sheet('Assumptions')
box(a,['WHAT THIS SHEET DOES','Every assumption used. Change an orange cell and every sheet updates.'],4)
header(a,4,['Assumption','Value','Why this value','Used in'])
assum=[('Scenario crude 1 ($/bbl)',95,'Roughly where crude is today (Brent ~$95 in early Dec 2026).','Scenarios_FY28'),
('Scenario crude 2 ($/bbl)',86,'EIA forecast for the 2027 average.','Scenarios_FY28'),
('Scenario crude 3 ($/bbl)',77,'ING forecast for 2027; also the Test 01 break-even area.','Scenarios_FY28'),
('INR per USD in FY28',93,'Close to the Nov 2026 average (93.9) and early-Dec spot.','Scenarios_FY28'),
('Brent Dec 2026-Mar 2027 ($/bbl)',95,'Assumed flat at today\'s level to complete FY27.','Monthly_crude (orange rows)'),
('INR Dec 2026-Mar 2027',93,'As above.','Monthly_crude (orange rows)'),
('Consensus margin change FY28 (bp)',80,'Nomura, as noted in the Pillar 3 file.','Scenarios_FY28'),
('Consensus margin change H2 FY27 (bp)',36,'Nomura, as above.','FY27_check'),
('Delay used (quarters)',1,'Best fit for manufacturing (see Sensitivity). Changing this here does not change the formulas; it documents the choice.','Sensitivity')]
for i,x in enumerate(assum):
    for j,v in enumerate(x,1):
        c=a.cell(5+i,j,v); c.alignment=WRAP
    a.cell(5+i,2).fill=ASSUME
a.column_dimensions['A'].width=40; a.column_dimensions['B'].width=10; a.column_dimensions['C'].width=80; a.column_dimensions['D'].width=28
A={'C1':'Assumptions!$B$5','C2':'Assumptions!$B$6','C3':'Assumptions!$B$7','FX':'Assumptions!$B$8','BDEC':'Assumptions!$B$9','FDEC':'Assumptions!$B$10','CONS28':'Assumptions!$B$11','CONSH2':'Assumptions!$B$12'}

# ---------- Monthly_crude
m=wb.create_sheet('Monthly_crude')
box(m,['WHAT THIS SHEET DOES','Brent crude ($/bbl) and the rupee, monthly from Apr 2011. Crude in rupees = Brent x INR: this is what an Indian manufacturer actually pays (a weaker rupee makes oil dearer even if Brent is flat).',
 'Orange rows (Dec 2026 to Mar 2027) are assumptions, not data (change them on the Assumptions sheet).'],5)
explain(m,5,['Calendar month','Indian financial-year quarter (FY runs April to March; Q1 = Apr-Jun)','Brent, monthly average, $/bbl. FRED MCOILBRENTEU.','Rupees per US dollar, monthly average. FRED EXINUS.','= Brent x INR. Rupees per barrel.'],70)
header(m,6,['Month','FY quarter','Brent $/bbl','INR per USD','Crude in Rs per barrel'])
r=6; y,mo=2011,4
while (y,mo)<=(2027,3):
    r+=1; key=f"{y}-{mo:02d}"
    m.cell(r,1,key); m.cell(r,2,fq_of(y,mo))
    if key in brent and key in inr:
        m.cell(r,3,brent[key]).font=IN; m.cell(r,4,inr[key]).font=IN
    else:
        m.cell(r,3,f"={A['BDEC']}"); m.cell(r,4,f"={A['FDEC']}")
        for j in range(1,6): m.cell(r,j).fill=ASSUME
    m.cell(r,5,f"=C{r}*D{r}").number_format='#,##0'
    mo+=1
    if mo==13: y+=1; mo=1
MC=r
for c_,w_ in zip('ABCDE',[10,14,12,12,16]): m.column_dimensions[c_].width=w_

# ---------- RBI_inputs
ri=wb.create_sheet('RBI_inputs')
box(ri,['WHAT THIS SHEET DOES','RBI quarterly results of listed private (non-government) non-financial companies, typed exactly as published in DBIE Table 2A. M = Manufacturing, I = IT. Amounts in Rs crore.',
 '"YoY %" columns are RBI\'s own growth rates, computed on the SAME companies in both years (like-for-like). The amounts are for whichever companies reported that quarter, so amounts in different years are not strictly comparable.',
 'Each quarter is taken from the RBI release for that quarter or the next one (RBI shows the latest and previous quarter). "-" = not reported (IT has no power & fuel line).'],14)
cols=['fq','sector','n_cos','sales','sales_yoy','raw_mat','raw_mat_yoy','staff','staff_yoy','power_fuel','power_fuel_yoy','op_profit','op_profit_yoy']
explain(ri,5,['Indian FY quarter','M = manufacturing, I = IT','Number of companies in the sample that quarter','Sales (net of excise/GST), Rs crore','Sales growth vs a year earlier, same companies, %','Cost of raw materials consumed, Rs crore','Raw-material growth, same companies, %','Staff cost, Rs crore','Staff cost growth, %','Power & fuel cost, Rs crore','Power & fuel growth, %','Operating profit (sales minus operating expenses, before other income, depreciation, interest), Rs crore','Operating profit growth, same companies, %'],80)
header(ri,6,['Quarter','Sector','No. of companies','Sales','Sales YoY %','Raw materials','Raw mat YoY %','Staff cost','Staff YoY %','Power & fuel','P&F YoY %','Operating profit','Op profit YoY %'])
RROW={}
r=6
for s in ['M','I']:
    for q in QS:
        r+=1; RROW[(q,s)]=r; d=rbi[(q,s)]
        for j,cname in enumerate(cols,1):
            v=d[cname] if j<=2 else num(d[cname])
            c=ri.cell(r,j,v)
            if j>2 and v is not None: c.font=IN; c.number_format='#,##0' if not cname.endswith('yoy') else '0.0'
for i in range(1,14): ri.column_dimensions[L(i)].width=12
ri.column_dimensions['A'].width=12

# ---------- Quarterly_calc
qc=wb.create_sheet('Quarterly_calc')
box(qc,['WHAT THIS SHEET DOES','One row per quarter. Left block = manufacturing, then IT, then crude. Margin = operating profit / sales.',
 'Like-for-like change in margin (pp): margin now minus what the margin was a year ago for the same companies. We rebuild last year\'s margin from RBI\'s growth rates: margin a year ago = margin now x (1 + sales growth) / (1 + op profit growth).',
 'Example (Q2 FY27, manufacturing): margin 14.13%; sales +25.2%, op profit +26.5% -> a year ago 14.13 x 1.252 / 1.265 = 13.98% -> change +0.14pp. See Worked_example.',
 '"Use in fit?" = 0 for Apr 2020 to Sep 2021 (Covid lockdown and rebound), so those quarters are left out of the lines of best fit. Columns P-R are blank for those quarters for that reason.'],19)
explain(qc,7,['Indian FY quarter','= Op profit / Sales (manufacturing), %','= Raw materials / Sales, %','= Staff cost / Sales, %','= Power & fuel / Sales, %',
 '= Margin - Margin x (1 + sales YoY) / (1 + op profit YoY). Like-for-like change in margin vs a year ago, percentage points (pp)',
 '= RM/Sales - RM/Sales x (1 + sales YoY) / (1 + RM YoY). Like-for-like change in raw-material share, pp',
 '= IT op profit / IT sales, %','= IT like-for-like change in margin, pp (same formula as F)',
 '= average of the 3 monthly crude-in-Rs values for this quarter','= crude in Rs vs same quarter a year earlier, %','= the previous quarter\'s value of K (crude change 1 quarter earlier)','= K two quarters earlier',
 '1 = use in lines of best fit; 0 = Covid quarter left out','= F if N=1, else blank (manufacturing margin change used in fits)','= I if N=1, else blank (IT margin change used in fits)','= L if N=1, else blank','= K if N=1, else blank','= M if N=1, else blank'],120)
header(qc,8,['Quarter','Mfg margin %','Mfg raw mat / sales %','Mfg staff / sales %','Mfg power & fuel / sales %','Mfg margin change YoY, like-for-like (pp)','Mfg RM/sales change YoY (pp)','IT margin %','IT margin change YoY (pp)','Crude in Rs/bbl (qtr avg)','Crude in Rs YoY %','Crude YoY, 1 qtr earlier','Crude YoY, 2 qtrs earlier','Use in fit? (1/0)','Fit: Mfg margin chg','Fit: IT margin chg','Fit: crude YoY (1q earlier)','Fit: crude YoY (same qtr)','Fit: crude YoY (2q earlier)'])
QROW={}
first=9
for i,q in enumerate(QS):
    r=first+i; QROW[q]=r; M_=RROW[(q,'M')]; I_=RROW[(q,'I')]
    qc.cell(r,1,q)
    qc.cell(r,2,f'=RBI_inputs!L{M_}/RBI_inputs!D{M_}*100')
    qc.cell(r,3,f'=RBI_inputs!F{M_}/RBI_inputs!D{M_}*100')
    qc.cell(r,4,f'=RBI_inputs!H{M_}/RBI_inputs!D{M_}*100')
    qc.cell(r,5,f'=RBI_inputs!J{M_}/RBI_inputs!D{M_}*100')
    qc.cell(r,6,f'=B{r}-B{r}*(1+RBI_inputs!E{M_}/100)/(1+RBI_inputs!M{M_}/100)')
    qc.cell(r,7,f'=C{r}-C{r}*(1+RBI_inputs!E{M_}/100)/(1+RBI_inputs!G{M_}/100)')
    qc.cell(r,8,f'=RBI_inputs!L{I_}/RBI_inputs!D{I_}*100')
    qc.cell(r,9,f'=H{r}-H{r}*(1+RBI_inputs!E{I_}/100)/(1+RBI_inputs!M{I_}/100)')
    qc.cell(r,10,f'=AVERAGEIF(Monthly_crude!$B$7:$B${MC},A{r},Monthly_crude!$E$7:$E${MC})').number_format='#,##0'
    # crude a year earlier: average of the same quarter label one FY back
    fy=int(q[:4]); prevq=f"{fy-1}-{str(fy)[2:]} {q[-2:]}"
    qc.cell(r,11,f'=(J{r}/AVERAGEIF(Monthly_crude!$B$7:$B${MC},"{prevq}",Monthly_crude!$E$7:$E${MC})-1)*100')
    # crude YoY lagged; for first rows compute from Monthly_crude directly
    def crude_yoy(lbl):
        fy=int(lbl[:4]); p=f"{fy-1}-{str(fy)[2:]} {lbl[-2:]}"
        return f'(AVERAGEIF(Monthly_crude!$B$7:$B${MC},"{lbl}",Monthly_crude!$E$7:$E${MC})/AVERAGEIF(Monthly_crude!$B$7:$B${MC},"{p}",Monthly_crude!$E$7:$E${MC})-1)*100'
    def back(lbl,k):
        fy=int(lbl[:4]); n=int(lbl[-1])-k
        while n<1: n+=4; fy-=1
        return f"{fy}-{str(fy+1)[2:]} Q{n}"
    qc.cell(r,12,'='+crude_yoy(back(q,1)))
    qc.cell(r,13,'='+crude_yoy(back(q,2)))
    qc.cell(r,14,0 if q in COVID else 1)
    qc.cell(r,15,f'=IF(N{r}=1,F{r},"")'); qc.cell(r,16,f'=IF(N{r}=1,I{r},"")')
    qc.cell(r,17,f'=IF(N{r}=1,L{r},"")'); qc.cell(r,18,f'=IF(N{r}=1,K{r},"")'); qc.cell(r,19,f'=IF(N{r}=1,M{r},"")')
    for j in list(range(2,10))+list(range(11,14))+list(range(15,20)): qc.cell(r,j).number_format='0.0' if j not in (6,7,9,15,16) else '0.00'
    if q in COVID:
        for j in range(1,20): qc.cell(r,j).fill=PatternFill('solid',fgColor='EDEDED')
QL=first+len(QS)-1
# summary stats under the table
s0=QL+2
qc.cell(s0,1,'Summary of mfg margin, Jun 2014 - Sep 2026').font=B
stats=[('Average',f'=AVERAGE(B{first}:B{QL})'),('Median',f'=MEDIAN(B{first}:B{QL})'),('Lowest',f'=MIN(B{first}:B{QL})'),('Highest',f'=MAX(B{first}:B{QL})'),('Latest (Q2 FY27)',f'=B{QL}'),
       ('Latest vs median (pp)',f'=B{QL}-MEDIAN(B{first}:B{QL})'),('Rank of latest (1 = lowest of 50)',f'=RANK(B{QL},B{first}:B{QL},1)'),
       ('RM/sales latest',f'=C{QL}'),('RM/sales highest',f'=MAX(C{first}:C{QL})'),('Staff/sales latest',f'=D{QL}'),('Staff/sales average',f'=AVERAGE(D{first}:D{QL})')]
for k,(lab,f) in enumerate(stats,1):
    qc.cell(s0+k,1,lab); c=qc.cell(s0+k,2,f); c.number_format='0.0'
    if lab.startswith('Latest'): c.fill=KEY
STATS={lab:f'Quarterly_calc!$B${s0+k}' for k,(lab,_) in enumerate(stats,1)}
for i in range(1,20): qc.column_dimensions[L(i)].width=12
qc.freeze_panes='B9'

# ---------- Episodes
ep=wb.create_sheet('Episodes')
box(ep,['WHAT THIS SHEET DOES','The two big crude spikes in the data: 2014 (Brent ~$110, then a crash to ~$30) and 2022 (Brent ~$112 after the Ukraine war, then a fall to ~$80).',
 'For each, we find the quarter when the manufacturing margin bottomed after the spike, then read the margin 4 and 8 quarters later. How much did margins recover, and from what level?',
 'Compare the low point with the 12-year median: both past recoveries started from a margin about 2pp BELOW normal. Today\'s margin is AT the median.'],8)
explain(ep,5,['Episode','Quarter when crude (in Rs) peaked','Quarter when mfg margin bottomed','= margin at the low point (from Quarterly_calc)','= margin 4 quarters after the low','= margin 8 quarters after the low','= E - D: recovery in 4 quarters, pp','= F - D: recovery in 8 quarters, pp','= D - 12-year median: how far below normal the low was, pp','= change in crude in Rs from the peak quarter to 4 quarters after the margin low, %'],90)
header(ep,6,['Episode','Crude peak quarter','Margin low quarter','Margin at low %','Margin +4 qtrs %','Margin +8 qtrs %','Recovery in 4 qtrs (pp)','Recovery in 8 qtrs (pp)','Low vs 12-yr median (pp)','Crude in Rs change, peak to low+4 qtrs (%)'])
def ofs(lbl,k):
    fy=int(lbl[:4]); n=int(lbl[-1])+k
    while n>4: n-=4; fy+=1
    return f"{fy}-{str(fy+1)[2:]} Q{n}"
eps=[('2014 crude crash','2014-15 Q1','2014-15 Q3'),('2022 crude spike','2022-23 Q1','2022-23 Q2'),('Today (2026 spike)','2026-27 Q3*','2026-27 Q2 (latest; not yet a low)')]
look=lambda lbl:f'INDEX(Quarterly_calc!$B${first}:$B${QL},MATCH("{lbl}",Quarterly_calc!$A${first}:$A${QL},0))'
lookJ=lambda lbl:f'INDEX(Quarterly_calc!$J${first}:$J${QL},MATCH("{lbl}",Quarterly_calc!$A${first}:$A${QL},0))'
for i,(nm,pk,lo) in enumerate(eps):
    r=7+i
    ep.cell(r,1,nm); ep.cell(r,2,pk); ep.cell(r,3,lo)
    if i<2:
        ep.cell(r,4,'='+look(lo)); ep.cell(r,5,'='+look(ofs(lo,4))); ep.cell(r,6,'='+look(ofs(lo,8)))
        ep.cell(r,7,f'=E{r}-D{r}'); ep.cell(r,8,f'=F{r}-D{r}'); ep.cell(r,9,f'=D{r}-{STATS["Median"]}')
        ep.cell(r,10,f'=({lookJ(ofs(lo,4))}/{lookJ(pk)}-1)*100')
    else:
        ep.cell(r,4,f'=Quarterly_calc!B{QL}'); ep.cell(r,9,f'=D{r}-{STATS["Median"]}')
        for j in (5,6,7,8,10): ep.cell(r,j,'not yet')
    for j in range(4,11): ep.cell(r,j).number_format='0.0'
ep.cell(7+len(eps)+1,1,'* Crude in Rs in Oct-Dec 2026 (Q3 FY27) is the highest in the data so far; the peak may not be over.').font=Font(italic=True,size=9)
ep.cell(7+len(eps)+2,1,'Reading: in both past episodes the margin rose ~2-2.5pp within a year of the low, but it was climbing back to a normal ~14-14.5%, not above it. Neither episode pushed margins well above the median for long, except the 2020-21 Covid cost cuts.').font=Font(italic=True,size=9)
for i,w in enumerate([22,14,26,12,12,12,12,12,12,16],1): ep.column_dimensions[L(i)].width=w

# ---------- Sensitivity
se=wb.create_sheet('Sensitivity')
box(se,['WHAT THIS SHEET DOES','Line of best fit: like-for-like change in margin (pp, vs a year ago) against change in crude in rupees (%, vs a year ago).',
 'Slope x 10 = how many pp of margin move for a 10% move in crude. Negative = higher crude, lower margin. R-squared (0-100%) = how much of the up-and-down in margins the crude line explains.',
 'IT is the control group: IT firms buy almost no raw materials, so any "crude effect" in IT is really the general business cycle that happens to move with crude. Manufacturing minus IT is a rough estimate of the pure crude-cost effect.',
 'Excel: SLOPE(y, x), RSQ(y, x). Blank cells (Covid quarters) are skipped automatically.'],8)
explain(se,7,['Which comparison','= SLOPE(margin change, crude change) x 10: pp per 10% crude','= RSQ(...): share of the variation explained','Number of quarters used','What it means'],60)
header(se,8,['Comparison','pp of margin per +10% crude in Rs','R-squared','Quarters','Reading'])
QC=lambda col:f'Quarterly_calc!${col}${first}:${col}${QL}'
rows=[('Manufacturing, crude same quarter',QC('O'),QC('R'),'Weak: margins do not react in the same quarter.'),
      ('Manufacturing, crude 1 quarter earlier (BASE CASE)',QC('O'),QC('Q'),'Best fit. About -0.3pp per +10% crude.'),
      ('Manufacturing, crude 2 quarters earlier',QC('O'),QC('S'),'Similar slope; effect fades after ~2 quarters.'),
      ('IT (control), crude 1 quarter earlier',QC('P'),QC('Q'),'IT shows about half the effect with no oil costs: part of the link is the global cycle, not oil.'),
      ('IT (control), crude 2 quarters earlier',QC('P'),QC('S'),'')]
for i,(lab,y,x,rd) in enumerate(rows):
    r=9+i
    se.cell(r,1,lab); se.cell(r,2,f'=SLOPE({y},{x})*10').number_format='0.00'
    se.cell(r,3,f'=RSQ({y},{x})').number_format='0%'; se.cell(r,4,f'=COUNT({y})'); se.cell(r,5,rd)
se.cell(10,2).fill=KEY
r=15
se.cell(r,1,'Manufacturing minus IT (rough "pure crude" effect), 1 qtr earlier'); se.cell(r,2,'=B10-B12').number_format='0.00'; se.cell(r,2).fill=KEY
se.cell(r,5,'Use as the LOW end of the crude effect.')
r=17
se.cell(r,1,'Same, using ALL quarters including Covid (for comparison)').font=B
se.cell(r+1,1,'Manufacturing, crude 1 quarter earlier, all quarters'); se.cell(r+1,2,f'=SLOPE({QC("F")},{QC("L")})*10').number_format='0.00'; se.cell(r+1,3,f'=RSQ({QC("F")},{QC("L")})').number_format='0%'
r=20
se.cell(r,1,'Raw materials share of sales vs crude (does crude reach costs at all?)').font=B
se.cell(r+1,1,'Mfg RM/sales change (pp) vs crude same quarter, all quarters'); se.cell(r+1,2,f'=SLOPE({QC("G")},{QC("K")})*10').number_format='0.00'; se.cell(r+1,3,f'=RSQ({QC("G")},{QC("K")})').number_format='0%'
se.cell(r+1,5,'Strong: +10% crude raises the raw-material share of sales by ~0.75pp in the same quarter. Crude clearly reaches costs; the question is how much reaches margins.')
for i,w in enumerate([58,16,12,10,80],1): se.column_dimensions[L(i)].width=w
SL={'base':'Sensitivity!$B$10','low':'Sensitivity!$B$15'}

# ---------- FY27_check
fc=wb.create_sheet('FY27_check')
box(fc,['WHAT THIS SHEET DOES','Uses the base-case line (crude 1 quarter earlier) to say what the like-for-like margin change "should" have been, and compares with what RBI data show.',
 'If actual is far above predicted, either the hit is still to come (a delay longer than usual) or companies passed costs on to customers this time. Q3 FY27 is a forecast: it uses Q2 FY27 crude (already known).',
 'Predicted = intercept + slope x crude change 1 qtr earlier. Intercept = the average margin change when crude is flat.'],7)
explain(fc,5,['Quarter','Crude in Rs YoY, 1 qtr earlier, %','= intercept + slope x B (base-case line), pp','= actual like-for-like margin change (Quarterly_calc F), pp','= D - C: gap between actual and the line, pp'],70)
header(fc,6,['Quarter','Crude YoY 1 qtr earlier (%)','Predicted margin change (pp)','Actual margin change (pp)','Actual minus predicted (pp)'])
fc.cell(16,1,'Intercept (pp): margin change when crude is flat'); fc.cell(16,2,f'=INTERCEPT({QC("O")},{QC("Q")})').number_format='0.00'
fc.cell(17,1,'Slope (pp per 1% crude)'); fc.cell(17,2,f'=SLOPE({QC("O")},{QC("Q")})').number_format='0.000'
chk=['2025-26 Q3','2025-26 Q4','2026-27 Q1','2026-27 Q2']
for i,q in enumerate(chk):
    r=7+i; qr=QROW[q]
    fc.cell(r,1,q); fc.cell(r,2,f'=Quarterly_calc!L{qr}'); fc.cell(r,3,f'=$B$16+$B$17*B{r}'); fc.cell(r,4,f'=Quarterly_calc!F{qr}'); fc.cell(r,5,f'=D{r}-C{r}')
r=11
fc.cell(r,1,'2026-27 Q3 (forecast)'); fc.cell(r,2,f'=Quarterly_calc!K{QROW["2026-27 Q2"]}'); fc.cell(r,3,f'=$B$16+$B$17*B{r}'); fc.cell(r,4,'not out yet (RBI ~Mar 2027)')
fc.cell(r,3).fill=KEY
for rr in range(7,12):
    for j in (2,3,4,5): fc.cell(rr,j).number_format='0.0' if j==2 else '0.00'
fc.cell(13,1,'Reading').font=B
fc.cell(14,1,'The line says H1 FY27 margins should have fallen ~2pp in Q2 (crude in Rs was up ~68% in Q1). They were flat. Either the squeeze is still coming (the line expects about -1.5pp in Q3 FY27, against consensus +36bp for H2 FY27), or companies have passed costs on to customers; in that case they will likely pass cheaper crude on too, and the FY28 recovery will be smaller than the line implies.')
fc.cell(14,1).alignment=WRAP; fc.merge_cells('A14:E14'); fc.row_dimensions[14].height=60
for i,w in enumerate([24,18,18,24,18],1): fc.column_dimensions[L(i)].width=w

# ---------- Scenarios_FY28
sc=wb.create_sheet('Scenarios_FY28')
box(sc,['WHAT THIS SHEET DOES','If crude averages $95, $86 or $77 in FY28 (INR 93), how much does crude in rupees fall vs FY27, and what margin change does that imply? Compared with consensus +80bp.',
 'High end uses the base-case manufacturing line. Low end uses manufacturing minus IT (strips out the part that is really the global cycle). Ignores the 1-quarter delay (it shifts timing within the year, not the full-year size).',
 'FY27 crude in Rs = average of Apr 2026-Mar 2027 on Monthly_crude (actual to Nov, assumed $95 / INR 93 for Dec-Mar).'],5)
explain(sc,6,['Line','= scenario values; FY27 column = actual + assumed months','','',''],40)
header(sc,7,['Item','FY27 (actual + assumed)','FY28 at scenario 1','FY28 at scenario 2','FY28 at scenario 3'])
fy27=f'AVERAGEIFS(Monthly_crude!$E$7:$E${MC},Monthly_crude!$A$7:$A${MC},">=2026-04",Monthly_crude!$A$7:$A${MC},"<=2027-03")'
fy27b=f'AVERAGEIFS(Monthly_crude!$C$7:$C${MC},Monthly_crude!$A$7:$A${MC},">=2026-04",Monthly_crude!$A$7:$A${MC},"<=2027-03")'
rows=[('Brent $/bbl',f'={fy27b}',f"={A['C1']}",f"={A['C2']}",f"={A['C3']}",'0.0'),
      ('INR per USD','=B10/B8',f"={A['FX']}",f"={A['FX']}",f"={A['FX']}",'0.0'),
      ('Crude in Rs per bbl',f'={fy27}','=C8*C9','=D8*D9','=E8*E9','#,##0'),
      ('Change in crude in Rs vs FY27 (%)','','=(C10/$B$10-1)*100','=(D10/$B$10-1)*100','=(E10/$B$10-1)*100','0.0'),
      ('Margin change, high end (bp) = slope x change x 10','',f"={SL['base']}*C11/10*100",f"={SL['base']}*D11/10*100",f"={SL['base']}*E11/10*100",'0'),
      ('Margin change, low end (bp) = (mfg - IT slope) x change x 10','',f"={SL['low']}*C11/10*100",f"={SL['low']}*D11/10*100",f"={SL['low']}*E11/10*100",'0'),
      ('Consensus FY28 (bp)','',f"={A['CONS28']}",f"={A['CONS28']}",f"={A['CONS28']}",'0'),
      ('Gap: high end minus consensus (bp)','','=C12-C14','=D12-D14','=E12-E14','0')]
for i,(lab,*vals,fmt) in enumerate(rows):
    r=8+i; sc.cell(r,1,lab)
    for j,v in enumerate(vals,2):
        if v!='': c=sc.cell(r,j,v); c.number_format=fmt
for j in (3,4,5): sc.cell(12,j).fill=KEY; sc.cell(13,j).fill=KEY
sc.cell(17,1,'Break-even: Brent needed for the high-end line to give +80bp').font=B
sc.cell(18,1,'How: FY27 crude in Rs x (1 + needed % change) / INR, where needed % change = consensus bp / (slope x 10)')
sc.cell(18,2,f"=$B$10*(1+({A['CONS28']}/100)/({SL['base']}/10)/100)/{A['FX']}").number_format='0.0'; sc.cell(18,2).fill=KEY
sc.cell(20,1,'Not included above: the line\'s intercept (+0.2pp a year: the average drift in margins when crude is flat over 2014-26, much of it the 2014-16 recovery). Adding it would lift each scenario by ~20bp.'); sc.cell(20,1).alignment=WRAP; sc.row_dimensions[20].height=30
sc.cell(19,1,'Same, low-end line'); sc.cell(19,2,f"=$B$10*(1+({A['CONS28']}/100)/({SL['low']}/10)/100)/{A['FX']}").number_format='0.0'
sc.column_dimensions['A'].width=62
for c_ in 'BCDE': sc.column_dimensions[c_].width=18

# ---------- Worked_example
we=wb.create_sheet('Worked_example')
box(we,['WHAT THIS SHEET DOES','Two calculations by hand, one step per row, with the numbers typed in so you can follow with a calculator.',
 'Part A: the like-for-like margin change for manufacturing in Q2 FY27. Part B: the $77 FY28 scenario.'],4)
header(we,4,['Step','What we do','Number','How'])
M2=rbi[('2026-27 Q2','M')]
steps=[('A1','Sales Q2 FY27 (Rs cr)',float(M2['sales']),'RBI Table 2A'),
('A2','Operating profit Q2 FY27 (Rs cr)',float(M2['op_profit']),'RBI Table 2A'),
('A3','Margin now (%)','=C6/C5*100','A2 / A1'),
('A4','Sales growth, same companies (%)',float(M2['sales_yoy']),'RBI'),
('A5','Op profit growth, same companies (%)',float(M2['op_profit_yoy']),'RBI'),
('A6','Margin a year ago for these companies (%)','=C7*(1+C8/100)/(1+C9/100)','Undo the growth: profit shrinks by 1.265, sales by 1.252'),
('A7','Like-for-like change (pp)','=C7-C10','A3 - A6: margin flat despite raw materials +30%'),
('A8','Raw materials / sales now (%)',f"={float(M2['raw_mat'])}/C5*100",'RM 9,42,170 / sales'),
('A9','Staff / sales now (%)',f"={float(M2['staff'])}/C5*100",'Staff costs grew only 12% while sales grew 25%, so their share fell: this offset the raw-material squeeze'),
('B1','FY27 crude in Rs per bbl (actual Apr-Nov + $95 x 93 Dec-Mar)','=Scenarios_FY28!B10','Scenarios_FY28'),
('B2','FY28 crude at $77 x INR 93','=77*93',''),
('B3','Change (%)','=(C15/C14-1)*100','B2 / B1 - 1'),
('B4','Margin per +10% crude (pp), base case','=Sensitivity!B10','Sensitivity'),
('B5','Margin change (pp)','=C17*C16/10','B4 x B3 / 10'),
('B6','In bp','=C18*100','x 100. Compare with consensus +80bp')]
for i,(s,w,v,h) in enumerate(steps):
    r=5+i
    we.cell(r,1,s); we.cell(r,2,w); c=we.cell(r,3,v); we.cell(r,4,h)
    c.number_format='#,##0.00'
    if isinstance(v,float): c.font=IN
for i,w in enumerate([6,60,14,80],1): we.column_dimensions[L(i)].width=w

# ---------- Sources
so=wb.create_sheet('Sources')
src=[('RBI DBIE','Statistics > Corporate Sector > Listed Non-Government Non-Financial Companies > "2. Performance of Listed Non-Government Non-Financial Companies - Sector - wise" (Table 2A amounts and growth; 2B ratios). https://data.rbi.org.in/DBIE/ . Pulled 9 Dec 2026, one report per half-year (each shows latest quarter, previous quarter, and year-ago quarter).'),
('RBI press release','Q2 FY27 release (prid 64077) used as a cross-check: manufacturing sales +25.2%, raw material +30.4%, RM/sales 59.5% (matches DBIE 2B).'),
('FRED','Brent MCOILBRENTEU and INR EXINUS, monthly averages (same files as Test 02, raw/ folder there).'),
('Consensus','Nomura margin expectations (+36bp H2 FY27, +80bp FY28) as recorded in the Pillar 3 file.'),
('Note','RBI\'s ratio table 2B shows raw-material share for Q2 FY27 as 59.5%; our calculation from 2A amounts gives 58.9%. RBI likely adjusts for change in stock. Differences of this size do not change any conclusion.')]
header(so,1,['Source','Detail'])
for i,(a_,b_) in enumerate(src,2):
    so.cell(i,1,a_); c=so.cell(i,2,b_); c.alignment=WRAP
so.column_dimensions['A'].width=20; so.column_dimensions['B'].width=140
wb.save(OUT); print('saved',OUT)
