# Test 02 workbook: does lower crude slow nominal GDP growth? Built 9 Dec 2026.
import csv, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L
import os
D=os.path.join(os.path.dirname(os.path.abspath(__file__)),'raw')+'/'
OUT='/mnt/project-files/learning/outlook-2027/tests/test-02-crude-and-nominal-growth/test-02-data.xlsx'
B=Font(bold=True); H=PatternFill('solid',fgColor='DDEBF7'); IN=Font(color='0000FF')
NOTE=PatternFill('solid',fgColor='FFF2CC'); BOX=PatternFill('solid',fgColor='F2F2F2'); ASSUME=PatternFill('solid',fgColor='FCE4D6')
WRAP=Alignment(wrap_text=True,vertical='top')
def box(ws,lines,w=10):
    for i,t in enumerate(lines,1):
        c=ws.cell(i,1,t); c.fill=BOX; c.alignment=WRAP
        if i==1: c.font=Font(bold=True,size=12)
        ws.merge_cells(start_row=i,start_column=1,end_row=i,end_column=w)
        ws.row_dimensions[i].height=15 if len(t)<140 else 30
def explain(ws,r,texts):
    for j,t in enumerate(texts,1):
        if t.startswith('='): t='Calc: '+t[1:].strip()
        c=ws.cell(r,j,t); c.fill=NOTE; c.alignment=WRAP; c.font=Font(italic=True,size=9)
    ws.row_dimensions[r].height=110
def header(ws,r,texts):
    for j,t in enumerate(texts,1):
        c=ws.cell(r,j,t); c.font=B; c.fill=H; c.alignment=Alignment(wrap_text=True,vertical='center')
    ws.row_dimensions[r].height=48
def fqlab(fy,q): return f"{fy}-{str(fy+1)[2:]} Q{q}"
def fq_of(y,m):
    fy=y if m>=4 else y-1; q=1 if 4<=m<=6 else 2 if 7<=m<=9 else 3 if m>=10 else 4
    return fqlab(fy,q)
# ---- load data
gdp={}
for r in csv.DictReader(open(D+'gdp.csv')): gdp[(r['base'],f"{r['year']} {r['q']}")]=(float(r['nominal']),float(r['real']))
wpi={}
for r in csv.DictReader(open(D+'wpi_q.csv')): wpi[(r['base'],r['series'],r['fq'])]=float(r['index'])
cpi={r['fq']:float(r['cpi_yoy'])/100 for r in csv.DictReader(open(D+'cpi_q.csv'))}
brent={r['date'][:7]:float(r['brent']) for r in csv.DictReader(open(D+'brent.csv'))}
inr={r['date'][:7]:float(r['inr']) for r in csv.DictReader(open(D+'inr.csv'))}
QS=[fqlab(fy,q) for fy in range(2011,2027) for q in range(1,5)][:62]   # 2011-12 Q1 .. 2026-27 Q2

wb=openpyxl.Workbook()
# ---------- README
ws=wb.active; ws.title='README'
lines=[
 ('Test 02: If crude falls, does nominal GDP growth (and so company sales) slow?',1),
 ('Built 9 Dec 2026. Each sheet opens with a grey box (what it does) and a yellow row (how each column is calculated). Blue = typed from a source. Black = formula. Orange fill = an assumption, not data.',0),
 ('',0),('THE IDEA IN ONE PARAGRAPH',1),
 ('Nominal GDP growth = real growth + price growth. The price part is the "GDP deflator". Company sales and tax collections grow with nominal GDP. If the deflator moves with crude, then a fall in crude slows nominal growth, and so sales growth, even if the real economy is fine. We measure (1) whether the deflator follows wholesale prices (WPI) or consumer prices (CPI), (2) how much WPI moves with crude in rupees, and (3) what that means for FY28 if crude is $95, $86 or $77.',0),
 ('',0),('SHEETS, IN ORDER',1),
 ('1. Assumptions: every assumption in one place (scenario crude, INR, real growth, the months we assume for Dec 2026-Mar 2027).',0),
 ('2. Monthly_crude: Brent ($/bbl) and INR, monthly; crude in rupees = Brent x INR.',0),
 ('3. Quarterly_inputs: GDP (old and new base), WPI (old and new base), CPI inflation, crude in rupees (quarterly average).',0),
 ('4. Quarterly_calc: growth rates (year on year), and the splice of old and new series.',0),
 ('5. Relationships: the three simple regressions (lines of best fit) and how good they are.',0),
 ('6. Scenarios_FY28: crude $95 / $86 / $77 -> deflator -> nominal GDP growth.',0),
 ('7. Worked_example: the $77 case by hand, one step per row. Start here if the formulas are confusing.',0),
 ('8. Sources.',0),
 ('',0),('KEY ASSUMPTIONS',1),
 ('a) The new GDP series (base 2022-23) starts in 2022, so deflator growth uses the old series (base 2011-12) up to FY2022-23 and the new series from FY2023-24. Same idea for WPI (old base to FY2023-24, new base from FY2024-25). Growth rates are spliced, never levels.',0),
 ('b) Brent is used for crude (the long free monthly series). India\'s crude basket tracks Brent closely (PPAC).',0),
 ('c) The relationships are simple "same quarter" lines of best fit over FY2013-14 to FY2026-27 Q2 (54 quarters). They show association, not proof of cause.',0),
 ('d) FY28 scenarios: crude stays flat at the scenario price for the whole year, INR 93, real GDP growth 7%. Dec 2026-Mar 2027 assumed at $95 and INR 93.',0),
]
for i,(t,b) in enumerate(lines,1):
    c=ws.cell(i,1,t); c.alignment=WRAP
    if b: c.font=Font(bold=True,size=13 if i==1 else 11)
ws.column_dimensions['A'].width=160

# ---------- Assumptions
a=wb.create_sheet('Assumptions')
box(a,['WHAT THIS SHEET DOES','Every assumption used in the scenarios. Change an orange cell and every sheet updates.'],4)
header(a,4,['Assumption','Value','Why this value','Used in'])
assum=[('Scenario crude 1 ($/bbl)',95,'Roughly where crude is today (Brent ~$95 on 2 Dec 2026).','Scenarios_FY28'),
('Scenario crude 2 ($/bbl)',86,'EIA forecast for the 2027 average.','Scenarios_FY28'),
('Scenario crude 3 ($/bbl)',77,'ING forecast for 2027; EIA\'s Q4 2027.','Scenarios_FY28'),
('INR per USD in FY28',93,'Close to Nov 2026 average (93.9) and early-Dec spot (~92.8).','Scenarios_FY28'),
('Real GDP growth FY28',0.07,'Round number below RBI\'s FY27 forecast (7.5%), given rate hikes. Only shifts the level, not the crude effect.','Scenarios_FY28'),
('Brent Dec 2026-Mar 2027 ($/bbl)',95,'Assumed flat at today\'s level to complete FY27.','Monthly_crude (orange rows)'),
('INR Dec 2026-Mar 2027',93,'As above.','Monthly_crude (orange rows)'),
('Quarters used for the "non-crude" deflator',8,'Average of the last 8 quarters of the deflator after removing the crude part: what prices do when crude is flat, recently.','Scenarios_FY28')]
for i,x in enumerate(assum):
    for j,v in enumerate(x,1):
        c=a.cell(5+i,j,v); c.alignment=WRAP
    a.cell(5+i,2).fill=ASSUME
a.cell(9,2).number_format='0.0%'
a.column_dimensions['A'].width=40; a.column_dimensions['B'].width=10; a.column_dimensions['C'].width=80; a.column_dimensions['D'].width=28
A={'C1':'Assumptions!$B$5','C2':'Assumptions!$B$6','C3':'Assumptions!$B$7','FX':'Assumptions!$B$8','REAL':'Assumptions!$B$9','BDEC':'Assumptions!$B$10','FDEC':'Assumptions!$B$11','NQ':'Assumptions!$B$12'}

# ---------- Monthly_crude
m=wb.create_sheet('Monthly_crude')
box(m,['WHAT THIS SHEET DOES','Brent crude in $ per barrel and the rupee, every month from Apr 2011. Crude in rupees = Brent x INR: this is what matters for Indian prices (a weaker rupee makes oil dearer even if Brent is flat).',
 'Orange rows (Dec 2026 to Mar 2027) are assumptions, not data: they complete FY27 at $95 and INR 93 (change them on the Assumptions sheet).'],5)
explain(m,5,['Calendar month','The Indian financial-year quarter the month falls in (FY runs April to March; Q1 = Apr-Jun)','Brent crude, monthly average, $/bbl. FRED series MCOILBRENTEU.','Rupees per US dollar, monthly average. FRED series EXINUS.','= Brent x INR. Rupees per barrel.'])
header(m,6,['Month','FY quarter','Brent $/bbl','INR per USD','Crude in Rs per barrel'])
r=6; months=[]
y,mo=2011,4
while (y,mo)<=(2027,3):
    r+=1; key=f"{y}-{mo:02d}"
    m.cell(r,1,key); m.cell(r,2,fq_of(y,mo))
    if key in brent and key in inr:
        m.cell(r,3,brent[key]).font=IN; m.cell(r,4,inr[key]).font=IN
    else:
        m.cell(r,3,f"={A['BDEC']}"); m.cell(r,4,f"={A['FDEC']}")
        for j in range(1,6): m.cell(r,j).fill=ASSUME
    m.cell(r,5,f"=C{r}*D{r}").number_format='#,##0'
    months.append((key,r))
    mo+=1
    if mo==13: y+=1; mo=1
MC_LAST=r
for c_,w_ in zip('ABCDE',[10,14,12,12,16]): m.column_dimensions[c_].width=w_

# ---------- Quarterly_inputs
qi=wb.create_sheet('Quarterly_inputs')
box(qi,['WHAT THIS SHEET DOES','The quarterly raw data. GDP and WPI each come in two versions: the old series (base year 2011-12) and the new one (base 2022-23), which MOSPI introduced in 2026. We keep both and choose which to use on the next sheet.',
 'GDP is in Rs crore. WPI is an index (base year = 100). CPI is given directly as inflation (% vs a year ago), averaged over the 3 months of the quarter.',
 'Blank = not published for that series.'],10)
explain(qi,6,['Indian FY quarter (Q1 = Apr-Jun)','Nominal GDP (current prices), old 2011-12 base. MOSPI.','Real GDP (constant prices), old base. MOSPI.','Nominal GDP, new 2022-23 base. MOSPI.','Real GDP, new base. MOSPI.',
 'WPI all commodities, old base, average of the 3 months. MOSPI/Office of Economic Adviser.','WPI all commodities, new base, 3-month average.','CPI inflation (combined, all India), % vs a year ago, 3-month average. MOSPI (old 2012 base; the new 2024-base series was not pulled).',
 '= average of the 3 monthly "crude in Rs" values for this quarter (from Monthly_crude).'])
header(qi,7,['Quarter','Nominal GDP (old base)','Real GDP (old base)','Nominal GDP (new base)','Real GDP (new base)','WPI (old base)','WPI (new base)','CPI inflation','Crude in Rs per barrel'])
QROW={}
for i,q in enumerate(QS):
    r=8+i; QROW[q]=r
    qi.cell(r,1,q)
    for j,base in [(2,'2011-12'),(4,'2022-23')]:
        if (base,q) in gdp:
            qi.cell(r,j,gdp[(base,q)][0]).font=IN; qi.cell(r,j+1,gdp[(base,q)][1]).font=IN
    for j,base in [(6,'2011-12'),(7,'2022-23')]:
        if (base,'wpi',q) in wpi: qi.cell(r,j,wpi[(base,'wpi',q)]).font=IN
    if q in cpi: c=qi.cell(r,8,cpi[q]); c.font=IN; c.number_format='0.0%'
    qi.cell(r,9,f'=AVERAGEIF(Monthly_crude!$B$7:$B${MC_LAST},A{r},Monthly_crude!$E$7:$E${MC_LAST})').number_format='#,##0'
    for j in (2,3,4,5): qi.cell(r,j).number_format='#,##0'
QLAST=8+len(QS)-1
for i in range(1,10): qi.column_dimensions[L(i)].width=15

# ---------- Quarterly_calc
qc=wb.create_sheet('Quarterly_calc')
box(qc,['WHAT THIS SHEET DOES','Turns the raw data into growth rates vs the same quarter a year earlier ("year on year", YoY), and splices the old and new series.',
 'GDP deflator = nominal GDP / real GDP. Its YoY growth is the "price" part of nominal growth (nominal growth is roughly real growth + deflator growth).',
 'Splice rule: deflator YoY uses the old GDP series up to FY2022-23 and the new one from FY2023-24 (the first year the new series has a year-earlier quarter). WPI YoY uses the old base up to FY2023-24 and the new base from FY2024-25.',
 'Columns K-L split the deflator into the part explained by crude and the rest, using the slope from the Relationships sheet.'],12)
explain(qc,7,['Quarter','= old nominal GDP / old real GDP. A price index for the whole economy.','= new nominal / new real.',
 'Which GDP series is used for growth rates: "old" up to FY2022-23, "new" after.',
 '= this quarter\'s deflator / same quarter last year - 1, using the series in column D. THE PRICE PART OF NOMINAL GROWTH.',
 '= real GDP this quarter / same quarter last year - 1 (same series choice).','= nominal GDP growth, same way.',
 'Which WPI is used: old base up to FY2023-24, new base after.','= WPI this quarter / same quarter last year - 1. Wholesale inflation.',
 '= crude in Rs this quarter / same quarter last year - 1. How much dearer oil got, in rupees.',
 '= slope (Relationships!B13) x column J. The part of deflator growth that the crude line explains.',
 '= column E - column K. Deflator growth that is NOT explained by crude.'])
header(qc,8,['Quarter','Deflator (old)','Deflator (new)','GDP series used','Deflator YoY','Real GDP YoY','Nominal GDP YoY','WPI series used','WPI YoY','Crude in Rs YoY','Crude part of deflator','Non-crude part of deflator'])
CROW={}
for i,q in enumerate(QS):
    r=9+i; s=QROW[q]; CROW[q]=r; fy=int(q[:4])
    qc.cell(r,1,f"=Quarterly_inputs!A{s}")
    qc.cell(r,2,f'=IF(Quarterly_inputs!B{s}="","",Quarterly_inputs!B{s}/Quarterly_inputs!C{s})')
    qc.cell(r,3,f'=IF(Quarterly_inputs!D{s}="","",Quarterly_inputs!D{s}/Quarterly_inputs!E{s})')
    gser='new' if fy>=2023 else 'old'; qc.cell(r,4,gser)
    wser='new' if fy>=2024 else 'old'; qc.cell(r,8,wser)
    if i>=4:
        p=s-4; pr=r-4
        dc='C' if gser=='new' else 'B'
        qc.cell(r,5,f'=IFERROR({dc}{r}/{dc}{pr}-1,"")')
        rc,nc=('E','D') if gser=='new' else ('C','B')
        qc.cell(r,6,f'=IFERROR(Quarterly_inputs!{rc}{s}/Quarterly_inputs!{rc}{p}-1,"")')
        qc.cell(r,7,f'=IFERROR(Quarterly_inputs!{nc}{s}/Quarterly_inputs!{nc}{p}-1,"")')
        wc='G' if wser=='new' else 'F'
        qc.cell(r,9,f'=IFERROR(Quarterly_inputs!{wc}{s}/Quarterly_inputs!{wc}{p}-1,"")')
        qc.cell(r,10,f'=IFERROR(Quarterly_inputs!I{s}/Quarterly_inputs!I{p}-1,"")')
        qc.cell(r,11,f'=IF(OR(E{r}="",J{r}=""),"",Relationships!$B$13*J{r})')
        qc.cell(r,12,f'=IF(K{r}="","",E{r}-K{r})')
    for j in (5,6,7,9,10,11,12): qc.cell(r,j).number_format='0.0%'
    for j in (2,3): qc.cell(r,j).number_format='0.000'
CLAST=9+len(QS)-1
R0=CROW['2013-14 Q1']; R1=CROW['2026-27 Q2']
for i in range(1,13): qc.column_dimensions[L(i)].width=14

# ---------- Relationships
rl=wb.create_sheet('Relationships')
box(rl,['WHAT THIS SHEET DOES','Three simple "lines of best fit" over FY2013-14 Q1 to FY2026-27 Q2 (54 quarters). Each one answers: when X moves by 1 percentage point, how much does Y move on average?',
 'Slope = how much Y moves per 1pp move in X. R-squared = how much of the ups and downs in Y the line explains (0 = nothing, 1 = everything).',
 'These are associations in the same quarter, not proof of cause. They are deliberately simple so they can be checked by eye on the charts.'],6)
header(rl,6,['Relationship','Slope','Intercept','R-squared','In plain English',''])
rng=lambda col: f"Quarterly_calc!{col}{R0}:{col}{R1}"
rels=[
 (7,'1. Deflator YoY vs WPI YoY',f"=SLOPE({rng('E')},{rng('I')})",f"=INTERCEPT({rng('E')},{rng('I')})",f"=RSQ({rng('E')},{rng('I')})",'When wholesale inflation rises 1pp, deflator growth rises by the slope (in pp). A high R-squared means the deflator follows WPI.'),
 (8,'2. Deflator YoY vs CPI inflation (FY2014-15 to FY2025-26 Q3)',None,None,None,'Same, against consumer inflation. Compare the R-squared with line 1: which one does the deflator follow?'),
 (9,'3. WPI YoY vs crude-in-rupees YoY',f"=SLOPE({rng('I')},{rng('J')})",f"=INTERCEPT({rng('I')},{rng('J')})",f"=RSQ({rng('I')},{rng('J')})",'When crude in rupees is 10% dearer than a year ago, WPI inflation is higher by 10 x slope (in pp).'),
]
for r,name,s1,s2,s3,txt in rels:
    rl.cell(r,1,name); rl.cell(r,5,txt).alignment=WRAP
    if s1: rl.cell(r,2,s1); rl.cell(r,3,s2); rl.cell(r,4,s3)
# CPI regression over rows with CPI: build helper columns on this sheet
rl.cell(8,2,'=SLOPE(H31:H200,I31:I200)'); rl.cell(8,3,'=INTERCEPT(H31:H200,I31:I200)'); rl.cell(8,4,'=RSQ(H31:H200,I31:I200)')
rl.cell(11,1,'THE ONE WE USE FOR SCENARIOS').font=B
rl.cell(12,1,'(lines 1 and 3 combined give a similar answer: see B14)').font=Font(italic=True,size=9)
rl.cell(13,1,'4. Deflator YoY vs crude-in-rupees YoY (direct)'); rl.cell(13,2,f"=SLOPE({rng('E')},{rng('J')})"); rl.cell(13,3,f"=INTERCEPT({rng('E')},{rng('J')})"); rl.cell(13,4,f"=RSQ({rng('E')},{rng('J')})")
rl.cell(13,5,'When crude in rupees is 10% dearer than a year ago, deflator growth is higher by 10 x slope (pp). This is the number the scenarios use.').alignment=WRAP
rl.cell(14,1,'Check: slope 1 x slope 3 (the two-step route)'); rl.cell(14,2,'=B7*B9')
rl.cell(14,5,'Should be close to B13. If so, the crude -> WPI -> deflator chain and the direct line agree.').alignment=WRAP
for rr in (7,8,9,13,14):
    for cc in (2,3,4): rl.cell(rr,cc).number_format='0.000'
    rl.row_dimensions[rr].height=45
for c_ in (6,7,9,13): rl.cell(c_,1).alignment=WRAP
# helper block for CPI pairs
rl.cell(29,1,'Helper for line 2: only quarters where CPI is available (it has a gap in FY2020-21 Q1 and stops at FY2025-26 Q3).').font=Font(italic=True,size=9)
header(rl,30,['Quarter','','','','','','','Deflator YoY','CPI inflation'])
rr=31
for q in QS:
    if q in cpi and int(q[:4])>=2014:
        rl.cell(rr,1,q); rl.cell(rr,8,f"=Quarterly_calc!E{CROW[q]}"); rl.cell(rr,9,f"=Quarterly_inputs!H{QROW[q]}")
        rl.cell(rr,8).number_format='0.0%'; rl.cell(rr,9).number_format='0.0%'; rr+=1
rl.column_dimensions['A'].width=48; rl.column_dimensions['E'].width=80
for c_ in 'BCD': rl.column_dimensions[c_].width=11

# ---------- Scenarios
sc=wb.create_sheet('Scenarios_FY28')
box(sc,['WHAT THIS SHEET DOES: FY28 SCENARIOS',
 'Step 1: average crude in rupees for FY27 (Apr 2026-Mar 2027; Dec-Mar assumed) and for FY26.',
 'Step 2: for each FY28 crude price, how much cheaper or dearer is crude in rupees than in FY27 (crude YoY)?',
 'Step 3: crude part of deflator growth = slope (Relationships!B13) x crude YoY. Do the same for FY27 to see the swing.',
 'Step 4: deflator growth = non-crude part (recent average) + crude part. Nominal GDP growth = (1 + real growth) x (1 + deflator growth) - 1.',
 'The key output is row 15: how much the crude part changes between FY27 and FY28. That is how much nominal growth slows (or speeds up) because of crude alone.'],6)
header(sc,8,['Item','FY27 (actual + Dec-Mar assumed)','FY28 at scenario 1','FY28 at scenario 2','FY28 at scenario 3','How it is calculated'])
fy=lambda y: f'AVERAGEIFS(Monthly_crude!$E$7:$E${MC_LAST},Monthly_crude!$A$7:$A${MC_LAST},">={y}-04",Monthly_crude!$A$7:$A${MC_LAST},"<={y+1}-03")'
rows=[
 (9,'Crude price assumed ($/bbl)',f'=AVERAGEIFS(Monthly_crude!$C$7:$C${MC_LAST},Monthly_crude!$A$7:$A${MC_LAST},">=2026-04",Monthly_crude!$A$7:$A${MC_LAST},"<=2027-03")',f"={A['C1']}",f"={A['C2']}",f"={A['C3']}",'FY27: average of Apr 2026-Mar 2027 Brent. FY28: the scenario price from Assumptions.','0.0'),
 (10,'Crude in Rs per barrel (year average)',f"={fy(2026)}",f"=C9*{A['FX']}",f"=D9*{A['FX']}",f"=E9*{A['FX']}",'FY27: average of monthly Brent x INR. FY28: scenario price x INR 93.','#,##0'),
 (11,'Crude in Rs, previous year',f"={fy(2025)}",'=$B$10','=$B$10','=$B$10','FY26 average for the FY27 column; FY27 average for the FY28 columns.','#,##0'),
 (12,'Crude in Rs, change vs previous year','=B10/B11-1','=C10/C11-1','=D10/D11-1','=E10/E11-1','= row 10 / row 11 - 1','0.0%'),
 (13,'Crude part of deflator growth','=Relationships!$B$13*B12','=Relationships!$B$13*C12','=Relationships!$B$13*D12','=Relationships!$B$13*E12','= slope x row 12','0.0%'),
 (14,'Non-crude part of deflator growth (recent average)',f'=AVERAGE(OFFSET(Quarterly_calc!$L${R1},1-{A["NQ"]},0,{A["NQ"]},1))','=$B$14','=$B$14','=$B$14','Average of Quarterly_calc column L over the last 8 quarters (to FY27 Q2). Assumed the same in FY28.','0.0%'),
 (15,'SWING: change in crude part, FY27 to FY28','','=C13-$B$13','=D13-$B$13','=E13-$B$13','= FY28 crude part - FY27 crude part. How much nominal growth slows because of crude alone.','0.0%'),
 (16,'Deflator growth (model)','=B14+B13','=C14+C13','=D14+D13','=E14+E13','= row 14 + row 13','0.0%'),
 (17,'Real GDP growth (assumed)','=7.5%',f"={A['REAL']}",f"={A['REAL']}",f"={A['REAL']}",'FY27: RBI forecast 7.5%. FY28: Assumptions.','0.0%'),
 (18,'Nominal GDP growth (model)','=(1+B17)*(1+B16)-1','=(1+C17)*(1+C16)-1','=(1+D17)*(1+D16)-1','=(1+E17)*(1+E16)-1','= (1 + real) x (1 + deflator) - 1','0.0%'),
]
for r,name,*vals,how,fmt in rows:
    sc.cell(r,1,name).alignment=WRAP
    for j,v in enumerate(vals,2):
        c=sc.cell(r,j,v); c.number_format=fmt
    if how.startswith('='): how='Calc: '+how[1:].strip()
    sc.cell(r,6,how).alignment=WRAP; sc.row_dimensions[r].height=32
sc.cell(17,2).value=0.075; sc.cell(17,2).fill=ASSUME
for j in range(1,7): sc.cell(15,j).font=B
sc.cell(20,1,'Reality check: actual deflator growth in H1 FY27 (Q1, Q2)').font=B
sc.cell(21,1,'Q1 FY27 actual'); sc.cell(21,2,f"=Quarterly_calc!E{R1-1}").number_format='0.0%'
sc.cell(22,1,'Q2 FY27 actual'); sc.cell(22,2,f"=Quarterly_calc!E{R1}").number_format='0.0%'
sc.cell(23,1,'How to read this: compare the model FY27 deflator (B16) with the H1 actuals above. If they are close, the model is describing FY27 reasonably. Pass-through in 2026 was probably weaker than usual at the pump (pump prices held, excise cut: Test 01), which works through WPI rather than CPI. The level of nominal growth depends heavily on the non-crude part (row 14), which is uncertain; the SWING in row 15 is the more robust number.').alignment=WRAP
sc.merge_cells('A23:F23'); sc.row_dimensions[23].height=45
sc.column_dimensions['A'].width=46; sc.column_dimensions['F'].width=70
for c_ in 'BCDE': sc.column_dimensions[c_].width=15

# ---------- Worked example
w=wb.create_sheet('Worked_example')
box(w,['WORKED EXAMPLE: CRUDE AT $77 IN FY28','Column B is a live number. Column C says what it is. Column D shows the sum.'],4)
header(w,4,['Step','Value','What it is','How it is calculated'])
steps=[
 ('1','=Scenarios_FY28!B10','FY27 average crude in rupees per barrel','Monthly Brent x INR, averaged over Apr 2026-Mar 2027 (Dec-Mar assumed $95, INR 93)','#,##0'),
 ('2',f"=77*{A['FX']}",'FY28 crude in rupees at $77','77 x 93','#,##0'),
 ('3','=B6/B5-1','How much cheaper crude is in FY28 vs FY27','step 2 / step 1 - 1','0.0%'),
 ('4','=Relationships!B13','Slope: deflator growth per 1pp change in crude-in-rupees growth','From the 54-quarter line of best fit','0.000'),
 ('5','=B7*B8','CRUDE PART OF FY28 DEFLATOR GROWTH','step 3 x step 4','0.0%'),
 ('6','=Scenarios_FY28!B13','Crude part of FY27 deflator growth (crude was much dearer than FY26)','same slope x FY27 crude change','0.0%'),
 ('7','=B9-B10','SWING: how much the crude part falls from FY27 to FY28','step 5 - step 6','0.0%'),
 ('8','=Scenarios_FY28!B14','Non-crude deflator growth (recent average, assumed unchanged)','Average of the last 8 quarters','0.0%'),
 ('9','=B12+B9','FY28 deflator growth','step 8 + step 5','0.0%'),
 ('10',f"={A['REAL']}",'FY28 real growth (assumed)','Assumptions','0.0%'),
 ('11','=(1+B14)*(1+B13)-1','FY28 NOMINAL GDP GROWTH','(1 + step 10) x (1 + step 9) - 1','0.0%'),
]
for i,(st,f,what,how,fmt) in enumerate(steps):
    r=5+i; w.cell(r,1,st); c=w.cell(r,2,f); c.number_format=fmt; w.cell(r,3,what); w.cell(r,4,how)
    if what.split(' ')[0].isupper():
        for j in range(1,5): w.cell(r,j).font=B
w.column_dimensions['A'].width=6; w.column_dimensions['B'].width=12; w.column_dimensions['C'].width=62; w.column_dimensions['D'].width=70

# ---------- Sources
so=wb.create_sheet('Sources')
box(so,['WHERE EVERY NUMBER CAME FROM','All public and free. Pulled 9 Dec 2026.'],3)
header(so,4,['Series','Source','Notes'])
for i,x in enumerate([
 ['Quarterly GDP, nominal and real','MOSPI eSankhyiki API (api.mospi.gov.in/api/nas/getNASData), base 2011-12 (FY2011-12 Q1 to FY2025-26 Q2) and base 2022-23 (FY2022-23 Q1 to FY2026-27 Q2)','Q2 FY27 check: real +7.9%, nominal +12.5%, matching the press release'],
 ['WPI all commodities, monthly','MOSPI eSankhyiki WPI API, base 2011-12 (Apr 2012-Apr 2026) and base 2022-23 (Apr 2023-Oct 2026)','Quarterly = average of 3 months'],
 ['CPI inflation, combined all-India, monthly','MOSPI eSankhyiki CPI API, base 2012 (to Dec 2025)','The new 2024-base series was not pulled; CPI is only used to compare with WPI'],
 ['Brent, monthly average','FRED MCOILBRENTEU','To Nov 2026'],
 ['INR per USD, monthly average','FRED EXINUS','Nov 2026 preliminary'],
]):
    for j,v in enumerate(x,1): so.cell(5+i,j,v).alignment=WRAP
so.column_dimensions['A'].width=40; so.column_dimensions['B'].width=100; so.column_dimensions['C'].width=60
for sh in (m,qi,qc): sh.freeze_panes=sh.cell(9 if sh is qc else (8 if sh is qi else 7),2)
wb.save(OUT); print('saved')
