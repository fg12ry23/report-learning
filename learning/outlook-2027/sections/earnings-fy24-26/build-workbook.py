# Builds earnings-fy24-26-decomposition.xlsx: a replicable, formula-driven breakdown of what drove NSE200 profit growth FY24-FY26.
# Inputs: Sai's Bloomberg NSE200 sub-sector file (test-08 raw, v2) and NSE100 company file (raw/nse100_companies_14dec.csv).
# Run: python3 build-workbook.py && soffice --headless --convert-to xlsx --outdir /tmp/recalc earnings-fy24-26-decomposition.xlsx && cp /tmp/recalc/earnings-fy24-26-decomposition.xlsx .
import csv, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as CL
H='/mnt/project-files/learning/outlook-2027/sections/earnings-fy24-26/'
R='/mnt/project-files/learning/outlook-2027/tests/test-08-consensus-profit-pool/raw/'
C='/mnt/project-files/learning/outlook-2027/sections/sector-weights/raw/nse100_companies_14dec.csv'
BLUE=Font(color='0000FF'); B=Font(bold=True); W=Alignment(wrap_text=True,vertical='top')
HDR=PatternFill('solid',fgColor='DDE4EE'); NOTE=PatternFill('solid',fgColor='F3F3F3'); KEY=PatternFill('solid',fgColor='FFF2CC')
YRS=[23,24,25,26]; GY=[24,25,26]
rows=[]
for f in ['nse200_pat_bloomberg_v2_FY06-29.csv','nse200_revenue_bloomberg_v2_FY06-29.csv','nse200_ebitda_bloomberg_v2_FY06-29.csv']:
    rows+=list(csv.DictReader(open(R+f)))
SUBS=[r['sub_sector'] for r in rows if r['series']=='PAT' and r['basis'].startswith('base')]
def val(s,b,sub,y):
    for r in rows:
        if r['series']==s and r['basis'].startswith(b) and r['sub_sector']==sub:
            x=r[f'FY{y}']; return float(x) if x not in ('','na',None) else None
SLICE={'Banks':'Financials','NBFC':'Financials','Insurance':'Financials','Real Estate':'Financials','Energy':'Commodities','OMCs':'Commodities','Metals':'Commodities'}
wb=openpyxl.Workbook()
def box(ws,lines,cols=12):
    for i,t in enumerate(lines,1):
        c=ws.cell(i,1,t); c.alignment=W; c.fill=NOTE; ws.merge_cells(start_row=i,end_row=i,start_column=1,end_column=cols)
        ws.row_dimensions[i].height=30 if len(t)>140 else 16
        if i==1: c.font=Font(bold=True,size=12)
def hdr(ws,r,labels,expl=None):
    for j,t in enumerate(labels,1):
        c=ws.cell(r,j,t); c.font=B; c.fill=HDR; c.alignment=W
    ws.row_dimensions[r].height=32
    if expl:
        for j,t in enumerate(expl,1):
            c=ws.cell(r+1,j,t); c.font=Font(italic=True,size=8); c.alignment=W
        ws.row_dimensions[r+1].height=44
# ---------------- README
ws=wb.active; ws.title='README'
L=[('What drove NSE200 profit growth in FY24, FY25 and FY26?',1),('Built 16 Dec 2026 for Nikhil\'s question: what kept earnings down in FY25 and FY26 vs FY24. Weak topline, weak margins, one sector, or one stock?',0),('',0),
('THE METHOD (same five steps every year; rerun by pasting new data into the Data sheets)',1),
('Step 1. Total: profit (PAT) growth of the whole NSE200, same companies in both years.',0),
('Step 2. Sector: each sub-sector\'s contribution to total growth, in percentage points (pp). Contributions add up to total growth.',0),
('Step 3. Slices: group sub-sectors into Financials, Commodities and Core (mapping in Slices sheet, editable) to separate one-off commodity swings from the underlying trend.',0),
('Step 4. Topline vs margin: for every non-financial sub-sector and slice, split profit growth into sales growth x margin effect x below-EBITDA effect.',0),
('Step 5. Stock: within NSE100, each company\'s contribution to profit growth, and whether one stock explains most of its sector\'s change.',0),
('Summary: answers the four questions with formulas pointing at Steps 1-5.',0),('',0),
('DEFINITIONS',1),
('Growth (FY t) = profit of FY t (end basis) / profit of FY t-1 (base basis) - 1. Bloomberg gives two bases: "base" = companies that also report the next year, "end" = companies that also report the previous year. Using end(t)/base(t-1) keeps the same companies in both years (same rule as Test 08).',0),
('Contribution (pp) = [end(t) - base(t-1)] for the sector / total base(t-1) for NSE200 x 100.',0),
('EBITDA margin = EBITDA / sales. Margin change (pp) = margin(t) - margin(t-1).',0),
('Core ex-turnarounds: Core less the sub-sectors flagged Y in Slices column C (default autos, transport, communication, digital). These swing on one-offs below EBITDA: loss-making companies turning profitable, deferred tax and interest changes (e.g. Tata Motors/JLR, IndiGo, telecom, digital). Removing them shows the underlying core.',0),
('Bridge: (1 + PAT growth) = (1 + sales growth) x (1 + margin effect) x (1 + below-EBITDA effect). Margin effect = (1 + EBITDA growth)/(1 + sales growth) - 1. Below-EBITDA effect = (1 + PAT growth)/(1 + EBITDA growth) - 1 (depreciation, interest, other income, tax, minorities).',0),
('Single-stock test (Step 5): a sector change is "one-stock driven" if its largest single contributor accounts for more than the threshold (Summary!B4, default 50%) of the sector\'s net change.',0),('',0),
('DATA',1),
('NSE200 sub-sector sales, EBITDA, PAT (INR mn), Bloomberg, Sai\'s file, transcribed in tests/test-08-consensus-profit-pool/raw (v2, 14 Dec 2026). Actuals for FY23-26.',0),
('NSE100 company net income FY24-26 (INR mn), Sai\'s Earnings Driver_2027 Sheet5, raw/nse100_companies_14dec.csv. Tata Motors PV (Incld = 0) excluded.',0),('',0),
('LIMITS',1),
('1. NSE200 = today\'s members applied backwards. 2. Banks, NBFCs and insurers report no EBITDA, so Step 4 covers non-financials only. 3. Company data starts in FY24, so Step 5 FY24 needs NI FY23 pasted into Data_Companies column D. 4. Sector (NSE200) and stock (NSE100) universes differ slightly.',0)]
for i,(t,b) in enumerate(L,1):
    c=ws.cell(i,1,t); c.alignment=W
    if b: c.font=Font(bold=True,size=12 if i==1 else 11)
ws.column_dimensions['A'].width=150
# ---------------- Slices
ws=wb.create_sheet('Slices'); box(ws,['Slices: which group each sub-sector belongs to','Blue = editable. Change a slice name here and Steps 3-4 and the Summary update.'],4)
hdr(ws,4,['Sub-sector','Slice','Exclude from "Core ex-turnarounds"? (Y)'])
EXC={'Automobiles','Transport & Logistics','Communication','Digital'}
for i,s in enumerate(SUBS):
    ws.cell(5+i,1,s); c=ws.cell(5+i,2,SLICE.get(s,'Core')); c.font=BLUE
    c=ws.cell(5+i,3,'Y' if s in EXC else ''); c.font=BLUE
SL_RANGE=f"Slices!$A$5:$A${4+len(SUBS)}"; SL_VAL=f"Slices!$B$5:$B${4+len(SUBS)}"; SL_EXC=f"Slices!$C$5:$C${4+len(SUBS)}"
ws.column_dimensions['A'].width=24; ws.column_dimensions['B'].width=14
# ---------------- Data sheets
D0=6  # first data row
for ser,name in (('PAT','Data_PAT'),('Revenue','Data_Sales'),('EBITDA','Data_EBITDA')):
    ws=wb.create_sheet(name)
    box(ws,[f'{name}: NSE200 {ser} by sub-sector, INR mn (Bloomberg, Sai\'s file)','Blue = typed from Sai\'s photos. Columns B-E = base basis (companies that also report next year); F-I = end basis (also report previous year). Same row order on all three Data sheets.'],10)
    hdr(ws,4,['Sub-sector']+[f'Base FY{y}' for y in YRS]+[f'End FY{y}' for y in YRS]+['Slice','Excluded from Core ex-turnarounds'])
    for i,s in enumerate(SUBS):
        r=D0+i; ws.cell(r,1,s)
        for j,y in enumerate(YRS):
            for k,b in enumerate(('base','end')):
                x=val(ser,b,s,y)
                if x is not None: c=ws.cell(r,2+j+4*k,x); c.font=BLUE; c.number_format='#,##0'
        ws.cell(r,10,f'=INDEX({SL_VAL},MATCH(A{r},{SL_RANGE},0))')
        ws.cell(r,11,f'=IF(INDEX({SL_EXC},MATCH(A{r},{SL_RANGE},0))="Y","Y","N")')
    tr=D0+len(SUBS); ws.cell(tr,1,'NSE200 total').font=B
    for j in range(2,10): ws.cell(tr,j,f'=SUM({CL(j)}{D0}:{CL(j)}{tr-1})').number_format='#,##0'
    ws.column_dimensions['A'].width=24
TR=D0+len(SUBS); N=len(SUBS)
def bcol(y): return CL(2+YRS.index(y))     # base FY y
def ecol(y): return CL(6+YRS.index(y))     # end FY y
# ---------------- Step 1
ws=wb.create_sheet('Step1_Total')
box(ws,['Step 1. Total NSE200 profit growth','Same companies in both years: end(t) / base(t-1) - 1. Also sales and EBITDA for non-financials (financials have no sales/EBITDA in the file).'],8)
hdr(ws,4,['Measure']+[f'FY{y}' for y in GY],['','Data_PAT end FY / base FY-1 - 1']+['']*2)
items=[('PAT growth %','Data_PAT',None),('PAT growth ex-Financials %','Data_PAT','x'),('Sales growth ex-Financials %','Data_Sales','x'),('EBITDA growth ex-Financials %','Data_EBITDA','x')]
for i,(lab,sh,ex) in enumerate(items):
    r=6+i; ws.cell(r,1,lab)
    for j,y in enumerate(GY):
        if ex: f=f'=(SUMIF({sh}!$J${D0}:$J${TR-1},"<>Financials",{sh}!{ecol(y)}${D0}:{ecol(y)}${TR-1})/SUMIF({sh}!$J${D0}:$J${TR-1},"<>Financials",{sh}!{bcol(y-1)}${D0}:{bcol(y-1)}${TR-1})-1)*100'
        else: f=f'=({sh}!{ecol(y)}{TR}/{sh}!{bcol(y-1)}{TR}-1)*100'
        ws.cell(r,2+j,f).number_format='0.0'
r=11; ws.cell(r,1,'EBITDA margin ex-Financials, change pp')
for j,y in enumerate(GY):
    e1=f'SUMIF(Data_EBITDA!$J${D0}:$J${TR-1},"<>Financials",Data_EBITDA!{ecol(y)}${D0}:{ecol(y)}${TR-1})'; s1=e1.replace('Data_EBITDA','Data_Sales')
    e0=f'SUMIF(Data_EBITDA!$J${D0}:$J${TR-1},"<>Financials",Data_EBITDA!{bcol(y-1)}${D0}:{bcol(y-1)}${TR-1})'; s0=e0.replace('Data_EBITDA','Data_Sales')
    ws.cell(r,2+j,f'=({e1}/{s1}-{e0}/{s0})*100').number_format='+0.00;-0.00'
ws.column_dimensions['A'].width=36
# ---------------- Step 2
ws=wb.create_sheet('Step2_Sector')
box(ws,['Step 2. Each sub-sector\'s contribution to NSE200 profit growth (pp)','Contribution = (sector end FY t - sector base FY t-1) / NSE200 total base FY t-1 x 100. Column sums equal Step 1 PAT growth. Also own growth and share of profit, so a big contribution can be read as "big sector" or "big swing".'],14)
lab=['Sub-sector','Slice']+[f'Contrib FY{y} pp' for y in GY]+[f'Own PAT growth FY{y} %' for y in GY]+[f'Share of profit FY{y-1} %' for y in GY]+['Rank FY25 (1 = biggest drag)','Rank FY26 (1 = biggest drag)']
hdr(ws,4,lab,['','Slices','(end t - base t-1)/total base t-1','','','end t / base t-1 - 1 (blank if base <= 0)','','','base t-1 / total base t-1','','','RANK ascending','RANK ascending'])
for i in range(N):
    r=6+i; d=D0+i
    ws.cell(r,1,f'=Data_PAT!A{d}'); ws.cell(r,2,f'=Data_PAT!J{d}')
    for j,y in enumerate(GY):
        ws.cell(r,3+j,f'=(Data_PAT!{ecol(y)}{d}-Data_PAT!{bcol(y-1)}{d})/Data_PAT!{bcol(y-1)}${TR}*100').number_format='+0.0;-0.0'
        ws.cell(r,6+j,f'=IF(Data_PAT!{bcol(y-1)}{d}>0,(Data_PAT!{ecol(y)}{d}/Data_PAT!{bcol(y-1)}{d}-1)*100,"n/m")').number_format='0.0'
        ws.cell(r,9+j,f'=Data_PAT!{bcol(y-1)}{d}/Data_PAT!{bcol(y-1)}${TR}*100').number_format='0.0'
    ws.cell(r,12,f'=RANK(D{r},$D$6:$D${5+N},1)'); ws.cell(r,13,f'=RANK(E{r},$E$6:$E${5+N},1)')
r=6+N; ws.cell(r,1,'Total (= Step 1)').font=B
for j in range(3,6): ws.cell(r,j,f'=SUM({CL(j)}6:{CL(j)}{r-1})').number_format='+0.0;-0.0'
ws.column_dimensions['A'].width=24
# ---------------- Step 3 and 4: slices and bridge
SLICES=['Financials','Commodities','Core']
def sumif(sh,col,crit): return f'SUMIF({sh}!$J${D0}:$J${TR-1},{crit},{sh}!{col}${D0}:{col}${TR-1})'
ws=wb.create_sheet('Step3_Slices')
box(ws,['Step 3. Profit growth by slice: Financials, Commodities, Core','Separates one-off commodity swings (OMC windfalls, metal prices) from the underlying trend (Core) and from Financials. Contribution columns add to Step 1.'],12)
hdr(ws,4,['Slice']+[f'Contrib FY{y} pp' for y in GY]+[f'PAT growth FY{y} %' for y in GY],['','SUMIF on slice: (end t - base t-1)/total base t-1','','','end t / base t-1 - 1','',''])
for i,s in enumerate(SLICES):
    r=6+i; ws.cell(r,1,s); q=f'"{s}"'
    for j,y in enumerate(GY):
        ws.cell(r,2+j,f'=({sumif("Data_PAT",ecol(y),q)}-{sumif("Data_PAT",bcol(y-1),q)})/Data_PAT!{bcol(y-1)}${TR}*100').number_format='+0.0;-0.0'
        ws.cell(r,5+j,f'=({sumif("Data_PAT",ecol(y),q)}/{sumif("Data_PAT",bcol(y-1),q)}-1)*100').number_format='0.0'
ws.cell(9,1,'Total').font=B
for j in range(2,5): ws.cell(9,j,f'=SUM({CL(j)}6:{CL(j)}8)').number_format='+0.0;-0.0'
ws.column_dimensions['A'].width=16
ws=wb.create_sheet('Step4_Bridge')
box(ws,['Step 4. Topline vs margin: why did profit grow (or not)?','For each non-financial slice and sub-sector: (1+PAT g) = (1+sales g) x (1+margin effect) x (1+below-EBITDA effect). A positive margin effect means EBITDA grew faster than sales. Below-EBITDA = depreciation, interest, other income, tax.'],16)
lab=['Row','Slice']
for y in GY: lab+= [f'FY{y} Sales g %',f'FY{y} EBITDA margin chg pp',f'FY{y} Margin effect %',f'FY{y} Below-EBITDA effect %',f'FY{y} PAT g %']
hdr(ws,4,lab,['','','end/base-1 on sales','margin t - margin t-1','(1+EBITDA g)/(1+sales g)-1','(1+PAT g)/(1+EBITDA g)-1','end/base-1']+['']*10)
def bridge(r,num):  # num(ser,col) -> expression for sum
    for j,y in enumerate(GY):
        c0=3+5*j
        s1,s0=num('Data_Sales',ecol(y)),num('Data_Sales',bcol(y-1)); e1,e0=num('Data_EBITDA',ecol(y)),num('Data_EBITDA',bcol(y-1)); p1,p0=num('Data_PAT',ecol(y)),num('Data_PAT',bcol(y-1))
        ws.cell(r,c0,f'=({s1}/{s0}-1)*100').number_format='0.0'
        ws.cell(r,c0+1,f'=({e1}/{s1}-{e0}/{s0})*100').number_format='+0.00;-0.00'
        ws.cell(r,c0+2,f'=((({e1}/{e0}))/({s1}/{s0})-1)*100').number_format='+0.0;-0.0'
        ws.cell(r,c0+3,f'=IF(AND({p0}>0,{e0}>0),(({p1}/{p0})/({e1}/{e0})-1)*100,"n/m")').number_format='+0.0;-0.0'
        ws.cell(r,c0+4,f'=IF({p0}>0,({p1}/{p0}-1)*100,"n/m")').number_format='0.0'
r=6
for s in ['Core','Commodities']:
    ws.cell(r,1,s+' (slice)').font=B; ws.cell(r,2,s); bridge(r,lambda sh,col,s=s: sumif(sh,col,f'"{s}"')); r+=1
ws.cell(r,1,'Core ex-turnarounds').font=B; ws.cell(r,2,'Core, less Slices col C = Y')
bridge(r,lambda sh,col: f'SUMIFS({sh}!{col}${D0}:{col}${TR-1},{sh}!$J${D0}:$J${TR-1},"Core",{sh}!$K${D0}:$K${TR-1},"N")'); r+=1
r+=1; ws.cell(r,1,'By sub-sector (non-financials)').font=B; r+=1
for i,sub in enumerate(SUBS):
    if SLICE.get(sub)=='Financials': continue
    d=D0+i; ws.cell(r,1,f'=Data_PAT!A{d}'); ws.cell(r,2,f'=Data_PAT!J{d}')
    bridge(r,lambda sh,col,d=d: f'{sh}!{col}{d}'); r+=1
ws.column_dimensions['A'].width=24; ws.freeze_panes='C6'
# ---------------- Step 5: stocks
ws=wb.create_sheet('Data_Companies')
box(ws,['Data_Companies: NSE100 net income by company, INR mn','Blue = Sai\'s Earnings Driver_2027 Sheet5. Column D (NI FY23, yellow) is empty: our file has no FY23. Paste FY23 net income from the same Bloomberg sheet and the FY24 columns in Step 5 and the Summary fill in.'],8)
hdr(ws,4,['Ticker','Name','Sub-sector','NI FY23 (paste)','NI FY24','NI FY25','NI FY26'])
cs=[r for r in csv.DictReader(open(C)) if r['incl']!='0']
for i,c in enumerate(cs):
    r=6+i; ws.cell(r,1,c['ticker']); ws.cell(r,2,c['name']); ws.cell(r,3,c['sector']); ws.cell(r,4).fill=KEY
    for j,k in enumerate(['ni24','ni25','ni26']):
        if c[k]: x=ws.cell(r,5+j,float(c[k])); x.font=BLUE; x.number_format='#,##0'
CE=5+len(cs); ws.column_dimensions['B'].width=26
ws=wb.create_sheet('Step5_Stocks')
box(ws,['Step 5. Which stocks drove the change? (NSE100, FY24-FY26)','Contribution = company change in net income / NSE100 total net income the year before x 100 (companies with both years). FY24 needs NI FY23 pasted into Data_Companies column D; until then it shows 0. Share of sector change = company change / its sub-sector\'s change. Rank 1 = biggest drag.'],14)
lab=['Ticker','Sub-sector']+[f'Contrib FY{y} pp' for y in GY]+[f'Rank FY{y} (1 = biggest drag)' for y in GY]+[f'Share of own sector change FY{y} %' for y in GY]
hdr(ws,4,lab,['','','(NI t - NI t-1) / sum NI t-1','','','RANK ascending','','','company change / sector change','',''])
for i in range(len(cs)):
    r=6+i; d=6+i
    ws.cell(r,1,f'=Data_Companies!A{d}'); ws.cell(r,2,f'=Data_Companies!C{d}')
    for j,(a,b) in enumerate((('D','E'),('E','F'),('F','G'))):
        ws.cell(r,3+j,f'=IF(AND(ISNUMBER(Data_Companies!{a}{d}),ISNUMBER(Data_Companies!{b}{d})),(Data_Companies!{b}{d}-Data_Companies!{a}{d})/SUMPRODUCT(ISNUMBER(Data_Companies!${a}$6:${a}${CE})*ISNUMBER(Data_Companies!${b}$6:${b}${CE}),Data_Companies!${a}$6:${a}${CE})*100,0)').number_format='+0.00;-0.00'
        ws.cell(r,6+j,f'=RANK({CL(3+j)}{r},${CL(3+j)}$6:${CL(3+j)}${5+len(cs)},1)')
        ws.cell(r,9+j,f'=IFERROR(({CL(3+j)}{r})/SUMIF($B$6:$B${5+len(cs)},B{r},${CL(3+j)}$6:${CL(3+j)}${5+len(cs)})*100,"")').number_format='0'
SE=5+len(cs)
ws.cell(SE+1,1,'NSE100 total growth').font=B
for j in (3,4,5): ws.cell(SE+1,j,f'=SUM({CL(j)}6:{CL(j)}{SE})').number_format='+0.0;-0.0'
ws.freeze_panes='C6'
# ---------------- Summary
ws=wb.create_sheet('Summary',0)
box(ws,['Summary: what drove NSE200 profit growth, FY24 vs FY25 vs FY26','Every cell is a formula pointing at Steps 1-5. Yellow = the line that answers each question.'],8)
ws.cell(4,1,'Single-stock threshold %'); c=ws.cell(4,2,50); c.font=BLUE
hdr(ws,6,['Question / measure','FY24','FY25','FY26','Source'])
S=[('1. HOW MUCH DID PROFIT GROW?',None,None),
('NSE200 PAT growth %',lambda j,y:f'=Step1_Total!{CL(2+j)}6','Step1'),
('2. WAS IT FINANCIALS, COMMODITIES OR THE CORE? (contribution, pp)',None,None),
('Financials',lambda j,y:f'=Step3_Slices!{CL(2+j)}6','Step3'),
('Commodities (energy, OMCs, metals)',lambda j,y:f'=Step3_Slices!{CL(2+j)}7','Step3'),
('Core (everything else)',lambda j,y:f'=Step3_Slices!{CL(2+j)}8','Step3'),
('Core PAT growth %',lambda j,y:f'=Step3_Slices!{CL(5+j)}8','Step3'),
('3. IN THE CORE: TOPLINE OR MARGIN?',None,None),
('Core sales growth %',lambda j,y:f'=Step4_Bridge!{CL(3+5*j)}6','Step4'),
('Core EBITDA margin change, pp',lambda j,y:f'=Step4_Bridge!{CL(4+5*j)}6','Step4'),
('Core margin effect %',lambda j,y:f'=Step4_Bridge!{CL(5+5*j)}6','Step4'),
('Core below-EBITDA effect %',lambda j,y:f'=Step4_Bridge!{CL(6+5*j)}6','Step4'),
('Core ex-turnarounds (autos, airline/ports, telecom, digital): PAT growth %',lambda j,y:f'=Step4_Bridge!{CL(7+5*j)}8','Step4'),
('   of which sales growth %',lambda j,y:f'=Step4_Bridge!{CL(3+5*j)}8','Step4'),
('   of which margin effect %',lambda j,y:f'=Step4_Bridge!{CL(5+5*j)}8','Step4'),
('   of which below-EBITDA effect %',lambda j,y:f'=Step4_Bridge!{CL(6+5*j)}8','Step4'),
('4. WHICH SECTOR? (biggest drag and biggest lift, pp)',None,None),
('Biggest drag: sub-sector',lambda j,y:f'=INDEX(Step2_Sector!$A$6:$A${5+N},MATCH(MIN(Step2_Sector!{CL(3+j)}$6:{CL(3+j)}${5+N}),Step2_Sector!{CL(3+j)}$6:{CL(3+j)}${5+N},0))','Step2'),
('Biggest drag: pp',lambda j,y:f'=MIN(Step2_Sector!{CL(3+j)}$6:{CL(3+j)}${5+N})','Step2'),
('Biggest lift: sub-sector',lambda j,y:f'=INDEX(Step2_Sector!$A$6:$A${5+N},MATCH(MAX(Step2_Sector!{CL(3+j)}$6:{CL(3+j)}${5+N}),Step2_Sector!{CL(3+j)}$6:{CL(3+j)}${5+N},0))','Step2'),
('Biggest lift: pp',lambda j,y:f'=MAX(Step2_Sector!{CL(3+j)}$6:{CL(3+j)}${5+N})','Step2'),
('5. WHICH STOCK? (NSE100; FY24 fills in once NI FY23 is pasted into Data_Companies)',None,None),
('NSE100 net income growth %',lambda j,y:f'=Step5_Stocks!{CL(3+j)}{SE+1}','Step5'),
('Biggest drag: stock',lambda j,y:f'=INDEX(Step5_Stocks!$A$6:$A${SE},MATCH(MIN(Step5_Stocks!{CL(3+j)}$6:{CL(3+j)}${SE}),Step5_Stocks!{CL(3+j)}$6:{CL(3+j)}${SE},0))','Step5'),
('Biggest drag: pp',lambda j,y:f'=MIN(Step5_Stocks!{CL(3+j)}$6:{CL(3+j)}${SE})','Step5'),
('Biggest lift: stock',lambda j,y:f'=INDEX(Step5_Stocks!$A$6:$A${SE},MATCH(MAX(Step5_Stocks!{CL(3+j)}$6:{CL(3+j)}${SE}),Step5_Stocks!{CL(3+j)}$6:{CL(3+j)}${SE},0))','Step5'),
('Biggest lift: pp',lambda j,y:f'=MAX(Step5_Stocks!{CL(3+j)}$6:{CL(3+j)}${SE})','Step5'),
('Top 3 drags combined, pp',lambda j,y:f'=SMALL(Step5_Stocks!{CL(3+j)}$6:{CL(3+j)}${SE},1)+SMALL(Step5_Stocks!{CL(3+j)}$6:{CL(3+j)}${SE},2)+SMALL(Step5_Stocks!{CL(3+j)}$6:{CL(3+j)}${SE},3)','Step5'),
('Reliance contribution, pp',lambda j,y:f'=INDEX(Step5_Stocks!{CL(3+j)}$6:{CL(3+j)}${SE},MATCH("RELIANCE",Step5_Stocks!$A$6:$A${SE},0))','Step5')]
r=7
for lab,fn,src in S:
    c=ws.cell(r,1,lab)
    if fn is None: c.font=B; r+=1; continue
    for j,y in enumerate(GY):
        f=fn(j,y)
        if src=='Step5' and y==24: f=f'=IF(COUNT(Data_Companies!$D$6:$D${CE})=0,"paste NI FY23",{f[1:]})'
        x=ws.cell(r,2+j,f); x.number_format='0.0'
    ws.cell(r,5,src)
    if lab in ('NSE200 PAT growth %','Core PAT growth %','Core EBITDA margin change, pp','Biggest drag: sub-sector','Biggest drag: stock'):
        for j in range(1,5): ws.cell(r,j).fill=KEY
    r+=1
ws.column_dimensions['A'].width=58
for col in 'BCD': ws.column_dimensions[col].width=14
wb.save(H+'earnings-fy24-26-decomposition.xlsx'); print('saved')
