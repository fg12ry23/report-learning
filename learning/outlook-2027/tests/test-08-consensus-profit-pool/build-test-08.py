# Test 08 workbook: what NSE200 consensus bakes in, and who carries it. Built 11 Dec 2026.
# Data: Sai's Bloomberg file "Earnings Driver_2026" (NSE200, BEST_* consensus, INR mn), transcribed from photos
# into raw/nse200_pat_revenue_bloomberg.csv and checked against the file's own totals (raw/file_totals.json).
# Run, then recalculate with LibreOffice so cached values exist:
#   soffice --headless --convert-to xlsx --outdir /tmp/recalc test-08-data.xlsx && cp /tmp/recalc/test-08-data.xlsx .
import csv, json, os, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as CL
HERE=os.path.dirname(os.path.abspath(__file__)); RAW=HERE+'/raw/'; OUT=HERE+'/test-08-data.xlsx'
B=Font(bold=True); H=PatternFill('solid',fgColor='DDEBF7'); NOTE=PatternFill('solid',fgColor='FFF2CC')
BOX=PatternFill('solid',fgColor='F2F2F2'); KEY=PatternFill('solid',fgColor='E2EFDA'); WRAP=Alignment(wrap_text=True,vertical='top')
YEARS=list(range(2019,2030)); FY=[f'FY{y%100}' for y in YEARS]
SLICE={'Financials':'Financials','Energy':'Commodities','Metals':'Commodities'}
GOODS={'Auto Comps','Automobiles','Cement','Chemicals','Discretionary','Health Care','Industrials','Staples','Transport & Logistics'}
GROUP={'Banks':'Banks','NBFC':'NBFCs & insurance','Insurance':'NBFCs & insurance','OMCs':'OMCs','Energy':'Energy ex-OMCs','Metals':'Metals',
 'Auto Comps':'Autos','Automobiles':'Autos','Industrials':'Industrials & transport','Transport & Logistics':'Industrials & transport',
 'Communication':'Telecom & digital','Digital':'Telecom & digital','Health Care':'Healthcare','IT':'IT','Utilities':'Utilities','Utility Equipment':'Utilities',
 'Staples':'Consumer (staples, discretionary)','Discretionary':'Consumer (staples, discretionary)','Real Estate':'Real estate','Cement':'Cement & chemicals','Chemicals':'Cement & chemicals'}
GROUPS=['Banks','NBFCs & insurance','OMCs','Energy ex-OMCs','Metals','Autos','Industrials & transport','Telecom & digital','Healthcare','IT','Utilities','Consumer (staples, discretionary)','Real estate','Cement & chemicals']

VER=os.environ.get('T08_VER','v2')  # v2 = 14 Dec refresh (Industrials reclass, small estimate moves); v1 = 11 Dec, kept as test-08-data_v1_11dec.xlsx
rows=list(csv.DictReader(open(RAW+('nse200_pat_revenue_bloomberg_v2.csv' if VER=='v2' else 'nse200_pat_revenue_bloomberg.csv')))); TOT=json.load(open(RAW+('file_totals_v2.json' if VER=='v2' else 'file_totals.json')))
def block(series,basis): return [r for r in rows if r['series']==series and r['basis'].startswith(basis)]

def box(ws,lines,w=14):
    for i,t in enumerate(lines,1):
        c=ws.cell(i,1,t); c.fill=BOX; c.alignment=WRAP
        if i==1: c.font=Font(bold=True,size=12)
        ws.merge_cells(start_row=i,start_column=1,end_row=i,end_column=w); ws.row_dimensions[i].height=15 if len(t)<150 else 30
def header(ws,r,texts,c0=1):
    for j,t in enumerate(texts):
        c=ws.cell(r,c0+j,t); c.font=B; c.fill=H; c.alignment=Alignment(wrap_text=True,vertical='center')
def explain(ws,r,texts,h=60,c0=1):
    for j,t in enumerate(texts):
        c=ws.cell(r,c0+j,t); c.fill=NOTE; c.alignment=WRAP; c.font=Font(italic=True,size=9)
    ws.row_dimensions[r].height=h
def widths(ws,w):
    for i,x in enumerate(w,1): ws.column_dimensions[CL(i)].width=x

wb=openpyxl.Workbook(); ws=wb.active; ws.title='README'
L=[('Test 08: What does NSE200 consensus bake in for FY27-29, and who carries it?',1),
('Built 11 Dec 2026 for the earnings section of the Jan 2027 India outlook (pillar 2, linked to pillar 3 and Test 03). No index targets here, earnings only.',0),('',0),
('THE QUESTION',1),('Consensus has NSE200 profits (PAT) growing 13.8% in FY27, 15.2% in FY28 and 12.5% in FY29. Which sectors carry that growth, and how much of it comes from sales, from wider margins, and from below EBITDA?',0),('',0),
('THE ANSWER IN BRIEF',1),
('1. Financials carry about a third of FY28 growth (5.5pp of 15.2pp). OMCs add 2pp only by bouncing back from a crash in FY27.',0),
('2. Commodities (energy, OMCs, metals) are flat in FY28 and pull total sales growth down to 7.6%. Strip them and financials out, and the "core" (everything else) needs PAT +17% in FY27 and +20% in FY28, after +8% in FY26.',0),
('3. Core sales grow ~12.5% in FY28, above nominal GDP. On top of that, consensus adds about 4% from a wider EBITDA margin and about 2.3% from below EBITDA (interest, depreciation, tax falling relative to EBITDA).',0),
('4. The core EBITDA margin assumed (20.9% FY28, 21.3% FY29) is high but not a record (FY21: 22.0%). For goods-making companies it returns to the FY24-25 high (15.9-16.4% vs 16.3-16.5%) after a dip in FY26-27.',0),('',0),
('THE STEPS (one sheet each, one chart each)',1),
('Step1_Headline: total sales growth vs total profit growth. Chart 1.',0),
('Step2_Contribution: how many points of FY28 and FY29 profit growth each sector group adds. Chart 2.',0),
('Step3_Slices: profit growth in three slices: Financials, Commodities, Core. Chart 3.',0),
('Step4_Sales: sales growth in the same slices, to show why the total looks weak. Chart 4.',0),
('Step5_Core_bridge: core profit growth split into sales + margin + below EBITDA. Chart 5.',0),
('Step6_Margins: EBITDA margin history and consensus, ex-financials, core and goods-making core. Chart 6.',0),
('Worked_example: one sector (Automobiles, FY28) done by hand.',0),
('Data_PAT, Data_Revenue, Data_EBITDA: the numbers from Sai\'s Bloomberg file, two blocks each (see below).',0),('',0),
('ASSUMPTIONS AND DEFINITIONS',1),
('Universe: NSE200 constituents, Bloomberg consensus (BEST_ fields, consolidated), fiscal years ending March. FY19-FY26 actuals, FY27E-FY29E consensus. Units: INR million (so 14,561,025 = Rs 14.6 lakh crore).',0),
('Two blocks per data sheet, as in Sai\'s file. BASE block: each year summed only over companies whose NEXT year is not NA. END block: each year summed only over companies whose PREVIOUS year is not NA. Growth in year t = END(t) / BASE(t-1) - 1, so both years cover the same companies. EBITDA blocks use the same rule on EBITDA, so their company set can differ slightly from PAT/sales.',0),
('Slices: Financials = Banks, NBFC, Insurance. Commodities = Bloomberg sectors Energy (Energy + OMCs) and Metals. Core = everything else. Goods-making core = Autos, Auto comps, Cement, Chemicals, Discretionary, Healthcare, Industrials, Staples, Transport & logistics (core minus telecom, digital, IT, utilities, real estate).',0),
('EBITDA margin = EBITDA / sales, same-year BASE sums (this matches Sai\'s margin table, whose Total is ex-financials). Financials are left out of every EBITDA number: EBITDA means nothing for a bank.',0),
('Bridge (Step 5): (1 + PAT growth) = (1 + sales growth) x (1 + margin effect) x (1 + below-EBITDA effect). Margin effect = (1+EBITDA growth)/(1+sales growth) - 1. Below-EBITDA effect = (1+PAT growth)/(1+EBITDA growth) - 1. For the stacked chart each effect is scaled by its share of ln(1+PAT growth) so the three bars add to PAT growth exactly.',0),
('Data checks: every column of every block was summed and compared with the file\'s own Total and Total ex-Financials rows (rows "File total" and "Check" on each data sheet). All differences are within +/-3, i.e. display rounding.',0),
('Limits: consensus is a moving target (snapshot Dec 2026). Membership of NSE200 is today\'s list applied backwards, so history is "today\'s companies", not the index as it was. Digital and Communication swing from losses to profits, so their growth rates are huge on tiny bases; read their points of contribution, not their growth.',0),('',0),
('SOURCE',1),('Sai\'s Bloomberg workbook "Earnings Driver_2026.xlsx" (sheets PAT, Revenue, EBITDA; SUMIFS on the mapping), photographed 11 Dec 2026 (v1, raw/nse200_pat_revenue_bloomberg.csv, workbook test-08-data_v1_11dec.xlsx) and refreshed 14 Dec 2026 (v2, raw/nse200_pat_revenue_bloomberg_v2.csv: Industrials reclassified lower in all three series, small FY27-29 estimate moves). This workbook is v2. Photos in learning/outlook-2027/sections/inputs/.',0)]
for i,(t,b) in enumerate(L,1):
    c=ws.cell(i,1,t); c.alignment=WRAP
    if b: c.font=Font(bold=True,size=12 if i==1 else 11)
ws.column_dimensions['A'].width=150

# ---------- data sheets
BR,BE=9,37   # first data row of base / end block
ref={}
for series,sheet in [('PAT','Data_PAT'),('Revenue','Data_Revenue'),('EBITDA','Data_EBITDA')]:
    ws=wb.create_sheet(sheet)
    box(ws,[f'{sheet}: {series} by sub-sector, INR mn, FY19-FY29E (Sai\'s Bloomberg file, NSE200)',
      'Two blocks. BASE (top): each year summed over companies whose next year is not NA. END (bottom): each year summed over companies whose previous year is not NA. Growth in year t = END(t) / BASE(t-1) - 1.',
      'Columns C-E tag each row so the step sheets can add them up with SUMIFS. Blue numbers are typed in from the photos; the "Check" rows compare our sums with the file\'s own totals.'],16)
    for blk,(r0,basis,lab) in enumerate([(BR,'base','BASE block (next year not NA)'),(BE,'end','END block (previous year not NA)')]):
        ws.cell(r0-3,1,lab).font=Font(bold=True,size=11)
        explain(ws,r0-2,['Sub-sector as in Sai\'s file','Bloomberg sector (mapping)','Slice: Financials, Commodities or Core','Y = goods-making core','Group used in chart 2']+[f'{f} {series}, INR mn' for f in FY],45)
        header(ws,r0-1,['Sub-sector','Sector','Slice','Goods core','Chart group']+FY)
        data=block(series,basis)
        for k,r in enumerate(data):
            rr=r0+k; sub=r['sub_sector']; sec=r['sector']
            vals=[sub,sec,SLICE.get(sec,'Core'),'Y' if sub in GOODS else 'N',GROUP[sub]]
            for j,v in enumerate(vals,1): ws.cell(rr,j,v)
            for j,f in enumerate(FY):
                c=ws.cell(rr,6+j,int(r[f])); c.font=Font(color='0000FF'); c.number_format='#,##0;(#,##0)'
        last=r0+len(data)-1; tr=last+1
        ws.cell(tr,1,'Sum (ours)').font=B; ws.cell(tr+1,1,'Sum ex-financials (ours)').font=B
        ws.cell(tr+2,1,'File total').font=B; ws.cell(tr+3,1,'File total ex-financials').font=B; ws.cell(tr+4,1,'Check (ours - file), both rows').font=B
        tt,tx=TOT[series][basis]
        for j in range(len(FY)):
            col=CL(6+j)
            ws.cell(tr,6+j,f'=SUM({col}{r0}:{col}{last})').number_format='#,##0'
            ws.cell(tr+1,6+j,f'=SUMIFS({col}{r0}:{col}{last},$C{r0}:$C{last},"<>Financials")').number_format='#,##0'
            ws.cell(tr+2,6+j,tt[j]).number_format='#,##0'; ws.cell(tr+3,6+j,tx[j]).number_format='#,##0'
            ws.cell(tr+4,6+j,f'=({col}{tr}-{col}{tr+2})&" / "&({col}{tr+1}-{col}{tr+3})')
        ref[(series,basis)]=(sheet,r0,last)
    widths(ws,[24,14,12,9,28]+[12]*11); ws.freeze_panes='F9'

def rng(series,basis,col):
    sh,r0,last=ref[(series,basis)]; return f"{sh}!{col}${r0}:{col}${last}"
def crit(series,basis,c):
    sh,r0,last=ref[(series,basis)]; return f"{sh}!${c}${r0}:${c}${last}"
def ycol(y): return CL(6+YEARS.index(y))
def S(series,basis,y,cond=None):
    """SUM or SUMIFS over a block for year y. cond = (column letter, criterion)"""
    if cond is None: return f"SUM({rng(series,basis,ycol(y))})"
    return f'SUMIFS({rng(series,basis,ycol(y))},{crit(series,basis,cond[0])},"{cond[1]}")'
def G(series,y,cond=None): return f"={S(series,'end',y,cond)}/{S(series,'base',y-1,cond)}-1"

PCT='0.0%'
# ---------- Step 1
ws=wb.create_sheet('Step1_Headline')
box(ws,['Step 1. The headline: consensus profits grow faster than sales',
 'What this shows: total NSE200 sales growth and profit (PAT) growth each year. In FY28E profits grow 15.2% on sales of 7.6%, a gap of 7.6pp; in FY29E 12.5% on 8.4%.',
 'Why it matters: when profits outrun sales for long, margins must widen or costs below EBITDA must fall. Steps 3-5 ask where that gap really sits. Chart 1.'],8)
explain(ws,5,['Fiscal year (E = consensus)','Sales growth, all NSE200 incl. financials = END(t)/BASE(t-1)-1','PAT growth, all NSE200','Gap = PAT growth - sales growth','Sales growth ex-financials','PAT growth ex-financials'])
header(ws,6,['Year','Sales growth','PAT growth','Gap (pp)','Sales ex-fin','PAT ex-fin'])
for k,y in enumerate(range(2020,2030)):
    r=7+k; ws.cell(r,1,f'FY{y%100}'+('E' if y>=2027 else ''))
    ws.cell(r,2,G('Revenue',y)); ws.cell(r,3,G('PAT',y)); ws.cell(r,4,f'=(C{r}-B{r})*100')
    ws.cell(r,5,G('Revenue',y,('C','<>Financials'))); ws.cell(r,6,G('PAT',y,('C','<>Financials')))
    for c in (2,3,5,6): ws.cell(r,c).number_format=PCT
    ws.cell(r,4).number_format='0.0'
    if y==2028:
        for c in range(1,7): ws.cell(r,c).fill=KEY
widths(ws,[12,16,16,12,16,16])

# ---------- Step 2
ws=wb.create_sheet('Step2_Contribution')
box(ws,['Step 2. Who carries the growth: points of profit growth by sector group',
 'Contribution (pp) = (group END PAT in year t - group BASE PAT in year t-1) / total BASE PAT in year t-1 x 100. The rows add up to total PAT growth.',
 'Read it as: of FY28E\'s 15.2%, Banks add 3.8pp, OMCs 2.0pp, NBFCs & insurance 1.7pp... Financials together are about a third. Chart 2.'],10)
for blk,(y,c0) in enumerate([(2028,1),(2029,8)]):
    r0=6
    ws.cell(r0-1,c0,f'FY{y%100}E').font=Font(bold=True,size=11)
    explain(ws,r0,['Sector group',f'BASE PAT FY{(y-1)%100}, INR mn',f'END PAT FY{y%100}, INR mn','Increase = END - BASE','Group growth','Contribution, pp of total growth'],60,c0)
    header(ws,r0+1,['Group',f'PAT FY{(y-1)%100}',f'PAT FY{y%100}','Increase','Growth','Contribution pp'],c0)
    for k,g in enumerate(GROUPS):
        r=r0+2+k; C=lambda i: CL(c0+i)
        ws.cell(r,c0,g)
        ws.cell(r,c0+1,'='+S('PAT','base',y-1,('E',g))).number_format='#,##0;(#,##0)'
        ws.cell(r,c0+2,'='+S('PAT','end',y,('E',g))).number_format='#,##0;(#,##0)'
        ws.cell(r,c0+3,f'={C(2)}{r}-{C(1)}{r}').number_format='#,##0;(#,##0)'
        ws.cell(r,c0+4,f'=IF({C(1)}{r}>0,{C(2)}{r}/{C(1)}{r}-1,"n.m.")').number_format=PCT
        ws.cell(r,c0+5,f'={C(3)}{r}/{C(1)}${r0+2+len(GROUPS)}*100').number_format='0.00'
    tr=r0+2+len(GROUPS); C=lambda i: CL(c0+i)
    ws.cell(tr,c0,'Total').font=B
    for i in (1,2,3): ws.cell(tr,c0+i,f'=SUM({C(i)}{r0+2}:{C(i)}{tr-1})').number_format='#,##0'
    ws.cell(tr,c0+4,f'={C(2)}{tr}/{C(1)}{tr}-1').number_format=PCT
    ws.cell(tr,c0+5,f'=SUM({C(5)}{r0+2}:{C(5)}{tr-1})').number_format='0.00'
    ws.cell(tr+1,c0,'of which Financials (Banks + NBFCs & insurance), pp').font=B
    ws.cell(tr+1,c0+5,f'={C(5)}{r0+2}+{C(5)}{r0+3}').number_format='0.00'
    ws.cell(tr+2,c0,'Financials share of the increase').font=B
    ws.cell(tr+2,c0+5,f'={C(5)}{tr+1}/{C(5)}{tr}').number_format='0%'
widths(ws,[30,13,13,13,10,14,3,30,13,13,13,10,14])

# ---------- Step 3 and 4
for name,series,title,txt in [('Step3_Slices','PAT','Step 3. Profit growth in three slices: Financials, Commodities, Core',
     'Core = everything except financials and commodities (energy, OMCs, metals). Core PAT: +8.4% FY26, +17.3% FY27E, +19.9% FY28E, +15.7% FY29E. That acceleration is the real ask in consensus. Chart 3.'),
    ('Step4_Sales','Revenue','Step 4. Sales growth in the same slices: why the total looks weak',
     'Total sales of +7.6% in FY28E are dragged by commodities (energy and OMC sales fall as crude eases). Core sales grow +12.5% in FY28E, above nominal GDP (~10%). Chart 4.')]:
    ws=wb.create_sheet(name)
    box(ws,[title,txt,'Each cell = END sum of the slice in year t / BASE sum of the slice in year t-1 - 1 (SUMIFS on the Slice column of the data sheet).'],8)
    explain(ws,5,['Fiscal year','Financials (banks, NBFCs, insurance)','Commodities (energy, OMCs, metals)','Core (everything else)','Goods-making core','Total NSE200'])
    header(ws,6,['Year','Financials','Commodities','Core','Goods-making core','Total'])
    for k,y in enumerate(range(2020,2030)):
        r=7+k; ws.cell(r,1,f'FY{y%100}'+('E' if y>=2027 else ''))
        ws.cell(r,2,G(series,y,('C','Financials'))); ws.cell(r,3,G(series,y,('C','Commodities')))
        ws.cell(r,4,G(series,y,('C','Core'))); ws.cell(r,5,G(series,y,('D','Y'))); ws.cell(r,6,G(series,y))
        for c in range(2,7): ws.cell(r,c).number_format=PCT
        if y in (2027,2028):
            ws.cell(r,4).fill=KEY
    widths(ws,[12,14,14,14,16,12])

# ---------- Step 5 bridge
ws=wb.create_sheet('Step5_Core_bridge')
box(ws,['Step 5. Core profit growth = sales + wider margin + below EBITDA',
 '(1 + PAT growth) = (1 + sales growth) x (1 + margin effect) x (1 + below-EBITDA effect). The margin effect is how much faster EBITDA grows than sales; the below-EBITDA effect is how much faster PAT grows than EBITDA (interest, depreciation, tax, other income).',
 'FY28E core: sales +12.5%, margin effect +4.1%, below-EBITDA +2.3% -> PAT +19.9%. The last three columns rescale the three effects (by their share of the log) so they add exactly to PAT growth, for the stacked chart. Chart 5.'],12)
explain(ws,5,['Fiscal year','Core sales growth','Core EBITDA growth','Core PAT growth','Margin effect = (1+EBITDA g)/(1+sales g)-1','Below-EBITDA effect = (1+PAT g)/(1+EBITDA g)-1','Check: (1+B)(1+E)(1+F)-1 = D','Stacked part: sales, pp','Stacked part: margin, pp','Stacked part: below EBITDA, pp','Sum of parts, pp (= D x 100)'],75)
header(ws,6,['Year','Sales g','EBITDA g','PAT g','Margin effect','Below-EBITDA effect','Check','Sales pp','Margin pp','Below-EBITDA pp','Sum pp'])
for k,y in enumerate(range(2021,2030)):
    r=7+k; ws.cell(r,1,f'FY{y%100}'+('E' if y>=2027 else ''))
    ws.cell(r,2,G('Revenue',y,('C','Core'))); ws.cell(r,3,G('EBITDA',y,('C','Core'))); ws.cell(r,4,G('PAT',y,('C','Core')))
    ws.cell(r,5,f'=(1+C{r})/(1+B{r})-1'); ws.cell(r,6,f'=(1+D{r})/(1+C{r})-1'); ws.cell(r,7,f'=(1+B{r})*(1+E{r})*(1+F{r})-1')
    for c,src in [(8,'B'),(9,'E'),(10,'F')]: ws.cell(r,c,f'=LN(1+{src}{r})/LN(1+D{r})*D{r}*100').number_format='0.0'
    ws.cell(r,11,f'=H{r}+I{r}+J{r}').number_format='0.0'
    for c in range(2,8): ws.cell(r,c).number_format=PCT
    if y==2028:
        for c in range(1,12): ws.cell(r,c).fill=KEY
ws.cell(17,1,'Note: EBITDA blocks use companies with EBITDA estimates, which can differ slightly from the PAT/sales company set, so the split is approximate (a few tenths of a point).').font=Font(italic=True,size=9)
widths(ws,[10,10,10,10,13,14,10,10,10,13,10])

# ---------- Step 6 margins
ws=wb.create_sheet('Step6_Margins')
box(ws,['Step 6. EBITDA margin: history and what consensus assumes',
 'EBITDA margin = EBITDA / sales, same-year BASE sums, financials excluded. "All ex-fin" matches Sai\'s margin table (FY28E 18.3%, FY29E 18.9%).',
 'Core FY28E 20.9% vs a FY19-26 median of 20.5% and a peak of 22.0% (FY21). Goods-making core: 14.9% FY27E -> 15.9% FY28E -> 16.4% FY29E, back to the FY24-25 high (16.3-16.5%). Chart 6.'],10)
explain(ws,5,['Fiscal year','All ex-financials','Core (ex financials, energy, OMCs, metals)','Goods-making core','Commodities'])
header(ws,6,['Year','All ex-fin','Core','Goods-making core','Commodities'])
def M(y,cond): return f"={S('EBITDA','base',y,cond)}/{S('Revenue','base',y,cond)}"
for k,y in enumerate(YEARS):
    r=7+k; ws.cell(r,1,f'FY{y%100}'+('E' if y>=2027 else ''))
    ws.cell(r,2,M(y,('C','<>Financials'))); ws.cell(r,3,M(y,('C','Core'))); ws.cell(r,4,M(y,('D','Y'))); ws.cell(r,5,M(y,('C','Commodities')))
    for c in range(2,6): ws.cell(r,c).number_format=PCT
r=7+len(YEARS)+1
for lab,f in [('Median FY19-FY26 (actuals)','MEDIAN'),('Max FY19-FY26','MAX'),('Min FY19-FY26','MIN')]:
    ws.cell(r,1,lab).font=B
    for c in range(2,6): ws.cell(r,c,f'={f}({CL(c)}7:{CL(c)}14)').number_format=PCT
    r+=1
ws.cell(r,1,'FY28E minus median, pp').font=B
for c in range(2,6): ws.cell(r,c,f'=({CL(c)}16-{CL(c)}{r-3})*100').number_format='0.0'
widths(ws,[26,12,12,16,13])

# ---------- Worked example
ws=wb.create_sheet('Worked_example')
sh,r0,last=ref[('PAT','base')]; she,re0,_=ref[('PAT','end')]
auto=[r['sub_sector'] for r in block('PAT','base')].index('Automobiles')
L=['Worked example: Automobiles, FY28E, by hand','',
 f'1. BASE PAT FY27E (companies that also have FY28): Data_PAT!N{r0+auto}',f'=Data_PAT!N{r0+auto}',
 f'2. END PAT FY28E (companies that also have FY27): Data_PAT!O{re0+auto}',f'=Data_PAT!O{re0+auto}',
 '3. Growth = END / BASE - 1','=B6/B4-1',
 '4. Increase in INR mn = END - BASE','=B6-B4',
 '5. Total NSE200 BASE PAT FY27E (all companies with FY28)',f'=SUM(Data_PAT!N{r0}:N{last})',
 '6. Contribution to total growth, pp = increase / total base x 100','=B10/B12*100',
 '7. Automobiles is one of two sub-sectors in the "Autos" group (with Auto comps); Step2 adds them.','',
 '8. Plain English: carmakers\' profits are expected to rise ~28% in FY28, and because they are ~4.7% of the profit pool that adds ~1.3 points to the 15.2% total.','']
for i,(a,b) in enumerate(zip(L[0::2],L[1::2])):
    r=2+i*2 if i else 1
    ws.cell(r,1,a);
    if b: ws.cell(r,2,b)
ws['A1'].font=Font(bold=True,size=12)
for r,f in [(8,PCT),(4,'#,##0'),(6,'#,##0'),(10,'#,##0'),(12,'#,##0'),(14,'0.00')]: ws.cell(r,2).number_format=f
ws.column_dimensions['A'].width=95; ws.column_dimensions['B'].width=16
order=['README','Step1_Headline','Step2_Contribution','Step3_Slices','Step4_Sales','Step5_Core_bridge','Step6_Margins','Worked_example','Data_PAT','Data_Revenue','Data_EBITDA']
wb._sheets=[wb[n] for n in order]
wb.save(OUT); print('saved',OUT)
