# Sector weights for the Jan 2027 India outlook. Built 14 Dec 2026.
# Inputs: Sai's SectorWts sheet (NSE100, Bloomberg), photographed 14 Dec (v2 with updated P/E columns),
#         transcribed below; NSE200 margins from the Test 08 raw files (v2, 14 Dec).
# Run, then recalc: soffice --headless --convert-to xlsx --outdir /tmp/recalc sector-weights.xlsx && cp /tmp/recalc/sector-weights.xlsx .
import csv, os, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as CL
HERE=os.path.dirname(os.path.abspath(__file__)); OUT=HERE+'/sector-weights.xlsx'
RAW=HERE+'/../../tests/test-08-consensus-profit-pool/raw/'
B=Font(bold=True); H=PatternFill('solid',fgColor='DDEBF7'); NOTE=PatternFill('solid',fgColor='FFF2CC')
BOX=PatternFill('solid',fgColor='F2F2F2'); SEC=PatternFill('solid',fgColor='E2EFDA'); WRAP=Alignment(wrap_text=True,vertical='top')
BLUE=Font(color='1F4E9E')

# ---- Sai's SectorWts sheet (NSE100). level 1 = sector, 2 = sub-sector
# name, lvl, mcap, ffmcap, idxwt, old stance, old reco wt, FY16-24 CAGR, FY25..FY29 growth, PE FY16-24 avg, 12M fwd, PE FY27, FY28, FY29, last year's rationale
T=[
('IT',1,310,134,9.4,'Over',8.5, 8,5,9,10,7,8, 23.4,20.3,21.2,19.9,18.4,''),
('Core IT',2,258,95,6.7,'Over',6.5, 8,5,8,10,5,6, 22.8,17.3,18.0,17.1,16.1,''),
('Digital Services',2,52,38,2.7,'Over',2.0, 25,10,72,15,82,65, 120.3,127.5,200.8,110.3,66.7,''),
('Energy',1,282,106,7.5,'Equal',7.5, 14,-22,29,-7,5,6, 13.7,12.2,12.6,12.0,11.4,'Heavy correction and downward revisions'),
('OMCs',2,37,11,0.7,'Over',1.1, 17,-59,159,-73,89,8, 10.6,10.9,17.7,9.4,8.7,'Sharp earnings cut for BPCL, HPCL and IOCL'),
('Ex-OMCs',2,245,96,6.7,'Under',6.4, 13,-5,4,25,-3,5, 15.8,12.4,12.1,12.6,12.0,'Crude has already hit the peak, and fuel price hikes to help'),
('Financials',1,892,517,36.4,'Equal',36.4, 26,18,8,13,14,15, 24.5,14.1,15.4,13.5,12.0,'Too many sub-sectors with different underlying'),
('Banks',2,544,390,27.5,'Equal',27.5, 30,15,4,12,15,14, 44.6,13.5,14.9,12.9,11.3,'Cheap but no catalysts, also headwinds in form of rate hikes'),
('Real Estate',2,34,9,0.6,'Over',0.8, 21,66,4,23,25,19, 49.6,29.9,35.2,28.1,23.6,''),
('Other financials',2,314,117,8.3,'Under',8.1, 17,21,15,15,11,15, 18.4,14.3,15.4,13.9,12.6,'Neither cheap nor many catalysts in sight'),
('Consumer Staples',1,211,89,6.3,'Under',6.0, 12,2,8,1,14,12, 44.1,36.2,39.7,35.0,31.3,'Expensive. Inflation linked headwinds and revision still lesser'),
('Industrials',1,316,129,9.0,'Over',11.2, 16,18,-7,29,27,18, 35.2,32.9,39.3,30.9,26.3,'Data center play is a major catalyst. Good momentum'),
('Consumer Discretionary',1,305,134,9.4,'Under',9.3, 14,12,18,22,20,15, 38.5,31.5,36.0,29.9,26.1,'Neither cheap nor momentum. Heavy FY27 growth priced in + rates'),
('Autos',2,226,97,6.8,'Under',6.9, 12,11,18,18,21,14, 32.3,27.2,31.3,25.8,22.6,'All catalysts have played out now. No further tax boosts. Buying cycle peak'),
('Discretionary ex-autos (incl. durables)',2,79,37,2.6,'Under / Over',2.4, 33,18,20,46,16,19, 85.5,57.3,63.7,55.0,46.1,'Ex-autos Under, durables Over'),
('Media/Telecom',1,137,59,4.2,'Equal',4.2, 13,38,54,45,33,21, 73.8,26.9,33.2,24.9,20.6,'No near term catalyst in sight'),
('Materials',1,272,110,7.8,'Under',7.4, 17,-3,40,57,6,8, 22.9,18.4,19.2,18.1,16.8,''),
('Cement',2,82,37,2.6,'Under',2.4, 14,-14,30,18,21,12, 40.5,38.4,44.0,36.5,32.4,'Expensive, input price, infra spend risk, heavy revisions yet 12% growth factored in still'),
('Chemicals',2,65,24,1.7,'Under',1.5, 14,-14,19,35,16,14, 65.4,50.5,56.2,48.4,42.3,''),
('Metals',2,125,50,3.5,'Equal',3.5, 19,2,46,69,3,6, 13.8,11.0,11.2,10.9,10.3,''),
('Utilities',1,174,64,4.5,'Equal',4.5, 16,-3,2,16,5,12, 15.9,18.4,19.0,18.1,16.2,''),
('Health Care',1,172,79,5.6,'Over',5.1, 10,15,1,6,27,16, 32.1,38.5,45.6,36.0,31.0,'Laggard trade and has started catching momentum. Drug pricing ease. INR impact'),
]
IDX=('NSE100',0,3070,1421,100,'',100, 11.4,21.2,3.3,5.0,14.5,14.7, 23.1,19.0,21.6,18.9,16.6,'')
# Bottom-up NSE100 from Sai's NSE100 sheet (sum of net income, INR mn): FY26A 12,005,028; FY27E 13,482,927; FY28E 15,145,606; FY29E 16,883,626; BF 14,651,399; current mkt cap INR 278,850 bn
IDX2=('NSE100 bottom-up (sum of sectors)',0,3070,1421,100,'',100, None,None,None,12.3,12.3,11.5, 23.1,19.0,20.7,18.4,16.5,'Benchmark used in the checks. From the NSE100 sheet totals: growth = sum of net income; P/E = current mkt cap / sum of net income. The row above (index BEST EPS) uses a different source.')
DIST={'Digital Services','Banks','Financials','Media/Telecom','OMCs'}   # FY16-24 avg P/E not usable (loss or trough years)

# ---- NSE200 (Test 08 raw, v2): EBITDA margin and growth, mapped to Sai's rows
d={}
for f,s in [('nse200_pat_bloomberg_v2_FY06-29.csv','PAT'),('nse200_revenue_bloomberg_v2_FY06-29.csv','Revenue'),('nse200_ebitda_bloomberg_v2_FY06-29.csv','EBITDA')]:
    for r in csv.DictReader(open(RAW+f)):
        b='base' if r['basis'].startswith('base') else 'end'
        d[(s,b,r['sub_sector'])]={int(k[2:]):float(v) if v not in ('','NA') else 0.0 for k,v in r.items() if k.startswith('FY')}
MAP={'IT':['IT','Digital'],'Core IT':['IT'],'Digital Services':['Digital'],'Energy':['Energy','OMCs'],'OMCs':['OMCs'],'Ex-OMCs':['Energy'],
 'Real Estate':['Real Estate'],'Consumer Staples':['Staples'],'Industrials':['Industrials','Transport & Logistics','Utility Equipment'],
 'Consumer Discretionary':['Automobiles','Auto Comps','Discretionary'],'Autos':['Automobiles','Auto Comps'],'Discretionary ex-autos (incl. durables)':['Discretionary'],
 'Media/Telecom':['Communication'],'Materials':['Cement','Chemicals','Metals'],'Cement':['Cement'],'Chemicals':['Chemicals'],'Metals':['Metals'],
 'Utilities':['Utilities'],'Health Care':['Health Care']}
def S(s,b,y,L): return sum(d[(s,b,x)][y] for x in L)
def g(s,y,L): return S(s,'end',y,L)/S(s,'base',y-1,L)-1
def m(y,L): return S('EBITDA','base',y,L)/S('Revenue','base',y,L)
N2={}
for k,L in MAP.items():
    N2[k]=dict(m26=m(26,L),m27=m(27,L),m28=m(28,L),s28=g('Revenue',28,L),e28=g('EBITDA',28,L),p28=g('PAT',28,L),subs=', '.join(L))

# ---- Our calls: stance, tilt (pp vs index weight), macro score and one-line reason, estimate-risk policy note
C={
'IT':('Over',None,'+','Rupee weakness from the crude shock helps; no input-cost exposure.'),
'Core IT':('Over',0.6,'+','Slowest growth, but nothing in FY28 needs a margin rebound and it has de-rated more than the market (18.0x FY27 vs 22.8x history, -21% vs the market\'s -10%). Visible earnings in a year we expect downgrades. Largest Over by weight; tilt cut from +1.3 to +0.6 after the benchmark and P/E fixes, to fund chemicals, telecom and other financials.'),
'Digital Services':('Under',-0.4,'0','Override: the growth + is losses turning to profits (FY28 +82% at 110x FY28), not a trend, so we do not count it; that leaves -1. The most estimate-dependent pocket in the index.'),
'Energy':('Under',None,'-','Earnings follow crude and fuel-price policy, not business choices.'),
'OMCs':('Equal',0.0,'0','Override: the growth + is a bounce after FY27 -73%, so we do not count it; that leaves 0. The bounce depends on fuel pricing (Test 01: the government takes the first slice of a crude fall). FY29 profits still about half of FY26. Downgrade from Over.'),
'Ex-OMCs':('Under',-0.4,'-','Close to zero growth over two years; cheap (12.1x vs 15.8x), but lower crude hurts upstream realisations.'),
'Financials':('Equal',None,'0','Rate hikes cut both ways: floating-rate loans reprice up first, but credit growth slows and wholesale funding costs rise.'),
'Banks':('Equal',0.0,'0','Growth in line with the index and no margin ask, at 0.71x the index P/E. But about a third of FY28 index growth sits in financials in a tightening year, so no reason to go bigger than the index.'),
'Real Estate':('Over',0.2,'-','Strong growth and the deepest de-rating vs its own history; rate hikes are the risk. Tilt capped at a third of its 0.6% weight.'),
'Other financials':('Over',0.3,'-','Growth slightly above the bottom-up index (13% vs 12%), de-rated more than the market (15.4x vs 18.4x history, -16% vs -10%), and FY28 (+11%) asks less than history. Against: NBFC funding costs rise with RBI hikes. Scores net to +1. Upgrade from Under.'),
'Consumer Staples':('Over',0.6,'0','Consensus has FY28 margins below FY26, so little to downgrade, and the sector de-rated with the market. Price hikes may cost volumes; cheaper inputs help if crude falls. The kind of earnings we would pay for in a downgrade year. Upgrade from Under.'),
'Industrials':('Equal',0.0,'0','Override: scores net to -1 (premium to the market widened from 1.52x to 1.90x on FY27 P/E; FY28 +27% is 11pp above history). Not Under because the growth is sales-led (margin +0.2pp only), so less exposed to the margin risk. Downgrade from Over (+2.4pp last year).'),
'Consumer Discretionary':('Equal',None,'-','Split call: autos Under, the rest Over.'),
'Autos':('Under',-0.6,'-','Barely de-rated (31.3x FY27 vs 32.3x history, -3% vs the market\'s -10%); FY28 +21% is 9pp above its history and needs margins up vs FY26; rate hikes hit auto loans after a tax-cut-led buying cycle.'),
'Discretionary ex-autos (incl. durables)':('Over',0.6,'-','Deeply de-rated (63.7x FY27 vs 85.5x, -25% vs the market\'s -10%) and consensus has margins falling in FY28, so growth is not margin-led. Demand is the risk.'),
'Media/Telecom':('Over',0.4,'0','Highest growth (27% CAGR) at the lowest P/E-to-growth (1.0x vs 1.6x for the bottom-up index). Against: FY28 needs tariff hikes (margin +2pp, growth 20pp above history). Scores net to +1. Upgrade from Equal.'),
'Materials':('Under',None,'0','Split call: metals Under, cement Equal, chemicals Over.'),
'Cement':('Equal',0.0,'0','Growth above the bottom-up index (16% vs 12% CAGR) but dearer than its own history (44x FY27 vs 40.5x) while the market is 10% below. Scores net to 0. Upgrade from Under.'),
'Chemicals':('Over',0.3,'0','Growth above the bottom-up index (15% vs 12% CAGR), valuation in line with its usual place vs the market, and FY28 asks no more than history. Scores net to +1. Upgrade from Under.'),
'Metals':('Under',-0.6,'0','Override on size: scores net to -1, but the valuation + is the low P/E (11.2x FY27) on peak profits (FY27 +69%, FY27E margin the highest in the series), so we size it like a -2 (-0.6pp). FY28-29 growth near zero. Downgrade from Equal.'),
'Utilities':('Under',-1.0,'-','All four checks negative: low growth, above its own P/E history (19.0x FY27 vs 15.9x, +20%) while the market is 10% below, the biggest FY28 margin ask (+3pp), and rate hikes raise the cost of capital for leveraged capex. Downgrade from Equal.'),
'Health Care':('Equal',0.0,'+','Laggard trade worked: now 42% above its own P/E history on FY27 (45.6x vs 32.1x; 2.2x the market vs 1.4x). FY28 +27% is close to three times its 10% history. Rupee helps. Scores net to 0. Downgrade from Over; closest call between Equal and Under.'),
}
# Sector tilt = sum of its sub-sector tilts (or its own tilt if it has no subs)
order=[t[0] for t in T]; lvl={t[0]:t[1] for t in T}
subs={}; cur=None
for t in T:
    if t[1]==1: cur=t[0]; subs[cur]=[]
    else: subs[cur].append(t[0])

wb=openpyxl.Workbook()
def box(ws,lines,w=16):
    for i,t in enumerate(lines,1):
        c=ws.cell(i,1,t); c.fill=BOX; c.alignment=WRAP
        if i==1: c.font=Font(bold=True,size=12)
        ws.merge_cells(start_row=i,start_column=1,end_row=i,end_column=w); ws.row_dimensions[i].height=15 if len(t)<160 else 32
def header(ws,r,texts):
    for j,t in enumerate(texts,1):
        c=ws.cell(r,j,t); c.font=B; c.fill=H; c.alignment=Alignment(wrap_text=True,vertical='center')
    ws.row_dimensions[r].height=42
def explain(ws,r,texts,h=75):
    for j,t in enumerate(texts,1):
        c=ws.cell(r,j,t); c.fill=NOTE; c.alignment=WRAP; c.font=Font(italic=True,size=9)
    ws.row_dimensions[r].height=h
def widths(ws,w):
    for i,x in enumerate(w,1): ws.column_dimensions[CL(i)].width=x
def label(ws,r,name):
    c=ws.cell(r,1,name if lvl.get(name,0)!=2 else '   '+name)
    if lvl.get(name,0)!=2:
        c.font=B
        for j in range(1,ws.max_column+1): ws.cell(r,j).fill=SEC

# ---------------- README
ws=wb.active; ws.title='README'
L=[('Sector weights for 2027: how we reason each Weight Stance and Reco Weight',1),
('Built 14 Dec 2026 for the Jan 2027 India outlook. Sai\'s SectorWts sheet has this year\'s numbers (NSE100) but last year\'s stance and weights. This workbook reasons this year\'s calls sector by sector, with the numbers behind each one.',0),('',0),
('THE QUESTION',1),('For each NSE100 sector: should we hold more than the index (Over), the same (Equal) or less (Under), and by how many points?',0),('',0),
('THE METHOD: FOUR CHECKS PER SECTOR, THEN JUDGMENT',1),
('Check 1, Growth (sheet Check1_Growth): consensus earnings growth FY27-29 (two-year CAGR) vs the NSE100 bottom-up CAGR (11.9%, sum of sector net income; corrected 14 Dec 13:00 from the index BEST EPS row, 14.6%, which uses a different source). + if 3pp or more above, - if 3pp or more below, 0 in between. Why: over a year, sectors whose earnings grow faster than the market tend to do better, if the estimate holds.',0),
('Check 2, Valuation (Check2_Valuation): current-year P/E (today\'s market cap / FY27E net income) vs the sector\'s own FY16-24 average, compared with the same gap for the bottom-up index (20.7x vs 23.1x, -10.4%). Like for like: each FY16-24 P/E is the March market cap on that same fiscal year\'s profit, so today\'s analogue is today\'s price on FY27 profit (the year ending March 2027). The 12M forward P/E was used until 14 Dec 13:30 IST; Sai pointed out it is a forward multiple against a trailing-type history, which flatters fast growers. + if the sector has de-rated 5pp or more beyond the market, - if 5pp or more less. Why: the whole market de-rated in 2026; what matters is whether a sector is cheap or dear relative to its usual place. Where the FY16-24 average is distorted by loss years (banks, telecom, digital, OMCs, and so financials) we use P/E-to-growth vs the index instead, or call it n/a.',0),
('Check 3, Estimate risk (Check3_EstimateRisk): does FY28 need things that our earnings section doubts? - if FY28 growth is 8pp or more above the sector\'s FY16-24 CAGR, or if consensus needs FY28 EBITDA margin more than 1pp above FY26 (NSE200). + if neither, and margin is flat or lower. Why: our earnings view is that FY28 consensus is too high and the margin assumption is the weakest link, so downgrades should land where the margin and growth ask is biggest.',0),
('Check 4, Macro fit (Check4_Macro): does our 2027 view help or hurt? Crude (the master variable), RBI tightening, the rupee, consumers paying for price hikes, govt capex room. Judgment, one line each, tied to our tests.',0),
('Calls (sheet Calls): add the four scores (+1, 0, -1; n/a counts 0). Net +1 or more = Over, 0 = Equal, -1 or less = Under. Where we override the score we say so and why (digital, OMCs, industrials; metals on size).',0),('',0),
('HOW WEIGHTS ARE SET',1),
('Reco weight = index weight + tilt. Unders get -0.4pp for a net -1, -0.6pp for -2 (and metals, see Calls), and -1.0pp for Utilities, where all four checks are negative. No tilt is more than a third of the sub-sector\'s index weight. The Unders add to -3.0pp, so the Overs must add to +3.0pp: Core IT +0.6, Staples +0.6, Discretionary ex-autos +0.6, Telecom +0.4, Chemicals +0.3, Other financials +0.3, Real Estate +0.2 (capped). Sub-sector tilts add to the sector tilt; all tilts add to zero. Last year\'s tilts were similar in size, except Industrials at +2.4pp.',0),('',0),
('DATA NOTES (read before using)',1),
('1. Universe. Weights, growth and P/E are NSE100 from Sai\'s sheet. Margins (Check 3) come from NSE200 (Test 08), the only sector margin data we have. NSE200 sub-sectors are mapped to Sai\'s rows in Check3_EstimateRisk; in the 14 Dec morning table they disagreed on cement FY28 (-5% vs +22%); the updated table (+21%) now agrees.',0),
('2. The NSE100 total row shows FY27 growth of 5.0%. That is the index-level BEST EPS on a trailing base (rows 30-44 of Sai\'s sheet), not a sum of the sectors, and the NSE200 aggregate is +13.8%. Do not quote the 5%. FY28 (14.5%) and FY29 (14.7%) are close to NSE200 (15.2%, 12.5%).',0),
('3. P/E vs growth columns: in the first table several rows disagreed (banks, financials, industrials, autos); in the updated table (v3, 12:30 IST) they all agree except other financials FY29 (P/Es imply +10%, growth column +15%). Sheet DataChecks.',0),
('4. FY16-24 average P/Es for banks (44.6x), telecom (73.8x), digital (120.3x) are inflated by loss or trough years; we do not use them.',0),
('5. Missing: sector price performance in 2026 and estimate revisions. Both would sharpen Check 2 (what is priced in). Sai can add them from Bloomberg.',0),('',0),
('SOURCES',1),('Sai\'s Bloomberg workbook, sheet SectorWts (NSE100, BEST consensus), photographed 14 Dec 2026, 12:30 IST (sections/inputs/sectorwts-v3-14dec.jpg). Earlier photos: v1 (old P/E columns), v2 (used for draft v1, workbook sector-weights_v1_14dec.xlsx). Sheet Compare_v1 shows what moved. NSE200 EBITDA and revenue: Test 08 raw files (v2, 14 Dec). Build script: build-sector-weights.py.',0)]
for i,(t,b) in enumerate(L,1):
    c=ws.cell(i,1,t); c.alignment=WRAP
    if b: c.font=Font(bold=True,size=12 if i==1 else 11)
ws.column_dimensions['A'].width=150

# ---------------- Inputs
ws=wb.create_sheet('Inputs_SectorWts')
box(ws,['Inputs_SectorWts: Sai\'s SectorWts sheet, NSE100 (typed in from the 14 Dec 12:30 IST photo, v3)',
 'Blue numbers are typed in. Stance, reco weight and rationale columns are LAST YEAR\'S (Jan 2026 outlook); everything else is current consensus. Market cap in US$ bn; growth in %; P/E in x.',
 'The NSE100 row is the index. Its FY27 growth (5.0%) is index-level EPS on a trailing base; see README note 2.'],20)
cols=['Sector','Level','Mkt cap $bn','FF mkt cap $bn','Index wt %','Last yr stance','Last yr reco wt %','EPS CAGR FY16-24 %','FY25 %','FY26 %','FY27 %','FY28 %','FY29 %','P/E avg FY16-24','P/E 12M fwd','P/E FY27','P/E FY28','P/E FY29','Last yr rationale']
header(ws,5,cols)
explain(ws,6,['Sector (indented = sub-sector)','1 sector, 2 sub-sector','Full market cap','Free-float market cap','Free-float weight in NSE100','Jan 2026 call','Jan 2026 weight','Earnings CAGR FY16-24','Consensus EPS growth by fiscal year','','','','','Average forward P/E FY16-24','Blended next-12-month P/E now','P/E on FY27 EPS','P/E on FY28 EPS','P/E on FY29 EPS','Jan 2026 reason'],60)
r=7; IN={}
for t in T+[IDX,IDX2]:
    vals=list(t)
    ws.cell(r,1,t[0] if t[1]!=2 else '   '+t[0])
    for j,v in enumerate(vals[1:],2):
        c=ws.cell(r,j,v)
        if isinstance(v,(int,float)) and j>2: c.font=BLUE
    if t[1]!=2:
        for j in range(1,20): ws.cell(r,j).fill=SEC
        ws.cell(r,1).font=B
    IN[t[0]]=r; r+=1
widths(ws,[34,6,9,9,8,10,9,10,7,7,7,7,7,9,9,8,8,8,60])
IDXR=IN[IDX2[0]]

# ---------------- Check 1
ws=wb.create_sheet('Check1_Growth')
box(ws,['Check 1. Growth: does the sector grow faster than the index over FY27-29?',
 'Plain English: we take consensus EPS growth for FY28 and FY29 and turn it into one two-year average rate (CAGR). We compare it with the NSE100 bottom-up (sum of sector net income) CAGR of 11.9%, not the index BEST EPS row (14.6%), because the sector rows are bottom-up too. We also show FY28 growth minus the sector\'s own FY16-24 growth, which feeds Check 3.',
 'Score: + if CAGR is 3pp or more above the index, - if 3pp or more below, 0 otherwise. Growth from a loss-making or crashed base (digital, OMCs, telecom) is flagged: high growth there is a bounce, not a trend.'],10)
header(ws,5,['Sector','FY28 %','FY29 %','FY27-29 CAGR %','vs index, pp','Score','FY16-24 CAGR %','FY28 minus FY16-24, pp','Note'])
explain(ws,6,['','From Inputs','From Inputs','=((1+FY28)*(1+FY29))^0.5-1','CAGR minus the NSE100 CAGR','+ / 0 / -','From Inputs','Positive = FY28 asks more than the sector delivered in FY16-24','Flags'],55)
r=7; C1={}
for t in T+[IDX,IDX2]:
    n=t[0]; i=IN[n]; label(ws,r,n)
    ws.cell(r,2,f'=Inputs_SectorWts!L{i}'); ws.cell(r,3,f'=Inputs_SectorWts!M{i}')
    ws.cell(r,4,f'=ROUND(((1+B{r}/100)*(1+C{r}/100))^0.5*100-100,1)')
    ws.cell(r,5,f'=ROUND(D{r}-Check1_Growth!D$%d,1)'%(8+len(T)))
    ws.cell(r,6,f'=IF(E{r}>=3,"+",IF(E{r}<=-3,"-","0"))')
    ws.cell(r,7,f'=Inputs_SectorWts!H{i}'); ws.cell(r,8,f'=IF(ISNUMBER(G{r}),B{r}-G{r},"")')
    note={'Digital Services':'Losses turning to profits: bounce, not trend','OMCs':'Bounce after a -67% FY27','Media/Telecom':'From a low base after losses','NSE100':'Index BEST EPS (trailing base): not used','NSE100 bottom-up (sum of sectors)':'Benchmark: sum of sector net income','Banks':'FY16-24 CAGR inflated by recovery from bad-loan years','Financials':'FY16-24 CAGR inflated by banks\' recovery'}.get(n,'')
    ws.cell(r,9,note); C1[n]=r; r+=1
label(ws,r-1,IDX2[0]); label(ws,r-2,'NSE100')
widths(ws,[34,8,8,10,10,7,10,12,45])

# ---------------- Check 2
ws=wb.create_sheet('Check2_Valuation')
box(ws,['Check 2. Valuation: is the sector cheap or dear compared with its usual place?',
 'Plain English: each past P/E is the March price on that year\'s profit. Today\'s like-for-like is today\'s price on FY27 profit (year to March 2027). On that basis the whole market (bottom-up NSE100) is 20.7x vs 23.1x, 10.4% below its average. A sector 10% below its own average is just moving with the market. We look at the sector\'s gap minus the market\'s. Negative = cheaper than usual vs the market.',
 'Score: + if the sector has de-rated 5pp or more beyond the index, - if 5pp or more less. Where the FY16-24 average is distorted by loss years we use P/E-to-growth (12M fwd P/E / CAGR) vs the bottom-up index (19.0 / 11.9 = 1.6x), or n/a.'],12)
header(ws,5,['Sector','P/E avg FY16-24','P/E FY27E (current-year)','Gap to own avg %','Gap minus index gap, pp','Relative P/E now (x index)','Relative P/E FY16-24 avg','P/E-to-growth (12M fwd P/E / CAGR)','History usable?','Score','How scored'])
explain(ws,6,['','From Inputs (average of March mkt cap / that year\'s profit)','From Inputs: today\'s mkt cap / FY27E profit','=FY27 P/E / avg - 1','Negative = cheaper than usual vs the market','Sector FY27 P/E / index FY27 P/E (20.7)','Sector avg / index avg (23.1)','Lower = more growth per unit of P/E. Bottom-up index 1.6','No where loss or trough years inflate the average','+ / 0 / -',''],60)
r=7; C2={}
for t in T+[IDX,IDX2]:
    n=t[0]; i=IN[n]; label(ws,r,n); ir=8+len(T)
    ws.cell(r,2,f'=Inputs_SectorWts!N{i}'); ws.cell(r,3,f'=Inputs_SectorWts!P{i}')
    ws.cell(r,4,f'=ROUND((C{r}/B{r}-1)*100,1)'); ws.cell(r,5,f'=ROUND(D{r}-D${ir},1)')
    ws.cell(r,6,f'=ROUND(C{r}/C${ir},2)'); ws.cell(r,7,f'=ROUND(B{r}/B${ir},2)')
    ws.cell(r,8,f'=IF(Check1_Growth!D{C1[n]}>0,ROUND(Inputs_SectorWts!O{i}/Check1_Growth!D{C1[n]},1),"n/a")')
    usable='No' if n in DIST else 'Yes'; ws.cell(r,9,usable)
    if n=='Media/Telecom': ws.cell(r,10,f'=IF(H{r}<H${ir}-0.3,"+",IF(H{r}>H${ir}+0.3,"-","0"))'); ws.cell(r,11,'P/E-to-growth vs index (history distorted)')
    elif usable=='No': ws.cell(r,10,'n/a'); ws.cell(r,11,{'Banks':'Average inflated by FY18-20 losses','Financials':'Driven by banks','OMCs':'P/E on trough FY27-28 profits','Digital Services':'Loss-making history'}[n])
    else: ws.cell(r,10,f'=IF(E{r}<=-5,"+",IF(E{r}>=5,"-","0"))'); ws.cell(r,11,'Gap vs index gap')
    C2[n]=r; r+=1
widths(ws,[34,9,9,10,11,11,11,12,9,7,36])

# ---------------- Check 3
ws=wb.create_sheet('Check3_EstimateRisk')
box(ws,['Check 3. Estimate risk: does FY28 ask for what our earnings section doubts?',
 'Plain English: two tests. (a) Is FY28 growth far above what the sector delivered in FY16-24 (8pp or more)? (b) Does consensus need the FY28 EBITDA margin more than 1pp above FY26, the last actual year? Our earnings view is that the margin is the weakest link, so these are where downgrades are likeliest.',
 'Margins are NSE200 (Test 08 v2, Bloomberg consensus) because Sai\'s NSE100 sheet has no margins. Financials have no EBITDA. Score: - if (a) or (b) fails; + if both pass and the FY28 margin is at or below FY26; 0 otherwise. Policy-dependent growth is noted.'],12)
header(ws,5,['Sector','NSE200 sub-sectors used','EBITDA margin FY26 %','FY27E %','FY28E %','FY28E minus FY26, pp','NSE200 sales growth FY28E %','NSE200 PAT growth FY28E %','FY28 growth minus FY16-24 (NSE100), pp','Score','Policy or other note'])
explain(ws,6,['','Mapping from NSE200 sub-sectors','EBITDA / sales, same companies','Consensus','Consensus','The margin ask vs the last actual year','Shows whether growth is sales-led','Cross-check vs NSE100 growth','From Check 1','+ / 0 / -',''],60)
POL={'OMCs':'Bounce depends on fuel pricing policy','Banks':'Depends on RBI rates, credit growth and credit costs','Other financials':'Funding costs rise with RBI hikes','Financials':'A third of FY28 index growth; RBI-dependent','Media/Telecom':'Depends on tariff hike timing','Metals':'Margins at series high in FY27E','Utilities':'Biggest margin rise of any sector','Digital Services':'Losses to profits','Real Estate':'Rate-sensitive demand'}
r=7; C3={}
for t in T:
    n=t[0]; label(ws,r,n)
    if n in N2:
        x=N2[n]; ws.cell(r,2,x['subs'])
        for j,k in [(3,'m26'),(4,'m27'),(5,'m28')]: ws.cell(r,j,round(x[k]*100,1)).font=BLUE
        ws.cell(r,6,f'=ROUND(E{r}-C{r},1)')
        ws.cell(r,7,round(x['s28']*100,1)).font=BLUE; ws.cell(r,8,round(x['p28']*100,1)).font=BLUE
    else: ws.cell(r,2,'Financials: no EBITDA'); ws.cell(r,6,'n/a')
    ws.cell(r,9,f'=Check1_Growth!H{C1[n]}')
    if n in('Banks','Financials','Other financials','OMCs'): ws.cell(r,10,'0'); 
    elif n in N2: ws.cell(r,10,f'=IF(OR(I{r}>=8,F{r}>1),"-",IF(F{r}<=0,"+","0"))')
    if n in('Banks','Financials','Real Estate'): pass
    if n=='Real Estate': ws.cell(r,10,f'=IF(OR(I{r}>=8,F{r}>1),"-",IF(F{r}<=0,"+","0"))')
    if n=='Other financials': ws.cell(r,10,f'=IF(I{r}<=0,"+","0")')
    ws.cell(r,11,POL.get(n,'')); C3[n]=r; r+=1
widths(ws,[34,30,10,9,9,10,11,11,12,7,45])

# ---------------- Check 4
ws=wb.create_sheet('Check4_Macro')
box(ws,['Check 4. Macro fit: does our 2027 view help or hurt the sector?',
 'Plain English: the outlook so far says crude decides inflation, rates, margins, the rupee and the budget (Tests 01-03); the RBI is tightening; companies passed costs to customers, which may cost volumes; India is not cheap against bonds (Test 07). This is judgment, kept to one line per sector.',
 'Score: + helps, - hurts, 0 mixed or no clear link.'],6)
header(ws,5,['Sector','Score','Why'])
explain(ws,6,['','+ / 0 / -','One line, tied to the outlook view'],30)
r=7; C4={}
for t in T:
    n=t[0]; label(ws,r,n); ws.cell(r,2,C[n][2]); ws.cell(r,3,C[n][3] if lvl[n]==1 else {'Core IT':'Weaker rupee helps; no input-cost exposure','Digital Services':'Consumer demand; no direct macro link','OMCs':'Lower crude helps, but the government takes the first slice via excise (Test 01)','Ex-OMCs':'Lower crude cuts upstream realisations','Banks':'Floating-rate loans reprice up first; credit growth slows','Real Estate':'Rate hikes hurt housing demand','Other financials':'Wholesale funding costs rise with hikes','Autos':'Rate hikes hit auto loans; buying cycle after tax cuts','Discretionary ex-autos (incl. durables)':'Households paid for 2026 price hikes; volumes at risk','Cement':'Govt capex room depends on crude and excise','Chemicals':'Crude-linked feedstock; mixed','Metals':'Commodity cycle; no clear link to our view'}.get(n,''))
    ws.cell(r,3).alignment=WRAP; C4[n]=r; r+=1
widths(ws,[34,7,110])

# ---------------- Calls
ws=wb.create_sheet('Calls')
box(ws,['Calls: the four checks side by side, and this year\'s stance and weight',
 'Plain English: each row shows the four scores, last year\'s call, our call now and the tilt in points. Reco weight = index weight + tilt. A sector\'s tilt is the sum of its sub-sectors. Overrides of the scores are explained in the reason column.',
 'Check row at the bottom: tilts add to zero and reco weights add to the index total (100.1 because Sai\'s index weights round to 100.1).'],14)
header(ws,5,['Sector','Index wt %','Growth','Valuation','Estimate risk','Macro','Last yr stance','Last yr reco wt %','Stance 2027','Tilt, pp','Reco wt 2027 %','Change vs last year','Reason','Net score','Score says'])
explain(ws,6,['','From Inputs','Check 1','Check 2','Check 3','Check 4','Jan 2026','Jan 2026','Our call','Over: +, Under: -','= index wt + tilt','','Overrides of the score are explained here','+ = 1, - = -1, 0 or n/a = 0','Net >= 1 Over, 0 Equal, <= -1 Under'],40)
r=7; CR={}
for t in T:
    n=t[0]; i=IN[n]; label(ws,r,n); CR[n]=r
    ws.cell(r,2,f'=Inputs_SectorWts!E{i}')
    ws.cell(r,3,f'=Check1_Growth!F{C1[n]}'); ws.cell(r,4,f'=Check2_Valuation!J{C2[n]}'); ws.cell(r,5,f'=Check3_EstimateRisk!J{C3[n]}'); ws.cell(r,6,f'=Check4_Macro!B{C4[n]}')
    ws.cell(r,7,t[5]); ws.cell(r,8,t[6]); ws.cell(r,9,C[n][0]).font=B
    ws.cell(r,13,C[n][3]); ws.cell(r,13).alignment=WRAP; ws.row_dimensions[r].height=45
    ws.cell(r,14,'='+'+'.join(f'IF({c}{r}="+",1,IF({c}{r}="-",-1,0))' for c in 'CDEF'))
    ws.cell(r,15,f'=IF(N{r}>=1,"Over",IF(N{r}<=-1,"Under","Equal"))')
    old=t[5]; new=C[n][0]
    ws.cell(r,12,'No change' if old==new else ('Upgrade' if ['Under','Equal','Over'].index(new)>(['Under','Equal','Over'].index(old) if old in('Under','Equal','Over') else 1) else 'Downgrade') if old in('Under','Equal','Over') else 'Split call')
    r+=1
for t in T:
    n=t[0]; rr=CR[n]
    if lvl[n]==1 and subs[n]:
        ws.cell(rr,10,'='+'+'.join(f'J{CR[s]}' for s in subs[n]))
    else: ws.cell(rr,10,C[n][1]).font=BLUE
    ws.cell(rr,11,f'=B{rr}+J{rr}')
secs=[CR[t[0]] for t in T if t[1]==1]
ws.cell(r,1,'Check: sum of sectors').font=B
ws.cell(r,2,'='+'+'.join(f'B{x}' for x in secs)); ws.cell(r,10,'='+'+'.join(f'J{x}' for x in secs)); ws.cell(r,11,'='+'+'.join(f'K{x}' for x in secs))
widths(ws,[34,8,8,9,9,7,10,9,10,7,9,11,80,8,9])
CALLS_TOTAL=r

# ---------------- DataChecks
ws=wb.create_sheet('DataChecks')
box(ws,['DataChecks: do the P/E columns agree with the growth columns?',
 'Plain English: at fixed prices, P/E on FY27 EPS divided by P/E on FY28 EPS should equal 1 + FY28 growth. Where it does not, the P/E and growth columns probably use different company sets or bases. Rows with a gap above 3pp are flagged. Same test for FY28 to FY29.',
 'This does not change our calls (we use only the 12M forward P/E and the growth columns), but the published table should be consistent.'],10)
header(ws,5,['Sector','P/E FY27','P/E FY28','P/E FY29','FY28 growth implied by P/Es %','FY28 growth in sheet %','Gap, pp','FY29 implied %','FY29 in sheet %','Flag'])
explain(ws,6,['','','','','=PE27/PE28-1','Growth column','Implied minus sheet','=PE28/PE29-1','Growth column','Gap > 3pp in either year'],45)
r=7
for t in T+[IDX]:
    n=t[0]; i=IN[n]; label(ws,r,n)
    ws.cell(r,2,f'=Inputs_SectorWts!P{i}'); ws.cell(r,3,f'=Inputs_SectorWts!Q{i}'); ws.cell(r,4,f'=Inputs_SectorWts!R{i}')
    ws.cell(r,5,f'=ROUND((B{r}/C{r}-1)*100,1)'); ws.cell(r,6,f'=Inputs_SectorWts!L{i}'); ws.cell(r,7,f'=ROUND(E{r}-F{r},1)')
    ws.cell(r,8,f'=ROUND((C{r}/D{r}-1)*100,1)'); ws.cell(r,9,f'=Inputs_SectorWts!M{i}')
    ws.cell(r,10,f'=IF(OR(ABS(G{r})>3,ABS(H{r}-I{r})>3),"Check","OK")'); r+=1
widths(ws,[34,8,8,8,12,10,8,10,10,8])

# ---------------- Worked example
ws=wb.create_sheet('Worked_example')
L=['Worked example: Health Care, by hand',
'Last year: Over at 5.1% (index now 5.6%), "laggard trade and has started catching momentum".',
'',
'Check 1, growth. FY28 +27%, FY29 +16%. Two-year CAGR = ((1.27 x 1.16)^0.5) - 1 = 21.4%. NSE100 bottom-up = ((1.123 x 1.115)^0.5) - 1 = 11.9%. Gap +9.5pp, so +.',
'Check 2, valuation. Like for like with the FY16-24 history (March price on that year\'s profit), today\'s price on FY27 profit: 45.6x vs the FY16-24 average 32.1x, 42.1% above its own history. The market (bottom-up NSE100) is 20.7x vs 23.1x, 10.4% below. Gap minus market gap = 42.1 - (-10.4) = +52.5pp, so -. Put another way: health care used to trade at 1.39x the market (32.1/23.1) and now trades at 2.20x (45.6/20.7).',
'Check 3, estimate risk. FY28 +27% vs FY16-24 CAGR 10%: 17pp above its own history, more than the 8pp limit, so -. (NSE200 margin FY28E 24.9% vs FY26 24.5%, +0.4pp, which on its own would pass.)',
'Check 4, macro. A weaker rupee from the crude shock helps exporters, so +.',
'',
'Scores: +, -, -, +. Two for, two against. The growth is real but the market already pays for it: the re-rating that justified last year\'s Over has happened, and the FY28 number asks for close to three times the sector\'s usual growth.',
'Call: Equal, tilt 0, reco weight 5.6% (= index weight). Downgrade from Over. It is the closest call between Equal and Under; we would move to Under if FY28 estimates start coming down.']
for i,t in enumerate(L,1):
    c=ws.cell(i,1,t); c.alignment=WRAP
    if i==1: c.font=Font(bold=True,size=12)
ws.column_dimensions['A'].width=140


# ---------------- Compare with draft v1 (table of 14 Dec morning)
V1=HERE+'/sector-weights_v1_14dec.xlsx'
if os.path.exists(V1):
    w1=openpyxl.load_workbook(V1,data_only=True)
    def grab(sheet,col):
        ws1=w1[sheet]; return {str(ws1.cell(r,1).value).strip():ws1.cell(r,col).value for r in range(7,30) if ws1.cell(r,1).value}
    o_wt=grab('Calls',2); o_st=grab('Calls',9); o_tilt=grab('Calls',10); o_net=grab('Calls',14); o_g=grab('Check1_Growth',4); o_f28=grab('Check1_Growth',2); o_pe=grab('Check2_Valuation',5)
    ws=wb.create_sheet('Compare_v1')
    box(ws,['Compare_v1: what moved between the 14 Dec morning table (draft v1) and the updated table (v3)',
     'Plain English: Sai updated the sheet (index weights, FY27-29 growth, FY16-24 history and P/Es). Left block = draft v1, right block = now. Values in v1 columns are copied from sector-weights_v1_14dec.xlsx.',
     'Result: no stance changed. Some scores moved (ex-OMCs, other financials, discretionary, cement, metals valuation or growth) but each net score stayed on the same side.'],16)
    header(ws,5,['Sector','Index wt v1','Index wt v3','FY28 growth v1 %','FY28 v3 %','CAGR FY27-29 v1 %','CAGR v3 %','P/E gap vs index v1, pp','P/E gap v3, pp','Net score v1','Net score v3','Stance v1','Stance v3','Tilt v1','Tilt v3'])
    explain(ws,6,['','','','','','','','Check 2 column E','','Calls column N','','','','',''],30)
    r=7
    for t in T:
        n=t[0]; label(ws,r,n)
        vals=[o_wt.get(n),f'=Calls!B{CR[n]}',o_f28.get(n),f'=Check1_Growth!B{C1[n]}',o_g.get(n),f'=Check1_Growth!D{C1[n]}',o_pe.get(n),f'=Check2_Valuation!E{C2[n]}',o_net.get(n),f'=Calls!N{CR[n]}',o_st.get(n),f'=Calls!I{CR[n]}',o_tilt.get(n),f'=Calls!J{CR[n]}']
        for j,v in enumerate(vals,2): ws.cell(r,j,v)
        r+=1
    widths(ws,[34]+[9]*14)

wb.move_sheet('Calls',offset=-(len(wb.sheetnames)-2))
wb.save(OUT); print('saved',OUT)
