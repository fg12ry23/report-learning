# Test 03 follow-up (9 Dec 2026), menu item 3b: output prices vs input prices (WPI), next to the RBI margin.
# Run AFTER build-test-03.py: it opens test-03-data.xlsx and adds three sheets (Spread_monthly, Spread_quarterly, Spread_summary).
# Then recalculate (LibreOffice headless) so the charts script can read values:
#   soffice --headless --convert-to xlsx --outdir /tmp/recalc test-03-data.xlsx && cp /tmp/recalc/test-03-data.xlsx .
import csv, os, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
HERE=os.path.dirname(os.path.abspath(__file__)); RAW=HERE+'/raw/'; OUT=HERE+'/test-03-data.xlsx'
B=Font(bold=True); H=PatternFill('solid',fgColor='DDEBF7'); IN=Font(color='0000FF')
NOTE=PatternFill('solid',fgColor='FFF2CC'); BOX=PatternFill('solid',fgColor='F2F2F2'); KEY=PatternFill('solid',fgColor='E2EFDA'); ASSUME=PatternFill('solid',fgColor='FCE4D6')
WRAP=Alignment(wrap_text=True,vertical='top')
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
def fq(m):
    y,mo=int(m[:4]),int(m[5:]); fy=y if mo>=4 else y-1
    return f"{fy}-{(fy+1)%100:02d} Q{(mo-4)%12//3+1}"

wb=openpyxl.load_workbook(OUT)
for s in ('Spread_monthly','Spread_quarterly','Spread_summary'):
    if s in wb.sheetnames: del wb[s]
w=list(csv.DictReader(open(RAW+'wpi_groups_monthly_yoy.csv')))
rbi={r['fq']:r for r in csv.DictReader(open(RAW+'rbi_sectorwise_q.csv')) if r['sector']=='M'}

# ---- Spread_monthly
sm=wb.create_sheet('Spread_monthly')
box(sm,['WHAT THIS SHEET DOES (follow-up 3b)','One row per month, Apr 2013 to Oct 2026: wholesale price inflation for what factories sell (manufactured products) and what they buy (primary articles, fuel and power). Blue = typed from the source in column H.',
 'Input inflation mixes primary articles and fuel using the official basket weights of the base that month comes from (top right). 2011-12 base to Mar 2024; the new 2022-23 base from Apr 2024, its first month with a year-ago figure (its back series starts Apr 2023). Spread = output minus input inflation.',
 'Positive spread: selling prices rising faster than costs, so margins are pushed up. Negative: costs rising faster, margins squeezed. Source: eSankhyiki (MoSPI) WPI indices; growth computed from the index.'],10)
sm['K1']='2011-12 base weight: primary articles'; sm['L1']=22.62; sm['K2']='2011-12 base weight: fuel and power'; sm['L2']=13.15
sm['K3']='2022-23 base weight: primary articles'; sm['L3']=22.7573; sm['K4']='2022-23 base weight: fuel and power'; sm['L4']=14.11433
for c in ('L1','L2','L3','L4'): sm[c].font=IN
sm['K5']='Official basket weights of each base (OEA). Each month uses the weights of its own base (column I).'
explain(sm,6,['Month','Manufactured products, % vs a year ago (output prices)','Primary articles, % vs a year ago','Fuel and power, % vs a year ago','= (primary weight x C + fuel weight x D) / (sum of the two weights), using the weights of this row\'s base: input inflation, %','= B - E: spread, pp','Fiscal quarter this month belongs to','Source','WPI base year'])
header(sm,7,['Month','Output prices (mfg), %','Primary articles, %','Fuel & power, %','Input prices, %','Spread, pp','Fiscal quarter','Source','Base'])
for i,r in enumerate(w):
    rr=8+i; sm.cell(rr,1,r['month'])
    for j,k in ((2,'manufactured_yoy'),(3,'primary_yoy'),(4,'fuel_yoy')):
        if r[k]!='': c=sm.cell(rr,j,float(r[k])); c.font=IN; c.number_format='0.0'
    sm.cell(rr,5,f'=IF(OR(C{rr}="",D{rr}=""),"",IF(I{rr}="2022-23",($L$3*C{rr}+$L$4*D{rr})/($L$3+$L$4),($L$1*C{rr}+$L$2*D{rr})/($L$1+$L$2)))').number_format='0.0'
    sm.cell(rr,6,f'=IF(E{rr}="","",B{rr}-E{rr})').number_format='0.0'
    sm.cell(rr,7,fq(r['month'])); sm.cell(rr,8,r['source']); sm.cell(rr,9,r['base'])
ML=8+len(w)-1
widths(sm,[9,13,12,12,12,10,13,55,8]); sm.freeze_panes='B8'

# ---- Spread_quarterly
qs=sorted({fq(r['month']) for r in w})
sq=wb.create_sheet('Spread_quarterly')
box(sq,['WHAT THIS SHEET DOES','One row per fiscal quarter: the averages of the monthly rows on Spread_monthly, next to the RBI manufacturing margin from the RBI_inputs data (operating profit / sales).',
 'Margin change = margin this quarter minus the same quarter a year earlier, in percentage points (same comparison as the price data, so seasonality cancels).',
 'Q3 FY27 has October only. From Apr 2024 the growth rates come from the new 2022-23 base, with its own weights.'],10)
explain(sq,6,['Fiscal quarter','= average of output inflation in the quarter','= average of input inflation','= B - C: spread, pp','RBI: operating margin of listed manufacturers, % (op. profit / sales)','= E - E four rows up: change vs a year ago, pp','= 1 if spread is -5pp or worse (deep squeeze)','= 1 if spread is +3pp or better (clear tailwind)','= 1 if margin fell vs a year ago'])
header(sq,7,['Quarter','Output prices, %','Input prices, %','Spread, pp','Mfg margin, %','Margin change vs a year ago, pp','Deep squeeze? (spread <= -5)','Tailwind? (spread >= +3)','Margin fell? (1/0)'])
rng=lambda col:f'Spread_monthly!${col}$8:${col}${ML}'
for i,q in enumerate(qs):
    r=8+i; sq.cell(r,1,q)
    sq.cell(r,2,f'=AVERAGEIF({rng("G")},A{r},{rng("B")})').number_format='0.0'
    sq.cell(r,3,f'=IFERROR(AVERAGEIF({rng("G")},A{r},{rng("E")}),"")').number_format='0.0'
    sq.cell(r,4,f'=IF(C{r}="","",B{r}-C{r})').number_format='0.0'
    if q in rbi:
        c=sq.cell(r,5,f'={float(rbi[q]["op_profit"])}/{float(rbi[q]["sales"])}*100'); c.number_format='0.0'
        if i>=4 and qs[i-4] in rbi:
            sq.cell(r,6,f'=E{r}-E{r-4}').number_format='0.0'
            sq.cell(r,9,f'=IF(F{r}<0,1,0)')
    sq.cell(r,7,f'=IF(D{r}="",0,IF(D{r}<=-5,1,0))'); sq.cell(r,8,f'=IF(D{r}="",0,IF(D{r}>=3,1,0))')
QL=8+len(qs)-1
widths(sq,[13,12,12,10,12,14,14,14,12]); sq.freeze_panes='B8'

# ---- Spread_summary
ss=wb.create_sheet('Spread_summary')
box(ss,['WHAT THIS SHEET DOES','Counts what happened to margins when the price spread was deeply negative or clearly positive (quarters with margin data, Jun 2015 to Sep 2026). All formulas.',
 'This is a description of history, not a forecast. It answers: "when prices squeezed or helped manufacturers before, did margins move the way you would expect?"'],8)
explain(ss,5,['Group of quarters','= number of quarters with a margin change','= quarters where margin fell vs a year ago','= quarters where margin rose or held','= average margin change, pp'],50)
header(ss,6,['Group','Quarters','Margin fell','Margin rose/held','Average margin change, pp'])
F=f'Spread_quarterly!$F$8:$F${QL}'; G=f'Spread_quarterly!$G$8:$G${QL}'; Hh=f'Spread_quarterly!$H$8:$H${QL}'; I=f'Spread_quarterly!$I$8:$I${QL}'
grp=[('Deep squeeze (spread -5pp or worse)',G),('Clear tailwind (spread +3pp or better)',Hh)]
for i,(lab,col) in enumerate(grp):
    r=7+i; ss.cell(r,1,lab)
    ss.cell(r,2,f'=COUNTIFS({col},1,{F},"<>")'); ss.cell(r,3,f'=COUNTIFS({col},1,{I},1)'); ss.cell(r,4,f'=B{r}-C{r}')
    ss.cell(r,5,f'=AVERAGEIFS({F},{col},1)').number_format='0.0'
    for j in range(1,6): ss.cell(r,j).fill=KEY
ss.cell(9,1,'All quarters'); ss.cell(9,2,f'=COUNT({F})'); ss.cell(9,3,f'=COUNTIF({I},1)'); ss.cell(9,4,'=B9-C9'); ss.cell(9,5,f'=AVERAGE({F})').number_format='0.0'
ss.cell(11,1,'Where we are now').font=B
lr=[('Spread, Q2 FY27 (Jul-Sep 2026), pp',f'=Spread_quarterly!D{8+qs.index("2026-27 Q2")}'),('Spread, October 2026, pp',f'=Spread_monthly!F{ML}'),
    ('Output price inflation, October 2026, %',f'=Spread_monthly!B{ML}'),('Margin change, Q2 FY27 vs a year ago, pp',f'=Spread_quarterly!F{8+qs.index("2026-27 Q2")}'),
    ('For comparison: spread at the worst of 2022 (Q1 FY23), pp',f'=Spread_quarterly!D{8+qs.index("2022-23 Q1")}')]
for i,(a,f) in enumerate(lr):
    ss.cell(12+i,1,a); ss.cell(12+i,2,f).number_format='0.0'
ss.cell(18,1,'Plain English: in the 2021-23 cost shock, a spread this negative came with margins 2-5pp lower a year on. This time, two quarters in, margins have held (Test 03: companies passed costs on; output prices are rising 9-10%, the fastest since 2022). For FY28 margins to expand, history says the spread has to turn positive, as in FY15-16 and FY21. As of October 2026 it is moving the other way.').alignment=WRAP
ss.merge_cells('A18:E18'); ss.row_dimensions[18].height=75
ss.cell(20,1,'WORKED EXAMPLE (September 2026)').font=B
ss.cell(21,1,'Output prices +9.76% (2022-23 base). Inputs: primary +8.67%, fuel +25.85%. Input = (22.7573 x 8.67 + 14.11433 x 25.85) / 36.87 = 15.2%. Spread = 9.76 - 15.2 = -5.4pp: costs are rising faster than selling prices.').alignment=WRAP
ss.merge_cells('A21:E21'); ss.row_dimensions[21].height=35
widths(ss,[48,12,12,16,22])

# README + Sources notes
rd=wb['README']; r=rd.max_row+2
rd.cell(r,1,'FOLLOW-UP 3b (9 Dec 2026): sheets Spread_monthly, Spread_quarterly, Spread_summary compare what factories charge (WPI manufactured products) with what they pay (WPI primary articles and fuel), next to the RBI margin. Descriptive only.').alignment=WRAP
so=wb['Sources']; r=so.max_row+2
so.cell(r,1,'WPI by group (3b)'); so.cell(r,2,'eSankhyiki (MoSPI) WPI API (api.mospi.gov.in/api/wpi/getWpiRecords), major-group indices. Base 2011-12: Apr 2012 to Apr 2026 (where that series ends). Base 2022-23: Apr 2023 (start of its back series) to Oct 2026, used for growth rates from Apr 2024. Weights: 2011-12 base 22.62 primary / 13.15 fuel; 2022-23 base 22.7573 / 14.11433 (OEA press release, Jun 2026, Annex I); both confirmed by refitting the headline index from its groups. Growth = index / same month a year earlier - 1. Pulled 9 Dec 2026; raw file raw/wpi_groups_monthly_index_esankhyiki.csv.')
wb.save(OUT); print('saved')
