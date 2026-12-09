# Test 03 follow-up 3c (9 Dec 2026): is the "margins at the 12-year median" finding true beyond manufacturing?
# Adds sheet All_companies: RBI listed non-financial companies, Manufacturing + Services (non-IT) + IT, and their sum.
# Run AFTER build-test-03.py and build-test-03b-spread.py, then recalculate with LibreOffice:
#   soffice --headless --convert-to xlsx --outdir /tmp/recalc test-03-data.xlsx && cp /tmp/recalc/test-03-data.xlsx .
import csv, os, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
HERE=os.path.dirname(os.path.abspath(__file__)); RAW=HERE+'/raw/'; OUT=HERE+'/test-03-data.xlsx'
B=Font(bold=True); H=PatternFill('solid',fgColor='DDEBF7'); IN=Font(color='0000FF')
NOTE=PatternFill('solid',fgColor='FFF2CC'); BOX=PatternFill('solid',fgColor='F2F2F2'); KEY=PatternFill('solid',fgColor='E2EFDA')
WRAP=Alignment(wrap_text=True,vertical='top')
def box(ws,lines,w=13):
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

wb=openpyxl.load_workbook(OUT)
if 'All_companies' in wb.sheetnames: del wb['All_companies']
ex={(r['fq'],r['sector']):r for r in csv.DictReader(open(RAW+'rbi_sectorwise_q.csv'))}
S={r['fq']:r for r in csv.DictReader(open(RAW+'rbi_services_nonit_q.csv'))}
QS=sorted(S)

ws=wb.create_sheet('All_companies')
box(ws,['WHAT THIS SHEET DOES (follow-up 3c)',
 'Test 03 used only manufacturing. RBI publishes the same quarterly data for three groups of listed non-government non-financial companies: Manufacturing (~1,850 cos), Services other than IT (~1,000 cos; telecom, retail, hotels, transport, real estate, construction...) and IT (~210 cos). There is no "all companies" column, so we add the three up.',
 'For each group and for the total: operating margin = operating profit / sales. Then: is the latest quarter above or below its own median since 2014-15? Blue = typed from RBI. Black = formula.',
 'Caution: the company sample changes each quarter (services went from ~450 to ~1,000 companies), so levels across years are not like-for-like. The services share of total sales rose from ~10% to ~16%, and services have higher margins, so this mix shift alone lifts the total margin a little over time.'])
explain(ws,6,['Fiscal quarter','Manufacturing sales, Rs crore','Manufacturing operating profit','Services (non-IT) sales','Services (non-IT) operating profit','IT sales','IT operating profit',
 '= C / B x 100: manufacturing margin, %','= E / D x 100: services (non-IT) margin, %','= G / F x 100: IT margin, %','= (C+E+G) / (B+D+F) x 100: all companies margin, %','= (C+E) / (B+D) x 100: all non-IT margin, %','= D / (B+D+F) x 100: services share of total sales, %'],h=90)
header(ws,7,['Quarter','Mfg sales','Mfg op profit','Services sales','Services op profit','IT sales','IT op profit','Mfg margin %','Services margin %','IT margin %','ALL margin %','Non-IT margin %','Services share of sales %'])
for i,q in enumerate(QS):
    r=8+i; ws.cell(r,1,q)
    vals=[ex[(q,'M')]['sales'],ex[(q,'M')]['op_profit'],S[q]['sales'],S[q]['op_profit'],ex[(q,'I')]['sales'],ex[(q,'I')]['op_profit']]
    for j,v in enumerate(vals,2): c=ws.cell(r,j,float(v)); c.font=IN; c.number_format='#,##0'
    for j,f in ((8,f'=C{r}/B{r}*100'),(9,f'=E{r}/D{r}*100'),(10,f'=G{r}/F{r}*100'),(11,f'=(C{r}+E{r}+G{r})/(B{r}+D{r}+F{r})*100'),(12,f'=(C{r}+E{r})/(B{r}+D{r})*100'),(13,f'=D{r}/(B{r}+D{r}+F{r})*100')):
        ws.cell(r,j,f).number_format='0.0'
LR=8+len(QS)-1
# summary block
s=LR+2; ws.cell(s,1,'SUMMARY (2014-15 Q1 to 2026-27 Q2, 50 quarters)').font=B
header(ws,s+1,['Measure','','','','','','','Mfg','Services','IT','ALL','Non-IT','Svc share'])
rows=[('Median, all 50 quarters','MEDIAN({c}8:{c}%d)'%LR),
      ('Latest quarter (2026-27 Q2)','{c}%d'%LR),
      ('Latest minus median, pp','{c}%d-MEDIAN({c}8:{c}%d)'%(LR,LR)),
      ('Share of quarters with a LOWER margin than latest (0 = record low, 1 = record high)','COUNTIF({c}8:{c}%d,"<"&{c}%d)/COUNT({c}8:{c}%d)'%(LR,LR,LR)),
      ('Median FY15-FY19 (pre-Covid)','MEDIAN({c}8:{c}27)'),
      ('Median FY22-FY26 (post-Covid)','MEDIAN({c}36:{c}55)')]
for k,(lab,f) in enumerate(rows):
    rr=s+2+k; ws.cell(rr,1,lab).alignment=WRAP; ws.merge_cells(start_row=rr,start_column=1,end_row=rr,end_column=7)
    for j,c in zip(range(8,14),'HIJKLM'):
        x=ws.cell(rr,j,'='+f.format(c=c)); x.number_format='0.00' if 'Share of' in lab else '0.0'
        if k==2: x.fill=KEY
p=s+9
ws.cell(p,1,'Plain English: across ALL listed non-financial companies the operating margin (15.7% in Q2 FY27) sits at its 12-year median (15.9%), just as manufacturing does (14.1% vs 14.2%). Services ex-IT are a bit below their median after a weak Q2 (18.5% vs 19.6%); IT is the one group clearly below its own history (22.8% vs 24.8%), but IT margins have been stuck at 21-23% since FY23, so that is not new. Conclusion of Test 03 holds for the broad market: margins are normal, not depressed, so there is no big "margin recovery" cushion for FY28.').alignment=WRAP
ws.merge_cells(start_row=p,start_column=1,end_row=p,end_column=13); ws.row_dimensions[p].height=75
w=p+2; ws.cell(w,1,'WORKED EXAMPLE (2026-27 Q2)').font=B
ws.cell(w+1,1,'Sales: manufacturing 16,00,153 + services 3,36,942 + IT 2,11,898 = 21,48,993 crore. Operating profit: 2,26,071 + 62,443 + 48,211 = 3,36,725 crore. All-companies margin = 3,36,725 / 21,48,993 = 15.7%. Median of the 50 quarters = 15.9%, so the latest quarter is 0.2pp below its median: normal.').alignment=WRAP
ws.merge_cells(start_row=w+1,start_column=1,end_row=w+1,end_column=13); ws.row_dimensions[w+1].height=45
for i,x in enumerate([10,11,11,11,11,10,10,9,9,9,9,9,10]): ws.column_dimensions[chr(65+i)].width=x
ws.freeze_panes='B8'

rd=wb['README']; r=rd.max_row+2
rd.cell(r,1,'FOLLOW-UP 3c (9 Dec 2026): sheet All_companies adds RBI Services (non-IT) and IT to manufacturing, and sums them to all listed non-financial companies, to check whether "margins are at the 12-year median" holds for the whole market. Assumption: the sum of the three RBI groups = all listed non-government non-financial companies (RBI publishes no total column).').alignment=WRAP
so=wb['Sources']; r=so.max_row+2
so.cell(r,1,'RBI sector-wise (3c)'); so.cell(r,2,'RBI DBIE, quarterly report "2. Performance of Listed Non-Government Non-Financial Companies - Sector - wise" (Table 2A), one run per half-year 2014-15:Q2 to 2026-27:Q2; each run shows year-ago, previous and selected quarter for Manufacturing, Services (Non-IT), IT. Where a quarter appears in two runs the values were identical. Manufacturing and IT re-pulled and matched raw/rbi_sectorwise_q.csv exactly (50 quarters x 2). Services in raw/rbi_services_nonit_q.csv. Pulled 9 Dec 2026.')
wb.save(OUT); print('saved')
