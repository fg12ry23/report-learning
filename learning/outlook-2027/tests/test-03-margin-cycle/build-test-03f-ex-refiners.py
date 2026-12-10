# Test 03 follow-up 3f (10 Dec 2026): does the 3b spread still track margins once refiners are taken out of RBI manufacturing?
# Adds sheet Spread_vs_exRefiners. Recalculate with LibreOffice afterwards.
import csv, os, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
HERE=os.path.dirname(os.path.abspath(__file__)); RAW=HERE+'/raw/'; OUT=HERE+'/test-03-data.xlsx'
B=Font(bold=True); IN=Font(color='0000FF'); NOTE=PatternFill('solid',fgColor='FFF2CC'); BOX=PatternFill('solid',fgColor='F2F2F2'); H=PatternFill('solid',fgColor='DDEBF7'); KEY=PatternFill('solid',fgColor='E2EFDA')
WR=Alignment(wrap_text=True,vertical='top')
wb=openpyxl.load_workbook(OUT)
if 'Spread_vs_exRefiners' in wb.sheetnames: del wb['Spread_vs_exRefiners']
ws=wb.create_sheet('Spread_vs_exRefiners')
pet=list(csv.DictReader(open(RAW+'rbi_industry_petroleum_q.csv')))
m={r['fq']:r for r in csv.DictReader(open(RAW+'rbi_sectorwise_q.csv')) if r['sector']=='M'}
oq={c.value:c.row for c in wb['Spread_quarterly']['A'] if c.value}
box=['WHAT THIS SHEET DOES (follow-up 3f, 10 Dec 2026)',
 'RBI manufacturing includes refiners ("Petroleum Products": ~15-24 private listed companies; government refiners are not in RBI\'s non-government sample). For refiners oil is a product, for everyone else it is a cost, so 3b should fit best on manufacturing WITHOUT refiners.',
 'Step 1: refiners\' operating profit = their sales x their operating margin (RBI industry tables 5A and 5B). Step 2: ex-refiner sales and profit = manufacturing minus refiners. Step 3: ex-refiner margin and its change vs a year ago. Step 4: repeat the 3b hit-rate test and correlation on it.',
 'Manufacturing sales in the industry table match the sector-wise table used in 3b exactly for all 50 quarters (checked). Blue = typed from RBI.']
for i,t in enumerate(box,1):
    c=ws.cell(i,1,t); c.fill=BOX; c.alignment=WR; ws.merge_cells(start_row=i,start_column=1,end_row=i,end_column=14); ws.row_dimensions[i].height=15 if i==1 else 32
ws['A1'].font=Font(bold=True,size=12)
hdr=['Quarter','Mfg sales, Rs cr','Mfg operating profit, Rs cr','Refiners sales, Rs cr','Refiners op. margin, %','Refiners op. profit, Rs cr','Refiners share of mfg sales, %','Ex-refiner sales','Ex-refiner op. profit','Ex-refiner margin, %','Ex-refiner margin change vs a year ago, pp','All-mfg margin change, pp (Spread_quarterly F)','3b spread, pp (Spread_quarterly D)','Ex-refiner margin fell? (1/0)']
how=['RBI fiscal quarter','RBI sector-wise table (as in 3b)','RBI sector-wise table','RBI industry table 5A, Petroleum Products','RBI industry table 5B, operating profits to sales','= D x E / 100','= D / B x 100','= B - D','= C - F','= I / H x 100','= J - J four rows up','link','link','= 1 if K < 0']
for j,(h,x) in enumerate(zip(hdr,how),1):
    c=ws.cell(6,j,'How: '+x); c.fill=NOTE; c.alignment=WR; c.font=Font(italic=True,size=9)
    c=ws.cell(7,j,h); c.font=B; c.fill=H; c.alignment=WR
    ws.column_dimensions[c.column_letter].width=13
ws.row_dimensions[6].height=55; ws.row_dimensions[7].height=60
for i,r in enumerate(pet):
    rr=8+i; q=r['fq']; ws.cell(rr,1,q)
    for col,v in ((2,float(m[q]['sales'])),(3,float(m[q]['op_profit'])),(4,float(r['petro_sales_cr'])),(5,float(r['petro_op_margin_pct']))):
        c=ws.cell(rr,col,v); c.font=IN
    ws.cell(rr,6,f'=D{rr}*E{rr}/100').number_format='#,##0'
    ws.cell(rr,7,f'=D{rr}/B{rr}*100').number_format='0.0'
    ws.cell(rr,8,f'=B{rr}-D{rr}').number_format='#,##0'
    ws.cell(rr,9,f'=C{rr}-F{rr}').number_format='#,##0'
    ws.cell(rr,10,f'=I{rr}/H{rr}*100').number_format='0.00'
    if i>=4:
        ws.cell(rr,11,f'=J{rr}-J{rr-4}').number_format='0.00'
        ws.cell(rr,14,f'=IF(K{rr}<0,1,0)')
    o=oq.get(q)
    if o:
        ws.cell(rr,12,f'=IF(Spread_quarterly!F{o}="","",Spread_quarterly!F{o})').number_format='0.00'
        ws.cell(rr,13,f'=Spread_quarterly!D{o}').number_format='0.0'
L=8+len(pet)-1; s=L+2
K=f'$K$12:$K${L}'; M=f'$M$12:$M${L}'; N=f'$N$12:$N${L}'; Lc=f'$L$12:$L${L}'
ws.cell(s,1,'SUMMARY: same test as 3b, on ex-refiner margins').font=B
for j,h in enumerate(['Group','Quarters','Ex-refiner margin fell','Rose/held','Avg change, pp'],1): c=ws.cell(s+1,j,h); c.font=B; c.fill=H
for k,(lab,cond) in enumerate([('Deep squeeze (3b spread -5pp or worse)','"<=-5"'),('Clear tailwind (3b spread +3pp or better)','">=3"')]):
    r=s+2+k; ws.cell(r,1,lab)
    ws.cell(r,2,f'=COUNTIFS({M},{cond},{K},"<>")'); ws.cell(r,3,f'=COUNTIFS({M},{cond},{N},1)'); ws.cell(r,4,f'=B{r}-C{r}')
    ws.cell(r,5,f'=AVERAGEIFS({K},{M},{cond})').number_format='0.00'
    for j in range(1,6): ws.cell(r,j).fill=KEY
ws.cell(s+5,1,'Correlation: 3b spread vs ex-refiner margin change'); ws.cell(s+5,2,f'=CORREL({M},{K})').number_format='0.00'
ws.cell(s+6,1,'Correlation: 3b spread vs all-manufacturing margin change'); ws.cell(s+6,2,f'=CORREL({M},{Lc})').number_format='0.00'
ws.cell(s+7,1,'Ex-refiner margin, Q2 FY27, %'); ws.cell(s+7,2,f'=J{L}').number_format='0.00'
ws.cell(s+8,1,'Ex-refiner margin, median of all quarters, %'); ws.cell(s+8,2,f'=MEDIAN($J$8:$J${L})').number_format='0.00'
ws.cell(s+10,1,'WORKED EXAMPLE (Q2 FY27): refiners sales 1,85,201 cr x 12.9% = 23,891 cr profit. Manufacturing 16,00,153 cr sales, 2,26,071 cr profit (14.1%). Ex-refiners: (2,26,071 - 23,891) / (16,00,153 - 1,85,201) = 2,02,180 / 14,14,952 = 14.3%.').alignment=WR
ws.merge_cells(start_row=s+10,start_column=1,end_row=s+10,end_column=10); ws.row_dimensions[s+10].height=35
ws.cell(s+11,1,'LIMITS: refiners\' margin is published to one decimal, so their profit is approximate (error under 0.01pp on the ex-refiner margin). The refiner group is small (15-24 companies) and changes each quarter.').alignment=WR
ws.merge_cells(start_row=s+11,start_column=1,end_row=s+11,end_column=10); ws.row_dimensions[s+11].height=30
ws.column_dimensions['A'].width=44; ws.freeze_panes='B8'
rd=wb['README']; r=rd.max_row+2
rd.cell(r,1,'FOLLOW-UP 3f (10 Dec 2026): sheet Spread_vs_exRefiners repeats the 3b test on manufacturing margins without refiners (RBI Petroleum Products line removed).').alignment=WR
so=wb['Sources']; r=so.max_row+2
so.cell(r,1,'RBI refiners (3f)'); so.cell(r,2,'RBI DBIE, Performance of Listed Non-Government Non-Financial Companies according to Industry (quarterly), Petroleum Products row: sales (Table 5A) and operating profits to sales (Table 5B), Q1 FY15 to Q2 FY27, pulled 10 Dec 2026 through the browser on Sai\'s computer; raw/rbi_industry_petroleum_q.csv.')
wb.save(OUT); print('saved')
