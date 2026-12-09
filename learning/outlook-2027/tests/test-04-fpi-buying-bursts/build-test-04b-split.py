# Test 04 follow-up (9 Dec 2026): split each burst into secondary (stock exchange) and primary (IPOs, QIPs, others).
# Run AFTER build-test-04.py: it opens test-04-data.xlsx and adds two sheets (Split_data, Split_bursts).
# Then recalculate (LibreOffice headless) so the charts script can read values.
import csv, os, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L
HERE=os.path.dirname(os.path.abspath(__file__)); RAW=HERE+'/raw/'; OUT=HERE+'/test-04-data.xlsx'
B=Font(bold=True); H=PatternFill('solid',fgColor='DDEBF7'); IN=Font(color='0000FF')
NOTE=PatternFill('solid',fgColor='FFF2CC'); BOX=PatternFill('solid',fgColor='F2F2F2'); KEY=PatternFill('solid',fgColor='E2EFDA')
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

sp={r['month']:r for r in csv.DictReader(open(RAW+'nsdl_split_monthly.csv'))}
ms=[m for m in sorted(sp) if m<='2026-11']           # Dec 2009 (first month NSDL shows the split) to Nov 2026
wb=openpyxl.load_workbook(OUT)
for n in ('Split_data','Split_bursts'):
    if n in wb.sheetnames: del wb[n]
MD="Monthly_data!$A$8:$A$400"
look=lambda col,r:f'INDEX(Monthly_data!${col}$8:${col}$400,MATCH($A{r},{MD},0))'

# ---------- Split_data ----------
sd=wb.create_sheet('Split_data',index=wb.sheetnames.index('Worked_example'))
box(sd,['WHAT THIS SHEET DOES',
 'NSDL splits foreign (FPI) equity buying into two routes. SECONDARY = shares bought and sold on the stock exchange (demand for the market). PRIMARY & OTHERS = new shares from IPOs, QIPs, preferential allotments, plus other off-market deals (supply being absorbed).',
 'One row per month, Dec 2009 (first month NSDL shows the split) to Nov 2026. Blue = typed from NSDL daily archive (summed by month). Black = formula. Column F checks that the two parts add up to the monthly total used in the rest of Test 04.',
 'Columns L-P re-run the burst test on secondary buying alone.'],17)
R0=7
explain(sd,R0-1,['Month','Secondary (stock exchange) net buying, Rs crore: sum of NSDL daily rows','Primary & others net buying, Rs crore','= B + C','= total from Monthly_data col B (NSDL monthly report)','= D - E, shown as 0 when within Rs 5 crore (NSDL rounds the monthly report to whole crore). Should be 0',
 '= rupee per US$ from Monthly_data col C','= B x 10 / G: secondary, US$ m','= C x 10 / G: primary, US$ m','= C / D when the month is net buying: share of the buying that was primary',
 '= usual swing of TOTAL flows from Monthly_data col G (same yardstick as Test 04)','= H / K: secondary buying in multiples of the usual swing','= sum of H over the previous 6 months',
 '= standard deviation of H over the previous 36 months (usual swing of secondary flows alone)','= H / N','= 1 if O > 2 and M < 0 (a burst on secondary flows alone)','= sum of H over the next 12 months'],120)
header(sd,R0,['Month','Secondary, Rs cr','Primary & others, Rs cr','Total, Rs cr','NSDL monthly total, Rs cr','Check','INR per US$','Secondary, US$ m','Primary, US$ m','Primary share of buying',
 'Usual swing (total), US$ m','Secondary vs usual swing (x)','Prior 6m secondary, US$ m','Usual swing (secondary only), US$ m','Secondary vs own swing (x)','Secondary-only burst? (1/0)','Next 12m secondary, US$ m'])
F=R0+1; RL=F+len(ms)-1; ROW={}
for i,m in enumerate(ms):
    r=F+i; ROW[m]=r; sd.cell(r,1,m)
    sd.cell(r,2,float(sp[m]['se_net_inr_cr'])).font=IN
    sd.cell(r,3,float(sp[m]['primary_net_inr_cr'])).font=IN
    sd.cell(r,4,f'=B{r}+C{r}'); sd.cell(r,5,'='+look('B',r)); sd.cell(r,6,f'=IF(ABS(D{r}-E{r})<5,0,D{r}-E{r})')
    sd.cell(r,7,'='+look('C',r)); sd.cell(r,8,f'=B{r}*10/G{r}'); sd.cell(r,9,f'=C{r}*10/G{r}')
    sd.cell(r,10,f'=IF(D{r}>0,C{r}/D{r},"")'); sd.cell(r,11,'='+look('G',r)); sd.cell(r,12,f'=H{r}/K{r}')
    sd.cell(r,13,f'=SUM(H{r-6}:H{r-1})' if i>=6 else '')
    sd.cell(r,14,f'=STDEV(H{r-36}:H{r-1})' if i>=36 else '')
    sd.cell(r,15,f'=H{r}/N{r}' if i>=36 else '')
    sd.cell(r,16,f'=IF(AND(O{r}>2,M{r}<0),1,0)' if i>=36 else '')
    sd.cell(r,17,f'=SUM(H{r+1}:H{r+12})' if i+12<len(ms) else '')
    for j,fmt in [(4,'#,##0'),(5,'#,##0'),(6,'0'),(7,'0.00'),(8,'#,##0'),(9,'#,##0'),(10,'0%'),(11,'#,##0'),(12,'0.0'),(13,'#,##0'),(14,'#,##0'),(15,'0.0'),(17,'#,##0')]:
        sd.cell(r,j).number_format=fmt
    if m=='2026-11':
        for j in range(1,18): sd.cell(r,j).fill=KEY
for i in range(1,18): sd.column_dimensions[L(i)].width=12
sd.freeze_panes=f'B{F}'

# ---------- Split_bursts ----------
bs=wb.create_sheet('Split_bursts',index=wb.sheetnames.index('Worked_example'))
box(bs,['WHAT THIS SHEET DOES',
 'For each burst found in Test 04: how much was secondary (exchange) buying and how much was primary (new issues). Then: is it still a burst on secondary buying alone, and did secondary buying continue over the next 12 months?',
 '"Still a burst" uses the same yardstick as Test 04: secondary buying above 2x the usual swing of total flows, after 6 months of net selling. May 2009 has no split (NSDL starts it in Dec 2009).'],12)
explain(bs,5,['Burst month','= total flow, US$ m (Monthly_data F)','= secondary, US$ m (Split_data H)','= primary, US$ m (Split_data I)','= primary / total',
 '= secondary / usual swing of total flows (Split_data L)','= Yes if col F > 2 and the 6 months before were net selling','= next 12m TOTAL flows (Test 04 result)','= next 12m SECONDARY flows (Split_data Q)',
 '= Nifty minus EM, next 12m, pp (Test 04)','What the primary money was (context, from news reports)'],100)
header(bs,6,['Month','Total, US$ m','Secondary, US$ m','Primary, US$ m','Primary share','Secondary vs usual swing (x)','Still a burst on secondary alone?','Next 12m total flows, US$ m','Next 12m secondary flows, US$ m','Nifty - EM next 12m, pp','Context'])
bursts=['2009-05','2012-02','2016-03','2017-03','2019-03','2020-08','2026-11']
ctx={'2009-05':'No split available (before Dec 2009).',
 '2012-02':'Almost all secondary.','2016-03':'Almost all secondary. Just under 2x (1.97x): borderline.',
 '2017-03':'Almost all secondary. But the next 12 months were net SELLING on the exchange; only primary buying kept the total positive.',
 '2019-03':'Primary was negative (net selling via off-market deals/open offers), so secondary buying was bigger than the total. Next 12m: exchange selling again.',
 '2020-08':'61% primary: the big bank QIPs of Aug 2020 (e.g. ICICI Bank, Axis Bank). On the exchange alone it was a normal month (1.0x). This was the IPO/QIP-rush case.',
 '2026-11':'93% secondary. Primary ($1.1bn) is below the usual share. This is exchange buying.'}
B0=7
for i,m in enumerate(bursts):
    r=B0+i; bs.cell(r,1,m)
    mdr=f'MATCH("{m}",Monthly_data!$A$8:$A$400,0)'
    bs.cell(r,2,f'=INDEX(Monthly_data!$F$8:$F$400,{mdr})')
    if m in ROW:
        s=ROW[m]
        bs.cell(r,3,f'=Split_data!H{s}'); bs.cell(r,4,f'=Split_data!I{s}'); bs.cell(r,5,f'=D{r}/B{r}'); bs.cell(r,6,f'=Split_data!L{s}')
        bs.cell(r,7,f'=IF(AND(F{r}>2,Split_data!M{s}<0),"Yes","No")')
        if m!='2026-11': bs.cell(r,9,f'=Split_data!Q{s}')
        else: bs.cell(r,9,'not yet')
    else:
        for j in (3,4,5,6,7,9): bs.cell(r,j,'n/a')
    if m!='2026-11':
        bs.cell(r,8,f'=INDEX(Monthly_data!$L$8:$L$400,{mdr})'); bs.cell(r,10,f'=INDEX(Monthly_data!$W$8:$W$400,{mdr})')
    else: bs.cell(r,8,'not yet'); bs.cell(r,10,'not yet')
    bs.cell(r,11,ctx[m]).alignment=WRAP; bs.row_dimensions[r].height=45
    for j,fmt in [(2,'#,##0'),(3,'#,##0'),(4,'#,##0'),(5,'0%'),(6,'0.0'),(8,'#,##0'),(9,'#,##0'),(10,'0.0')]: bs.cell(r,j).number_format=fmt
    if m=='2026-11':
        for j in range(1,12): bs.cell(r,j).fill=KEY
# summary block
s0=B0+len(bursts)+2
bs.cell(s0,1,'SUMMARY: past bursts with a split (2012, 2016, 2017, 2019, 2020) vs an ordinary 12 months').font=B
header(bs,s0+1,['Measure','Value','How'])
r1,r2=ROW['2009-12'],ROW['2025-11']
summ=[('Typical primary share of a net-buying month (median, Dec 2009-Nov 2026)',f'=MEDIAN(Split_data!J{F}:J{RL})','0%','Median of Split_data col J'),
 ('Primary share in Nov 2026','=E13','0%','Split_bursts row 13'),
 ('Past bursts that stay bursts on secondary alone',f'=COUNTIF(G8:G12,"Yes")&" of 5"','@','2020 drops out; 2016 is borderline (1.97x)'),
 ('Next 12m SECONDARY flows after past bursts: median, US$ m','=MEDIAN(I8:I12)','#,##0','Rows 8-12'),
 ('... positive in',f'=COUNTIF(I8:I12,">0")&" of 5"','@',''),
 ('Next 12m SECONDARY flows, ordinary month: median, US$ m',f'=MEDIAN(Split_data!Q{r1}:Q{r2})','#,##0','All months Dec 2009-Nov 2025'),
 ('... positive in (share of months)',f'=COUNTIF(Split_data!Q{r1}:Q{r2},">0")/COUNT(Split_data!Q{r1}:Q{r2})','0%',''),
 ('Next 12m TOTAL flows after the same 5 bursts: positive in',f'=COUNTIF(H8:H12,">0")&" of 5"','@','Test 04 headline: primary buying is what kept 2017 and 2019 positive')]
for i,(a,v,fmt,h) in enumerate(summ):
    r=s0+2+i; bs.cell(r,1,a).alignment=WRAP; c=bs.cell(r,2,v); c.number_format=fmt; c.fill=KEY; bs.cell(r,3,h)
# worked example
w0=s0+2+len(summ)+2
bs.cell(w0,1,'WORKED EXAMPLE: Nov 2026, by hand').font=B
header(bs,w0+1,['Step','Number','How'])
n=ROW['2026-11']
we=[('1. Exchange (secondary) buying, Rs crore',f'=Split_data!B{n}','Sum of 19 trading days, NSDL "Stock Exchange" rows'),
 ('2. Primary & others, Rs crore',f'=Split_data!C{n}','Sum of NSDL "Primary market & others" rows'),
 ('3. Total, Rs crore (matches the monthly report?)',f'=Split_data!D{n}',f'NSDL monthly report says 156,489. Check = Split_data!F{n}'),
 ('4. Primary share',f'=Split_data!J{n}','Step 2 / step 3'),
 ('5. Secondary in US$ m',f'=Split_data!H{n}','Step 1 x 10 / rupee rate'),
 ('6. Usual swing of total flows, US$ m',f'=Split_data!K{n}','Same yardstick as Test 04'),
 ('7. Secondary vs usual swing (x)',f'=Split_data!L{n}','Step 5 / step 6. Above 2 = still a burst'),
 ('8. Secondary flows in the 6 months before, US$ m',f'=Split_data!M{n}','May-Oct 2026: heavier selling than the total showed (primary was hiding some of it)')]
for i,(a,v,h) in enumerate(we):
    r=w0+2+i; bs.cell(r,1,a); c=bs.cell(r,2,v); c.number_format='0%' if a.startswith('4') else '#,##0.0'; bs.cell(r,3,h)
for i,wd in enumerate([44,12,12,12,10,12,12,13,13,11,70],1): bs.column_dimensions[L(i)].width=wd

# README + Sources additions
rd=wb['README']; r=rd.max_row+2
for t,b in [('FOLLOW-UP (9 Dec 2026): PRIMARY vs SECONDARY',1),
 ('Sai asked whether the bursts were real exchange buying or an IPO/QIP rush. Two sheets were added: Split_data (monthly split from NSDL daily archive, Dec 2009-Nov 2026) and Split_bursts (each burst split, re-tested, with a summary and a worked example).',0),
 ('h) Secondary = NSDL "Stock Exchange" route. Primary = "Primary market & others" (IPOs, QIPs, preferential allotments and other off-market deals). A big block deal on the exchange counts as secondary.',0),
 ('i) "Still a burst on secondary alone" uses the same yardstick as Test 04 (2x the usual swing of total flows, after 6 months of net selling). Split_data col P also tests secondary against its own swing: same answer for every burst.',0)]:
    c=rd.cell(r,1,t); c.alignment=WRAP
    if b: c.font=Font(bold=True,size=11)
    r+=1
so=wb['Sources']; r=so.max_row+1
so.cell(r,1,'NSDL split'); c=so.cell(r,2,'FPI Monitor > Archive (daily trends in FPI investments), fpi.nsdl.co.in/web/Reports/Archive.aspx. Querying a month-end date returns every trading day of that month with Equity split into "Stock Exchange" and "Primary market & others". Summed by month. Split exists from Dec 2009. Pulled 9 Dec 2026 via the desktop browser. Sums match the monthly report exactly for every month.'); c.alignment=WRAP
wb.save(OUT); print('saved', len(ms), 'months')
