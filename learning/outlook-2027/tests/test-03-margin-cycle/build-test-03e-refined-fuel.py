# Test 03 follow-up 3e (10 Dec 2026): same as 3b but refined fuel (WPI 'Mineral oils') moved from input to output.
# Old 3b sheets are left untouched; this adds Spread3e_monthly, Spread3e_quarterly, Spread3e_summary. Recalculate with LibreOffice afterwards.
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
for s in ('Spread3e_monthly','Spread3e_quarterly','Spread3e_summary'):
    if s in wb.sheetnames: del wb[s]
g={r['month']:r for r in csv.DictReader(open(RAW+'wpi_groups_monthly_yoy.csv'))}
fu=list(csv.DictReader(open(RAW+'wpi_fuel_subgroups_monthly_esankhyiki.csv')))
idx={(r['base'],r['month']):r for r in fu}
def prev(m): return f"{int(m[:4])-1}{m[4:]}"
def yoy(base,m,k):
    a=idx.get((base,m)); b=idx.get((base,prev(m)))
    if not a or not b or a[k]=='' or b[k]=='': return None
    return round((float(a[k])/float(b[k])-1)*100,2)
months=sorted(g)
sm=wb.create_sheet('Spread3e_monthly')
box(sm,['WHAT THIS SHEET DOES (follow-up 3e, 10 Dec 2026): 3b redone with refined fuel counted as OUTPUT',
 'Same as Spread_monthly (3b, kept unchanged) except for one change. WPI "Fuel & power" has sub-groups: Coal, Mineral oils (refinery products: petrol, diesel, LPG, ATF, naphtha, etc.) and Electricity; in the 2022-23 base also "Crude petroleum & natural gas".',
 'Refiners are manufacturers, so here Output = manufactured products + Mineral oils, and Input = primary articles + coal + electricity (+ crude petroleum & natural gas in the 2022-23 base; in the 2011-12 base crude sits inside primary articles). Crude stays an input in both bases.',
 'Weights (top right) are official WPI basket weights of each base. Same splice as 3b: 2011-12 base to Mar 2024, 2022-23 base from Apr 2024. Growth rates are weighted the same way as in 3b, so the only difference from 3b is where refined fuel sits.'],12)
W=[('2011-12','manufactured',64.23),('2011-12','mineral oils',7.95),('2011-12','primary',22.62),('2011-12','coal',2.138),('2011-12','electricity',3.064),('2011-12','crude & NG (inside primary)',0),
   ('2022-23','manufactured',63.12837),('2022-23','mineral oils',8.19208),('2022-23','primary',22.7573),('2022-23','coal & lignite',0.74136),('2022-23','electricity',4.46349),('2022-23','crude & NG',0.7174)]
for i,(b,n,v) in enumerate(W):
    sm.cell(1+i,14,f'{b} weight: {n}'); c=sm.cell(1+i,15,v); c.font=IN
sm.cell(13,14,'2022-23 group weights: PIB release PRID 2272872 (crude = fuel 14.11433 minus the other three). 2011-12: OEA basket; a refit of the fuel index from its sub-groups gives 2.141 / 7.947 / 3.062, matching.').alignment=WRAP
explain(sm,6,['Month','WPI manufactured, % y/y','WPI mineral oils, % y/y','WPI primary articles, % y/y','WPI coal, % y/y','WPI electricity, % y/y','WPI crude petroleum & natural gas, % y/y (2022-23 base only)',
 '= (mfg weight x B + mineral oils weight x C) / (sum): output inflation','= (primary w x D + coal w x E + electricity w x F + crude w x G) / (sum of weights used): input inflation','= H - I: spread (3e), pp','3b spread for the same month (Spread_monthly F), pp','Fiscal quarter','Base'],95)
header(sm,7,['Month','Mfg, %','Mineral oils, %','Primary, %','Coal, %','Electricity, %','Crude & NG, %','Output (3e), %','Input (3e), %','Spread 3e, pp','Spread 3b, pp','Fiscal quarter','Base'])
old_rows={r:8+i for i,r in enumerate(months)}
for i,m in enumerate(months):
    rr=8+i; base=g[m]['base']; sm.cell(rr,1,m); sm.cell(rr,13,base)
    vals=[float(g[m]['manufactured_yoy']),yoy(base,m,'mineral_oils'),float(g[m]['primary_yoy']),yoy(base,m,'coal'),yoy(base,m,'electricity'),yoy(base,m,'crude_ng') if base=='2022-23' else None]
    for j,v in enumerate(vals,2):
        if v is not None: c=sm.cell(rr,j,v); c.font=IN; c.number_format='0.0'
    o=0 if base=='2011-12' else 6   # weight row offset
    w=lambda k:f'$O${1+o+k}'
    sm.cell(rr,8,f'=({w(0)}*B{rr}+{w(1)}*C{rr})/({w(0)}+{w(1)})').number_format='0.0'
    if base=='2011-12': sm.cell(rr,9,f'=({w(2)}*D{rr}+{w(3)}*E{rr}+{w(4)}*F{rr})/({w(2)}+{w(3)}+{w(4)})').number_format='0.0'
    else: sm.cell(rr,9,f'=({w(2)}*D{rr}+{w(3)}*E{rr}+{w(4)}*F{rr}+{w(5)}*G{rr})/({w(2)}+{w(3)}+{w(4)}+{w(5)})').number_format='0.0'
    sm.cell(rr,10,f'=H{rr}-I{rr}').number_format='0.0'
    sm.cell(rr,11,f'=Spread_monthly!F{old_rows[m]}').number_format='0.0'
    sm.cell(rr,12,fq(m))
ML=8+len(months)-1
widths(sm,[9,9,10,9,9,10,10,11,11,10,10,13,8]); sm.column_dimensions['N'].width=40; sm.freeze_panes='B8'
# quarterly
qs=sorted({fq(m) for m in months})
oq={sq_r[0].value:sq_r[0].row for sq_r in wb['Spread_quarterly'].iter_rows(min_row=8,max_col=1)}
sq=wb.create_sheet('Spread3e_quarterly')
box(sq,['WHAT THIS SHEET DOES','One row per fiscal quarter: averages of Spread3e_monthly, next to the 3b spread and the RBI manufacturing margin change (both read from Spread_quarterly, unchanged).',
 'Same thresholds as 3b: deep squeeze = spread -5pp or worse; clear tailwind = +3pp or better.'],10)
rng=lambda col:f'Spread3e_monthly!${col}$8:${col}${ML}'
explain(sq,6,['Fiscal quarter','= average output inflation (3e)','= average input inflation (3e)','= B - C: spread 3e, pp','3b spread (Spread_quarterly D), pp','RBI margin change vs a year ago (Spread_quarterly F), pp','= 1 if spread 3e <= -5','= 1 if spread 3e >= +3','= 1 if margin fell'],80)
header(sq,7,['Quarter','Output 3e, %','Input 3e, %','Spread 3e, pp','Spread 3b, pp','Margin change, pp','Deep squeeze? (3e)','Tailwind? (3e)','Margin fell? (1/0)'])
for i,q in enumerate(qs):
    r=8+i; o=oq[q]; sq.cell(r,1,q)
    sq.cell(r,2,f'=AVERAGEIF({rng("L")},A{r},{rng("H")})').number_format='0.0'
    sq.cell(r,3,f'=AVERAGEIF({rng("L")},A{r},{rng("I")})').number_format='0.0'
    sq.cell(r,4,f'=B{r}-C{r}').number_format='0.0'
    sq.cell(r,5,f'=Spread_quarterly!D{o}').number_format='0.0'
    sq.cell(r,6,f'=IF(Spread_quarterly!F{o}="","",Spread_quarterly!F{o})').number_format='0.0'
    sq.cell(r,7,f'=IF(D{r}<=-5,1,0)'); sq.cell(r,8,f'=IF(D{r}>=3,1,0)'); sq.cell(r,9,f'=IF(F{r}="","",IF(F{r}<0,1,0))')
QL=8+len(qs)-1
widths(sq,[13,11,11,10,10,12,13,12,12]); sq.freeze_panes='B8'
# summary
ss=wb.create_sheet('Spread3e_summary')
box(ss,['WHAT THIS SHEET DOES','Side by side: the 3b hit-rate test (from Spread_summary, unchanged) and the same test on the 3e spread. If refined fuel was distorting 3b, the 3e version should match margins better or worse; this shows which.',
 'Descriptive only; quarters with margin data, Jun 2015 to Sep 2026.'],8)
explain(ss,5,['Group of quarters','= quarters with a margin change','= of which margin fell','= of which margin rose or held','= average margin change, pp'],50)
header(ss,6,['Group','Quarters','Margin fell','Margin rose/held','Average margin change, pp'])
F=f'Spread3e_quarterly!$F$8:$F${QL}'; G=f'Spread3e_quarterly!$G$8:$G${QL}'; Hh=f'Spread3e_quarterly!$H$8:$H${QL}'; I=f'Spread3e_quarterly!$I$8:$I${QL}'
for i,(lab,col) in enumerate([('3e: deep squeeze (spread -5pp or worse)',G),('3e: clear tailwind (spread +3pp or better)',Hh)]):
    r=7+i; ss.cell(r,1,lab)
    ss.cell(r,2,f'=COUNTIFS({col},1,{F},"<>")'); ss.cell(r,3,f'=COUNTIFS({col},1,{I},1)'); ss.cell(r,4,f'=B{r}-C{r}')
    ss.cell(r,5,f'=IFERROR(AVERAGEIFS({F},{col},1),"")').number_format='0.0'
    for j in range(1,6): ss.cell(r,j).fill=KEY
for i,(lab,src) in enumerate([('3b (old, for comparison): deep squeeze',7),('3b (old, for comparison): clear tailwind',8)]):
    r=9+i; ss.cell(r,1,lab)
    for j,L in enumerate('BCDE',2): c=ss.cell(r,j,f'=Spread_summary!{L}{src}'); c.number_format='0.0' if L=='E' else 'General'
ss.cell(12,1,'Correlation of spread with margin change (quarters with both)').font=B
ss.cell(13,1,'3e spread vs margin change'); ss.cell(13,2,f'=CORREL(Spread3e_quarterly!$D$8:$D${QL-3},Spread3e_quarterly!$F$8:$F${QL-3})').number_format='0.00'
ss.cell(14,1,'3b spread vs margin change'); ss.cell(14,2,f'=CORREL(Spread3e_quarterly!$E$8:$E${QL-3},Spread3e_quarterly!$F$8:$F${QL-3})').number_format='0.00'
ss.cell(16,1,'Where we are now').font=B
q2=8+qs.index('2026-27 Q2'); q1=8+qs.index('2026-27 Q1'); w22=8+qs.index('2022-23 Q1')
for i,(a,f) in enumerate([('Spread 3e, Q1 FY27, pp',f'=Spread3e_quarterly!D{q1}'),('Spread 3e, Q2 FY27, pp',f'=Spread3e_quarterly!D{q2}'),('Spread 3e, October 2026, pp',f'=Spread3e_monthly!J{ML}'),
    ('Spread 3b, October 2026, pp',f'=Spread3e_monthly!K{ML}'),('Spread 3e at the worst of 2022 (Q1 FY23), pp',f'=Spread3e_quarterly!D{w22}')]):
    ss.cell(17+i,1,a); ss.cell(17+i,2,f).number_format='0.0'
ss.cell(23,1,'WORKED EXAMPLE (October 2026, 2022-23 base)').font=B
ss.cell(24,1,'Output = (63.128 x mfg 9.54% + 8.192 x mineral oils y/y) / 71.32. Input = (22.757 x primary 9.24% + 0.741 x coal + 4.463 x electricity + 0.717 x crude & NG) / 28.68. Spread = output - input. The y/y figures are in row '+str(ML)+' of Spread3e_monthly.').alignment=WRAP
ss.merge_cells('A24:E24'); ss.row_dimensions[24].height=45
widths(ss,[50,12,12,16,22])
rd=wb['README']; r=rd.max_row+2
rd.cell(r,1,'FOLLOW-UP 3e (10 Dec 2026): sheets Spread3e_monthly, Spread3e_quarterly, Spread3e_summary redo 3b with refined fuel (WPI Mineral oils) counted as output instead of input. The 3b sheets are kept unchanged for comparison.').alignment=WRAP
so=wb['Sources']; r=so.max_row+2
so.cell(r,1,'WPI fuel sub-groups (3e)'); so.cell(r,2,'eSankhyiki (MoSPI) WPI API, major group 1200000000, group-level rows (Coal, Mineral oils, Electricity; plus Crude petroleum & natural gas in the 2022-23 base). Base 2011-12 Apr 2012-Apr 2026; base 2022-23 Apr 2023-Oct 2026. Pulled 10 Dec 2026; raw/wpi_fuel_subgroups_monthly_esankhyiki.csv. 2022-23 group weights from PIB PRID 2272872.')
wb.save(OUT); print('saved')
