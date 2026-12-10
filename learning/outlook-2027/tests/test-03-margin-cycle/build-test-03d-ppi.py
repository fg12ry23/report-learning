# Test 03d: official Output PPI and trial Input PPI (OEA, base 2022-23) vs our WPI-weights spread (3b).
import csv, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import LineChart, Reference
RAW='raw/'; OUT='test-03-data.xlsx'
months=[f'{y}-{m:02d}' for y in (2023,2024,2025,2026) for m in range(1,13)]
months=[m for m in months if '2023-04'<=m<='2026-10']
oppi={'all':[99.1,98.6,98.2,99.1,99.4,99.6,100,99.9,99.2,99.2,99.2,99.2,99.7,100.1,100.4,100.8,100.7,101,101.8,102,101.5,101.2,101,100.7,100.5,100.2,100.3,100.3,100.9,101,101.1,101.7,102.1,102.6,103.3,104.9,108.8,109.9,110,109.9,110.7,112.5,113.3],
'agri':[102.4,102.5,103.4,107.4,107.8,106.9,108,108.9,107,106.9,106.9,107.1,107.6,108.4,109.8,111.3,112.1,113.8,115.1,115.2,113.9,111.3,109.2,107.8,107.5,107,107.1,107.2,108.6,109.4,109.6,111.5,111.3,111.3,110.8,110.6,111.4,112.1,114.1,115.6,115.7,118.7,119.1],
'mining':[99.1,96.6,95.6,99.2,100.3,102.4,101.4,100.4,99.8,100.5,102.8,103.7,105.4,105.3,106.1,107.6,105.6,103.9,105.6,106,103.1,104.4,103.9,103.6,102.6,102.8,105.2,104.7,106,106.5,106.9,105.9,106.1,106.9,109.9,117,125.2,124.6,120.5,120.1,122,129.2,130.7],
'mfg':[98.2,97.8,96.9,96.7,97.1,97.5,97.7,97.3,96.9,96.7,96.6,96.7,97.4,97.7,97.7,97.6,97.3,97.3,97.7,97.9,97.7,98.1,98.6,98.8,98.7,98.4,98.4,98.5,98.8,98.6,98.9,98.9,99.4,100.1,101.2,103.4,108.3,109.7,109.4,108.7,109.8,111,111.7],
'coke_refined':[92.1,90,88,87.5,89.9,93.1,94.3,92.9,91.5,91,91.2,91.3,90.8,90.6,88.5,89.4,89.2,87.9,87.1,87.6,87.7,88.2,89.7,89.1,86.4,84,83.8,85.4,85.4,85.1,85.7,85.5,85.9,84.5,85.7,92.7,121.1,125.2,122.3,112.7,117.8,118.8,124.2],
'electricity':[96.8,94,94.9,95.6,94.1,93.9,95,95.2,96.9,98.9,97.9,96.2,92.9,92.5,90.7,92.9,92.8,93.4,96.2,97.3,98.3,96.7,96.2,93,93.2,92,92.6,91.4,92.5,92.3,89.2,94.1,95.5,94.5,94.5,91.1,90.8,91.6,91.2,91.8,91.4,92,96.5]}
assert all(len(v)==len(months) for v in oppi.values())
ippi_m=[m for m in months if m>='2026-03']
ippi={'mfg':[100.9,104.2,106.5,105.9,105.5,105.1,106.1,108.2],'coke_refined':[98.2,105.2,111.8,105.1,100.6,93.8,94.7,103.1],
'basic_metals':[98.3,100.6,102.2,101.6,101.6,102.0,103.4,104.8],'food':[107.1,108.3,110.5,112.1,113.5,114.6,115.3,116.4],'chemicals':[100.9,107.9,110.5,110.7,109.9,110.8,113.4,114.5]}
with open(RAW+'oea_output_ppi_monthly_2223.csv','w',newline='') as f:
    w=csv.writer(f); w.writerow(['month']+[f'oppi_{k}' for k in oppi])
    for i,m in enumerate(months): w.writerow([m]+[oppi[k][i] for k in oppi])
with open(RAW+'oea_trial_input_ppi_mfg_monthly_2223.csv','w',newline='') as f:
    w=csv.writer(f); w.writerow(['month']+[f'ippi_{k}' for k in ippi])
    for i,m in enumerate(ippi_m): w.writerow([m]+[ippi[k][i] for k in ippi])
wpi={r['month']:r for r in csv.DictReader(open(RAW+'wpi_groups_monthly_index_esankhyiki.csv')) if r['base']=='2022-23'}
WP,WF=22.7573,14.11433
inp=lambda m:(WP*float(wpi[m]['primary'])+WF*float(wpi[m]['fuel']))/(WP+WF)
# summary numbers
def ch(a,b): return round((b/a-1)*100,1)
res={}
res['ippi']=ch(ippi['mfg'][0],ippi['mfg'][-1]); res['oppi_mfg']=ch(oppi['mfg'][months.index('2026-03')],oppi['mfg'][-1])
res['wpi_mfg']=ch(float(wpi['2026-03']['manufactured']),float(wpi['2026-10']['manufactured'])); res['our_input']=ch(inp('2026-03'),inp('2026-10'))
print(res)
yo=lambda s,m: (s[months.index(m)]/s[months.index(m)-12]-1)*100
oct_oppi=yo(oppi['mfg'],'2026-10'); oct_wpi=(float(wpi['2026-10']['manufactured'])/float(wpi['2025-10']['manufactured'])-1)*100
print('Oct yoy OPPI mfg',round(oct_oppi,1),'WPI mfg',round(oct_wpi,1))
# workbook
wb=openpyxl.load_workbook(OUT)
for n in ('PPI_vs_WPI','PPI_worked_example'):
    if n in wb.sheetnames: del wb[n]
ws=wb.create_sheet('PPI_vs_WPI')
B=Font(bold=True); WR=Alignment(wrap_text=True,vertical='top'); Y=PatternFill('solid',fgColor='FFF2CC'); G=PatternFill('solid',fgColor='E2EFDA')
ws['A1']='WHAT THIS SHEET DOES (3d, 10 Dec 2026): sets the new official producer price indices from OEA (Output PPI, and the trial Input PPI for manufacturing) next to our own 3b construction (WPI manufactured products vs WPI primary + fuel, at WPI weights). All indices are base 2022-23 = 100. The trial Input PPI only starts in Mar 2026, so the head-to-head comparison is the change since Mar 2026 (columns J-M). OPPI runs from Apr 2023, so it also gives year-on-year growth from Apr 2024 (columns N-O).'
ws['A1'].alignment=WR; ws['A1'].fill=G; ws.merge_cells('A1:O1'); ws.row_dimensions[1].height=75
hdr=['Month','OPPI all','OPPI manufacturing','OPPI coke & refined petroleum','WPI manufactured','WPI primary','WPI fuel & power','Our input composite (WPI)','Trial IPPI manufacturing','OPPI mfg, Mar 2026=100','WPI mfg, Mar 2026=100','Our input, Mar 2026=100','IPPI mfg, Mar 2026=100','OPPI mfg % y/y','WPI mfg % y/y']
how=['YYYY-MM','OEA file oppi_monthly_index_202611.xlsx, "All commodities"','OEA, NIC section C (weight 69.94, includes refined petroleum)','OEA, NIC 19 (weight 7.15 of OPPI)','eSankhyiki WPI 2022-23 base','eSankhyiki','eSankhyiki','=(22.7573*primary + 14.11433*fuel)/(22.7573+14.11433): the 3b input mix','OEA file trial_ippi_monthly_index_202611.xlsx, manufacturing sector (Use-Table weights, purchaser prices)','=C / C(Mar 2026) x 100','=E / E(Mar 2026) x 100','=H / H(Mar 2026) x 100','=I / I(Mar 2026) x 100','=C / C 12 months earlier - 1','=E / E 12 months earlier - 1']
for j,(h,x) in enumerate(zip(hdr,how),1):
    ws.cell(2,j,h).font=B; c=ws.cell(3,j,'How: '+x); c.alignment=WR; c.fill=Y; ws.column_dimensions[c.column_letter].width=14
ws.row_dimensions[2].height=45; ws.row_dimensions[3].height=110
for i,c in enumerate(ws[2]): c.alignment=WR
r0=4; base=r0+months.index('2026-03')
for i,m in enumerate(months):
    r=r0+i; ws.cell(r,1,m); ws.cell(r,2,oppi['all'][i]); ws.cell(r,3,oppi['mfg'][i]); ws.cell(r,4,oppi['coke_refined'][i])
    ws.cell(r,5,float(wpi[m]['manufactured'])); ws.cell(r,6,float(wpi[m]['primary'])); ws.cell(r,7,float(wpi[m]['fuel']))
    ws.cell(r,8,f'=(22.7573*F{r}+14.11433*G{r})/(22.7573+14.11433)').number_format='0.0'
    if m>='2026-03':
        ws.cell(r,9,ippi['mfg'][ippi_m.index(m)])
        for col,src in ((10,'C'),(11,'E'),(12,'H'),(13,'I')): ws.cell(r,col,f'={src}{r}/{src}${base}*100').number_format='0.0'
    if i>=12:
        ws.cell(r,14,f'=(C{r}/C{r-12}-1)*100').number_format='0.0'; ws.cell(r,15,f'=(E{r}/E{r-12}-1)*100').number_format='0.0'
last=r0+len(months)-1
r=last+2
ws.cell(r,1,'Change Mar to Oct 2026 (%)').font=B
for col,L in ((10,'J'),(11,'K'),(12,'L'),(13,'M')): ws.cell(r,col,f'={L}{last}-100').number_format='0.0'
ws.cell(r+1,1,'Official spread (OPPI mfg - IPPI mfg), pp'); ws.cell(r+1,10,f'=J{r}-M{r}').number_format='0.0'
ws.cell(r+2,1,'Our 3b spread (WPI mfg - our input), pp'); ws.cell(r+2,10,f'=K{r}-L{r}').number_format='0.0'
ws.cell(r+4,1,'ASSUMPTIONS / LIMITS').font=B
for k,t in enumerate(['Trial IPPI is experimental (OEA: published "on an experimental basis March 2026 onwards to examine the data quality"); values get revised (Aug 2026: 104.2 provisional, 105.1 in the Nov file).',
 'OPPI is at basic prices with Supply-Table weights; IPPI is at purchaser prices (includes taxes and transport) with Use-Table weights. So OPPI minus IPPI is not an exact margin measure; it is the closest official pair.',
 'IPPI counts what factories buy, including other factories\' output (steel, chemicals, refined fuel). Our 3b input only counts raw materials and fuel and treats all manufactured goods as output.',
 'Neither index covers staff costs. All three are economy-wide price indices, not listed-company costs.',
 'Only 8 months of IPPI: no year-on-year rate until Mar 2027, too short to test against RBI margins. Our 3b spread (from 2012) stays the long-history tool.']):
    c=ws.cell(r+5+k,1,f'{k+1}. {t}'); c.alignment=WR; ws.merge_cells(start_row=r+5+k,start_column=1,end_row=r+5+k,end_column=15); ws.row_dimensions[r+5+k].height=30
ch_=LineChart(); ch_.title='Since Mar 2026 (=100): output vs input prices'; ch_.height=8; ch_.width=18
ch_.add_data(Reference(ws,min_col=10,max_col=13,min_row=2,max_row=2),titles_from_data=True) if False else None
for col in (10,11,12,13):
    ref=Reference(ws,min_col=col,min_row=base,max_row=last); ch_.add_data(ref); ch_.series[-1].tx=None
from openpyxl.chart.series import SeriesLabel
for s,n in zip(ch_.series,hdr[9:13]): s.tx=SeriesLabel(v=n)
ch_.set_categories(Reference(ws,min_col=1,min_row=base,max_row=last)); ws.add_chart(ch_,'Q4')
we=wb.create_sheet('PPI_worked_example')
rows=[('WORKED EXAMPLE: the official spread, Mar to Oct 2026',''),('Step 1: OPPI manufacturing, Mar 2026','103.4'),('Step 2: OPPI manufacturing, Oct 2026','111.7'),('Step 3: output price change = 111.7/103.4 - 1',f'{res["oppi_mfg"]}%'),
('Step 4: trial IPPI manufacturing, Mar 2026 -> Oct 2026','100.9 -> 108.2'),('Step 5: input price change = 108.2/100.9 - 1',f'{res["ippi"]}%'),('Step 6: official spread = step 3 - step 5',f'{round(res["oppi_mfg"]-res["ippi"],1)} pp'),
('Same with our 3b construction: WPI mfg change',f'{res["wpi_mfg"]}%'),('Our input (22.76 primary + 14.11 fuel) change',f'{res["our_input"]}%'),('Our spread',f'{round(res["wpi_mfg"]-res["our_input"],1)} pp'),
('Ex-oil check, OPPI mfg without coke & refined petroleum: (69.94 x index - 7.15 x coke index) / 62.79','Mar 104.6 -> Oct 110.3 = +5.4% (WPI mfg: +5.3%, so the two output measures agree once oil is taken out)'),
('Ex-oil check, IPPI mfg without coke & refined petroleum (weight 12.33 of 100)','Mar 101.3 -> Oct 108.9 = +7.5%; ex-oil official spread = 5.4 - 7.5 = about -2 pp'),
('Note','Removing a group this way assumes the index is a fixed-weight average of its groups (true for these Laspeyres-type indices, up to rounding). Approximate.'),
('Reading','Over the same 7 months the official pair says output prices rose a bit faster than inputs; our WPI construction says inputs rose much faster. The gap comes from the coke & refined petroleum line: OPPI counts it as manufacturing output (92.7 -> 124.2, +34% since Mar), our 3b counts fuel as an input.')]
for i,(a,b) in enumerate(rows,1):
    we.cell(i,1,a); we.cell(i,2,b); we.cell(i,1).alignment=WR; we.cell(i,2).alignment=WR
we['A1'].font=B; we.column_dimensions['A'].width=60; we.column_dimensions['B'].width=70
rd=wb['README']; rr=rd.max_row+2
rd.cell(rr,1,'FOLLOW-UP 3d (10 Dec 2026): sheets PPI_vs_WPI and PPI_worked_example compare the new official OEA Output PPI and trial Input PPI (manufacturing) with our 3b WPI construction. Descriptive only.').alignment=WR
so=wb['Sources']; rr=so.max_row+2
so.cell(rr,1,'OEA PPIs (3d)'); so.cell(rr,2,'Office of the Economic Adviser (DPIIT), eaindustry.nic.in/download_data_2223.asp: oppi_monthly_index_202611.xlsx (Output PPI, Apr 2023-Oct 2026) and trial_ippi_monthly_index_202611.xlsx (trial Input PPI, manufacturing, Mar-Oct 2026). Concepts from PIB release PRID 2272872 (launch of WPI/PPI base 2022-23) and PRID 2323098 (Sep 2026 release). Pulled 10 Dec 2026 through the browser on Sai\'s computer; raw files raw/oea_output_ppi_monthly_2223.csv, raw/oea_trial_input_ppi_mfg_monthly_2223.csv.')
wb.save(OUT); print('saved')
