# Adds the Fwd_PE_check sheet to sector-weights.xlsx (run after build-sector-calls.py, before the soffice recalc).
# Data: Sai's NSE200 "Sector-wise historical P/E" table (Bloomberg BEST P/E, FPT=A), photo 15 Dec 2026 09:35 IST,
# typed into raw/nse200_sector_fwd_pe_dec16-26.csv. Dec Y uses FY(Y+2) earnings (Sai: Dec 2025 = FY27), so Dec 2026 = FY28.
import csv, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
H='/mnt/project-files/learning/outlook-2027/sections/sector-weights/'
wb=openpyxl.load_workbook(H+'sector-weights.xlsx')
if 'Fwd_PE_check' in wb.sheetnames: del wb['Fwd_PE_check']
ws=wb.create_sheet('Fwd_PE_check', wb.sheetnames.index('Checks')+1)
BLUE=Font(color='0000FF'); B=Font(bold=True); WRAP=Alignment(wrap_text=True,vertical='top')
HDR=PatternFill('solid',fgColor='DDE4EE'); NOTE=PatternFill('solid',fgColor='F3F3F3')
rows=list(csv.DictReader(open(H+'raw/nse200_sector_fwd_pe_dec16-26.csv')))
Y=['dec16','dec17','dec18','dec19','dec20','dec21','dec22','dec23','dec24','dec25','dec26']
def box(r,t,bold=False):
    c=ws.cell(r,1,t); c.alignment=WRAP; c.fill=NOTE; ws.merge_cells(start_row=r,end_row=r,start_column=1,end_column=20)
    ws.row_dimensions[r].height=30 if len(t)>150 else 16
    if bold: c.font=Font(bold=True,size=12)
box(1,'Fwd_PE_check: a like-for-like valuation check on NSE200 forward P/E history (added 15 Dec 2026)',True)
box(2,'What this sheet does. Our valuation check compares FY27 P/E (forward) with a FY16-24 average that is trailing-type. Sai\'s NSE200 table gives each sector\'s forward P/E at every December since 2016, always on earnings about 15 months ahead (Dec 2025 on FY27, Dec 2026 on FY28). So today\'s multiple and its history are on the same basis.')
box(3,'Rule (same as Check 2). Gap = today\'s P/E / own Dec16-Dec25 average - 1. Relative gap = sector gap - market (Total) gap. Score +1 if relative gap <= -val_thr (cheap vs own history, more than the market), -1 if >= +val_thr, else 0. val_thr is Parameters!B15 (5pp).')
box(4,'Blue = typed from Sai\'s photo. Black = formula. Section B checks the table agrees with our NSE100 numbers; section C shows what our calls would be if this check were used.')
r0=6
hd=['Sector (NSE200, Bloomberg)']+[y.replace('dec','Dec 20') for y in Y]+['Avg Dec16-25','Gap %','Relative gap, pp','Score','Position in range %','Change since Dec25 %','Points in avg']
for j,h in enumerate(hd,1):
    c=ws.cell(r0,j,h); c.font=B; c.fill=HDR; c.alignment=WRAP
expl=['','']+['']*9+['Dec 2026 = today, on FY28','AVERAGE of the Dec16-Dec25 cells (blank = na, skipped)','Dec26 / avg - 1','Gap - Total row gap','From relative gap and val_thr','(today - lowest) / (highest - lowest), all 11 points','Dec26 / Dec25 - 1','COUNT']
for j,e in enumerate(expl[1:],1):
    c=ws.cell(r0+1,j,e); c.font=Font(italic=True,size=8); c.alignment=WRAP
ws.row_dimensions[r0+1].height=40
tot_row=None; rowof={}
for i,rw in enumerate(rows):
    r=r0+2+i; rowof[rw['sector']]=r
    if rw['sector']=='Total': tot_row=r
for i,rw in enumerate(rows):
    r=r0+2+i
    ws.cell(r,1,rw['sector'])
    for j,y in enumerate(Y,2):
        if rw[y]: c=ws.cell(r,j,float(rw[y])); c.font=BLUE; c.number_format='0.0'
        else: ws.cell(r,j,None)
    ws.cell(r,13,f'=AVERAGE(B{r}:K{r})').number_format='0.0'
    ws.cell(r,14,f'=(L{r}/M{r}-1)*100').number_format='0.0'
    ws.cell(r,15,f'=N{r}-N${tot_row}').number_format='0.0'
    ws.cell(r,16,f'=IF(O{r}<=-Parameters!$B$15,1,IF(O{r}>=Parameters!$B$15,-1,0))')
    ws.cell(r,17,f'=(L{r}-MIN(B{r}:L{r}))/(MAX(B{r}:L{r})-MIN(B{r}:L{r}))*100').number_format='0'
    ws.cell(r,18,f'=(L{r}/K{r}-1)*100').number_format='0.0'
    ws.cell(r,19,f'=COUNT(B{r}:K{r})')
    if rw['sector'].startswith('Total'):
        ws.cell(r,1).font=B
rB=r0+2+len(rows)+2
# ---- Section B: consistency with NSE100
pe={}
S=openpyxl.load_workbook(H+'sector-weights.xlsx',data_only=True)['Sectors']
for rr in S.iter_rows(min_row=7,max_row=24,values_only=True):
    if rr[0]: pe[rr[0]]=dict(pe27=rr[11],g28=rr[5],ni27=rr[24])
for k,v in pe.items(): v['m']=v['pe27']*v['ni27']; v['ni28']=v['ni27']*(1+v['g28']/100)
units=[k for k in pe if not k.startswith('NSE100')]
G={'Autos':['Autos'],'Cement':['Cement'],'Communication':['Media/Telecom'],'Digital':['Digital Services'],
 'Discretionary':['Discretionary ex-autos'],'Energy':['OMCs','Ex-OMCs'],'Financials':['Banks','Other financials'],
 'Healthcare':['Health Care'],'Industrials':['Industrials'],'IT':['Core IT'],'Materials':['Chemicals'],
 'Metals':['Metals'],'Real Estate':['Real Estate'],'Staples':['Consumer Staples'],'Utilities':['Utilities'],
 'Total':units,'Total ex-Financials':[u for u in units if u not in ('Banks','Other financials','Real Estate')]}
# fix key names to what Sectors actually holds
def key(n):
    for k in pe:
        if k.startswith(n[:12]): return k
    raise KeyError(n)
why={'Cement':'NSE100 has Grasim on standalone profit (about 94x FY28); NSE200 adds cheaper mid-caps. Ex-Grasim NSE100 is 29x.',
 'Communication':'NSE100 is Bharti alone; NSE200 adds Indus, Vodafone Idea (losses push the sector P/E up) and others.',
 'Materials':'Bloomberg Materials here is ex-cement, ex-metals, so it is compared with our chemicals unit (Asian Paints, Pidilite, Solar); NSE200 adds cheaper chemicals and fertiliser names.',
 'Discretionary':'NSE200 adds more retail/consumer names.','Autos':'NSE200 adds auto-component and cheaper OEM names.',
 'Real Estate':'NSE200 adds more developers.','Energy':'Close.','Financials':'Ours ex real estate, same as Bloomberg.'}
ws.cell(rB,1,'B. IS IT CONSISTENT WITH OUR NSE100 TABLE?').font=Font(bold=True,size=11)
box(rB+1,'If Dec 2026 is on FY28 earnings, it should sit close to our NSE100 FY28 P/E (= FY27 P/E / (1 + FY28 growth), from Sectors L and F; aggregates = sum of market cap / sum of profit). It does for most rows; the gaps are which companies are in each universe, explained on the right.')
hb=['Sector','NSE200 Dec 2026','NSE100 FY27 P/E (our table)','NSE100 FY28 P/E','Diff vs FY28, x','Our call units used','Why they differ']
for j,h in enumerate(hb,1):
    c=ws.cell(rB+2,j,h); c.font=B; c.fill=HDR; c.alignment=WRAP
for i,(g,ks) in enumerate(G.items()):
    r=rB+3+i; ks=[key(k) for k in ks]
    m=sum(pe[k]['m'] for k in ks); p27=m/sum(pe[k]['ni27'] for k in ks); p28=m/sum(pe[k]['ni28'] for k in ks)
    ws.cell(r,1,g); ws.cell(r,2,f'=L{rowof[g]}').number_format='0.0'
    ws.cell(r,3,round(p27,1)); ws.cell(r,4,round(p28,1)); ws.cell(r,5,f'=B{r}-D{r}').number_format='0.0'
    ws.cell(r,6,', '.join(ks) if g not in('Total','Total ex-Financials') else ('all 17' if g=='Total' else '17 less banks, other fin, RE'))
    c=ws.cell(r,7,why.get(g,'')); c.alignment=WRAP
rC=rB+3+len(G)+2
# ---- Section C: effect on calls
ws.cell(rC,1,'C. WHAT IT DOES TO OUR CALLS').font=Font(bold=True,size=11)
box(rC+1,'Each call unit takes the forward score of its NSE200 row (OMCs and ex-OMCs share Energy; banks and other financials share Financials). "Replace" = use this as the valuation check. "Second check" = keep a valuation score only where our check and this one agree, else 0. Growth, estimate risk and macro are unchanged (Calls G, I, J). Rules still apply: OMCs base effect sets valuation to 0. Tilt sizes would be rebalanced; only stances shown.')
mapu={'Core IT':'IT','Digital Services':'Digital','OMCs':'Energy','Ex-OMCs':'Energy','Banks':'Financials','Real Estate':'Real Estate',
 'Other financials':'Financials','Consumer Staples':'Staples','Industrials':'Industrials','Autos':'Autos','Discretionary ex-autos':'Discretionary',
 'Media/Telecom':'Communication','Cement':'Cement','Chemicals':'Materials','Metals':'Metals','Utilities':'Utilities','Health Care':'Healthcare'}
hc=['Call unit','NSE200 row','Our valuation score (Calls H)','Forward score (this sheet)','Agree?','Growth+Est+Macro (Calls G+I+J)','Net now','Stance now','Net if replaced','Stance if replaced','Net if second check','Stance if second check']
for j,h in enumerate(hc,1):
    c=ws.cell(rC+2,j,h); c.font=B; c.fill=HDR; c.alignment=WRAP
st=lambda col,r: f'=IF({col}{r}>=1,"Over",IF({col}{r}=0,"Equal","Under"))'
for i,u in enumerate(units):
    r=rC+3+i; cr=7+i  # Calls row
    ws.cell(r,1,f'=Calls!A{cr}'); ws.cell(r,2,mapu[key(u)] if False else mapu.get(u, mapu[[k for k in mapu if u.startswith(k[:10])][0]]))
    ws.cell(r,3,f'=Calls!H{cr}')
    ws.cell(r,4,f'=IF(A{r}="OMCs",0,INDEX($P${r0+2}:$P${r0+1+len(rows)},MATCH(B{r},$A${r0+2}:$A${r0+1+len(rows)},0)))')
    ws.cell(r,5,f'=IF(C{r}=D{r},"yes","no")')
    ws.cell(r,6,f'=Calls!G{cr}+Calls!I{cr}+Calls!J{cr}')
    ws.cell(r,7,f'=Calls!N{cr}'); ws.cell(r,8,f'=Calls!O{cr}')
    ws.cell(r,9,f'=F{r}+D{r}'); ws.cell(r,10,st('I',r))
    ws.cell(r,11,f'=F{r}+IF(C{r}=D{r},C{r},0)'); ws.cell(r,12,st('K',r))
rE=rC+3+len(units)
ws.cell(rE,1,'Agree count'); ws.cell(rE,5,f'=COUNTIF(E{rC+3}:E{rE-1},"yes")')
box(rE+2,'Caveats. 1) NSE200, not NSE100, and Bloomberg sectors are coarser: no split of banks vs NBFCs/insurers, or OMCs vs other energy. 2) Each average is 10 year-end points; Communication (6) and Digital (7) have na years when profits were negative or tiny, so their averages are weak. 3) Year-end P/E only: it misses moves within the year. 4) Assumes Sai\'s reading that each December uses earnings two fiscal years ahead; section B supports it.')
ws.column_dimensions['A'].width=24
for col in 'BCDEFGHIJKLMNOPQRS': ws.column_dimensions[col].width=10
ws.column_dimensions['F'].width=14; ws.column_dimensions['G'].width=12
ws.freeze_panes='B8'
# Summary pointer
sm=wb['Summary']; rr=sm.max_row+2
sm.cell(rr,1,'15 Dec: Fwd_PE_check sheet adds a like-for-like valuation check on Sai\'s NSE200 forward P/E history (Dec16-Dec26). It agrees with our valuation score on most rows; see that sheet, section C, for what it changes.').alignment=WRAP
wb.save(H+'sector-weights.xlsx'); print('ok')
