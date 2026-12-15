# Adds the Fwd_PE_check sheet to sector-weights.xlsx (run after build-sector-calls.py, before the soffice recalc).
# Main data: Sai's NSE100 "Sector-wise forward P/E" by sub-sector (Bloomberg BEST, year-end Dec16-Dec26), photo 15 Dec 2026 10:05 IST,
#   typed into raw/nse100_subsector_fwd_pe_dec16-26.csv. Dec Y uses FY(Y+2) earnings (Sai: Dec 2025 = FY27), so Dec 2026 = FY28.
# Cross-check: Sai's NSE200 sector table (photo 09:35 IST), raw/nse200_sector_fwd_pe_dec16-26.csv.
import csv, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
H='/mnt/project-files/learning/outlook-2027/sections/sector-weights/'
wb=openpyxl.load_workbook(H+'sector-weights.xlsx')
vals=openpyxl.load_workbook(H+'sector-weights.xlsx',data_only=True)
if 'Fwd_PE_check' in wb.sheetnames: del wb['Fwd_PE_check']
ws=wb.create_sheet('Fwd_PE_check', wb.sheetnames.index('Checks')+1)
BLUE=Font(color='0000FF'); B=Font(bold=True); WRAP=Alignment(wrap_text=True,vertical='top')
HDR=PatternFill('solid',fgColor='DDE4EE'); NOTE=PatternFill('solid',fgColor='F3F3F3')
Y=['dec16','dec17','dec18','dec19','dec20','dec21','dec22','dec23','dec24','dec25','dec26']
def box(r,t,bold=False):
    c=ws.cell(r,1,t); c.alignment=WRAP; c.fill=NOTE; ws.merge_cells(start_row=r,end_row=r,start_column=1,end_column=19)
    ws.row_dimensions[r].height=32 if len(t)>160 else 16
    if bold: c.font=Font(bold=True,size=12)
def hdr(r,cols):
    for j,h in enumerate(cols,1):
        c=ws.cell(r,j,h); c.font=B; c.fill=HDR; c.alignment=WRAP
    ws.row_dimensions[r].height=42
def table(r0,path,label):
    rows=list(csv.DictReader(open(H+path)))
    hdr(r0,[label]+[y.replace('dec','Dec 20') for y in Y]+['Avg Dec16-25','Gap %','Relative gap, pp','Score','Position in range %','Change since Dec25 %','Points in avg'])
    expl=['','','','','','','','','','','','Today (FY28 basis)','AVERAGE Dec16-Dec25 (na skipped)','Dec26 / avg - 1','Gap - Total row gap','+1 if <= -val_thr, -1 if >= +val_thr (Parameters!B15)','(today - low) / (high - low), all points','Dec26 / Dec25 - 1','COUNT']
    for j,e in enumerate(expl,1):
        if e: c=ws.cell(r0+1,j,e); c.font=Font(italic=True,size=8); c.alignment=WRAP
    ws.row_dimensions[r0+1].height=40
    pos={rw['sector']:r0+2+i for i,rw in enumerate(rows)}; tr=pos['Total']
    for i,rw in enumerate(rows):
        r=r0+2+i; ws.cell(r,1,rw['sector']).font=B if rw['sector'].startswith('Total') else Font()
        for j,y in enumerate(Y,2):
            if rw[y]: c=ws.cell(r,j,float(rw[y])); c.font=BLUE; c.number_format='0.0'
        ws.cell(r,13,f'=AVERAGE(B{r}:K{r})').number_format='0.0'
        ws.cell(r,14,f'=(L{r}/M{r}-1)*100').number_format='0.0'
        ws.cell(r,15,f'=N{r}-N${tr}').number_format='0.0'
        ws.cell(r,16,f'=IF(O{r}<=-Parameters!$B$15,1,IF(O{r}>=Parameters!$B$15,-1,0))')
        ws.cell(r,17,f'=(L{r}-MIN(B{r}:L{r}))/(MAX(B{r}:L{r})-MIN(B{r}:L{r}))*100').number_format='0'
        ws.cell(r,18,f'=(L{r}/K{r}-1)*100').number_format='0.0'
        ws.cell(r,19,f'=COUNT(B{r}:K{r})')
    return pos, r0+2+len(rows)
box(1,'Fwd_PE_check: valuation on forward P/E vs its own forward history (added 15 Dec 2026, NSE100 version)',True)
box(2,'What this sheet does. Check 2 compares FY27 P/E (forward) with a FY16-24 average that is trailing-type. Sai\'s Bloomberg tables give forward P/E at every December since 2016, always on earnings about 15 months ahead (Dec 2025 on FY27, Dec 2026 on FY28). So today and its history are on the same basis. Section A is NSE100 by sub-sector (same universe as our calls, banks split out). Section D is the NSE200 version, as a cross-check.')
box(3,'Rule (same as Check 2). Gap = today\'s P/E / own Dec16-Dec25 average - 1. Relative gap = sector gap - market (Total) gap. Score +1 if relative gap <= -5pp, -1 if >= +5pp, else 0. Blue = typed from Sai\'s photos; black = formula.')
pos,end=table(5,'raw/nse100_subsector_fwd_pe_dec16-26.csv','NSE100 sub-sector (Bloomberg)')
# ---- Section B: consistency
rB=end+2
ws.cell(rB,1,'B. DOES IT MATCH OUR NSE100 NUMBERS?').font=Font(bold=True,size=11)
box(rB+1,'Dec 2026 should equal our FY28 P/E (= Sectors L / (1 + Sectors F/100); market = sum of market cap / sum of FY28 profit). Two-sub-sector units are left out here.')
hdr(rB+2,['Unit','Bloomberg Dec 2026','Our FY27 P/E','Our FY28 P/E','Diff, x','Note'])
S=vals['Sectors']; pe={}
for rr in S.iter_rows(min_row=7,max_row=24,values_only=True):
    if rr[0]: pe[rr[0]]=dict(pe27=rr[11],g28=rr[5],ni27=rr[24],row=None)
for k,v in pe.items(): v['m']=v['pe27']*v['ni27']; v['ni28']=v['ni27']*(1+v['g28']/100)
units=[k for k in pe if not k.startswith('NSE100')]
def K(n): return [k for k in pe if k.startswith(n[:10])][0]
single=[('IT','Core IT'),('Digital','Digital Services'),('OMCs','OMCs'),('Energy','Ex-OMCs'),('Banks','Banks'),('Real Estate','Real Estate'),('Staples','Consumer Staples'),
 ('Discretionary','Discretionary ex-autos'),('Communication','Media/Telecom'),('Cement','Cement'),('Chemicals','Chemicals'),('Metals','Metals'),('Utilities','Utilities'),('Health Care','Health Care')]
notes={'Cement':'Bloomberg is lower: our sum has Grasim on standalone profit (about 94x FY28); Bloomberg\'s aggregation likely treats Grasim differently. Our cement ex-Grasim is 29x.'}
r=rB+3
for b,u in single:
    u=K(u); ws.cell(r,1,u); ws.cell(r,2,f'=L{pos[b]}').number_format='0.0'
    ws.cell(r,3,round(pe[u]['pe27'],1)); ws.cell(r,4,round(pe[u]['m']/pe[u]['ni28'],1)); ws.cell(r,5,f'=B{r}-D{r}').number_format='0.0'
    ws.cell(r,6,notes.get(b,'')).alignment=WRAP; r+=1
m=sum(pe[u]['m'] for u in units)
ws.cell(r,1,'Market (Total)').font=B; ws.cell(r,2,f'=L{pos["Total"]}').number_format='0.0'
ws.cell(r,3,round(m/sum(pe[u]['ni27'] for u in units),1)); ws.cell(r,4,round(m/sum(pe[u]['ni28'] for u in units),1)); ws.cell(r,5,f'=B{r}-D{r}').number_format='0.0'
# ---- Section C: units and calls
rC=r+2
ws.cell(rC,1,'C. FORWARD SCORE FOR EACH CALL UNIT, AND WHAT IT DOES TO THE CALLS').font=Font(bold=True,size=11)
box(rC+1,'Units with two sub-sectors (Autos = Automobiles + Auto comps; Industrials = Industrials + Transport; Other financials = NBFC + Insurance) use the index-weight-weighted average of the sub-sectors\' relative gaps (weights from Companies). "Replace" = use this as the valuation check. "Second check" = keep a valuation score only where Check 2 and this one agree, else 0. Growth, estimate risk and macro are unchanged (Calls G, I, J). OMCs base-effect rule still sets valuation to 0.')
hdr(rC+2,['Call unit','Bloomberg rows (index wt %)','Relative gap, pp','Forward score','Check 2 score (Calls H)','Agree?','Growth+Est+Macro','Net now','Stance now','Net if replaced','Stance if replaced','Net if second check','Stance if second check'])
wt={}
for rw in csv.DictReader(open(H+'raw/nse100_companies_14dec.csv')):
    if rw['incl']!='0': wt[rw['sector']]=wt.get(rw['sector'],0)+float(rw['weight_pct'] or 0)
MAP={'Core IT':[('IT','IT')],'Digital Services':[('Digital','Digital')],'OMCs':[('OMCs','OMCs')],'Ex-OMCs':[('Energy','Energy')],'Banks':[('Banks','Banks')],
 'Real Estate':[('Real Estate','Real Estate')],'Other financials':[('NBFC','NBFC'),('Insurance','Insurance')],'Consumer Staples':[('Staples','Staples')],
 'Industrials':[('Industrials','Industrials'),('Transport & Logistics','Transport')],'Autos':[('Automobiles','Automobiles'),('Auto Comps','Auto Comps')],
 'Discretionary ex-autos':[('Discretionary','Discretionary')],'Media/Telecom':[('Communication','Communication')],'Cement':[('Cement','Cement')],
 'Chemicals':[('Chemicals','Chemicals')],'Metals':[('Metals','Metals')],'Utilities':[('Utilities','Utilities')],'Health Care':[('Health Care','Health Care')]}
st=lambda col,r: f'=IF({col}{r}>=1,"Over",IF({col}{r}=0,"Equal","Under"))'
cr=7
for i,u in enumerate(units):
    r=rC+3+i; mp=MAP[[k for k in MAP if u.startswith(k[:10])][0]]
    ws.cell(r,1,f'=Calls!A{cr+i}')
    ws.cell(r,2,' + '.join(f'{b} ({wt[s]:.1f})' for b,s in mp))
    num='+'.join(f'{wt[s]:.2f}*O{pos[b]}' for b,s in mp); den='+'.join(f'{wt[s]:.2f}' for b,s in mp)
    ws.cell(r,3,f'=({num})/({den})').number_format='0.0'
    ws.cell(r,4,f'=IF(A{r}="OMCs",0,IF(C{r}<=-Parameters!$B$15,1,IF(C{r}>=Parameters!$B$15,-1,0)))')
    ws.cell(r,5,f'=Calls!H{cr+i}'); ws.cell(r,6,f'=IF(D{r}=E{r},"yes","no")')
    ws.cell(r,7,f'=Calls!G{cr+i}+Calls!I{cr+i}+Calls!J{cr+i}')
    ws.cell(r,8,f'=Calls!N{cr+i}'); ws.cell(r,9,f'=Calls!O{cr+i}')
    ws.cell(r,10,f'=G{r}+D{r}'); ws.cell(r,11,st('J',r))
    ws.cell(r,12,f'=G{r}+IF(D{r}=E{r},D{r},0)'); ws.cell(r,13,st('L',r))
rE=rC+3+len(units)
ws.cell(rE,1,'Agree count').font=B; ws.cell(rE,6,f'=COUNTIF(F{rC+3}:F{rE-1},"yes")')
# ---- Section D: NSE200 cross-check
rD=rE+2
ws.cell(rD,1,'D. CROSS-CHECK: THE SAME TEST ON NSE200 (Sai\'s sector table)').font=Font(bold=True,size=11)
box(rD+1,'Coarser sectors (no banks/NBFC split, Materials = ex cement and metals). Its scores agree with section A on most rows; NSE200 Dec 2026 market P/E 19.1x vs NSE100 18.6x.')
pos2,end2=table(rD+2,'raw/nse200_sector_fwd_pe_dec16-26.csv','NSE200 sector (Bloomberg)')
box(end2+1,'Caveats. 1) Each average is 10 year-end points (Communication 9, Digital 7, Insurance 9 because of na years); year-end only, so moves within the year are missed. 2) Insurance history is distorted: LIC listed in 2022 and dominates the sub-sector at about 12x, while the earlier years were private insurers at 35-57x. 3) Communication 2019 (160.9x) was a near-loss year and lifts its average. 4) Assumes each December uses earnings two fiscal years ahead; section B supports it.')
ws.column_dimensions['A'].width=26; ws.column_dimensions['B'].width=22
for col in 'CDEFGHIJKLMNOPQRS': ws.column_dimensions[col].width=10
ws.freeze_panes='B7'
sm=wb['Summary']; rr=sm.max_row+2
sm.cell(rr,1,'15 Dec: Fwd_PE_check compares each sector\'s forward P/E with its own forward history (Sai\'s NSE100 Bloomberg table, Dec16-Dec26). Section C shows the calls if it replaces or backs up Check 2.').alignment=WRAP
wb.save(H+'sector-weights.xlsx'); print('ok')
