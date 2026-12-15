# Sector weight calls for the Jan 2027 India outlook, v5 (company level). Built 14 Dec 2026.
# Inputs: raw/nse100_companies_14dec.csv (Sai's Earnings Driver_2027 Sheet5, 100 NSE100 names, typed in from photos
#         sections/inputs/nse100-companies-1b/2b/3b-14dec.jpg); Sai's SectorWts sheet (FY16-24 history, last year's calls),
#         from build-sector-weights_v4.py; NSE200 margins (Test 08 raw v2).
# Run: python3 build-sector-calls.py && (soffice recalc) && python3 add-fwd-pe-check.py && (soffice recalc). Recalc = soffice --headless --convert-to xlsx --outdir /tmp/recalc sector-weights.xlsx && cp /tmp/recalc/sector-weights.xlsx .
import csv, os, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL
HERE=os.path.dirname(os.path.abspath(__file__)); OUT=HERE+'/sector-weights.xlsx'
ns={}; exec(open(HERE+'/build-sector-weights_v4.py').read().split("# ---- Our calls")[0].replace("HERE=os.path.dirname(os.path.abspath(__file__))",f"HERE={HERE!r}"),ns)
T={t[0]:t for t in ns['T']}; TL=ns['T']; N2=ns['N2']

B=Font(bold=True); H=PatternFill('solid',fgColor='DDEBF7'); NOTE=PatternFill('solid',fgColor='FFF2CC'); INP=PatternFill('solid',fgColor='EAF1FB')
BOX=PatternFill('solid',fgColor='F2F2F2'); SEC=PatternFill('solid',fgColor='E2EFDA'); WRAP=Alignment(wrap_text=True,vertical='top')
BLUE=Font(color='1F4E9E'); BLUEB=Font(color='1F4E9E',bold=True); SC='+0;-0;0'

UNITS=['Core IT','Digital Services','OMCs','Ex-OMCs','Banks','Real Estate','Other financials','Consumer Staples','Industrials','Autos',
 'Discretionary ex-autos (incl. durables)','Media/Telecom','Cement','Chemicals','Metals','Utilities','Health Care']
SHORT={'Discretionary ex-autos (incl. durables)':'Discretionary ex-autos','Media/Telecom':'Telecom'}
MAPU={'Auto Comps':'Autos','Automobiles':'Autos','Banks':'Banks','Cement':'Cement','Chemicals':'Chemicals','Metals':'Metals','Communication':'Media/Telecom',
 'Digital':'Digital Services','Discretionary':'Discretionary ex-autos (incl. durables)','Energy':'Ex-OMCs','OMCs':'OMCs','Health Care':'Health Care',
 'Industrials':'Industrials','Transport':'Industrials','Insurance':'Other financials','NBFC':'Other financials','IT':'Core IT','Real Estate':'Real Estate',
 'Staples':'Consumer Staples','Utilities':'Utilities'}
GROUP={'Core IT':'IT','Digital Services':'IT','OMCs':'Energy','Ex-OMCs':'Energy','Banks':'Financials','Real Estate':'Financials','Other financials':'Financials',
 'Consumer Staples':'Consumer Staples','Industrials':'Industrials','Autos':'Consumer Discretionary','Discretionary ex-autos (incl. durables)':'Consumer Discretionary',
 'Media/Telecom':'Media/Telecom','Cement':'Materials','Chemicals':'Materials','Metals':'Materials','Utilities':'Utilities','Health Care':'Health Care'}
DIST={'Banks','Media/Telecom','Digital Services','OMCs'}   # FY16-24 average P/E distorted by loss or trough years

wb=openpyxl.Workbook()
def box(ws,lines,w=16):
    for i,t in enumerate(lines,1):
        c=ws.cell(i,1,t); c.fill=BOX; c.alignment=WRAP
        if i==1: c.font=Font(bold=True,size=12)
        ws.merge_cells(start_row=i,start_column=1,end_row=i,end_column=w); ws.row_dimensions[i].height=16 if len(t)<170 else (32 if len(t)<360 else 46)
def header(ws,r,texts,h=44):
    for j,t in enumerate(texts,1):
        c=ws.cell(r,j,t); c.font=B; c.fill=H; c.alignment=Alignment(wrap_text=True,vertical='center')
    ws.row_dimensions[r].height=h
def explain(ws,r,texts,h=80):
    for j,t in enumerate(texts,1):
        c=ws.cell(r,j,t); c.fill=NOTE; c.alignment=WRAP; c.font=Font(italic=True,size=9)
    ws.row_dimensions[r].height=h
def widths(ws,w):
    for i,x in enumerate(w,1): ws.column_dimensions[CL(i)].width=x
def put(ws,r,c,v,fmt=None,font=None,fill=None):
    x=ws.cell(r,c,v)
    if fmt: x.number_format=fmt
    if font: x.font=font
    if fill: x.fill=fill
    return x

# =============== README (filled at the end) ===============
wsR=wb.active; wsR.title='README'

# =============== Parameters ===============
ws=wb.create_sheet('Parameters')
box(ws,['Parameters: every threshold and assumption the calls use, in one place',
 'Blue cells are inputs. Change one and every check, score and tilt recalculates. Column E says why we picked the value; column F says what moves if you change it. Nothing in the other sheets is typed over by hand except the inputs marked blue there (history P/E, margins, macro exposures, overrides).'],6)
header(ws,4,['Parameter','Value','Unit','What it does','Why this value (basis)','Sensitivity: what moves if you change it'])
P={}
PR=[
('SCOPE',None,None,None,None,None),
('Universe','NSE100','','The 100 names in Sai\'s Earnings Driver_2027 Sheet5 with Incld = 1 (99 names; Tata Motors PV has Incld = 0 and 0% weight).','One universe for weights, growth and P/E, so they add up. Sector totals match Sai\'s NSE100 sheet exactly.',''),
('Call units','17','sub-sectors','We make one call per row of Sai\'s SectorWts sheet at the lowest level (17 rows). Sector rows (IT, Energy, ...) are the sum of their sub-sectors.','Same rows Sai fills in. Sai\'s company sectors map to them: Insurance + NBFC = Other financials; Industrials + Transport = Industrials; Automobiles + Auto comps = Autos.',''),
('Growth years','FY27-29','','Growth is the two-year CAGR from FY27 to FY29 profits.','FY27 (year to March 2027) is mostly done by the time the outlook is read; FY28 is the year investors price in 2027; FY29 tells us if growth lasts.','FY28 alone: other financials and cement were the borderline cases in v4.'),
('Matched names','Yes','','Each year\'s growth uses only the names with a forecast in both years.','IRFC has no FY29 forecast; leaving it in cuts other financials FY29 growth from 15.4% to 9.9% and the market from 12.2% to 11.5%. Adani Enterprises and Bajaj Holdings have no FY27-29 forecasts at all.','Fixed in the formulas (not a switch).'),
('CHECK 1. GROWTH',None,None,None,None,None),
('growth_thr',3,'pp','Growth + if the sector CAGR is this much above the market CAGR; - if this much below.','About a quarter of the market\'s ~12-14% growth: a gap a year-ahead investor would notice. Kept from v1-v4.','At 2pp: autos (+5.2 / +2.8) would count +. At 4pp: cement, chemicals drop.'),
('growth_both','Yes','Yes/No','Growth score counts only if it holds on both full profits and free-float profits (profit x free float %).','The index holds stocks by free float. ONGC is 30% of energy profit but 6% of its weight; LIC is 89% of insurance profit but 23% of its weight. A growth edge that vanishes on the index\'s own weighting is not robust.','No: autos, cement and chemicals growth turn + (full profits). Autos net -2, cement +2, chemicals +2.'),
('one_name','Yes','Yes/No','Growth score counts only if it survives removing the one name that adds most to FY27-29 profit.','A sector call should not be a single-stock call in disguise. Telecom is one company (Bharti), so the test does not apply there.','No: real estate (DLF 69% of the increase) and digital (Eternal 91%) growth turn +.'),
('CHECK 2. VALUATION',None,None,None,None,None),
('val_thr',5,'pp','Valuation + if the sector has de-rated vs its own history by this much more than the market has; - if this much less.','Like-for-like: today\'s market cap on FY27 profit vs the average of March market cap on that year\'s profit. 5pp is about half the market\'s own 9-10% de-rating.','At 10pp: other financials (-5.7 / -9.9) and core IT drop to 0.'),
('mkt_hist_pe',23.1,'x','Market FY16-24 average P/E (NSE100, Sai\'s SectorWts sheet).','Same source as the sector FY16-24 averages.','Fixed input.'),
('val_both','Yes','Yes/No','Valuation score counts only if both history windows (FY16-24 average, and FY24-26 trailing from company data) say the same.','FY24-26 were peak-valuation years for utilities, industrials and cement, so the window changes the answer there. We only score what both agree on.','No: industrials and utilities score - (FY16-24), cement - too. Industrials and cement turn Equal/Under, utilities -4.'),
('CHECK 3. ESTIMATE RISK',None,None,None,None,None),
('est_growth_gap',8,'pp','Estimate risk - if FY28 growth is this much above the sector\'s own FY16-24 profit CAGR.','Our earnings section expects FY28 consensus to come down; it will come down most where FY28 asks for much more than the sector has delivered.','At 10pp: autos (+9.2) passes.'),
('est_margin',1,'pp','Estimate risk - if consensus FY28 EBITDA margin is this much above FY26 (NSE200, Test 08).','Margins are at their 12-year median (Test 03); a big margin rise is the weakest link in FY28 numbers.',''),
('fin_margin_pass','Yes','Yes/No','Banks, other financials have no EBITDA margin. Yes = treat the margin test as passed, so they can score + if FY28 growth is not above history.','The test is about stretched margins; lenders\' equivalent (NIMs, credit costs) is not in the data. Stated as an assumption.','No: banks and other financials estimate risk becomes 0; banks net -1 (Under), other financials 0 (Equal).'),
('SPECIAL CASES (rules, not overrides)',None,None,None,None,None),
('base_drop',30,'%','Base effect: if FY27 profit is this much below the FY24-26 average, FY27-based numbers (growth, P/E, FY28 growth gap) are not readable; checks 1-3 score 0.','OMCs: FY27 profit is 65% below FY24-26, so FY28 +89% is a bounce and the FY27 P/E is on trough profit.','Only OMCs are caught at any value between 10% and 60%.'),
('ramp_pe',80,'x','Ramp: if FY27 P/E is above this, a growth + is not counted (losses turning to profits, not a trend).','Digital: 200x FY27. No other sector is above 65x.','Digital is also caught by the one-name test.'),
('peak_g27',50,'%','Peak: if FY27 profit growth is above this and FY27-29 CAGR is below the market\'s, a valuation + is not counted (a low P/E on peak profit).','Metals: FY27 +69%, then +2.5% and +5.8%.','Only metals are caught.'),
('CHECK 4. MACRO VIEW (+1 = we expect it in 2027, 0 = no view)',None,None,None,None,None),
('view_rates',1,'+1/0/-1','RBI keeps tightening in 2027.','Rates pillar: the RBI is hiking after the crude shock.','0: real estate, other financials, utilities lose a -; autos keep one.'),
('view_rupee',1,'+1/0/-1','Rupee stays weak.','Crude shock and outflows (pillars 1 and 4).','0: core IT and health care lose a +.'),
('view_crude',1,'+1/0/-1','Crude eases from the 2026 shock.','Our crude chain work (Tests 01-03). -1 if you think crude stays high.','0: cement and chemicals lose a +, ex-OMCs loses a -.'),
('view_consumer',1,'+1/0/-1','Households push back after the 2026 price hikes (volumes soft).','Companies passed costs on in 2026 (Test 03).',''),
('view_capex',0,'+1/0/-1','Government capex is constrained (fiscal room shrinks).','NO VIEW SET YET: pillar 6 (government finances) is not done. Sai to decide.','+1: industrials turn Under (-1), cement drops to +1.'),
('TILTS',None,None,None,None,None),
('tilt1',0.4,'pp','Tilt for a net score of +1 or -1.','Kept from v1-v4. About a tenth of a typical sub-sector weight.',''),
('tilt2',0.6,'pp','Tilt for a net score of +2 or -2.','',''),
('tilt3',1.0,'pp','Tilt for a net score of 3 or 4.','',''),
('cap_frac',3,'x','No tilt bigger than index weight / this (rounded down to 0.1pp).','Stops small sectors (real estate 0.6%, chemicals 1.7%) from being doubled or zeroed on a score.',''),
('balance','scale down','','Overs and Unders must cancel. If one side is bigger, its tilts are scaled down pro rata; the rounding leftover goes to the largest tilt.','A weight call is relative: every Over is paid for by an Under.',''),
('Stance','net >= 1 Over; 0 Equal; <= -1 Under','','Net score = growth + valuation + estimate risk + macro, after the rules.','Each check counts the same. We do not weight them because we have no evidence one matters more.',''),
]
import json
SENS={}
if os.path.exists(HERE+'/raw/sensitivity_14dec.json'):
    for k,v,ch,tch in json.load(open(HERE+'/raw/sensitivity_14dec.json')):
        t='; '.join(f"{SHORT.get(u,u)} {x} to {y}" for u,x,y,_,_ in ch) if ch else 'no stance changes'
        SENS.setdefault(k,[]).append(f'At {v}: {t}' + (f' ({len(tch)} tilt{"s" if len(tch)>1 else ""} resized)' if tch else '') + '.')
PR=[tuple(list(row[:5])+[' '.join(SENS[row[0]]) if row[0] in SENS else row[5]]) for row in PR]
r=5
for row in PR:
    if row[1] is None:
        c=ws.cell(r,1,row[0]); c.font=B
        for j in range(1,7): ws.cell(r,j).fill=SEC
        r+=1; continue
    for j,v in enumerate(row,1):
        c=ws.cell(r,j,v); c.alignment=WRAP
    ws.cell(r,2).font=BLUEB; ws.cell(r,2).fill=INP
    P[row[0]]=f'Parameters!$B${r}'; r+=1
widths(ws,[18,16,9,60,70,55])
PP=lambda k:P[k]

# =============== Companies ===============
rows=list(csv.DictReader(open(HERE+'/raw/nse100_companies_14dec.csv')))
ws=wb.create_sheet('Companies')
box(ws,['Companies: Sai\'s Earnings Driver_2027 Sheet5, 100 NSE100 names (typed in from the 14 Dec photos)',
 'Blue = typed in. Net income in INR mn (Bloomberg BEST consensus for FY27-29). Historical market cap is March of each fiscal year, INR bn. Blank = #N/A or #VALUE! in Sai\'s sheet. Columns W-AB are calculated and feed the Sectors and Company_factors sheets.',
 'Check: summed over Incld = 1 names, FY26-29 net income matches Sai\'s NSE100 sheet totals to the unit (FY27 13,482,927; FY28 15,145,606; FY29 16,883,626). Tata Motors PV (Incld = 0) is the only difference.'],20)
cols=['Ticker','Name','Sai sector','Call unit','Incld','Consol?','Mkt cap INR bn','FF mkt cap US$ bn','Free float %','Weight %','NI FY16','NI FY24','NI FY25','NI FY26','NI FY27E','NI FY28E','NI FY29E','Mkt cap Mar-16','Mkt cap Mar-24','Mkt cap Mar-25','Mkt cap Mar-26','NI BF (12M fwd)',
      'FY27-29 profit increase','Rank of increase in unit','Key (unit|rank)','Rank of weight in unit','Key (unit|w rank)','Data flags']
header(ws,5,cols)
explain(ws,6,['','','Sai\'s Final Sector','Row of SectorWts it rolls into','1 = in the index sums','','Full','Free-float, used for index weight','','Sai\'s weight (rounded)','','','','Last actual year','Consensus','Consensus','Consensus','INR bn','','','','',
 'FY29 minus FY27, if both exist','1 = adds most to the unit\'s profit','For lookups','1 = biggest weight in unit','For lookups','Automatic: excluded, missing forecasts, losses, FY27 drop of 25%+'],62)
C0=7; C1=C0+len(rows)-1
for i,x in enumerate(rows):
    r=C0+i
    vals=[x['ticker'],x['name'],x['sector'],MAPU[x['sector']],int(x['incl']),x['consol']]
    nums=['mcap_inr_bn','ffmcap_usd_bn','ff_pct','weight_pct','ni16','ni24','ni25','ni26','ni27','ni28','ni29','hm16','hm24','hm25','hm26','ni_bf']
    for j,v in enumerate(vals,1): ws.cell(r,j,v)
    for j,k in enumerate(nums,7):
        if x[k]!='': c=put(ws,r,j,float(x[k]),'#,##0.0' if k in('ffmcap_usd_bn','ff_pct','weight_pct') else '#,##0',BLUE)
    put(ws,r,23,f'=IF(AND(E{r}=1,ISNUMBER(O{r}),ISNUMBER(Q{r})),Q{r}-O{r},"")','#,##0')
    put(ws,r,24,f'=IF(W{r}="","",COUNTIFS($D${C0}:$D${C1},D{r},$W${C0}:$W${C1},">"&W{r})+1)')
    put(ws,r,25,f'=D{r}&"|"&X{r}')
    put(ws,r,26,f'=IF(E{r}=1,COUNTIFS($D${C0}:$D${C1},D{r},$E${C0}:$E${C1},1,$H${C0}:$H${C1},">"&H{r})+1,"")')
    put(ws,r,27,f'=D{r}&"|w"&Z{r}')
    put(ws,r,28,f'=IF(E{r}=0,"Excluded (Incld = 0). ","")&IF(COUNT(O{r}:Q{r})<3,"Missing FY27-29 forecast. ","")&IF(COUNTIF(N{r}:Q{r},"<0")>0,"Loss in FY26-29. ","")&IF(AND(ISNUMBER(N{r}),ISNUMBER(O{r})),IF(AND(N{r}>0,O{r}<0.75*N{r}),"FY27 profit 25%+ below FY26. ",""),"")')
widths(ws,[11,26,14,22,6,7,9,9,8,8,9,9,9,9,9,9,9,8,8,8,8,9,10,8,14,8,14,40])
ws.freeze_panes='C7'
RC=lambda col:f'Companies!${col}${C0}:${col}${C1}'

# =============== Sectors ===============
ws=wb.create_sheet('Sectors')
box(ws,['Sectors: company data added up to the 17 call units, plus the market',
 'Every number is a formula over the Companies sheet, except the blue columns (Sai\'s SectorWts history and NSE200 margins). Growth uses matched names (both years reported). P/E = sum of market cap / sum of net income for names with that year\'s profit.',
 'Free-float profit = net income x free float %, the way the index holds the stocks. Helper columns AB-AI hold the matched sums so you can trace each growth rate.'],22)
cols=['Call unit','Sector row (Sai)','Names','Index wt %','Growth FY27 %','Growth FY28 %','Growth FY29 %','CAGR FY27-29 %','FF growth FY28 %','FF growth FY29 %','FF CAGR FY27-29 %',
      'P/E FY27 (today\'s mkt cap / FY27E NI)','Trailing P/E FY24','Trailing P/E FY25','Trailing P/E FY26','Avg FY24-26','Avg P/E FY16-24 (Sai)','History window used','NI CAGR FY16-24 % (Sai)',
      'EBITDA margin FY26 % (NSE200)','EBITDA margin FY28E % (NSE200)','Sai sheet growth FY28 %','Sai sheet growth FY29 %','Sai sheet index wt %','NI FY27 (INR mn)','Avg NI FY24-26',
      'h: FY27 NI (pairs 27-28)','h: FY28 NI (27-28)','h: FY28 NI (28-29)','h: FY29 NI (28-29)','h: FF FY27','h: FF FY28','h: FF FY28 (28-29)','h: FF FY29']
header(ws,5,cols,60)
explain(ws,6,['','','Incld = 1','FF mkt cap share','Matched names','','','((1+FY28)(1+FY29))^0.5 - 1','On free-float profit','','','Today\'s price on the year ending Mar-27','Mar-24 mkt cap / FY24 NI','','','The recent history check','Blue: from SectorWts','Blue. FY24-26 where FY16-24 is distorted by losses','Blue: from SectorWts','Blue: Test 08','Blue: Test 08','For comparison','','','Base-effect rule','Base-effect rule','helper','','','','','','',''],62)
S0=7; S1=S0+len(UNITS)-1; SM=S1+1
def cond(r,mkt=False): return f'({RC("E")}=1)' if mkt else f'({RC("D")}=$A{r})*({RC("E")}=1)'
def SP(r,a,b,val,mkt=False,ff=False):
    x=f'SUMPRODUCT({cond(r,mkt)}*ISNUMBER({RC(a)})*ISNUMBER({RC(b)}),{RC(val)}'+(f',{RC("I")})' if ff else ')')
    return x
for i,u in enumerate(UNITS+['NSE100 market (bottom-up)']):
    r=S0+i; m=(i==len(UNITS))
    ws.cell(r,1,u if not m else u).font=B if m else Font()
    ws.cell(r,2,'' if m else GROUP[u])
    put(ws,r,3,f'=SUMPRODUCT({cond(r,m)})')
    put(ws,r,4,f'=SUMPRODUCT({cond(r,m)},{RC("H")})/SUMIFS({RC("H")},{RC("E")},1)*100','0.0')
    put(ws,r,5,f'=({SP(r,"N","O","O",m)}/{SP(r,"N","O","N",m)}-1)*100','0.0')
    put(ws,r,27,'='+SP(r,'O','P','O',m),'#,##0'); put(ws,r,28,'='+SP(r,'O','P','P',m),'#,##0')
    put(ws,r,29,'='+SP(r,'P','Q','P',m),'#,##0'); put(ws,r,30,'='+SP(r,'P','Q','Q',m),'#,##0')
    put(ws,r,31,'='+SP(r,'O','P','O',m,True),'#,##0'); put(ws,r,32,'='+SP(r,'O','P','P',m,True),'#,##0')
    put(ws,r,33,'='+SP(r,'P','Q','P',m,True),'#,##0'); put(ws,r,34,'='+SP(r,'P','Q','Q',m,True),'#,##0')
    put(ws,r,6,f'=(AB{r}/AA{r}-1)*100','0.0'); put(ws,r,7,f'=(AD{r}/AC{r}-1)*100','0.0')
    put(ws,r,8,f'=(SQRT((1+F{r}/100)*(1+G{r}/100))-1)*100','0.0')
    put(ws,r,9,f'=(AF{r}/AE{r}-1)*100','0.0'); put(ws,r,10,f'=(AH{r}/AG{r}-1)*100','0.0')
    put(ws,r,11,f'=(SQRT((1+I{r}/100)*(1+J{r}/100))-1)*100','0.0')
    put(ws,r,12,f'={SP(r,"O","G","G",m)}*1000/{SP(r,"O","G","O",m)}','0.0')
    for j,(hm,ni) in zip((13,14,15),(('S','L'),('T','M'),('U','N'))):
        put(ws,r,j,f'=IFERROR({SP(r,hm,ni,hm,m)}*1000/{SP(r,hm,ni,ni,m)},"n/a")','0.0')
    put(ws,r,16,f'=AVERAGE(M{r}:O{r})','0.0')
    if m:
        put(ws,r,17,f'={PP("mkt_hist_pe")}','0.0'); ws.cell(r,18,'both')
    else:
        put(ws,r,17,T[u][13],'0.0',BLUE,INP); put(ws,r,18,'FY24-26' if u in DIST else 'FY16-24',None,BLUE,INP)
        put(ws,r,19,T[u][7],'0',BLUE,INP)
        if u in N2:
            put(ws,r,20,round(N2[u]['m26']*100,1),'0.0',BLUE,INP); put(ws,r,21,round(N2[u]['m28']*100,1),'0.0',BLUE,INP)
        else:
            put(ws,r,20,'n/a (no EBITDA)',None,BLUE,INP); put(ws,r,21,'n/a',None,BLUE,INP)
        put(ws,r,22,T[u][11],'0',BLUE); put(ws,r,23,T[u][12],'0',BLUE); put(ws,r,24,T[u][4],'0.0',BLUE)
    put(ws,r,25,f'=SUMPRODUCT({cond(r,m)},{RC("O")})','#,##0')
    put(ws,r,26,f'=(SUMPRODUCT({cond(r,m)},{RC("L")})+SUMPRODUCT({cond(r,m)},{RC("M")})+SUMPRODUCT({cond(r,m)},{RC("N")}))/3','#,##0')
for j in range(1,35): ws.cell(SM,j).fill=SEC
widths(ws,[30,20,6,7]+[8]*7+[10,8,8,8,8,9,10,9,9,9,8,8,8,11,11]+[11]*8)
ws.freeze_panes='B7'
SR={u:S0+i for i,u in enumerate(UNITS)}

# =============== Macro ===============
ws=wb.create_sheet('Macro')
box(ws,['Macro: how our 2027 view hits each sector (check 4)',
 'Exposure (blue) = does the sector gain (+1) or lose (-1) if this happens? View (bottom row, from Parameters) = do we expect it? Score = sign of the sum of exposure x view. Change a view in Parameters and every macro score moves.',
 'Exposures are judgment, one reason each (column H). We kept them to first-order effects we can name.'],8)
DRV=[('view_rates','RBI keeps tightening'),('view_rupee','Rupee stays weak'),('view_crude','Crude eases'),('view_consumer','Consumer pushback'),('view_capex','Govt capex constrained')]
header(ws,5,['Call unit']+[d[1] for d in DRV]+['Macro score','Why these exposures'])
explain(ws,6,['','-1 rate-sensitive borrowers or demand','+1 exporters','+1 crude users, -1 producers','-1 consumer-facing','-1 govt order books','sign(sum of exposure x view)',''],40)
EXP={'Core IT':({'view_rupee':1},'Earns in dollars, costs in rupees.'),
'Digital Services':({'view_consumer':-1},'Eternal (86% of weight) is consumer spending on food and quick commerce.'),
'OMCs':({},'Lower crude should widen marketing margins, but Test 01 found the government takes the first slice through excise. Net 0.'),
'Ex-OMCs':({'view_crude':-1},'Reliance refining and ONGC/Coal India realisations fall with crude.'),
'Banks':({},'Hikes reprice floating-rate loans up first (good for margins) but slow credit growth and raise credit costs. Net 0.'),
'Real Estate':({'view_rates':-1},'Housing demand is mortgage-rate-sensitive.'),
'Other financials':({'view_rates':-1},'NBFCs borrow wholesale; funding costs rise with hikes faster than loan yields.'),
'Consumer Staples':({'view_crude':1,'view_consumer':-1},'Cheaper packaging and inputs if crude eases; volumes at risk after price hikes. Offset.'),
'Industrials':({'view_capex':-1},'L&T, BEL, HAL and the power-equipment names depend on government orders.'),
'Autos':({'view_rates':-1,'view_consumer':-1},'Auto loans; the tax-cut-led buying cycle has played out.'),
'Discretionary ex-autos (incl. durables)':({'view_consumer':-1},'Titan, Trent, Indian Hotels: discretionary spending.'),
'Media/Telecom':({},'Subscription revenue; no first-order link to our macro views.'),
'Cement':({'view_crude':1,'view_capex':-1},'Fuel and freight are a third of costs; demand leans on government infrastructure.'),
'Chemicals':({'view_crude':1},'Asian Paints (57% of weight) and Pidilite buy crude-linked raw materials.'),
'Metals':({},'Prices follow global steel and aluminium cycles (China), not our India views.'),
'Utilities':({'view_rates':-1},'Capex-heavy, leveraged balance sheets; higher cost of capital.'),
'Health Care':({'view_rupee':1},'Large US generics exports.')}
for i,u in enumerate(UNITS):
    r=7+i; ws.cell(r,1,u)
    for j,(k,_) in enumerate(DRV,2): put(ws,r,j,EXP[u][0].get(k,0),SC,BLUE,INP)
    put(ws,r,7,f'=SIGN(SUMPRODUCT(B{r}:F{r},$B${7+len(UNITS)}:$F${7+len(UNITS)}))',SC,B)
    c=ws.cell(r,8,EXP[u][1]); c.alignment=WRAP
MV=7+len(UNITS); ws.cell(MV,1,'View (from Parameters)').font=B
for j,(k,_) in enumerate(DRV,2): put(ws,MV,j,f'={PP(k)}',SC,B,SEC)
widths(ws,[30,12,12,12,12,12,10,80])
MR={u:7+i for i,u in enumerate(UNITS)}

# =============== Checks ===============
ws=wb.create_sheet('Checks')
box(ws,['Checks: the four tests for each sector, with every input visible',
 'Scores are +1 (helps an Over), 0 or -1 (helps an Under). Each check has a main measure and a robustness measure; with the Parameters switches on, a score counts only if both agree.',
 'Growth (B-J): sector CAGR vs market CAGR, on full profits and on free-float profits. Valuation (K-T): how far today\'s P/E sits from the sector\'s own history, minus the same for the market, on two history windows. Estimate risk (U-AA): FY28 growth vs own FY16-24 history and the FY28 margin ask. Macro (AB): from the Macro sheet.'],28)
hdr=['Call unit','CAGR FY27-29 %','Market CAGR %','Gap, pp','Score (full profit)','FF CAGR %','Market FF CAGR %','FF gap, pp','Score (FF profit)','GROWTH SCORE',
 'P/E FY27','History window','History P/E','Own gap %','Market gap % (same window)','Relative gap, pp','Score (main window)','Relative gap on FY24-26, pp','Score (FY24-26)','VALUATION SCORE',
 'FY28 growth %','Own FY16-24 CAGR %','FY28 minus history, pp','Margin FY26 %','Margin FY28E %','Margin ask, pp','ESTIMATE RISK SCORE','MACRO SCORE']
header(ws,5,hdr,58)
explain(ws,6,['','Sectors H','Market row','B - C','+1 if >= growth_thr, -1 if <= -growth_thr','Sectors K','','F - G','Same rule','If growth_both = Yes: counts only when E = I, else 0',
 'Sectors L','Sectors R','FY16-24 avg (Sai) or FY24-26 avg (company data)','K / M - 1','Market P/E FY27 / market history - 1','N - O. Negative = de-rated more than the market','+1 if <= -val_thr, -1 if >= val_thr','Same, always FY24-26','','If val_both = Yes: counts only when Q = S, else 0',
 'Sectors F','Sectors S','U - V','NSE200','NSE200','Y - X','-1 if W >= est_growth_gap or Z > est_margin; +1 if neither and margin flat or lower (financials: fin_margin_pass); else 0','Macro G'],96)
for i,u in enumerate(UNITS):
    r=7+i; s=SR[u]
    ws.cell(r,1,u)
    put(ws,r,2,f'=Sectors!H{s}','0.0'); put(ws,r,3,f'=Sectors!H${SM}','0.0'); put(ws,r,4,f'=B{r}-C{r}','+0.0;-0.0;0.0')
    put(ws,r,5,f'=IF(D{r}>={PP("growth_thr")},1,IF(D{r}<=-{PP("growth_thr")},-1,0))',SC)
    put(ws,r,6,f'=Sectors!K{s}','0.0'); put(ws,r,7,f'=Sectors!K${SM}','0.0'); put(ws,r,8,f'=F{r}-G{r}','+0.0;-0.0;0.0')
    put(ws,r,9,f'=IF(H{r}>={PP("growth_thr")},1,IF(H{r}<=-{PP("growth_thr")},-1,0))',SC)
    put(ws,r,10,f'=IF({PP("growth_both")}="Yes",IF(E{r}=I{r},E{r},0),E{r})',SC,B)
    put(ws,r,11,f'=Sectors!L{s}','0.0'); put(ws,r,12,f'=Sectors!R{s}')
    put(ws,r,13,f'=IF(L{r}="FY24-26",Sectors!P{s},Sectors!Q{s})','0.0')
    put(ws,r,14,f'=(K{r}/M{r}-1)*100','+0;-0;0')
    put(ws,r,15,f'=(Sectors!L${SM}/IF(L{r}="FY24-26",Sectors!P${SM},Sectors!Q${SM})-1)*100','+0.0;-0.0;0.0')
    put(ws,r,16,f'=N{r}-O{r}','+0.0;-0.0;0.0')
    put(ws,r,17,f'=IF(P{r}<=-{PP("val_thr")},1,IF(P{r}>={PP("val_thr")},-1,0))',SC)
    put(ws,r,18,f'=((K{r}/Sectors!P{s}-1)-(Sectors!L${SM}/Sectors!P${SM}-1))*100','+0.0;-0.0;0.0')
    put(ws,r,19,f'=IF(R{r}<=-{PP("val_thr")},1,IF(R{r}>={PP("val_thr")},-1,0))',SC)
    put(ws,r,20,f'=IF({PP("val_both")}="Yes",IF(Q{r}=S{r},Q{r},0),Q{r})',SC,B)
    put(ws,r,21,f'=Sectors!F{s}','0.0'); put(ws,r,22,f'=Sectors!S{s}','0'); put(ws,r,23,f'=U{r}-V{r}','+0.0;-0.0;0.0')
    put(ws,r,24,f'=Sectors!T{s}','0.0'); put(ws,r,25,f'=Sectors!U{s}','0.0'); put(ws,r,26,f'=IF(ISNUMBER(X{r}),Y{r}-X{r},"n/a")','+0.0;-0.0;0.0')
    put(ws,r,27,f'=IF(OR(W{r}>={PP("est_growth_gap")},AND(ISNUMBER(Z{r}),N(Z{r})>{PP("est_margin")})),-1,IF(OR(AND(ISNUMBER(Z{r}),N(Z{r})<=0),AND(NOT(ISNUMBER(Z{r})),{PP("fin_margin_pass")}="Yes")),1,0))',SC,B)
    put(ws,r,28,f'=Macro!G{MR[u]}',SC,B)
for col in (10,20,27,28):
    for r in range(5,7+len(UNITS)): ws.cell(r,col).fill=SEC if r>6 else H
widths(ws,[30]+[8]*27)
ws.freeze_panes='B7'
KR={u:7+i for i,u in enumerate(UNITS)}

# =============== Company_factors ===============
ws=wb.create_sheet('Company_factors')
box(ws,['Company factors: is the sector call really a call on one or two names, or on a one-off?',
 'For each sector: who carries the weight, who carries the growth, and whether the growth score survives without that name (one-name test). Then three tests for one-offs that make FY27-based numbers misleading: base effect (FY27 profit collapsed), ramp (losses turning to profits), peak (P/E low because profit is at a peak). A Fail changes the score in the Calls sheet, as set in Parameters.',
 'Column R is our note on the company specifics, the things a formula would miss.'],18)
header(ws,5,['Call unit','Names','Biggest weight','Its share of sector weight %','Adds most FY27-29 profit','Its share of the increase %','CAGR without it %','Growth score without it','One-name test',
 'FY27 NI vs FY24-26 avg %','Base-effect test','P/E FY27','Ramp test','FY27 growth %','CAGR vs market, pp','Peak test','Rules that change scores','Company specifics (our note)'],58)
explain(ws,6,['','Incld = 1','By free-float mkt cap','','Largest FY29 - FY27 profit','Of the sector\'s total increase','Matched sums less that name','Same threshold as check 1, full profits','Pass if the full-profit growth score is unchanged. Single-name sector: n/a',
 'Fail if below -base_drop','','Fail if above ramp_pe (only matters if growth +)','','Fail if FY27 growth above peak_g27 and CAGR below market (only matters if valuation +)','','','Applied in Calls',''],80)
NOTES={'Core IT':'Infosys is 41% of the weight, TCS adds most profit (37%). Growth is slow everywhere: no name grows above 11% a year FY27-29. LTIMindtree and Tech Mahindra FY27 jumps are recoveries.',
'Digital Services':'Eternal is 86% of the weight and 91% of the profit increase (FY27 Rs10.5bn to FY29 Rs54bn). Info Edge is 56% of the profit but 14% of the weight. Without Eternal, growth is 15%, close to the market.',
'OMCs':'BPCL and IOCL, 50/50 by weight. FY27 profit collapses 73% after a record FY26 (crude shock and fuel price policy). FY28-29 recover but stay below FY26.',
'Ex-OMCs':'Reliance is 86% of the weight, but ONGC is 30% of the profit with 6% of the weight. ONGC FY28 profit falls 23% (Rs564bn to Rs436bn), which drags sector growth to 0.7% a year. Reliance alone grows 7.9% a year, still below the market.',
'Banks':'HDFC Bank is a third of the weight and 27% of the increase; SBI is second. Eight banks, growth spread evenly (14-16% for most). PSU banks are 22% of profit.',
'Real Estate':'DLF is 60% of the weight and 69% of the profit increase. Lodha alone grows 15% a year, about the market. Two names only.',
'Other financials':'14 names. Bajaj Finance is the biggest weight (28%) and adds most (24%). LIC is 35% of the profit but 5% of the weight (10% free float); that is why free-float growth (15.7%) is above full-profit growth (13.2%). IRFC has no FY29 forecast and Bajaj Holdings none for FY27-29: both left out of growth.',
'Consumer Staples':'ITC is the biggest weight (26%) and adds most (32%), but its FY27 profit is 13% below FY26 (one-off FY26 gain), so ITC flatters FY28 growth. Nine names; without ITC growth is 13.4%, still in line.',
'Industrials':'12 names. L&T is a third of the weight. Adani Enterprises has no forecasts (left out). IndiGo lost Rs33bn in FY26, which inflates FY27 growth but not the FY27-29 CAGR. BEL and HAL are defence, also government-dependent.',
'Autos':'M&M is a third of the weight; Maruti adds most (27%). Tata Motors PV (demerged, Incld = 0) is left out; its FY26 profit was Rs7.9bn after Rs191bn in FY25. Hyundai India has 9% free float.',
'Discretionary ex-autos (incl. durables)':'Titan is half the weight and 56% of the increase. Trent and Indian Hotels make up the rest. Without Titan, growth is 19%, still above the market.',
'Media/Telecom':'Bharti Airtel only. Growth (27% a year) needs tariff hikes; the FY28 margin rises 2pp in NSE200 consensus.',
'Cement':'UltraTech is 41% of the weight and 60% of the increase. Grasim is a holding company (UltraTech, VI, chemicals). Without UltraTech, growth is 15.7%, still above the full-profit market but not the free-float one.',
'Chemicals':'Asian Paints is 57% of the weight: this is mostly a paints call. Asian Paints FY27 jumps 28% after two flat years. Without it growth is 18%.',
'Metals':'Tata Steel adds half the increase. FY27 profit jumps 69% (Tata, JSW, Hindalco on prices); FY28-29 then flat. Hindustan Zinc has 9% free float.',
'Utilities':'NTPC is the biggest weight (21%); Adani Power adds most (28%). GAIL FY27 doubles then falls 20% in FY28 (gas marketing). Four Adani/Tata/JSW names are 40% of the weight.',
'Health Care':'Eight names; Sun Pharma is the biggest (26%). Growth is broad: without Sun it is still 23%. Zydus FY27 dips 18% (one-off), Torrent FY28 jumps 40% (JB Chemicals deal).'}
for i,u in enumerate(UNITS):
    r=7+i; s=SR[u]; k=KR[u]
    ws.cell(r,1,u)
    put(ws,r,2,f'=Sectors!C{s}')
    put(ws,r,3,f'=INDEX({RC("A")},MATCH(A{r}&"|w1",{RC("AA")},0))')
    put(ws,r,4,f'=INDEX({RC("H")},MATCH(A{r}&"|w1",{RC("AA")},0))/SUMIFS({RC("H")},{RC("D")},A{r},{RC("E")},1)*100','0')
    put(ws,r,5,f'=INDEX({RC("A")},MATCH(A{r}&"|1",{RC("Y")},0))')
    put(ws,r,6,f'=INDEX({RC("W")},MATCH(A{r}&"|1",{RC("Y")},0))/SUMIFS({RC("W")},{RC("D")},A{r})*100','0')
    idx=f'MATCH(A{r}&"|1",{RC("Y")},0)'
    put(ws,r,7,f'=IFERROR((SQRT(((Sectors!AB{s}-INDEX({RC("P")},{idx}))/(Sectors!AA{s}-INDEX({RC("O")},{idx})))*((Sectors!AD{s}-INDEX({RC("Q")},{idx}))/(Sectors!AC{s}-INDEX({RC("P")},{idx}))))-1)*100,"n/a")','0.0')
    put(ws,r,8,f'=IF(ISNUMBER(G{r}),IF(G{r}-Checks!C{k}>={PP("growth_thr")},1,IF(G{r}-Checks!C{k}<=-{PP("growth_thr")},-1,0)),"n/a")',SC)
    put(ws,r,9,f'=IF(H{r}="n/a","n/a",IF(H{r}=Checks!E{k},"Pass","Fail"))')
    put(ws,r,10,f'=(Sectors!Y{s}/Sectors!Z{s}-1)*100','+0;-0;0')
    put(ws,r,11,f'=IF(J{r}<-{PP("base_drop")},"Fail","Pass")')
    put(ws,r,12,f'=Sectors!L{s}','0'); put(ws,r,13,f'=IF(L{r}>{PP("ramp_pe")},"Fail","Pass")')
    put(ws,r,14,f'=Sectors!E{s}','0'); put(ws,r,15,f'=Checks!D{k}','+0.0;-0.0;0.0')
    put(ws,r,16,f'=IF(AND(N{r}>{PP("peak_g27")},O{r}<0),"Fail","Pass")')
    put(ws,r,17,f'=TRIM(IF(K{r}="Fail","Base effect: checks 1-3 set to 0. ","")&IF(AND(I{r}="Fail",{PP("one_name")}="Yes",Checks!J{k}<>0),"One-name: growth set to 0. ","")&IF(AND(M{r}="Fail",Checks!J{k}>0),"Ramp: growth + not counted. ","")&IF(AND(P{r}="Fail",Checks!T{k}>0),"Peak: valuation + not counted. ",""))')
    c=ws.cell(r,18,NOTES[u]); c.alignment=WRAP; ws.row_dimensions[r].height=58
for r in range(7,7+len(UNITS)):
    for c in (1,):
        ws.cell(r,c).alignment=WRAP
widths(ws,[26,6,10,8,10,8,8,8,8,9,8,7,7,7,8,7,26,80])
ws.freeze_panes='B7'
FR={u:7+i for i,u in enumerate(UNITS)}

# =============== Calls ===============
ws=wb.create_sheet('Calls')
box(ws,['Calls: scores after the rules, net score, stance and tilt',
 'Read across: the four check scores (C-F), the same after the special-case rules (G-J), any override (L-M; none used), net score and stance (N-O), then the tilt: size from the score (P), capped (Q-R), balanced so Overs and Unders cancel (S-W), and the reco weight (X).',
 'Reasons (column AD) are written from the numbers in this version. If you change a parameter, the scores and tilts move but the reasons do not: re-read them.'],30)
header(ws,5,['Call unit','Index wt %','Growth','Valuation','Estimate risk','Macro','Growth used','Valuation used','Est. risk used','Macro used','Rules applied',
 'Override net score','Override reason','NET SCORE','STANCE 2027','Tilt from score, pp','Cap, pp','After cap','Balanced','Rounded','Size','Rounding fix','TILT 2027, pp','RECO WT 2027 %',
 'Sai sheet index wt %','Last yr stance','Last yr reco wt %','Change vs last year','Sector row (Sai)','Reason'],58)
explain(ws,6,['','Sectors D (free-float, from company data)','Checks J','Checks T','Checks AA','Checks AB','After rules (Company_factors)','','','','Company_factors Q','Blank = none. A number here replaces the net score','Required if L is used','G+H+I+J, or L','>=1 Over, 0 Equal, <=-1 Under',
 'tilt1 / tilt2 / tilt3 by size of net','Index wt / cap_frac, rounded down','','Bigger side scaled down so they cancel','To 0.1pp','|T|','Leftover from rounding, put on the largest tilt','T + V','B + W','For reference','Jan 2026','Jan 2026','','','Plain English, with the numbers'],80)
REASON={
'Core IT':'Slowest growth in the index (5.7% a year vs 12.3%), but it has de-rated far more than the market on both history windows (18.0x FY27 vs 22.8x FY16-24 average) and FY28 asks for nothing it has not delivered before. A weak rupee helps. Over, but a small tilt for the largest Over by weight.',
'Digital Services':'Eternal is 86% of the weight and 91% of the profit growth; without it growth is in line, so the growth + does not count. At 200x FY27 profit it is dearer vs its recent history than the market, FY28 needs margins up 4pp, and it is consumer spending. Under.',
'OMCs':'FY27 profit is 65% below the FY24-26 average, so FY28 growth (+89%) is a bounce and the FY27 P/E is on trough profit: checks 1-3 are not readable. Macro is 0 (the government takes the first slice of lower crude, Test 01). Equal. Last year Over.',
'Ex-OMCs':'Growth is close to zero (0.7% a year) because ONGC profit falls 23% in FY28; even Reliance alone grows only 7.9%. Cheap on both windows (12.1x vs 15.8x), but lower crude cuts refining and upstream realisations. Under.',
'Banks':'Growth 14.5% vs the market\'s 12.3%, inside the band. Banks have re-rated against the market (14.9x FY27 vs 13.9x FY24-26 while the market fell 9% below its own), which scores -. Estimate risk is low: FY28 +15% is below their history and there is no margin to stretch. Net 0: Equal at 27.5%.',
'Real Estate':'Growth is 22% a year, but DLF is 69% of it; Lodha alone grows at the market rate, so growth does not count. Still de-rated on both windows (35x vs 50x), and consensus has margins falling. Rate hikes hurt. Over, capped at a third of its 0.6% weight.',
'Other financials':'Growth in line (13.2%; 15.7% on free float, where LIC counts less). De-rated more than the market on both windows (15.4x vs 18.4x) and FY28 growth (+11%) is below its history. NBFC funding costs rise with RBI hikes. Net +1: Over. Last year Under.',
'Consumer Staples':'Growth and valuation in line with the market. Consensus already has FY28 margins 1.2pp below FY26 and FY28 growth close to history, so there is little to downgrade. Net +1: Over, the kind of earnings to hold in a downgrade year. Last year Under.',
'Industrials':'Growth well above the market (22% a year) and the cleanest structural story, but FY28 +27% is 11pp above its own history (-). Valuation depends on the window: dearer than FY16-24, in line with FY24-26, so it does not score. Net 0: Equal. Turns Under if Sai sets the capex view to constrained. Last year Over (+2.4pp).',
'Autos':'Growth above the market on full profits (+5.2pp) but not on free-float (+2.8pp), so it does not count. Barely de-rated (31x vs 32x history) while the market fell 10%, FY28 +21% is 9pp above history with margins up, and rate hikes and consumer pushback both hurt. Net -3: Under.',
'Discretionary ex-autos (incl. durables)':'Growth above the market even without Titan (19%). Deeply de-rated (64x vs 86x history) and consensus has FY28 margins falling, so growth is not margin-led. Consumer pushback is the risk. Net +2: Over.',
'Media/Telecom':'Bharti only. The fastest growth (27% a year) and de-rated on its recent history (33x vs 51x FY24-26). Against: FY28 needs tariff hikes (margin +2pp, growth 20pp above history). Net +1: Over. Last year Equal.',
'Cement':'Growth above the market on full profits but not on free-float (+2.5pp), so it does not count. Valuation depends on the window (dearer than FY16-24, cheaper than FY24-26). Lower crude cuts fuel and freight costs. Net +1: Over, small. Last year Under.',
'Chemicals':'Mostly Asian Paints (57%). Growth not clearly above the market on free float (+0.6pp); valuation in line with its usual place; FY28 asks no more than history. Lower crude cuts paint raw material costs. Net +1: Over. Last year Under.',
'Metals':'FY27 profit jumps 69% on prices, then growth is near zero (2.5%, 5.8%). The low P/E (11x) is on that peak, so the valuation + does not count. FY28 margin is 1.6pp above FY26. Net -2: Under. Last year Equal.',
'Utilities':'Slow growth (8.5% a year), the biggest FY28 margin ask of any sector (+3.1pp), and rate hikes raise the cost of capital for leveraged capex. Valuation depends on the window (dearer than FY16-24, in line with FY24-26). Net -3: Under, with autos the largest Under. Last year Equal.',
'Health Care':'Growth is broad and above the market (21% a year), and a weak rupee helps. But the laggard trade has worked: 46x FY27 vs 32x FY16-24 history while the market de-rated, and FY28 +27% is 16pp above its own history. Net 0: Equal. Last year Over.'}
for i,u in enumerate(UNITS):
    r=7+i; s=SR[u]; k=KR[u]; f=FR[u]
    ws.cell(r,1,u)
    put(ws,r,2,f'=Sectors!D{s}','0.0')
    put(ws,r,3,f'=Checks!J{k}',SC); put(ws,r,4,f'=Checks!T{k}',SC); put(ws,r,5,f'=Checks!AA{k}',SC); put(ws,r,6,f'=Checks!AB{k}',SC)
    base=f'Company_factors!K{f}="Fail"'
    put(ws,r,7,f'=IF({base},0,IF(AND({PP("one_name")}="Yes",Company_factors!I{f}="Fail"),0,IF(AND(Company_factors!M{f}="Fail",C{r}>0),0,C{r})))',SC)
    put(ws,r,8,f'=IF({base},0,IF(AND(Company_factors!P{f}="Fail",D{r}>0),0,D{r}))',SC)
    put(ws,r,9,f'=IF({base},0,E{r})',SC); put(ws,r,10,f'=F{r}',SC)
    put(ws,r,11,f'=Company_factors!Q{f}')
    put(ws,r,12,None,SC,BLUE,INP); put(ws,r,13,None,None,BLUE,INP)
    put(ws,r,14,f'=IF(ISNUMBER(L{r}),L{r},G{r}+H{r}+I{r}+J{r})',SC,B)
    put(ws,r,15,f'=IF(N{r}>=1,"Over",IF(N{r}<=-1,"Under","Equal"))',None,B)
    put(ws,r,16,f'=SIGN(N{r})*IF(ABS(N{r})=0,0,IF(ABS(N{r})=1,{PP("tilt1")},IF(ABS(N{r})=2,{PP("tilt2")},{PP("tilt3")})))','+0.00;-0.00;0')
    put(ws,r,17,f'=ROUNDDOWN(B{r}/{PP("cap_frac")},1)','0.0')
    put(ws,r,18,f'=SIGN(P{r})*MIN(ABS(P{r}),Q{r})','+0.00;-0.00;0')
    put(ws,r,19,f'=IF(R{r}>0,R{r}*MIN(1,$R${S1+3}/$R${S1+2}),IF(R{r}<0,R{r}*MIN(1,$R${S1+2}/$R${S1+3}),0))','+0.00;-0.00;0')
    put(ws,r,20,f'=ROUND(S{r},1)','+0.0;-0.0;0')
    put(ws,r,21,f'=ABS(T{r})','0.0')
    put(ws,r,22,f'=IF(ROW()-6=MATCH(MAX($U$7:$U${S1}),$U$7:$U${S1},0),-SUM($T$7:$T${S1}),0)','+0.0;-0.0;0')
    put(ws,r,23,f'=T{r}+V{r}','+0.0;-0.0;0',B)
    put(ws,r,24,f'=B{r}+W{r}','0.0',B)
    put(ws,r,25,T[u][4],'0.0',BLUE); put(ws,r,26,T[u][5],None,BLUE); put(ws,r,27,T[u][6],'0.0',BLUE)
    put(ws,r,28,f'=IF(Z{r}=O{r},"No change",IF(ISERROR(MATCH(Z{r},{{"Under","Equal","Over"}},0)),"Was "&Z{r},IF(MATCH(O{r},{{"Under","Equal","Over"}},0)>MATCH(Z{r},{{"Under","Equal","Over"}},0),"Upgrade","Downgrade")))')
    ws.cell(r,29,GROUP[u])
    c=ws.cell(r,30,REASON[u]); c.alignment=WRAP; ws.row_dimensions[r].height=72
tr=S1+1
ws.cell(tr,1,'Total').font=B
put(ws,tr,2,f'=SUM(B7:B{S1})','0.0',B); put(ws,tr,23,f'=SUM(W7:W{S1})','+0.0;-0.0;0',B); put(ws,tr,24,f'=SUM(X7:X{S1})','0.0',B)
ws.cell(tr+1,17,'Sum of Overs after cap'); put(ws,tr+1,18,f'=SUMIF(R7:R{S1},">0")','0.00')
ws.cell(tr+2,17,'Sum of Unders after cap'); put(ws,tr+2,18,f'=-SUMIF(R7:R{S1},"<0")','0.00')
ws.cell(tr+3,17,'Check: tilts add to 0'); put(ws,tr+3,18,f'=IF(ABS(W{tr})<0.001,"OK","CHECK")',None,B)
for j in (14,15,23,24):
    for r in range(7,S1+1): ws.cell(r,j).fill=SEC
widths(ws,[26,7,7,8,8,7,7,8,8,7,26,8,14,8,9,8,6,7,8,7,5,7,8,8,7,9,8,11,14,90])
ws.freeze_panes='B7'
CR={u:7+i for i,u in enumerate(UNITS)}

# =============== For_SectorWts (paste into Sai's sheet) ===============
ws=wb.create_sheet('For_SectorWts')
box(ws,['For_SectorWts: the calls in the row order of Sai\'s SectorWts sheet',
 'Sub-sector rows come straight from Calls. Sector rows add their sub-sectors: weight and tilt are sums; stance is Over/Under if the summed tilt is 0.1pp or more either way, else Equal, with "split" where the sub-sectors disagree.'],8)
header(ws,4,['SectorWts row','Level','Index wt %','Weight Stance 2027','Tilt, pp','Reco Weight 2027 %','Last yr stance','Last yr reco wt %'])
SUBS={}; cur=None
for t in TL:
    if t[1]==1: cur=t[0]; SUBS[cur]=[]
    else: SUBS[cur].append(t[0])
r=5
for t in TL:
    n=t[0]
    ws.cell(r,1,n if t[1]==1 else '   '+n); ws.cell(r,2,t[1])
    if n in CR:
        q=CR[n]; put(ws,r,3,f'=Calls!B{q}','0.0'); put(ws,r,4,f'=Calls!O{q}'); put(ws,r,5,f'=Calls!W{q}','+0.0;-0.0;0'); put(ws,r,6,f'=Calls!X{q}','0.0')
    else:
        qs=[CR[s] for s in SUBS[n]]
        put(ws,r,3,'='+'+'.join(f'Calls!B{q}' for q in qs),'0.0'); put(ws,r,5,'='+'+'.join(f'Calls!W{q}' for q in qs),'+0.0;-0.0;0')
        put(ws,r,6,'='+'+'.join(f'Calls!X{q}' for q in qs),'0.0')
        same='AND('+','.join(f'Calls!O{q}=Calls!O{qs[0]}' for q in qs[1:])+')'
        put(ws,r,4,f'=IF(E{r}>=0.1,"Over",IF(E{r}<=-0.1,"Under","Equal"))&IF({same},""," (split)")')
    ws.cell(r,7,t[5]); put(ws,r,8,t[6],'0.0')
    if t[1]==1:
        for j in range(1,9): ws.cell(r,j).fill=SEC
        ws.cell(r,1).font=B
    r+=1
ws.cell(r,1,'Total').font=B; put(ws,r,3,f'=SUMIF(B5:B{r-1},1,C5:C{r-1})','0.0',B); put(ws,r,5,f'=SUMIF(B5:B{r-1},1,E5:E{r-1})','+0.0;-0.0;0',B); put(ws,r,6,f'=SUMIF(B5:B{r-1},1,F5:F{r-1})','0.0',B)
widths(ws,[40,6,9,18,8,10,12,10])

# =============== Worked example: Utilities ===============
ws=wb.create_sheet('Worked_example')
u='Utilities'; s=SR[u]; k=KR[u]; f=FR[u]; q=CR[u]
box(ws,['Worked example: Utilities, from company data to reco weight',
 'Every value in column B is a live formula pointing at the sheet named in column C. Follow it down to see how one call is made.'],4)
header(ws,4,['Step','Value','Where it comes from','What it means'])
W=[('1. Names in the sector',f'=Sectors!C{s}','Sectors C','Adani Power, Adani Energy Solutions, Adani Green, GAIL, JSW Energy, NTPC, Power Grid, Tata Power.','0'),
('2. Index weight %',f'=Sectors!D{s}','Sectors D','Free-float market cap share of the NSE100.','0.0'),
('3. Profit growth FY28 %',f'=Sectors!F{s}','Sectors F','Sum of FY28 net income / sum of FY27, names with both.','0.0'),
('4. Profit growth FY29 %',f'=Sectors!G{s}','Sectors G','','0.0'),
('5. CAGR FY27-29 %',f'=Sectors!H{s}','Sectors H','((1+FY28)(1+FY29))^0.5 - 1','0.0'),
('6. Market CAGR %',f'=Checks!C{k}','Sectors H, market row','All 99 names added up the same way.','0.0'),
('7. Growth score',f'=Checks!J{k}','Checks J','Gap is below -3pp on both full and free-float profits: -1.','+0;-0;0'),
('8. P/E FY27 (x)',f'=Checks!K{k}','Checks K','Today\'s market cap / FY27E net income.','0.0'),
('9. Own FY16-24 average P/E (x)',f'=Checks!M{k}','Sectors Q (Sai)','','0.0'),
('10. Own gap %',f'=Checks!N{k}','Checks N','How far above its own history.','+0;-0;0'),
('11. Market gap %',f'=Checks!O{k}','Checks O','The market is below its own history.','+0.0;-0.0;0.0'),
('12. Relative gap, pp (main)',f'=Checks!P{k}','Checks P','Dearer vs history than the market by this much: -1 on this window.','+0.0;-0.0;0.0'),
('13. Relative gap, pp (FY24-26)',f'=Checks!R{k}','Checks R','On the recent window it is in line: 0.','+0.0;-0.0;0.0'),
('14. Valuation score',f'=Checks!T{k}','Checks T','The two windows disagree, so it does not count.','+0;-0;0'),
('15. FY28 growth minus own FY16-24 CAGR, pp',f'=Checks!W{k}','Checks W','Below its history: passes.','+0.0;-0.0;0.0'),
('16. FY28E margin minus FY26, pp',f'=Checks!Z{k}','Checks Z (NSE200)','More than 1pp: fails.','+0.0;-0.0;0.0'),
('17. Estimate risk score',f'=Checks!AA{k}','Checks AA','','+0;-0;0'),
('18. Macro score',f'=Checks!AB{k}','Macro G','Exposed to RBI hikes (-1) and we expect hikes (+1): -1.','+0;-0;0'),
('19. Rules applied',f'=Calls!K{q}','Company_factors Q','None: no base effect, ramp or peak, and the growth score survives without Adani Power.',None),
('20. Net score',f'=Calls!N{q}','Calls N','-1 + 0 - 1 - 1','+0;-0;0'),
('21. Stance',f'=Calls!O{q}','Calls O','',None),
('22. Tilt from score, pp',f'=Calls!P{q}','Calls P','Net of 3 or more: tilt3.','+0.0;-0.0;0'),
('23. Tilt after cap and balancing, pp',f'=Calls!W{q}','Calls W','Cap is a third of the weight (1.5pp), not binding. Unders are scaled to match the Overs.','+0.0;-0.0;0'),
('24. Reco weight 2027 %',f'=Calls!X{q}','Calls X','Index weight + tilt.','0.0')]
for i,(a,b,c,d,fmt) in enumerate(W):
    r=5+i; ws.cell(r,1,a); put(ws,r,2,b,fmt,B); ws.cell(r,3,c); x=ws.cell(r,4,d); x.alignment=WRAP
widths(ws,[42,12,26,90])

# =============== Compare_v4 ===============
ws=wb.create_sheet('Compare_v4')
box(ws,['Compare_v4: what moved from v4 (sector-level data, 13:45 IST) to v5 (company-level data, rules instead of overrides)',
 'v4 workbook kept in archive/sector-weights_v4_14dec.xlsx.'],7)
header(ws,4,['Call unit','v4 stance','v4 tilt','v5 stance','v5 tilt','Change in tilt','Why it moved'])
V4={'Core IT':('Over',0.6),'Digital Services':('Under',-0.4),'OMCs':('Equal',0),'Ex-OMCs':('Under',-0.4),'Banks':('Equal',0),'Real Estate':('Over',0.2),
'Other financials':('Over',0.3),'Consumer Staples':('Over',0.6),'Industrials':('Equal',0),'Autos':('Under',-0.6),'Discretionary ex-autos (incl. durables)':('Over',0.6),
'Media/Telecom':('Over',0.4),'Cement':('Equal',0),'Chemicals':('Over',0.3),'Metals':('Under',-0.6),'Utilities':('Under',-1.0),'Health Care':('Equal',0)}
WHY={'Core IT':'Same call. Smaller tilt: v4 sized it by hand to fund others; v5 sizes every tilt from the score (net +1 = 0.4pp).',
'Digital Services':'Bigger Under: macro now counts consumer exposure (Eternal), net -3 instead of -1 after the growth override.',
'OMCs':'Same call; now from the base-effect rule instead of a judgment override.',
'Ex-OMCs':'Same; small scaling.',
'Banks':'Same stance. Valuation now scored on the FY24-26 window from company data (v4: n/a) and says banks re-rated (-); estimate risk + offsets it.',
'Real Estate':'Same, capped.',
'Other financials':'Same stance, tilt sized from the score.',
'Consumer Staples':'Same stance, smaller tilt (sized from the score).',
'Industrials':'Same stance; now from the rule that valuation must agree on both windows, not a judgment override.',
'Autos':'Bigger Under: growth no longer counts + (fails on free-float profits).',
'Discretionary ex-autos (incl. durables)':'Same.',
'Media/Telecom':'Same; valuation now on FY24-26 company history instead of P/E-to-growth.',
'Cement':'Equal to small Over: valuation no longer - (the windows disagree) and the macro sheet counts cheaper fuel and freight.',
'Chemicals':'Same stance; growth + dropped (free float), macro + added (paint raw materials).',
'Metals':'Same; now from the peak rule instead of an override on size.',
'Utilities':'Same stance; valuation no longer counts (windows disagree), still net -3; scaled to balance.',
'Health Care':'Same.'}
for i,u in enumerate(UNITS):
    r=5+i; q=CR[u]
    ws.cell(r,1,u); ws.cell(r,2,V4[u][0]); put(ws,r,3,V4[u][1],'+0.0;-0.0;0')
    put(ws,r,4,f'=Calls!O{q}'); put(ws,r,5,f'=Calls!W{q}','+0.0;-0.0;0'); put(ws,r,6,f'=E{r}-C{r}','+0.0;-0.0;0')
    x=ws.cell(r,7,WHY[u]); x.alignment=WRAP
widths(ws,[30,9,7,9,7,8,100])

# =============== Sensitivity ===============
ws=wb.create_sheet('Sensitivity')
box(ws,['Sensitivity: change one parameter at a time, recalculate, and see which calls move',
 'Computed, not guessed: each row is a full recalculation of this workbook with one Parameters cell changed (script /tmp sens run, results saved in raw/sensitivity_14dec.json). Re-run after any data change.'],6)
header(ws,4,['Parameter','Base value','Tested value','Stances that change','Tilts resized (same stance)','Read'])
if os.path.exists(HERE+'/raw/sensitivity_14dec.json'):
    basev={row[0]:row[1] for row in PR if row[1] is not None}
    READ={'view_crude':'The one assumption that moves most calls. Crude is the master variable of the outlook, so this is consistent.','val_both':'Industrials and cement hang on which history window you trust.','fin_margin_pass':'Banks and other financials depend on how we treat the missing margin test.','view_capex':'Set this once pillar 6 is done.','view_rupee':'Core IT and health care lean on the rupee.','val_thr':'Other financials is the marginal Over on valuation.'}
    for i,(k,v,ch,tch) in enumerate(json.load(open(HERE+'/raw/sensitivity_14dec.json'))):
        r=5+i; ws.cell(r,1,k); ws.cell(r,2,basev.get(k)); ws.cell(r,3,v)
        x=ws.cell(r,4,'; '.join(f"{SHORT.get(u,u)}: {a} to {b} ({c:+.1f} to {d:+.1f}pp)" for u,a,b,c,d in ch) if ch else 'None'); x.alignment=WRAP
        ws.cell(r,5,len(tch)); y=ws.cell(r,6,READ.get(k,'') if ch else ''); y.alignment=WRAP
widths(ws,[18,11,11,80,12,60])

# =============== Summary (front sheet) ===============
ws=wb.create_sheet('Summary',0)
ws.cell(1,1,'Sector calls for 2027: the short version').font=Font(bold=True,size=14)
ws.cell(2,1,'Four questions per sector. Each yes adds a point (+), each no takes one away (-), 0 = neither. More pluses = Over, more minuses = Under. Tilt = how many points of weight we add or take away versus the NSE100.').alignment=WRAP
ws.merge_cells('A2:J2'); ws.row_dimensions[2].height=32
header(ws,4,['Sector','Call','Tilt, pp','Index wt %','Reco wt %','Growth','Valuation','Estimate risk','Macro','In one line'],32)
explain(ws,5,['','','','','','Is profit growing faster than the market (FY27-29)?','Is it cheaper than usual, compared with the market?','Do FY28 estimates ask for less than history? (+ = safe)','Does our macro view help it?',''],48)
ONE={'Discretionary ex-autos (incl. durables)':'Grows faster than the market, far cheaper than its history, estimates look safe. Consumer slowdown is the risk.',
'Core IT':'Slow growth, but much cheaper than usual and a weak rupee helps.',
'Other financials':'Cheaper than usual and FY28 estimates are modest. RBI hikes raise their funding costs.',
'Consumer Staples':'Nothing stretched: estimates already assume lower margins. A safe place in a downgrade year.',
'Media/Telecom':'Fastest growth and cheaper than its recent history. Needs tariff hikes to deliver.',
'Cement':'Neutral on the numbers; cheaper fuel and freight if crude eases tip it to Over.',
'Chemicals':'Mostly Asian Paints. Neutral on the numbers; cheaper raw materials if crude eases tip it to Over.',
'Real Estate':'Cheap and estimates safe, but rate hikes hurt; growth is mostly DLF. Small sector, small tilt.',
'Banks':'Growth in line, estimates safe, but they have become dearer versus the market. Stay at index weight.',
'Industrials':'Fast growth, but FY28 estimates ask a lot more than history. Stay at index weight.',
'Health Care':'Fast growth, but already much dearer than usual and FY28 estimates are stretched. Stay at index weight.',
'OMCs':'FY27 profits collapsed, so the numbers say little. Stay at index weight.',
'Ex-OMCs':'Almost no growth (ONGC profit falls). Cheap, but lower crude hurts it.',
'Metals':'FY27 is a profit peak, then almost no growth. Looks cheap only because profit is at a peak.',
'Digital Services':'Very expensive (200x), growth is all Eternal, estimates need margins to jump.',
'Utilities':'Slow growth, FY28 needs the biggest margin jump of any sector, and rate hikes hurt.',
'Autos':'Not cheaper than usual, FY28 estimates stretched, and both rate hikes and consumer slowdown hurt.'}
mark=lambda c,r: f'=IF(Calls!{c}{r}>0,"+",IF(Calls!{c}{r}<0,"-","0"))'
order=['Discretionary ex-autos (incl. durables)','Core IT','Other financials','Consumer Staples','Media/Telecom','Cement','Chemicals','Real Estate','Banks','Industrials','Health Care','OMCs','Ex-OMCs','Metals','Digital Services','Utilities','Autos']
for i,u in enumerate(order):
    r=6+i; q=CR[u]
    ws.cell(r,1,SHORT.get(u,u)).font=B
    put(ws,r,2,f'=Calls!O{q}',None,B); put(ws,r,3,f'=Calls!W{q}','+0.0;-0.0;0'); put(ws,r,4,f'=Calls!B{q}','0.0'); put(ws,r,5,f'=Calls!X{q}','0.0')
    for j,c in zip((6,7,8,9),'GHIJ'):
        x=put(ws,r,j,mark(c,q)); x.alignment=Alignment(horizontal='center')
    x=ws.cell(r,10,ONE[u]); x.alignment=WRAP; ws.row_dimensions[r].height=30
r=6+len(order)
ws.cell(r,1,'Total').font=B; put(ws,r,3,f'=SUM(C6:C{r-1})','+0.0;-0.0;0',B); put(ws,r,4,f'=SUM(D6:D{r-1})','0.0',B); put(ws,r,5,f'=SUM(E6:E{r-1})','0.0',B)
r+=2
ws.cell(r,1,'Where each mark comes from').font=Font(bold=True,size=12); r+=1
header(ws,r,['Lever','Sheet','Columns','What you will see there'],20); r+=1
SRC=[('Growth','Checks','B to J','Sector profit growth FY27-29 vs the market, on full profits and on free-float profits. The numbers themselves are added up from the companies in the Sectors sheet.'),
('Valuation','Checks','K to T','P/E on FY27 profit vs the sector\'s own history, compared with the same gap for the market, on two history windows.'),
('Estimate risk','Checks','U to AA','FY28 growth vs the sector\'s FY16-24 growth, and the FY28 margin vs FY26.'),
('Macro','Macro','whole sheet','Each sector\'s exposure to rates, rupee, crude, consumer and govt capex, with a reason, times our view.'),
('Special cases','Company_factors','whole sheet','Where one company carries the growth, or FY27 is a collapse or a peak. These can turn a + or - into 0.'),
('Call and tilt','Calls','whole sheet','Adds the four marks, sets the call and the tilt. Reasons with numbers in the last column.'),
('Thresholds','Parameters','whole sheet','Every cut-off (3pp, 5pp, 8pp...) with why we chose it.')]
for a1,b1,c1,d1 in SRC:
    ws.cell(r,1,a1).font=B; ws.cell(r,2,b1); ws.cell(r,3,c1); x=ws.cell(r,4,d1); x.alignment=WRAP; ws.merge_cells(start_row=r,start_column=4,end_row=r,end_column=10); ws.row_dimensions[r].height=30; r+=1
widths(ws,[24,8,8,9,9,11,11,12,9,80])
ws.freeze_panes='B6'

# =============== README ===============
ws=wsR
L=[('Sector weights for 2027: how each Weight Stance and Reco Weight is reached (v5, company level)',1),
('Built 14 Dec 2026 for the Jan 2027 India outlook. Replaces v1-v4 (kept in the archive folder; you do not need them).',0),('',0),
('THE QUESTION',1),
('For each of the 17 sub-sector rows in Sai\'s SectorWts sheet: hold more than the NSE100 (Over), the same (Equal) or less (Under), and by how many percentage points? Reco weight = index weight + tilt. The tilts add to zero.',0),('',0),
('THE FRAMEWORK IN SIX STEPS',1),
('1. Add up company data (Companies -> Sectors). 99 NSE100 names, each mapped to one call unit. Growth and P/E are sums over the names, using only names with numbers in both years.',0),
('2. Four checks (Checks). Growth: does profit grow faster than the market, FY27-29? Valuation: has the sector de-rated more or less than the market, vs its own history? Estimate risk: does FY28 ask for more growth or margin than the sector has shown? Macro: does our 2027 view help or hurt (Macro sheet)? Each scores +1, 0 or -1.',0),
('3. Robustness. A growth score counts only if it holds on both full profits and free-float profits (the index\'s weighting). A valuation score counts only if both history windows agree (FY16-24 and FY24-26).',0),
('4. Company factors (Company_factors). Is growth one name? Is FY27 a collapsed base, a losses-to-profits ramp, or a profit peak? Each is a rule with a threshold in Parameters, and changes a score only where it applies.',0),
('5. Net score and stance (Calls). Sum the four scores. Net +1 or more = Over, 0 = Equal, -1 or less = Under. No overrides are used in this version; the column is there if Sai wants one, with a reason.',0),
('6. Tilt. Net 1 = 0.4pp, 2 = 0.6pp, 3-4 = 1.0pp; no tilt above a third of the weight; the bigger side is scaled down so Overs and Unders cancel.',0),('',0),
('HOW TO USE IT',1),
('Every threshold is a blue cell in Parameters, with the reason for its value and what moves if you change it. Change one, recalculate, and read Calls and For_SectorWts. Sensitivity shows which calls move when each parameter changes (computed). Worked_example traces utilities through every step. Compare_v4 shows what moved from the sector-level version.',0),('',0),
('ASSUMPTIONS TO CONFIRM',1),
('a. FY16-24 average P/E in SectorWts is the average of March market cap / that year\'s net income (trailing-type). b. Government capex view is set to 0 (no view) until pillar 6 is done; setting it to +1 moves industrials to Under. c. Financials pass the margin test because they have no EBITDA. d. Each check counts the same.',0),('',0),
('DATA NOTES',1),
('1. Company data: Sai\'s Earnings Driver_2027, Sheet5 (Bloomberg BEST), photographed 14 Dec 2026 14:05 IST; typed in (raw/nse100_companies_14dec.csv). Sector sums match Sai\'s NSE100 totals exactly once Tata Motors PV (Incld = 0) is left out.',0),
('2. Missing forecasts: Adani Enterprises and Bajaj Holdings (FY27-29), IRFC (FY29), Siemens (FY26). Matched-name growth handles them; summing raw columns would understate other financials FY29 growth by 5.5pp.',0),
('3. FY16-24 average P/E and FY16-24 profit CAGR come from Sai\'s SectorWts sheet (v3 photo, 12:30 IST); for banks, telecom, digital and OMCs the FY16-24 P/E is distorted by loss years, so the FY24-26 window from company data is used there.',0),
('4. EBITDA margins are NSE200 (Test 08), mapped to the call units; the only margin data we have.',0),
('5. Not in the data: 2026 sector price performance and estimate revisions.',0)]
for i,(t,b) in enumerate(L,1):
    c=ws.cell(i,1,t); c.alignment=WRAP
    if b: c.font=Font(bold=True,size=12 if i==1 else 11)
ws.column_dimensions['A'].width=160
wb.save(OUT); print('saved',OUT)
