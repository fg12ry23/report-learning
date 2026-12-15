# Test 01 workbook, v3 (15 Dec 2026): v2 plus the whole calculation on crude cost, in separate columns next to the product-cost view.
# v2 workbook and script kept in archive/.
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L
OUT='/mnt/project-files/learning/outlook-2027/tests/test-01-oil-shock-absorption/test-01-data.xlsx'
months=['Apr-25','May-25','Jun-25','Jul-25','Aug-25','Sep-25','Oct-25','Nov-25','Dec-25','Jan-26','Feb-26','Mar-26',
        'Apr-26','May-26','Jun-26','Jul-26','Aug-26','Sep-26','Oct-26','Nov-26','Dec-26*']
icb=[67.72,64.04,69.77,70.95,69.11,69.61,65.08,64.31,62.2,63.08,69.01,113.49,114.48,106.23,83.22,82.04,90.19,116.09,119.91,93.28,96.88]
ms=[75.3,75.03,80.1,77.93,77.96,79.52,77.09,78.74,75.82,71.43,75.28,128.84,127.81,129.63,107.78,106.78,110.87,136.13,139.48,99.66,96.61]
hsd=[78.72,76.09,83.27,87.76,82.88,85.92,86.14,90.28,78.7,78.33,86.03,186.61,187.92,149.52,120.05,136.05,149.35,164.45,154.51,130.51,119]
inr=[85.5768,85.2462,85.8765,86.1714,87.5695,88.3214,88.3691,88.8444,90.0350,90.9025,90.7458,92.8182,93.4805,95.5335,94.9600,95.8573,95.4443,95.5124,95.5167,93.9027,93.9027]
mayP=(14*94.77+4*97.77+4*98.64+2*99.51+7*102.12)/31
mayD=(14*87.67+4*90.67+4*91.58+2*92.49+7*95.20)/31
rspP=[94.77]*13+[round(mayP,2)]+[102.12]*7
rspD=[87.67]*13+[round(mayD,2)]+[95.20]*7
exP=[21.90]*12+[11.90]*9
exD=[17.80]*12+[7.80]*9

B=Font(bold=True); H=PatternFill('solid',fgColor='DDEBF7'); IN=Font(color='0000FF')
NOTE=PatternFill('solid',fgColor='FFF2CC'); BOX=PatternFill('solid',fgColor='F2F2F2'); WRAP=Alignment(wrap_text=True,vertical='top')
HDR=10; FIRST=HDR+1; LASTR=FIRST+len(months)-1
def row(i): return FIRST+i
JAN,FEB,MAR,DEC=row(9),row(10),row(11),row(20)
BASE=f"{JAN}:{{c}}{FEB}"
def base(sheet,c): return f"AVERAGE({sheet}!{c}{JAN}:{c}{FEB})"
def avg(sheet,c,a,b): return f"AVERAGE({sheet}!{c}{a}:{c}{b})"

wb=openpyxl.Workbook()
def box(ws,lines,width_cols=10):
    """Grey explanation box at the top of a sheet, one line per row, merged across columns."""
    for i,t in enumerate(lines,1):
        c=ws.cell(i,1,t); c.fill=BOX; c.alignment=Alignment(wrap_text=True,vertical='top')
        if i==1: c.font=Font(bold=True,size=12)
        ws.merge_cells(start_row=i,start_column=1,end_row=i,end_column=width_cols)
        ws.row_dimensions[i].height=15 if i==1 else (30 if len(t)>150 else 15)
def explain_row(ws,r,texts):
    for j,t in enumerate(texts,1):
        if t.startswith('='): t='Calc: '+t[1:].strip()
        c=ws.cell(r,j,t); c.fill=NOTE; c.alignment=WRAP; c.font=Font(italic=True,size=9)
    ws.row_dimensions[r].height=105
def header(ws,r,texts):
    for j,t in enumerate(texts,1):
        c=ws.cell(r,j,t); c.font=B; c.fill=H; c.alignment=Alignment(wrap_text=True,vertical='center')
    ws.row_dimensions[r].height=45

# ---------- README ----------
ws=wb.active; ws.title='README'
rows=[
 ['Test 01: Who absorbed the 2026 oil shock, and who gets the benefit if crude falls?'],
 ['Built 9 Dec 2026; v3 on 15 Dec 2026 adds the crude-cost view in separate columns on Decomposition, Worked_example and Scenarios (v2 kept in archive/). Read the sheets left to right; each one starts with a grey box saying what it does, and a yellow row saying how each column is calculated.'],
 [''],
 ['THE IDEA IN ONE PARAGRAPH'],
 ['The pump price of a litre of fuel in Delhi = (cost of the fuel) + (what the oil company keeps, incl. dealer commission) + (central excise) + (Delhi VAT). When the fuel cost jumped in 2026, somebody had to pay: consumers (higher pump price), the central government (lower excise), or the oil companies (they keep less). We measure each piece, compare it with before the war (Jan-Feb 2026), and then run it backwards for lower crude prices.'],
 [''],
 ['COLOUR CODE'],
 ['Blue numbers = typed in from a source (inputs). Black numbers = formulas. Yellow rows = plain-English explanation of each column. Grey boxes = what the sheet does.'],
 [''],
 ['SHEETS, IN ORDER'],
 ['1. Constants: the fixed numbers and assumptions (VAT rates, litres per barrel, volumes, scenario exchange rate).'],
 ['2. Monthly_inputs: the raw monthly data, typed in from PPAC and FRED.'],
 ['3. Monthly_calc: turns $/barrel into Rs/litre, and works out what the oil companies got per litre.'],
 ['4. Decomposition: splits the rise in cost (vs pre-war) into consumers / central govt / oil companies.'],
 ['5. Worked_example: the same split done by hand for petrol in Oct 2026, one step per row. Start here if the formulas are confusing.'],
 ['6. Scenarios: the reverse test at different crude prices.'],
 ['7. Sources: where every number came from.'],
 [''],
 ['KEY ASSUMPTIONS (all listed with sources in Constants)'],
 ['a) Pre-war base = average of Jan and Feb 2026.'],
 ['b) Delhi is representative (it is the standard reference city for fuel price build-ups).'],
 ['c) Delhi VAT rates (19.40% petrol, 16.75% diesel) did not change in 2026; dealer commission and freight did not change.'],
 ['d) The oil company\'s cost = international product price (Singapore petrol, Arab Gulf diesel) x INR. Real companies use lagged averages and add freight and insurance, so treat our per-litre loss as an upper bound.'],
 ['e) Scenarios: INR 93/$; refining margins ("cracks" = product price minus crude price) go back to pre-war levels; today\'s pump prices and today\'s excise stay put.'],
 [''],
 ['TWO VIEWS OF COST (added 15 Dec 2026, v3)'],
 ['PRODUCT VIEW (columns marked "product"): cost = Singapore petrol / Arab Gulf diesel price x INR. This is the fuel-retailing business on its own, and it measures how far below market value consumers paid (India exports these fuels, so a litre sold cheaply at home is a litre not sold abroad).'],
 ['CRUDE VIEW (columns marked "crude"): cost = Indian crude basket x INR. This is IOC, BPCL and HPCL as refiner-plus-retailer: when cracks rise, the refining gain lands inside the same company, so it offsets the retail loss. Closer to the cash the companies actually lost.'],
 ['THE GAP between the two = the change in the crack (product price minus crude) since pre-war, in Rs per litre. Consumers\' share and the central govt\'s share are the same in both views; only the oil companies\' share changes.'],
 ['f) Crude view assumes the PSUs refine all the fuel they sell. In reality they buy some from private refiners and import a little, so the truth lies between the two views. The crude view also ignores refinery yields (a barrel of crude does not turn into a barrel of petrol), so it is a simple bound, not a refining margin model.'],
]
for r in rows: ws.append(r)
for r in [1,4,7,10,19,26]: ws.cell(r,1).font=Font(bold=True,size=13 if r==1 else 11)
ws.column_dimensions['A'].width=160
for r in range(1,ws.max_row+1): ws.cell(r,1).alignment=Alignment(wrap_text=True,vertical='top')

# ---------- Constants ----------
c=wb.create_sheet('Constants')
consts=[('Litres per barrel',158.987,'Standard conversion.','Used to turn $ per barrel into Rs per litre: Rs/litre = $/bbl x INR / 158.987.'),
('Delhi VAT on petrol (%)',0.194,'Delhi VAT 19.40% ad valorem (IOCL price build-up). Assumed unchanged through 2026.','VAT is charged on top of (oil company price + excise + dealer commission). So: price before VAT = pump price / (1 + 19.4%).'),
('Delhi VAT on diesel (%)',0.1675,'Delhi VAT 16.75% ad valorem (IOCL price build-up). Assumed unchanged through 2026.','Same as above for diesel.'),
('Petrol sales, bn litres a year',61.0,'PPAC: petrol sales Apr-Nov FY27 = 30,362 thousand tonnes; 1 kg = 1.342 litres (density 0.745); x12/8 to annualise.','Turns Rs per litre into Rs per year: Rs/litre x bn litres = Rs bn; /1000 = Rs tn.'),
('Diesel sales, bn litres a year',117.0,'PPAC: diesel sales Apr-Nov FY27 = 64,766 thousand tonnes; 1 kg = 1.205 litres (density 0.83); x12/8.','Same as above for diesel.'),
('Scenario INR per USD',93.0,'Assumption: close to the Nov 2026 average (93.90) and ~92.8 spot in early Dec.','Only used in the Scenarios sheet. A weaker rupee raises costs in Rs, so it needs a lower crude price for the same result.'),
('Excise cut, Rs/litre',10.0,'27 Mar 2026: special excise on petrol 13 -> 3, on diesel 10 -> 0 (PPAC tariff table, Business Today).','Used as the hurdle in Scenarios: is enough money freed up to put the Rs10 back?')]
box(c,['WHAT THIS SHEET DOES','The fixed numbers and assumptions used by the other sheets. Change a blue number here and every sheet updates.'],4)
header(c,4,['Constant','Value','Where it comes from','How it is used'])
for i,x in enumerate(consts):
    for j,v in enumerate(x,1):
        cc=c.cell(5+i,j,v); cc.alignment=WRAP
    c.cell(5+i,2).font=IN
c.cell(6,2).number_format='0.00%'; c.cell(7,2).number_format='0.00%'
c.column_dimensions['A'].width=32; c.column_dimensions['B'].width=12; c.column_dimensions['C'].width=70; c.column_dimensions['D'].width=70
K={'LPB':'Constants!$B$5','VATP':'Constants!$B$6','VATD':'Constants!$B$7','VOLP':'Constants!$B$8','VOLD':'Constants!$B$9','FX':'Constants!$B$10','CUT':'Constants!$B$11'}

# ---------- Monthly_inputs ----------
mi=wb.create_sheet('Monthly_inputs')
box(mi,['WHAT THIS SHEET DOES',
 'The raw data, one row per month, Apr 2025 to Dec 2026. Nothing is calculated here: every number is typed in from the source (blue).',
 'Jan and Feb 2026 (highlighted) are the "pre-war base" that every later month is compared with.',
 'Dec 2026 = PPAC average to 7-8 Dec; INR for Dec uses the Nov average. May 2026 pump prices are averages weighted by days (hikes on 15, 19, 23 and 25 May).',
 'Mar 2026 excise uses the old rate, because the Rs10 cut only took effect on 27 Mar.'],9)
explain_row(mi,HDR-1,['Month (financial-year months, Apr 2025 onwards)',
 'Average price that Indian refiners paid for crude that month (a mix of Brent and Oman/Dubai). PPAC.',
 'International price of petrol (Singapore 92 RON). This is what an oil company would pay to import petrol. PPAC.',
 'International price of diesel (Arab Gulf 10ppm gasoil). PPAC.',
 'Rupees per US dollar, monthly average. FRED (US Fed).',
 'Pump price of petrol in Delhi, Rs per litre (includes all taxes). PPAC daily table.',
 'Pump price of diesel in Delhi, Rs per litre. PPAC.',
 'Central excise on petrol, Rs per litre (fixed amount, not a %). Cut from 21.90 to 11.90 on 27 Mar 2026.',
 'Central excise on diesel, Rs per litre. Cut from 17.80 to 7.80 on 27 Mar 2026.'])
header(mi,HDR,['Month','Indian crude basket $/bbl','Petrol (international) $/bbl','Diesel (international) $/bbl','INR per USD','Delhi petrol pump price Rs/l','Delhi diesel pump price Rs/l','Central excise petrol Rs/l','Central excise diesel Rs/l'])
for i,m in enumerate(months):
    vals=[m,icb[i],ms[i],hsd[i],inr[i],rspP[i],rspD[i],exP[i],exD[i]]
    for j,v in enumerate(vals,1):
        cc=mi.cell(row(i),j,v)
        if j>1: cc.font=IN
        if row(i) in (JAN,FEB): cc.fill=PatternFill('solid',fgColor='E2EFDA')

# ---------- Monthly_calc ----------
mc=wb.create_sheet('Monthly_calc')
box(mc,['WHAT THIS SHEET DOES',
 'Step 1: convert dollar prices per barrel into rupees per litre, so they can sit next to the pump price.',
 'Step 2: work out what the oil company got per litre = pump price, minus Delhi VAT, minus central excise.',
 'Step 3: compare the two. "Got minus cost" going down means the oil companies are absorbing the shock.',
 'Careful: "what the oil company got" still includes the petrol-pump dealer\'s commission (~Rs3-4/l) and freight, so its LEVEL is not a profit margin. We only use how it CHANGES from month to month.'],10)
explain_row(mc,HDR-1,['Month',
 '= crude $/bbl x INR / 158.987 (litres in a barrel). What the crude in one litre cost, in rupees.',
 '= petrol $/bbl x INR / 158.987. What one litre of imported petrol would cost, in rupees.',
 '= diesel $/bbl x INR / 158.987. Same for diesel.',
 '= petrol pump price / (1 + 19.4% VAT) - petrol excise. Strips out Delhi VAT, then central excise. What is left went to the oil company (and dealer).',
 '= diesel pump price / (1 + 16.75% VAT) - diesel excise. Same for diesel.',
 '= column E - column C. What the oil company got minus what the petrol cost. If this falls, the oil company is absorbing.',
 '= column F - column D. Same for diesel.',
 '= column E - column B. Same idea, but against crude: the view for a company that both refines and sells (IOC, BPCL, HPCL).',
 '= column F - column B. Same for diesel.'])
header(mc,HDR,['Month','Crude cost Rs/l','Petrol cost Rs/l','Diesel cost Rs/l','Petrol: what oil co. got Rs/l','Diesel: what oil co. got Rs/l','Petrol: got minus petrol cost','Diesel: got minus diesel cost','Petrol: got minus crude cost','Diesel: got minus crude cost'])
for i in range(len(months)):
    r=row(i)
    vals=[f"=Monthly_inputs!A{r}",
      f"=Monthly_inputs!B{r}*Monthly_inputs!E{r}/{K['LPB']}",
      f"=Monthly_inputs!C{r}*Monthly_inputs!E{r}/{K['LPB']}",
      f"=Monthly_inputs!D{r}*Monthly_inputs!E{r}/{K['LPB']}",
      f"=Monthly_inputs!F{r}/(1+{K['VATP']})-Monthly_inputs!H{r}",
      f"=Monthly_inputs!G{r}/(1+{K['VATD']})-Monthly_inputs!I{r}",
      f"=E{r}-C{r}",f"=F{r}-D{r}",f"=E{r}-B{r}",f"=F{r}-B{r}"]
    for j,v in enumerate(vals,1):
        cc=mc.cell(r,j,v)
        if j>1: cc.number_format='0.0'
        if r in (JAN,FEB): cc.fill=PatternFill('solid',fgColor='E2EFDA')

# ---------- Decomposition ----------
d=wb.create_sheet('Decomposition')
box(d,['WHAT THIS SHEET DOES',
 'For each period after the war started, it asks: compared with Jan-Feb 2026, how much more does a litre cost, and who paid for that increase? It does this twice, side by side.',
 'PRODUCT VIEW (columns C-J): cost = international petrol/diesel price. The fuel-retailing business on its own; also how far below market value consumers paid.',
 'CRUDE VIEW (columns K-Q): cost = Indian crude basket. IOC/BPCL/HPCL as refiner-plus-retailer, so refining gains from higher cracks offset part of the retail loss.',
 'In both: consumers paid = pump price rise after removing VAT; central govt paid = excise cut (Rs10 after 27 Mar); oil companies paid = whatever is left. Consumers + govt + oil companies = rise in cost, by construction.',
 'Column R = product rise minus crude rise = how much the crack (product minus crude) widened vs pre-war, Rs/l. It is also exactly the difference in the oil companies\' share between the two views.'],18)
explain_row(d,HDR-1,['Petrol or diesel','The months averaged (e.g. Q1 = average of Apr, May, Jun 2026)',
 'PRODUCT: = average product cost in period - average in Jan-Feb 2026 (Monthly_calc C or D). The total bill.',
 '= (average pump price in period - pre-war pump price) / (1 + VAT). Pump price rise without the VAT part.',
 '= pre-war excise - excise in period. Rs10 from April.',
 '= C - D - E. The leftover, absorbed by the oil companies.',
 '= pump price rise - consumers\' share. Extra VAT collected by Delhi (same in both views).',
 '= D / C','= E / C','= F / C',
 'CRUDE: = average crude cost in period - average in Jan-Feb 2026 (Monthly_calc B). The total bill on a crude basis.',
 '= D (consumers\' share does not depend on which cost we use).',
 '= E (same).',
 '= K - L - M. Oil companies\' share on a crude basis.',
 '= L / K','= M / K','= N / K',
 '= C - K (= F - N). Widening of the crack vs pre-war, Rs/l: the refining gain that the crude view nets off.'])
header(d,HDR,['Product','Period',
 'PRODUCT view: rise in cost Rs/l','Paid by consumers Rs/l','Paid by central govt (excise cut) Rs/l','Paid by oil companies Rs/l','Memo: extra VAT to Delhi Rs/l','Consumers %','Central govt %','Oil companies %',
 'CRUDE view: rise in cost Rs/l','Paid by consumers Rs/l','Paid by central govt Rs/l','Paid by oil companies Rs/l','Consumers %','Central govt %','Oil companies %',
 'Gap: crack widening Rs/l (product - crude)'])
PV=PatternFill('solid',fgColor='DDEBF7'); CV=PatternFill('solid',fgColor='FCE4D6')
for j in range(3,11): d.cell(HDR,j).fill=PV
for j in range(11,18): d.cell(HDR,j).fill=CV
periods=[('Mar-26',MAR,MAR),('Apr-Jun 26 (Q1)',row(12),row(14)),('Jul-Sep 26 (Q2)',row(15),row(17)),('Oct-26',row(18),row(18)),('Nov-26',row(19),row(19)),('Dec-26 MTD',DEC,DEC)]
r=HDR
for prod,cp,rsp,ex,vat in [('Petrol','C','F','H',K['VATP']),('Diesel','D','G','I',K['VATD'])]:
    for name,a,b in periods:
        r+=1
        vals=[prod,name,f"={avg('Monthly_calc',cp,a,b)}-{base('Monthly_calc',cp)}",
          f"=({avg('Monthly_inputs',rsp,a,b)}-{base('Monthly_inputs',rsp)})/(1+{vat})",
          f"=-({avg('Monthly_inputs',ex,a,b)}-{base('Monthly_inputs',ex)})",
          f"=C{r}-D{r}-E{r}",f"=({avg('Monthly_inputs',rsp,a,b)}-{base('Monthly_inputs',rsp)})-D{r}",
          f"=D{r}/C{r}",f"=E{r}/C{r}",f"=F{r}/C{r}",
          f"={avg('Monthly_calc','B',a,b)}-{base('Monthly_calc','B')}",
          f"=D{r}",f"=E{r}",f"=K{r}-L{r}-M{r}",f"=L{r}/K{r}",f"=M{r}/K{r}",f"=N{r}/K{r}",
          f"=C{r}-K{r}"]
        for j,v in enumerate(vals,1):
            x=d.cell(r,j,v)
            if j in (3,4,5,6,7,11,12,13,14,18): x.number_format='0.0'
            if j in (8,9,10,15,16,17): x.number_format='0%'
DEC_ROWS=(HDR+1,r)

# ---------- Worked example ----------
w=wb.create_sheet('Worked_example')
box(w,['WORKED EXAMPLE: PETROL, OCTOBER 2026 vs PRE-WAR (JAN-FEB 2026), BOTH VIEWS',
 'The same calculation as the Decomposition sheet, one step at a time. Column B = product view, column C = crude view (both live formulas). Only step 1 (the cost) differs; steps 2 and 3 are the same in both, so step 4 (oil companies) differs by exactly the crack widening.'],5)
header(w,4,['Step','PRODUCT view','CRUDE view','What it is','How it is calculated'])
w.cell(4,2).fill=PV; w.cell(4,3).fill=CV
o=row(18)
steps=[
 ('1a',f"={base('Monthly_calc','C')}",f"={base('Monthly_calc','B')}",'Cost of a litre before the war (Rs)','B: average Jan-Feb 2026 of Monthly_calc column C (petrol $/bbl x INR / 158.987). C: same for column B (crude).'),
 ('1b',f"=Monthly_calc!C{o}",f"=Monthly_calc!B{o}",'Cost of a litre in Oct 2026 (Rs)','Monthly_calc column C (petrol) / column B (crude), Oct 2026'),
 ('1c','={c}6-{c}5',None,'RISE IN COST: the bill someone had to pay (Rs/l)','1b - 1a'),
 ('2a',f"={base('Monthly_inputs','F')}",None,'Delhi pump price before the war (Rs/l)','Monthly_inputs column F, Jan-Feb 2026'),
 ('2b',f"=Monthly_inputs!F{o}",None,'Delhi pump price in Oct 2026 (Rs/l)','Monthly_inputs column F, Oct 2026'),
 ('2c','={c}9-{c}8',None,'Rise in the pump price, including VAT','2b - 2a'),
 ('2d',"={c}10/(1+"+K['VATP']+")",None,'CONSUMERS PAID: the pump price rise without the VAT part','2c / (1 + 19.4%). Same in both views'),
 ('3a',f"={base('Monthly_inputs','H')}",None,'Central excise before the war (Rs/l)','Monthly_inputs column H, Jan-Feb 2026'),
 ('3b',f"=Monthly_inputs!H{o}",None,'Central excise in Oct 2026 (Rs/l)','Monthly_inputs column H, Oct 2026'),
 ('3c','={c}12-{c}13',None,'CENTRAL GOVT PAID: the excise cut','3a - 3b. Same in both views'),
 ('4','={c}7-{c}11-{c}14',None,'OIL COMPANIES PAID: what is left of the bill','1c - 2d - 3c'),
 ('5a','={c}11/{c}7',None,'Consumers\' share of the bill','2d / 1c'),
 ('5b','={c}14/{c}7',None,'Central govt\'s share','3c / 1c'),
 ('5c','={c}15/{c}7',None,'Oil companies\' share','4 / 1c'),
 ('5d','=B15-C15',None,'GAP: product-view loss minus crude-view loss (Rs/l)','Widening of the petrol crack since pre-war (1c product - 1c crude). Shown once, in column B'),
]
for i,(st,fb,fc,what,how) in enumerate(steps):
    rr=5+i
    w.cell(rr,1,st)
    if st=='5d':
        x=w.cell(rr,2,fb); xs=[x]
    else:
        x=w.cell(rr,2,fb.replace('{c}','B')); y=w.cell(rr,3,(fc if fc else fb).replace('{c}','C')); xs=[x,y]
    w.cell(rr,4,what); w.cell(rr,5,how)
    for z in xs: z.number_format='0%' if st in ('5a','5b','5c') else '0.00'
    if what.split(':')[0].isupper():
        for j in range(1,6): w.cell(rr,j).font=B
rr=5+len(steps)+1
w.cell(rr,1,'Reverse example: petrol at $77 crude (same logic as the Scenarios sheet)').font=Font(bold=True,size=11); rr+=1
pcrack=f"({base('Monthly_inputs','C')}-{base('Monthly_inputs','B')})"
rev=[
 ('6a',f"={pcrack}","=0",'Crack added to crude, $/bbl','B: pre-war petrol crack, average Jan-Feb 2026 of (petrol $/bbl - crude $/bbl); we assume it returns to this. C: zero, the crude view costs crude only'),
 ('6b',"=(77+{c}%d)*"%rr+K['FX']+"/"+K['LPB'],None,'Cost of a litre if crude is $77 (Rs)','(77 + 6a) x INR 93 / 158.987'),
 ('6c',"={c}%d-{c}5"%(rr+1),None,'How much more that is than the pre-war cost','6b - 1a'),
 ('6d',f"=Monthly_calc!E{DEC}-{base('Monthly_calc','E')}",None,'How much more the oil company gets today than pre-war (Rs/l)','Dec 2026 vs Jan-Feb 2026, Monthly_calc column E. Same in both views'),
 ('6e',"={c}%d-{c}%d"%(rr+3,rr+2),None,'FREED UP per litre at $77','6d - 6c. If positive, the oil company is better off than pre-war by this much'),
 ('6f',"={c}%d-"%(rr+4)+K['CUT'],None,'Left after putting the Rs10 excise back','6e - 10. Negative = not enough to restore it fully, so nothing for a pump price cut'),
]
for i,(st,fb,fc,what,how) in enumerate(rev):
    q=rr+i
    w.cell(q,1,st); x=w.cell(q,2,fb.replace('{c}','B')); y=w.cell(q,3,(fc if fc else fb).replace('{c}','C'))
    w.cell(q,4,what); w.cell(q,5,how); x.number_format='0.00'; y.number_format='0.00'
    if what.split(' ')[0].isupper():
        for j in range(1,6): w.cell(q,j).font=B
q=rr+len(rev)+1
w.cell(q,1,'Why the two views give almost the same answer at $77: the product view adds the pre-war crack to BOTH today\'s and the pre-war cost, so it cancels out. The only thing left is the crack x the change in the rupee (93 vs ~90.8 pre-war), a few paise. The views split apart only if cracks stay away from pre-war levels.')
w.merge_cells(start_row=q,start_column=1,end_row=q,end_column=5); w.cell(q,1).alignment=WRAP; w.row_dimensions[q].height=45
w.column_dimensions['A'].width=6; w.column_dimensions['B'].width=12; w.column_dimensions['C'].width=12; w.column_dimensions['D'].width=55; w.column_dimensions['E'].width=85

# ---------- Scenarios ----------
s=wb.create_sheet('Scenarios')
box(s,['WHAT THIS SHEET DOES: THE REVERSE TEST, BOTH VIEWS',
 'Question: if crude falls in 2027, how much money is freed up, and is it enough to (1) put the Rs10 excise back and then (2) cut pump prices?',
 'Assumptions: pump prices and excise stay where they are today (Dec 2026); INR = 93 (Constants). Product view: the gap between petrol/diesel and crude goes back to its pre-war size. Crude view: cost is crude only, so cracks do not enter.',
 '"Freed up" = how much better off the oil company is per litre than before the war = (how much more it gets today than pre-war) - (how much more the fuel costs at that crude price than pre-war).',
 'Columns B-H = product view (as in v2). Columns I-O = crude view. Column P = difference. See Worked_example (6a-6f) for the $77 petrol case by hand.'],16)
explain_row(s,HDR-1,['Crude price tested, $/bbl (blue: change it to test any price)',
 'PRODUCT: = (oil co. gets today - got pre-war) - (petrol cost at this crude - petrol cost pre-war). Petrol cost at this crude = (crude + pre-war petrol crack) x INR 93 / 158.987.',
 '= same for diesel, using the pre-war diesel crack.',
 '= (petrol freed up x 61bn litres + diesel freed up x 117bn litres) / 1000. Rs trillion a year.',
 '= "Yes" if petrol freed up >= Rs10.',
 '= same for diesel.',
 '= (petrol freed up - 10) x (1 + VAT), zero if negative. Pump price cut possible after restoring excise.',
 '= same for diesel.',
 'CRUDE: = (oil co. gets today - got pre-war) - (crude cost at this price - crude cost pre-war). Crude cost at this price = crude x INR 93 / 158.987.',
 '= same for diesel (only the "gets" part differs from petrol).',
 '= (I x 61 + J x 117) / 1000. Rs trillion a year.',
 '= "Yes" if I >= Rs10.','= "Yes" if J >= Rs10.',
 '= (I - 10) x (1 + VAT), zero if negative.','= (J - 10) x (1 + VAT), zero if negative.',
 '= K - D. Crude view minus product view, Rs tn a year.'])
header(s,HDR,['Crude $/bbl',
 'PRODUCT view: petrol freed up Rs/l','Diesel freed up Rs/l','Rs tn a year (both fuels)','Enough to restore full Rs10 excise on petrol?','...on diesel?','Petrol pump cut possible after that, Rs/l','Diesel pump cut possible after that, Rs/l',
 'CRUDE view: petrol freed up Rs/l','Diesel freed up Rs/l','Rs tn a year (both fuels)','Enough to restore Rs10 on petrol?','...on diesel?','Petrol pump cut possible, Rs/l','Diesel pump cut possible, Rs/l',
 'Difference, Rs tn a year (crude - product)'])
for j in range(2,9): s.cell(HDR,j).fill=PV
for j in range(9,16): s.cell(HDR,j).fill=CV
pcr=f"({base('Monthly_inputs','C')}-{base('Monthly_inputs','B')})"
dcr=f"({base('Monthly_inputs','D')}-{base('Monthly_inputs','B')})"
gP=f"(Monthly_calc!E{DEC}-{base('Monthly_calc','E')})"; gD=f"(Monthly_calc!F{DEC}-{base('Monthly_calc','F')})"
crb=base('Monthly_calc','B')
r=HDR
for crude in [60,65,70,77,86,95]:
    r+=1
    fp=f"={gP}-((A{r}+{pcr})*{K['FX']}/{K['LPB']}-{base('Monthly_calc','C')})"
    fd=f"={gD}-((A{r}+{dcr})*{K['FX']}/{K['LPB']}-{base('Monthly_calc','D')})"
    cp_=f"={gP}-(A{r}*{K['FX']}/{K['LPB']}-{crb})"
    cd_=f"={gD}-(A{r}*{K['FX']}/{K['LPB']}-{crb})"
    vals=[crude,fp,fd,f"=(B{r}*{K['VOLP']}+C{r}*{K['VOLD']})/1000",f'=IF(B{r}>={K["CUT"]},"Yes","No")',f'=IF(C{r}>={K["CUT"]},"Yes","No")',
      f"=MAX(0,B{r}-{K['CUT']})*(1+{K['VATP']})",f"=MAX(0,C{r}-{K['CUT']})*(1+{K['VATD']})",
      cp_,cd_,f"=(I{r}*{K['VOLP']}+J{r}*{K['VOLD']})/1000",f'=IF(I{r}>={K["CUT"]},"Yes","No")',f'=IF(J{r}>={K["CUT"]},"Yes","No")',
      f"=MAX(0,I{r}-{K['CUT']})*(1+{K['VATP']})",f"=MAX(0,J{r}-{K['CUT']})*(1+{K['VATD']})",f"=K{r}-D{r}"]
    for j,v in enumerate(vals,1):
        x=s.cell(r,j,v)
        if j in (2,3,4,7,8,9,10,11,14,15): x.number_format='0.0'
        if j==16: x.number_format='0.00'
    s.cell(r,1).font=IN
SC_ROWS=(HDR+1,r)
r+=2
s.cell(r,1,'Break-even crude prices, $/bbl').font=Font(bold=True,size=11)
s.cell(r,2,'PRODUCT view').font=B; s.cell(r,2).fill=PV
s.cell(r,3,'CRUDE view').font=B; s.cell(r,3).fill=CV
s.cell(r,4,'What it means, and how it is calculated').font=B
be=[
 ('Petrol: full excise restoration, no pump change',
  f"=((({gP})-{K['CUT']}+{base('Monthly_calc','C')})*{K['LPB']}/{K['FX']})-{pcr}",
  f"=(({gP})-{K['CUT']}+{crb})*{K['LPB']}/{K['FX']}",
  'The crude price at which "freed up" = exactly Rs10. Above it, the full excise cannot come back without raising pump prices or leaving oil companies below pre-war margins. Solved from the freed-up formulas above.'),
 ('Diesel: same',
  f"=((({gD})-{K['CUT']}+{base('Monthly_calc','D')})*{K['LPB']}/{K['FX']})-{dcr}",
  f"=(({gD})-{K['CUT']}+{crb})*{K['LPB']}/{K['FX']}",'Same for diesel.'),
 ('Petrol: pump price back to pre-war (excise restored)',
  f"=({base('Monthly_calc','C')}*{K['LPB']}/{K['FX']})-{pcr}",f"={crb}*{K['LPB']}/{K['FX']}",
  'The crude price at which the cost (in rupees, at INR 93) is the same as before the war. Only below this can the pump price go all the way back with the excise restored. A bit below the pre-war crude price because the rupee is weaker (93 vs ~90.8). In the crude view it is the same for both fuels.'),
 ('Diesel: same',f"=({base('Monthly_calc','D')}*{K['LPB']}/{K['FX']})-{dcr}",f"={crb}*{K['LPB']}/{K['FX']}",'Same for diesel.'),
]
for i,(a,f1,f2,t) in enumerate(be):
    q=r+1+i
    s.cell(q,1,a); s.cell(q,2,f1).number_format='0.0'; s.cell(q,3,f2).number_format='0.0'; s.cell(q,4,t).alignment=WRAP
    s.merge_cells(start_row=q,start_column=4,end_row=q,end_column=12); s.row_dimensions[q].height=45
BE_ROWS=(r+1,r+4)

# ---------- Sources ----------
so=wb.create_sheet('Sources')
box(so,['WHERE EVERY NUMBER CAME FROM','All public and free. Checked on 9 Dec 2026. v3 (15 Dec) reuses the same inputs; no new data pulled.'],3)
header(so,4,['Series','Source','Checked'])
for i,x in enumerate([
 ['Indian crude basket, petrol (Singapore 92RON), diesel (Arab Gulf 10ppm gasoil), monthly $/bbl','PPAC, International Prices pages (ppac.gov.in/prices/international-prices-of-crude-oil, -petrol, -diesel), FY24-FY27 tables','9 Dec 2026 (PPAC updated 8 Dec)'],
 ['INR per USD, monthly average','FRED series EXINUS (US Federal Reserve H.10). Nov 2026 marked preliminary','9 Dec 2026'],
 ['Delhi pump prices, daily','PPAC, "RSP of petrol and diesel in metro cities since 16.6.2017" (PDF, to 8 Dec 2026)','9 Dec 2026'],
 ['Central excise rates','PPAC customs and excise tariff table (27.03.2026); Business Today, 27 Mar 2026, for the before/after','9 Dec 2026'],
 ['Fuel sales volumes','PPAC, consumption of petroleum products, FY27 Apr-Nov','9 Dec 2026'],
 ['Cross-checks (not used in formulas)','Excise cut cost Rs1.75tn a year (Business Today, 27 Mar 2026). Oil company under-recoveries Rs2.19tn to 30 Jun (Petroleum Minister via Kotak Neo, 3 Jul 2026). Oct 2026 under-recovery ~Rs9/l petrol, ~Rs12/l diesel, Rs570cr a day (ICRA via ThePrint, 3 Nov 2026)',''],
]):
    for j,v in enumerate(x,1): so.cell(5+i,j,v).alignment=WRAP
so.column_dimensions['A'].width=50; so.column_dimensions['B'].width=110; so.column_dimensions['C'].width=25

for sh in [mi,mc,d,s]:
    for i in range(1,19): sh.column_dimensions[L(i)].width=15
    sh.freeze_panes=sh.cell(HDR+1,2)
wb.save(OUT)
print('ok',DEC_ROWS,SC_ROWS,BE_ROWS)
