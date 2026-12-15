# Test 01 workbook, v2 (9 Dec 2026): same numbers as v1, with plain-English explanations on every sheet.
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
 ['Built 9 Dec 2026 (v2 adds explanations). Read the sheets left to right; each one starts with a grey box saying what it does, and a yellow row saying how each column is calculated.'],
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
]
for r in rows: ws.append(r)
for r in [1,4,7,10,19]: ws.cell(r,1).font=Font(bold=True,size=13 if r==1 else 11)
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
 'For each period after the war started, it asks: compared with Jan-Feb 2026, how much more does a litre cost, and who paid for that increase?',
 'Consumers paid = how much the pump price went up, after removing VAT. Central govt paid = how much excise was cut (always Rs10 after 27 Mar). Oil companies paid = whatever is left.',
 'Check: consumers + central govt + oil companies always add up to the rise in cost (by construction).',
 'Two views of "cost": Product cost = the international price of petrol/diesel (the fuel-retailing business on its own). Crude cost = the price of crude (for IOC/BPCL/HPCL, which also refine, so their refining gains offset some of the loss).',
 'Delhi\'s VAT gain is shown as a memo: because VAT is a %, a higher pump price gave the Delhi government more tax per litre.'],11)
explain_row(d,HDR-1,['Petrol or diesel','The months averaged (e.g. Q1 = average of Apr, May, Jun 2026)',
 '= average cost in the period - average cost in Jan-Feb 2026 (from Monthly_calc). The total bill to be shared out.',
 '= (average pump price in the period - pre-war pump price) / (1 + VAT). The pump price rise, excluding the part that went to VAT.',
 '= pre-war excise - excise in the period. Rs10 from April onwards.',
 '= rise in cost - consumers - central govt. The leftover, absorbed by the oil companies.',
 '= pump price rise - consumers\' share. The extra VAT collected by Delhi.',
 '= consumers / rise in cost','= central govt / rise in cost','= oil companies / rise in cost',
 'Which cost is used (see grey box).'])
header(d,HDR,['Product','Period','Rise in cost Rs/l','Paid by consumers Rs/l','Paid by central govt (excise cut) Rs/l','Paid by oil companies Rs/l','Memo: extra VAT to Delhi Rs/l','Consumers %','Central govt %','Oil companies %','Cost view'])
periods=[('Mar-26',MAR,MAR),('Apr-Jun 26 (Q1)',row(12),row(14)),('Jul-Sep 26 (Q2)',row(15),row(17)),('Oct-26',row(18),row(18)),('Nov-26',row(19),row(19)),('Dec-26 MTD',DEC,DEC)]
r=HDR
for prod,cp,rsp,ex,vat in [('Petrol','C','F','H',K['VATP']),('Diesel','D','G','I',K['VATD'])]:
  for view,cc in [('Product cost',cp),('Crude cost','B')]:
    for name,a,b in periods:
        r+=1
        vals=[prod,name,f"={avg('Monthly_calc',cc,a,b)}-{base('Monthly_calc',cc)}",
          f"=({avg('Monthly_inputs',rsp,a,b)}-{base('Monthly_inputs',rsp)})/(1+{vat})",
          f"=-({avg('Monthly_inputs',ex,a,b)}-{base('Monthly_inputs',ex)})",
          f"=C{r}-D{r}-E{r}",f"=({avg('Monthly_inputs',rsp,a,b)}-{base('Monthly_inputs',rsp)})-D{r}",
          f"=D{r}/C{r}",f"=E{r}/C{r}",f"=F{r}/C{r}",view]
        for j,v in enumerate(vals,1):
            x=d.cell(r,j,v)
            if 3<=j<=7: x.number_format='0.0'
            if 8<=j<=10: x.number_format='0%'
DEC_ROWS=(HDR+1,r)

# ---------- Worked example ----------
w=wb.create_sheet('Worked_example')
box(w,['WORKED EXAMPLE: PETROL, OCTOBER 2026 vs PRE-WAR (JAN-FEB 2026)',
 'The same calculation as the Decomposition sheet, done one step at a time. Column B is the number (a live formula), column C says in words what it is, column D shows the sum.'],4)
header(w,4,['Step','Value','What it is','How it is calculated'])
pre_cost=base('Monthly_calc','C'); oct_cost=f"Monthly_calc!C{row(18)}"
steps=[
 ('1a',f"={pre_cost}",'Cost of a litre of petrol before the war (Rs)','Average of Jan and Feb 2026 in Monthly_calc column C ($/bbl x INR / 158.987)'),
 ('1b',f"={oct_cost}",'Cost of a litre of petrol in Oct 2026 (Rs)','Monthly_calc column C, Oct 2026'),
 ('1c','=B6-B5','RISE IN COST: the bill someone had to pay (Rs/l)','1b - 1a'),
 ('2a',f"={base('Monthly_inputs','F')}",'Delhi pump price before the war (Rs/l)','Monthly_inputs column F, Jan-Feb 2026'),
 ('2b',f"=Monthly_inputs!F{row(18)}",'Delhi pump price in Oct 2026 (Rs/l)','Monthly_inputs column F, Oct 2026'),
 ('2c','=B9-B8','Rise in the pump price, including VAT','2b - 2a'),
 ('2d',f"=B10/(1+{K['VATP']})",'CONSUMERS PAID: the pump price rise without the VAT part','2c / (1 + 19.4%). The rest of 2c (2c - 2d) went to Delhi as extra VAT'),
 ('3a',f"={base('Monthly_inputs','H')}",'Central excise before the war (Rs/l)','Monthly_inputs column H, Jan-Feb 2026'),
 ('3b',f"=Monthly_inputs!H{row(18)}",'Central excise in Oct 2026 (Rs/l)','Monthly_inputs column H, Oct 2026'),
 ('3c','=B12-B13','CENTRAL GOVT PAID: the excise cut','3a - 3b'),
 ('4','=B7-B11-B14','OIL COMPANIES PAID: what is left of the bill','1c - 2d - 3c'),
 ('5a','=B11/B7','Consumers\' share of the bill','2d / 1c'),
 ('5b','=B14/B7','Central govt\'s share','3c / 1c'),
 ('5c','=B15/B7','Oil companies\' share','4 / 1c'),
]
for i,(st,f,what,how) in enumerate(steps):
    rr=5+i
    w.cell(rr,1,st); x=w.cell(rr,2,f); w.cell(rr,3,what); w.cell(rr,4,how)
    x.number_format='0%' if st.startswith('5') else '0.00'
    if what.isupper() or what.split(':')[0].isupper(): 
        for j in range(1,5): w.cell(rr,j).font=B
rr=5+len(steps)+1
w.cell(rr,1,'Reverse example: petrol at $77 crude (same logic as the Scenarios sheet)').font=Font(bold=True,size=11); rr+=1
pcrack=f"({base('Monthly_inputs','C')}-{base('Monthly_inputs','B')})"
rev=[
 ('6a',f"={pcrack}",'Pre-war "crack": how much more petrol cost than crude, $/bbl','Average Jan-Feb 2026 of (petrol $/bbl - crude $/bbl). We assume it returns to this.'),
 ('6b',f"=(77+B{rr})*{K['FX']}/{K['LPB']}",'Cost of a litre of petrol if crude is $77 (Rs)','(77 + crack) x INR 93 / 158.987'),
 ('6c',f"=B{rr+1}-{pre_cost}",'How much more that is than the pre-war cost','6b - 1a'),
 ('6d',f"=Monthly_calc!E{DEC}-{base('Monthly_calc','E')}",'How much more the oil company gets today than pre-war (Rs/l)','Dec 2026 vs Jan-Feb 2026, Monthly_calc column E. Today\'s pump price is higher and excise lower, so this is up'),
 ('6e',f"=B{rr+3}-B{rr+2}",'FREED UP per litre at $77','6d - 6c. If positive, the oil company is better off than pre-war by this much'),
 ('6f',f"=B{rr+4}-{K['CUT']}",'Left after putting the Rs10 excise back','6e - 10. Negative = not enough to restore it fully, so nothing for a pump price cut'),
]
for i,(st,f,what,how) in enumerate(rev):
    q=rr+i
    w.cell(q,1,st); x=w.cell(q,2,f); w.cell(q,3,what); w.cell(q,4,how); x.number_format='0.00'
    if what.split(' ')[0].isupper():
        for j in range(1,5): w.cell(q,j).font=B
w.column_dimensions['A'].width=6; w.column_dimensions['B'].width=10; w.column_dimensions['C'].width=60; w.column_dimensions['D'].width=90

# ---------- Scenarios ----------
s=wb.create_sheet('Scenarios')
box(s,['WHAT THIS SHEET DOES: THE REVERSE TEST',
 'Question: if crude falls in 2027, how much money is freed up, and is it enough to (1) put the Rs10 excise back and then (2) cut pump prices?',
 'Assumptions: pump prices and excise stay where they are today (Dec 2026); INR = 93 (Constants); the gap between petrol/diesel and crude prices goes back to its pre-war size.',
 '"Freed up" = how much better off the oil company is per litre than before the war. It is (how much more it gets today than pre-war) minus (how much more the fuel costs at that crude price than pre-war).',
 'See Worked_example (steps 6a-6f) for the $77 petrol case done by hand.'],8)
explain_row(s,HDR-1,['Crude price tested, $/bbl (blue: change it to test any price)',
 '= (oil co. gets today - got pre-war) - (petrol cost at this crude price - petrol cost pre-war). Petrol cost at this crude price = (crude + pre-war petrol crack) x INR 93 / 158.987.',
 '= same for diesel, using the pre-war diesel crack.',
 '= (petrol freed up x 61bn litres + diesel freed up x 117bn litres) / 1000. Rs trillion a year.',
 '= "Yes" if petrol freed up >= Rs10 (enough to restore the excise cut fully).',
 '= same for diesel.',
 '= what is left after restoring the Rs10 excise, x (1 + VAT) to turn it into a pump price cut. Zero if nothing is left.',
 '= same for diesel.'])
header(s,HDR,['Crude $/bbl','Petrol: freed up Rs/l','Diesel: freed up Rs/l','Rs tn a year (both fuels)','Enough to restore full Rs10 excise on petrol?','...on diesel?','Petrol pump cut possible after that, Rs/l','Diesel pump cut possible after that, Rs/l'])
pcr=f"({base('Monthly_inputs','C')}-{base('Monthly_inputs','B')})"
dcr=f"({base('Monthly_inputs','D')}-{base('Monthly_inputs','B')})"
r=HDR
for crude in [60,65,70,77,86,95]:
    r+=1
    fp=f"=(Monthly_calc!E{DEC}-{base('Monthly_calc','E')})-((A{r}+{pcr})*{K['FX']}/{K['LPB']}-{base('Monthly_calc','C')})"
    fd=f"=(Monthly_calc!F{DEC}-{base('Monthly_calc','F')})-((A{r}+{dcr})*{K['FX']}/{K['LPB']}-{base('Monthly_calc','D')})"
    vals=[crude,fp,fd,f"=(B{r}*{K['VOLP']}+C{r}*{K['VOLD']})/1000",f'=IF(B{r}>={K["CUT"]},"Yes","No")',f'=IF(C{r}>={K["CUT"]},"Yes","No")',
      f"=MAX(0,B{r}-{K['CUT']})*(1+{K['VATP']})",f"=MAX(0,C{r}-{K['CUT']})*(1+{K['VATD']})"]
    for j,v in enumerate(vals,1):
        x=s.cell(r,j,v)
        if j in (2,3,4,7,8): x.number_format='0.0'
    s.cell(r,1).font=IN
SC_ROWS=(HDR+1,r)
r+=2
s.cell(r,1,'Break-even crude prices').font=Font(bold=True,size=11)
s.cell(r,3,'What it means, and how it is calculated').font=B
be=[
 ('Petrol: full excise restoration, no pump change',f"=(((Monthly_calc!E{DEC}-{base('Monthly_calc','E')})-{K['CUT']}+{base('Monthly_calc','C')})*{K['LPB']}/{K['FX']})-{pcr}",
  'The crude price at which "freed up" = exactly Rs10. Above it, the government cannot take back the whole excise cut without raising pump prices or leaving oil companies below pre-war margins. Solved from the formula in column B above.'),
 ('Diesel: same',f"=(((Monthly_calc!F{DEC}-{base('Monthly_calc','F')})-{K['CUT']}+{base('Monthly_calc','D')})*{K['LPB']}/{K['FX']})-{dcr}",'Same for diesel.'),
 ('Petrol: pump price back to pre-war (excise restored)',f"=({base('Monthly_calc','C')}*{K['LPB']}/{K['FX']})-{pcr}",
  'The crude price at which petrol costs (in rupees, at INR 93) the same as before the war. Only below this can the pump price go all the way back to Rs94.77 with the excise restored. It is a bit below the pre-war crude price because the rupee is weaker now (93 vs ~91).'),
 ('Diesel: same',f"=({base('Monthly_calc','D')}*{K['LPB']}/{K['FX']})-{dcr}",'Same for diesel (back to Rs87.67).'),
]
for i,(a,f,t) in enumerate(be):
    q=r+1+i
    s.cell(q,1,a); x=s.cell(q,2,f); x.number_format='0.0'; s.cell(q,3,t).alignment=WRAP
    s.merge_cells(start_row=q,start_column=3,end_row=q,end_column=8); s.row_dimensions[q].height=45
BE_ROWS=(r+1,r+4)

# ---------- Sources ----------
so=wb.create_sheet('Sources')
box(so,['WHERE EVERY NUMBER CAME FROM','All public and free. Checked on 9 Dec 2026.'],3)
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
    for i in range(1,12): sh.column_dimensions[L(i)].width=17
    sh.freeze_panes=sh.cell(HDR+1,2)
wb.save(OUT)
print('ok',DEC_ROWS,SC_ROWS,BE_ROWS)
