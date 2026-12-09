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
wb=openpyxl.Workbook()
B=Font(bold=True); H=PatternFill('solid',fgColor='DDEBF7'); IN=Font(color='0000FF')
# README
ws=wb.active; ws.title='README'
for r in [
 ['Test 01: Who absorbed the 2026 oil shock, and who gets the benefit if crude falls?'],
 ['Built 9 Dec 2026. Every number in blue on the Inputs sheets is typed from a source; black cells are formulas.'],
 [''],
 ['Sheets'],
 ['Monthly_inputs','PPAC monthly prices ($/bbl), FRED INR, Delhi pump prices, central excise. Apr 2025 to Dec 2026 (Dec = month to date).'],
 ['Monthly_calc','Converts to Rs/litre and backs out what the oil companies were getting per litre, before taxes.'],
 ['Decomposition','Splits the rise in cost per litre (pre-war Jan-Feb 2026 vs later months) between consumers, central govt (excise), states (VAT) and oil companies.'],
 ['Scenarios','Runs it in reverse: at $65 / $77 / $86 / $95 crude, how much per litre is freed up, and who could take it.'],
 ['Sources','All sources and data notes.'],
 [''],
 ['Units: Rs per litre unless stated. 1 barrel = 158.987 litres.'],
]: ws.append(r)
ws['A1'].font=Font(bold=True,size=13); ws.column_dimensions['A'].width=18; ws.column_dimensions['B'].width=120
# Constants
c=wb.create_sheet('Constants')
consts=[('Litres per barrel',158.987,'Standard'),
('Delhi VAT on petrol',0.194,'Delhi VAT 19.40% ad valorem (IOCL price build-up). Assumed unchanged through 2026'),
('Delhi VAT on diesel',0.1675,'Delhi VAT 16.75% ad valorem (IOCL price build-up). Assumed unchanged through 2026'),
('Petrol sales, bn litres a year',61.0,'PPAC: MS sales Apr-Nov FY27 = 30,362 thousand tonnes; x1.342 litres/kg (density 0.745), annualised x12/8'),
('Diesel sales, bn litres a year',117.0,'PPAC: HSD sales Apr-Nov FY27 = 64,766 thousand tonnes; x1.205 litres/kg (density 0.83), annualised x12/8'),
('Scenario INR per USD',93.0,'Assumption, close to the Nov 2026 average (93.90) and ~92.8 spot in early Dec'),
('Excise cut, Rs/litre',10.0,'27 Mar 2026: SAED on petrol 13 -> 3, on diesel 10 -> 0')]
c.append(['Constant','Value','Source / note'])
for x in consts: c.append(list(x))
for r in range(2,len(consts)+2): c.cell(r,2).font=IN
for cc in c[1]: cc.font=B; cc.fill=H
c.column_dimensions['A'].width=34; c.column_dimensions['C'].width=110
# Monthly inputs
mi=wb.create_sheet('Monthly_inputs')
hdr=['Month','Indian crude basket $/bbl','Petrol 92RON Singapore $/bbl','Diesel 10ppm Arab Gulf $/bbl','INR per USD (monthly avg)','Delhi petrol pump price','Delhi diesel pump price','Central excise petrol','Central excise diesel']
mi.append(hdr)
for i,m in enumerate(months):
    mi.append([m,icb[i],ms[i],hsd[i],inr[i],rspP[i],rspD[i],exP[i],exD[i]])
for row in mi.iter_rows(min_row=2,min_col=2):
    for x in row: x.font=IN
n=len(months); last=n+1
mi.append([]); mi.append(['* Dec 2026 = PPAC month-to-date average to 7-8 Dec; INR for Dec uses the Nov average.'])
mi.append(['May 2026 pump prices are day-weighted averages (hikes on 15, 19, 23 and 25 May).'])
mi.append(['Mar 2026 excise uses the old rate: the Rs10 cut took effect on 27 Mar.'])
# Monthly calc
mc=wb.create_sheet('Monthly_calc')
mc.append(['Month','Crude cost Rs/l','Petrol product cost Rs/l','Diesel product cost Rs/l',
 'Petrol: OMC realisation before taxes Rs/l','Diesel: OMC realisation before taxes Rs/l',
 'Petrol: realisation minus product cost','Diesel: realisation minus product cost',
 'Petrol: realisation minus crude cost','Diesel: realisation minus crude cost'])
for r in range(2,last+1):
    mc.append([f"=Monthly_inputs!A{r}",
      f"=Monthly_inputs!B{r}*Monthly_inputs!E{r}/Constants!$B$2",
      f"=Monthly_inputs!C{r}*Monthly_inputs!E{r}/Constants!$B$2",
      f"=Monthly_inputs!D{r}*Monthly_inputs!E{r}/Constants!$B$2",
      f"=Monthly_inputs!F{r}/(1+Constants!$B$3)-Monthly_inputs!H{r}",
      f"=Monthly_inputs!G{r}/(1+Constants!$B$4)-Monthly_inputs!I{r}",
      f"=E{r}-C{r}",f"=F{r}-D{r}",f"=E{r}-B{r}",f"=F{r}-B{r}"])
mc.append([]); mc.append(['"Realisation" = pump price minus Delhi VAT minus central excise. It still includes dealer commission (~Rs3-4/l), freight and other costs, so its LEVEL is not a margin. Only its CHANGE over time is used.'])
# Decomposition: base = Jan-26, Feb-26 rows (11,12)
d=wb.create_sheet('Decomposition')
d.append(['Change vs pre-war base (Jan-Feb 2026 average), Rs per litre. Product-cost view = the fuel retailing business alone. Crude-cost view = an integrated refiner-retailer (IOC/BPCL/HPCL).'])
d.append([])
d.append(['Product','Period','Rise in cost','Paid by consumers (ex-VAT)','Absorbed by centre (excise cut)','Absorbed by oil companies','Memo: extra VAT to Delhi govt','Consumers %','Centre %','OMCs %','Cost view'])
periods=[('Mar-26',13,13),('Apr-Jun 26 (Q1)',14,16),('Jul-Sep 26 (Q2)',17,19),('Oct-26',20,20),('Nov-26',21,21),('Dec-26 MTD',22,22)]
def avg(sheet,col,a,b): return f"AVERAGE({sheet}!{col}{a}:{col}{b})"
for prod,costcol_p,costcol_c,rsp,ex,vat in [('Petrol','C','B','F','H','$B$3'),('Diesel','D','B','G','I','$B$4')]:
  for view,cc in [('Product cost',costcol_p),('Crude cost',costcol_c)]:
    for name,a,b in periods:
        r=d.max_row+1
        dc=f"={avg('Monthly_calc',cc,a,b)}-{avg('Monthly_calc',cc,11,12)}"
        cons=f"=({avg('Monthly_inputs',rsp,a,b)}-{avg('Monthly_inputs',rsp,11,12)})/(1+Constants!{vat})"
        cen=f"=-({avg('Monthly_inputs',ex,a,b)}-{avg('Monthly_inputs',ex,11,12)})"
        d.append([prod,name,dc,cons,cen,f"=C{r}-D{r}-E{r}",f"=({avg('Monthly_inputs',rsp,a,b)}-{avg('Monthly_inputs',rsp,11,12)})-D{r}",f"=D{r}/C{r}",f"=E{r}/C{r}",f"=F{r}/C{r}",view])
for row in d.iter_rows(min_row=4):
    for x in row[7:10]: x.number_format='0%'
    for x in row[2:7]: x.number_format='0.0'
# Scenarios
s=wb.create_sheet('Scenarios')
s.append(['Reverse test: if crude falls, how much per litre is freed up vs the pre-war position, at today\'s pump prices and today\'s (cut) excise? Cracks assumed back at pre-war (Jan-Feb 2026) levels. INR from Constants.'])
s.append([])
s.append(['Crude $/bbl','Petrol: freed up Rs/l','Diesel: freed up Rs/l','Rs tn a year (both fuels)','Enough to restore full Rs10 excise on petrol?','...on diesel?','Petrol pump cut possible after full excise restoration (Rs/l, incl VAT)','Diesel pump cut possible after full excise restoration (Rs/l, incl VAT)'])
# freed up = (current realisation - pre-war realisation) - (scenario cost - pre-war cost)
# current realisation: Dec-26 row 22 ; pre-war: avg rows 11-12. scenario product cost = (crude + prewar crack)*INR/159
for crude in [60,65,70,77,86,95]:
    r=s.max_row+1
    pcrack="(AVERAGE(Monthly_inputs!C11:C12)-AVERAGE(Monthly_inputs!B11:B12))"
    dcrack="(AVERAGE(Monthly_inputs!D11:D12)-AVERAGE(Monthly_inputs!B11:B12))"
    fp=f"=(Monthly_calc!E22-AVERAGE(Monthly_calc!E11:E12))-((A{r}+{pcrack})*Constants!$B$7/Constants!$B$2-AVERAGE(Monthly_calc!C11:C12))"
    fd=f"=(Monthly_calc!F22-AVERAGE(Monthly_calc!F11:F12))-((A{r}+{dcrack})*Constants!$B$7/Constants!$B$2-AVERAGE(Monthly_calc!D11:D12))"
    s.append([crude,fp,fd,f"=(B{r}*Constants!$B$5+C{r}*Constants!$B$6)/1000",f'=IF(B{r}>=Constants!$B$8,"Yes","No")',f'=IF(C{r}>=Constants!$B$8,"Yes","No")',
      f"=MAX(0,B{r}-Constants!$B$8)*(1+Constants!$B$3)",f"=MAX(0,C{r}-Constants!$B$8)*(1+Constants!$B$4)"])
    s.cell(r,1).font=IN
for row in s.iter_rows(min_row=4):
    for x in row[1:4]+row[6:8]: x.number_format='0.0'
s.append([]); s.append(['Break-even crude (formula): the crude price at which full excise restoration is possible with no pump price change and pre-war OMC margins.'])
r=s.max_row+1
s.append(['Petrol break-even $/bbl',f"=((Monthly_calc!E22-AVERAGE(Monthly_calc!E11:E12)-Constants!$B$8+AVERAGE(Monthly_calc!C11:C12))*Constants!$B$2/Constants!$B$7)-(AVERAGE(Monthly_inputs!C11:C12)-AVERAGE(Monthly_inputs!B11:B12))"])
s.append(['Diesel break-even $/bbl',f"=((Monthly_calc!F22-AVERAGE(Monthly_calc!F11:F12)-Constants!$B$8+AVERAGE(Monthly_calc!D11:D12))*Constants!$B$2/Constants!$B$7)-(AVERAGE(Monthly_inputs!D11:D12)-AVERAGE(Monthly_inputs!B11:B12))"])
s.append(['Petrol: crude at which pump price returns to pre-war level with excise restored',f"=((AVERAGE(Monthly_calc!C11:C12))*Constants!$B$2/Constants!$B$7)-(AVERAGE(Monthly_inputs!C11:C12)-AVERAGE(Monthly_inputs!B11:B12))"])
s.append(['Diesel: same',f"=((AVERAGE(Monthly_calc!D11:D12))*Constants!$B$2/Constants!$B$7)-(AVERAGE(Monthly_inputs!D11:D12)-AVERAGE(Monthly_inputs!B11:B12))"])
for rr in range(r,r+4): s.cell(rr,2).number_format='0.0'
# Sources
so=wb.create_sheet('Sources')
for x in [
 ['Series','Source','Checked'],
 ['Indian crude basket, petrol 92RON, diesel 10ppm gasoil, monthly $/bbl','PPAC, International Prices (ppac.gov.in/prices/international-prices-of-crude-oil, -petrol, -diesel), FY24-FY27 tables','9 Dec 2026, updated 8 Dec'],
 ['INR per USD monthly average','FRED EXINUS (Fed H.10). Nov 2026 marked preliminary','9 Dec 2026'],
 ['Delhi pump prices, daily','PPAC, RSP of petrol and diesel in metro cities since 16.6.2017 (PDF, 8 Dec 2026)','9 Dec 2026'],
 ['Central excise rates','PPAC customs and excise tariff table (27.03.2026); Business Today 27 Mar 2026 for the before/after','9 Dec 2026'],
 ['Fuel sales volumes','PPAC products-wise consumption, FY27 Apr-Nov','9 Dec 2026'],
 ['Cross-checks','Excise cut revenue cost Rs1.75tn/yr (Business Today, 27 Mar 2026). OMC under-recoveries Rs2.19tn to 30 Jun (Minister via Kotak Neo, 3 Jul 2026). Oct 2026 under-recovery ~Rs9/l petrol, ~Rs12/l diesel, Rs570cr/day (ICRA via ThePrint, 3 Nov 2026)',''],
]: so.append(x)
so.column_dimensions['A'].width=60; so.column_dimensions['B'].width=110
for sh in [mi,mc,d,s]:
    for cc in sh[1 if sh not in (d,s) else 3]: cc.font=B; cc.fill=H; cc.alignment=Alignment(wrap_text=True)
    for i in range(1,12): sh.column_dimensions[L(i)].width=18
wb.save(OUT); print('ok')
