# Test 03g (11 Dec 2026): the 3b spread and ex-refiner margin on an ANNUAL basis (Sai: use annual, quarterly only as a data point).
# Adds sheet Spread_annual_exRef to test-03-data.xlsx with formulas on the existing Spread_monthly and Spread_vs_exRefiners sheets,
# then recalculate:  soffice --headless --convert-to xlsx --outdir /tmp/recalc test-03-data.xlsx && cp /tmp/recalc/test-03-data.xlsx .
import os, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
HERE=os.path.dirname(os.path.abspath(__file__)); F=HERE+'/test-03-data.xlsx'
wb=openpyxl.load_workbook(F)
if 'Spread_annual_exRef' in wb.sheetnames: del wb['Spread_annual_exRef']
ws=wb.create_sheet('Spread_annual_exRef')
BOX=PatternFill('solid',fgColor='F2F2F2'); NOTE=PatternFill('solid',fgColor='FFF2CC'); H=PatternFill('solid',fgColor='DDEBF7'); W=Alignment(wrap_text=True,vertical='top')
lines=['WHAT THIS SHEET DOES (follow-up 3g, 11 Dec 2026): the same test as 3b/3f, but by fiscal year',
 'Spread for a fiscal year = average of the 12 monthly spreads (Spread_monthly col F) in that year. Margin = manufacturing ex-refiners, operating profit summed over the 4 quarters / sales summed (Spread_vs_exRefiners cols H, I). Change = this year minus last year, pp.',
 'FY27 = first two quarters only (Apr-Sep 2026 for margins; Apr-Oct 2026 for prices), a part-year data point; its margin change is H1 FY27 vs H1 FY26 (like for like on season).',
 'Reading: on annual data the link shows in the big years (FY21 tailwind: margin +3.0pp; FY22-23 squeeze: margins held in FY22, then -3.2pp in FY23). In small-spread years margins often move the other way. FY27 so far (-6.2pp) is the third-widest gap in this history.']
for i,t in enumerate(lines,1):
    c=ws.cell(i,1,t); c.fill=BOX; c.alignment=W; ws.merge_cells(start_row=i,start_column=1,end_row=i,end_column=7); ws.row_dimensions[i].height=30
ws['A1'].font=Font(bold=True,size=12)
ex=['Fiscal year','=AVERAGEIF over Spread_monthly col G starting with this FY','=SUMIF ex-refiner sales over the FY','=SUMIF ex-refiner operating profit over the FY','= D / C x 100','= E - E one row up','Months / quarters in the year']
hd=['Fiscal year','Price spread (output - input), pp','Ex-refiner sales, Rs cr','Ex-refiner op. profit, Rs cr','Ex-refiner margin, %','Margin change vs last year, pp','Coverage']
for j,t in enumerate(ex,1): c=ws.cell(6,j,t); c.fill=NOTE; c.font=Font(italic=True,size=9); c.alignment=W
for j,t in enumerate(hd,1): c=ws.cell(7,j,t); c.fill=H; c.font=Font(bold=True); c.alignment=W
ws.row_dimensions[6].height=45; ws.row_dimensions[7].height=40
years=['2014-15','2015-16','2016-17','2017-18','2018-19','2019-20','2020-21','2021-22','2022-23','2023-24','2024-25','2025-26','2026-27']
for k,y in enumerate(years):
    r=8+k; lab=f"FY{int(y[:4])%100+1:02d}"+(' (H1)' if y=='2026-27' else '')
    ws.cell(r,1,lab)
    ws.cell(r,2,f'=AVERAGEIF(Spread_monthly!$G$8:$G$400,"{y}*",Spread_monthly!$F$8:$F$400)').number_format='0.0'
    ws.cell(r,3,f'=SUMIF(Spread_vs_exRefiners!$A$8:$A$100,"{y}*",Spread_vs_exRefiners!$H$8:$H$100)').number_format='#,##0'
    ws.cell(r,4,f'=SUMIF(Spread_vs_exRefiners!$A$8:$A$100,"{y}*",Spread_vs_exRefiners!$I$8:$I$100)').number_format='#,##0'
    ws.cell(r,5,f'=D{r}/C{r}*100').number_format='0.0'
    if y=='2026-27':
        R='Spread_vs_exRefiners!$A$8:$A$100'; Hs='Spread_vs_exRefiners!$H$8:$H$100'; Is='Spread_vs_exRefiners!$I$8:$I$100'
        h1=f'(SUMIF({R},"2025-26 Q1",{Is})+SUMIF({R},"2025-26 Q2",{Is}))/(SUMIF({R},"2025-26 Q1",{Hs})+SUMIF({R},"2025-26 Q2",{Hs}))*100'
        ws.cell(r,6,f'=E{r}-{h1}').number_format='0.0'
    elif k: ws.cell(r,6,f'=E{r}-E{r-1}').number_format='0.0'
    ws.cell(r,7,f'=COUNTIF(Spread_monthly!$G$8:$G$400,"{y}*")&" months / "&COUNTIF(Spread_vs_exRefiners!$A$8:$A$100,"{y}*")&" qtrs"')
for c,w in zip('ABCDEFG',[12,16,16,16,14,16,18]): ws.column_dimensions[c].width=w
wb.save(F); print('ok')
