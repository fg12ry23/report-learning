import csv, matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
out="/mnt/project-files/learning/outlook-2027/sections/sector-weights/metals-prices-dec26/"
import os; os.makedirs(out,exist_ok=True)
months=["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec*"]
days=[21,20,22,20,19,22,23,20,22,23,21,11]
cu=[13088.88,12967.83,12498.98,12891.38,13507.13,13574.32,13525.17,14353.40,14483.39,13900.63,13165.88,12074.64]
cu_days=[21,20,22,20,19,22,23,20,22,23,21,11]
al=[3148.40,3065.35,3370.16,3600.63,3670.18,3458.64,3155.98,3249.63,3276.82,3061.11,3106.79,2959.95]
al_days=[21,20,22,20,19,22,23,20,22,22,21,11]
zn=[3220.17,3320.80,3187.91,3361.55,3488.21,3540.50,3596.11,3690.60,4019.70,3820.43,3749.10,3530.91]
zn_days=[21,20,22,20,19,22,23,21,22,22,21,11]
spot={"Copper":11510.5,"Aluminium":2770.0,"Zinc":3401.0}
data={"Copper":(cu,cu_days),"Aluminium":(al,al_days),"Zinc":(zn,zn_days)}
def wavg(v,d,i0): return sum(a*b for a,b in zip(v[i0:],d[i0:]))/sum(d[i0:])
rows=[]
for m,(v,d) in data.items():
    ytd=wavg(v,d,0); fy=wavg(v,d,3); s=spot[m]; pk=max(v)
    rows.append((m,ytd,fy,pk,months[v.index(pk)],s,s/fy-1,s/pk-1))
for r in rows: print(r[0], "CY26 avg %.0f FY27TD avg %.0f peak-month %.0f (%s) spot %.0f vs FY27TD %+.1f%% vs peak %+.1f%%"%(r[1],r[2],r[3],r[4],r[5],100*r[6],100*r[7]))
# chart
fig,ax=plt.subplots(1,3,figsize=(13,4.2))
cols={"Copper":"#b5651d","Aluminium":"#7a8b99","Zinc":"#4a6fa5"}
for a,(m,(v,d)) in zip(ax,data.items()):
    a.plot(range(12),v,marker="o",color=cols[m],lw=2,label="Monthly average (cash)")
    fy=wavg(v,d,3); a.axhline(fy,ls="--",color="grey",lw=1); a.text(0,fy,"FY27-to-date avg %.0f"%fy,va="bottom",fontsize=8,color="grey")
    a.scatter([11.4],[spot[m]],color="red",zorder=5); a.annotate("15 Dec\n%.0f"%spot[m],(11.4,spot[m]),xytext=(8.3,spot[m]),fontsize=8,color="red")
    a.set_title(m+" (LME cash, US$/t)",fontsize=10); a.set_xticks(range(12)); a.set_xticklabels([x[0] for x in months],fontsize=8)
    a.spines[["top","right"]].set_visible(False); a.grid(axis="y",alpha=.3)
fig.suptitle("Base metals in 2026: all three are now below their FY27-to-date average (Dec* = 1-15 Dec)",fontsize=11)
fig.text(0.01,0.01,"Source: LME cash-settlement prices via westmetall.com daily table; monthly averages = simple mean of daily values. FY27-to-date = Apr-Dec 2026, trading-day weighted.",fontsize=7)
plt.tight_layout(rect=[0,0.04,1,0.95]); plt.savefig(out+"chart-base-metals-2026.png",dpi=200)
# profits
prof={}
with open("/mnt/project-files/learning/outlook-2027/sections/sector-weights/raw/nse100_companies_14dec.csv") as f:
    for r in csv.DictReader(f):
        if r["sector"]=="Metals": prof[r["name"]]=[float(r[k]) for k in ["ni26","ni27","ni28","ni29"]]
steel=["JSW Steel","Tata Steel","Jindal Steel"]; nonf=["Hindalco","Hindustan Zinc","Vedanta"]
for g,n in [("Steel",steel),("Non-ferrous",nonf)]:
    t=[sum(prof[x][i] for x in n)/1000 for i in range(4)]
    print(g,["%.0f"%x for x in t],"FY27 %+.0f%% FY28 %+.1f%% FY29 %+.1f%%"%(100*(t[1]/t[0]-1),100*(t[2]/t[1]-1),100*(t[3]/t[2]-1)))
# workbook
wb=Workbook(); ws=wb.active; ws.title="README"; b=Font(bold=True)
for line in ["Base metal prices check, 16 Dec 2026 (for the metals Under call)","",
 "What this does: shows where LME copper, aluminium and zinc prices are now versus their 2026 path, and splits the NSE100 metals profit forecasts into steel and non-ferrous.",
 "Data: LME cash-settlement daily prices, 2 Jan-15 Dec 2026, read from westmetall.com (which republishes LME official prices). The LME site itself is not reachable from here, so the monthly averages were computed from that page's daily table, not downloaded as a file.",
 "Profits: your Earnings Driver_2027 Sheet5 (NSE100), already in raw/nse100_companies_14dec.csv, INR mn, converted to INR bn.",
 "Assumptions: FY27 = Apr 2026-Mar 2027, so FY27-to-date = Apr-15 Dec 2026, averaged with trading-day weights. December is 1-15 Dec only.",
 "Steel: no clean free daily India HRC series; latest Mumbai mill offer is in the Steel sheet with its source.",
 "Worked example (copper): FY27-to-date avg = sum(month avg x trading days, Apr-Dec) / sum(trading days) = 13,585. Spot 11,510.5 / 13,585 - 1 = -15.3%."]:
    ws.append([line])
ws.column_dimensions["A"].width=140; ws["A1"].font=Font(bold=True,size=13)
ws=wb.create_sheet("Monthly_LME")
ws.append(["In plain English: monthly average LME cash price for each metal in 2026, with the number of trading days used. Dec is 1-15 Dec."]); ws.append([])
ws.append(["Month","Copper US$/t","Cu days","Aluminium US$/t","Al days","Zinc US$/t","Zn days"])
ws.append(["What it is","Mean of daily LME copper cash settlement","Trading days in mean","Mean of daily LME aluminium cash settlement","Trading days","Mean of daily LME zinc cash settlement","Trading days"])
for i in range(12): ws.append([months[i]+" 2026",cu[i],cu_days[i],al[i],al_days[i],zn[i],zn_days[i]])
ws.append(["Spot 15 Dec",spot["Copper"],"",spot["Aluminium"],"",spot["Zinc"],""])
for r in ws.iter_rows(min_row=3,max_row=3):
    for c in r: c.font=b
ws=wb.create_sheet("Spot_vs_average")
ws.append(["In plain English: how far today's price is below the average so far this fiscal year and below the best month. Earnings for FY27 are being earned at the average; FY28 starts from roughly today's level."]); ws.append([])
ws.append(["Metal","CY2026 avg","FY27-to-date avg (Apr-Dec)","Peak month avg","Peak month","Spot 15 Dec","Spot vs FY27-to-date","Spot vs peak month"])
ws.append(["What it is","Trading-day weighted, Jan-Dec","Trading-day weighted, Apr-Dec","Highest monthly average","","LME cash","Spot / FY27TD avg - 1","Spot / peak month - 1"])
for i,r in enumerate(rows,start=5):
    ws.append([r[0],round(r[1]),round(r[2]),round(r[3]),r[4],r[5],f"=F{i}/C{i}-1",f"=F{i}/D{i}-1"])
    ws[f"G{i}"].number_format=ws[f"H{i}"].number_format="0.0%"
for c in ws[3]: c.font=b
ws=wb.create_sheet("Profits_split")
ws.append(["In plain English: consensus net profit for the six NSE100 metals names, split into steel and non-ferrous (aluminium, zinc, diversified). INR bn."]); ws.append([])
ws.append(["Company","Group","FY26","FY27E","FY28E","FY29E"])
for n in steel+nonf: ws.append([n,"Steel" if n in steel else "Non-ferrous"]+[round(x/1000,1) for x in prof[n]])
ws.append(["Steel total","",*[f"=SUMIF($B$4:$B$9,\"Steel\",{c}4:{c}9)" for c in "CDEF"]])
ws.append(["Non-ferrous total","",*[f"=SUMIF($B$4:$B$9,\"Non-ferrous\",{c}4:{c}9)" for c in "CDEF"]])
ws.append(["Steel growth","","",*[f"={c}10/{p}10-1" for p,c in zip("CDE","DEF")]])
ws.append(["Non-ferrous growth","","",*[f"={c}11/{p}11-1" for p,c in zip("CDE","DEF")]])
for r in (12,13):
    for c in "DEF": ws[f"{c}{r}"].number_format="0.0%"
for c in ws[3]: c.font=b
ws=wb.create_sheet("Outlooks_and_steel")
ws.append(["In plain English: published balances and forecasts, with who said it and when. These are third-party views, not our numbers."]); ws.append([])
ws.append(["Item","Number","Source","Date"])
for r in [
 ("ICSG refined copper balance 2026 / 2027","+104kt / +368kt surplus","ICSG via IndexBox/Mining.com","Oct 2026"),
 ("ICSG copper usage growth 2027 / refined output growth 2027","+2.5% / +3.4%","ICSG","Oct 2026"),
 ("ILZSG refined zinc balance 2026 / 2027","-88kt deficit / +25kt surplus","ILZSG via IndexBox/Mining Weekly","Oct 2026"),
 ("S&P primary aluminium balance 2026 / 2027","-995kt deficit / +273kt surplus","S&P Global","9 Dec 2026"),
 ("S&P LME 3M aluminium avg 2027 (vs 2026)","$2,778 (vs $3,213)","S&P Global Energy Horizons","9 Dec 2026"),
 ("Copper 2027 avg forecasts, range","JPM $11,750; StanChart $12,388; World Bank $13,000; ING $13,100; MS $13,675; BofA $14,617; GS $15,400","Skillings compilation","Oct-Dec 2026"),
 ("India crude steel output Apr-Nov FY27","113.5 Mt, +2.8%","Ministry of Steel (provisional) via DD India","Dec 2026"),
 ("India finished steel consumption Apr-Nov FY27","113.4 Mt, +7.6%","Ministry of Steel","Dec 2026"),
 ("India finished steel imports Apr-Nov FY27","5.64 Mt, +33.3%","Ministry of Steel","Dec 2026"),
 ("India finished steel exports Apr-Nov FY27","4.28 Mt, ~flat","Ministry of Steel","Dec 2026"),
 ("India safeguard duty on flat steel","12% to 20 Apr 26; 11.5% to 20 Apr 27; 11% to 20 Apr 28; HRC exempt above $675/t CIF","Finance ministry notice via Argus","Dec 2025"),
 ("Mumbai HRC mill offer","INR 62,500-63,000/t ex-works ex-GST, steady","Wisevoter (citing SMM)","7 Dec 2026"),
 ("China steel exports Nov / Jan-Nov 2026","10.72 Mt / 106.2 Mt (-1.4% yoy)","China Customs via SMM","9 Dec 2026"),
]: ws.append(list(r))
for c in ws[3]: c.font=b
for s in wb.worksheets[1:]:
    for col in "ABCDEFGH": s.column_dimensions[col].width=22
wb["Outlooks_and_steel"].column_dimensions["B"].width=70
wb.save(out+"metals-prices-dec26.xlsx")
