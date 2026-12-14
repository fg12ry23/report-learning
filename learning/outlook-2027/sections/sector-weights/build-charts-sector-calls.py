# Charts for sector-weights.xlsx v5 (company level). Reads cached values after LibreOffice recalc.
import os, openpyxl, matplotlib
matplotlib.use('Agg'); import matplotlib.pyplot as plt
from matplotlib.patches import Rectangle
HERE=os.path.dirname(os.path.abspath(__file__)); OUT=HERE+'/charts/'; os.makedirs(OUT,exist_ok=True)
wb=openpyxl.load_workbook(HERE+'/sector-weights.xlsx',data_only=True)
BLUE,ORANGE,GREY='#257de0','#f47230','#9a9a9a'; TXT,TXT2,GRID='#191919','#666666','#e6e6e6'
COL={'Over':BLUE,'Equal':GREY,'Under':ORANGE}
plt.rcParams.update({'font.family':'DejaVu Sans','font.size':10,'axes.edgecolor':GRID,'axes.labelcolor':TXT2,'xtick.color':TXT2,'ytick.color':TXT2,'axes.spines.top':False,'axes.spines.right':False})
SRC='Source: Bloomberg BEST consensus, 99 NSE100 companies (Sai\'s Earnings Driver_2027, 14 Dec 2026); history P/E Sai\'s SectorWts; margins NSE200 (Test 08). Draft, 14 Dec 2026.'
def title(fig,t,s):
    fig.text(0.01,0.975,t,fontsize=13,weight='bold',color=TXT,va='top'); fig.text(0.01,0.925,s,fontsize=10,color=TXT2,va='top'); fig.text(0.01,0.012,SRC,fontsize=7.5,color=TXT2)
SHORT={'Discretionary ex-autos (incl. durables)':'Discretionary ex-autos','Media/Telecom':'Telecom','Consumer Staples':'Staples'}
sh=lambda n:SHORT.get(n,n)
def grab(sheet,ncol=30):
    ws=wb[sheet]; return {ws.cell(r,1).value:[ws.cell(r,c).value for c in range(1,ncol+1)] for r in range(7,24)}
C=grab('Calls'); K=grab('Checks'); F=grab('Company_factors',18)
units=list(C.keys())
order=sorted(units,key=lambda u:(-C[u][13],-C[u][22]))
# Chart 1: scorecard
fig,ax=plt.subplots(figsize=(11,8)); fig.subplots_adjust(top=0.81,bottom=0.06,left=0.2,right=0.98)
cols=['Growth','Valuation','Estimate\nrisk','Macro','Net','Stance','Tilt, pp']
cc={1:'#cfe3fa',0:'#f2f2f2',-1:'#fde0d0'}
for i,u in enumerate(order):
    sc=[C[u][6],C[u][7],C[u][8],C[u][9]]; raw=[C[u][2],C[u][3],C[u][4],C[u][5]]
    for j,v in enumerate(sc):
        ax.add_patch(Rectangle((j,i),0.96,0.9,color=cc[v]))
        lab={1:'+',0:'0',-1:'−'}[v]
        if raw[j]!=v: lab+=f'  (was {"+" if raw[j]>0 else "−" if raw[j]<0 else "0"})'
        ax.text(j+0.48,i+0.45,lab,ha='center',va='center',fontsize=10 if raw[j]==v else 8.5,color=TXT)
    n=C[u][13]; st=C[u][14]; t=C[u][22]
    ax.add_patch(Rectangle((4,i),0.96,0.9,color=cc[(n>0)-(n<0)])); ax.text(4.48,i+0.45,f'{n:+d}' if n else '0',ha='center',va='center',weight='bold')
    ax.text(5.48,i+0.45,st,ha='center',va='center',color=COL[st],weight='bold')
    ax.text(6.48,i+0.45,f'{t:+.1f}' if t else '0',ha='center',va='center')
ax.set_xlim(0,7); ax.set_ylim(len(order),0)
ax.set_yticks([i+0.45 for i in range(len(order))]); ax.set_yticklabels([sh(u) for u in order]); ax.set_xticks([j+0.48 for j in range(7)]); ax.set_xticklabels(cols); ax.xaxis.tick_top()
for s in ax.spines.values(): s.set_visible(False)
ax.tick_params(length=0)
title(fig,'Chart 1. The scorecard: four checks, one net score, one call per sector',
 'Blue +1, orange −1, grey 0. "(was ...)" = a special-case rule changed the score: one name carries the growth (digital, real estate),\nFY27 profit collapsed (OMCs) or profit is at a peak (metals). Autos, cement and chemicals growth is 0 because it is above the\nmarket on full profits but not on free-float profits. Net +1 or more = Over, −1 or less = Under. Tilts add to zero.')
fig.savefig(OUT+'chart1-scorecard.png',dpi=200); plt.close(fig)

# Chart 2: growth vs valuation
fig,ax=plt.subplots(figsize=(10,6.6)); fig.subplots_adjust(top=0.76,bottom=0.13,left=0.1,right=0.96)
ax.axhline(0,color=TXT2,lw=0.8); ax.axvline(0,color=TXT2,lw=0.8)
ax.axvspan(-3,3,color='#f5f5f5',zorder=0); ax.axhspan(-5,5,color='#f5f5f5',zorder=0)
for u in units:
    if u in ('OMCs','Digital Services'): continue
    x=K[u][3]; y=K[u][15]; st=C[u][14]
    ax.scatter(x,y,s=90,color=COL[st],zorder=3,edgecolor='white')
    ax.annotate(sh(u),(x,y),xytext=(6,8) if u=='Chemicals' else (6,-12) if u=='Other financials' else (6,3),textcoords='offset points',fontsize=9,color=TXT)
ax.set_xlabel('Profit growth FY27-29 (CAGR) minus market (12.3%), pp   →  faster'); ax.set_ylabel('P/E gap to own history minus market gap, pp\n↑ dearer than usual vs the market')
for k,c in COL.items(): ax.scatter([],[],color=c,s=60,label=f'{k} (2027 call)')
ax.legend(frameon=False,loc='upper left',fontsize=9); ax.grid(color=GRID,lw=0.6); ax.set_axisbelow(True)
title(fig,'Chart 2. Health care and industrials grow fast but are dear; IT and ex-OMCs are cheap but slow',
 'Grey bands = inside the thresholds (±3pp growth, ±5pp valuation), scored 0. History = FY16-24 average (Sai) except banks and\ntelecom (FY24-26, company data). Valuation only scores if the FY24-26 window agrees: it does not for cement,\nindustrials and utilities, so they score 0. OMCs (base effect) and digital (200x P/E) left off the scale.')
fig.savefig(OUT+'chart2-growth-vs-valuation.png',dpi=200); plt.close(fig)

# Chart 3: who carries the sector
o3=sorted(units,key=lambda u:-(F[u][5] if isinstance(F[u][5],(int,float)) else 0))
o3=[u for u in o3 if u!='Media/Telecom']
fig,ax=plt.subplots(figsize=(10.5,6.8)); fig.subplots_adjust(top=0.80,bottom=0.1,left=0.2,right=0.97)
y=range(len(o3)); wv=[F[u][3] for u in o3]; gv=[min(F[u][5],100) for u in o3]
ax.barh([i-0.2 for i in y],wv,height=0.38,color=GREY,label='Biggest name\'s share of sector weight')
ax.barh([i+0.2 for i in y],gv,height=0.38,color=BLUE,label='Top contributor\'s share of FY27-29 profit increase')
for i,u in enumerate(o3):
    ax.text(wv[i]+1,i-0.2,f'{F[u][2]} {wv[i]:.0f}%',va='center',fontsize=8,color=TXT2)
    lab=f'{F[u][4]} {F[u][5]:.0f}%' if F[u][5]<=100 else f'{F[u][4]} >100% (others fall)'
    ax.text(gv[i]+1,i+0.2,lab,va='center',fontsize=8,color=TXT)
ax.set_yticks(list(y)); ax.set_yticklabels([sh(u) for u in o3]); ax.invert_yaxis(); ax.set_xlim(0,125); ax.set_xlabel('%')
ax.legend(frameon=False,loc='lower right',fontsize=9); ax.grid(axis='x',color=GRID,lw=0.6); ax.set_axisbelow(True)
title(fig,'Chart 3. Several sector calls are really one-company calls',
 'Eternal is 91% of digital\'s profit growth, DLF 69% of real estate\'s, UltraTech 60% of cement\'s. Where the growth score does not\nsurvive without that name, we do not count it (digital, real estate). Telecom (Bharti only) not shown.')
fig.savefig(OUT+'chart3-concentration.png',dpi=200); plt.close(fig)

# Chart 4: tilts
o4=sorted(units,key=lambda u:-C[u][22])
fig,ax=plt.subplots(figsize=(11.5,6.8)); fig.subplots_adjust(top=0.80,bottom=0.1,left=0.19,right=0.68)
t=[C[u][22] for u in o4]; y=range(len(o4))
ax.barh(list(y),t,color=[COL[C[u][14]] for u in o4],height=0.6); ax.axvline(0,color=TXT2,lw=0.8)
for i,u in enumerate(o4):
    ax.text(t[i]+(0.03 if t[i]>=0 else -0.03),i,f'{t[i]:+.1f}' if t[i] else '0',va='center',ha='left' if t[i]>=0 else 'right',fontsize=8.5)
    ax.text(1.03,i,f'{C[u][25]} → {C[u][14]}     {C[u][1]:.1f}% → {C[u][23]:.1f}%',transform=ax.get_yaxis_transform(),va='center',fontsize=8.5,color=TXT2)
ax.text(1.03,-1.1,'Last year → 2027      index wt → reco wt',transform=ax.get_yaxis_transform(),fontsize=8.5,color=TXT,weight='bold')
ax.set_yticks(list(y)); ax.set_yticklabels([sh(u) for u in o4]); ax.invert_yaxis(); ax.set_xlim(-1.1,0.8); ax.set_xlabel('Tilt vs NSE100 weight, pp')
ax.grid(axis='x',color=GRID,lw=0.6); ax.set_axisbelow(True)
title(fig,'Chart 4. The 2027 tilts: Overs and Unders cancel at 3.2pp each side',
 'Net +1 = 0.4pp, +2 = 0.6pp, 3 or more = 1.0pp, capped at a third of the weight; Unders scaled down to match the Overs.')
fig.savefig(OUT+'chart4-tilts.png',dpi=200); plt.close(fig)
print('ok')
