# Charts for the sector-weights workbook. Reads cached values from sector-weights.xlsx (after LibreOffice recalc).
import os, openpyxl, matplotlib
matplotlib.use('Agg'); import matplotlib.pyplot as plt
HERE=os.path.dirname(os.path.abspath(__file__)); OUT=HERE+'/charts/'; os.makedirs(OUT,exist_ok=True)
wb=openpyxl.load_workbook(HERE+'/sector-weights.xlsx',data_only=True)
BLUE,ORANGE,GREY='#257de0','#f47230','#9a9a9a'; TXT,TXT2,GRID='#191919','#666666','#e6e6e6'
COL={'Over':BLUE,'Equal':GREY,'Under':ORANGE}
plt.rcParams.update({'font.family':'DejaVu Sans','font.size':10,'axes.edgecolor':GRID,'axes.labelcolor':TXT2,'xtick.color':TXT2,'ytick.color':TXT2,'axes.spines.top':False,'axes.spines.right':False})
def title(fig,t,s,src='Source: Bloomberg consensus (BEST), NSE100 sector table (Sai\'s SectorWts sheet, updated 14 Dec 2026 12:30 IST); margins NSE200 (Test 08). Draft analysis, 14 Dec 2026.'):
    fig.text(0.01,0.97,t,fontsize=13,weight='bold',color=TXT,va='top'); fig.text(0.01,0.91,s,fontsize=10,color=TXT2,va='top'); fig.text(0.01,0.015,src,fontsize=8,color=TXT2)
def rows(sheet,n=22):
    ws=wb[sheet]; return [[ws.cell(r,c).value for c in range(1,16)] for r in range(7,7+n)]
calls={r[0].strip():r for r in rows('Calls')}
g1={r[0].strip():r for r in rows('Check1_Growth',23)}; g2={r[0].strip():r for r in rows('Check2_Valuation',23)}; g3={r[0].strip():r for r in rows('Check3_EstimateRisk')}
SHORT={'Discretionary ex-autos (incl. durables)':'Discretionary ex-autos','Consumer Discretionary':'Discretionary','Consumer Staples':'Staples','Media/Telecom':'Telecom','Other financials':'Other financials'}
sh=lambda n:SHORT.get(n,n)
# Chart 1: growth vs valuation, rows with usable history (leaf level: sectors without subs + sub-sectors)
leaf=['Core IT','Ex-OMCs','Real Estate','Other financials','Consumer Staples','Industrials','Autos','Discretionary ex-autos (incl. durables)','Cement','Chemicals','Metals','Utilities','Health Care']
fig,ax=plt.subplots(figsize=(10,6.2)); fig.subplots_adjust(top=0.77,bottom=0.12,left=0.09,right=0.95)
ax.axhline(0,color=TXT2,lw=0.8); ax.axvline(0,color=TXT2,lw=0.8)
for n in leaf:
    x=g1[n][4]; y=g2[n][4]; st=calls[n][8]
    ax.scatter(x,y,s=90,color=COL[st],zorder=3,edgecolor='white')
    ax.annotate(sh(n),(x,y),xytext=(6,4),textcoords='offset points',fontsize=9,color=TXT)
ax.set_xlim(right=12.5); ax.set_xlabel('Earnings growth FY27-29 (CAGR) minus NSE100 bottom-up (11.9%), pp   →  faster than the market'); ax.set_ylabel('FY27 P/E gap to own FY16-24 average, minus the market gap, pp\n↑ dearer than usual vs the market')
ax.text(0.99,0.02,'Faster and cheaper than usual',transform=ax.transAxes,ha='right',fontsize=9,color=TXT2); ax.text(0.01,0.97,'Slower and dearer than usual',transform=ax.transAxes,fontsize=9,color=TXT2,va='top')
for k,c in COL.items(): ax.scatter([],[],color=c,s=60,label=f'{k} (our 2027 call)')
ax.legend(frameon=False,loc='center left',fontsize=9,bbox_to_anchor=(0.0,0.62)); ax.grid(color=GRID,lw=0.6); ax.set_axisbelow(True)
title(fig,'Chart 1. Health care, utilities and cement are dear; discretionary ex-autos and core IT are cheap',
 'NSE100 sectors whose P/E history is usable (banks, telecom, digital and OMCs left out: loss or trough years inflate their averages).\nVertical: today\'s price on FY27 profit vs the FY16-24 average. The market (NSE100 bottom-up) is 10.4% below its\naverage, so 0 = de-rated as much as the market.')
fig.savefig(OUT+'chart1-growth-vs-valuation.png',dpi=200); plt.close(fig)

# Chart 2: estimate risk, two panels
names=['Core IT','Ex-OMCs','Real Estate','Consumer Staples','Industrials','Autos','Discretionary ex-autos (incl. durables)','Media/Telecom','Cement','Chemicals','Metals','Utilities','Health Care']
fig,(a1,a2)=plt.subplots(1,2,figsize=(11,6.2),sharey=True); fig.subplots_adjust(top=0.80,bottom=0.1,left=0.18,right=0.98,wspace=0.12)
yy=range(len(names))
v1=[g1[n][7] for n in names]; v2=[g3[n][5] for n in names]
a1.barh(list(yy),v1,color=[ORANGE if v>=8 else GREY for v in v1],height=0.6); a1.axvline(8,color=ORANGE,ls='--',lw=0.9); a1.axvline(0,color=TXT2,lw=0.8)
a2.barh(list(yy),v2,color=[ORANGE if v>1 else GREY for v in v2],height=0.6); a2.axvline(1,color=ORANGE,ls='--',lw=0.9); a2.axvline(0,color=TXT2,lw=0.8)
for i,(p,q) in enumerate(zip(v1,v2)):
    a1.text(p+(0.6 if p>=0 else -0.6),i,f'{p:+.0f}',va='center',ha='left' if p>=0 else 'right',fontsize=8.5)
    a2.text(q+(0.08 if q>=0 else -0.08),i,f'{q:+.1f}',va='center',ha='left' if q>=0 else 'right',fontsize=8.5)
a1.set_yticks(list(yy)); a1.set_yticklabels([sh(n) for n in names]); a1.invert_yaxis()
a1.set_title('FY28 growth minus own FY16-24 CAGR, pp (NSE100)',fontsize=10,color=TXT,loc='left'); a2.set_title('FY28E EBITDA margin minus FY26, pp (NSE200)',fontsize=10,color=TXT,loc='left')
for a in (a1,a2): a.grid(axis='x',color=GRID,lw=0.6); a.set_axisbelow(True); a.tick_params(length=0)
a1.set_xlim(-28,24); a2.set_xlim(-4.5,4.2)
title(fig,'Chart 2. Where FY28 estimates ask the most',
 'Growth: health care, telecom, industrials, autos. Margin: utilities, telecom, metals. Orange = beyond our line (8pp above\nhistory, or margin more than 1pp above FY26). Our earnings view expects downgrades here first. Financials left out (no EBITDA).')
fig.savefig(OUT+'chart2-estimate-risk.png',dpi=200); plt.close(fig)

# Chart 3: tilts
order=['Core IT','Digital Services','OMCs','Ex-OMCs','Banks','Real Estate','Other financials','Consumer Staples','Industrials','Autos','Discretionary ex-autos (incl. durables)','Media/Telecom','Cement','Chemicals','Metals','Utilities','Health Care']
fig,ax=plt.subplots(figsize=(11.5,6.8)); fig.subplots_adjust(top=0.80,bottom=0.12,left=0.19,right=0.70)
t=[calls[n][9] for n in order]; yy=range(len(order))
ax.barh(list(yy),t,color=[COL[calls[n][8]] for n in order],height=0.6); ax.axvline(0,color=TXT2,lw=0.8)
for i,n in enumerate(order):
    ax.text(t[i]+(0.04 if t[i]>=0 else -0.04),i,f'{t[i]:+.1f}' if t[i] else '0',va='center',ha='left' if t[i]>=0 else 'right',fontsize=8.5)
    ax.text(1.02,i,f'{calls[n][6]} → {calls[n][8]}   {calls[n][1]:.1f}% → {calls[n][10]:.1f}%',transform=ax.get_yaxis_transform(),va='center',fontsize=8.5,color=TXT2)
ax.text(1.02,-1.1,'Last year → 2027    index wt → reco wt',transform=ax.get_yaxis_transform(),fontsize=8.5,color=TXT,weight='bold')
ax.set_yticks(list(yy)); ax.set_yticklabels([sh(n) for n in order]); ax.invert_yaxis(); ax.set_xlim(-1.3,1.0)
ax.set_xlabel('Tilt vs NSE100 weight, pp'); ax.grid(axis='x',color=GRID,lw=0.6); ax.set_axisbelow(True); ax.tick_params(length=0)
title(fig,'Chart 3. Draft 2027 tilts vs the NSE100',
 'Over core IT, staples, discretionary ex-autos, telecom, chemicals. Under utilities, metals, autos, energy ex-OMCs, digital.\nSub-sector level; blue Over, grey Equal, orange Under. Tilts add to zero; the largest is -1.0pp (utilities).')
fig.savefig(OUT+'chart3-tilts.png',dpi=200); plt.close(fig)
print('ok')
