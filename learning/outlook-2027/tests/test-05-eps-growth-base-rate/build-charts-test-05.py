# Charts for Test 05. Reads values cached after LibreOffice recalculation (see build-test-05.py).
import os, openpyxl, matplotlib
matplotlib.use('Agg'); import matplotlib.pyplot as plt
HERE=os.path.dirname(os.path.abspath(__file__)); OUT=HERE+'/charts/'; os.makedirs(OUT,exist_ok=True)
wb=openpyxl.load_workbook(HERE+'/test-05-data.xlsx',data_only=True)
BLUE,ORANGE,GREY,AQUA='#257de0','#f47230','#b5b5b5','#00b894'; TXT,TXT2,GRID='#191919','#666666','#e6e6e6'
plt.rcParams.update({'font.family':'DejaVu Sans','font.size':10,'axes.edgecolor':GRID,'axes.labelcolor':TXT2,'xtick.color':TXT2,'ytick.color':TXT2,'axes.spines.top':False,'axes.spines.right':False})
def style(ax): ax.grid(axis='y',color=GRID,lw=0.8); ax.set_axisbelow(True); ax.spines['left'].set_visible(False); ax.tick_params(length=0)
def title(fig,t,s): fig.text(0.01,0.97,t,fontsize=13,weight='bold',color=TXT,va='top'); fig.text(0.01,0.91,s,fontsize=10,color=TXT2,va='top')

# Chart 1: EPS growth each year, 16%+ years highlighted
ed=wb['EPS_data']
rows=[(ed.cell(r,1).value,ed.cell(r,5).value,ed.cell(r,6).value) for r in range(9,ed.max_row+1) if isinstance(ed.cell(r,5).value,(int,float))]
fig,ax=plt.subplots(figsize=(11,5)); fig.subplots_adjust(top=0.80,bottom=0.12,left=0.06,right=0.98)
for y,g,reb in rows:
    col=GREY if reb==1 else (ORANGE if g>=16 else BLUE)
    shown=min(g,60)
    ax.bar(y,shown,color=col,width=0.75)
    if g>60: ax.text(y,58,f'{g:.0f}%',ha='center',va='top',fontsize=8,color='white',weight='bold')
ax.axhspan(16,18,color=ORANGE,alpha=0.15,lw=0); ax.text(2015.6,19.5,'FY28 consensus: 16-18%',color=ORANGE,fontsize=9)
ax.axhline(0,color=TXT2,lw=0.8); ax.set_ylim(-20,62); ax.set_xlim(1999.3,2025.7); style(ax); ax.set_ylabel('Nifty EPS growth, %')
from matplotlib.patches import Patch
ax.legend(handles=[Patch(color=ORANGE,label='16%+ (not a rebound)'),Patch(color=BLUE,label='Below 16%'),Patch(color=GREY,label='Rebound year (after a fall)')],frameon=False,loc='upper left',bbox_to_anchor=(0.36,1.0),fontsize=9)
title(fig,'16%+ EPS growth outside a rebound: only in the 2003-07 boom, and once (barely) in 2014',
      'Nifty 50 trailing EPS growth, December to December (EPS = index / P/E). Since 2008, none of the 9 years that followed a 10%+ year reached 16%.')
fig.savefig(OUT+'chart1-eps-growth-by-year.png',dpi=200); plt.close(fig)

# Chart 2: EPS vs GDP growth in 5-year blocks
eg=wb['EPS_vs_GDP']; bl=[(eg.cell(r,1).value,eg.cell(r,3).value,eg.cell(r,4).value) for r in range(8,13)]
fig,ax=plt.subplots(figsize=(10,5)); fig.subplots_adjust(top=0.80,bottom=0.1,left=0.07,right=0.98)
x=range(len(bl)); w=0.38
ax.bar([i-w/2 for i in x],[b[1] for b in bl],w,color=BLUE,label='Nifty EPS, % a year')
ax.bar([i+w/2 for i in x],[b[2] for b in bl],w,color=GREY,label='Nominal GDP, % a year')
for i,b in enumerate(bl):
    ax.text(i-w/2,b[1]+0.4,f'{b[1]:.0f}',ha='center',fontsize=9,color=TXT); ax.text(i+w/2,b[2]+0.4,f'{b[2]:.0f}',ha='center',fontsize=9,color=TXT2)
ax.set_xticks(list(x)); ax.set_xticklabels([b[0] for b in bl]); style(ax); ax.legend(frameon=False,loc='upper center',ncol=2)
ax.set_ylim(0,21)
title(fig,'EPS beat the economy in only 2 of 5 periods: the early-2000s boom and since Covid','Over 1999-2025 as a whole, Nifty EPS grew 11.9% a year and nominal GDP 11.7% (MoSPI). 2014-19 was the opposite of today.')
fig.savefig(OUT+'chart2-eps-vs-gdp.png',dpi=200); plt.close(fig)

# Chart 3: profit share of GDP, with FY28 arithmetic
ps=wb['Profit_share']; pts=[(ps.cell(r,1).value,ps.cell(r,4).value) for r in range(8,14)]; fy28=ps.cell(32,2).value
fig,ax=plt.subplots(figsize=(10,5)); fig.subplots_adjust(top=0.80,bottom=0.1,left=0.07,right=0.98)
labs=[p[0] for p in pts]+['FY28 if\nconsensus']; vals=[p[1] for p in pts]+[fy28]
cols=[BLUE]*len(pts)+['white']
bars=ax.bar(labs,vals,color=cols,edgecolor=[BLUE]*len(pts)+[ORANGE],hatch=[None]*len(pts)+['//'],lw=1.2)
for i,v in enumerate(vals): ax.text(i,v+0.1,f'{v:.1f}%',ha='center',fontsize=10,color=ORANGE if i==len(vals)-1 else TXT)
ax.axhline(7.8,color=GREY,ls='--',lw=1); ax.text(-0.4,7.95,'FY08 peak for all listed companies: 7.8% (wider universe, published)',fontsize=8.5,color=TXT2)
style(ax); ax.set_ylim(0,9); ax.set_ylabel('Nifty 500 profit / nominal GDP, %')
title(fig,'Profits are already a record 5.2% of GDP; FY28 consensus takes them to ~5.7%',
      'Nifty 500 profit after tax (NSE) / nominal GDP (MoSPI: 2011-12 base to FY20, 2022-23 base for FY26). FY28 bar is arithmetic: profits +14% then +17%, GDP +10% a year.')
fig.savefig(OUT+'chart3-profit-share-of-gdp.png',dpi=200); plt.close(fig)
print('charts done')
