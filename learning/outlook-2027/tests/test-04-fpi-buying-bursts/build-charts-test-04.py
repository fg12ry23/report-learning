import os, openpyxl, matplotlib, numpy as np
matplotlib.use('Agg'); import matplotlib.pyplot as plt
HERE=os.path.dirname(os.path.abspath(__file__)); OUT=HERE+'/charts/'; os.makedirs(OUT,exist_ok=True)
wb=openpyxl.load_workbook(HERE+'/test-04-data.xlsx',data_only=True)
BLUE,ORANGE,AQUA,GREY='#257de0','#f47230','#00b894','#b5b5b5'; TXT,TXT2,GRID='#191919','#666666','#e6e6e6'
plt.rcParams.update({'font.family':'DejaVu Sans','font.size':10,'axes.edgecolor':GRID,'axes.labelcolor':TXT2,'xtick.color':TXT2,'ytick.color':TXT2,'axes.spines.top':False,'axes.spines.right':False})
def style(ax): ax.grid(axis='y',color=GRID,lw=0.8); ax.set_axisbelow(True); ax.spines['left'].set_visible(False); ax.tick_params(length=0)
md=wb['Monthly_data']
rows=[(md.cell(r,1).value,md.cell(r,8).value,md.cell(r,10).value) for r in range(8,md.max_row+1)]
rows=[x for x in rows if isinstance(x[1],(int,float))]
# chart 1: size vs usual swing, every month, bursts highlighted
fig,ax=plt.subplots(figsize=(11,4.8))
X=np.arange(len(rows)); ys=[x[1] for x in rows]
cols=[ORANGE if (x[2]==1 and x[0]=='2026-11') else (BLUE if x[2]==1 else GREY) for x in rows]
ax.bar(X,ys,color=cols,width=0.9)
ax.axhline(2,color=TXT2,lw=1,ls='--'); ax.text(len(rows)-14,1.6,'Burst line: 2x the usual swing',ha='right',fontsize=8.5,color=TXT2)
for i,x in enumerate(rows):
    if x[2]==1:
        lab='Nov 2026' if x[0]=='2026-11' else x[0][:4]
        ax.text(i,x[1]+0.12,lab,ha='center',fontsize=8.5,color=TXT,fontweight='bold' if x[0]=='2026-11' else 'normal')
yrs=[i for i,x in enumerate(rows) if x[0].endswith('-01') and int(x[0][:4])%2==1]
ax.set_xticks(yrs); ax.set_xticklabels([rows[i][0][:4] for i in yrs]); ax.set_xlim(-2,len(rows)+1)
ax.set_ylabel('Monthly FPI equity flow,\nin multiples of the usual swing'); style(ax)
fig.suptitle('Nov 2026 was the biggest buying burst after a selling spell in 20 years',x=0.01,ha='left',fontsize=13,color=TXT,fontweight='bold')
fig.text(0.01,0.01,'Each bar is one month (US$ flows / standard deviation of the previous 36 months). Coloured = burst: above 2x AND the 6 months before were net selling. Source: NSDL.',fontsize=7.5,color=TXT2)
fig.tight_layout(rect=(0,0.04,1,0.93)); fig.savefig(OUT+'chart1-bursts-since-2005.png',dpi=200); plt.close(fig)

bs=wb['Bursts']; su=wb['Summary']
B=[[bs.cell(r,j).value for j in range(1,13)] for r in range(8,14)]
lab=[b[0][:4] for b in B]
# chart 2: next-12m flows after each burst vs ordinary year
fig,ax=plt.subplots(figsize=(9,4.6))
v=[b[5]/1000 for b in B]; ax.bar(range(6),v,color=BLUE,width=0.55)
for i,y in enumerate(v): ax.text(i,y+0.4,f'${y:.0f}bn',ha='center',fontsize=9.5,color=TXT)
med=su['F7'].value/1000; ax.axhline(med,color=ORANGE,lw=1.6,ls='--'); ax.text(3.5,med+0.6,f'Ordinary 12 months: ${med:.1f}bn (median)',fontsize=9,color=TXT,ha='center')
ax.set_xticks(range(6)); ax.set_xticklabels(lab); ax.set_ylabel('FPI equity flows in the next 12 months, US$ bn'); style(ax); ax.set_ylim(0,30)
fig.suptitle('After every past burst foreigners stayed net buyers, but only half the time by more than usual',x=0.01,ha='left',fontsize=13,color=TXT,fontweight='bold')
fig.text(0.01,0.01,'Flows in the 12 months after each burst month. Ordinary = median of all 12-month windows starting Jan 2009 to Nov 2025. Source: NSDL; test-04-data.xlsx.',fontsize=7.5,color=TXT2)
fig.tight_layout(rect=(0,0.04,1,0.93)); fig.savefig(OUT+'chart2-flows-after-bursts.png',dpi=200); plt.close(fig)
# chart 3: returns: India US$ and India minus EM, next 12m
fig,ax=plt.subplots(figsize=(9.5,4.8))
x=np.arange(6); w=0.36
r12=[b[10] for b in B]; rel=[b[11] for b in B]   # Nifty in US$ and Nifty minus EM (Sai, 9 Dec: compare EM on Nifty)
ax.bar(x-w/2-0.01,r12,w,color=BLUE,label='Nifty in US$, next 12 months')
ax.bar(x+w/2+0.01,rel,w,color=AQUA,label='India minus EM, next 12 months')
for i in range(6):
    for xx,y in [(x[i]-w/2,r12[i]),(x[i]+w/2,rel[i])]:
        ax.text(xx,y+(1.2 if y>=0 else -1.2),f'{y:+.0f}',ha='center',va='bottom' if y>=0 else 'top',fontsize=9,color=TXT)
ax.axhline(0,color=TXT2,lw=0.8)
ax.set_xticks(x); ax.set_xticklabels(lab); ax.set_ylabel('%, or percentage points'); style(ax); ax.set_ylim(-38,58)
ax.legend(frameon=False,loc='upper left',fontsize=9,bbox_to_anchor=(0,1.02))
ax.text(-0.4,-33,f"Ordinary 12 months (median): +{su['F12'].value:.0f}% in US$, India beats EM by {su['F13'].value:+.0f}pp",fontsize=8.5,color=TXT2,ha='left')
fig.suptitle('But returns after a burst were a coin toss: India beat EM in only 3 of 6',x=0.01,ha='left',fontsize=13,color=TXT,fontweight='bold')
fig.text(0.01,0.01,'Nifty 50 price return in US$; EM = iShares MSCI EM ETF (EEM) price. 2019: 12 months later was the Covid crash. Source: Yahoo Finance; test-04-data.xlsx.',fontsize=7.5,color=TXT2)
fig.tight_layout(rect=(0,0.04,1,0.93)); fig.savefig(OUT+'chart3-returns-after-bursts.png',dpi=200); plt.close(fig)
print('ok')
