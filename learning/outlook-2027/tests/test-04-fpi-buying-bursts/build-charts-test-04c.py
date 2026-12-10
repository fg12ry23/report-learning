# Charts for follow-up 4c: burst = above the 3-year average + 2 swings. Reads values cached after LibreOffice recalculation.
import os, openpyxl, numpy as np, matplotlib
from matplotlib.patches import Patch
matplotlib.use('Agg'); import matplotlib.pyplot as plt
HERE=os.path.dirname(os.path.abspath(__file__)); OUT=HERE+'/charts/'
wb=openpyxl.load_workbook(HERE+'/test-04-data.xlsx',data_only=True); bs=wb['MeanAdj_bursts']
BLUE,ORANGE,GREY,RED='#257de0','#f47230','#b5b5b5','#d9534f'; TXT,TXT2,GRID='#191919','#666666','#e6e6e6'
plt.rcParams.update({'font.family':'DejaVu Sans','font.size':10,'axes.edgecolor':GRID,'axes.labelcolor':TXT2,'xtick.color':TXT2,'ytick.color':TXT2,'axes.spines.top':False,'axes.spines.right':False})
def style(ax): ax.grid(axis='y',color=GRID,lw=0.8); ax.set_axisbelow(True); ax.spines['left'].set_visible(False); ax.tick_params(length=0)
rows=[[bs.cell(r,j).value for j in range(1,15)] for r in range(7,14)]
lab=['May 2009','Feb 2012','Mar 2016','Mar 2017','Mar 2019','Aug 2020','Nov 2026']
# chart 6: old vs new size
fig,ax=plt.subplots(figsize=(10,5)); x=np.arange(7); w=0.38
old=[r[5] for r in rows]; new=[r[6] for r in rows]
ax.bar(x-w/2,old,w,color=GREY,label='Old: flow / usual swing (distance from zero)')
ax.bar(x+w/2,new,w,color=[RED if r[7]=='No' else BLUE for r in rows],label='New: (flow − 3-year average) / usual swing')
for i in range(7):
    ax.text(x[i]-w/2,old[i]+0.06,f'{old[i]:.1f}',ha='center',fontsize=8.5,color=TXT2)
    ax.text(x[i]+w/2,new[i]+0.06,f'{new[i]:.1f}',ha='center',fontsize=9,color=TXT,fontweight='bold')
    if rows[i][7]=='No': ax.text(x[i],-0.35,'dropped',ha='center',fontsize=8.5,color=RED)
ax.axhline(2,color=TXT,lw=1.4,ls='--'); ax.set_xlim(-0.6,7.3); ax.text(6.45,2.08,'burst\nline = 2',ha='left',va='bottom',fontsize=8.5,color=TXT)
ax.set_xticks(x); ax.set_xticklabels(lab); ax.set_ylabel('Size of the month, in usual swings'); style(ax); ax.set_ylim(-0.5,4.8)
ax.legend(handles=[Patch(color=GREY,label='Old: flow / usual swing (distance from zero)'),Patch(color=BLUE,label='New: (flow − 3-year average) / usual swing'),Patch(color=RED,label='New, below the line: no longer a burst')],frameon=False,fontsize=9,loc='upper left')
fig.suptitle('Measured from normal, not zero: Feb 2012 and Mar 2016 drop out, Nov 2026 gets bigger',x=0.01,ha='left',fontsize=13,color=TXT,fontweight='bold')
fig.text(0.01,0.01,'Usual swing and average = previous 36 months of FPI equity flows (US$). Burst also needs the 6 months before to be net selling. Source: NSDL; test-04-data.xlsx, MeanAdj_bursts.',fontsize=7.5,color=TXT2)
fig.tight_layout(rect=(0,0.04,1,0.93)); fig.savefig(OUT+'chart6-old-vs-new-burst-size.png',dpi=200); plt.close(fig)
# chart 7: what followed the past bursts, dropped ones shown faded
past=rows[:6]; x=np.arange(6); keep=[r[7]=='Yes' for r in past]
fig,(a1,a2)=plt.subplots(1,2,figsize=(11,4.8))
for ax,col,ylab,tt in [(a1,8,'FPI flows, next 12 months, US$ bn','Foreign flows kept coming after all 4 that remain…'),(a2,10,'Nifty minus EM, next 12 months, pp','…but India beat EM in only 2 of 4')]:
    v=np.array([r[col] for r in past],dtype=float)/(1000 if col==8 else 1)
    ax.bar(x,v,0.6,color=[BLUE if k else GREY for k in keep],alpha=1)
    for i in range(6): ax.text(x[i],v[i]+(0.6 if v[i]>=0 else -0.6)*(1 if col==8 else 1.5),f'{v[i]:+.0f}',ha='center',va='bottom' if v[i]>=0 else 'top',fontsize=9,color=TXT if keep[i] else TXT2)
    ax.axhline(0,color=TXT2,lw=0.8); ax.set_xticks(x); ax.set_xticklabels([l.replace(' ','\n') for l in lab[:6]]); ax.set_ylabel(ylab); style(ax); ax.set_title(tt,loc='left',fontsize=10.5,color=TXT)
a1.set_ylim(-2,31); a2.set_ylim(-18,38)
fig.legend(handles=[Patch(color=BLUE,label='Still a burst (new rule)'),Patch(color=GREY,label='Dropped by the new rule')],frameon=False,fontsize=9,loc='upper left',bbox_to_anchor=(0.01,0.93),ncol=2)
fig.suptitle('Without Feb 2012 and Mar 2016, what is left looks weaker',x=0.01,ha='left',fontsize=13,color=TXT,fontweight='bold')
fig.text(0.01,0.01,'Nifty 50 and EEM in US$, price returns. On exchange buying alone the new rule keeps only Mar 2017 and Mar 2019; both were followed by net exchange selling.\nSource: NSDL, NSE, Yahoo; test-04-data.xlsx.',fontsize=7.5,color=TXT2)
fig.tight_layout(rect=(0,0.06,1,0.86)); fig.savefig(OUT+'chart7-after-bursts-mean-adjusted.png',dpi=200); plt.close(fig)
print('charts done')
