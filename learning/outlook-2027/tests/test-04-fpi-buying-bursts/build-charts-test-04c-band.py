# Chart 8 (4c): monthly FPI flows with the "normal range" band (3-year average +/- 2 usual swings) drawn in.
# A month is a burst when its bar pokes out ABOVE the band (and the 6 months before were net selling).
# Reads cached values from MeanAdj_data (run after LibreOffice recalculation).
import os, openpyxl, numpy as np, matplotlib
matplotlib.use('Agg'); import matplotlib.pyplot as plt
from matplotlib.patches import Patch
from matplotlib.lines import Line2D
HERE=os.path.dirname(os.path.abspath(__file__)); OUT=HERE+'/charts/'
wb=openpyxl.load_workbook(HERE+'/test-04-data.xlsx',data_only=True); ma=wb['MeanAdj_data']
BLUE,ORANGE,GREY,RED,BAND='#257de0','#f47230','#c4c4c4','#d9534f','#cfe3f7'; TXT,TXT2,GRID='#191919','#666666','#e6e6e6'
plt.rcParams.update({'font.family':'DejaVu Sans','font.size':10,'axes.edgecolor':GRID,'axes.labelcolor':TXT2,'xtick.color':TXT2,'ytick.color':TXT2,'axes.spines.top':False,'axes.spines.right':False})
rows=[]
r=8
while ma.cell(r,1).value:
    m=ma.cell(r,1).value
    if m>='2005-01': rows.append((m,ma.cell(r,2).value,ma.cell(r,3).value,ma.cell(r,4).value,ma.cell(r,8).value,ma.cell(r,9).value,ma.cell(r,10).value))
    r+=1
mo=[x[0] for x in rows]; t=np.array([int(m[:4])+(int(m[5:])-0.5)/12 for m in mo])
f=np.array([x[1] for x in rows])/1000; sd=np.array([x[2] for x in rows])/1000; mu=np.array([x[3] for x in rows])/1000
old=np.array([x[5] for x in rows]); new=np.array([x[6] for x in rows]); p6=np.array([x[4] for x in rows])
up,lo=mu+2*sd,mu-2*sd
def col(i):
    if mo[i]=='2026-11': return ORANGE
    if new[i]==1: return BLUE
    if old[i]==1: return RED
    return GREY
def draw(ax,a,b,labels=True,w=0.07):
    s=slice(a,b)
    ax.fill_between(t[s],lo[s],up[s],step='mid',color=BAND,lw=0,zorder=0)
    ax.step(t[s],mu[s],where='mid',color=BLUE,lw=1.1,zorder=2)
    ax.step(t[s],2*sd[s],where='mid',color=TXT2,lw=1,ls=':',zorder=2)
    ax.bar(t[s],f[s],w,color=[col(i) for i in range(a,b)],zorder=1)
    ax.axhline(0,color=TXT2,lw=0.7,zorder=1)
    ax.grid(axis='y',color=GRID,lw=0.8); ax.set_axisbelow(True); ax.spines['left'].set_visible(False); ax.tick_params(length=0)
idx={m:i for i,m in enumerate(mo)}
fig=plt.figure(figsize=(12,8.6)); gs=fig.add_gridspec(2,2,height_ratios=[1.25,1],hspace=0.42,wspace=0.16)
ax=fig.add_subplot(gs[0,:]); draw(ax,0,len(mo))
for m,lab in [('2009-05','2009'),('2012-02','2012\n(dropped)'),('2016-03','2016\n(dropped)'),('2017-03','2017'),('2019-03','2019'),('2020-08','2020'),('2026-11','Nov 2026')]:
    i=idx[m]; ax.text(t[i],max(f[i],up[i])+0.5,lab,ha='center',fontsize=8.5,color=RED if 'dropped' in lab else TXT,fontweight='bold' if m=='2026-11' else 'normal')
ax.set_xlim(2004.7,2027.3); ax.set_ylim(-14,20); ax.set_ylabel('FPI equity flow in the month, US$ bn')
ax.legend(handles=[Patch(color=BAND,label='Normal range: 3-year average ± 2 usual swings'),Line2D([],[],color=BLUE,lw=1.1,label='3-year average month'),
    Line2D([],[],color=TXT2,lw=1,ls=':',label='Old burst line: 2 swings above zero'),Patch(color=BLUE,label='Burst: above the band, after 6 months of selling'),
    Patch(color=RED,label='Burst on the old line only (inside the band)')],frameon=False,fontsize=8.5,loc='upper left',ncol=2)
ax.set_title('All months since 2005',loc='left',fontsize=10.5,color=TXT)
# zooms
for k,(a,b,focus,tt) in enumerate([('2010-06','2013-06','2012-02','Zoom: Feb 2012. The average month was +\\$1.4bn, so the band sits high.\nThe bar clears the old line but stays inside the band: not a burst.'),
                                   ('2024-01','2026-11','2026-11','Zoom: Nov 2026. The average month was −\\$1.1bn, so the band sits low.\nThe band tops out at \\$7.8bn; November was \\$16.8bn: 4.0 swings above normal.')]):
    z=fig.add_subplot(gs[1,k]); i0,i1=idx[a],idx[b]+1; draw(z,i0,i1,w=0.06)
    i=idx[focus]
    z.annotate('',xy=(t[i]+0.09,up[i]),xytext=(t[i]+0.09,mu[i]),arrowprops=dict(arrowstyle='<->',color=TXT,lw=0.9))
    z.text(t[i]+0.13,(up[i]+mu[i])/2,f'2 swings\n= \\${2*sd[i]:.1f}bn',fontsize=8,va='center',color=TXT)
    z.text(t[i]-0.05,f[i]+0.4,f'\\${f[i]:.1f}bn',ha='center',fontsize=8.5,fontweight='bold',color=TXT)
    z.set_title(tt,loc='left',fontsize=9,color=TXT)
    z.set_xlim(t[i0]-0.1,t[i1-1]+0.45); z.set_ylim(-13.5 if k else -5,19 if k else 8.5)
    yrs=[y for y in range(int(t[i0]),int(t[i1-1])+1) if y+0.5/12>=t[i0]-0.01]; z.set_xticks([y+0.5/12 for y in yrs]); z.set_xticklabels([f'Jan {y}' for y in yrs])
    z.set_ylabel('US$ bn' if k==0 else '')
fig.suptitle('A burst is a month that pokes out above its normal range, not just above zero',x=0.01,ha='left',fontsize=13.5,color=TXT,fontweight='bold')
fig.text(0.01,0.008,'Band and average use the 36 months before each month (they step as the window rolls). A burst also needs net selling over the 6 months before, which is why some bars above the band\n(e.g. 2007, late 2020) are not bursts. Source: NSDL; test-04-data.xlsx, MeanAdj_data.',fontsize=7.5,color=TXT2)
fig.subplots_adjust(left=0.06,right=0.98,top=0.9,bottom=0.09)
fig.savefig(OUT+'chart8-normal-range-band.png',dpi=200); plt.close(fig); print('done')
