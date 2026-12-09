# Charts for Test 07. Reads values cached after LibreOffice recalculation (see build-test-07.py).
import os, openpyxl, matplotlib
matplotlib.use('Agg'); import matplotlib.pyplot as plt
HERE=os.path.dirname(os.path.abspath(__file__)); OUT=HERE+'/charts/'; os.makedirs(OUT,exist_ok=True)
wb=openpyxl.load_workbook(HERE+'/test-07-data.xlsx',data_only=True)
BLUE,ORANGE,GREY,AQUA='#257de0','#f47230','#b5b5b5','#00b894'; TXT,TXT2,GRID='#191919','#666666','#e6e6e6'
plt.rcParams.update({'font.family':'DejaVu Sans','font.size':10,'axes.edgecolor':GRID,'axes.labelcolor':TXT2,'xtick.color':TXT2,'ytick.color':TXT2,'axes.spines.top':False,'axes.spines.right':False})
def style(ax): ax.grid(axis='y',color=GRID,lw=0.8); ax.set_axisbelow(True); ax.spines['left'].set_visible(False); ax.tick_params(length=0)
def title(fig,t,s): fig.text(0.01,0.97,t,fontsize=13,weight='bold',color=TXT,va='top'); fig.text(0.01,0.91,s,fontsize=10,color=TXT2,va='top')

md=wb['Monthly']
rows=[(md.cell(r,1).value,md.cell(r,6).value,md.cell(r,5).value,md.cell(r,7).value) for r in range(9,md.max_row+1) if md.cell(r,1).value]
x=[int(m[:4])+(int(m[5:])-0.5)/12 for m,_,_,_ in rows]
wt=wb['Where_today_sits']; med_post=wt['C11'].value; pct_post=wt['G11'].value; cur=rows[-1][3]

# Chart 1: the gap over time
fig,ax=plt.subplots(figsize=(11,5.2)); fig.subplots_adjust(top=0.80,bottom=0.1,left=0.06,right=0.98)
pre=[(xi,r[3]) for xi,r in zip(x,rows) if r[0]<'2021-03']; post=[(xi,r[3]) for xi,r in zip(x,rows) if r[0]>='2021-03']
ax.plot([p[0] for p in pre],[p[1] for p in pre],color=GREY,lw=1.4,label='Standalone earnings (to Feb 2021)')
ax.plot([p[0] for p in post],[p[1] for p in post],color=BLUE,lw=1.8,label='Consolidated earnings (Mar 2021 on)')
ax.axvline(2021+2.5/12,color=TXT2,ls=':',lw=1); ax.text(2021.3,2.4,'NSE switches to\nconsolidated P/E',fontsize=8.5,color=TXT2)
ax.hlines(med_post,2021+2/12,2027,color=BLUE,ls='--',lw=1); ax.text(2021.4,med_post-0.55,f'median since\nswitch {med_post:.2f}',fontsize=8.5,color=BLUE)
ax.scatter([x[-1]],[cur],color=ORANGE,zorder=5,s=40); ax.annotate(f'Nov 2026: {cur:.2f}pp\n({pct_post:.0f}th percentile since switch)',(x[-1],cur),xytext=(2021.4,-5.2),ha='left',fontsize=9,color=ORANGE,arrowprops=dict(arrowstyle='-',color=ORANGE,lw=0.8))
ax.axhline(0,color=TXT2,lw=0.6); style(ax); ax.set_ylabel('Earnings yield minus 10y G-sec, pp'); ax.set_xlim(1999,2027.2); ax.set_ylim(-7.5,3.5)
ax.legend(frameon=False,loc='lower left',fontsize=9)
title(fig,'Against bonds, the Nifty is in the bottom quarter of its post-2021 range',
      'Nifty 50 earnings yield (100 / trailing P/E, NSE) minus 10-year G-sec yield (RBI), month-end, Jan 1999 to Nov 2026. Lower = equities dearer vs bonds.')
fig.savefig(OUT+'chart1-gap-since-1999.png',dpi=200); plt.close(fig)

# Chart 2: what changed in 2026
wc=wb['What_changed_2026']
labs=['P/E effect','Rates effect','Total']; seg=[('Dec 2025 -> Oct 2026\n(de-rating)',12),('Oct -> Nov 2026\n(rally)',13),('Dec 2025 -> Nov 2026\n(whole year)',14)]
fig,axs=plt.subplots(1,3,figsize=(11,4.6),sharey=True); fig.subplots_adjust(top=0.76,bottom=0.12,left=0.06,right=0.98,wspace=0.12)
for ax,(lab,r) in zip(axs,seg):
    v=[wc.cell(r,2).value,wc.cell(r,3).value,wc.cell(r,4).value]
    cols=[BLUE if v[0]>=0 else ORANGE, BLUE if v[1]>=0 else ORANGE, AQUA if v[2]>=0 else ORANGE]
    ax.bar(labs,v,color=cols,width=0.6)
    for i,val in enumerate(v): ax.text(i,val+(0.04 if val>=0 else -0.1),f'{val:+.2f}',ha='center',fontsize=9,color=TXT)
    ax.axhline(0,color=TXT2,lw=0.8); style(ax); ax.set_title(lab,fontsize=10,color=TXT)
axs[0].set_ylabel('Change in gap, pp'); axs[0].set_ylim(-1,1)
title(fig,'The 2026 de-rating was eaten by higher bond yields; the rally then made bonds look better',
      'Change in the gap split into P/E (earnings yield) and the 10-year yield. Blue = makes equities cheaper vs bonds, orange = dearer.')
fig.savefig(OUT+'chart2-what-changed-2026.png',dpi=200); plt.close(fig)

# Chart 3: gap groups and next-12m returns
gr=wb['Gap_and_returns']; g=[(gr.cell(r,2).value,gr.cell(r,3).value,gr.cell(r,5).value,gr.cell(r,6).value) for r in range(8,13)]
fig,ax=plt.subplots(figsize=(10,4.8)); fig.subplots_adjust(top=0.78,bottom=0.17,left=0.07,right=0.98)
labels=[f'{i+1}\n{lo:.1f} to {hi:.1f}' for i,(lo,hi,_,_) in enumerate(g)]
cols=[GREY]*5; cols[1]=ORANGE; cols[2]=BLUE; cols[3]=BLUE
ax.bar(labels,[v[2] for v in g],color=cols,width=0.6)
for i,v in enumerate(g): ax.text(i,v[2]+(1 if v[2]>=0 else -3),f'{v[2]:.0f}%  ({v[3]:.0f}% up)',ha='center',fontsize=9,color=TXT)
ax.set_ylim(-9,45); ax.axhline(0,color=TXT2,lw=0.8); style(ax); ax.set_ylabel('Median Nifty return, next 12 months, %'); ax.set_xlabel('Group by gap (pp), 1 = dearest vs bonds')
ax.text(2.5,34,'Today raw (-2.64):\nborder of 3 and 4',color=BLUE,fontsize=9,ha='center'); ax.text(1,20,'Today on the old\nstandalone footing\n(~-3.4): group 2',color=ORANGE,fontsize=9,ha='center')
title(fig,'A low gap has meant weaker returns; today is middling to weak depending on the 2021 footing',
      'Months Jan 1999 to Nov 2025 in five equal groups by the gap. Overlapping 12-month windows: about 27 independent years. Price return only.')
fig.savefig(OUT+'chart3-gap-and-next-12m.png',dpi=200); plt.close(fig)
print('charts done')
