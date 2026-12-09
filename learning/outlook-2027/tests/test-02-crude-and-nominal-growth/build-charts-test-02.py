import openpyxl, matplotlib, numpy as np
matplotlib.use('Agg'); import matplotlib.pyplot as plt
OUT='/mnt/project-files/learning/outlook-2027/tests/test-02-crude-and-nominal-growth/charts/'
wb=openpyxl.load_workbook('/mnt/project-files/learning/outlook-2027/tests/test-02-crude-and-nominal-growth/test-02-data.xlsx',data_only=True)
BLUE,ORANGE,AQUA,GREY='#257de0','#f47230','#00b894','#9a9a9a'; TXT,TXT2,GRID='#191919','#666666','#e6e6e6'
plt.rcParams.update({'font.family':'DejaVu Sans','font.size':10,'axes.edgecolor':GRID,'axes.labelcolor':TXT2,'xtick.color':TXT2,'ytick.color':TXT2,'axes.spines.top':False,'axes.spines.right':False})
def style(ax): ax.grid(axis='y',color=GRID,lw=0.8); ax.set_axisbelow(True); ax.spines['left'].set_visible(False); ax.tick_params(length=0)
qc=wb['Quarterly_calc']; qi=wb['Quarterly_inputs']
rows=[]
for r in range(9,71):
    q=qc.cell(r,1).value; d=qc.cell(r,5).value; w=qc.cell(r,9).value; c=qc.cell(r,10).value; cp=qi.cell(r-1,8).value
    rows.append((q,d if isinstance(d,float) else None,w if isinstance(w,float) else None,c if isinstance(c,float) else None,cp if isinstance(cp,float) else None))
rows=[x for x in rows if x[0]>='2013-14 Q1']
lab=[x[0] for x in rows]; X=np.arange(len(rows))
# chart 1
fig,ax=plt.subplots(figsize=(11,4.8))
for idx,col,name in [(2,BLUE,'Wholesale prices (WPI)'),(4,ORANGE,'Consumer prices (CPI)'),(1,TXT,'GDP deflator')]:
    xs=[i for i,x in enumerate(rows) if x[idx] is not None]; ys=[rows[i][idx]*100 for i in xs]
    ax.plot(xs,ys,color=col,lw=2.6 if idx==1 else 1.8)
    ax.text(xs[-1]+0.6,ys[-1]+(1.2 if idx==2 else (-1.4 if idx==1 else -2.2)),name,color=TXT,fontsize=9,va='center')
ax.axhline(0,color=TXT2,lw=0.8)
ax.set_xticks(X[::8]); ax.set_xticklabels([l[:7].replace('-','-') for l in lab[::8]]); style(ax); ax.set_xlim(-1,len(rows)+9)
ax.set_ylabel('% change vs a year earlier')
r=wb['Relationships']
ax.text(0.5,13.5,f"How much of the deflator's ups and downs each one explains (R-squared):  WPI {r['D7'].value:.0%}   CPI {r['D8'].value:.0%}",fontsize=9,color=TXT)
fig.suptitle('The GDP deflator follows wholesale prices, not consumer prices',x=0.01,ha='left',fontsize=13,color=TXT,fontweight='bold')
fig.text(0.01,0.01,'Quarterly, FY2013-14 to FY2026-27 Q2 (x-axis = financial year). GDP and WPI splice the old and new base-year series. CPI (old 2012 base) ends Dec 2025. Source: MOSPI.',fontsize=7.5,color=TXT2)
fig.tight_layout(rect=(0,0.04,1,0.94)); fig.savefig(OUT+'chart1-deflator-follows-wpi.png',dpi=200); plt.close(fig)
# chart 2 scatter
fig,ax=plt.subplots(figsize=(8.5,5.2))
pts=[(x[3]*100,x[2]*100,x[0]) for x in rows if x[2] is not None and x[3] is not None]
cx=np.array([p[0] for p in pts]); wy=np.array([p[1] for p in pts])
ax.scatter(cx,wy,s=40,color=BLUE,edgecolor='white',linewidth=1.5,zorder=3)
sl=r['B9'].value; ic=r['C9'].value*100
xx=np.linspace(cx.min()-3,cx.max()+3,10); ax.plot(xx,ic+sl*xx,color=TXT2,lw=1.2,ls='--')
for c_,w_,q in pts:
    if q in ('2026-27 Q1','2026-27 Q2','2015-16 Q4','2022-23 Q1'):
        ax.annotate(q.replace('2026-27','FY27').replace('2015-16','FY16').replace('2022-23','FY23'),(c_,w_),xytext=(6,4),textcoords='offset points',fontsize=8.5,color=TXT)
ax.axhline(0,color=GRID,lw=0.8); ax.axvline(0,color=GRID,lw=0.8)
ax.set_xlabel('Crude oil in rupees, % change vs a year earlier'); ax.set_ylabel('Wholesale inflation (WPI), %'); style(ax)
ax.text(0.02,0.95,f"Line of best fit: every 10% rise in crude (in Rs)\nadds ~{sl*10:.1f}pp to wholesale inflation.  R-squared {r['D9'].value:.0%}",transform=ax.transAxes,fontsize=9,color=TXT,va='top')
fig.suptitle('Wholesale inflation moves closely with crude in rupees',x=0.01,ha='left',fontsize=13,color=TXT,fontweight='bold')
fig.text(0.01,0.01,'Each dot is one quarter, FY2013-14 to FY2026-27 Q2. Crude = Brent x INR. Source: FRED, MOSPI.',fontsize=7.5,color=TXT2)
fig.tight_layout(rect=(0,0.03,1,0.94)); fig.savefig(OUT+'chart2-wpi-vs-crude.png',dpi=200); plt.close(fig)
# chart 3 swing
s=wb['Scenarios_FY28']
vals=[s['B13'].value*100,s['C13'].value*100,s['D13'].value*100,s['E13'].value*100]
labels=['FY27\n(crude ~$100,\n+52% in Rs)','FY28 at $95','FY28 at $86','FY28 at $77']
fig,ax=plt.subplots(figsize=(9,4.8))
cols=[GREY,BLUE,BLUE,BLUE]
ax.bar(range(4),vals,color=cols,width=0.55)
for i,v in enumerate(vals): ax.text(i,v+(0.08 if v>=0 else -0.2),f"{v:+.1f}pp",ha='center',fontsize=10,color=TXT,va='bottom' if v>=0 else 'top')
ax.axhline(0,color=TXT2,lw=0.8)
sw=[s['C15'].value*100,s['E15'].value*100]
ax.text(1.9,1.6,f"Swing of {sw[0]:.1f} to {sw[1]:.1f}pp:\nthat much off nominal GDP growth\nfrom crude alone",fontsize=9.5,color=TXT,ha='center')
ax.set_xticks(range(4)); ax.set_xticklabels(labels); ax.set_ylabel('Crude\'s contribution to price growth\n(GDP deflator), pp'); style(ax); ax.set_ylim(-1.8,3.2)
fig.suptitle('Even flat crude takes ~2.5-3.5pp off nominal growth in FY28',x=0.01,ha='left',fontsize=13,color=TXT,fontweight='bold')
fig.text(0.01,0.01,'Crude contribution = 0.046 x change in crude in rupees (54-quarter line of best fit). FY27 = Apr-Nov actual, Dec-Mar at $95; FY28 at INR 93. Source: test-02-data.xlsx.',fontsize=7.5,color=TXT2)
fig.tight_layout(rect=(0,0.04,1,0.93)); fig.savefig(OUT+'chart3-fy28-swing.png',dpi=200); plt.close(fig)
print('ok')
