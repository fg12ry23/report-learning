import os, openpyxl, matplotlib, numpy as np
matplotlib.use('Agg'); import matplotlib.pyplot as plt
HERE=os.path.dirname(os.path.abspath(__file__)); OUT=HERE+'/charts/'; os.makedirs(OUT,exist_ok=True)
wb=openpyxl.load_workbook(HERE+'/test-03-data.xlsx',data_only=True)   # values cached after LibreOffice recalculation
BLUE,ORANGE,AQUA,GREY='#257de0','#f47230','#00b894','#9a9a9a'; TXT,TXT2,GRID='#191919','#666666','#e6e6e6'
plt.rcParams.update({'font.family':'DejaVu Sans','font.size':10,'axes.edgecolor':GRID,'axes.labelcolor':TXT2,'xtick.color':TXT2,'ytick.color':TXT2,'axes.spines.top':False,'axes.spines.right':False})
def style(ax): ax.grid(axis='y',color=GRID,lw=0.8); ax.set_axisbelow(True); ax.spines['left'].set_visible(False); ax.tick_params(length=0)
qc=wb['Quarterly_calc']
R=[]
for r in range(9,59):
    R.append({k:qc.cell(r,j).value for k,j in [('q',1),('opm',2),('rms',3),('staff',4),('d',6),('itd',9),('cr1',12),('use',14)]})
lab=[x['q'] for x in R]; X=np.arange(len(R))
short=lambda q:'FY'+str(int(q[:4])+1)[2:]+' '+q[-2:]
med=float(np.median([x['opm'] for x in R]))
# ---------- chart 1: two panels, margin and raw-material share
fig,(a1,a2)=plt.subplots(2,1,figsize=(11,6.4),sharex=True)
for ax in (a1,a2):
    for s,e in [('2014-15 Q1','2015-16 Q4'),('2021-22 Q3','2023-24 Q1'),('2025-26 Q4','2026-27 Q2')]:
        ax.axvspan(lab.index(s)-0.5,lab.index(e)+0.5,color='#f3f3f3',lw=0)
a1.plot(X,[x['opm'] for x in R],color=BLUE,lw=2.2); a1.set_xlim(-1,len(R)+6)
a1.axhline(med,color=TXT2,lw=1,ls='--'); a1.text(lab.index('2016-17 Q2'),med-0.55,f'12-yr median {med:.1f}%',fontsize=8.5,color=TXT2,va='center')
a1.text(len(R)-1+0.6,R[-1]['opm']-0.75,f"Now {R[-1]['opm']:.1f}%",fontsize=9,color=TXT,ha='left')
a1.set_ylabel('Operating margin, %'); style(a1); a1.set_ylim(9,19.5)
a1.text(lab.index('2014-15 Q1'),18.6,'2014 crude crash',fontsize=8.5,color=TXT2)
a1.text(lab.index('2021-22 Q3'),18.6,'2022 spike',fontsize=8.5,color=TXT2)
a1.text(lab.index('2025-26 Q4')-2.8,18.6,'2026 spike',fontsize=8.5,color=TXT2)
a2.plot(X,[x['rms'] for x in R],color=ORANGE,lw=2.2)
a2.text(len(R)-1+0.6,R[-1]['rms'],f"Now {R[-1]['rms']:.1f}%\n(12-yr high)",fontsize=9,color=TXT,va='center')
a2.set_ylabel('Raw materials, % of sales'); style(a2); a2.set_ylim(42,61)
a2.set_xticks(X[::4]); a2.set_xticklabels([short(l)[:4] for l in lab[::4]]); a2.set_xlim(-1,len(R)+6)
fig.suptitle('Raw materials take their biggest share of sales in 12 years, yet margins sit at their median',x=0.01,ha='left',fontsize=13,color=TXT,fontweight='bold')
fig.text(0.01,0.01,'Listed private manufacturing companies (~1,800), quarterly, Jun 2014 to Sep 2026. Margin = operating profit / sales. Shaded = crude spikes. Source: RBI DBIE; test-03-data.xlsx.',fontsize=7.5,color=TXT2)
fig.tight_layout(rect=(0,0.03,1,0.94)); fig.savefig(OUT+'chart1-margin-vs-raw-materials.png',dpi=200); plt.close(fig)

# ---------- chart 2: scatter margin change vs crude 1q earlier
se=wb['Sensitivity']; fc=wb['FY27_check']
sl=fc['B17'].value; ic=fc['B16'].value
fig,ax=plt.subplots(figsize=(9,5.4))
pts=[(x['cr1'],x['d'],x['q']) for x in R if x['use']==1]
cx=np.array([p[0] for p in pts]); dy=np.array([p[1] for p in pts])
ax.scatter(cx,dy,s=42,color=BLUE,edgecolor='white',linewidth=1.5,zorder=3)
xx=np.linspace(cx.min()-3,cx.max()+3,10); ax.plot(xx,ic+sl*xx,color=TXT2,lw=1.2,ls='--')
for c_,d_,q in pts:
    if q=='2026-27 Q2':
        ax.scatter([c_],[d_],s=80,color=ORANGE,edgecolor='white',linewidth=1.5,zorder=4)
        ax.annotate(f'FY27 Q2: crude +{c_:.0f}% but\nmargin {d_:+.1f}pp (line said {ic+sl*c_:+.1f}pp)',(c_,d_),xytext=(-170,28),textcoords='offset points',fontsize=9,color=TXT,arrowprops=dict(arrowstyle='-',color=TXT2,lw=0.8))
    if q in ('2015-16 Q2','2022-23 Q2'):
        ax.annotate(short(q),(c_,d_),xytext=(6,-10),textcoords='offset points',fontsize=8.5,color=TXT2)
ax.axhline(0,color=GRID,lw=0.8); ax.axvline(0,color=GRID,lw=0.8)
ax.set_xlabel('Crude oil in rupees, % change vs a year earlier (previous quarter)'); ax.set_ylabel('Manufacturing margin, change vs a year earlier (pp)'); style(ax)
ax.text(0.98,0.96,f"Usual pattern: +10% crude = {se['B10'].value:+.1f}pp margin a quarter later\n(R-squared {se['C10'].value:.0%}). IT firms, with no oil costs,\nshow {se['B12'].value:+.1f}pp, so about half is the business cycle.",transform=ax.transAxes,fontsize=9,color=TXT,va='top',ha='right')
fig.suptitle('Normally higher crude dents margins. This year it has not, so far',x=0.01,ha='left',fontsize=13,color=TXT,fontweight='bold')
fig.text(0.01,0.01,'Each dot is one quarter, Jun 2014 to Sep 2026, excluding Apr 2020-Sep 2021 (Covid). Margin change is like-for-like (same companies). Source: RBI DBIE, FRED.',fontsize=7.5,color=TXT2)
fig.tight_layout(rect=(0,0.03,1,0.94)); fig.savefig(OUT+'chart2-margin-vs-crude.png',dpi=200); plt.close(fig)

# ---------- chart 3: FY28 scenarios vs consensus
sc=wb['Scenarios_FY28']
hi=[sc[f'{c}12'].value for c in 'CDE']; lo=[sc[f'{c}13'].value for c in 'CDE']
fig,ax=plt.subplots(figsize=(9,4.8))
x=np.arange(3); w=0.34
b1=ax.bar(x-w/2-0.01,hi,w,color=BLUE,label='Full historical link'); b2=ax.bar(x+w/2+0.01,lo,w,color=AQUA,label='Oil-cost part only (mfg minus IT)')
for i in range(3):
    if hi[i]>70: ax.text(x[i]-w/2,hi[i]-7,f'{hi[i]:.0f}',ha='center',fontsize=9.5,color='white')
    else: ax.text(x[i]-w/2,hi[i]+2,f'{hi[i]:.0f}',ha='center',fontsize=9.5,color=TXT)
    ax.text(x[i]+w/2,lo[i]+2,f'{lo[i]:.0f}',ha='center',fontsize=9.5,color=TXT)
ax.axhline(sc['C14'].value,color=ORANGE,lw=1.6,ls='--'); ax.text(2.62,sc['C14'].value+2,'Consensus +80bp',color=TXT,fontsize=9,ha='right')
ax.set_xticks(x); ax.set_xticklabels([f'FY28 at ${v}\n(crude in Rs {sc[c+"11"].value:+.0f}%)' for v,c in zip([95,86,77],'CDE')])
ax.set_ylabel('Margin gain in FY28 vs FY27, bp'); style(ax); ax.set_ylim(0,100)
ax.legend(frameon=False,loc='upper left',fontsize=9)
fig.suptitle(f"+80bp needs crude near ${sc['B18'].value:.0f}, and that is the generous reading",x=0.01,ha='left',fontsize=13,color=TXT,fontweight='bold')
fig.text(0.01,0.01,'Margin gain = (pp per 10% crude) x fall in crude in Rs vs FY27 (~$100, INR ~94). FY28 at INR 93. Excludes +0.2pp/yr drift. Source: test-03-data.xlsx.',fontsize=7.5,color=TXT2)
fig.tight_layout(rect=(0,0.04,1,0.93)); fig.savefig(OUT+'chart3-fy28-margin-scenarios.png',dpi=200); plt.close(fig)
print('ok')
