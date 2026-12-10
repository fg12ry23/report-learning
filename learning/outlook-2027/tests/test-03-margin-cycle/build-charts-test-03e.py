# Chart for 3e: 3b spread vs 3e spread (refined fuel as output) vs RBI margin change. Reads cached values after LibreOffice recalc.
import os, openpyxl, matplotlib; matplotlib.use('Agg'); import matplotlib.pyplot as plt
HERE=os.path.dirname(os.path.abspath(__file__))
wb=openpyxl.load_workbook(HERE+'/test-03-data.xlsx',data_only=True); sq=wb['Spread3e_quarterly']
rows=[[sq.cell(r,c).value for c in (1,4,5,6)] for r in range(8,sq.max_row+1)]
rows=[x for x in rows if x[0] and x[0]>='2014-15 Q1']
lab=[x[0] for x in rows]; xs=list(range(len(rows)))
num=lambda v: v if isinstance(v,(int,float)) else None
fig,ax=plt.subplots(figsize=(12,5.2)); fig.subplots_adjust(top=0.80,bottom=0.12,left=0.06,right=0.98)
ax.plot(xs,[num(x[2]) for x in rows],color='#f47230',lw=2,label='3b spread: refined fuel as INPUT, pp')
ax.plot(xs,[num(x[1]) for x in rows],color='#00b894',lw=2,ls='--',label='3e spread: refined fuel as OUTPUT, pp')
mx=[i for i,x in enumerate(rows) if num(x[3]) is not None]
ax.bar(mx,[rows[i][3] for i in mx],color='#257de0',alpha=.45,width=.7,label='RBI manufacturing margin change vs a year ago, pp')
ax.axhline(0,color='#666',lw=.8); ax.grid(axis='y',color='#e6e6e6'); ax.set_axisbelow(True)
for s in ('top','right','left'): ax.spines[s].set_visible(False)
ax.set_xticks([i for i,l in enumerate(lab) if l.endswith('Q1')]); ax.set_xticklabels(['FY'+l[5:7] for l in lab if l.endswith('Q1')])
ax.legend(frameon=False,loc='lower left',fontsize=9)
fig.text(.01,.97,'Moving refined fuel to output flips today\'s squeeze into a tailwind, and stops tracking margins',fontsize=13,weight='bold',va='top')
fig.text(.01,.91,'Quarterly. Correlation with margin change: 3b 0.51, 3e 0.00. WPI weights barely include crude (it is mostly imported), so in 3e oil shows up only as an output price.',fontsize=10,color='#666',va='top')
fig.savefig(HERE+'/charts/chart8-refined-fuel-as-output.png',dpi=200); print('ok')
