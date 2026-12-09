# Chart for follow-up 3c: operating margin by RBI group vs its own 12-year median. Reads cached values (run after recalc).
import os, statistics as st, openpyxl, matplotlib
matplotlib.use('Agg'); import matplotlib.pyplot as plt
HERE=os.path.dirname(os.path.abspath(__file__)); OUT=HERE+'/charts/'
ws=openpyxl.load_workbook(HERE+'/test-03-data.xlsx',data_only=True)['All_companies']
rows=[[ws.cell(r,c).value for c in (1,8,9,10,11)] for r in range(8,58)]
lab=[x[0] for x in rows]; xs=range(len(rows))
BLUE,ORANGE,AQUA,GREY,TXT,TXT2,GRID='#257de0','#f47230','#00b894','#b5b5b5','#191919','#666666','#e6e6e6'
plt.rcParams.update({'font.family':'DejaVu Sans','font.size':10,'axes.edgecolor':GRID,'xtick.color':TXT2,'ytick.color':TXT2,'axes.spines.top':False,'axes.spines.right':False})
fig,ax=plt.subplots(figsize=(12,5.4)); fig.subplots_adjust(top=0.80,bottom=0.1,left=0.06,right=0.86)
for i,name,col,lw,dy in [(4,'All companies',TXT,2.8,1.2),(1,'Manufacturing',BLUE,1.8,-1.4),(2,'Services ex-IT',ORANGE,1.6,0),(3,'IT',AQUA,1.6,1.0)]:
    v=[x[i] for x in rows]; med=st.median(v)
    ax.plot(xs,v,color=col,lw=lw); ax.axhline(med,color=col,lw=0.9,ls='--',alpha=0.7)
    ax.text(len(rows)-0.3,v[-1]+dy,f' {name}\n {v[-1]:.1f}% (median {med:.1f})',color=col,fontsize=8.5,va='center')
ax.set_ylim(5,30); ax.grid(axis='y',color=GRID,lw=0.8); ax.set_axisbelow(True); ax.spines['left'].set_visible(False); ax.tick_params(length=0)
ax.set_xticks([i for i,l in enumerate(lab) if l.endswith('Q1')]); ax.set_xticklabels(['FY'+l[5:7] for l in lab if l.endswith('Q1')])
ax.text(22,6,'Services ex-IT fell to -16% in Q2 FY20\n(telecom AGR provisions); cut off here',fontsize=8,color=TXT2)
fig.text(0.01,0.97,'Margins are at their 12-year median across all listed companies, not only manufacturing',fontsize=13,weight='bold',color=TXT,va='top')
fig.text(0.01,0.91,'Operating profit / sales, quarterly, RBI listed non-government non-financial companies. Dashed = each group\'s median since FY15. Only IT sits clearly below its history.',fontsize=10,color=TXT2,va='top')
fig.savefig(OUT+'chart6-margins-all-companies.png',dpi=200); plt.close(fig); print('ok')
