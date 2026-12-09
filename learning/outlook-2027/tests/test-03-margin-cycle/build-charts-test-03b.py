# Charts for the Test 03 follow-up (3b): output vs input prices. Reads values cached after LibreOffice recalculation.
import os, openpyxl, matplotlib
matplotlib.use('Agg'); import matplotlib.pyplot as plt
HERE=os.path.dirname(os.path.abspath(__file__)); OUT=HERE+'/charts/'
wb=openpyxl.load_workbook(HERE+'/test-03-data.xlsx',data_only=True)
BLUE,ORANGE,GREY,AQUA='#257de0','#f47230','#b5b5b5','#00b894'; TXT,TXT2,GRID='#191919','#666666','#e6e6e6'
plt.rcParams.update({'font.family':'DejaVu Sans','font.size':10,'axes.edgecolor':GRID,'axes.labelcolor':TXT2,'xtick.color':TXT2,'ytick.color':TXT2,'axes.spines.top':False,'axes.spines.right':False})
def style(ax): ax.grid(axis='y',color=GRID,lw=0.8); ax.set_axisbelow(True); ax.spines['left'].set_visible(False); ax.tick_params(length=0)
def title(fig,t,s): fig.text(0.01,0.97,t,fontsize=13,weight='bold',color=TXT,va='top'); fig.text(0.01,0.91,s,fontsize=10,color=TXT2,va='top')
# chart 4: spread vs margin change, quarterly
sq=wb['Spread_quarterly']
rows=[(sq.cell(r,1).value,sq.cell(r,4).value,sq.cell(r,6).value) for r in range(8,sq.max_row+1)]
rows=[x for x in rows if x[0]>='2014-15 Q1']
lab=[x[0] for x in rows]; xs=range(len(rows))
fig,ax=plt.subplots(figsize=(12,5.2)); fig.subplots_adjust(top=0.80,bottom=0.16,left=0.06,right=0.98)
ax.bar(xs,[x[1] if isinstance(x[1],(int,float)) else 0 for x in rows],color=[AQUA if isinstance(x[1],(int,float)) and x[1]>=0 else ORANGE for x in rows],width=0.75,label='Price spread: output minus input inflation, pp')
mx=[i for i,x in enumerate(rows) if isinstance(x[2],(int,float))]
ax.plot(mx,[rows[i][2] for i in mx],color=BLUE,lw=2.2,marker='o',ms=3.5,label='Manufacturing margin change vs a year ago, pp (RBI)')
ax.axhline(0,color=TXT2,lw=0.8); style(ax)
ax.set_xticks([i for i,l in enumerate(lab) if l.endswith('Q1')]); ax.set_xticklabels(['FY'+l[5:7] for l in lab if l.endswith('Q1')])
ax.legend(frameon=False,loc='lower left',fontsize=9)
ax.annotate('Oct 2026\nonly',(len(rows)-1,rows[-1][1]),xytext=(len(rows)-3.2,-14),fontsize=8.5,color=TXT2,arrowprops=dict(arrowstyle='-',color=GREY))
title(fig,'Costs are outrunning selling prices again, as in 2021-22. This time margins have held so far',
      'Quarterly. Orange: input prices (primary articles + fuel, official weights of each base) rising faster than factory-gate prices. In 2021-23 that came with margins 2-5pp lower.')
fig.savefig(OUT+'chart4-price-spread-vs-margin.png',dpi=200); plt.close(fig)
# chart 5: monthly output vs input inflation since 2019
sm=wb['Spread_monthly']
m=[(sm.cell(r,1).value,sm.cell(r,2).value,sm.cell(r,5).value) for r in range(8,sm.max_row+1)]
m=[x for x in m if x[0]>='2019-01']
fig,ax=plt.subplots(figsize=(12,5)); fig.subplots_adjust(top=0.80,bottom=0.1,left=0.06,right=0.98)
xi=range(len(m))
ax.plot(xi,[x[1] for x in m],color=BLUE,lw=2.2,label='Output prices: WPI manufactured products, % y/y')
ii=[i for i,x in enumerate(m) if isinstance(x[2],(int,float))]
ax.plot(ii,[m[i][2] for i in ii],color=ORANGE,lw=2.2,label='Input prices: primary articles + fuel, % y/y')
ax.axhline(0,color=TXT2,lw=0.8); style(ax)
ax.set_xticks([i for i,x in enumerate(m) if x[0].endswith('-01')]); ax.set_xticklabels([x[0][:4] for x in m if x[0].endswith('-01')])
ax.legend(frameon=False,loc='upper left',fontsize=9)
title(fig,'Factories are raising prices at ~9-10%, the fastest since 2022, but input costs are rising faster',
      'Monthly, Jan 2019 to Oct 2026. eSankhyiki (MoSPI) WPI: 2011-12 base to Mar 2024, 2022-23 base from Apr 2024, each with its own weights.')
fig.savefig(OUT+'chart5-output-vs-input-prices.png',dpi=200); plt.close(fig)
print('charts done')
