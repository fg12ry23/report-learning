# Exhibit 1 candidate: annual price spread vs ex-refiner margin change (reads Spread_annual_exRef cached values)
import os, openpyxl, matplotlib
matplotlib.use('Agg'); import matplotlib.pyplot as plt
HERE=os.path.dirname(os.path.abspath(__file__))
ws=openpyxl.load_workbook(HERE+'/test-03-data.xlsx',data_only=True)['Spread_annual_exRef']
d=[[ws.cell(r,c).value for c in (1,2,6)] for r in range(9,21)]   # FY16..FY27 H1
BLUE,ORANGE,GREY,TXT,TXT2,GRID='#257de0','#f47230','#b5b5b5','#191919','#666666','#e6e6e6'
plt.rcParams.update({'font.family':'DejaVu Sans','font.size':10,'axes.spines.top':False,'axes.spines.right':False,'axes.edgecolor':GRID,'xtick.color':TXT2,'ytick.color':TXT2})
fig,ax=plt.subplots(figsize=(10,5)); fig.subplots_adjust(top=0.80,bottom=0.13,left=0.07,right=0.98)
x=list(range(len(d))); w=0.38
ax.bar([i-w/2 for i in x],[r[1] for r in d],w,color=[ORANGE if r[1]<0 else BLUE for r in d],label='Output minus input price inflation, pp (WPI)')
ax.bar([i+w/2 for i in x],[r[2] for r in d],w,color=GREY,label='Change in operating margin vs previous year, pp')
for i,r in enumerate(d):
    if r[0] in ('FY21','FY22','FY23','FY27 (H1)'):
        ax.text(i+w/2,r[2]+(0.3 if r[2]>=0 else -0.3),f'{r[2]:+.1f}',ha='center',va='bottom' if r[2]>=0 else 'top',fontsize=9,color=TXT,weight='bold')
ax.axhline(0,color=TXT2,lw=0.8); ax.set_xticks(x); ax.set_xticklabels([r[0] for r in d]); ax.grid(axis='y',color=GRID); ax.set_axisbelow(True)
ax.spines['left'].set_visible(False); ax.tick_params(length=0); ax.set_ylabel('pp',color=TXT2)
ax.legend(frameon=False,loc='lower left',fontsize=9)
fig.text(0.01,0.97,'When costs run well ahead of prices, margins eventually give way',fontsize=13,weight='bold',color=TXT,va='top')
fig.text(0.01,0.905,'Listed manufacturers excluding refiners (RBI), fiscal years. Orange bars: input prices rising faster than output prices.\nIn FY22 margins held; in FY23, as the gap widened further, they fell 3.2pp. FY27 = first half vs first half of FY26.',fontsize=10,color=TXT2,va='top')
fig.text(0.01,0.015,'Source: RBI (performance of listed non-government non-financial companies), MoSPI eSankhyiki WPI; Test 03g.',fontsize=8,color=TXT2)
fig.savefig(HERE+'/charts/chart9-annual-spread-vs-margin-ex-refiners.png',dpi=200); print('ok')
