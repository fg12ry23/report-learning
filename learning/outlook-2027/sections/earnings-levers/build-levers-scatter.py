# Scatter version of the levers test. Reads levers_core_nse200.csv (from build-levers.py).
import csv, os, matplotlib
matplotlib.use('Agg'); import matplotlib.pyplot as plt
H=os.path.dirname(os.path.abspath(__file__))
rows=list(csv.DictReader(open(H+'/levers_core_nse200.csv')))
BLUE,ORANGE,GREY,TXT,TXT2,GRID='#257de0','#f47230','#9a9a9a','#191919','#666666','#e6e6e6'
plt.rcParams.update({'font.family':'DejaVu Sans','font.size':10,'axes.spines.top':False,'axes.spines.right':False,'axes.edgecolor':GRID,'xtick.color':TXT2,'ytick.color':TXT2,'axes.labelcolor':TXT2})
fig,ax=plt.subplots(figsize=(10,7)); fig.subplots_adjust(top=0.8,bottom=0.12,left=0.1,right=0.96)
ax.fill_between([0,12],0,300,color='#dbe9fb',zorder=0.5)
ax.axhline(0,color=TXT2,lw=0.9); ax.axvline(0,color=TXT2,lw=0.9)
for r in rows:
    x=float(r['sales_minus_gdp']); y=float(r['margin_chg'])*100; third=r['l3']=='True'; est=r['fy'].endswith('E')
    col=ORANGE if r['fy']=='FY28E' else (GREY if est else BLUE)
    ax.scatter(x,y,s=150,color=col if third else 'white',edgecolor=col,lw=2,zorder=3)
    dx,dy={'FY21':(8,6),'FY28E':(8,6),'FY27E':(8,-14),'FY25':(8,-12),'FY18':(-34,-14)}.get(r['fy'],(8,4))
    ax.annotate(r['fy'],(x,y),xytext=(dx,dy),textcoords='offset points',fontsize=10,color=TXT,weight='bold' if r['fy'] in('FY21','FY28E') else 'normal')
ax.set_xlim(-7,12); ax.set_ylim(-220,270)
ax.set_xlabel('Core sales growth minus nominal GDP growth, pp   →  sales outgrew the economy')
ax.set_ylabel('Change in core EBITDA margin, bp   ↑ margins rose')
ax.text(11.7,255,'Both levers:\nsales beat GDP and\nmargins rose',ha='right',va='top',fontsize=9.5,color=BLUE)
ax.text(11.7,-15,'Sales beat GDP, margins fell\n(costs passed on)',ha='right',va='top',fontsize=9.5,color=TXT2)
ax.text(-6.8,255,'Margins rose,\nsales lagged GDP',ha='left',va='top',fontsize=9.5,color=TXT2)
ax.scatter([],[],s=90,color=BLUE,label='Profit also grew faster than EBITDA (third lever)'); ax.scatter([],[],s=90,color='white',edgecolor=BLUE,lw=2,label='Third lever did not fire')
ax.scatter([],[],s=90,color=ORANGE,label='FY28E consensus'); ax.legend(frameon=False,loc='lower left',fontsize=9)
ax.grid(color=GRID,lw=0.6); ax.set_axisbelow(True)
fig.text(0.01,0.975,'FY28 consensus sits in a corner that core companies have reached once in eleven years',fontsize=13,weight='bold',color=TXT,va='top')
fig.text(0.01,0.925,'NSE200 core companies (ex banks, NBFCs, insurance, energy, OMCs, metals), FY16-FY28E, same companies in both years.\nWhen sales outgrew the economy, margins usually fell: growth came from passing on costs. FY21 (Covid) is the only year in the shaded box.',fontsize=9.5,color=TXT2,va='top')
fig.text(0.01,0.015,'Source: Bloomberg BEST consensus (NSE200), MoSPI nominal GDP to FY26; FY27-28 nominal GDP from our fiscal table. Draft, 14 Dec 2026.',fontsize=7.5,color=TXT2)
fig.savefig(H+'/chart-levers-scatter.png',dpi=200); print('ok')
