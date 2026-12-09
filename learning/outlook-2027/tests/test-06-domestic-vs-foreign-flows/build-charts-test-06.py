# Charts for Test 06. Reads values cached after LibreOffice recalculation (see build-test-06.py).
import os, openpyxl, matplotlib
matplotlib.use('Agg'); import matplotlib.pyplot as plt
HERE=os.path.dirname(os.path.abspath(__file__)); OUT=HERE+'/charts/'; os.makedirs(OUT,exist_ok=True)
wb=openpyxl.load_workbook(HERE+'/test-06-data.xlsx',data_only=True)
BLUE,ORANGE,GREY,AQUA='#257de0','#f47230','#b5b5b5','#00b894'; TXT,TXT2,GRID='#191919','#666666','#e6e6e6'
plt.rcParams.update({'font.family':'DejaVu Sans','font.size':10,'axes.edgecolor':GRID,'axes.labelcolor':TXT2,'xtick.color':TXT2,'ytick.color':TXT2,'axes.spines.top':False,'axes.spines.right':False})
def style(ax): ax.grid(axis='y',color=GRID,lw=0.8); ax.set_axisbelow(True); ax.spines['left'].set_visible(False); ax.tick_params(length=0)
def title(fig,t,s): fig.text(0.01,0.97,t,fontsize=13,weight='bold',color=TXT,va='top'); fig.text(0.01,0.91,s,fontsize=10,color=TXT2,va='top')

# Chart 1: calendar-year totals
by=wb['By_year']; yr=[(by.cell(r,1).value,by.cell(r,2).value/1e5,by.cell(r,4).value/1e5,by.cell(r,5).value/1e5) for r in range(7,18)]
fig,ax=plt.subplots(figsize=(11,5)); fig.subplots_adjust(top=0.80,bottom=0.1,left=0.07,right=0.98)
x=range(len(yr)); w=0.27
ax.bar([i-w for i in x],[v[1] for v in yr],w,color=ORANGE,label='FPI net equity (NSDL, incl. IPOs)')
ax.bar(list(x),[v[2] for v in yr],w,color=BLUE,label='Mutual fund net equity (SEBI)')
ax.bar([i+w for i in x],[v[3] for v in yr],w,color=GREY,label='SIP inflow (AMFI)')
ax.set_xticks(list(x)); ax.set_xticklabels([v[0] if v[0] not in ('2016','2026') else {'2016':'2016\n(Apr-Dec)','2026':'2026\n(Jan-Nov)'}[v[0]] for v in yr])
ax.axhline(0,color=TXT2,lw=0.8); style(ax); ax.set_ylabel('Rs lakh crore'); ax.legend(frameon=False,loc='upper left',fontsize=9)
title(fig,'Since 2024 domestic funds have bought 3x what foreigners sold',
      'Calendar-year net buying of Indian equities, Rs lakh crore. Insurance and pension funds are not included, so the domestic side is understated.')
fig.savefig(OUT+'chart1-funds-vs-fpi-by-year.png',dpi=200); plt.close(fig)

# Chart 2: monthly, last 3 years, with November 2026 flip
md=wb['Monthly']; rows=[(md.cell(r,1).value,md.cell(r,2).value,md.cell(r,4).value) for r in range(8,md.max_row+1) if md.cell(r,1).value and md.cell(r,1).value>='2024-01']
fig,ax=plt.subplots(figsize=(11,5)); fig.subplots_adjust(top=0.80,bottom=0.14,left=0.07,right=0.98)
x=range(len(rows)); w=0.4
ax.bar([i-w/2 for i in x],[r[1]/1e3 for r in rows],w,color=ORANGE,label='FPI net equity')
ax.bar([i+w/2 for i in x],[r[2]/1e3 for r in rows],w,color=BLUE,label='Mutual fund net equity')
ax.set_xticks(list(x)); ax.set_xticklabels([r[0][2:4]+'-'+r[0][5:] if r[0][5:] in ('01','04','07','10') else '' for r in rows],fontsize=8.5)
ax.axhline(0,color=TXT2,lw=0.8); style(ax); ax.set_ylabel("Rs '000 crore"); ax.legend(frameon=False,loc='upper left',fontsize=9)
ax.annotate('Nov 2026: FPIs +156k,\nfunds -22k',(len(rows)-1,-22),xytext=(len(rows)-6,-85),fontsize=9,color=TXT,arrowprops=dict(arrowstyle='-',color=TXT2,lw=0.8))
title(fig,'Funds bought every FPI-selling month since 2023, then sold into November\'s foreign buying',
      'Monthly net equity buying, Jan 2024 to Nov 2026, Rs thousand crore. FPI: NSDL (incl. IPOs/QIPs). Funds: SEBI, from custodian reports.')
fig.savefig(OUT+'chart2-monthly-since-2024.png',dpi=200); plt.close(fig)

# Chart 3: the SIP engine
se=wb['SIP_engine']
g=[(se.cell(r,1).value,se.cell(r,3).value) for r in range(8,18)]
st=[(se.cell(r,1).value.split(' (')[0],se.cell(r,5).value) for r in range(23,33)]
fig,(a1,a2)=plt.subplots(1,2,figsize=(11,4.8),gridspec_kw={'width_ratios':[1,1.3]}); fig.subplots_adjust(top=0.76,bottom=0.14,left=0.06,right=0.98,wspace=0.18)
a1.bar([v[0] for v in g],[v[1] for v in g],color=[BLUE]*7+[BLUE,BLUE,ORANGE]);
for i,v in enumerate(g): a1.text(i,v[1]+(1 if v[1]>=0 else -4),f'{v[1]:.0f}',ha='center',fontsize=8.5)
a1.axhline(0,color=TXT2,lw=0.8); style(a1); a1.set_title('SIP inflow growth, Apr-Oct vs a year earlier, %',fontsize=10,color=TXT); a1.tick_params(axis='x',labelsize=8.5)
a2.bar([{'04':'Apr','05':'May','06':'Jun','07':'Jul','08':'Aug','09':'Sep','10':'Oct'}.get(v[0][5:],v[0]) if v[0].startswith('2026') else v[0] for v in st],[v[1] for v in st],color=[GREY]*3+[BLUE]*6+[ORANGE])
for i,v in enumerate(st): a2.text(i,v[1]+2,f'{v[1]:.0f}',ha='center',fontsize=8.5)
a2.axhline(100,color=ORANGE,ls='--',lw=1); a2.text(-0.4,121,'above 100 = more stopped than started',fontsize=8.5,color=ORANGE)
style(a2); a2.set_ylim(0,135); a2.set_title('Stoppage ratio: SIPs stopped or matured / new, %',fontsize=10,color=TXT); a2.tick_params(axis='x',labelsize=8.5)
a2.text(4.5,-22,'FY24-FY26 full years (grey); FY27 by month (Apr to Oct 2026)',ha='center',fontsize=8,color=TXT2)
title(fig,'The SIP engine is slowing: growth has halved twice, and stops now match starts',
      'AMFI. SIP inflow has been flat at Rs 31-32.5k crore a month since Dec 2025. "Stopped" includes SIPs that reached the end of their term.')
fig.savefig(OUT+'chart3-sip-engine.png',dpi=200); plt.close(fig)
print('charts done')
