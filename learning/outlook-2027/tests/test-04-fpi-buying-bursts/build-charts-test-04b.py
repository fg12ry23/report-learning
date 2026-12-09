# Charts for the Test 04 follow-up: primary vs secondary. Reads values cached after LibreOffice recalculation.
import os, openpyxl, numpy as np, matplotlib
matplotlib.use('Agg'); import matplotlib.pyplot as plt
HERE=os.path.dirname(os.path.abspath(__file__)); OUT=HERE+'/charts/'
wb=openpyxl.load_workbook(HERE+'/test-04-data.xlsx',data_only=True); bs=wb['Split_bursts']
BLUE,ORANGE,GREY='#257de0','#f47230','#b5b5b5'; TXT,TXT2,GRID='#191919','#666666','#e6e6e6'
plt.rcParams.update({'font.family':'DejaVu Sans','font.size':10,'axes.edgecolor':GRID,'axes.labelcolor':TXT2,'xtick.color':TXT2,'ytick.color':TXT2,'axes.spines.top':False,'axes.spines.right':False})
def style(ax): ax.grid(axis='y',color=GRID,lw=0.8); ax.set_axisbelow(True); ax.spines['left'].set_visible(False); ax.tick_params(length=0)
rows=[[bs.cell(r,j).value for j in range(1,11)] for r in range(8,14)]   # 2012..2026 (2009 has no split)
sd=wb['Split_data']; swing={sd.cell(r,1).value:sd.cell(r,11).value for r in range(8,sd.max_row+1)}
lab=['Feb 2012','Mar 2016','Mar 2017','Mar 2019','Aug 2020','Nov 2026']
# chart 4: split of each burst month
fig,ax=plt.subplots(figsize=(10,5))
x=np.arange(6); sec=np.array([r[2] for r in rows])/1000; pri=np.array([r[3] for r in rows])/1000
ax.bar(x,sec,0.55,color=BLUE,label='Secondary: bought on the stock exchange')
ax.bar(x,np.where(pri>0,pri,0),0.55,bottom=sec,color=ORANGE,label='Primary: IPOs, QIPs and other new issues')
ax.bar(x,np.where(pri<0,pri,0),0.55,color=ORANGE)
for i,r in enumerate(rows):
    th=2*swing[r[0]]/1000; ax.plot([i-0.36,i+0.36],[th,th],color=TXT,lw=1.4,ls='--')
    ax.text(i,max(sec[i]+max(pri[i],0),th)+0.45,f'{r[4]*100:.0f}% primary',ha='center',fontsize=9,color=TXT,fontweight='bold' if r[0] in('2020-08','2026-11') else 'normal')
ax.plot([],[],color=TXT,lw=1.4,ls='--',label='Burst line: 2x the usual swing')
ax.axhline(0,color=TXT2,lw=0.8); ax.set_xticks(x); ax.set_xticklabels(lab); ax.set_ylabel('FPI equity buying in the month, US$ bn'); style(ax); ax.set_ylim(-1.5,19.5)
ax.legend(frameon=False,fontsize=9,loc='upper left')
fig.suptitle('Nov 2026 was exchange buying, not an IPO/QIP rush. Aug 2020 was the rush',x=0.01,ha='left',fontsize=13,color=TXT,fontweight='bold')
fig.text(0.01,0.01,'Secondary = NSDL "Stock Exchange" route; primary = "Primary market & others". May 2009 has no split. Source: NSDL daily archive; test-04-data.xlsx.',fontsize=7.5,color=TXT2)
fig.tight_layout(rect=(0,0.04,1,0.93)); fig.savefig(OUT+'chart4-primary-vs-secondary.png',dpi=200); plt.close(fig)
# chart 5: what followed, total vs secondary only
past=rows[:5]; x=np.arange(5); w=0.36
tot=np.array([r[7] for r in past])/1000; s12=np.array([r[8] for r in past])/1000
fig,ax=plt.subplots(figsize=(9.5,4.8))
ax.bar(x-w/2-0.01,tot,w,color=GREY,label='All FPI equity flows (Test 04)')
ax.bar(x+w/2+0.01,s12,w,color=BLUE,label='Exchange (secondary) flows only')
for i in range(5):
    for xx,y in [(x[i]-w/2,tot[i]),(x[i]+w/2,s12[i])]:
        ax.text(xx,y+(0.4 if y>=0 else -0.4),f'{y:+.0f}',ha='center',va='bottom' if y>=0 else 'top',fontsize=9,color=TXT)
med=sd_med=wb['Split_bursts']['B23'].value/1000
ax.axhline(med,color=ORANGE,lw=1.6,ls='--'); ax.text(4.45,med+0.5,f'Ordinary 12 months, exchange only: +${med:.1f}bn',ha='right',fontsize=8.5,color=TXT)
ax.axhline(0,color=TXT2,lw=0.8); ax.set_xticks(x); ax.set_xticklabels(lab[:5]); ax.set_ylabel('Flows in the next 12 months, US$ bn'); style(ax); ax.set_ylim(-9,30)
ax.legend(frameon=False,fontsize=9,loc='upper center',ncol=2)
fig.suptitle('On the exchange, buying kept going after only 3 of 5 bursts',x=0.01,ha='left',fontsize=13,color=TXT,fontweight='bold')
fig.text(0.01,0.01,'After 2017 and 2019 foreigners were net SELLERS on the exchange over the next year; only new-issue buying kept the total positive. Source: NSDL; test-04-data.xlsx.',fontsize=7.5,color=TXT2)
fig.tight_layout(rect=(0,0.04,1,0.93)); fig.savefig(OUT+'chart5-flows-after-bursts-secondary.png',dpi=200); plt.close(fig)
print('charts done')
