import openpyxl, matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
OUT='/mnt/project-files/learning/outlook-2027/tests/test-01-oil-shock-absorption/charts/'
wb=openpyxl.load_workbook('/tmp/work/recalc/test-01-data.xlsx',data_only=True)
mc=[r for r in wb['Monthly_calc'].iter_rows(min_row=11,max_row=31,values_only=True)]
mi=[r for r in wb['Monthly_inputs'].iter_rows(min_row=11,max_row=31,values_only=True)]
months=[r[0].replace('*','') for r in mi]
BLUE,ORANGE,AQUA='#257de0','#f47230','#00b894'; TXT,TXT2,GRID='#191919','#666666','#e6e6e6'
plt.rcParams.update({'font.family':'DejaVu Sans','font.size':10,'axes.edgecolor':GRID,'axes.labelcolor':TXT2,'xtick.color':TXT2,'ytick.color':TXT2,'axes.spines.top':False,'axes.spines.right':False})
def style(ax):
    ax.grid(axis='y',color=GRID,lw=0.8); ax.set_axisbelow(True); ax.spines['left'].set_visible(False); ax.tick_params(length=0)

# Chart 1: cost vs what the oil companies got, petrol and diesel
fig,axs=plt.subplots(1,2,figsize=(11,4.6),sharey=True)
x=range(len(months))
for ax,(name,ci,ri) in zip(axs,[('Petrol',2,4),('Diesel',3,5)]):
    cost=[r[ci] for r in mc]; real=[r[ri] for r in mc]
    ax.fill_between(x,cost,real,where=[c>r for c,r in zip(cost,real)],color=ORANGE,alpha=0.15,lw=0,interpolate=True)
    ax.plot(x,cost,color=BLUE,lw=2); ax.plot(x,real,color=ORANGE,lw=2)
    if name=='Petrol':
        ax.text(len(months)-0.6,cost[-1]-2,'Cost of\nthe fuel',color=TXT,va='center',fontsize=9)
        ax.text(len(months)-0.6,real[-1]+4,'What oil\ncompanies got\n(pump price\nless taxes)',color=TXT,va='center',fontsize=9)
        ax.annotate('Shaded = loss the\noil companies absorbed',xy=(12.5,71),xytext=(0.5,100),fontsize=8.5,color=TXT,arrowprops=dict(arrowstyle='-',color=TXT2,lw=0.7))
    else:
        ax.text(len(months)-0.6,76,'Blue = cost\nOrange = what\noil companies got',color=TXT,va='bottom',fontsize=9)
    ax.axvline(11,color=TXT2,lw=0.8,ls=':'); ax.text(10.8,8,'War starts\n(Mar 26)',fontsize=8,color=TXT2,va='bottom',ha='right')
    ax.set_title(name,loc='left',fontsize=11,color=TXT,fontweight='bold')
    ax.set_xticks(list(x)[::3]); ax.set_xticklabels(months[::3]); style(ax); ax.set_xlim(-0.5,len(months)+3.5); ax.set_ylim(0,120)
axs[0].set_ylabel('Rs per litre')
fig.suptitle('The cost of fuel jumped; what the oil companies got rose by much less',x=0.01,ha='left',fontsize=13,color=TXT,fontweight='bold')
fig.text(0.01,0.005,'Cost = international petrol/diesel price x INR. "Got" = Delhi pump price minus VAT and central excise (includes dealer commission, so watch the change, not the level).\nSource: PPAC, FRED. Dec 2026 = month to date.',fontsize=7.5,color=TXT2)
fig.tight_layout(rect=(0,0.06,1,0.95)); fig.savefig(OUT+'chart1-cost-vs-realisation.png',dpi=200); plt.close(fig)

# Chart 2: who paid, share of cost rise (product-cost view)
d=[r for r in wb['Decomposition'].iter_rows(min_row=11,max_row=22,values_only=True) if r[0]]
pick=[(p,per) for p in ['Petrol','Diesel'] for per in ['Apr-Jun 26 (Q1)','Oct-26']]
rows=[]
for p,per in pick:
    r=[z for z in d if z[0]==p and z[1]==per][0]
    rows.append((f"{p}, {per.replace(' 26 (Q1)',' 2026').replace('Oct-26','Oct 2026')}",r[2],r[3],r[4],r[5]))
fig,ax=plt.subplots(figsize=(10,3.8))
for i,(lab,tot,c,g,o) in enumerate(rows[::-1]):
    left=0
    for v,col,nm in [(c,BLUE,'Consumers'),(g,ORANGE,'Central govt (excise cut)'),(o,AQUA,'Oil companies')]:
        w=v/tot*100
        ax.barh(i,w-0.4,left=left+0.2,color=col,height=0.6)
        ax.text(left+w/2,i,f"{w:.0f}%\nRs{v:.1f}",ha='center',va='center',fontsize=8.5,color='white' if col==BLUE else TXT)
        left+=w
    ax.text(101,i,f"Cost rise\nRs{tot:.1f}/l",va='center',fontsize=8.5,color=TXT2)
ax.set_yticks(range(len(rows))); ax.set_yticklabels([r[0] for r in rows[::-1]],color=TXT)
ax.set_xlim(0,112); ax.set_xticks([]); ax.spines['bottom'].set_visible(False); ax.spines['left'].set_visible(False); ax.tick_params(length=0)
for col,nm,xx in [(BLUE,'Consumers (pump hike, ex-VAT)',0),(ORANGE,'Central govt (Rs10 excise cut)',36),(AQUA,'Oil companies (the rest)',70)]:
    ax.add_patch(plt.Rectangle((xx,4.0),2.5,0.3,color=col,clip_on=False)); ax.text(xx+3.5,4.15,nm,va='center',fontsize=9,color=TXT)
ax.set_ylim(-0.5,4.5)
fig.suptitle('Who paid for the oil shock? Mostly the oil companies, then the budget. Consumers paid the least',x=0.01,ha='left',fontsize=12.5,color=TXT,fontweight='bold')
fig.text(0.01,0.01,'Share of the rise in fuel cost per litre vs Jan-Feb 2026 (pre-war). Source: PPAC, FRED; calculation in test-01-data.xlsx.',fontsize=7.5,color=TXT2)
fig.tight_layout(rect=(0,0.04,1,0.93)); fig.savefig(OUT+'chart2-who-paid.png',dpi=200); plt.close(fig)

# Chart 3: reverse test
sc=[r for r in wb['Scenarios'].iter_rows(min_row=11,max_row=16,values_only=True)]
fig,ax=plt.subplots(figsize=(9,4.4))
cr=[r[0] for r in sc][::-1]; val=[r[3] for r in sc][::-1]
xs=range(len(cr))
ax.bar(xs,val,color=BLUE,width=0.6)
for i,v in zip(xs,val):
    inside=abs(v-1.78)<0.3
    ax.text(i,(v-0.22) if inside else v+(0.08 if v>=0 else -0.25),(f"Rs{v:.1f}tn" if v>=0 else f"-Rs{-v:.1f}tn"),ha='center',fontsize=9,color='white' if inside else TXT)
ax.axhline(0,color=TXT2,lw=0.8)
ax.axhline(1.78,color=TXT,lw=1,ls='--'); ax.text(-0.4,1.86,'Needed to fully restore the Rs10 excise (~Rs1.8tn)',ha='left',fontsize=8.5,color=TXT)
ax.axvspan(0.6,2.4,color='#f2f2f2',zorder=0); ax.text(1.5,3.55,'2027 forecasts\n(EIA \\$86, ING \\$77)',ha='center',fontsize=8.5,color=TXT,va='top')
ax.text(-0.4,3.55,'Pump prices fall only\nwhen crude is below ~\\$64',ha='left',fontsize=8.5,color=TXT2,va='top')
ax.set_xticks(list(xs)); ax.set_xticklabels([f"\\${c}" for c in cr]); ax.set_xlabel('Crude oil (Indian basket), $ per barrel')
ax.set_ylabel('Rs trillion a year'); style(ax); ax.set_ylim(-0.6,3.7)
fig.suptitle('If crude falls, the gain is first used up by the budget and the oil companies',x=0.01,ha='left',fontsize=12.5,color=TXT,fontweight='bold')
fig.text(0.01,0.01,'Money freed up per year vs the pre-war position, at today\'s pump prices and excise; INR 93/$, refining margins back to pre-war. Source: test-01-data.xlsx (Scenarios).',fontsize=7.5,color=TXT2)
fig.tight_layout(rect=(0,0.04,1,0.93)); fig.savefig(OUT+'chart3-if-crude-falls.png',dpi=200); plt.close(fig)

# Chart 4 (v3, 15 Dec): oil companies' loss per litre, product view vs crude view
pers=['Apr-Jun 26 (Q1)','Jul-Sep 26 (Q2)','Oct-26','Nov-26','Dec-26 MTD']
lab=['Apr-Jun','Jul-Sep','Oct','Nov','Dec MTD']
fig,axs=plt.subplots(1,2,figsize=(11,4.4),sharey=True)
import numpy as np
for ax,p in zip(axs,['Petrol','Diesel']):
    rows=[[z for z in d if z[0]==p and z[1]==per][0] for per in pers]
    pv=[z[5] for z in rows]; cv=[z[13] for z in rows]; xs=np.arange(len(pers))
    ax.bar(xs-0.2,pv,0.38,color=BLUE,label='Product view (vs Singapore petrol / Gulf diesel)')
    ax.bar(xs+0.2,cv,0.38,color=ORANGE,label='Crude view (vs Indian crude basket)')
    for x0,v in zip(xs-0.2,pv): ax.text(x0,v+(0.6 if v>=0 else -2.2),f"{v:.1f}",ha='center',fontsize=8.5,color=TXT)
    for x0,v in zip(xs+0.2,cv): ax.text(x0,v+(0.6 if v>=0 else -2.2),f"{v:.1f}",ha='center',fontsize=8.5,color=TXT)
    ax.axhline(0,color=TXT2,lw=0.8); ax.set_xticks(xs); ax.set_xticklabels(lab)
    ax.set_title(p,loc='left',fontsize=11,color=TXT,fontweight='bold'); style(ax)
axs[0].set_ylabel('Rs per litre absorbed by oil companies'); axs[0].set_ylim(-4,34)
axs[0].legend(frameon=False,fontsize=8.5,loc='upper right')
fig.suptitle('Counting the refining gain cuts the oil companies\' loss sharply, most of all on diesel',x=0.01,ha='left',fontsize=12.5,color=TXT,fontweight='bold')
fig.text(0.01,0.01,'Oil companies\' share of the rise in cost vs Jan-Feb 2026, Rs/l. The gap between the bars = how much the crack (product minus crude) widened. Consumers\' and the centre\'s shares are the same in both views.\nSource: PPAC, FRED; test-01-data.xlsx (Decomposition, columns F and N).',fontsize=7.5,color=TXT2)
fig.tight_layout(rect=(0,0.07,1,0.93)); fig.savefig(OUT+'chart4-oil-co-loss-two-views.png',dpi=200); plt.close(fig)
print('done')
