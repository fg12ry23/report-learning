# Charts for Test 08. Reads the cached values in test-08-data.xlsx (after LibreOffice recalculation).
import os, csv, openpyxl, matplotlib
matplotlib.use('Agg'); import matplotlib.pyplot as plt
HERE=os.path.dirname(os.path.abspath(__file__)); OUT=HERE+'/charts/'; os.makedirs(OUT,exist_ok=True)
wb=openpyxl.load_workbook(HERE+'/test-08-data.xlsx',data_only=True)
BLUE,ORANGE,AQUA,YEL,GREY='#257de0','#f47230','#00b894','#f2a600','#b5b5b5'; TXT,TXT2,GRID='#191919','#666666','#e6e6e6'
plt.rcParams.update({'font.family':'DejaVu Sans','font.size':10,'axes.edgecolor':GRID,'axes.labelcolor':TXT2,'xtick.color':TXT2,'ytick.color':TXT2,'axes.spines.top':False,'axes.spines.right':False})
def style(ax,axis='y'): ax.grid(axis=axis,color=GRID,lw=0.8); ax.set_axisbelow(True); ax.spines['left'].set_visible(False); ax.tick_params(length=0)
def title(fig,t,s,src='Source: Bloomberg consensus (BEST), NSE200, via the Earnings Driver file; analysis Test 08. E = consensus estimate.'):
    fig.text(0.01,0.97,t,fontsize=13,weight='bold',color=TXT,va='top'); fig.text(0.01,0.905,s,fontsize=10,color=TXT2,va='top')
    fig.text(0.01,0.015,src,fontsize=8,color=TXT2)
def rows(sheet,r0,r1,ncol): ws=wb[sheet]; return [[ws.cell(r,c).value for c in range(1,ncol+1)] for r in range(r0,r1+1)]
def shade_est(ax,labels):
    i=[k for k,l in enumerate(labels) if l.endswith('E')][0]; ax.axvspan(i-0.5,len(labels)-0.5,color='#f4f4f4',zorder=0,lw=0)
    ax.text(i-0.4,ax.get_ylim()[1]*0.97,'Consensus',fontsize=8,color=TXT2,va='top')

# 1 headline
d=rows('Step1_Headline',9,16,3)   # FY22..FY29E
lab=[r[0] for r in d]; x=range(len(d)); w=0.38
fig,ax=plt.subplots(figsize=(10,5)); fig.subplots_adjust(top=0.80,bottom=0.12,left=0.07,right=0.98)
ax.bar([i-w/2 for i in x],[r[1]*100 for r in d],w,color=GREY,label='Sales growth')
ax.bar([i+w/2 for i in x],[r[2]*100 for r in d],w,color=BLUE,label='Profit (PAT) growth')
for i,r in enumerate(d):
    if lab[i] in('FY28E','FY29E','FY27E'):
        ax.text(i-w/2,r[1]*100+0.6,f'{r[1]*100:.1f}',ha='center',fontsize=9,color=TXT2); ax.text(i+w/2,r[2]*100+0.6,f'{r[2]*100:.1f}',ha='center',fontsize=9,color=TXT,weight='bold')
ax.set_xticks(list(x)); ax.set_xticklabels(lab); ax.set_ylim(0,55); style(ax); ax.set_ylabel('% a year'); shade_est(ax,lab)
ax.legend(frameon=False,loc='upper right')
title(fig,'Step 1. Consensus has NSE200 profits growing about twice as fast as sales in FY28-29E','Total NSE200, all sectors. FY28E: profits +15.2% on sales +7.6%. FY29E: +12.5% on +8.4%.')
fig.savefig(OUT+'chart1-sales-vs-profit-growth.png',dpi=200); plt.close(fig)

# 2 contribution FY28E
ws=wb['Step2_Contribution']; g=[(ws.cell(r,1).value,ws.cell(r,6).value) for r in range(8,22)]
fin={'Banks','NBFCs & insurance'}; com={'OMCs','Energy ex-OMCs','Metals'}
g.sort(key=lambda t:t[1])
fig,ax=plt.subplots(figsize=(10,6)); fig.subplots_adjust(top=0.82,bottom=0.1,left=0.27,right=0.97)
cols=[BLUE if n in fin else (ORANGE if n in com else AQUA) for n,_ in g]
ax.barh([n for n,_ in g],[v for _,v in g],color=cols,height=0.65)
for i,(n,v) in enumerate(g): ax.text(v+(0.05 if v>=0 else -0.05),i,f'{v:.1f}',va='center',ha='left' if v>=0 else 'right',fontsize=9,color=TXT)
ax.axvline(0,color=TXT2,lw=0.8); style(ax,'x'); ax.set_xlabel('Points of total PAT growth (total = 15.2)'); ax.set_xlim(-1,4.4)
from matplotlib.patches import Patch
ax.legend(handles=[Patch(color=BLUE,label='Financials: 5.5pp (36%)'),Patch(color=ORANGE,label='Commodities: 1.7pp, all from the OMC bounce'),Patch(color=AQUA,label='Core: 8.1pp')],frameon=False,loc='lower right',fontsize=9)
title(fig,'Step 2. Who adds the 15.2% of FY28E profit growth','Each bar = the sector group\'s increase in PAT / total FY27E PAT. Bars add up to 15.2. OMCs only bounce back from an FY27E crash.')
fig.savefig(OUT+'chart2-who-carries-fy28.png',dpi=200); plt.close(fig)

# 3 slices PAT growth
d=rows('Step3_Slices',11,16,6)  # FY24..FY29E
lab=[r[0] for r in d]; x=range(len(d)); w=0.26
fig,ax=plt.subplots(figsize=(10,5)); fig.subplots_adjust(top=0.80,bottom=0.12,left=0.07,right=0.98)
for k,(col,c,nm) in enumerate([(1,BLUE,'Financials'),(2,ORANGE,'Commodities (energy, OMCs, metals)'),(3,AQUA,'Core (everything else)')]):
    ax.bar([i+(k-1)*w for i in x],[r[col]*100 for r in d],w,color=c,label=nm)
for i,r in enumerate(d): ax.text(i+w,r[3]*100+0.7,f'{r[3]*100:.0f}',ha='center',fontsize=9,color=TXT,weight='bold')
ax.axhline(0,color=TXT2,lw=0.8); ax.set_xticks(list(x)); ax.set_xticklabels(lab); ax.set_ylim(-20,42); style(ax); ax.set_ylabel('PAT growth, %'); shade_est(ax,lab)
ax.legend(frameon=False,loc='upper right',fontsize=9)
title(fig,'Step 3. The core has to go from +8% profit growth in FY26 to +17% and +20%','PAT growth by slice, NSE200. Core = everything except financials, energy, OMCs and metals\n(autos, industrials, telecom, healthcare, IT, consumer, utilities, cement, chemicals, real estate).')
fig.savefig(OUT+'chart3-profit-growth-by-slice.png',dpi=200); plt.close(fig)

# 4 sales growth by slice
d=rows('Step4_Sales',11,16,6)
fig,ax=plt.subplots(figsize=(10,5)); fig.subplots_adjust(top=0.80,bottom=0.12,left=0.07,right=0.98)
for k,(col,c,nm) in enumerate([(3,AQUA,'Core'),(2,ORANGE,'Commodities'),(5,GREY,'Total NSE200')]):
    ax.bar([i+(k-1)*w for i in x],[r[col]*100 for r in d],w,color=c,label=nm)
for i,r in enumerate(d):
    ax.text(i-w,r[3]*100+0.5,f'{r[3]*100:.1f}',ha='center',fontsize=8,color=TXT); ax.text(i+w,r[5]*100+0.5,f'{r[5]*100:.1f}',ha='center',fontsize=8,color=TXT2)
ax.axhspan(9.5,10.5,color=YEL,alpha=0.25,lw=0,label='Nominal GDP ~10%')
ax.axhline(0,color=TXT2,lw=0.8); ax.set_xticks(list(x)); ax.set_xticklabels(lab); ax.set_ylim(-5,26); style(ax); ax.set_ylabel('Sales growth, %'); shade_est(ax,lab)
ax.legend(frameon=False,loc='upper left',fontsize=9)
title(fig,'Step 4. Total sales look weak in FY28E only because commodity sales fall','Sales growth by slice. Core sales grow 12.5% in FY28E, above nominal GDP; commodities -1.2% as crude-linked prices ease.')
fig.savefig(OUT+'chart4-sales-growth-by-slice.png',dpi=200); plt.close(fig)

# 5 core bridge
d=rows('Step5_Core_bridge',10,15,11)   # FY24..FY29E
lab=[r[0] for r in d]; x=list(range(len(d)))
fig,ax=plt.subplots(figsize=(10,5.2)); fig.subplots_adjust(top=0.80,bottom=0.12,left=0.07,right=0.98)
pos=[0]*len(d); neg=[0]*len(d)
for col,c,nm in [(7,GREY,'Sales growth'),(8,BLUE,'Wider / narrower EBITDA margin'),(9,YEL,'Below EBITDA (interest, depreciation, tax)')]:
    vals=[r[col] for r in d]; bottoms=[pos[i] if v>=0 else neg[i] for i,v in enumerate(vals)]
    ax.bar(x,vals,0.55,bottom=bottoms,color=c,label=nm,edgecolor='white',linewidth=1.5)
    for i,v in enumerate(vals):
        if v>=0: pos[i]+=v
        else: neg[i]+=v
for i,r in enumerate(d):
    ax.plot(i,r[3]*100,'o',color=TXT,ms=7,zorder=5); ax.text(i+0.3,r[3]*100,f'PAT {r[3]*100:.0f}%',va='center',fontsize=9,color=TXT,weight='bold')
ax.axhline(0,color=TXT2,lw=0.8); ax.set_xticks(x); ax.set_xticklabels(lab); ax.set_xlim(-0.6,len(d)-0.1); ax.set_ylim(-6,36); style(ax); ax.set_ylabel('Points of core PAT growth'); shade_est(ax,lab)
ax.legend(frameon=False,loc='upper right',fontsize=9)
title(fig,'Step 5. Core profit growth split into sales, margin and below EBITDA','Core = ex-financials, energy, OMCs, metals. FY28E: sales 13pp + margin 4.4pp + below EBITDA 2.5pp = 20%.\nMargins took growth away in FY26 and FY27E; consensus has them adding again from FY28E. Dot = PAT growth.')
fig.savefig(OUT+'chart5-core-profit-bridge.png',dpi=200); plt.close(fig)

# 6 margins
d=rows('Step6_Margins',7,17,5); lab=[r[0] for r in d]; x=list(range(len(d)))
med=[wb['Step6_Margins'].cell(19,c).value for c in (3,4)]
fig,ax=plt.subplots(figsize=(10,5)); fig.subplots_adjust(top=0.80,bottom=0.12,left=0.07,right=0.86)
for col,c,nm,m in [(2,AQUA,'Core',med[0]),(3,BLUE,'Goods-making core',med[1])]:
    v=[r[col]*100 for r in d]
    ax.plot(x[:8],v[:8],color=c,lw=2,marker='o',ms=5); ax.plot(x[7:],v[7:],color=c,lw=2,ls='--'); ax.plot(x[8:],v[8:],ls='none',marker='o',ms=5,mfc='white',color=c)
    ax.axhline(m*100,color=c,lw=0.8,ls=':'); ax.text(len(d)-0.4,v[-1],f'{nm}\n{v[-1]:.1f}%',va='center',fontsize=9,color=TXT)
    ax.text(0,m*100+0.15,f'median FY19-26: {m*100:.1f}%',fontsize=8,color=TXT2)
ax.set_xticks(x); ax.set_xticklabels(lab); ax.set_ylim(13,23.5); style(ax); ax.set_ylabel('EBITDA margin, %'); shade_est(ax,lab)
title(fig,'Step 6. Consensus takes margins back to the top of their range, not to a new record','EBITDA / sales, NSE200 ex-financials. Core peak 21.9% (FY21); goods-making core peak 16.5% (FY25). Dashed = consensus.')
fig.savefig(OUT+'chart6-core-margins.png',dpi=200); plt.close(fig)
print('charts done')

# 7 Exhibit 2 for the section: FY28E growth in four blocks
ws=wb['Step2_Contribution']; v={ws.cell(r,1).value:ws.cell(r,6).value for r in range(8,22)}
fin=v['Banks']+v['NBFCs & insurance']; omc=v['OMCs']; oc=v['Energy ex-OMCs']+v['Metals']
core=sum(v.values())-fin-omc-oc; tot=sum(v.values())
blocks=[('Banks, NBFCs\n& insurance',fin,BLUE),('Oil marketing cos\n(recovery from FY27)',omc,ORANGE),('Other energy\n& metals',oc,GREY),('All other\ncompanies',core,AQUA)]
fig,ax=plt.subplots(figsize=(9,5)); fig.subplots_adjust(top=0.80,bottom=0.16,left=0.07,right=0.98)
run=0
for i,(n,val,c) in enumerate(blocks):
    b=run if val>=0 else run+val
    ax.bar(i,abs(val),bottom=b,color=c,width=0.6); ax.text(i,max(run,run+val)+0.25,f'{val:+.1f}',ha='center',fontsize=10,color=TXT,weight='bold'); run+=val
ax.bar(len(blocks),tot,color=TXT2,width=0.6); ax.text(len(blocks),tot+0.25,f'{tot:.1f}',ha='center',fontsize=10,color=TXT,weight='bold')
ax.set_xticks(range(len(blocks)+1)); ax.set_xticklabels([b[0] for b in blocks]+['NSE200\nFY28E']); ax.set_ylim(0,18); style(ax); ax.set_ylabel('Points of FY28E profit growth')
title(fig,'A third of FY28 profit growth comes from financials; the rest leans on everyone else','Contribution to NSE200 consensus PAT growth in FY28E, percentage points.\n"All other companies" need profit growth of ~20%, up from 8% in FY26.')
fig.savefig(OUT+'chart7-fy28-growth-in-four-blocks.png',dpi=200); plt.close(fig)
print('chart7 done')

# 8 Exhibit 3 for the section: EBITDA margin ex-financials ex-commodities, FY19-FY28E
_S=['Auto Comps','Automobiles','Banks','Cement','Chemicals','Communication','Digital','Discretionary','Energy','Health Care','Industrials','Insurance','IT','Metals','NBFC','OMCs','Real Estate','Staples','Transport & Logistics','Utilities','Utility Equipment']
_core=[s for s in _S if s not in ('Banks','Insurance','NBFC','Energy','Metals','OMCs')]
_ld=lambda fn: {r['sub_sector']:r for r in csv.DictReader(open(HERE+'/raw/'+fn)) if r['basis'].startswith('base')}
_E=_ld('nse200_ebitda_bloomberg_v2_FY06-29.csv'); _R=_ld('nse200_revenue_bloomberg_v2_FY06-29.csv')
lab=['FY19','FY20','FY21','FY22','FY23','FY24','FY25','FY26','FY27E','FY28E']; x=list(range(len(lab)))
v=[100*sum(float(_E[s][l.rstrip('E')]) for s in _core)/sum(float(_R[s][l.rstrip('E')]) for s in _core) for l in lab]
fig,ax=plt.subplots(figsize=(9,5)); fig.subplots_adjust(top=0.80,bottom=0.12,left=0.07,right=0.95)
ax.plot(x[:8],v[:8],color=BLUE,lw=2,marker='o',ms=5); ax.plot(x[7:],v[7:],color=BLUE,lw=2,ls='--'); ax.plot(x[8:],v[8:],ls='none',marker='o',ms=6,mfc='white',color=BLUE)
for i in range(len(v)): ax.text(i,v[i]+(-0.45 if lab[i] in ('FY19','FY20','FY23','FY27E') else 0.22),f'{v[i]:.1f}',ha='center',fontsize=9,color=TXT,weight='bold' if lab[i]=='FY28E' else 'normal')
ax.set_xticks(x); ax.set_xticklabels(lab); ax.set_ylim(16,23); style(ax); ax.set_ylabel('EBITDA margin, %'); shade_est(ax,lab)
title(fig,'Consensus expects margins to go back to their highs in FY28','EBITDA / sales, NSE200 excluding financials and commodities (energy, OMCs, metals).\nDashed = consensus.')
fig.savefig(OUT+'chart8-margins-back-to-highs.png',dpi=200); plt.close(fig)
print('chart8 done')

# 9 Exhibit 4 for the section: NSE200 PAT as % of nominal GDP (MoSPI 2022-23 base), FY23-FY29E
import csv
gdp={r['fy']:float(r['gdp_2022_23_base_cr']) for r in csv.DictReader(open(HERE+'/../test-05-eps-growth-base-rate/raw/gdp_nominal_fy.csv')) if r['gdp_2022_23_base_cr']}
for y in ('FY27E','FY28E','FY29E'): gdp[y]=gdp[{'FY27E':'FY26','FY28E':'FY27E','FY29E':'FY28E'}[y]]*1.10
pat={}
for r in csv.DictReader(open(HERE+'/raw/nse200_pat_revenue_bloomberg_v2.csv')):
    if r['series']=='PAT' and r['basis'].startswith('base'):
        for k,v in r.items():
            if k.startswith('FY') and v: pat[k]=pat.get(k,0)+float(v)
lab=['FY23','FY24','FY25','FY26','FY27E','FY28E','FY29E']
key=lambda l: l.rstrip('E')
v=[pat[key(l)]/10/gdp[l]*100 for l in lab]
fig,ax=plt.subplots(figsize=(9,5)); fig.subplots_adjust(top=0.80,bottom=0.13,left=0.07,right=0.98)
for i,(l,val) in enumerate(zip(lab,v)):
    ax.bar(i,val,width=0.6,color=BLUE if not l.endswith('E') else 'white',edgecolor=BLUE,lw=1.5); ax.text(i,val+0.06,f'{val:.1f}',ha='center',fontsize=10,color=TXT,weight='bold' if l=='FY28E' else 'normal')
ax.set_xticks(range(len(lab))); ax.set_xticklabels(lab); ax.set_ylim(0,5.5); style(ax); ax.set_ylabel('% of nominal GDP')
title(fig,'NSE200 profits as a share of the economy: flat for three years, rising in consensus','NSE200 PAT / nominal GDP (MoSPI, 2022-23 base). Hollow = consensus PAT, with nominal GDP\nassumed to grow 10% a year from FY27.',src='Source: Bloomberg consensus (BEST), NSE200; MoSPI; analysis Test 08. E = estimate.')
fig.savefig(OUT+'chart9-profits-share-of-gdp.png',dpi=200); plt.close(fig)
print('chart9', [round(x,2) for x in v])

# 10 Exhibit 4 for the section: FY28E PAT growth by non-financial sector
sums={}
for r in csv.DictReader(open(HERE+'/raw/nse200_pat_revenue_bloomberg_v2.csv')):
    k=(r['series'],r['basis'][:3],r['sub_sector'])
    sums[k]={c:float(v) for c,v in r.items() if c.startswith('FY') and v}
names={'Auto Comps':'Auto components','Automobiles':'Autos','Communication':'Telecom','Health Care':'Healthcare','Transport & Logistics':'Logistics','Utility Equipment':'Power equipment','Discretionary':'Consumer discretionary','Staples':'Consumer staples','Real Estate':'Real estate'}
rowsx=[]
for (ser,b,sub),vals in sums.items():
    if ser!='PAT' or b!='bas' or sub in ('Banks','NBFC','Insurance','OMCs','Digital'): continue
    e=sums[('PAT','end',sub)]; 
    if vals.get('FY27',0)<=0: continue
    eb=sums[('EBITDA','bas',sub)]; rv=sums[('Revenue','bas',sub)]
    up=eb['FY28']/rv['FY28']>eb['FY27']/rv['FY27']
    rowsx.append((names.get(sub,sub),100*(e['FY28']/vals['FY27']-1),up))
rowsx.sort(key=lambda t:t[1])
fig,ax=plt.subplots(figsize=(9,6.2)); fig.subplots_adjust(top=0.83,bottom=0.09,left=0.24,right=0.95)
for i,(n,g,up) in enumerate(rowsx):
    ax.barh(i,g,height=0.65,color=BLUE if g>=19.5 else GREY); ax.text(g+0.8 if g>=0 else g-0.8,i,f'{g:.0f}%',va='center',ha='left' if g>=0 else 'right',fontsize=9,color=TXT)
ax.axvline(20,color=TXT2,lw=0.8,ls=':'); ax.text(20.5,len(rowsx)-0.4,'20%',fontsize=8,color=TXT2)
ax.set_yticks(range(len(rowsx))); ax.set_yticklabels([r[0] for r in rowsx]); style(ax,'x'); ax.set_xlabel('FY28E PAT growth, %'); ax.set_xlim(min(0,min(r[1] for r in rowsx))-8,65)
title(fig,'Most domestic sectors need 20%+ profit growth in FY28','NSE200 consensus PAT growth, FY28E, non-financial sectors. Blue = about 20% or more.\nExcludes OMCs (+250%, recovery from FY27) and new-age digital (small base).')
fig.savefig(OUT+'chart10-fy28-growth-by-sector.png',dpi=200); plt.close(fig)
print('chart10',[(n,round(g,1),up) for n,g,up in rowsx])
