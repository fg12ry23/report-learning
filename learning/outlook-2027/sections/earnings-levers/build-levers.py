# FY28 "all levers at once" test. Core NSE200 (ex banks, NBFCs, insurance, energy, OMCs, metals). 14 Dec 2026.
# Data: Test 08 raw v2 (Sai's Earnings Driver Bloomberg file, NSE200, INR mn); nominal GDP: MoSPI (Test 05 raw) to FY26,
#       FY27-28 from Sai's fiscal table (Exhibit 4: FY27 current trend 382,161; FY28 base 420,377; FY26 346,356).
import csv, os, matplotlib
matplotlib.use('Agg'); import matplotlib.pyplot as plt
from matplotlib.patches import Rectangle
H=os.path.dirname(os.path.abspath(__file__)); T=H+'/../../tests/'
d={}
for f,s in [('nse200_pat_bloomberg_v2_FY06-29.csv','PAT'),('nse200_revenue_bloomberg_v2_FY06-29.csv','Rev'),('nse200_ebitda_bloomberg_v2_FY06-29.csv','EB')]:
    for r in csv.DictReader(open(T+'test-08-consensus-profit-pool/raw/'+f)):
        b='base' if r['basis'].startswith('base') else 'end'
        d[(s,b,r['sub_sector'])]={int(k[2:]):float(v) if v not in('','NA') else 0 for k,v in r.items() if k.startswith('FY')}
core=sorted({k[2] for k in d}-{'Banks','Insurance','NBFC','Energy','Metals','OMCs'})
S=lambda s,b,y:sum(d[(s,b,x)][y] for x in core)
g=lambda s,y:(S(s,'end',y)/S(s,'base',y-1)-1)*100
m=lambda y:S('EB','base',y)/S('Rev','base',y)*100
gdp={int(r['fy'][2:]):float(r['gdp_linked_cr']) for r in csv.DictReader(open(T+'test-05-eps-growth-base-rate/raw/gdp_nominal_fy.csv')) if r['gdp_linked_cr']}
gg={y:(gdp[y]/gdp[y-1]-1)*100 for y in range(10,27)}; gg[27]=(382161/346356-1)*100; gg[28]=(420377/382161-1)*100
rows=[]
for y in range(16,29):
    sg=g('Rev',y); eg=g('EB',y); pg=g('PAT',y); dm=m(y)-m(y-1)
    rows.append(dict(fy=f'FY{y}'+('E' if y>26 else ''),sales=sg,gdp=gg[y],sales_minus_gdp=sg-gg[y],margin=m(y),margin_chg=dm,ebitda_g=eg,pat_g=pg,below=pg-eg,
                     l1=sg>gg[y],l2=dm>0,l3=pg>eg))
with open(H+'/levers_core_nse200.csv','w',newline='') as f:
    w=csv.DictWriter(f,fieldnames=rows[0].keys()); w.writeheader(); w.writerows([{k:(round(v,2) if isinstance(v,float) else v) for k,v in r.items()} for r in rows])
for r in rows: print(r['fy'],round(r['sales'],1),round(r['gdp'],1),round(r['margin_chg'],2),round(r['below'],1),r['l1'],r['l2'],r['l3'])
# chart: tick table
BLUE,ORANGE,TXT,TXT2='#257de0','#f47230','#191919','#666666'
fig,ax=plt.subplots(figsize=(10.5,8.2)); fig.subplots_adjust(top=0.83,bottom=0.1,left=0.03,right=0.98)
cols=['Sales grew faster\nthan nominal GDP','EBITDA margin\nrose','Profit grew faster than EBITDA\n(interest, depreciation, tax)','All three?']
for i,r in enumerate(rows):
    vals=[(r['l1'],f"{r['sales']:.1f}% vs {r['gdp']:.1f}%"),(r['l2'],f"{r['margin_chg']*100:+.0f}bp"),(r['l3'],f"{r['below']:+.1f}pp")]
    est=r['fy'].endswith('E')
    ax.text(0.5,i+0.45,r['fy'],ha='center',va='center',weight='bold',color=TXT)
    for j,(ok,lab) in enumerate(vals):
        ax.add_patch(Rectangle((1+j*2.2,i),2.12,0.9,color=('#cfe3fa' if ok else '#f2f2f2'),ec=('#999' if est else None),ls='--' if est else '-'))
        ax.text(2.06+j*2.2,i+0.45,('✓  ' if ok else '✗  ')+lab,ha='center',va='center',fontsize=10,color=TXT if ok else TXT2)
    allok=r['l1'] and r['l2'] and r['l3']
    ax.add_patch(Rectangle((7.6,i),1.3,0.9,color=('#257de0' if allok else '#f2f2f2')))
    ax.text(8.25,i+0.45,'Yes' if allok else 'No',ha='center',va='center',weight='bold',color='white' if allok else TXT2)
for j,c in enumerate(cols): ax.text(2.06+j*2.2 if j<3 else 8.25,-0.35,c,ha='center',va='bottom',fontsize=9.5,color=TXT)
ax.set_xlim(0,9); ax.set_ylim(len(rows),-1.3); ax.axis('off')
fig.text(0.01,0.975,'FY28 consensus needs all three profit levers at once; in eleven years that happened once, in FY21',fontsize=12.5,weight='bold',color=TXT,va='top')
fig.text(0.01,0.925,'NSE200 core companies (all except banks, NBFCs, insurance, energy, OMCs and metals), today\'s constituents, same companies in both years.\nIn every year except FY21 that sales beat GDP (FY19, FY22, FY23, FY26), margins fell. FY27E and FY28E = consensus.',fontsize=9.5,color=TXT2,va='top')
fig.text(0.01,0.015,'Source: Bloomberg BEST consensus (NSE200), MoSPI nominal GDP to FY26; FY27-28 nominal GDP from our fiscal table (FY27 current trend, FY28 base). Draft, 14 Dec 2026.',fontsize=7.5,color=TXT2)
fig.savefig(H+'/chart-levers.png',dpi=200); print('ok')
