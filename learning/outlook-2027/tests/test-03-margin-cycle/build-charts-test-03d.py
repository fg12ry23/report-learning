import csv, matplotlib; matplotlib.use('Agg'); import matplotlib.pyplot as plt
o={r['month']:r for r in csv.DictReader(open('raw/oea_output_ppi_monthly_2223.csv'))}
i={r['month']:r for r in csv.DictReader(open('raw/oea_trial_input_ppi_mfg_monthly_2223.csv'))}
w={r['month']:r for r in csv.DictReader(open('raw/wpi_groups_monthly_index_esankhyiki.csv')) if r['base']=='2022-23'}
ms=sorted(i); f=lambda d,k:[float(d[m][k]) for m in ms]; n=lambda v:[x/v[0]*100 for x in v]
inp=[(22.7573*float(w[m]['primary'])+14.11433*float(w[m]['fuel']))/(22.7573+14.11433) for m in ms]
fig,ax=plt.subplots(1,2,figsize=(11,4.2),sharey=True)
ax[0].plot(ms,n(f(o,'oppi_mfg')),color='#1f4e79',lw=2,label='Output: OPPI manufacturing'); ax[0].plot(ms,n(f(i,'ippi_mfg')),color='#c55a11',lw=2,label='Input: trial IPPI manufacturing')
ax[0].set_title('Official pair (OEA): spread +0.8pp',fontsize=11)
ax[1].plot(ms,n(f(w,'manufactured')),color='#1f4e79',lw=2,ls='--',label='Output: WPI manufactured'); ax[1].plot(ms,n(inp),color='#c55a11',lw=2,ls='--',label='Input: WPI primary + fuel (our 3b)')
ax[1].set_title('Our 3b construction: spread -8.3pp',fontsize=11)
for a in ax:
    a.legend(fontsize=8,frameon=False,loc='upper left'); a.set_xticks(ms); a.set_xticklabels([m[5:]+'/26' for m in ms],fontsize=8); a.grid(axis='y',alpha=.3)
    for s in ('top','right'): a.spines[s].set_visible(False)
ax[0].set_ylabel('Index, Mar 2026 = 100')
fig.suptitle('Mar to Oct 2026: official PPIs show no squeeze; our WPI split shows a deep one (the difference is refined fuel)',fontsize=10)
fig.tight_layout(); fig.savefig('charts/chart7-official-ppi-vs-wpi-split.png',dpi=150); print('ok')
