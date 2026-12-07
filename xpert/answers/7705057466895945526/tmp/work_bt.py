# -*- coding: utf-8 -*-
import json,statistics,datetime
from openpyxl import load_workbook
exec(open('tmp/work_calc.py').read().split('# layering')[0])
# explicit category->bench map per 附件03口径
CMAP={'纸尿裤/湿巾':'耗材复购','奶粉/辅食':'高客单储备','喂养':'喂养','家居':'家居寝具','玩具':'玩具早教','早教玩具':'玩具早教',
'孕产用品':'孕产服饰','孕产/母婴':'孕产服饰','洗护':'耗材复购','健康监测':'健康监测','家居清洁':'耗材复购',
'床品/睡袋':'家居寝具','洗护/护肤':'耗材复购','服饰':'孕产服饰','综合母婴':'综合','辅食/喂养':'喂养',
'服饰/寝具':'孕产服饰','孕产':'孕产服饰','日用品':'耗材复购','综合':'综合','床品':'家居寝具','奶粉':'高客单储备'}
BASE=datetime.date(2025,11,1)
res={}
for mid,m in master.items():
    d=datetime.date.fromisoformat(m['date']); days=(BASE-d).days
    layer='新店' if (days<90 or m['gmv']<20000) else ('头部' if m['gmv']>=200000 else '成长')
    g=CMAP.get(m['cat'],'综合'); b=BENCH[g]
    l=led[mid]
    # BT checks
    bt=[]
    if m['score']>=30 or m['l2']>=1: bt.append('BT-01')
    if l['ontime']<96 or l['ship_h']>48 or l['ret']>10: bt.append('BT-02')
    if l['sku']<b['sku_min'] or l['oos']>=5: bt.append('BT-03')
    res[mid]={'layer':layer,'days':days,'bench':g,'b':b,'l':l,'bt':bt}
# medians
med={}
for lv in ['头部','成长','新店']:
    exps=sorted(led[m]['exp'] for m in master if res[m]['layer']==lv)
    med[lv]=statistics.median(exps)
for mid in res:
    r=res[mid]; l=r['l']
    thr=med[r['layer']]*0.6
    if l['exp']<thr: r['bt'].append('BT-04')
    if l['cvr']<r['b']['cvr_line']: r['bt'].append('BT-05')
    if l['aov']<r['b']['aov_line']: r['bt'].append('BT-06')
    if l['rep']/100<r['b']['rep_line']: r['bt'].append('BT-07')
    r['exp_thr']=thr
# main bottleneck = first in order
ORDER=['BT-01','BT-02','BT-03','BT-04','BT-05','BT-06','BT-07']
for mid,r in res.items():
    r['main']=next((x for x in ORDER if x in r['bt']),'健康')
from collections import Counter
print('main dist:',Counter(r['main'] for r in res.values()))
print('all-bt dist:',Counter(tuple(r['bt']) for r in res.values()))
for mid in sorted(res):
    r=res[mid];m=master[mid];l=r['l']
    print(mid,m['name'][:12],r['layer'],r['bench'],f"sc{m['score']}/l2{m['l2']}",'|',' '.join(r['bt']),'| main=',r['main'])
json.dump({k:{'layer':v['layer'],'days':v['days'],'bench':v['bench'],'bt':v['bt'],'main':v['main'],'exp_thr':v['exp_thr']} for k,v in res.items()},open('tmp/work_bt.json','w'),ensure_ascii=False,indent=1)
