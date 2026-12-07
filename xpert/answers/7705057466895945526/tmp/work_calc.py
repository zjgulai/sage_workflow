# -*- coding: utf-8 -*-
import json,statistics,datetime
from openpyxl import load_workbook
# master
wb=load_workbook('attachments/附件01_商家主数据与分层规则.xlsx'); ws=wb['商家主数据']
master={}
for r in ws.iter_rows(min_row=3,values_only=True):
    if not r[0]: continue
    master[r[0]]={'name':r[1],'cat':r[2],'date':str(r[3]),'score':r[4],'l2':r[5],'gmv':int(str(r[6]).replace(',','')),'viol':r[7]}
# ledger
wb=load_workbook('attachments/附件02_商家经营指标台账.xlsx'); ws=wb['指标台账']
led={}
for r in ws.iter_rows(min_row=3,values_only=True):
    if not r[0]: continue
    led[r[0]]={'name':r[1],'cat':r[2],'gmv':int(str(r[3]).replace(',','')),'orders':int(str(r[4]).replace(',','')),'exp':int(str(r[5]).replace(',','')),'clk':int(str(r[6]).replace(',','')),
      'aov':float(r[7]),'ctr':r[8],'cvr':float(str(r[9]).rstrip('%')),'new':r[10],'rep':float(str(r[11]).rstrip('%')),
      'ret':float(str(r[12]).rstrip('%')),'ontime':float(str(r[13]).rstrip('%')),'ship_h':float(r[14]),
      'sku':int(r[15]),'oos':int(r[16]),'ad':r[17],'adgmv':r[18],'roas':r[19],'rate':r[20]}
# benchmarks
BENCH={
 '耗材复购':{'cvr':4.2,'cvr_line':3.36,'aov':24,'aov_line':20.4,'rep':0.36,'rep_line':0.288,'sku_min':3,'cats':['纸尿裤','湿巾','日用品','洗护','家居清洁']},
 '高客单储备':{'cvr':3.0,'cvr_line':2.40,'aov':88,'aov_line':74.8,'rep':0.16,'rep_line':0.128,'sku_min':2,'cats':['奶粉','辅食']},
 '喂养':{'cvr':3.6,'cvr_line':2.88,'aov':32,'aov_line':27.2,'rep':0.26,'rep_line':0.208,'sku_min':4,'cats':['奶瓶','辅食工具','吸管杯','水具','喂养']},
 '家居寝具':{'cvr':3.4,'cvr_line':2.72,'aov':52,'aov_line':44.2,'rep':0.18,'rep_line':0.144,'sku_min':4,'cats':['床品','床垫','睡袋','护栏','家居']},
 '玩具早教':{'cvr':3.2,'cvr_line':2.56,'aov':30,'aov_line':25.5,'rep':0.14,'rep_line':0.112,'sku_min':5,'cats':['益智','感统','早教玩具','玩具']},
 '孕产服饰':{'cvr':3.0,'cvr_line':2.40,'aov':48,'aov_line':40.8,'rep':0.15,'rep_line':0.120,'sku_min':6,'cats':['孕产','服饰','寝具']},
 '健康监测':{'cvr':3.8,'cvr_line':3.04,'aov':36,'aov_line':30.6,'rep':0.12,'rep_line':0.096,'sku_min':2,'cats':['体温计','监测']},
 '综合':{'cvr':3.3,'cvr_line':2.64,'aov':42,'aov_line':35.7,'rep':0.20,'rep_line':0.160,'sku_min':8,'cats':['综合母婴','综合']},
}
def bench_of(cat):
    for g,b in BENCH.items():
        for kw in b['cats']:
            if kw in cat: return g,b
    return '综合',BENCH['综合']
BASE=datetime.date(2025,11,1)
# layering
for mid in master:
    m=master[mid]; d=datetime.date.fromisoformat(m['date'])
    days=(BASE-d).days
    new = days<90 or m['gmv']<20000
    if new: layer='新店'
    elif m['gmv']>=200000: layer='头部'
    else: layer='成长'
    m['layer']=layer; m['days']=days
    m['bench'],m['b']=bench_of(m['cat'])
from collections import Counter
print('layers:',Counter(m['layer'] for m in master.values()))
print('bench:',Counter(m['bench'] for m in master.values()))
# exposure medians per layer
for lv in ['头部','成长','新店']:
    exps=sorted(led[m]['exp'] for m in master if master[m]['layer']==lv)
    med=statistics.median(exps)
    print(lv,'n=',len(exps),'median=',med,'x0.6=',med*0.6)
