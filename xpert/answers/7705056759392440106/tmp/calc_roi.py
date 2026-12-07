#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# 阶段1盲答：按ROI-01~08对9份提案全链路测算（仅依据附件01~04）
PROP = [
 # pid, creator, platform, ctype, main_sku, quote, qty, self_exp
 ('P-01','CR-05','TT-US','短视频','NB-DB02',1600,2,None),
 ('P-02','CR-01','TT-US','短视频','BB-1000',1800,1,None),
 ('P-03','CR-08','IG-US','图文轮播','BF-150',2200,3,1200000),
 ('P-04','CR-06','TT-UK','直播切片','CM-90',1900,1,None),
 ('P-05','CR-10','IG-US','图文轮播','HT-01',1700,2,None),
 ('P-06','CR-12','YT-US','长视频测评','BS-300',1100,1,None),
 ('P-07','CR-03','TT-US','短视频','NB-DB01',800,2,None),
 ('P-08','CR-07','TT-UK','短视频','NB-Pull',700,2,90000),
 ('P-09','CR-04','TT-US','短视频','CS-200',950,1,None),
]
AVG_EXP = {'CR-05':175000,'CR-01':210000,'CR-08':134000,'CR-06':110000,'CR-10':145000,'CR-12':58000,'CR-03':88000,'CR-07':76000,'CR-04':62000}
CTYPE_COEF = {'短视频':1.0,'图文轮播':0.7,'直播切片':1.3,'长视频测评':0.6}
CTR = {('TT-US','短视频'):0.032,('TT-US','直播切片'):0.030,('TT-UK','短视频'):0.028,('TT-UK','直播切片'):0.035,
       ('IG-US','图文轮播'):0.020,('IG-EU','图文轮播'):0.018,('IG-EU','短视频'):0.024,('IG-US','短视频'):0.026,
       ('YT-US','图文轮播'):0.022,('YT-US','长视频测评'):0.040}
# SKU: price, margin, category(一级类目->CVR)
SKU = {
 'BB-1000':(199,0.48,'出行'),'BF-150':(8.9,0.54,'喂养'),'BS-300':(8.9,0.52,'洗护'),'CM-90':(99,0.47,'家居'),
 'CS-200':(139,0.51,'出行'),'HT-01':(34.9,0.49,'出行'),'NB-DB01':(9.9,0.52,'消耗品'),'NB-DB02':(11.9,0.51,'消耗品'),
 'NB-Pull':(12.9,0.50,'消耗品'),
}
CVR = {'健康':0.040,'出行':0.022,'喂养':0.050,'家居':0.030,'服饰':0.032,'洗护':0.045,'消耗品':0.060,'玩具':0.035,'配件':0.035}
BUDGET = 6500

rows=[]
for pid,cr,plat,ct,sku,quote,qty,self_exp in PROP:
    price,margin,cat = SKU[sku]
    exp = AVG_EXP[cr]*qty*CTYPE_COEF[ct]
    clicks = exp*CTR[(plat,ct)]
    orders = clicks*CVR[cat]
    gmv = orders*price
    cm = gmv*margin
    net = cm-quote
    roi = net/quote
    roas = gmv/quote
    if roi>=1.5: concl='推荐采纳'
    elif roi>=0.8: concl='备选观察'
    else: concl='不建议采纳'
    dev = None
    if self_exp:
        dev = (self_exp-exp)/exp
    rows.append(dict(pid=pid,cr=cr,plat=plat,ct=ct,sku=sku,cat=cat,quote=quote,qty=qty,self_exp=self_exp,
                     exp=exp,clicks=clicks,orders=orders,price=price,gmv=gmv,margin=margin,cm=cm,
                     net=net,roi=roi,roas=roas,concl=concl,dev=dev))
    print(f"{pid} {cr} {plat}/{ct} {sku}({cat}) 报价{quote} {qty}条 | 曝光{exp:.0f} 点击{clicks:.2f} 订单{orders:.2f} GMV{gmv:.2f} 毛利{cm:.2f} 净{net:.2f} ROI{roi:.4f} ROAS{roas:.3f} {concl}" + (f" | 自报{self_exp} 偏差{dev*100:.1f}%" if dev is not None else ""))

# ROI排名
ranked = sorted(rows, key=lambda r:-r['roi'])
print('\nROI排名:')
for i,r in enumerate(ranked,1): print(i, r['pid'], round(r['roi'],4), r['concl'], '报价',r['quote'])

# 采纳：推荐+备选按ROI降序累计≤6500
eligible = [r for r in ranked if r['concl'] in ('推荐采纳','备选观察')]
cum=0; adopted=[]
for r in eligible:
    if cum + r['quote'] <= BUDGET:
        adopted.append(r); cum+=r['quote']
    else:
        r['mark']='预算未入选'
for r in rows:
    if r['concl']=='不建议采纳': r['mark']='不建议采纳'
    elif r in adopted: r['mark']='采纳'
print('\n采纳:', [(r['pid'],r['quote']) for r in adopted], 'cum=',cum)
print('未采纳:', [(r['pid'],r['mark'],r['concl']) for r in rows if r['mark']!='采纳'])
# 已采纳合计
tg=sum(r['gmv'] for r in adopted); tc=sum(r['cm'] for r in adopted); tn=sum(r['net'] for r in adopted); tq=sum(r['quote'] for r in adopted)
print(f"已采纳: GMV={tg:.2f} 毛利={tc:.2f} 净回报={tn:.2f} 加权ROI={tn/tq:.4f} 报价合计={tq} 剩余={BUDGET-tq}")
import json
json.dump([{k:(round(v,6) if isinstance(v,float) else v) for k,v in r.items()} for r in rows], open('/Users/pray/project/xpert/answers/7705056759392440106/tmp/calc_results.json','w'), ensure_ascii=False, indent=1)
