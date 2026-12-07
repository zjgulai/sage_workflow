#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""阶段1盲答独立复算：R-01~R-06 逐campaign推导。"""

TOTAL_BUDGET = 90000
CAMP = [
 ('C01','Amazon SP','BB-1000','轻便婴儿车','拉新获客',4200,21840,262000,917,110,5.20),
 ('C02','Amazon SP','CS-200','提篮式安全座椅','拉新获客',3100,14880,254857,892,107,4.80),
 ('C03','Amazon SP','NB-DB01','纸尿裤日用NB','复购召回',5500,23100,5554857,19442,2333,4.20),
 ('C04','Amazon SP','BF-150','防胀气奶瓶150ml','销量转化',2800,14000,3745143,13108,1573,5.00),
 ('C05','Amazon SP','BS-4P','婴儿床品4件套','销量转化',2400,11040,659429,2308,277,4.60),
 ('C06','Amazon SP','FM-02','辅食料理机','销量转化',2600,11440,395143,1383,166,4.40),
 ('C07','TikTok Shop','BB-1000','轻便婴儿车','拉新获客',6800,21080,210333,3786,106,3.10),
 ('C08','TikTok Shop','NB-DB01','纸尿裤日用NB','复购召回',7200,24480,4906722,88321,2473,3.40),
 ('C09','TikTok Shop','BF-150','防胀气奶瓶150ml','销量转化',3900,14040,3130944,56357,1578,3.60),
 ('C10','TikTok Shop','TK-100','早教积木100pcs','销量转化',4600,13340,1063500,19143,536,2.90),
 ('C11','Google Shop','CS-200','提篮式安全座椅','拉新获客',3300,12870,229667,2067,93,3.90),
 ('C12','Google Shop','FM-02','辅食料理机','销量转化',2900,10730,385222,3467,156,3.70),
 ('C13','Google Shop','MP-60','隔尿床笠60×80','销量转化',2200,9020,2044444,18400,828,4.10),
]
SKU = {
 'BB-1000': (199.0,0.48,2.083), 'CS-200': (139.0,0.51,1.961), 'NB-DB01': (9.9,0.52,1.923),
 'BF-150': (8.9,0.54,1.852), 'BS-4P': (39.9,0.51,1.961), 'FM-02': (69.0,0.50,2.000),
 'TK-100': (24.9,0.50,2.000), 'MP-60': (10.9,0.53,1.887),
}
CH = {'Amazon SP':(0.0035,0.120), 'TikTok Shop':(0.0180,0.028), 'Google Shop':(0.0090,0.045)}
SUM_GMV = sum(c[6] for c in CAMP)  # 201860

def compute():
    raw = [(c[0], TOTAL_BUDGET*c[6]/SUM_GMV) for c in CAMP]
    floors = {cid: int(v) for cid,v in raw}
    rem = TOTAL_BUDGET - sum(floors.values())
    frac = sorted(raw, key=lambda kv: -(kv[1]-int(kv[1])))
    for cid,_ in frac[:rem]:
        floors[cid]+=1
    budgets = {c[0]: floors[c[0]] for c in CAMP}
    res=[]
    for c in CAMP:
        cid,ch,sku,name,typ,spend,gmv_h,impr,clk,ordr,hroas = c
        aov,gm,br_listed = SKU[sku]
        br_exact = 1/gm
        ctr,cvr = CH[ch]
        tgt_roas = max(br_listed*1.30, hroas*0.90)
        b = budgets[cid]
        tgt_gmv = b*tgt_roas
        tgt_orders = tgt_gmv/aov
        tgt_cpa = b/tgt_orders
        tgt_clicks = tgt_orders/cvr
        tgt_impr = tgt_clicks/ctr
        res.append(dict(cid=cid,ch=ch,sku=sku,name=name,typ=typ,budget=b,hroas=hroas,
            br_used=br_listed,br_exact=round(br_exact,6),tgt_roas=round(tgt_roas,6),
            hist_term=round(hroas*0.90,6),br_term=round(br_listed*1.30,6),
            tgt_gmv=tgt_gmv,tgt_orders=tgt_orders,tgt_cpa=tgt_cpa,
            tgt_clicks=tgt_clicks,tgt_impr=tgt_impr,aov=aov,gm=gm,
            hist_gmv=gmv_h))
    return budgets, res

if __name__ == '__main__':
    budgets,res = compute()
    print('sum hist GMV =', SUM_GMV, ' sum spend =', sum(c[5] for c in CAMP))
    print('budgets:', budgets, 'sum=', sum(budgets.values()))
    for r in res:
        print(f"{r['cid']} {r['ch']:11s} {r['sku']:8s} b={r['budget']:6d} ROAS={r['tgt_roas']:.4f} (br*1.3={r['br_term']:.4f} hist*0.9={r['hist_term']:.4f}) GMV={r['tgt_gmv']:,.2f} ord={r['tgt_orders']:,.2f} CPA={r['tgt_cpa']:.4f} clk={r['tgt_clicks']:,.1f} impr={r['tgt_impr']:,.0f}")
    print('sum GMV', round(sum(r['tgt_gmv'] for r in res),2))
    print('sum orders', round(sum(r['tgt_orders'] for r in res),2))
    print('sum clicks', round(sum(r['tgt_clicks'] for r in res),1))
    print('sum impr', round(sum(r['tgt_impr'] for r in res),0))
    from collections import defaultdict
    for key in ('typ','ch'):
        agg=defaultdict(lambda:[0,0.0,0.0,0.0,0.0,0.0])
        for r in res:
            a=agg[r[key]]; a[0]+=1; a[1]+=r['budget']; a[2]+=r['tgt_gmv']; a[3]+=r['tgt_orders']; a[4]+=r['tgt_clicks']; a[5]+=r['tgt_impr']
        print('--- by',key,'---')
        for t,a in agg.items():
            print(t,'n=',a[0],'budget=',a[1],'GMV=',round(a[2],2),'orders=',round(a[3],2),'clicks=',round(a[4],1),'impr=',round(a[5],0))
