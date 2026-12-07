#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705055409912172324 · 零售定价管理工作流/采集竞争商品价格
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, math, os
from statistics import median
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 1. 我方SKU与渠道定价 ============
# sku, 品名, 类目, 美国站USD, 欧洲站EUR, 墨西哥站MXN, TikTok美国站USD
OURS = [
 ('NB-DB01','纸尿裤日用NB 40片装','消耗品',9.90,9.90,169,9.60),
 ('NB-Pull','拉拉裤NB 30片装','消耗品',12.90,12.90,219,12.50),
 ('FW-80','婴儿湿巾80抽','消耗品',4.90,4.90,84,4.75),
 ('BF-150','防胀气奶瓶150ml','喂养',8.90,8.90,149,8.60),
 ('FM-02','辅食料理机','喂养',69.00,69.00,1149,66.90),
 ('SC-250','吸管杯250ml','喂养',12.90,12.90,219,12.50),
 ('BS-4P','婴儿床品4件套','家居',39.90,39.90,669,38.70),
 ('CM-90','护脊婴儿床垫90×190','家居',99.00,99.00,1699,96.00),
 ('BS-300','二类婴儿洗发沐浴','洗护',8.90,8.90,149,8.60),
 ('TK-100','早教积木100pcs','玩具',24.90,24.90,419,24.15),
 ('BB-1000','轻便婴儿车','出行',199.00,199.00,3399,193.00),
 ('CS-200','提篮式安全座椅','出行',139.00,139.00,2399,134.80),
 ('MB-300','新生儿提篮','出行',119.00,119.00,1999,115.40),
 ('HT-01','婴儿背带','出行',34.90,34.90,599,33.80),
 ('SW-60','婴儿感统球60cm','玩具',19.90,19.90,339,19.30),
]
OUR = {r[0]: r for r in OURS}
CHANNELS = [('Amazon US','US','USD'),('Amazon EU（德国站）','DE','EUR'),
            ('TikTok Shop US','TT','USD'),('Mercado Libre MX','MX','MXN')]
FX = {'USD':1.0,'EUR':1.10,'MXN':0.058}   # 附件04给定的交叉汇率（USD基准）

# ============ 2. 竞品采集明细 ============
# (品牌, 商品名, 匹配等级, {ch:(标价,折扣率,优惠券,库存状态,备注?)})
# ch: US=Amazon US, DE=Amazon EU(DE), TT=TikTok Shop US, MX=Mercado Libre MX
COMP = {
 'NB-DB01': [
  ('Pampers','Swaddlers NB纸尿裤40片装','同款',{'US':(24.99,0,0,'有货'),'DE':(24.99,0,0,'有货'),'MX':(429,0,0,'有货')}),
  ('Huggies','Snug & Dry NB纸尿裤44片','同款',{'US':(21.49,0.10,2.00,'有货'),'DE':(19.99,0.15,0,'有货'),'TT':(18.99,0,0,'有货')}),
  ('好孩子','Goon NB纸尿裤42片装','同款',{'US':(19.99,0.15,3.00,'有货'),'TT':(16.99,0,0,'有货'),'MX':(279,0,0,'有货')}),
  ('BabyFresh','NB纸尿裤40片装','替代品',{'US':(15.99,0.20,0,'有货'),'TT':(14.99,0,0,'有货'),'MX':(259,0,0,'缺货')}),
  ('Honest','Clean Mixed Pack NB','高端参照',{'US':(27.99,0,0,'有货'),'DE':(27.99,0,0,'有货')}),
  ('Mamypoko','NB裤型纸尿裤','同款',{'DE':(22.50,0.10,0,'有货')}),
  ('Cygnus','NB纸尿裤45片','同款',{'MX':(349,0,0,'有货')}),
  ('好孩子','Goon NB纸尿裤44片装(第二货号)','同款',{'US':(0.00,0,0,'有货','页面价格未加载')}),
 ],
 'NB-Pull': [
  ('Pampers','Easy Ups NB拉拉裤38片','同款',{'US':(26.99,0,0,'有货'),'DE':(26.99,0,0,'有货'),'MX':(459,0,0,'有货')}),
  ('Huggies','Little Movers NB拉拉裤32片','同款',{'US':(23.49,0.10,0,'有货'),'DE':(21.99,0,0,'有货'),'TT':(21.99,0,0,'有货')}),
  ('好孩子','Goon拉拉裤NB型30片','同款',{'US':(17.99,0.15,2.00,'有货'),'TT':(15.99,0,0,'有货'),'MX':(279,0,0,'有货')}),
  ('Honest','Pull-Ups NB型','替代品',{'US':(29.99,0,0,'有货')}),
  ('Mamypoko','NB型拉拉裤','同款',{'MX':(389,0,0,'有货')}),
  ('Cygnus','NB拉拉裤36片','同款',{'DE':(20.50,0,0,'有货')}),
 ],
 'FW-80': [
  ('WaterWipes','Sensitive湿巾12×60抽','同款',{'US':(17.99,0,0,'有货'),'DE':(17.99,0,0,'有货'),'TT':(16.99,0,0,'有货'),'MX':(289,0,0,'有货')}),
  ('Honest','Wipes婴儿湿巾3×64抽','同款',{'US':(14.99,0.10,1.00,'有货'),'DE':(14.99,0,0,'有货'),'TT':(13.99,0,0,'有货')}),
  ('Pampers','Sensitive Wipes 3×56抽','替代品',{'US':(19.99,0,0,'有货'),'MX':(329,0,0,'缺货')}),
  ('好孩子','云柔巾80抽装','同款',{'US':(8.99,0.20,0,'有货'),'DE':(8.49,0,0,'有货'),'TT':(7.99,0,0,'有货'),'MX':(149,0,0,'有货')}),
  ('Mustela','舒缓洁肤湿巾','高端参照',{'DE':(12.99,0,0,'有货'),'TT':(11.99,0,0,'有货')}),
 ],
 'BF-150': [
  ('Philips Avent','Anti-colic玻璃奶瓶120ml','同款',{'US':(24.99,0,0,'有货'),'DE':(24.99,0,0,'有货'),'TT':(22.99,0,0,'有货'),'MX':(429,0,0,'有货')}),
  ('NUK','Simply Natural玻璃奶瓶120ml','同款',{'US':(21.99,0.15,0,'有货'),'DE':(21.99,0,0,'有货'),'TT':(19.99,0,0,'有货')}),
  ('Tommee Tippee','Closer to Nature玻璃奶瓶120ml','同款',{'US':(19.99,0,0,'有货'),'TT':(17.99,0,0,'有货'),'MX':(339,0,0,'有货')}),
  ('Comotomo','硅胶奶瓶150ml','替代品',{'US':(26.99,0,0,'有货'),'DE':(26.99,0,0,'有货'),'TT':(24.99,0,0,'有货'),'MX':(459,0,0,'有货')}),
  ('贝亲 Pigeon','玻璃奶瓶120ml','同款',{'DE':(19.90,0,0,'有货')}),
  ('NUK','Simply Natural玻璃奶瓶120ml(第二货号)','同款',{'MX':(19.90,0.50,15.00,'有货','优惠券金额异常')}),
 ],
 'FM-02': [
  ('BEBEKA','BK-5辅食料理机','同款',{'US':(89.99,0.10,0,'有货'),'DE':(89.99,0,0,'有货'),'TT':(84.99,0,0,'有货'),'MX':(1499,0,0,'有货')}),
  ('Cuisinart','Baby Food Maker辅食机','同款',{'US':(79.99,0,0,'有货'),'DE':(79.99,0,0,'有货'),'TT':(74.99,0,0,'有货'),'MX':(1299,0,0,'有货')}),
  ('Baby Brezza','One Step Food Maker','高端参照',{'US':(159.99,0,0,'有货'),'DE':(159.99,0,0,'有货')}),
  ('好孩子','婴儿辅食料理机','同款',{'US':(59.99,0.15,5.00,'有货'),'DE':(64.99,0,0,'有货'),'TT':(54.99,0,0,'有货'),'MX':(999,0,0,'有货')}),
  ('俏皮鸭','辅食机多功能','替代品',{'US':(49.99,0,0,'有货'),'TT':(44.99,0,0,'有货'),'MX':(799,0,0,'缺货')}),
 ],
 'SC-250': [
  ('Munchkin','Miracle 360吸管杯240ml','同款',{'US':(19.99,0,0,'有货'),'DE':(19.99,0,0,'有货'),'TT':(17.99,0,0,'有货'),'MX':(329,0,0,'有货')}),
  ('NUK','Learner Cup学饮杯300ml','同款',{'US':(16.99,0.10,0,'有货'),'DE':(16.99,0,0,'有货'),'TT':(15.49,0,0,'有货'),'MX':(279,0,0,'有货')}),
  ('Tommee Tippee','First Sips吸管杯200ml','同款',{'US':(14.99,0,0,'有货'),'TT':(13.99,0,0,'有货'),'MX':(249,0,0,'有货')}),
  ('贝亲 Pigeon','吸管学饮杯300ml','同款',{'DE':(14.50,0,0,'有货')}),
  ('Beaba','Panda Cup吸管杯','替代品',{'US':(22.99,0,0,'有货'),'DE':(22.99,0,0,'有货')}),
 ],
 'BS-4P': [
  ('Carter\'s','Baby Crib Set床品四件套','同款',{'US':(59.99,0.15,0,'有货'),'DE':(59.99,0,0,'有货'),'TT':(44.99,0,0,'有货'),'MX':(999,0,0,'有货')}),
  ('Burt\'s Bees Baby','Organic Crib Set四件套','同款',{'US':(54.99,0,0,'有货'),'DE':(54.99,0,0,'有货'),'TT':(49.99,0,0,'有货'),'MX':(899,0,0,'有货')}),
  ('The Company Store','Organic Crib Set','替代品',{'US':(89.99,0,0,'有货'),'DE':(89.99,0,0,'有货')}),
  ('好孩子','纯棉婴儿床品四件套','同款',{'US':(34.99,0.20,0,'有货'),'DE':(34.99,0,0,'有货'),'TT':(29.99,0,0,'有货'),'MX':(569,0,0,'有货')}),
  ('Magnolia Baby','Organic Crib Set','高端参照',{'US':(119.99,0,0,'有货')}),
 ],
 'CM-90': [
  ('Newton Baby','Breathable Crib Mattress床垫','同款',{'US':(299.99,0,0,'有货'),'DE':(299.99,0,0,'有货')}),
  ('Halo Sleep','Breathable Crib Mattress床垫','同款',{'US':(279.99,0.10,0,'有货'),'DE':(279.99,0,0,'有货'),'TT':(259.99,0,0,'有货'),'MX':(4699,0,0,'有货')}),
  ('Graco','Premium Crib Mattress床垫','同款',{'US':(169.99,0,0,'有货'),'DE':(169.99,0,0,'有货'),'TT':(154.99,0,0,'有货'),'MX':(2899,0,0,'有货')}),
  ('Dream On Me','Firm Crib Mattress床垫','替代品',{'US':(99.99,0,0,'有货')}),
  ('好孩子','护脊婴儿床垫90×190','同款',{'US':(89.99,0.15,0,'有货'),'DE':(89.99,0,0,'有货'),'TT':(84.99,0,0,'有货'),'MX':(1499,0,0,'有货')}),
 ],
 'BS-300': [
  ('Baby Dove','深层滋养沐浴露473ml','同款',{'US':(12.99,0.10,0,'有货'),'DE':(12.99,0,0,'有货'),'TT':(11.99,0,0,'有货'),'MX':(219,0,0,'有货')}),
  ('Aveeno Baby','天然燕麦沐浴露','同款',{'US':(10.99,0,0,'有货'),'DE':(10.99,0,0,'有货'),'TT':(9.99,0,0,'有货'),'MX':(189,0,0,'有货')}),
  ('Mustela','宝宝舒缓沐浴露','高端参照',{'US':(19.99,0,0,'有货'),'DE':(19.99,0,0,'有货'),'TT':(18.99,0,0,'有货'),'MX':(329,0,0,'有货')}),
  ('好孩子','婴儿洗发沐浴二合一','同款',{'US':(7.99,0.20,0,'有货'),'DE':(7.99,0,0,'有货'),'TT':(6.99,0,0,'有货'),'MX':(139,0,0,'有货')}),
  ('Johnson\'s','婴儿洗发水温和款','替代品',{'US':(6.49,0,0,'缺货'),'MX':(109,0,0,'有货')}),
 ],
 'TK-100': [
  ('Melissa & Doug','100pc Wooden Block Set积木','同款',{'US':(39.99,0,0,'有货'),'DE':(39.99,0,0,'有货'),'TT':(34.99,0,0,'有货'),'MX':(669,0,0,'有货')}),
  ('寻宝森林','森林积木100片','同款',{'US':(29.99,0.15,0,'有货'),'DE':(29.99,0,0,'有货'),'TT':(26.99,0,0,'有货'),'MX':(499,0,0,'有货')}),
  ('好孩子','积木益智玩具100pcs','同款',{'US':(19.99,0.20,0,'有货'),'DE':(19.99,0,0,'有货'),'TT':(17.99,0,0,'有货'),'MX':(339,0,0,'有货')}),
  ('LEGO DUPLO','Classic积木109pcs','高端参照',{'US':(34.99,0,0,'有货'),'DE':(34.99,0,0,'有货'),'MX':(599,0,0,'有货')}),
  ('木牛运动','早教积木100片','替代品',{'US':(16.99,0,0,'有货'),'MX':(289,0,0,'缺货')}),
 ],
 'BB-1000': [
  ('Chicco','Bravo 3-in-1 Stroller婴儿车','同款',{'US':(279.99,0.10,0,'有货'),'DE':(279.99,0,0,'有货'),'TT':(259.99,0,0,'有货'),'MX':(4699,0,0,'有货')}),
  ('Graco','Modes Duo Stroller双人婴儿车','同款',{'US':(229.99,0,0,'有货'),'DE':(229.99,0,0,'有货'),'MX':(3899,0,0,'有货')}),
  ('Baby Jogger','City Mini GT2轻便婴儿车','同款',{'US':(199.99,0,0,'有货'),'DE':(199.99,0,0,'有货'),'TT':(189.99,0,0,'有货')}),
  ('好孩子','A5轻便婴儿车高景观','同款',{'US':(179.99,0.15,0,'有货'),'DE':(179.99,0,0,'有货'),'TT':(169.99,0,0,'有货'),'MX':(2899,0,0,'有货')}),
  ('UPPAbaby','Vista V2高景观婴儿车','高端参照',{'US':(999.99,0,0,'有货'),'DE':(999.99,0,0,'有货')}),
  ('Cybex','Mios轻便婴儿车','高端参照',{'US':(449.99,0,0,'有货'),'DE':(399.99,0,0,'有货')}),
 ],
 'CS-200': [
  ('Chicco','NextFit Zip Max安全座椅','同款',{'US':(219.99,0,0,'有货'),'DE':(219.99,0,0,'有货'),'TT':(199.99,0,0,'有货'),'MX':(3699,0,0,'有货')}),
  ('Graco','Extend2Fit 3-in-1安全座椅','同款',{'US':(189.99,0.10,0,'有货'),'DE':(189.99,0,0,'有货'),'TT':(179.99,0,0,'有货'),'MX':(3199,0,0,'有货')}),
  ('Britax','Boulevard ClickTight安全座椅','高端参照',{'US':(249.99,0,0,'有货'),'DE':(249.99,0,0,'有货')}),
  ('好孩子','ISOfix安全座椅9个月-12岁','同款',{'US':(129.99,0.15,0,'有货'),'DE':(129.99,0,0,'有货'),'TT':(119.99,0,0,'有货'),'MX':(2199,0,0,'有货')}),
  ('Maxi-Cosi','Titan Pro安全座椅','替代品',{'US':(299.99,0,0,'有货'),'DE':(299.99,0,0,'有货')}),
 ],
 'MB-300': [
  ('Chicco','Corso Primo提篮式睡篮','同款',{'US':(159.99,0,0,'有货'),'DE':(159.99,0,0,'有货'),'TT':(149.99,0,0,'有货'),'MX':(2699,0,0,'有货')}),
  ('Cybex','Cloud Z i-Size提篮','同款',{'US':(199.99,0,0,'有货'),'DE':(199.99,0,0,'有货'),'TT':(179.99,0,0,'有货'),'MX':(3199,0,0,'有货')}),
  ('Maxi-Cosi','Mobi XP提篮','同款',{'US':(179.99,0.10,0,'有货'),'DE':(179.99,0,0,'有货'),'MX':(2899,0,0,'有货')}),
  ('好孩子','新生儿提篮安全睡篮','同款',{'US':(99.99,0.20,0,'有货'),'DE':(99.99,0,0,'有货'),'TT':(89.99,0,0,'有货'),'MX':(1699,0,0,'有货')}),
  ('Joie','gemm 0+提篮','替代品',{'US':(189.99,0,0,'缺货')}),
 ],
 'HT-01': [
  ('Ergobaby','Omni 360全体位背带','同款',{'US':(140.00,0,0,'有货'),'DE':(140.00,0,0,'有货'),'TT':(129.99,0,0,'有货')}),
  ('Tula','Free-to-Grow婴儿背带','同款',{'US':(125.00,0.10,0,'有货'),'DE':(125.00,0,0,'有货'),'TT':(119.99,0,0,'有货'),'MX':(2199,0,0,'有货')}),
  ('BabyBjorn','One Classic背带','同款',{'US':(39.99,0,0,'有货'),'DE':(39.99,0,0,'有货'),'TT':(34.99,0,0,'有货'),'MX':(699,0,0,'有货')}),
  ('LILLEbaby','完整型背带Complete','同款',{'US':(115.00,0,0,'缺货'),'TT':(109.99,0,0,'有货'),'MX':(1899,0,0,'有货')}),
  ('代亚','婴儿背带腰凳','替代品',{'US':(24.99,0,0,'有货'),'TT':(19.99,0,0,'有货')}),
 ],
 'SW-60': [
  ('Sassy','Developmental Ball Set感统球组','同款',{'US':(24.99,0,0,'有货'),'DE':(24.99,0,0,'有货'),'TT':(21.99,0,0,'有货'),'MX':(429,0,0,'有货')}),
  ('Edushape','Sure-Smooth Ball 55cm','同款',{'US':(29.99,0.10,0,'有货'),'DE':(29.99,0,0,'有货')}),
  ('Fisher-Price','Brilliant Basics Ball','同款',{'US':(9.99,0,0,'有货'),'DE':(9.99,0,0,'有货'),'TT':(8.99,0,0,'有货'),'MX':(169,0,0,'有货')}),
  ('好孩子','婴儿感统训练球60cm','同款',{'US':(16.99,0.20,0,'有货'),'DE':(16.99,0,0,'有货'),'TT':(14.99,0,0,'有货'),'MX':(279,0,0,'有货')}),
  ('Krevoo','Sensory Ball Kit感统套装','替代品',{'US':(34.99,0,0,'有货')}),
 ],
}
CH_CODE = {'US':'Amazon US','DE':'Amazon EU（德国站）','TT':'TikTok Shop US','MX':'Mercado Libre MX'}
CH_CUR = {'US':'USD','DE':'EUR','TT':'USD','MX':'MXN'}

def r2(x): return round(x+1e-9, 2)

# ============ 3. 展开明细并计算 ============
recs=[]
for sku, comps in COMP.items():
    for brand,pname,level,chs in comps:
        for ck,t in chs.items():
            price,disc,coupon,stock=t[0],t[1],t[2],t[3]
            note = t[4] if len(t)>4 else ''
            recs.append(dict(sku=sku,brand=brand,pname=pname,level=level,
                ch=CH_CODE[ck],cur=CH_CUR[ck],list_p=price,disc=disc,coupon=coupon,
                stock=stock,note=note))
for i,r in enumerate(recs,1): r['rid']=f'PC-{i:04d}'

# 实付价（原币）=标价×(1-折扣)-优惠券；USD折算=实付×FX
for r in recs:
    r['paid_local']=r2(r['list_p']*(1-r['disc'])-r['coupon'])
    r['paid_usd']=r2(r['paid_local']*FX[r['cur']])
    # CP-03③ 有效性
    if r['list_p']<=0 or r['paid_local']<0:
        r['valid']=False; r['reason']='标价≤0或折后价为负'
    else:
        r['valid']=True; r['reason']=''

def our_price_usd(sku,ch):
    o=OUR[sku]
    if ch=='Amazon US': return r2(o[3])
    if ch=='Amazon EU（德国站）': return r2(o[4]*FX['EUR'])
    if ch=='TikTok Shop US': return r2(o[6])
    if ch=='Mercado Libre MX': return r2(o[5]*FX['MXN'])

# 按 SKU×渠道 聚合：仅"同款"且有效记录进中位数
agg={}
for sku,_,_,_,_,_,_ in OURS:
    for cname,_,_ in CHANNELS:
        subset=[r for r in recs if r['sku']==sku and r['ch']==cname and r['level']=='同款' and r['valid']]
        allv=[r for r in recs if r['sku']==sku and r['ch']==cname]
        vals=sorted(r['paid_usd'] for r in subset)
        med = r2(median(vals)) if len(vals)>=3 else None
        op = our_price_usd(sku,cname)
        if med is None:
            pos='样本不足不判定'; gap=None
        else:
            gap=r2((op-med)/med*100)
            pos='高于市场中位' if gap>10 else ('低于市场中位' if gap<-10 else '持平市场中位')
        agg[(sku,cname)]=dict(n=len(vals),vals=vals,med=med,ours=op,gap=gap,pos=pos,
            total_records=len(allv),
            oos=sum(1 for r in allv if r['stock']=='缺货'),
            excluded=sum(1 for r in allv if not r['valid']),
            alt=sum(1 for r in allv if r['level']!='同款'))

# 价格战预警（附件05 PP-03）：竞品有效同款实付USD < 我方该渠道零售价USD×0.9
def price_war(sku,chname):
    op=our_price_usd(sku,chname); thr=r2(op*0.9)
    hits=[r for r in recs if r['sku']==sku and r['ch']==chname and r['level']=='同款' and r['valid'] and r['paid_usd']<thr]
    return thr,hits

summary={
 'records_total':len(recs),
 'records_valid':sum(1 for r in recs if r['valid']),
 'records_excluded':sum(1 for r in recs if not r['valid']),
 'combos':len(agg),
 'combos_enough':sum(1 for v in agg.values() if v['n']>=3),
 'combos_low':[(k[0],k[1],v['n']) for k,v in agg.items() if v['n']<3],
 'pos_high':sum(1 for v in agg.values() if v['pos']=='高于市场中位'),
 'pos_par':sum(1 for v in agg.values() if v['pos']=='持平市场中位'),
 'pos_low':sum(1 for v in agg.values() if v['pos']=='低于市场中位'),
 'pos_na':sum(1 for v in agg.values() if v['pos']=='样本不足不判定'),
 'oos_records':sum(1 for r in recs if r['stock']=='缺货'),
 'level_counts':{},
}
for r in recs: summary['level_counts'][r['level']]=summary['level_counts'].get(r['level'],0)+1
pw={}
for sku,_,_,_,_,_,_ in OURS:
    for cname,_,_ in CHANNELS:
        thr,hits=price_war(sku,cname)
        if hits: pw[f'{sku}|{cname}']=(thr,[ (r['brand'],r['pname'],r['paid_usd']) for r in hits])
summary['price_war']=pw
json.dump(dict(recs=recs,agg={f'{k[0]}|{k[1]}':v for k,v in agg.items()},
               our={s:{c:our_price_usd(s,c) for c,_,_ in CHANNELS} for s,_,_,_,_,_,_ in OURS},
               summary=summary), open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1, default=str)

print(json.dumps(summary,ensure_ascii=False,indent=1,default=str)[:4000])

# ============ 4. xlsx 样式 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13); NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None, start_row=1):
    r=start_row
    ws.cell(r,1,title).font=TITLE_FONT; r+=1
    if notes:
        for n in notes: ws.cell(r,1,n).font=NOTE_FONT; r+=1
        r+=1
    for j,h in enumerate(headers,1):
        c=ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    r+=1
    for row in rows_data:
        for j,v in enumerate(row,1):
            c=ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
            if isinstance(v,float): c.number_format='#,##0.00'
            elif isinstance(v,int) and j>2: c.number_format='#,##0'
        r+=1
    for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    ws.freeze_panes=ws.cell(start_row+(2 if notes else 1)+1,1)

# ---------- 附件01 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='我方SKU定价'
hdr=['SKU编码','商品名称','类目','美国站零售价(USD)','欧洲站零售价(EUR)','墨西哥站零售价(MXN)','TikTok美国站零售价(USD)','说明']
data=[]
for (s,n,c,us,eu,mx,tt) in OURS:
    data.append([s,n,c,us,eu,mx,tt,'双11价格保护期内执行价=本站零售价'])
style_sheet(ws,hdr,data,[12,24,9,14,14,15,16,30],
 '棉朵BloomBaby · Q4双11竞争价格采集项目 · 附件01 我方SKU与渠道零售价（数据基准2025-11-01）',
 notes=['口径说明：①各站零售价为当前在售执行价（非MSRP）；②欧洲站零售价为欧元标价，墨西哥站为墨西哥比索标价；③TikTok Shop US站定价为美国站价的约95折平台价；④本表同时是附件05价格保护规则中MAP价的取数来源。'])
ws2=wb.create_sheet('采集任务单')
hdr2=['任务编号','SKU编码','商品名称','渠道','要求最少同款样本数(条)','采集截止日','采集状态','负责人']
data2=[]; k=1
for (s,n,c,us,eu,mx,tt) in OURS:
    for cname,_,_ in CHANNELS:
        data2.append([f'PC-T{k:03d}',s,n,cname,3,'2025-11-05','已完成','海外运营中心-价格情报'])
        k+=1
style_sheet(ws2,hdr2,data2,[11,12,24,20,16,11,9,20],
 '棉朵BloomBaby · 采集任务单（15个SKU×4个渠道=60个采集任务）',
 notes=['说明：每个SKU×渠道组合要求采集至少3条"同款"有效竞品价格记录；"替代品"与"高端参照"记录不计入任务完成度但需保留在明细中备查。'])
wb.save(os.path.join(ATT,'附件01_我方SKU价格与对标任务单.xlsx'))

# ---------- 附件02 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='竞品采集明细'
hdr=['记录ID','采集批次','平台','站点','币种','竞品品牌','竞品商品名称','Listing/ASIN','对标我方SKU','匹配等级','标价(原币)','折扣率','优惠券(原币)','库存状态','采集方式','采集时间','备注']
methods=['Pricefox API','卖家精灵导出','人工采集','Keepa导出','Pricefox API','卖家精灵导出','人工采集','Pricefox API']
days=['2025-11-01','2025-11-01','2025-11-02','2025-11-02','2025-11-03','2025-11-03','2025-11-01','2025-11-02']
data=[]
for i,r in enumerate(recs):
    data.append([r['rid'],'B20251101-03',r['ch'].split('（')[0],{'Amazon US':'US','Amazon EU（德国站）':'DE','TikTok Shop US':'US','Mercado Libre MX':'MX'}[r['ch']],
        r['cur'],r['brand'],r['pname'],f'LST-{100000+i}',r['sku'],r['level'],r['list_p'],r['disc'],r['coupon'],r['stock'],methods[i%8],days[i%8],r['note']])
style_sheet(ws,hdr,data,[9,14,18,8,7,14,34,13,12,9,10,8,11,9,12,11,18],
 '棉朵BloomBaby · 附件02 竞品价格采集明细（2025-11-01~11-03采集，共%d条记录）'%len(recs),
 notes=['口径说明：①标价=平台页面当前标价（原币）；②折扣率=平台自动优惠/优惠券折扣合计折算比例（0~1）；③优惠券=需手动领取的优惠券面额（原币，无则为0）；④库存状态取值：有货/缺货/预售；⑤备注列为采集员原始标注，含已知数据异常（价格未加载、优惠券金额异常等），须按附件03规则处理。'])
wb.save(os.path.join(ATT,'附件02_竞品价格采集明细.xlsx'))

# ---------- 附件03 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='采集与比价规则'
hdr=['规则编号','规则名称','规则内容','适用范围']
rules=[
 ('CP-01','实付价口径','竞品实付价(原币)=标价×(1−折扣率)−优惠券金额；折扣率与优惠券均为采集时点快照，无优惠记0','全部采集记录'),
 ('CP-02','汇率折算','折算基准货币为美元USD：1 EUR=1.10 USD，1 MXN=0.058 USD，USD不变；折算结果保留2位小数（四舍五入）','全部非USD记录'),
 ('CP-03','有效性过滤','①进入直接比价的记录仅限匹配等级="同款"；"替代品"单独统计、"高端参照"仅作价格带上限参考，均不进入中位数计算；②库存状态="缺货"的记录保留并计入中位数，但须在交付物中标注"缺货价"；③标价≤0或折后实付价(原币)<0的记录判定无效，剔除出全部统计并在质量清单中注明原因','全部采集记录'),
 ('CP-04','中位数计算','每个"我方SKU×渠道"组合，取该组合下全部"同款"且有效记录的实付价USD中位数；记录数为偶数时取中间两值的算术平均；结果保留2位小数','SKU×渠道组合'),
 ('CP-05','样本下限','某SKU×渠道组合的"同款"有效记录数<3条时，该组合标注"样本不足"，不计算中位数、不输出价差率与竞争位置结论','SKU×渠道组合'),
 ('CP-06','价差率口径','价差率=(我方该渠道零售价USD−竞品中位价USD)/竞品中位价USD×100%；我方渠道零售价USD：美国站/TikTok美国站取USD标价，欧洲站取EUR标价×1.10，墨西哥站取MXN标价×0.058','样本充足组合'),
 ('CP-07','竞争位置判定','价差率>+10%判"高于市场中位"，−10%≤价差率≤+10%判"持平市场中位"，<−10%判"低于市场中位"；样本不足组合不判定','样本充足组合'),
 ('CP-08','交付物要求','交付《竞争商品价格采集与比价分析表》xlsx，含三表：①SKU×渠道比价汇总表（60行全覆盖）；②竞品明细底表（含全部原始记录与计算列）；③采集质量与异常清单（剔除记录、缺货标注、样本不足组合、价格战预警）','最终交付物'),
]
style_sheet(ws,hdr,[[a,b,c,d] for a,b,c,d in rules],[10,14,80,14],
 '棉朵BloomBaby · 附件03 采集与比价口径规则（CP-01~CP-08，本次比价唯一判定依据）',
 notes=['说明：以上规则为本次采集清洗与比价的唯一判定依据；任何未在规则中定义的口径不得自行假设。'])
wb.save(os.path.join(ATT,'附件03_采集与比价口径规则.xlsx'))

# ---------- 附件04 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='汇率与站点参数'
style_sheet(ws,['参数','取值','说明'],
 [['USD/CNY','7.10','2025-10均值锚点（品牌财务部口径）'],
  ['EUR/CNY','7.80','2025-10均值锚点'],
  ['MXN/CNY','0.41','2025-10均值锚点'],
  ['折算交叉汇率：1 EUR=','1.10 USD','由7.80/7.10≈1.099四舍五入至两位小数'],
  ['折算交叉汇率：1 MXN=','0.058 USD','由0.41/7.10≈0.0577四舍五入至三位小数'],
  ['Amazon US站点币种','USD','北美站统一美元结算'],
  ['Amazon EU（德国站）站点币种','EUR','欧洲站统一欧元结算'],
  ['TikTok Shop US站点币种','USD','北美站统一美元结算'],
  ['Mercado Libre MX站点币种','MXN','墨西哥站统一比索结算'],
  ['采集窗口','2025-11-01~2025-11-03','双11开幕前72小时采集快照']],
 [24,12,60],'棉朵BloomBaby · 附件04 汇率与站点参数',
 notes=['说明：比价折算只允许使用本表交叉汇率，不得使用其他汇率源；采集时点汇率波动<0.5%，不影响结论。'])
wb.save(os.path.join(ATT,'附件04_汇率与站点参数.xlsx'))

# ---------- 附件05 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='价格保护规则'
hdr=['规则编号','规则名称','规则内容','适用范围']
rules=[
 ('PP-01','MAP价定义','我方各站MAP价=附件01对应渠道零售价；MAP价仅作参考基准，不作为剔除依据','全部SKU×渠道'),
 ('PP-02','价格战预警','有效"同款"竞品记录实付价USD<我方该渠道零售价USD×90%时，该SKU×渠道组合标注"价格战预警"；预警仅作提示，不改变CP-04~CP-07的比价结论','SKU×渠道组合'),
 ('PP-03','保护期','价格保护期=双11（2025-11-08~11-21）与黑五（2025-11-28~12-02）；本次采集时点（11-01~11-03）处于保护期前48小时','全渠道'),
 ('PP-04','样本结构验收','①采集记录中匹配等级="同款"占比≥70%；②同款记录中有效记录占比≥95%；任一不达标须在质量清单说明原因','附件02全量记录'),
 ('PP-05','交付时效','比价分析表须于2025-11-06 18:00前提交定价委员会','最终交付物'),
]
style_sheet(ws,hdr,[[a,b,c,d] for a,b,c,d in rules],[10,16,80,14],
 '棉朵BloomBaby · 附件05 价格保护与验收标准',
 notes=['说明：价格保护规则与比价口径规则（附件03）配合使用；预警标记不改变中位数与价差率数值。'])
ws2=wb.create_sheet('验收清单')
hdr2=['验收项','标准','核对方式']
acc=[['SKU×渠道覆盖','60个组合全部输出比价结论或"样本不足"标注','比价汇总表行数=60'],
 ['有效样本率','同款且有效记录/全部记录≥85%','附件02逐条复核'],
 ['剔除记录','全部剔除记录在质量清单中注明规则编号与原因','质量清单'],
 ['中位数可复算','任一组合中位数可由附件02明细独立重算','抽查≥5组合'],
 ['交付物完整','比价分析表含三表且字段齐全','CP-08'],
 ['时效','2025-11-06 18:00前提交','提交记录']]
style_sheet(ws2,hdr2,acc,[16,60,30],'棉朵BloomBaby · 采集任务验收清单',notes=None)
wb.save(os.path.join(ATT,'附件05_价格保护与验收标准.xlsx'))

# ---------- 交付物 ----------
wb=openpyxl.Workbook()
ws=wb.active; ws.title='SKU渠道比价汇总'
hdr=['SKU编码','商品名称','类目','渠道','我方零售价USD','同款有效竞品数','竞品中位价USD','竞品最低价USD','竞品最高价USD','价差率%','竞争位置','样本判定']
data=[]
for (s,n,c,us,eu,mx,tt) in OURS:
    for cname,_,_ in CHANNELS:
        a=agg[(s,cname)]
        if a['med'] is None:
            data.append([s,n,c,cname,a['ours'],'—','—','—','—','—',a['pos'],'样本不足(同款有效%d条<3)'%a['n']])
        else:
            data.append([s,n,c,cname,a['ours'],a['n'],a['med'],a['vals'][0],a['vals'][-1],a['gap'],a['pos'],'样本充足'])
style_sheet(ws,hdr,data,[12,22,9,18,12,12,12,12,12,10,14,18],
 '棉朵BloomBaby · 竞争商品价格采集与比价分析表 · Sheet1 SKU×渠道比价汇总（基准2025-11-01）',
 notes=['口径：实付价=标价×(1−折扣率)−优惠券，按附件04汇率折算USD保留2位小数；中位数按CP-04；价差率=(我方USD−中位价)/中位价×100%；竞争位置按CP-07（±10%阈值）；我方渠道零售价USD按CP-06折算。'])

ws2=wb.create_sheet('竞品明细底表')
hdr2=['记录ID','SKU编码','竞品品牌','竞品商品名称','渠道','匹配等级','币种','标价(原币)','折扣率','优惠券(原币)','库存状态','实付价(原币)','实付价USD','计入中位数','剔除/备注原因']
data2=[]
for r in recs:
    ina = '是' if (r['level']=='同款' and r['valid']) else '否'
    reason=[]
    if not r['valid']: reason.append('CP-03③无效:'+r['reason'])
    elif r['level']!='同款': reason.append('CP-03①'+('替代品单列' if r['level']=='替代品' else '高端参照不计入'))
    if r['stock']=='缺货': reason.append('缺货价(CP-03②仍计入)')
    if r['note']: reason.append(r['note'])
    data2.append([r['rid'],r['sku'],r['brand'],r['pname'],r['ch'],r['level'],r['cur'],r['list_p'],r['disc'],r['coupon'],r['stock'],r['paid_local'],r['paid_usd'],ina,'；'.join(reason)])
style_sheet(ws2,hdr2,data2,[9,11,13,32,18,9,6,10,8,11,9,11,10,10,30],
 '棉朵BloomBaby · 竞品明细底表（全部%d条采集记录）'%len(recs),
 notes=['说明：本表为CP-04中位数计算的全部输入；"计入中位数"=匹配等级同款且有效（CP-03）；缺货记录计入但已标注；无效记录不计入任何统计。'])

ws3=wb.create_sheet('采集质量与异常清单')
hdr3=['类别','对象','明细','依据规则','处理建议']
rows3=[]
for r in recs:
    if not r['valid']:
        rows3.append(['无效记录剔除',f"{r['rid']} {r['brand']} {r['pname']}({r['ch']})",f"标价{r['list_p']}{r['cur']} 折扣{r['disc']} 优惠券{r['coupon']} → 实付{r['paid_local']}{r['cur']}",'CP-03③','已从全部统计剔除；建议采集员复核该Listing'])
low=[(k[0],k[1],v['n']) for k,v in agg.items() if v['n']<3]
for s,c,n in low:
    rows3.append(['样本不足组合',f'{s} × {c}',f'同款有效记录仅{n}条<3条','CP-05','不计算中位数与价差率；建议补采至≥3条或标注渠道观察'])
oos=[r for r in recs if r['stock']=='缺货' and r['level']=='同款' and r['valid']]
for r in oos:
    rows3.append(['缺货价标注',f"{r['rid']} {r['brand']} {r['pname']}({r['ch']})",f"实付{r['paid_usd']}USD 缺货中",'CP-03②','已计入中位数并标注；若大促期持续缺货建议下期复核'])
for key,(thr,hits) in summary['price_war'].items():
    s,c=key.split('|')
    for b,p,usd in hits:
        rows3.append(['价格战预警',f'{s} × {c}',f'{b} {p} 实付{usd}USD < 我方零售价USD×90%（阈值{thr}USD）','PP-02','仅提示不改变比价结论；建议同步至定价委员会评估应对'])
style_sheet(ws3,hdr3,rows3,[14,34,60,10,34],
 '棉朵BloomBaby · 采集质量与异常清单',
 notes=['说明：本清单覆盖全部异常类别；无效记录、样本不足、缺货标注、价格战预警四类均须逐条列示。'])

ws4=wb.create_sheet('汇总')
rows4=[['采集记录总数',len(recs),'附件02全量'],
 ['同款有效记录数',sum(1 for r in recs if r['level']=='同款' and r['valid']),'进入中位数计算'],
 ['无效剔除记录数',summary['records_excluded'],'CP-03③'],
 ['SKU×渠道组合数',summary['combos'],'15SKU×4渠道'],
 ['样本充足组合数',summary['combos_enough'],'同款有效≥3条'],
 ['样本不足组合数',summary['combos_low'].__len__(),'CP-05不判定'],
 ['价格战预警组合数',len(summary['price_war']),'PP-02'],
 ['我方低于市场中位组合数',summary['pos_low'],'价差率<-10%'],
 ['持平市场中位组合数',summary['pos_par'],'-10%≤价差率≤+10%'],
 ['高于市场中位组合数',summary['pos_high'],'价差率>+10%']]
style_sheet(ws4,['指标','数值','口径说明'],rows4,[30,14,30],'棉朵BloomBaby · 采集与比价汇总指标',notes=None)
wb.save(os.path.join(DEL,'竞争商品价格采集与比价分析表.xlsx'))
print('ALL DONE. records=',len(recs),'combos_enough=',summary['combos_enough'],'low=',len(low),'pw=',len(summary['price_war']))
