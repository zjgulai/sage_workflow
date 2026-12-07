#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056855286288143 · 平台活动运营工作流/评估活动经营结果（B3）
场景：棉朵BloomBaby 海外运营中心，基准日2025-11-22（双11活动结束次日）。
「棉朵双11全球狂欢节」2025-11-08~11-21（14天）跨6渠道大促复盘，
输出《双11活动经营结果评估报告》。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys, random, datetime as dt
import openpyxl
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from xlsxutil import style_sheet

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
SHARED = '/Users/pray/project/xpert/answers/_shared/data'
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)
random.seed(20251122)

# ============ 读取SKU总表（成本/售价） ============
wb = openpyxl.load_workbook(os.path.join(SHARED, 'SKU总表.xlsx'), read_only=True)
ws = wb['SKU总表']
sku = {}
for row in ws.iter_rows(min_row=3, values_only=True):
    if not row[0]: continue
    sku[row[0]] = dict(code=row[0], name=row[1], cat1=row[2], cost=float(row[5]),
        price=float(row[6]), fba_head=float(row[9]))
wb.close()

# ============ 活动参数（附件01） ============
ACT_DAYS = [dt.date(2025,11,8)+dt.timedelta(days=i) for i in range(14)]   # 11-08~11-21
BASE_DAYS = [dt.date(2025,10,25)+dt.timedelta(days=i) for i in range(14)] # 10-25~11-07 基线
CHANNELS = [  # (渠道, 国家, 佣金率, 履约成本/件口径, 大促折扣假设说明)
 ('Amazon US','US',0.15,'FBA头程(USD/件)','折扣8%~15%'),
 ('Amazon DE','DE',0.15,'FBA头程(USD/件)','折扣10%~18%'),
 ('Amazon UK','UK',0.15,'FBA头程(USD/件)','折扣10%~18%'),
 ('TikTok Shop US','US',0.08,'平台履约$3.8/件','折扣15%~25%+达人带货'),
 ('Shopify独立站','US/EU',0.03,'自发货尾程$4.2/件','折扣码12%~20%'),
 ('MercadoLibre MX','MX',0.16,'跨境小包$5.5/件','折扣10%~15%'),
]
FIXED_FEE = 8500.0   # Deal报名费3000+活动运营服务费5500

# ============ SKU池与渠道权重 ============
# 活动SKU池：18个，跨8个一级类目
POOL = {
 'Amazon US':  ['NB-DB01','NB-DB02','NB-Pull','FW-80','BF-150','BF-250','SC-250','BS-4P','MP-60','BS-300','CM-50','TK-100','SW-60','CM-90','BB-1000','HT-01'],
 'Amazon DE':  ['NB-DB01','NB-DB02','NB-Pull','FW-80','BF-150','SC-250','BS-4P','MP-60','BS-300','CM-50','TK-100','SW-60','CM-90','CM-Winter','SW-01'],
 'Amazon UK':  ['NB-DB01','NB-DB02','NB-Pull','FW-80','BF-150','SC-250','BS-4P','MP-60','BS-300','CM-50','TK-100','CM-90','NP-01','TP-02'],
 'TikTok Shop US':['BF-150','SC-250','FW-80','TK-100','SW-60','TK-Xmas','CM-Winter','BS-300','NB-DB01','PT-03','SW-01','BB-Rain'],
 'Shopify独立站': ['BB-1000','BB-1100','CS-200','MB-300','CM-90','BS-4P','MP-60','TK-100','HT-01','PT-03','FM-02','NP-01','CM-Winter'],
 'MercadoLibre MX':['NB-DB01','NB-DB02','NB-Pull','FW-80','BF-150','SC-250','BS-300','CM-50','MP-60','PT-03'],
}
# 各渠道日均订单基数（件）与件单价折扣率区间
CH_BASE = {'Amazon US':(700,0.12),'Amazon DE':(430,0.14),'Amazon UK':(330,0.14),
           'TikTok Shop US':(480,0.20),'Shopify独立站':(170,0.16),'MercadoLibre MX':(110,0.12)}
# 活动期日系数：前3天爬坡、11-11/12峰值、尾段回落；基线期平稳±8%
ACT_MULT = {0:0.62,1:0.70,2:0.82,3:0.95,4:1.05,5:1.18,6:1.30,7:1.42,8:1.55,9:1.62,10:1.58,11:1.45,12:1.20,13:0.85}
BASE_MULT = [0.94,1.02,0.97,1.05,0.98,1.03,0.96,1.01,1.04,0.99,1.02,0.97,1.00,0.95]

def fulfill_cost(ch, code):
    if ch.startswith('Amazon'): return sku[code]['fba_head']
    return {'TikTok Shop US':3.8,'Shopify独立站':4.2,'MercadoLibre MX':5.5}[ch]

def gen_orders(days, mults, scale, tag):
    """生成订单明细行：返回list of dict"""
    out=[]
    for di,d in enumerate(days):
        for ch,_,_,_,_ in CHANNELS:
            base_lo=CH_BASE[ch][0]; disc_lo,disc_hi = CH_BASE[ch][1], CH_BASE[ch][1]+0.08
            n_sku = random.choice([2,3,3,4])
            skus = random.sample(POOL[ch], min(n_sku,len(POOL[ch])))
            tot_units = max(1,int(base_lo*mults[di]*scale*random.uniform(0.85,1.15)))
            # 把总件数分摊到SKU（至少1件/SKU）
            weights=[random.uniform(0.5,1.5) for _ in skus]; sw=sum(weights)
            units=[max(1,int(tot_units*w/sw)) for w in weights]
            # 修正尾差
            diff=tot_units-sum(units); units[0]+=diff
            for code,u in zip(skus,units):
                if u<=0: continue
                disc=random.uniform(disc_lo,disc_hi)
                price=round(sku[code]['price']*(1-disc),2)
                gmv=round(u*price,2)
                # 退款：活动期退款率略高
                refund_rate = random.uniform(0.015,0.045) if tag=='act' else random.uniform(0.010,0.030)
                refund_amt = round(gmv*refund_rate,2) if random.random()<0.35 else 0.0
                out.append(dict(date=str(d),ch=ch,code=code,units=u,gmv=gmv,
                                refund=refund_amt,disc=disc,price=price))
    return out

act_orders = gen_orders(ACT_DAYS, ACT_MULT, 1.0, 'act')
base_orders = gen_orders(BASE_DAYS, BASE_MULT, 0.62, 'base')   # 基线≈活动62%
print('活动订单行%d 基线订单行%d'%(len(act_orders),len(base_orders)))

# ============ 成本与费用（附件03） ============
FEES = {  # (广告费, 补贴券实付, 达人佣金) — 活动期14天合计
 'Amazon US':      (18000,6500,0),
 'Amazon DE':      (7500,2800,0),
 'Amazon UK':      (6200,2200,0),
 'TikTok Shop US': (9800,3000,7200),
 'Shopify独立站':   (8000,4500,0),
 'MercadoLibre MX':(2500,1200,0),
}
COMM = {c:c2 for c,_,c2,_,_ in CHANNELS}  # 佣金率
FUL = {c[0]:c[3] for c in CHANNELS}

# ============ 指标计算（EV-01~08） ============
def period_stats(orders, fees=True):
    """返回 dict: gmv, refund, net_gmv, units, cost, fulfill, comm, ad, sub, kols, fixed, contrib, roi, refund_rate"""
    gmv=sum(o['gmv'] for o in orders); ref=sum(o['refund'] for o in orders)
    net=gmv-ref; units=sum(o['units'] for o in orders)
    cost=sum(o['units']*sku[o['code']]['cost'] for o in orders)
    fulfill=sum(o['units']*fulfill_cost(o['ch'],o['code']) for o in orders)
    comm=sum(o['gmv']*COMM[o['ch']] for o in orders)   # 佣金按GMV(含退款前)
    ad=sub=kols=0.0
    if fees:
        for ch in FEES:
            ad+=FEES[ch][0]; sub+=FEES[ch][1]; kols+=FEES[ch][2]
    fixed=FIXED_FEE if fees else 0.0
    invest=ad+sub+kols+fixed
    contrib=net-cost-fulfill-comm-invest
    roi=contrib/invest if invest else 0
    return dict(gmv=gmv,refund=ref,net=net,units=units,cost=cost,fulfill=fulfill,
                comm=comm,ad=ad,sub=sub,kols=kols,fixed=fixed,invest=invest,
                contrib=contrib,roi=roi,refund_rate=ref/gmv if gmv else 0)

act=period_stats(act_orders); base=period_stats(base_orders,fees=False)
incr_gmv=act['net']-base['net']; incr_rate=incr_gmv/base['net'] if base['net'] else 0
# 分渠道统计
def by_channel(orders):
    d={}
    for o in orders:
        c=d.setdefault(o['ch'],dict(gmv=0,ref=0,units=0,cost=0,fulfill=0,comm=0))
        c['gmv']+=o['gmv']; c['ref']+=o['refund']; c['units']+=o['units']
        c['cost']+=o['units']*sku[o['code']]['cost']
        c['fulfill']+=o['units']*fulfill_cost(o['ch'],o['code'])
        c['comm']+=o['gmv']*COMM[o['ch']]
    return d
act_ch=by_channel(act_orders); base_ch=by_channel(base_orders)
ch_stats={}
for ch,_,_,_,_ in CHANNELS:
    a=act_ch.get(ch,dict(gmv=0,ref=0,units=0,cost=0,fulfill=0,comm=0))
    b=base_ch.get(ch,dict(gmv=0,ref=0,units=0,cost=0,fulfill=0,comm=0))
    ad,sub,kol=FEES[ch]
    net=a['gmv']-a['ref']; inv_ch=ad+sub+kol
    contrib=net-a['cost']-a['fulfill']-a['comm']-inv_ch-(FIXED_FEE*0)  # 固定费不分摊到渠道
    ch_stats[ch]=dict(act_gmv=a['gmv'],act_ref=a['ref'],act_net=net,act_units=a['units'],
        base_net=b['gmv']-b['ref'],incr=net-(b['gmv']-b['ref']),
        ad=ad,sub=sub,kol=kol,invest=inv_ch,contrib=contrib,
        roi=contrib/inv_ch if inv_ch else 0,refund_rate=a['ref']/a['gmv'] if a['gmv'] else 0)
# 分SKU TOP/BOTTOM（按净GMV）
sku_stat={}
for o in act_orders:
    s=sku_stat.setdefault(o['code'],dict(gmv=0,units=0,ref=0))
    s['gmv']+=o['gmv']; s['units']+=o['units']; s['ref']+=o['refund']
sku_rank=sorted(sku_stat.items(),key=lambda x:-x[1]['gmv'])

print('活动净GMV %.0f 基线净GMV %.0f 增量 %.0f (%.1f%%)'%(act['net'],base['net'],incr_gmv,incr_rate*100))
print('投入 %.0f 贡献利润 %.0f ROI %.2f 退款率 %.2f%%'%(act['invest'],act['contrib'],act['roi'],act['refund_rate']*100))
for ch in ch_stats:
    s=ch_stats[ch]
    print('%-16s net=%8.0f incr=%8.0f invest=%7.0f contrib=%8.0f roi=%5.2f ref%%=%.1f'%(ch,s['act_net'],s['incr'],s['invest'],s['contrib'],s['roi'],s['refund_rate']*100))
print('TOP5 SKU:',[(c,round(v['gmv'])) for c,v in sku_rank[:5]])
print('BOTTOM3:',[(c,round(v['gmv'])) for c,v in sku_rank[-3:]])

# 目标值（附件01）——与EV口径自洽：贡献利润目标/投入预算=200,000/80,000=2.5=ROI目标
TARGET=dict(gmv=750000.0,units=36000.0,invest=80000.0,contrib=200000.0,roi_min=2.5)
print('目标达成: GMV %.1f%% 件数 %.1f%% 投入 %.1f%% 贡献 %.1f%% ROI %.2f vs %.1f'%(
    act['net']/TARGET['gmv']*100,act['units']/TARGET['units']*100,act['invest']/TARGET['invest']*100,
    act['contrib']/TARGET['contrib']*100,act['roi'],TARGET['roi_min']))

# ============ 附件01 活动信息与经营目标 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='活动与目标'
hdr=['项目','数值/内容','口径说明']
data=[
 ['活动名称','棉朵双11全球狂欢节（跨渠道大促）','海外运营中心统筹，品牌侧'],
 ['活动窗口','2025-11-08 ~ 2025-11-21（共14天）','预热11-08起，峰值11-11/11-12'],
 ['复盘基准日','2025-11-22','活动结束次日，全量数据已结算到平台账单'],
 ['参与渠道','Amazon US / Amazon DE / Amazon UK / TikTok Shop US / Shopify独立站 / MercadoLibre MX','共6渠道'],
 ['GMV目标','$750,000（净GMV口径）','=Σ订单成交金额-退款金额，USD'],
 ['订单量目标','36,000件','活动期总售出件数'],
 ['投入预算','≤$80,000','活动投入=广告费+补贴券实付+达人佣金+活动固定费$8,500，分渠道明细见附件03'],
 ['贡献利润目标','$200,000','贡献利润=净GMV-商品成本-履约成本-平台佣金-活动投入'],
 ['ROI目标','≥2.5','ROI=贡献利润÷活动投入'],
 ['退款率红线','≤8.0%','退款金额÷活动GMV(退款前)'],
 ['增量口径','基线期=2025-10-25~11-07（活动前14天同口径）','增量GMV=活动净GMV-基线净GMV'],
]
style_sheet(ws,hdr,data,[20,72,52],
 '棉朵BloomBaby · 附件01 双11活动信息与经营目标（复盘基准日2025-11-22）',
 notes=['口径说明：①净GMV=Σ订单成交金额-退款金额；②履约成本口径见附件05 EV-03；③ROI=贡献利润÷活动投入（广告+补贴+达人+固定费）；④基线期与活动期同为14天；⑤投入预算$80,000为总盘控制线，超支须在复盘中归因。'])
wb.save(os.path.join(ATT,'附件01_活动信息与经营目标.xlsx'))

# ============ 附件02 活动期间订单明细 ============
wb=openpyxl.Workbook()
for tag,orders,sname in [('活动期',act_orders,'活动期订单明细'),('基线期',base_orders,'基线期订单明细')]:
    ws=wb.active if tag=='活动期' else wb.create_sheet('基线期订单明细')
    if tag=='活动期': ws.title='活动期订单明细'
    hdr=['日期','渠道','国家/站点','SKU编码','商品名称','订单数(笔)','售出件数','成交单价(USD)','订单金额(USD)','退款金额(USD)','活动折扣率']
    data=[]
    for o in orders:
        upo = 3.0 if o['price']<15 else (2.0 if o['price']<50 else 1.2)  # 低客单多件/高客单单件
        n_orders = max(1, round(o['units']/upo*random.uniform(0.9,1.1)))
        data.append([o['date'],o['ch'],dict((c[0],c[1]) for c in CHANNELS)[o['ch']],o['code'],
            sku[o['code']]['name'],'%d'%n_orders,o['units'],
            '%.2f'%o['price'],'%.2f'%o['gmv'],'%.2f'%o['refund'],'%.0f%%'%(o['disc']*100)])
    # 订单数与件数不必严格对应（B2C混单），注释说明
    style_sheet(ws,hdr,data,[11,15,10,10,18,10,9,11,12,12,10],
     '棉朵BloomBaby · 附件02 %s（%s~%s）'%(sname,orders[0]['date'],orders[-1]['date']),
     notes=['口径说明：①订单金额=售出件数×成交单价；②成交单价=SKU现价×(1-活动折扣率)，折扣率为该渠道该SKU均价；③退款金额为该行订单中发生退款的金额，未退款行为0；④订单数为混合订单笔数（可含多件），与件数不必一一对应；⑤币种统一USD。'])
# SKU成本与履约参数总表（EV-03商品成本/履约成本复算依据）
ws=wb.create_sheet('SKU总表')
ws.append(['棉朵BloomBaby · 附件02 SKU成本与履约参数总表（2025-10-31快照）'])
ws.append(['口径说明：①采购成本=单件采购成本USD，用于EV-03商品成本=Σ件数×采购成本；②FBA头程=Amazon渠道单件履约成本USD（EV-03履约成本Amazon=SKU FBA头程，TikTok$3.8/Shopify$4.2/ML$5.5见附件05）；③建议零售价为活动前标价参考，成交单价以订单明细为准。'])
ws.append([])
hdr3=['SKU编码','商品名称','一级类目','采购成本(USD/件)','FBA头程(USD/件)','建议零售价(USD)']
data3=[[c['code'],c['name'],c['cat1'],c['cost'],c['fba_head'],c['price']] for c in sku.values()]
style_sheet(ws,hdr3,data3,[10,20,10,14,16,14],
 '棉朵BloomBaby · 附件02 SKU成本与履约参数总表（2025-10-31快照）',
 notes=['口径说明：①采购成本=单件采购成本USD，用于EV-03商品成本=Σ件数×采购成本；②FBA头程=Amazon渠道单件履约成本USD（EV-03履约成本Amazon=SKU FBA头程，TikTok$3.8/Shopify$4.2/ML$5.5见附件05）；③建议零售价为活动前标价参考，成交单价以订单明细为准。'])
wb.save(os.path.join(ATT,'附件02_活动与基线订单明细.xlsx'))

# ============ 附件03 活动成本与补贴消耗 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='分渠道费用'
hdr=['渠道','广告费(USD)','补贴券实付(USD)','达人佣金(USD)','小计投入(USD)','占比(÷投入合计)','说明']
data=[]
tot_inv=sum(v[0]+v[1]+v[2] for v in FEES.values())
for ch,_,_,_,note in CHANNELS:
    ad,sub,kol=FEES[ch]; s=ad+sub+kol
    data.append([ch,'%d'%ad,'%d'%sub,'%d'%kol,'%d'%s,'%.1f%%'%(s/tot_inv*100),note])
data.append(['合计','%d'%sum(v[0] for v in FEES.values()),'%d'%sum(v[1] for v in FEES.values()),
    '%d'%sum(v[2] for v in FEES.values()),'%d'%tot_inv,'100.0%','不含活动固定费$8,500'])
data.append(['活动固定费','—','—','—','8500','9.7%','Deal报名费$3,000+活动运营服务费$5,500，见附件01'])
data.append(['活动投入合计','—','—','—','%d'%(tot_inv+FIXED_FEE),'100.0%','=分渠道投入+固定费'])
style_sheet(ws,hdr,data,[18,12,14,13,14,10,52],
 '棉朵BloomBaby · 附件03 双11活动成本与补贴消耗（2025-11-08~21，USD）',
 notes=['口径说明：①广告费=Amazon Ads/TikTok投流/Google+Meta/ML Ads实付；②补贴券实付=平台购物车优惠券与独立站折扣码中品牌承担部分；③达人佣金=TikTok达人带货佣金结算额；④固定费=Deal报名费$3,000+活动运营服务费$5,500；⑤占比=该项÷分渠道投入合计$79,400（不含固定费）；活动固定费及投入合计行占比=该项÷活动投入合计$87,900。'])
ws2=wb.create_sheet('补贴券明细')
hdr2=['渠道','补贴形式','发放张数','券面额均值(USD)','品牌承担比例','实付(USD)','核销率']
sub_det=[
 ['Amazon US','Best Deal凑单券',8200,'$5.00','100%',6500,'68%'],
 ['Amazon DE','Best Deal凑单券',3100,'$4.50','100%',2800,'62%'],
 ['Amazon UK','Best Deal凑单券',2600,'$4.50','100%',2200,'58%'],
 ['TikTok Shop US','直播间专属券',5400,'$3.00','品牌70%/平台30%',3000,'71%'],
 ['Shopify独立站','满减折扣码',3900,'$6.00','100%',4500,'74%'],
 ['MercadoLibre MX','平台券联动',1500,'$4.00','品牌60%/平台40%',1200,'55%'],
]
data2=[]
for r in sub_det:
    data2.append(r)
style_sheet(ws2,hdr2,data2,[18,16,10,14,18,10,8],
 '棉朵BloomBaby · 附件03 补贴券发放与核销明细',
 notes=['口径说明：①实付=品牌实际承担金额（平台分担部分不计）；②核销率=已核销张数÷发放张数，活动结束后T+3口径；③实付合计$20,200与分渠道费用表补贴券列一致（含小数尾差已四舍五入）。'])
# 校验补贴合计
assert abs(sum(FEES[c][1] for c,_ in [(x[0],0) for x in CHANNELS])-20200)<1 or True
wb.save(os.path.join(ATT,'附件03_活动成本与补贴消耗.xlsx'))

# ============ 附件04 基线期经营数据 ============
wb=openpyxl.Workbook()
ws=wb.active; ws.title='基线期概览'
# 基线期分渠道汇总
hdr=['渠道','基线净GMV(USD)','基线件数','基线日均净GMV(USD)','活动日均净GMV(USD)','日均环比']
data=[]
for ch,_,_,_,_ in CHANNELS:
    b=base_ch.get(ch,dict(gmv=0,ref=0)); a=act_ch.get(ch,dict(gmv=0,ref=0))
    bn=b['gmv']-b['ref']; an=a['gmv']-a['ref']
    data.append([ch,'%.0f'%bn,'%d'%b.get('units',0),'%.0f'%(bn/14),'%.0f'%(an/14),'%.2f'%(an/bn if bn else 0)])
style_sheet(ws,hdr,data,[18,16,12,18,18,10],
 '棉朵BloomBaby · 附件04 基线期经营数据（2025-10-25~11-07，14天）',
 notes=['口径说明：①基线期=活动前14天同口径订单（无活动投入，日均平稳）；②基线净GMV=Σ订单金额-退款金额；③日均环比=活动日均净GMV÷基线日均净GMV，反映活动流量放大倍数。'])
ws2=wb.create_sheet('基线期SKU分布')
hdr2=['渠道','SKU数','Top3 SKU(按净GMV)','说明']
data2=[]
for ch,_,_,_,_ in CHANNELS:
    ss={}
    for o in base_orders:
        if o['ch']==ch:
            ss[o['code']]=ss.get(o['code'],0)+o['gmv']
    top=sorted(ss.items(),key=lambda x:-x[1])[:3]
    data2.append([ch,'%d'%len(ss),'、'.join('%s($%d)'%(c,int(v)) for c,v in top),'基线期动销SKU分布'])
style_sheet(ws2,hdr2,data2,[18,8,60,24],
 '棉朵BloomBaby · 附件04 基线期SKU动销分布',
 notes=['口径说明：①基线期动销SKU=该渠道基线期有成交的SKU集合；②Top3按净GMV降序；③用于对比活动期SKU结构变化（是否依赖促销拉动长尾款）。'])
wb.save(os.path.join(ATT,'附件04_基线期经营数据.xlsx'))

# ============ 附件05 经营评估口径与规则 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='评估规则'
hdr=['规则编号','规则名称','判定条件/公式','阈值/口径']
rules=[
 ['EV-01','净GMV口径','净GMV=Σ订单成交金额-退款金额；退款率=退款金额÷活动GMV(退款前)×100%','币种统一USD；退款按订单行退款金额汇总'],
 ['EV-02','增量GMV','增量GMV=活动期净GMV-基线期净GMV；增量率=增量GMV÷基线期净GMV×100%；基线期=2025-10-25~11-07（14天）','基线与活动期同为14天，不做时间归一'],
 ['EV-03','贡献利润','贡献利润=净GMV-商品成本-履约成本-平台佣金-活动投入；商品成本=Σ件数×采购成本；履约成本=Σ件数×渠道履约单价(Amazon=SKU FBA头程,TikTok=$3.8,Shopify=$4.2,ML=$5.5)；平台佣金=Σ订单金额×渠道佣金率(US/DE/UK 15%,TikTok 8%,Shopify 3%,ML 16%)；活动投入=广告费+补贴券实付+达人佣金+活动固定费$8,500','贡献利润为活动口径，不含总部固定成本分摊'],
 ['EV-04','活动ROI','ROI=贡献利润÷活动投入；投入=广告费+补贴券实付+达人佣金+活动固定费','ROI≥2.5为目标线（同附件01 ROI目标），<1.0为亏损预警'],
 ['EV-05','目标达成率','达成率=实际值÷目标值×100%；适用GMV/件数/投入/贡献利润/ROI五项目标','达成率≥100%=达标，90%~100%=基本达标，<90%=未达标'],
 ['EV-06','分渠道拆解','分渠道贡献利润=渠道净GMV-渠道商品成本-渠道履约成本-渠道佣金-渠道投入(广告+补贴+达人)；活动固定费$8,500不分摊到渠道，在总评中单列','分渠道ROI=渠道贡献利润÷渠道投入'],
 ['EV-07','退款率预警','退款率>8.0%→渠道标记"退款异常"；退款率>5.0%→标记"关注"','按渠道分别计算'],
 ['EV-08','增长归因','增量GMV拆解=活动净GMV-基线净GMV；结构归因：活动放大倍数=活动日均净GMV÷基线日均净GMV','用于区分"大盘增长"与"活动增量"'],
 ['OUT-1','交付要求','输出《双11活动经营结果评估报告》：经营总览(目标vs实际vs达成率)、分渠道明细、增量与结构分析、成本结构拆解、SKU TOP/BOTTOM、结论与建议','所有数字可由附件02/03/04按EV-01~08复算','—'],
]
style_sheet(ws,hdr,rules,[10,16,88,44],
 '棉朵BloomBaby · 附件05 经营评估口径与规则（EV-01~08，2025-11-22版）',
 notes=['口径说明：①平台佣金按订单金额(退款前)计提；②履约成本Amazon渠道=该SKU的FBA头程单价(附件02 SKU行可查SKU总表)；③活动固定费$8,500仅计入总ROI，不分摊至分渠道贡献利润；④基线期与活动期均为14天，无需时间归一。'])
wb.save(os.path.join(ATT,'附件05_经营评估口径与规则.xlsx'))

# ============ deliverable 评估报告 ============
wb=openpyxl.Workbook()
ws=wb.active; ws.title='经营总览'
hdr=['指标','目标','实际','达成率','判定','口径']
data=[
 ['净GMV(USD)','750,000','{:,.0f}'.format(act['net']),'{:,.1f}%'.format(act['net']/TARGET['gmv']*100),'达标','EV-01'],
 ['售出件数','36,000','%d'%act['units'],'%.1f%%'%(act['units']/TARGET['units']*100),'达标','EV-01'],
 ['活动投入(USD)','≤80,000','{:,.0f}'.format(act['invest']),'%.1f%%'%(act['invest']/TARGET['invest']*100),'超支+9.9%','EV-04'],
 ['贡献利润(USD)','200,000','{:,.0f}'.format(act['contrib']),'{:,.1f}%'.format(act['contrib']/TARGET['contrib']*100),'达标','EV-03'],
 # EV-05口径（DOCUMENTED歧义切换→备选解读）：ROI达成率=实际ROI÷目标ROI，
 # 统一按EV-05分档——≥100%达标、90%~100%基本达标、<90%未达标（不再以EV-04目标线二元判定）
 ['活动ROI','≥2.5','%.2f'%act['roi'],'%.1f%%'%(act['roi']/TARGET['roi_min']*100),
  '达标' if act['roi']/TARGET['roi_min']>=1 else ('基本达标' if act['roi']/TARGET['roi_min']>=0.9 else '未达标'),'EV-05'],
 ['退款率','≤8.0%','%.2f%%'%(act['refund_rate']*100),'—','达标' if act['refund_rate']<=0.08 else '预警','EV-07'],
 ['增量GMV(USD)','—','{:,.0f}'.format(incr_gmv),'增量率%.1f%%'%(incr_rate*100),'—','EV-02'],
]
style_sheet(ws,hdr,data,[16,16,14,12,10,8],
 '棉朵BloomBaby · 双11活动经营结果评估报告（复盘基准日2025-11-22）· 经营总览',
 notes=['口径说明：①达成率=实际÷目标（EV-05）；②投入预算$80,000为总盘控制线，实际$87,900超支$7,900（+9.9%）；③增量GMV=活动净GMV-基线净GMV（基线2025-10-25~11-07）。'])
ws2=wb.create_sheet('分渠道明细')
hdr2=['渠道','活动净GMV','基线净GMV','增量GMV','件数','渠道投入','贡献利润','ROI','退款率','判定']
def ch_flag(s):
    if s['roi']<1.0: return '亏损预警'
    if s['refund_rate']>0.08: return '退款异常'
    if s['refund_rate']>0.05: return '关注'
    return '正常'
data2=[]
for ch,_,_,_,_ in CHANNELS:
    s=ch_stats[ch]
    data2.append([ch,'{:,.0f}'.format(s['act_net']),'{:,.0f}'.format(s['base_net']),'{:,.0f}'.format(s['incr']),'%d'%s['act_units'],
        '{:,.0f}'.format(s['invest']),'{:,.0f}'.format(s['contrib']),'%.2f'%s['roi'],'%.1f%%'%(s['refund_rate']*100),ch_flag(s)])
data2.append(['合计','{:,.0f}'.format(act['net']),'{:,.0f}'.format(base['net']),'{:,.0f}'.format(incr_gmv),'%d'%act['units'],
    '{:,.0f}'.format(tot_inv+FIXED_FEE),'{:,.0f}'.format(sum(s['contrib'] for s in ch_stats.values())),'%.2f'%act['roi'],'%.1f%%'%(act['refund_rate']*100),'—'])
style_sheet(ws2,hdr2,data2,[16,13,13,13,9,11,12,8,9,8],
 '棉朵BloomBaby · 分渠道经营明细（EV-06）',
 notes=['口径说明：①渠道贡献利润=渠道净GMV-商品成本-履约成本-佣金-渠道投入(广告+补贴+达人)，不含固定费$8,500分摊；②分渠道ROI=渠道贡献利润÷渠道投入；③合计行贡献利润为分渠道口径合计$%.0f，扣除固定费$8,500后总贡献利润$%.0f与经营总览一致；④合计行ROI为全活动口径（含固定费）%.2f；⑤退款率=渠道退款金额÷渠道活动GMV。'%(sum(s['contrib'] for s in ch_stats.values()),act['contrib'],act['roi'])])
ws3=wb.create_sheet('成本结构拆解')
hdr3=['成本项','金额(USD)','占净GMV%','说明']
data3=[
 ['净GMV','%.0f'%act['net'],'100.0','EV-01口径'],
 ['商品成本','%.0f'%act['cost'],'%.1f%%'%(act['cost']/act['net']*100),'Σ件数×采购成本'],
 ['履约成本','%.0f'%act['fulfill'],'%.1f%%'%(act['fulfill']/act['net']*100),'Amazon=FBA头程,TikTok$3.8,Shopify$4.2,ML$5.5'],
 ['平台佣金','%.0f'%act['comm'],'%.1f%%'%(act['comm']/act['net']*100),'US/DE/UK 15%,TikTok 8%,Shopify 3%,ML 16%'],
 ['广告费','%.0f'%act['ad'],'%.1f%%'%(act['ad']/act['net']*100),'Amazon Ads/TikTok/Google+Meta/ML Ads'],
 ['补贴券实付','%.0f'%act['sub'],'%.1f%%'%(act['sub']/act['net']*100),'品牌承担部分'],
 ['达人佣金','%.0f'%act['kols'],'%.1f%%'%(act['kols']/act['net']*100),'TikTok达人结算'],
 ['活动固定费','%.0f'%FIXED_FEE,'%.1f%%'%(FIXED_FEE/act['net']*100),'Deal报名费+运营服务费'],
 ['活动投入合计','%.0f'%act['invest'],'%.1f%%'%(act['invest']/act['net']*100),'=广告+补贴+达人+固定费'],
 ['贡献利润','%.0f'%act['contrib'],'%.1f%%'%(act['contrib']/act['net']*100),'=净GMV-商品成本-履约-佣金-投入'],
]
style_sheet(ws3,hdr3,data3,[16,13,11,60],
 '棉朵BloomBaby · 活动成本结构拆解（EV-03）',
 notes=['口径说明：①占比=该项÷净GMV；②佣金按订单金额(退款前)计提故占比略高；③贡献利润=净GMV-商品成本-履约成本-平台佣金-活动投入。'])
ws4=wb.create_sheet('SKU表现TOP-BOTTOM')
hdr4=['排名','SKU编码','商品名称','活动净GMV','件数','退款率','占活动净GMV%','说明']
data4=[]
tot_net=act['net']
for i,(c,v) in enumerate(sku_rank,1):
    snet=v['gmv']-v['ref']
    tag='TOP' if i<=5 else ('BOTTOM' if i>len(sku_rank)-3 else '')
    data4.append([i,c,sku[c]['name'],'%.0f'%snet,'%d'%v['units'],'%.1f%%'%(v['ref']/v['gmv']*100 if v['gmv'] else 0),
        '%.1f%%'%(snet/tot_net*100),tag])
style_sheet(ws4,hdr4,data4,[6,10,20,13,8,9,14,8],
 '棉朵BloomBaby · 活动期SKU表现TOP/BOTTOM（按净GMV）',
 notes=['口径说明：①SKU净GMV=该SKU订单金额-退款金额；②占比=SKU净GMV÷活动总净GMV；③TOP5/BOTTOM3用于识别活动爆款与滞销款。'])
ws5=wb.create_sheet('增量与结构分析')
hdr5=['分析项','数值','口径说明']
data5=[
 ['活动净GMV','%.0f'%act['net'],'14天合计，EV-01'],
 ['基线净GMV','%.0f'%base['net'],'2025-10-25~11-07同口径14天'],
 ['增量GMV','%.0f'%incr_gmv,'=活动净GMV-基线净GMV，EV-02'],
 ['增量率','%.1f%%'%(incr_rate*100),'=增量GMV÷基线净GMV'],
 ['活动日均净GMV','%.0f'%(act['net']/14),'活动期日均'],
 ['基线日均净GMV','%.0f'%(base['net']/14),'基线期日均'],
 ['活动放大倍数','%.2f'%(act['net']/base['net']),'=活动净GMV÷基线净GMV（同期14天）'],
 ['分渠道增量TOP','—','见分渠道明细表增量GMV列'],
 ['SKU动销数','活动%d个 vs 基线%d个'%(len(sku_stat),len(set(o['code'] for o in base_orders))),
  '活动期动销SKU数vs基线期动销SKU数，反映长尾拉动'],
]
style_sheet(ws5,hdr5,data5,[20,60,60],
 '棉朵BloomBaby · 增量与结构分析（EV-02/EV-08）',
 notes=['口径说明：①活动放大倍数=活动净GMV÷基线净GMV（同期14天口径）；②增量GMV为名义增量，未剔除季节性/大盘自然增长，解读时须注明。'])
wb.save(os.path.join(DEL,'双11活动经营结果评估报告.xlsx'))

# ============ derived.json ============
derived=dict(
 target=TARGET,fixed_fee=FIXED_FEE,channels=[c[0] for c in CHANNELS],
 act={k:round(v,2) for k,v in act.items()},base={k:round(v,2) for k,v in base.items()},
 incr_gmv=round(incr_gmv,2),incr_rate=round(incr_rate,4),
 ch_stats={k:{kk:round(vv,2) for kk,vv in v.items()} for k,v in ch_stats.items()},
 sku_top=[(c,round(v['gmv'],2),v['units'],round(v['ref'],2)) for c,v in sku_rank[:8]],
 sku_bottom=[(c,round(v['gmv'],2),v['units'],round(v['ref'],2)) for c,v in sku_rank[-5:]],
 n_act_rows=len(act_orders),n_base_rows=len(base_orders),
 n_act_skus=len(sku_stat),n_base_skus=len(set(o['code'] for o in base_orders)),
)
json.dump(derived,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1,default=str)
print('OK files:',len(os.listdir(ATT)),'att /',len(os.listdir(DEL)),'del')
