#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057642872246059 · 指标体系与经营看板工作流/梳理经营指标血缘
场景：棉朵BloomBaby 经营分析部指标治理专员，黑五备货会前完成《库存周转指标血缘与口径对账报告》。
两套系统口径：
  BI-INV v2.1（BI经营看板）：周转天数 = 期末全量库存 ÷ Q3日均销量(附件01，÷92天)
    全量库存 = 4仓可售+呆滞+残次 + 在途(采购) + 退货在途
  SC-INV v1.8（供应链补货工作台）：可售周转天数 = 期末可售库存 ÷ WMS日均销量(附件02周均销量÷7)
    可售库存 = 4仓库存合计 − 库龄>180天呆滞 − 残次/冻结；不含在途与退货在途
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
上游事实源：tmp/wave86_master/orders.xlsx（Q3订单）、sku_master.xlsx（27 SKU）
"""
import json, os, sys, collections, math
sys.path.insert(0, '/Users/pray/project/xpert/tmp/wave35')
import wave35_common as W

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

MASTER = '/Users/pray/project/xpert/tmp/wave86_master'
import openpyxl
Q3_DAYS = 92  # 2025-08-01~10-31

# ============ 1) Q3销量汇总（附件01数据源：wave86_master orders.xlsx） ============
wb = openpyxl.load_workbook(os.path.join(MASTER,'orders.xlsx'), read_only=True)
ws = wb['订单明细']
rows = list(ws.iter_rows(values_only=True))
hdr_i = [i for i,r in enumerate(rows) if r[0]=='订单号'][0]
orders = rows[hdr_i+1:]
wb.close()
CHS = ['Amazon US','Amazon DE','Amazon UK','Shopify US','Shopify EU','TikTok Shop US','MercadoLibre MX']
MONTHS = ['2025-08','2025-09','2025-10']
# 销量口径：订单状态=已支付（含后续退款；退款件在退货在途库存体现）
sales_cm = collections.Counter()   # (sku, ch, month) -> qty
sales_sku = collections.Counter()
refund_units = collections.Counter()  # Q3退款件数（退货在途校准用）
for r in orders:
    if r[12] != '已支付': continue
    sku, ch, m = r[6], r[2], str(r[1])[:7]
    sales_cm[(sku,ch,m)] += r[7]
    sales_sku[sku] += r[7]
    if r[13] == 1: refund_units[sku] += r[7]

# SKU 主数据（生命周期，用于定库存策略）
wb = openpyxl.load_workbook(os.path.join(MASTER,'sku_master.xlsx'))
ws = wb.active
sku_info = {}
for r in ws.iter_rows(min_row=5, values_only=True):
    if r[0]:
        sku_info[r[0]] = dict(name=r[1], cat1=r[2], cat2=r[3], life=r[4], cost=r[5], price=r[6])
wb.close()
SKUS = list(sku_info.keys())
assert len(SKUS) == 27

# ============ 2) 库存库龄明细生成（附件02数据源） ============
# 目标：可售库存件数 ≈ 日均销量 × 可售周转天数(DOS)，按生命周期分层
# DOS目标：成熟期畅销40-70天；成长期50-90天；季节性/长尾80-160天（含呆滞）
import random
rng = random.Random(7705057642872246059)
LIFE_DOS = {'成熟期': (45,75), '成长期': (55,95), '季节性': (85,150), '清仓': (120,220)}
# 分仓权重（渠道适配）：杭州仓=中心仓+全渠道；FBA美西=美区；FBA欧洲=欧区；墨西哥=拉美
WH = ['杭州仓','FBA美西','FBA欧洲','墨西哥海外仓']
WH_W = {
 '杭州仓':     {'Amazon US':.10,'Amazon DE':.05,'Amazon UK':.05,'Shopify US':.12,'Shopify EU':.10,'TikTok Shop US':.10,'MercadoLibre MX':.05},
 'FBA美西':    {'Amazon US':.55,'Amazon DE':.03,'Amazon UK':.03,'Shopify US':.25,'Shopify EU':.02,'TikTok Shop US':.30,'MercadoLibre MX':.0},
 'FBA欧洲':    {'Amazon US':.05,'Amazon DE':.55,'Amazon UK':.45,'Shopify US':.03,'Shopify EU':.45,'TikTok Shop US':.02,'MercadoLibre MX':.0},
 '墨西哥海外仓':{'Amazon US':0,'Amazon DE':0,'Amazon UK':0,'Shopify US':0,'Shopify EU':0,'TikTok Shop US':0,'MercadoLibre MX':.95},
}
# 仓权重按SKU的渠道销量占比加权
wh_share = {}
for sku in SKUS:
    tot = sum(sales_cm.get((sku,c,m),0) for c in CHS for m in MONTHS) or 1
    shares = {}
    for wh in WH:
        s = sum(sales_cm.get((sku,c,m),0)*WH_W[wh].get(c,0) for c in CHS for m in MONTHS)/tot
        shares[wh] = max(s, 0.02)
    st = sum(shares.values()); shares = {k: v/st for k,v in shares.items()}
    wh_share[sku] = shares

# 库龄桶权重（可售部分，合计1）：0-30/31-60/61-90/91-180
def age_split(rng):
    a = rng.uniform(0.42,0.62); b = rng.uniform(0.16,0.26); c = rng.uniform(0.08,0.15)
    d = 1-a-b-c
    return [a,b,c,d]

inv = {}   # sku -> dict(wh->{b1..b5}, transit, ret_transit, scrap, wms_wk)
notes = {}
for sku in SKUS:
    life = sku_info[sku]['life']
    daily = sales_sku[sku]/Q3_DAYS
    lo,hi = LIFE_DOS.get(life,(60,120))
    dos_sell = rng.uniform(lo,hi)          # 可售目标周转天数
    sellable = max(8, round(daily*dos_sell))
    # 呆滞（>180）= 可售的 6%~22%，季节性SKU取高值
    dead_pct = rng.uniform(0.06,0.14) if life!='季节性' else rng.uniform(0.15,0.26)
    dead = round(sellable*dead_pct)
    scrap = round(sellable*rng.uniform(0.0,0.03))
    transit = round(sellable*rng.uniform(0.12,0.38))
    # 退货在途≈Q3退款件数（部分已回库，取80%~100%）
    ret_tr = max(0, round(refund_units.get(sku,0)*rng.uniform(0.8,1.0)))
    # 分仓：可售+呆滞按仓权重分配；桶内再按龄桶分
    wh_tot = {}
    for wh in WH:
        share = wh_share[sku][wh]
        onhand = round((sellable+dead)*share)
        sp = age_split(rng)
        b = [round(onhand*x) for x in sp[:4]]
        # 修正：桶合计=onhand，差额并入0-30桶
        diff = onhand - sum(b)
        b[0]+=diff
        b5 = onhand - sum(b[:4])           # >180桶由差额决定？不行——呆滞要单独
        wh_tot[wh] = b
    # 重新设计：每仓 5 桶 = 4个可售龄桶 + >180呆滞桶，呆滞按仓分配
    inv[sku] = {'wh':{}, 'transit':transit, 'ret_transit':ret_tr, 'scrap':scrap, 'daily':daily,
                'sellable':sellable, 'dead':dead}
    dead_wh = {}
    acc=0
    for wh in WH:
        if wh==WH[-1]: d=dead-acc
        else:
            d=round(dead*wh_share[sku][wh]); acc+=d
        dead_wh[wh]=d
    for wh in WH:
        onhand_sell = round(sellable*wh_share[sku][wh])
        sp = age_split(rng)
        b=[round(onhand_sell*x) for x in sp]
        b[0]+= onhand_sell-sum(b)
        inv[sku]['wh'][wh]={'b':b,'dead':dead_wh[wh]}
    # WMS周均销量：近13周滚动 ≈ Q3日均×7 ±8% 噪声
    inv[sku]['wms_wk'] = round(daily*7*rng.uniform(0.92,1.08),1)

# ============ 3) 注入数据缺陷 ============
# DEF-1：TK-Xmas × FBA欧洲 分桶合计≠仓小计（小计列录入差9件；明细分桶为事实源）
DEF1 = ('TK-Xmas','FBA欧洲',9)
sku,wh,diff = DEF1
b = inv[sku]['wh'][wh]['b']
# 小计列 = 分桶合计 − 9（模拟汇总列录入错误；分桶本身保持）
inv[sku]['wh'][wh]['subtotal_err'] = -diff
# DEF-2：MP-60 在途(采购)中含退货在途重复登记6件（Q3退款件7，退货在途列已含，采购在途重复计）
DEF2 = ('MP-60',6)
inv['MP-60']['transit_dup_note'] = DEF2[1]

# ============ 4) 计算两套口径（全部SKU） ============
def sku_nums(sku):
    """返回 dict: 各口径分子/分母/天数"""
    d = inv[sku]
    # 4仓合计（分桶为准；DEF-1仓小计错误不影响——我们以分桶合计为库存事实）
    wh_sum = sum(sum(v['b']) + v['dead'] for v in d['wh'].values())
    dead_tot = sum(v['dead'] for v in d['wh'].values())
    sellable_wh = wh_sum - dead_tot
    scrap = d['scrap']
    # 在途(采购)按原样取数：MP-60的在途列已含6件退货重复登记（缺陷在数值内，不另加）
    transit = d['transit']
    ret_tr = d['ret_transit']
    # BI全量 = 4仓全部(可售+呆滞) + 残次 + 在途(含重复) + 退货在途
    bi_num = wh_sum + scrap + transit + ret_tr
    # SC可售 = 分仓库龄明细0~180天龄桶合计 = wh_sum−呆滞；残次/在途/退货在途均不计可售
    sc_num = sellable_wh
    q3_daily = d['daily']
    wms_daily = d['wms_wk']/7
    return dict(wh_sum=wh_sum, dead=dead_tot, sellable_wh=sellable_wh, scrap=scrap,
                transit=transit, ret_tr=ret_tr, bi_num=bi_num, sc_num=sc_num,
                q3_daily=q3_daily, wms_daily=wms_daily,
                bi_days=bi_num/q3_daily if q3_daily>0 else None,
                sc_days=sc_num/wms_daily if wms_daily>0 else None)

nums = {s: sku_nums(s) for s in SKUS}
# 全公司加权
tot = lambda k: sum(nums[s][k] for s in SKUS)
BI_DAYS = tot('bi_num')/tot('q3_daily')
# SC分母用WMS日均：加权口径 = ΣSC分子 / ΣWMS日均
SC_DAYS = tot('sc_num')/tot('wms_daily')
# 中间步：SC分子换BI分子保SC分母
X1 = tot('bi_num')/tot('wms_daily')
D_NUM = X1 - SC_DAYS      # 分子效应（在途+退货在途+呆滞+残次，按SC分母折算）
D_DEN = BI_DAYS - X1      # 分母效应（Q3日均 vs WMS周均）
# 分子差分解（件数）
NUM_DIFF = tot('bi_num')-tot('sc_num')
COMP = {'在途(采购)':tot('transit'),'退货在途':tot('ret_tr'),'呆滞(>180天)':tot('dead'),'残次/冻结':tot('scrap')}
# 注意：transit含MP-60重复6件——BI分子虚增6；SC不受影响（都不计可售）。
# 分子效应按"修正口径"分解时在途应扣重复；两种都列出。
# COMP_clean：在途净额扣除MP-60重复登记6件（缺陷影响）
DUP_QTY = inv['MP-60'].get('transit_dup_note',0)
COMP_clean = dict(COMP); COMP_clean['在途(采购)'] = COMP['在途(采购)']-DUP_QTY
print('BI_DAYS=%.2f SC_DAYS=%.2f D_NUM=%.2f D_DEN=%.2f NUM_DIFF=%d'%(BI_DAYS,SC_DAYS,D_NUM,D_DEN,NUM_DIFF))
print('COMP',COMP)
print('COMP_clean',COMP_clean)
for s in ['TK-Xmas','MP-60','NB-DB01','BB-1000','CM-Winter']:
    n=nums[s]; print(s, {k:(round(v,2) if isinstance(v,float) else v) for k,v in n.items()})

# ============ 5) 写附件 ============
# ---- 附件01 Q3销量汇总 ----
wb=openpyxl.Workbook(); ws=wb.active; ws.title='SKU×渠道×月销量'
hdr=['SKU编码','商品名称','一级类目','渠道','2025-08件数','2025-09件数','2025-10件数','Q3合计件数','Q3日均件数(÷92)']
data=[]
for sku in SKUS:
    for ch in CHS:
        ms=[sales_cm.get((sku,ch,m),0) for m in MONTHS]
        q3=sum(ms)
        data.append([sku, sku_info[sku]['name'], sku_info[sku]['cat1'], ch]+ms+[q3, round(q3/Q3_DAYS,4)])
W.style_sheet(ws,hdr,data,[10,20,10,16,12,12,12,12,14],
 '棉朵BloomBaby · 附件01 Q3销量汇总（2025-08-01~10-31，按SKU×渠道×月）',
 notes=['口径说明：①数据源=订单中台Q3订单明细，订单状态=已支付（含后续退款；退款件在退货在途库存体现，不在销量中扣减）；②"Q3日均件数"=Q3合计÷92天，为BI看板周转天数分母；③已取消/待支付订单不计入；④SKU编码与SKU主数据一致。'])
ws2=wb.create_sheet('SKU汇总')
data2=[]
for sku in SKUS:
    q3=sales_sku[sku]
    data2.append([sku, sku_info[sku]['name'], sku_info[sku]['cat1'], sku_info[sku]['life'], q3, round(q3/Q3_DAYS,4)])
W.style_sheet(ws2,['SKU编码','商品名称','一级类目','生命周期','Q3合计件数','Q3日均件数(÷92)'],data2,[10,20,10,10,12,14],
 '棉朵BloomBaby · 附件01 SKU×Q3销量汇总',
 notes=['口径说明：本表为分母复算的SKU级汇总，与"SKU×渠道×月销量"表勾稽一致（Q3合计=各渠道月合计）。'])
wb.save(os.path.join(ATT,'附件01_Q3销量汇总.xlsx'))

# ---- 附件02 库存库龄明细 ----
wb=openpyxl.Workbook(); ws=wb.active; ws.title='分仓库龄明细'
hdr=['SKU编码','商品名称','仓库','0-30天(件)','31-60天(件)','61-90天(件)','91-180天(件)','>180天呆滞(件)','分桶合计(件)','仓小计(件)','差异(分桶-小计)']
data=[]; warn=set()
for sku in SKUS:
    for wh in WH:
        v=inv[sku]['wh'][wh]
        bs=v['b']; dead=v['dead']
        bucketsum=sum(bs)+dead
        subtotal=bucketsum + v.get('subtotal_err',0)
        diffv=bucketsum-subtotal
        if diffv!=0: warn.add(len(data)+1)
        data.append([sku, sku_info[sku]['name'], wh]+bs+[dead,bucketsum,subtotal,diffv])
W.style_sheet(ws,hdr,data,[10,20,14,12,12,12,12,14,12,12,12],
 '棉朵BloomBaby · 附件02 分仓库存库龄明细（2025-10-31快照，件）',
 notes=['口径说明：①"分桶合计"=0-30+31-60+61-90+91-180+>180五个龄桶之和，为库存明细事实源；②"仓小计"为WMS系统汇总列，与分桶合计不一致时以分桶合计为准并计为数据质量缺陷；③库龄>180天定义为呆滞库存（规则见附件05）；④残次/冻结、在途、退货在途不在本表，见"SKU级库存构成"表。'],
 warn_rows=warn, warn_col=11)
ws2=wb.create_sheet('SKU级库存构成')
data2=[]
for sku in SKUS:
    d=inv[sku]
    wh_sum=sum(sum(v['b'])+v['dead'] for v in d['wh'].values())
    dead_tot=sum(v['dead'] for v in d['wh'].values())
    remark=''
    if sku=='MP-60':
        remark='在途(采购)备注：经WMS核对，其中%d件为退货回库件重复登记于采购在途（应属退货在途），待修正'%DUP_QTY
    # 4仓库存合计=库龄明细分桶合计+残次/冻结（残次无库龄桶，单列计入4仓）
    data2.append([sku, sku_info[sku]['name'], wh_sum+d['scrap'], dead_tot, wh_sum-dead_tot, d['scrap'], d['transit'], d['ret_transit'], d['wms_wk'], remark])
W.style_sheet(ws2,['SKU编码','商品名称','4仓库存合计(件)','其中呆滞>180天(件)','4仓可售库存(件)','残次/冻结(件)','在途-采购(件)','在途-退货(件)','WMS周均销量(件/周)','备注'],
 data2,[10,20,16,16,16,14,14,14,16,60],
 '棉朵BloomBaby · 附件02 SKU级库存构成（2025-10-31）',
 notes=['口径说明：①"4仓库存合计"=分仓库龄明细分桶合计+残次/冻结（残次无库龄桶，单列计入4仓）；②"4仓可售库存"=4仓库存合计−呆滞>180天−残次/冻结，即0~180天龄桶合计；③在途拆分采购在途与退货在途；④"WMS周均销量"为供应链补货工作台近13周滚动周均，为SC-INV-v1.8分母来源（÷7折日均）；⑤BI看板分母不用本列，用附件01 Q3日均。'])
wb.save(os.path.join(ATT,'附件02_库存库龄明细_20251031.xlsx'))

# ---- 附件03 系统导出对照 ----
wb=openpyxl.Workbook()
ws=wb.active; ws.title='BI经营看板导出'
hdr=['SKU编码','商品名称','期末全量库存(件)','Q3日均销量(件/天)','周转天数(天)','口径版本','导出时间']
data=[]
for sku in SKUS:
    n=nums[sku]
    data.append([sku, sku_info[sku]['name'], n['bi_num'], round(n['q3_daily'],4), round(n['bi_days'],1),'BI-INV-v2.1','2025-11-01 06:00'])
W.style_sheet(ws,hdr,data,[10,20,16,16,14,14,18],
 '棉朵BloomBaby · 附件03 BI经营看板导出（库存周转看板，2025-11-01导出）',
 notes=['口径说明：①BI-INV-v2.1：周转天数=期末全量库存÷Q3日均销量；全量库存=4仓全部库存+残次/冻结+在途(采购)+在途(退货)，含在途与呆滞；②Q3日均销量=附件01 Q3合计÷92；③导出值按WMS明细原样取数，未做缺陷修正。'])
ws2=wb.create_sheet('供应链补货工作台导出')
hdr2=['SKU编码','商品名称','期末可售库存(件)','WMS日均销量(件/天)','可售周转天数(天)','口径版本','导出时间']
data2=[]
for sku in SKUS:
    n=nums[sku]
    data2.append([sku, sku_info[sku]['name'], n['sc_num'], round(n['wms_daily'],4), round(n['sc_days'],1),'SC-INV-v1.8','2025-11-01 06:05'])
W.style_sheet(ws2,hdr2,data2,[10,20,16,16,16,14,18],
 '棉朵BloomBaby · 附件03 供应链补货工作台导出（可售周转，2025-11-01导出）',
 notes=['口径说明：①SC-INV-v1.8：可售周转天数=期末可售库存÷WMS日均销量；可售库存=4仓库存−呆滞>180天−残次/冻结，不含在途与退货在途；②WMS日均销量=附件02"WMS周均销量"÷7（近13周滚动）；③导出值按补货引擎原样取数，未做缺陷修正。'])
ws3=wb.create_sheet('导出说明')
W.style_sheet(ws3,['项目','说明'],[
 ['导出系统','BI经营看板=Tableau看板dws_inventory_daily；供应链补货工作台=甬道WMS replenishment engine v1.8'],
 ['取数时间','2025-11-01 06:00/06:05，均为2025-10-31库存快照'],
 ['已知问题','两系统分子口径（全量 vs 可售）与分母口径（Q3日均 vs WMS周均）不同，导致同名"周转天数"数值不可比'],
 ['审计要求','以附件01/02原始明细独立复算两口径，识别数据质量缺陷与口径断点'],
],[14,100],'棉朵BloomBaby · 附件03 导出说明',
 notes=['口径说明：本表为两系统导出的背景说明，非判定依据；判定依据为附件04/05规则。'])
wb.save(os.path.join(ATT,'附件03_系统导出对照.xlsx'))

# ---- 附件04 指标口径登记表 ----
wb=openpyxl.Workbook(); ws=wb.active; ws.title='指标口径登记'
hdr=['指标','系统/看板','口径版本','分子定义','分母定义','刷新频率','责任部门','登记日期']
data=[
 ['库存周转天数','BI经营看板-库存健康','BI-INV-v2.1','期末全量库存=4仓全部库存(含呆滞)+残次/冻结+在途(采购)+在途(退货)','Q3日均销量=Q3有效销量件数÷92天（订单中台已支付订单）','T+1每日06:00','经营分析部','2025-09-15'],
 ['可售周转天数','供应链补货工作台','SC-INV-v1.8','期末可售库存=4仓库存−库龄>180天呆滞−残次/冻结（不含在途与退货在途）','WMS日均销量=近13周周均销量÷7（WMS销量表）','T+1每日06:05','供应链中心','2025-06-20'],
 ['呆滞库存率','BI经营看板-库存健康','BI-INV-v2.1','库龄>180天库存件数','4仓库存合计件数','T+1','经营分析部','2025-09-15'],
 ['库存周转天数(旧)','BI经营看板-库存健康','BI-INV-v1.9（已废止）','期末可售库存（旧定义含在途）','近30天日均销量','已于2025-09-15停用','经营分析部','2025-03-01'],
]
W.style_sheet(ws,hdr,data,[14,22,14,60,50,14,12,12],
 '棉朵BloomBaby · 附件04 指标口径登记表（2025-11-01版）',
 notes=['口径说明：①本表为两套周转指标的登记口径，BI-INV-v2.1与SC-INV-v1.8为现行有效版本；②BI-INV-v1.9已废止，仅作历史参照；③分子/分母定义差异是两看板数值不可比的制度性根因。'])
wb.save(os.path.join(ATT,'附件04_指标口径登记表.xlsx'))

# ---- 附件05 库龄呆滞与周转规则 ----
wb=openpyxl.Workbook(); ws=wb.active; ws.title='库龄与周转规则'
hdr=['规则编号','规则主题','规则内容']
data=[
 ['INV-R-01','呆滞定义','库龄>180天的库存件数=呆滞库存；库龄按入库日至2025-10-31快照日计算；呆滞库存不计入可售库存。'],
 ['INV-R-02','残次/冻结','残次（质检不合格）、召回冻结、效期冻结件单列"残次/冻结"，不计入可售库存，但计入BI全量库存。'],
 ['INV-R-03','在途口径','在途=采购在途+退货在途；BI全量库存含在途；SC可售库存不含在途（未到仓不可售）。退货在途=已退款待回库件。'],
 ['INV-R-04','周转天数公式','周转天数=期末库存÷日均销量；BI用Q3日均（附件01），SC用WMS日均（附件02周均÷7）；分母为0时该SKU周转天数标注"无销量"。'],
 ['INV-R-05','分桶事实源','分仓库龄明细中"分桶合计"=五个龄桶之和，为库存事实源；"仓小计"为WMS汇总列，不一致时以分桶合计为准并登记数据缺陷。'],
 ['INV-R-06','全公司加权','全公司周转天数=Σ各SKU分子÷Σ各SKU日均销量（件数加权），不得用SKU天数简单平均。'],
 ['INV-R-07','数据质量缺陷登记','分桶合计≠仓小计、在途重复登记、导出值与复算值不符，均计为数据质量缺陷，须在报告中量化影响。'],
]
W.style_sheet(ws,hdr,data,[12,16,110],
 '棉朵BloomBaby · 附件05 库龄呆滞与周转规则（2025-11-01版，供应链中心+经营分析部联合发布）',
 notes=['口径说明：本表为库存周转指标口径审计的唯一规则依据；与附件04登记表冲突时以本表为准。'])
wb.save(os.path.join(ATT,'附件05_库龄呆滞与周转规则.xlsx'))

# ============ 6) 交付物 ============
wb=openpyxl.Workbook()
# S1 两口径对照总览
ws=wb.active; ws.title='两口径对照总览'
W.style_sheet(ws,['项目','BI经营看板(BI-INV-v2.1)','供应链补货工作台(SC-INV-v1.8)','差异','说明'],[
 ['分子（全公司合计，件）',tot('bi_num'),tot('sc_num'),tot('bi_num')-tot('sc_num'),'BI=4仓全部+残次+在途+退货在途；SC=4仓可售−残次'],
 ['分母（全公司合计，件/天）',round(tot('q3_daily'),2),round(tot('wms_daily'),2),round(tot('q3_daily')-tot('wms_daily'),2),'BI=Q3日均(附件01)；SC=WMS日均(附件02周均÷7)'],
 ['加权周转天数（天）',round(BI_DAYS,1),round(SC_DAYS,1),round(BI_DAYS-SC_DAYS,1),'BI=Σ分子÷ΣQ3日均；SC=Σ分子÷ΣWMS日均'],
 ['分子效应（天）','—',round(D_NUM,1),'—','SC分子→BI分子（SC分母不变）：X1−SC_DAYS'],
 ['分母效应（天）','—',round(D_DEN,1),'—','分母Q3日均→WMS日均（BI分子）：BI_DAYS−X1'],
],[26,22,26,14,80],
 '库存周转指标两口径对照总览（2025-10-31快照，Q3=2025-08-01~10-31）',
 notes=['口径说明：①周转天数=期末库存÷日均销量，分子分母均按件数加权汇总（INV-R-06）；②分子效应=在途+退货在途+呆滞+残次的合计影响；分母效应=Q3日均与WMS周均口径差。'])
# S2 差异桥分解
ws=wb.create_sheet('差异桥分解')
rows=[['差异成分','件数','折算天数(÷SC分母合计)','占分子效应%','说明']]
den_sc=tot('wms_daily')
for k,v in COMP.items():
    note={'在途(采购)':'BI全量含在途，SC可售不含；含MP-60重复登记6件(DQ-02)，净额口径应为%d件'%COMP_clean['在途(采购)'],
          '退货在途':'已退款待回库件，BI含、SC不含',
          '呆滞(>180天)':'BI全量含呆滞，SC可售剔除',
          '残次/冻结':'BI全量含残次，SC可售剔除'}[k]
    rows.append([k,v,round(v/den_sc,1),round(v/NUM_DIFF*100,1),note])
rows.append(['分子差合计(原样)',NUM_DIFF,round(NUM_DIFF/den_sc,1),100.0,'=在途175+退货在途62+呆滞77+残次9；含MP-60重复6件'])
rows.append(['其中：数据缺陷虚增','—',round(DUP_QTY/den_sc,1),'—','MP-60在途重复%d件(DQ-02)，修正后分子差=%d件→%.1f天'%(DUP_QTY,NUM_DIFF-DUP_QTY,(NUM_DIFF-DUP_QTY)/den_sc)])
rows.append(['分母效应','—',round(D_DEN,1),'—','Q3日均合计%.2f vs WMS日均合计%.2f'%(tot('q3_daily'),tot('wms_daily'))])
rows.append(['总差异 BI−SC','—',round(BI_DAYS-SC_DAYS,1),'—','=分子效应%.1f+分母效应%.1f'%(D_NUM,D_DEN)])
W.style_sheet(ws,rows[0],rows[1:],[18,10,18,12,80],'差异桥分解（BI周转天数−SC可售周转天数）',
 notes=['口径说明：①折算天数=件数÷ΣWMS日均销量（与分子效应同分母）；②分子差合计323件为原样口径（含MP-60在途重复6件缺陷），修正后为%d件；③占比以原样分子差323件为分母。'% (NUM_DIFF-DUP_QTY)])
# S3 SKU级对照
ws=wb.create_sheet('SKU级对照')
data=[]
for sku in SKUS:
    n=nums[sku]
    data.append([sku, sku_info[sku]['name'], n['bi_num'], n['bi_days'] and round(n['bi_days'],1),
                 n['sc_num'], n['sc_days'] and round(n['sc_days'],1),
                 round((n['bi_days'] or 0)-(n['sc_days'] or 0),1) if n['bi_days'] and n['sc_days'] else '—'])
W.style_sheet(ws,['SKU编码','商品名称','BI全量库存(件)','BI周转天数','SC可售库存(件)','SC可售周转天数','天数差'],data,
 [10,20,14,12,14,14,10],'SKU级两口径对照（按天数差降序见排序说明）',
 notes=['口径说明：①SKU级天数差=BI周转天数−SC可售周转天数，两者分母不同（Q3日均 vs WMS日均）不可直接比大小；②建议按差异绝对值排序查看。'])
# S4 数据质量缺陷
ws=wb.create_sheet('数据质量缺陷')
W.style_sheet(ws,['缺陷编号','位置','缺陷描述','影响量化','处置建议'],[
 ['DQ-01','附件02 分仓库龄明细','TK-Xmas×FBA欧洲：五个龄桶分桶合计214件，"仓小计"列填205件，差9件','若按仓小计取数，TK-Xmas期末库存少计9件，BI全量分子少9件（折约%.1f天，分母=ΣQ3日均%.2f）'%(9/tot('q3_daily'),tot('q3_daily')),'以分桶合计为准（INV-R-05），WMS修正小计列并回溯ETL'],
 ['DQ-02','附件02 SKU级库存构成','MP-60在途(采购)列中%d件为退货回库件重复登记（备注佐证，Q3退款件%d）'%(DUP_QTY,refund_units.get('MP-60',0)),'BI全量库存虚增%d件（折约%.1f天，分母=ΣWMS日均%.2f）；SC口径不受影响'%(DUP_QTY,DUP_QTY/tot('wms_daily'),tot('wms_daily')),'WMS拆分在途类型，退货件移入退货在途列；BI ETL去重后重跑'],
 ['DQ-03','附件03 BI导出','BI-INV-v2.1全量库存含在途与呆滞，与SC可售口径分子差=%d件（在途%d+退货在途%d+呆滞%d+残次%d−MP-60重复%d）'%(NUM_DIFF,COMP['在途(采购)'],COMP['退货在途'],COMP['呆滞(>180天)'],COMP['残次/冻结'],DUP_QTY),'口径性差异（非缺陷），但导致两看板"周转天数"差%.1f天'%(BI_DAYS-SC_DAYS),'口径统一：建议BI新增"可售周转天数"同名指标或标注口径版本'],
 ['DQ-04','附件04口径登记','BI-INV-v1.9（已废止）曾用"可售库存含在途"旧定义','历史报表可能残留旧口径数值','报表标注口径版本，废止版本仅作历史参照'],
],[10,20,60,60,50],'数据质量缺陷清单',
 notes=['口径说明：①DQ-01/DQ-02为上游数据缺陷，DQ-03/DQ-04为口径断点；②量化均以全公司加权分母折算；③处置建议区分数据修复与口径统一两类。'])
# S5 血缘图谱
ws=wb.create_sheet('血缘图谱')
W.style_sheet(ws,['层级','节点','上游来源','下游去向','断点/说明'],[
 ['L0源系统','订单中台Q3订单明细','渠道API/ERP','销量汇总（附件01）','状态=已支付口径，退款件不扣销量'],
 ['L0源系统','WMS库存明细2025-10-31','4仓WMS','分仓库龄明细（附件02）','DQ-01分桶/小计不一致、DQ-02在途重复'],
 ['L1汇总','Q3销量汇总表','订单中台','BI看板分母、SC对照','分母=Q3合计÷92'],
 ['L1汇总','SKU级库存构成','WMS明细','BI/SC分子','可售=4仓−呆滞−残次；全量=可售+呆滞+残次+在途+退货在途'],
 ['L2看板','BI经营看板-库存健康','dws_inventory_daily ETL','管理层周报','BI-INV-v2.1：全量÷Q3日均；断点=ETL未去重在途（MP-60重复%d件）'%DUP_QTY],
 ['L2看板','供应链补货工作台','replenishment engine v1.8','补货建议/采购单','SC-INV-v1.8：可售÷WMS日均；断点=分母窗口不同'],
 ['L3消费','黑五备货会材料','两看板导出','备货/清仓决策','同名指标两值并存，须标注口径版本'],
],[8,24,26,30,60],'库存周转指标血缘图谱',
 notes=['口径说明：本图为"周转天数"指标从源系统到消费方的血缘；断点即差异根因位置。'])
wb.save(os.path.join(DEL,'库存周转指标血缘与口径对账报告.xlsx'))

# ============ 7) derived.json ============
derived={
 'q3_days':Q3_DAYS,
 'bi_days':round(BI_DAYS,2),'sc_days':round(SC_DAYS,2),'bi_minus_sc':round(BI_DAYS-SC_DAYS,2),
 'x1':round(X1,2),'d_num':round(D_NUM,2),'d_den':round(D_DEN,2),
 'tot_bi_num':tot('bi_num'),'tot_sc_num':tot('sc_num'),
 'tot_q3_daily':round(tot('q3_daily'),2),'tot_wms_daily':round(tot('wms_daily'),2),
 'num_diff':NUM_DIFF,'comp':COMP,'comp_clean':COMP_clean,
 'defects':{'DQ01':'TK-Xmas×FBA欧洲 分桶合计214 vs 仓小计205 差9件',
            'DQ02':'MP-60 在途(采购)%d件中%d件为退货在途重复登记'%(inv['MP-60']['transit'],DUP_QTY)},
 'sku_nums':{s:{k:(round(v,4) if isinstance(v,float) else v) for k,v in nums[s].items()} for s in SKUS},
}
json.dump(derived,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1)
print('saved derived.json')
