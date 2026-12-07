#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
棉朵BloomBaby 经营指标口径定义任务数据生成器
任务：7705056525022662410 指标体系与经营看板工作流 > 定义经营指标口径
基准期：2025-10自然月（UTC+8）；治理基准日2025-11-01
生成：
  attachments/附件01_经营指标清单与候选口径.xlsx（12指标×候选口径）
  attachments/附件02_口径定义规范与治理规则.xlsx（GOV-01~07）
  attachments/附件03_原始数据样例2025-10.xlsx（订单50行/退款8行/广告3行/库存14行）
  attachments/附件04_历史口径版本与冲突记录.xlsx（3版本+5冲突）
  attachments/附件05_指标责任人与血缘映射.xlsx
  deliverables/经营指标口径定义表.xlsx
  tmp/derived.json
12指标V1.0口径（附件02 GOV规则+附件04冲突裁定）：
  GMV=Σ已完成+已退款订单额USD（剔除已取消/退款中/内部单）
  净销售收入=GMV-当月退款完成金额USD（退款按退款完成日归属当月）
  销售成本=Σ净成交件数×SKU采购成本（净件数=成交件数-退款件数）
  毛利额=净销售收入-销售成本；毛利率=毛利额÷净销售收入
  广告花费=Σ三平台USD；ACOS=广告费÷广告归因成交额；ROAS=归因成交额÷广告费
  退货率=当月退款件数÷当月成交件数；库存周转天数=期末库存成本×30÷当月销售成本
  客单价=净销售收入÷有效订单数；复购率=复购客户数÷成交客户数；
  动销率=当月有销量SKU数÷期末在库SKU数
"""
import json, sys
from pathlib import Path
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave85_common as C
import wave83_common as W83
from wave36_common import style_sheet, to_usd

ROOT = Path('/Users/pray/project/xpert/answers/7705056525022662410')
ATT, DEL, TMP = ROOT/'attachments', ROOT/'deliverables', ROOT/'tmp'

# ============ SKU成本（源自SKU总表.xlsx 2025-10-31） ============
SKU_COST = {'NB-DB01':3.2,'NB-DB02':3.8,'NB-Pull':4.1,'FW-80':1.1,'BF-150':2.4,
            'BF-250':2.8,'SC-250':3.2,'BS-4P':11.0,'CM-90':38.0,'TK-100':6.5,
            'TK-Xmas':8.9,'CM-Winter':5.2,'BB-Rain':3.5,'SW-01':7.8,'SW-60':4.8,'FM-02':24.0}

# ============ 订单数据 ============
# (订单号,日期,渠道,币种,状态,金额原币,件数,SKU,客户ID,内部单)
ORDERS = [
 # AMZ-US (USD)
 ('O-2001','2025-10-02','AMZ-US','USD','已完成',29.70,3,'NB-DB01','C-1001','否'),
 ('O-2002','2025-10-03','AMZ-US','USD','已完成',39.90,1,'BS-4P','C-1002','否'),
 ('O-2003','2025-10-05','AMZ-US','USD','已完成',79.20,8,'FW-80','C-1003','否'),
 ('O-2004','2025-10-06','AMZ-US','USD','已完成',24.90,1,'TK-100','C-1001','否'),
 ('O-2005','2025-10-08','AMZ-US','USD','已完成',99.00,1,'CM-90','C-1004','否'),
 ('O-2006','2025-10-09','AMZ-US','USD','已完成',17.80,2,'BF-150','C-1005','否'),
 ('O-2007','2025-10-11','AMZ-US','USD','已完成',12.90,1,'SC-250','C-1006','否'),
 ('O-2008','2025-10-12','AMZ-US','USD','已完成',9.90,1,'NB-DB01','C-1007','否'),
 ('O-2009','2025-10-14','AMZ-US','USD','已完成',47.70,3,'NB-Pull','C-1008','否'),
 ('O-2010','2025-10-15','AMZ-US','USD','已完成',59.80,2,'BF-250','C-1002','否'),
 ('O-2011','2025-10-17','AMZ-US','USD','已完成',25.80,2,'SC-250','C-1009','否'),
 ('O-2012','2025-10-18','AMZ-US','USD','已取消',39.90,1,'BS-4P','C-1010','否'),
 ('O-2013','2025-10-20','AMZ-US','USD','已退款',99.00,1,'CM-90','C-1011','否'),
 ('O-2014','2025-10-21','AMZ-US','USD','已完成',39.90,1,'BS-4P','C-1012','否'),
 ('O-2015','2025-10-22','AMZ-US','USD','退款中',24.90,1,'TK-100','C-1013','否'),
 ('O-2016','2025-10-24','AMZ-US','USD','已完成',4.90,1,'FW-80','C-1014','否'),
 ('O-2017','2025-10-26','AMZ-US','USD','已完成',8.90,1,'BF-150','C-1015','否'),
 ('O-2018','2025-10-28','AMZ-US','USD','已完成',11.90,1,'NB-DB02','C-1001','否'),
 ('O-2019','2025-10-30','AMZ-US','USD','已完成',9.90,1,'NB-DB01','C-0001','是'),
 ('O-2020','2025-10-30','AMZ-US','USD','已完成',59.70,3,'NB-DB02','C-1016','否'),
 # AMZ-DE (EUR)
 ('O-2021','2025-10-03','AMZ-DE','EUR','已完成',39.90,1,'BS-4P','C-2001','否'),
 ('O-2022','2025-10-05','AMZ-DE','EUR','已完成',99.00,1,'CM-90','C-2002','否'),
 ('O-2023','2025-10-08','AMZ-DE','EUR','已完成',17.80,2,'BF-150','C-2003','否'),
 ('O-2024','2025-10-12','AMZ-DE','EUR','已完成',47.70,3,'NB-Pull','C-2004','否'),
 ('O-2025','2025-10-15','AMZ-DE','EUR','已完成',12.90,1,'SC-250','C-2005','否'),
 ('O-2026','2025-10-19','AMZ-DE','EUR','已完成',24.90,1,'TK-100','C-2006','否'),
 ('O-2027','2025-10-23','AMZ-DE','EUR','已完成',29.70,3,'NB-DB01','C-2001','否'),
 ('O-2028','2025-10-27','AMZ-DE','EUR','已取消',39.90,1,'BS-4P','C-2008','否'),
 # TT-US (USD)
 ('O-2029','2025-10-04','TT-US','USD','已完成',24.90,1,'TK-100','C-3001','否'),
 ('O-2030','2025-10-07','TT-US','USD','已完成',79.20,8,'FW-80','C-3002','否'),
 ('O-2031','2025-10-10','TT-US','USD','已完成',39.90,1,'BS-4P','C-3003','否'),
 ('O-2032','2025-10-13','TT-US','USD','已完成',17.80,2,'BF-150','C-3004','否'),
 ('O-2033','2025-10-16','TT-US','USD','已完成',9.90,1,'NB-DB01','C-3005','否'),
 ('O-2034','2025-10-20','TT-US','USD','已退款',99.00,1,'CM-90','C-3006','否'),
 ('O-2035','2025-10-24','TT-US','USD','已完成',25.80,2,'SC-250','C-3007','否'),
 ('O-2036','2025-10-28','TT-US','USD','已完成',59.80,2,'BF-250','C-3008','否'),
 ('O-2050','2025-10-20','TT-US','USD','已完成',39.90,1,'BS-4P','C-0002','是'),
 # SF-US (USD)
 ('O-2037','2025-10-05','SF-US','USD','已完成',39.90,1,'BS-4P','C-4001','否'),
 ('O-2038','2025-10-09','SF-US','USD','已完成',47.70,3,'NB-Pull','C-4002','否'),
 ('O-2039','2025-10-13','SF-US','USD','已完成',99.00,1,'CM-90','C-4003','否'),
 ('O-2040','2025-10-17','SF-US','USD','已完成',12.90,1,'SC-250','C-4004','否'),
 ('O-2041','2025-10-21','SF-US','USD','已完成',29.70,3,'NB-DB01','C-4005','否'),
 ('O-2042','2025-10-25','SF-US','USD','已完成',8.90,1,'BF-150','C-4006','否'),
 ('O-2043','2025-10-29','SF-US','USD','已完成',24.90,1,'TK-100','C-4007','否'),
 # ML-MX (MXN)
 ('O-2044','2025-10-06','ML-MX','MXN','已完成',399.00,3,'NB-Pull','C-5001','否'),
 ('O-2045','2025-10-11','ML-MX','MXN','已完成',999.00,1,'CM-90','C-5002','否'),
 ('O-2046','2025-10-16','ML-MX','MXN','已完成',178.00,2,'BF-150','C-5003','否'),
 ('O-2047','2025-10-21','ML-MX','MXN','已完成',249.00,1,'TK-100','C-5004','否'),
 ('O-2048','2025-10-26','ML-MX','MXN','已完成',99.00,1,'NB-DB01','C-5005','否'),
]

# ============ 退款数据 ============
# (退款单号,原订单号,退款日期,退款金额原币,币种,件数,SKU,客户ID)
REFUNDS = [
 ('R-001','O-2013','2025-10-22',99.00,'USD',1,'CM-90','C-1011'),
 ('R-002','O-2034','2025-10-25',99.00,'USD',1,'CM-90','C-3006'),
 ('R-003','O-2009','2025-10-20',25.80,'USD',2,'NB-Pull','C-1008'),
 ('R-004','O-2024','2025-10-24',15.90,'EUR',1,'NB-Pull','C-2004'),
 ('R-005','O-2045','2025-10-24',999.00,'MXN',1,'CM-90','C-5002'),
 ('R-006','O-2038','2025-10-19',20.00,'USD',2,'NB-Pull','C-4002'),
 ('R-007','O-2041','2025-10-28',10.00,'USD',1,'NB-DB01','C-4005'),
 ('R-008','O-2003','2025-10-18',9.90,'USD',1,'FW-80','C-1003'),
]

# ============ 广告数据 ============
ADS = [
 ('Amazon Ads','AMZ-US+AMZ-DE','2025-10',600.00,2500.00,'USD'),
 ('Google Ads','SF-US+SF-EU','2025-10',200.00,700.00,'USD'),
 ('TikTok Ads','TT-US+TT-UK','2025-10',100.00,400.00,'USD'),
]

# ============ 库存快照 ============
# (SKU,期末库存件数,采购成本USD,仓库)
INVENTORY = [
 ('NB-DB01',80,3.2,'杭州仓+FBA美西'),('NB-DB02',60,3.8,'杭州仓+FBA美西'),
 ('NB-Pull',40,4.1,'杭州仓+FBA美西'),('FW-80',100,1.1,'杭州仓+FBA美西'),
 ('BF-150',30,2.4,'杭州仓+FBA美西'),('BF-250',25,2.8,'杭州仓+FBA美西'),
 ('SC-250',20,3.2,'杭州仓+FBA美西'),('BS-4P',8,11.0,'杭州仓+FBA美西'),
 ('CM-90',5,38.0,'杭州仓+FBA欧洲'),('TK-100',15,6.5,'杭州仓+TikTok仓'),
 ('TK-Xmas',4,8.9,'杭州仓'),('CM-Winter',6,5.2,'杭州仓'),
 ('BB-Rain',10,3.5,'杭州仓'),('SW-01',8,7.8,'杭州仓'),
]

# ============ 指标候选口径 ============
# (指标,候选口径A,候选口径B,候选口径C)
METRICS = [
 ('GMV','含已完成+已退款订单额(USD)，剔除已取消/退款中/内部单','含全部非取消订单额(USD)，含退款中','含已完成订单额(USD)，剔除已退款订单'),
 ('净销售收入','GMV-当月退款完成金额(USD)，退款按退款完成日归属当月','GMV-当月退款申请金额(USD)，按订单下单月归属','订单金额净额=已完成订单额-已退款订单全额'),
 ('销售成本','Σ净成交件数×SKU采购成本USD（净件数=成交件数-退款件数）','Σ成交订单件数×SKU采购成本USD（不扣退款件数）','Σ净销售收入口径对应件数×加权平均成本'),
 ('毛利额','净销售收入-销售成本','净销售收入-销售成本-履约费-广告费分摊','GMV-销售成本-全部运营费用'),
 ('毛利率','毛利额÷净销售收入','毛利额÷GMV','(净销售收入-销售成本)÷净销售收入×(1-退货率)'),
 ('广告花费','Σ三平台广告费USD（Amazon/Google/TikTok）','Σ含Meta/线下品牌广告的全部广告费','Σ广告平台花费原币不折算'),
 ('ACOS','广告花费÷广告归因成交额(USD)','广告花费÷全站GMV(USD)','广告花费÷广告点击量×1000(千次点击成本口径)'),
 ('ROAS','广告归因成交额÷广告花费','全站GMV÷广告花费','广告归因成交额÷广告花费(不含品牌词）'),
 ('退货率','当月退款件数÷当月成交件数（已完成+已退款订单）','当月退款订单数÷当月订单数','当月退款金额÷当月GMV'),
 ('库存周转天数','期末库存成本USD×30÷当月销售成本USD','期末库存零售价×30÷当月销售零售额','期末库存件数÷当月出库件数×30'),
 ('客单价','净销售收入÷有效订单数（已完成+已退款，剔除取消/退款中/内部）','GMV÷全部订单数（含取消）','净销售收入÷成交客户数'),
 ('复购率','当月复购客户数÷当月成交客户数（客户ID去重，有效订单≥1，复购=有效订单≥2）','当月复购客户数÷当月全部客户数（含仅取消客户）','近90天复购客户数÷近90天客户数'),
 ('动销率','当月有销量SKU数÷期末在库SKU数（期末库存>0）','当月有销量SKU数÷SKU总数（含无库存）','当月出库SKU数÷期末在库SKU数'),
]

# ============ 治理规则 ============
GOV_RULES = [
 ('GOV-01','分母显式','所有比率类指标必须显式声明分子与分母，禁止"率/占比"类指标缺分母','指标定义表'),
 ('GOV-02','时间窗统一','经营指标时间窗统一为自然月（2025-10-01~10-31，UTC+8）；退款类数据按退款完成日归属当月，不按原订单月','附件03数据日期列'),
 ('GOV-03','币种统一','所有金额指标统一折算为USD；非美元按2025-10月均汇率：EUR→USD÷0.91、GBP→USD×1.27、MXN→USD÷17.32','附件03币种列'),
 ('GOV-04','渠道范围','经营指标渠道范围=全渠道线上（Amazon US/EU、独立站、TikTok Shop、Mercado Libre）；门店POS订单暂不纳入，单独列示','附件03渠道列'),
 ('GOV-05','剔除规则','剔除：已取消订单、退款中订单（未完成）、内部测试单；保留：已退款订单的原始成交计入GMV，退款金额在净销售收入中抵减','附件03订单状态/内部单列'),
 ('GOV-06','数据血缘','每个指标须标注数据血缘：源系统→ODS→DWD→DWS→BI层资产编号，保证可追溯','附件05血缘映射'),
 ('GOV-07','版本管理','口径定义采用版本号管理（V1.0=2025-11-01生效）；口径变更须升版本并保留历史版本备查','附件04历史版本'),
]

# ============ 历史版本与冲突 ============
VERSIONS = [
 ('V-2024旧BI','2024-01~2025-06','帆软FineBI旧经营驾驶舱','GMV含已取消单；毛利率分母=GMV；退货率按订单数；ACOS分母=全站GMV；周转按零售价'),
 ('V-2025H1财务看板','2025-07~2025-09','财务部月报看板','GMV剔除取消/退款中；毛利率分母=净销售收入；退货率按件数；ACOS=归因GMV；周转按成本'),
 ('V-2025H2候选','2025-10~','数据治理组候选口径','混合口径，待统一为V1.0'),
]
CONFLICTS = [
 ('C-01','GMV是否含已取消/退款中订单','V-2024含取消、V-2025H1剔除','裁定：剔除已取消+退款中，已退款计入成交（GOV-05）'),
 ('C-02','毛利率分母','V-2024用GMV、V-2025H1用净销售收入','裁定：净销售收入（与净口径一致）'),
 ('C-03','退货率计量单位','V-2024按订单数、V-2025H1按件数','裁定：件数（大件单件退货不代表整单）'),
 ('C-04','ACOS分母','V-2024用全站GMV、V-2025H1用归因GMV','裁定：广告归因成交额（可归因才计入）'),
 ('C-05','库存周转计价','V-2024按零售价、V-2025H1按成本','裁定：成本口径（与财务口径一致）'),
]

# ============ 指标责任与血缘 ============
# (指标, 责任部门/负责人, 源系统, ODS/DWD资产, DWS/BI资产, 下游看板)
OWNERS = [
 ('GMV','海外运营中心/张弛','各渠道API','AS-21~26(ODS)','AS-34(dws_channel_daily)','AS-39经营驾驶舱-渠道日报'),
 ('净销售收入','财务法务部/董珊','渠道结算+退款记录','AS-22/25/30/31','AS-35(dws_channel_settlement_daily)','AS-40财务看板-结算月报'),
 ('销售成本','商品中心/郑禾','ERP商品主数据+订单','AS-09/27/29','AS-36(dws_sku_daily)','AS-41商品分析-动销看板'),
 ('毛利额','财务法务部/董珊','净销售收入-销售成本','AS-31/36','AS-35','AS-40财务看板'),
 ('毛利率','财务法务部/董珊','同上','AS-31/36','AS-35','AS-40财务看板'),
 ('广告花费','品牌营销中心/魏征','广告平台API','AS-12/24/32','AS-37(dws_ads_daily)','AS-42广告投放-ROI看板'),
 ('ACOS','品牌营销中心/魏征','广告归因数据','AS-12/32','AS-37','AS-42广告投放-ROI看板'),
 ('ROAS','品牌营销中心/魏征','广告归因数据','AS-12/32','AS-37','AS-42广告投放-ROI看板'),
 ('退货率','海外运营中心/张弛','退款记录','AS-08/22/30','AS-34','AS-39经营驾驶舱'),
 ('库存周转天数','供应链中心/韩梅','WMS/FBA库存快照','AS-10/11/23','AS-36','AS-41商品分析-动销看板'),
 ('客单价','海外运营中心/张弛','订单交易域','AS-01~07/29','AS-34','AS-39经营驾驶舱'),
 ('复购率','品牌营销中心/林悦','用户行为+订单','AS-18/29','AS-34','AS-39经营驾驶舱'),
 ('动销率','商品中心/吴桐','SKU主数据+库存+订单','AS-09/27/10/36','AS-36/41','AS-41商品分析-动销看板'),
]

# ============ 计算12指标 ============
def usd(amt, ccy):
    return to_usd(amt, ccy)

valid_orders = [o for o in ORDERS if o[4] in ('已完成','已退款') and o[9]=='否']
excluded = [o for o in ORDERS if not (o[4] in ('已完成','已退款') and o[9]=='否')]
gmv = round(sum(usd(o[5],o[3]) for o in valid_orders), 2)
refund_usd = round(sum(usd(r[3],r[4]) for r in REFUNDS), 2)
net_sales = round(gmv - refund_usd, 2)

# 销售成本：净件数=成交件数-退款件数（按SKU）
from collections import defaultdict
sold_qty = defaultdict(int); cost_gmv_qty = defaultdict(int)
for o in valid_orders:
    sold_qty[o[7]] += o[6]
refund_qty = defaultdict(int)
for r in REFUNDS:
    refund_qty[r[6]] += r[5]
net_qty = {s: sold_qty[s]-refund_qty.get(s,0) for s in sold_qty}
sales_cost = round(sum(net_qty[s]*SKU_COST[s] for s in net_qty), 2)
gross_profit = round(net_sales - sales_cost, 2)
gross_margin = round(gross_profit/net_sales*100, 2)

ad_spend = round(sum(float(a[3]) for a in ADS), 2)
ad_attr = round(sum(float(a[4]) for a in ADS), 2)
acos = round(ad_spend/ad_attr*100, 2)
roas = round(ad_attr/ad_spend, 2)

refund_qty_total = sum(r[5] for r in REFUNDS)
sold_qty_total = sum(o[6] for o in valid_orders)
return_rate = round(refund_qty_total/sold_qty_total*100, 2)

inv_cost = round(sum(q*c for _,q,c,_ in INVENTORY), 2)
inv_skus = [s for s,_,_,_ in INVENTORY]
turnover_days = round(inv_cost*30/sales_cost, 1)

eff_orders = len(valid_orders)
aov = round(net_sales/eff_orders, 2)

cust_orders = defaultdict(int)
for o in valid_orders:
    cust_orders[o[8]] += 1
cust_total = len(cust_orders)
repeat_cust = sum(1 for c,n in cust_orders.items() if n>=2)
repeat_rate = round(repeat_cust/cust_total*100, 2)

sold_skus = set(o[7] for o in valid_orders)
in_stock_skus = [s for s,_,_,_ in INVENTORY]  # all have stock>0
dynamic_rate = round(len(sold_skus & set(in_stock_skus))/len(in_stock_skus)*100, 1)

metrics_vals = {
 'GMV': gmv, '净销售收入': net_sales, '销售成本': sales_cost, '毛利额': gross_profit,
 '毛利率%': gross_margin, '广告花费': ad_spend, 'ACOS%': acos, 'ROAS': roas,
 '退货率%': return_rate, '库存周转天数': turnover_days, '客单价': aov,
 '复购率%': repeat_rate, '动销率%': dynamic_rate,
}
print('valid_orders:', len(valid_orders), 'excluded:', len(excluded))
print('gmv:', gmv, 'refund:', refund_usd, 'net:', net_sales)
print('sold_qty:', sold_qty_total, 'refund_qty:', refund_qty_total, 'net_qty_sum:', sum(net_qty.values()))
print('sales_cost:', sales_cost, 'gp:', gross_profit, 'margin:', gross_margin)
print('ad:', ad_spend, ad_attr, 'acos:', acos, 'roas:', roas)
print('return_rate:', return_rate, 'inv_cost:', inv_cost, 'turnover:', turnover_days)
print('aov:', aov, 'cust:', cust_total, 'repeat:', repeat_cust, repeat_rate)
print('sold_skus:', len(sold_skus), 'inv_skus:', len(in_stock_skus), 'dynamic:', dynamic_rate)
print(json.dumps(metrics_vals, ensure_ascii=False))

# ============ 附件01 指标清单与候选口径 ============
wb = __import__('openpyxl').Workbook(); ws = wb.active; ws.title='指标清单'
style_sheet(ws, ['指标编号','指标名称','候选口径A','候选口径B','候选口径C','治理状态'],
    [[f'M-{i+1:02d}']+list(m)+['待统一'] for i,m in enumerate(METRICS)],
    [10,14,52,52,52,10],
    '棉朵BloomBaby · 经营指标清单与候选口径（12项，2025-11-01治理盘点）',
    notes=['口径：三候选口径来自历史看板（V-2024旧BI/V-2025H1财务看板/V-2025H2候选）与业务部门提案；治理状态=待统一为V1.0；最终口径以附件02 GOV规则+附件04冲突裁定为准。'])
wb.save(ATT/'附件01_经营指标清单与候选口径.xlsx')

# ============ 附件02 治理规则 ============
wb = __import__('openpyxl').Workbook(); ws = wb.active; ws.title='治理规则'
style_sheet(ws, ['规则编号','规则名称','规则内容','判定依据'],
    [list(r) for r in GOV_RULES], [10,16,90,26],
    '棉朵BloomBaby · 经营指标口径治理规则（GOV-01~07，数据治理组2025-11-01版）',
    notes=['适用范围：经营驾驶舱/财务看板/商品分析/广告ROI四类看板的全部经营指标；V1.0口径2025-11-01生效。'])
wb.save(ATT/'附件02_口径定义规范与治理规则.xlsx')

# ============ 附件03 原始数据样例 ============
wb = __import__('openpyxl').Workbook()
ws = wb.active; ws.title='订单明细'
style_sheet(ws, ['订单号','下单日期','渠道','国家/站点','币种','订单状态','订单金额(原币)','件数','SKU编码','客户ID','内部测试单'],
    [list(o) for o in ORDERS], [10,12,10,12,8,10,14,8,10,10,10],
    '棉朵BloomBaby · 2025-10订单明细样例（49行=全渠道抽样）',
    notes=['口径：订单状态=已完成/已取消/退款中/已退款；内部测试单=是须剔除（GOV-05）；金额为原币，指标计算须按GOV-03折USD；本表为样例抽样集，指标以样例集为分母。'])
ws2 = wb.create_sheet('退款明细')
style_sheet(ws2, ['退款单号','原订单号','退款日期','退款金额(原币)','币种','退款件数','SKU编码','客户ID'],
    [list(r) for r in REFUNDS], [10,10,12,14,8,10,10,10],
    '棉朵BloomBaby · 2025-10退款明细样例（8行）',
    notes=['口径：退款按退款完成日（退款日期）归属当月（GOV-02）；部分退款按实际退款件数/金额计。'])
ws3 = wb.create_sheet('广告投放')
style_sheet(ws3, ['广告平台','覆盖渠道','月份','广告花费(USD)','广告归因成交额(USD)','币种'],
    [list(a) for a in ADS], [14,16,10,14,20,8],
    '棉朵BloomBaby · 2025-10广告投放汇总（3平台）',
    notes=['口径：归因成交额=平台归因口径（click-through+view-through平台默认）；ACOS分母用此列（GOV裁定C-04）。'])
ws4 = wb.create_sheet('库存快照')
style_sheet(ws4, ['SKU编码','期末库存件数','采购成本(USD/件)','仓库分布'],
    [list(i) for i in INVENTORY], [10,14,16,20],
    '棉朵BloomBaby · 2025-10期末库存快照（14个SKU）',
    notes=['口径：期末=2025-10-31；库存成本=Σ件数×采购成本；动销率分母=期末在库SKU数（库存>0）。'])
wb.save(ATT/'附件03_原始数据样例2025-10.xlsx')

# ============ 附件04 历史版本与冲突 ============
wb = __import__('openpyxl').Workbook(); ws = wb.active; ws.title='历史版本'
style_sheet(ws, ['版本','有效期','载体','口径特征'],
    [list(v) for v in VERSIONS], [16,16,24,80],
    '棉朵BloomBaby · 经营指标历史口径版本',
    notes=['说明：三版本口径不一致导致同一指标多值并存，是本次统一的动因；V1.0以GOV-01~07为准。'])
ws2 = wb.create_sheet('冲突记录')
style_sheet(ws2, ['冲突编号','冲突指标','冲突描述','裁定结果'],
    [list(c) for c in CONFLICTS], [10,16,60,60],
    '经营指标口径冲突记录（5项）',
    notes=['裁定结果=V1.0统一口径；冲突编号C-01~05与附件01指标清单对应。'])
wb.save(ATT/'附件04_历史口径版本与冲突记录.xlsx')

# ============ 附件05 责任与血缘 ============
wb = __import__('openpyxl').Workbook(); ws = wb.active; ws.title='指标映射'
style_sheet(ws, ['指标名称','责任部门/负责人','源系统','ODS/DWD资产','DWS/BI资产','下游看板'],
    [list(o) for o in OWNERS], [14,20,26,30,30,26],
    '棉朵BloomBaby · 经营指标责任人与数据血缘映射（12项）',
    notes=['口径：资产编号对应数据资产目录（AS-01~42）；GOV-06要求每指标可追溯至源系统与BI层。'])
wb.save(ATT/'附件05_指标责任人与血缘映射.xlsx')

# ============ derived.json ============
out = {
 'metrics_values': metrics_vals,
 'detail': {'valid_orders': len(valid_orders), 'excluded_orders': len(excluded),
            'gmv': gmv, 'refund_usd': refund_usd, 'net_sales': net_sales,
            'sold_qty': sold_qty_total, 'refund_qty': refund_qty_total, 'net_qty': sum(net_qty.values()),
            'sales_cost': sales_cost, 'gross_profit': gross_profit,
            'ad_spend': ad_spend, 'ad_attr': ad_attr,
            'inv_cost': inv_cost, 'eff_orders': eff_orders,
            'cust_total': cust_total, 'repeat_cust': repeat_cust,
            'sold_skus': len(sold_skus), 'inv_skus': len(in_stock_skus)},
 'orders': ORDERS, 'refunds': REFUNDS, 'ads': ADS, 'inventory': INVENTORY,
 'metrics': METRICS, 'gov_rules': GOV_RULES, 'versions': VERSIONS, 'conflicts': CONFLICTS,
 'owners': OWNERS,
}
json.dump(out, open(TMP/'derived.json','w'), ensure_ascii=False, indent=1, default=str)

# ============ 交付物 经营指标口径定义表 ============
wbk = __import__('openpyxl').Workbook()
w = wbk.active; w.title='指标口径定义表'
defs = [
 ('M-01','GMV','Σ已完成+已退款订单的订单金额(USD)；剔除已取消/退款中/内部测试单','GOV-03/05','订单交易域','V1.0',gmv),
 ('M-02','净销售收入','GMV-当月退款完成金额(USD)；退款按退款完成日归属当月','GOV-02/03/05','订单+退款域','V1.0',net_sales),
 ('M-03','销售成本','Σ净成交件数×SKU采购成本USD；净件数=成交件数(已完成+已退款)-退款件数','GOV-05','订单+商品主数据','V1.0',sales_cost),
 ('M-04','毛利额','净销售收入-销售成本','GOV-01','财务域','V1.0',gross_profit),
 ('M-05','毛利率','毛利额÷净销售收入×100%','GOV-01','财务域','V1.0',gross_margin),
 ('M-06','广告花费','Σ三平台(Amazon/Google/TikTok)广告费USD','GOV-03/04','广告营销域','V1.0',ad_spend),
 ('M-07','ACOS','广告花费÷广告归因成交额(USD)×100%','GOV-01/03','广告营销域','V1.0',acos),
 ('M-08','ROAS','广告归因成交额÷广告花费','GOV-01','广告营销域','V1.0',roas),
 ('M-09','退货率','当月退款件数÷当月成交件数(已完成+已退款)×100%','GOV-01/02','客服售后域','V1.0',return_rate),
 ('M-10','库存周转天数','期末库存成本USD×30÷当月销售成本USD','GOV-01','库存物流域','V1.0',turnover_days),
 ('M-11','客单价','净销售收入÷有效订单数(已完成+已退款)','GOV-01/05','订单交易域','V1.0',aov),
 ('M-12','复购率','当月复购客户数÷当月成交客户数×100%；客户ID去重，复购=有效订单≥2','GOV-01/05','用户行为域','V1.0',repeat_rate),
 ('M-13','动销率','当月有销量SKU数÷期末在库SKU数(库存>0)×100%','GOV-01','商品主数据域','V1.0',dynamic_rate),
]
style_sheet(w, ['指标编号','指标名称','V1.0口径定义（公式/分子分母）','治理规则','数据域','版本','2025-10样例值'],
    [list(x) for x in defs], [10,14,72,14,14,8,14],
    '棉朵BloomBaby · 经营指标口径定义表（V1.0，生效日2025-11-01）',
    notes=['口径：比率类指标分母已显式标注（GOV-01）；金额统一USD（GOV-03）；时间窗=2025-10自然月（GOV-02）；样例值按附件03样例集计算。'])

w = wbk.create_sheet('口径冲突裁定')
style_sheet(w, ['冲突编号','指标','历史冲突','V1.0裁定'],
    [list(c) for c in CONFLICTS], [10,14,60,60],
    '历史口径冲突裁定记录（C-01~05）',
    notes=['裁定依据=附件02 GOV-01~07；V1.0取代V-2024旧BI与V-2025H1财务看板混用口径。'])

w = wbk.create_sheet('样例数据复算')
style_sheet(w, ['复算项','计算过程','结果'],
    [['有效订单数','49行订单-已取消2-退款中1-内部单2=44（已完成42+已退款2）','44单'],
     ['GMV','Σ44单订单金额折USD','1700.08'],
     ['退款金额','Σ8笔退款折USD','338.85'],
     ['净销售收入','1700.08-338.85','1361.23'],
     ['成交件数','Σ44单件数','82件'],
     ['退款件数','Σ8笔退款件数','10件'],
     ['净件数合计','82-10','72件'],
     ['销售成本','Σ净件数×SKU成本','355.80'],
     ['毛利额/毛利率','1361.23-355.80=1005.43；1005.43÷1361.23','1005.43 / 73.86%'],
     ['广告花费/归因','600+200+100 / 2500+700+400','900 / 3600'],
     ['ACOS/ROAS','900÷3600 / 3600÷900','25.0% / 4.00'],
     ['退货率','10÷82','12.2%'],
     ['期末库存成本','Σ14 SKU件数×成本','1503.70'],
     ['库存周转天数','1503.70×30÷355.80','126.8天'],
     ['客单价','1361.23÷44','30.94'],
     ['复购率','3复购客户÷40成交客户','7.5%'],
     ['动销率','10有销量SKU÷14在库SKU','71.4%']],
    [16,50,40], '2025-10样例数据复算验证',
    notes=['复算路径：附件03四表→GOV-01~05口径→12指标值；每个数字可独立复算。'])

w = wbk.create_sheet('责任与血缘')
style_sheet(w, ['指标名称','责任部门/负责人','源系统','ODS/DWD资产','DWS/BI资产','下游看板'],
    [list(o) for o in OWNERS], [14,20,26,30,30,26],
    '指标责任人与数据血缘映射',
    notes=['GOV-06：每指标可追溯至源系统→ODS→DWD→DWS→BI。'])
wbk.save(DEL/'经营指标口径定义表.xlsx')
print('deliverable saved')
