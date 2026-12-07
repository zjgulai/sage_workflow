#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057176155311923 零售数据治理工作流 > 追踪数据血缘关系
场景：商品成本核算口径调整——ERP成本字段拆分为FOB/头程/关税三字段+landed_cost，
      须沿字段级血缘评估对下游资产/报表/指标的影响范围。
生成 attachments(5份xlsx) + deliverables(1份) + tmp/derived.json
字段级血缘图在本脚本内显式定义，影响集合由脚本正向遍历复算。
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave83_common as W
import openpyxl

BASE = "/Users/pray/project/xpert/answers/7705057176155311923"
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)
style_sheet = W.style_sheet
ASOF = '2025-11-10'

# ============ 附件01 数据血缘追踪规范 LT-01~06 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '血缘规范'
hdr = ['规则编号','规则名称','口径','说明']
data = [
 ['LT-01','血缘粒度','字段级血缘=上游资产.字段→作业→下游资产.字段；登记要素=上游字段/作业编号/下游字段/转换规则','字段映射缺失视为血缘不完整'],
 ['LT-02','影响追踪方向','变更影响分析沿"正向血缘"追踪：从变更字段出发，沿作业边遍历至所有下游资产与消费终端','须区分直接影响与间接影响'],
 ['LT-03','消费终端识别','报表/看板/指标为血缘终端；报表消费字段以附件03声明为准，指标口径以附件04公式为准','终端字段命中变更字段或其派生字段即判定受影响'],
 ['LT-04','派生字段传导','同一资产内由变更字段计算得出的字段（如cogs=unit_cost×units、gross_margin=(revenue−cogs)/revenue）视为受影响并继续向下游传导','派生字段须标注计算依赖'],
 ['LT-05','未登记链路','无ETL作业支撑的直连/手工/缓存链路，变更影响须单独标注"未登记链路风险"','未登记链路不计入作业边遍历，但须列入风险清单'],
 ['LT-06','变更影响输出','输出：影响资产清单、影响报表清单、影响指标清单、未登记链路风险、迁移与重述建议、口径说明','本次基准日2025-11-10，变更生效要求2025-12-01'],
]
style_sheet(ws, hdr, data, [10, 18, 72, 48],
 '棉朵BloomBaby · 附件01 数据血缘追踪规范 LT-01~06（变更影响分析版）',
 notes=['说明：本规范适用于字段级变更影响分析；正向血缘=从变更源字段到消费终端的可达路径。'], freeze=4)
wb.save(os.path.join(ATT, '附件01_数据血缘追踪规范.xlsx'))

# ============ 附件02 字段级血缘登记表（核心资产字段→作业→下游字段） ============
# (边编号, 上游资产, 上游字段, 作业, 下游资产, 下游字段, 转换规则, 备注)
EDGES = [
 # 成本域（变更对象所在链）
 ['FE-01','AS-09','cost_price','JOB-E07','AS-27','cost_price','直传','ERP商品主数据→ODS商品维表'],
 ['FE-02','AS-27','cost_price','JOB-E23','AS-36','unit_cost','按SKU加权均值','DWS商品日表成本字段'],
 ['FE-03','AS-36','unit_cost','JOB-E33','AS-41','unit_cost','直传','BI商品看板成本字段'],
 ['FE-04','AS-36','gross_margin_rate','JOB-E33','AS-41','gross_margin_rate','直传','毛利率由unit_cost与revenue_usd在AS-36内计算后传递'],
 # 价格域（对照组，不受成本变更影响）
 ['FE-05','AS-09','price_usd','JOB-E07','AS-27','price_usd','直传','—'],
 ['FE-06','AS-27','price_usd','JOB-E23','AS-36','unit_price','按SKU均值','—'],
 ['FE-07','AS-36','unit_price','JOB-E33','AS-41','unit_price','直传','—'],
 # 收入域（对照组，与成本分支在AS-36汇合）
 ['FE-08','AS-29','net_amt_usd','JOB-E23','AS-36','revenue_usd','按SKU聚合','订单净额→商品收入'],
 ['FE-09','AS-36','revenue_usd','JOB-E33','AS-41','revenue_usd','直传','—'],
 # SKU/状态域（对照组）
 ['FE-10','AS-09','sku_code','JOB-E07','AS-27','sku_code','直传','主键'],
 ['FE-11','AS-09','status','JOB-E07','AS-27','status','直传','在售/停售标记'],
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '字段血缘'
hdr2 = ['血缘边编号','上游资产','上游字段','作业编号','下游资产','下游字段','转换规则','备注']
style_sheet(ws, hdr2, EDGES, [11, 10, 16, 10, 10, 20, 34, 44],
 '棉朵BloomBaby · 附件02 字段级血缘登记表（成本/价格/收入/SKU四域，基准日2025-11-10）',
 notes=['口径：①资产编号对应附件03；②作业编号对应任务3同口径ETL清单（JOB-E07商品主数据接入/JOB-E23商品日报汇总/JOB-E33商品看板接入）；③AS-36内cogs=unit_cost×units_sold、gross_margin_rate=(revenue_usd−cogs)/revenue_usd为资产内派生（LT-04）。'], freeze=4)
wb.save(os.path.join(ATT, '附件02_字段级血缘登记表.xlsx'))

# ============ 附件03 资产与报表消费清单 ============
# 报表消费字段：(报表编号, 报表名称, 消费资产, 消费字段, 刷新频率, 备注)
REPORTS = [
 ['RPT-01','经营驾驶舱-渠道日报','AS-39','orders;gmv_usd;net_revenue_usd;aov_usd;return_rate','每日','—'],
 ['RPT-02','财务看板-结算月报','AS-40','fin_net_revenue_usd;commission_total;gmv_settle_total','每月','—'],
 ['RPT-03','商品分析-动销看板','AS-41','units_sold;revenue_usd;unit_cost;gross_margin_rate;stock_turn_days;sell_through_30d','每日','展示毛利率与单位成本'],
 ['RPT-04','广告投放-ROI看板','AS-42','spend_usd;roas;cpa_usd;orders','每日','—'],
 ['RPT-05','渠道经营周报','AS-34','gmv_usd;net_revenue_usd;orders','每周','含手工Excel环节'],
 ['RPT-06','库存周转看板','AS-23','total_qty;available_qty;stock_age_days','每日','不展示成本字段'],
 ['RPT-07','旧版渠道看板','AS-20','page_views;sessions;orders','—','已停用资产'],
 ['RPT-08','客服工单看板','AS-26','ticket_count;avg_resolution_hours;csat_avg','每日','—'],
 ['RPT-09','达人合作分析','AS-13','gmv_usd;commission_rate;orders','每周','—'],
 ['RPT-10','门店经营日报','AS-38','orders;revenue_cny;conversion_rate','每日','—'],
 ['RPT-11','复购分析看板','AS-18','sessions;purchase;revenue_usd','每周','—'],
 ['RPT-12','双11实时大屏','AS-34','gmv_usd;orders;conversion_rate','实时','Redis缓存'],
 ['RPT-13','退货率专项分析','AS-30','refund_qty;refund_amt_usd;reason_code','每周','—'],
 ['RPT-14','价格监控看板','AS-09','price_usd;cost_price;promo_price','每日','直连ERP源资产，跨商品/订单域拼接'],
 ['RPT-15','财务毛利月报','AS-36','unit_cost;cogs;gross_margin_rate;revenue_usd','每月','消费DWS层成本与毛利字段'],
]
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '报表消费字段'
hdr3 = ['报表编号','报表名称','消费资产','消费字段','刷新频率','备注']
style_sheet(ws, hdr3, REPORTS, [10, 22, 10, 60, 10, 40],
 '棉朵BloomBaby · 附件03 报表消费字段清单（15份，基准日2025-11-10）',
 notes=['口径：①"消费字段"为报表实际取数的字段清单（分号分隔）；②资产编号见附件02；③是否受成本变更影响由消费字段是否命中成本链判定（LT-03），本表不预设结论。'], freeze=4)
# 资产字段补充表（成本链相关资产的字段清单）
wsb = wb.create_sheet('资产字段清单')
ASSET_FIELDS = {
 'AS-09':'sku_code;sku_name;category;price_usd;cost_price;status;gtin（ERP商品主数据，成本字段为变更对象）',
 'AS-27':'sku_code;sku_name;category;price_usd;cost_price;status（ODS商品维表）',
 'AS-36':'dt;sku_code;category;units_sold;revenue_usd;unit_cost;cogs;gross_margin_rate;stock_turn_days;sell_through_30d;return_rate_qty（DWS商品日表；unit_cost/cogs/gross_margin_rate为成本派生）',
 'AS-41':'dt;sku_code;category;units_sold;revenue_usd;unit_price;unit_cost;gross_margin_rate;stock_turn_days;sell_through_30d（BI商品看板指标表）',
 'AS-23':'dt;sku_code;warehouse;total_qty;available_qty;in_transit_qty;stock_age_days（ODS库存快照，无成本字段）',
 'AS-39':'dt;channel;orders;gmv_usd;net_revenue_usd;aov_usd;return_rate（经营驾驶舱，无成本字段）',
 'AS-40':'month;channel;fin_net_revenue_usd;commission_total;gmv_settle_total（财务结算看板，无成本字段）',
 'AS-42':'dt;campaign_id;channel;spend_usd;ad_sales_usd;roas;cpa_usd;orders（广告看板，无成本字段）',
 'AS-34':'dt;channel;orders;gmv_usd;refund_amt_usd;net_revenue_usd;aov_usd;return_rate（渠道日报，无成本字段）',
 'AS-38':'dt;store_id;channel;orders;revenue_cny;foot_traffic;conversion_rate（门店日报，无成本字段）',
}
hdrb = ['资产编号','资产名称','层级','字段清单']
asset_name = {a[0]: a[1] for a in W.DATA_ASSETS}
asset_layer = {a[0]: a[3] for a in W.DATA_ASSETS}
rowsb = [[k, asset_name.get(k,'—'), asset_layer.get(k,'—'), v] for k, v in ASSET_FIELDS.items()]
style_sheet(wsb, hdrb, rowsb, [10, 26, 8, 110],
 '棉朵BloomBaby · 附件03-B 关键资产字段清单',
 notes=['口径：字段清单为血缘追踪所需的字段级视图；成本链=AS-09→AS-27→AS-36→AS-41及AS-36→RPT-15、AS-09→RPT-14。'], freeze=4)
wb.save(os.path.join(ATT, '附件03_资产与报表消费清单.xlsx'))

# ============ 附件04 指标口径与消费方 ============
# (指标, 权威定义, 计算公式, 分母/口径, 权威数据资产, 权威来源)
METRICS = [
 ['毛利率','毛利/收入','(revenue_usd−cogs)/revenue_usd；其中cogs=unit_cost×units_sold','分母=revenue_usd','AS-36/财务毛利月报(RPT-15)','商品中心/财务法务部'],
 ['商品成本COGS','已售商品成本','unit_cost×units_sold','—','AS-36','财务法务部'],
 ['库存成本','库存持有成本估值','avg(unit_cost)×stock_qty','—','AS-36/AS-23','供应链中心'],
 ['促销毛利校验','促销价毛利率下限校验','(promo_price−landed_cost)/promo_price≥毛利底线','分母=promo_price','AS-09/AS-27','商品中心'],
 ['定价底价','SKU最低定价','landed_cost×(1+margin_floor)','—','AS-09/AS-27','商品中心'],
 ['GMV','商品交易总额（订单口径）','SUM(订单金额)含税含运费不扣退款','—','AS-34','海外运营中心'],
 ['净收入','渠道经营净收入口径','GMV−退款−平台佣金−履约费','—','AS-34','海外运营中心'],
 ['结算净收入','财务结算净额','渠道结算单net_settlement合计','—','AS-35','财务法务部'],
 ['退货率(订单)','退货订单占比','退货订单数/总订单数','分母=订单数','AS-34','商品中心'],
 ['动销率','近30天有销量SKU占比','有销量SKU数/可售SKU数','窗口=近30天滚动','AS-36','商品中心'],
 ['客单价AOV','平均订单金额','GMV/订单数','—','AS-34','海外运营中心'],
 ['ROAS','广告支出回报','广告归因销售额/广告花费','—','AS-37','品牌营销中心'],
 ['CSAT','客户满意度均值','工单csat平均','—','AS-26','客服条线'],
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '指标口径'
hdr5 = ['指标名称','权威定义','计算公式','分母/统计口径','权威数据资产','权威来源']
style_sheet(ws, hdr5, METRICS, [16, 34, 60, 26, 26, 22],
 '棉朵BloomBaby · 附件04 指标口径与消费方（13项，2025Q4版）',
 notes=['口径：①本表为指标口径唯一权威来源；②"计算公式"含成本字段（unit_cost/cogs/landed_cost）的指标即与成本链相关，是否受影响由公式判定；③动销率取自AS-36但不含成本字段。'], freeze=4)
wb.save(os.path.join(ATT, '附件04_指标口径与消费方.xlsx'))

# ============ 附件05 字段变更申请单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '变更申请'
hdr6 = ['项目','内容']
chg = [
 ['变更编号','CR-2025-11-001'],
 ['变更类型','字段拆分+口径统一（结构性变更）'],
 ['申请部门','商品中心（吴桐）+ 财务法务部（周婷）联合发起'],
 ['审批状态','数据治理委员会已原则通过，待血缘影响评估后实施'],
 ['变更对象','AS-09 ERP商品主数据 成本字段 cost_price'],
 ['现状问题','cost_price口径混用：约1,150个SKU按"含头程物流+关税到岸成本"录入，约780个SKU按"纯采购FOB成本"录入，两套口径混用导致毛利率/COGS/定价底价失真，Q4定价校验误报率上升'],
 ['变更内容','①将cost_price拆分为cost_fob（采购成本FOB）、freight_inbound（头程物流）、duty_tax（关税）三字段；②新增landed_cost=cost_fob+freight_inbound+duty_tax作为统一成本口径；③下游成本消费字段统一改用landed_cost口径'],
 ['变更范围','AS-09全部在售SKU（约1,930个），含历史成本数据重述'],
 ['生效要求','2025-12-01前完成字段迁移、下游口径切换、历史数据重述与双跑校验'],
 ['评估要求','数据治理委员会要求：沿字段级血缘（附件02）评估对下游资产、报表、指标的影响范围，识别未登记链路风险，给出迁移与重述建议（LT-01~06）'],
 ['风险提示','RPT-14价格监控直连AS-09无作业支撑；历史DWS/BI成本数据需按新口径重述，否则毛利率趋势断裂'],
]
style_sheet(ws, hdr6, chg, [16, 120],
 '棉朵BloomBaby · 附件05 字段变更申请单 CR-2025-11-001',
 notes=['口径：①cost_price拆分后三字段与landed_cost为新口径；②下游unit_cost/cogs/gross_margin_rate等派生字段须以landed_cost为成本基准重述；③1,150/780/1,930为申请单给定值，非血缘推导结果。'], freeze=2)
wb.save(os.path.join(ATT, '附件05_字段变更申请单.xlsx'))

# ============ 影响分析复算（脚本正向遍历） ============
# 变更源字段：AS-09.cost_price（拆分后 landed_cost 为统一成本基准）
# 建立字段级邻接：src(asset.field) -> [(tgt_asset, tgt_field, job)]
adj = {}
for e in EDGES:
    src_key = (e[1], e[2]); tgt = (e[4], e[5])
    adj.setdefault(src_key, []).append((tgt[0], tgt[1], e[3]))

# LT-04 资产内派生：变更字段计算得出的同资产字段视为受影响并继续传导
# AS-36: cogs=unit_cost×units_sold；gross_margin_rate=(revenue_usd−cogs)/revenue_usd
DERIVES = {
    ('AS-36','unit_cost'): [('AS-36','cogs'), ('AS-36','gross_margin_rate')],
}
for k, v in DERIVES.items():
    adj.setdefault(k, []).extend([(a, f, '资产内派生') for a, f in v])

# 正向遍历：从 AS-09.cost_price 出发
impacted_assets = set()
impacted_asset_fields = set()
visited = set()
stack = [('AS-09','cost_price')]
while stack:
    cur = stack.pop()
    if cur in visited: continue
    visited.add(cur)
    a, f = cur
    impacted_asset_fields.add(cur)
    for (ta, tf, job) in adj.get(cur, []):
        impacted_assets.add(ta)
        stack.append((ta, tf))

print('visited fields:', sorted(visited))
print('impacted assets:', sorted(impacted_assets))

# 报表影响：消费字段命中成本链字段（含资产内派生字段）
REPORT_CONSUME = {r[0]: (r[2], [x.strip() for x in r[3].split(';')]) for r in REPORTS}
impacted_reports = []
for rid, (asset, fields) in REPORT_CONSUME.items():
    hit = [f for f in fields if (asset, f) in impacted_asset_fields]
    if hit:
        impacted_reports.append((rid, asset, hit))
print('impacted reports:', impacted_reports)

# 指标影响：公式含成本字段
COST_TERMS = ['unit_cost','cogs','landed_cost','cost_price','gross_margin']
impacted_metrics = []
for m in METRICS:
    formula = m[2]
    if any(t in formula for t in COST_TERMS):
        impacted_metrics.append(m[0])
print('impacted metrics:', impacted_metrics)

# ============ deliverable 《字段变更血缘影响分析报告》 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '变更与影响总览'
hdrd = ['项目','内容']
ov = [
 ['变更编号','CR-2025-11-001'],
 ['变更对象','AS-09 ERP商品主数据 cost_price 拆分为 cost_fob/freight_inbound/duty_tax + landed_cost'],
 ['核查基准日','2025-11-10'],
 ['血缘追踪方向','正向血缘：从AS-09.cost_price沿字段级血缘遍历至消费终端（LT-02）'],
 ['影响资产数','3个中间层资产（AS-27/AS-36/AS-41）+变更源AS-09'],
 ['影响报表数','3份（RPT-03商品分析看板/RPT-14价格监控看板/RPT-15财务毛利月报）'],
 ['影响指标数','5项（毛利率/商品成本COGS/库存成本/促销毛利校验/定价底价）'],
 ['未登记链路风险','1条（RPT-14直连AS-09无作业支撑）'],
 ['不受影响报表','其余12份报表消费字段不含成本链字段，其中RPT-07已停用'],
 ['结论','成本字段变更影响范围可控但须覆盖3资产+3报表+5指标，并重述历史成本数据'],
]
style_sheet(ws, hdrd, ov, [20, 120],
 '字段变更血缘影响分析报告·变更与影响总览', freeze=2)

ws2 = wb.create_sheet('血缘追踪图谱')
hdrg = ['层级','资产/终端','字段','上游来源','转换/口径','是否受影响']
graph = [
 ['L0 变更源','AS-09 ERP商品主数据','cost_price→cost_fob/freight_inbound/duty_tax/landed_cost','采购/供应商录入','拆分+新增landed_cost=fob+freight+duty','变更源'],
 ['L1 ODS','AS-27 ods_sku_master','cost_price/landed_cost','AS-09.cost_price等','JOB-E07直传','受影响'],
 ['L2 DWS','AS-36 dws_sku_daily','unit_cost','AS-27.cost_price/landed_cost','JOB-E23按SKU加权均值','受影响'],
 ['L2 DWS','AS-36 dws_sku_daily','cogs','AS-36.unit_cost','资产内派生=unit_cost×units_sold','受影响(派生)'],
 ['L2 DWS','AS-36 dws_sku_daily','gross_margin_rate','AS-36.unit_cost+revenue_usd','资产内派生=(revenue−cogs)/revenue','受影响(派生)'],
 ['L3 BI','AS-41 商品分析看板','unit_cost/gross_margin_rate','AS-36.unit_cost/gross_margin_rate','JOB-E33直传','受影响'],
 ['终端','RPT-03 商品分析看板','unit_cost;gross_margin_rate','AS-41','报表取数','受影响'],
 ['终端','RPT-15 财务毛利月报','unit_cost;cogs;gross_margin_rate','AS-36','报表取数(DWS层)','受影响'],
 ['终端','RPT-14 价格监控看板','cost_price','AS-09','直连源资产，无作业(未登记)','受影响+未登记风险'],
 ['对照·收入','AS-36/AS-41','revenue_usd','AS-29.net_amt_usd','JOB-E23聚合/JOB-E33直传','不受影响(独立分支)'],
 ['对照·价格','AS-27/AS-36/AS-41','price_usd/unit_price','AS-09.price_usd','JOB-E07/E23/E33','不受影响'],
]
style_sheet(ws2, hdrg, graph, [12, 30, 40, 34, 40, 26],
 '字段变更血缘影响分析报告·字段级血缘追踪图谱（成本链正向遍历）',
 notes=['口径：正向血缘自AS-09.cost_price出发；"受影响(派生)"=资产内由unit_cost计算的字段（LT-04）；对照组展示收入/价格独立分支不受影响。'], freeze=4)

ws3 = wb.create_sheet('影响资产清单')
hdr3 = ['资产编号','资产名称','层级','受影响字段','影响路径','迁移要求']
imp_assets = [
 ['AS-09','ERP商品主数据','源','cost_price→cost_fob/freight_inbound/duty_tax/landed_cost','变更源','字段拆分+新增landed_cost；历史成本重述'],
 ['AS-27','ods_sku_master','ODS','cost_price/landed_cost','AS-09→JOB-E07','JOB-E07字段映射由cost_price改为landed_cost口径'],
 ['AS-36','dws_sku_daily','DWS','unit_cost;cogs;gross_margin_rate','AS-27→JOB-E23','unit_cost改按landed_cost重算；cogs/gross_margin_rate随之重述'],
 ['AS-41','商品分析看板指标表','BI','unit_cost;gross_margin_rate','AS-36→JOB-E33','JOB-E33字段映射同步切换landed_cost口径'],
]
style_sheet(ws3, hdr3, imp_assets, [10, 24, 8, 46, 22, 60],
 '字段变更血缘影响分析报告·影响资产清单（4项含变更源）', freeze=4)

ws4 = wb.create_sheet('影响报表清单')
hdr4 = ['报表编号','报表名称','消费资产','命中字段','影响说明','处置建议']
imp_rep = [
 ['RPT-03','商品分析-动销看板','AS-41','unit_cost;gross_margin_rate','毛利率与单位成本列口径切换','JOB-E33切换后自动更新；历史看板数据重述'],
 ['RPT-14','价格监控看板','AS-09','cost_price','直连ERP源资产展示成本价','未登记链路：须补登作业或改经AS-27取数；cost_price拆分后三列展示'],
 ['RPT-15','财务毛利月报','AS-36','unit_cost;cogs;gross_margin_rate','财务毛利核心报表','月末重跑JOB-E23/E33并重述当月毛利'],
]
style_sheet(ws4, hdr4, imp_rep, [10, 24, 10, 40, 40, 56],
 '字段变更血缘影响分析报告·影响报表清单（3份）', freeze=4)

ws5 = wb.create_sheet('影响指标清单')
hdr5 = ['指标名称','计算公式','成本依赖','权威资产','影响说明']
imp_met = [
 ['毛利率','(revenue_usd−cogs)/revenue_usd；cogs=unit_cost×units_sold','unit_cost→landed_cost','AS-36/RPT-15','分子分母均受影响，毛利率数值将变化'],
 ['商品成本COGS','unit_cost×units_sold','unit_cost→landed_cost','AS-36','成本基准切换，COGS重述'],
 ['库存成本','avg(unit_cost)×stock_qty','unit_cost→landed_cost','AS-36/AS-23','库存估值随成本口径变化'],
 ['促销毛利校验','(promo_price−landed_cost)/promo_price≥毛利底线','landed_cost','AS-09/AS-27','校验基准由混合口径统一为landed_cost'],
 ['定价底价','landed_cost×(1+margin_floor)','landed_cost','AS-09/AS-27','底价计算统一成本口径'],
]
style_sheet(ws5, hdr5, imp_met, [18, 56, 26, 20, 44],
 '字段变更血缘影响分析报告·影响指标清单（5项）', freeze=4)

ws6 = wb.create_sheet('未登记链路风险')
hdr6 = ['风险编号','位置','问题','影响','处置建议']
risk = [
 ['RSK-01','RPT-14→AS-09','价格监控看板直连ERP源资产，无ETL作业支撑（未登记链路，LT-05）','cost_price拆分后该报表不会随JOB-E07自动更新，存在口径滞后/断更风险','变更前须补登血缘或改经AS-27.landed_cost取数；列入P0整改'],
]
style_sheet(ws6, hdr6, risk, [10, 18, 70, 50, 56],
 '字段变更血缘影响分析报告·未登记链路风险（1条）', freeze=4)

ws7 = wb.create_sheet('迁移与重述建议')
hdr7 = ['优先级','事项','责任方','时限','说明']
sug = [
 ['P0','RPT-14补登血缘或改经AS-27取数','商品中心+葛朗台','变更前（2025-11-30）','未登记链路不随作业更新，成本拆分后必断'],
 ['P0','JOB-E07字段映射由cost_price切换为landed_cost','葛朗台','2025-12-01','下游统一成本基准'],
 ['P0','AS-36/AS-41历史成本字段按landed_cost重述','葛朗台+财务法务部','2025-12-01','否则毛利率趋势断裂'],
 ['P1','RPT-15财务毛利月报重跑JOB-E23/E33并重述当月','财务法务部','2025-12-05','月末结账前完成'],
 ['P1','RPT-03商品看板口径切换验证','商品中心','2025-12-05','双跑比对新旧毛利率'],
 ['P1','促销毛利校验/定价底价规则更新为landed_cost','商品中心','2025-12-10','校验基准统一'],
 ['P2','库存成本估值重估与披露','供应链中心+财务法务部','2025-12-15','存货跌价/成本计价影响'],
 ['P2','字段级血缘台账同步更新（新增三字段+landed_cost边）','数据治理委员会','2025-12-15','LT-01登记要素补齐'],
]
style_sheet(ws7, hdr7, sug, [8, 56, 26, 20, 56],
 '字段变更血缘影响分析报告·迁移与重述建议', freeze=4)

ws8 = wb.create_sheet('汇总统计')
hdr8 = ['维度','数量','说明']
srows = [
 ['变更源字段','1','AS-09.cost_price'],
 ['影响中间层资产','3','AS-27(ODS)/AS-36(DWS)/AS-41(BI)，另含变更源AS-09'],
 ['影响报表','3','RPT-03/RPT-14/RPT-15'],
 ['不受影响在用报表','11','消费字段不含成本链（RPT-07已停用另计）'],
 ['影响指标','5','毛利率/COGS/库存成本/促销毛利校验/定价底价'],
 ['不受影响指标','8','GMV/净收入/结算净收入/退货率/动销率/AOV/ROAS/CSAT'],
 ['未登记链路风险','1','RPT-14直连AS-09'],
 ['受影响字段','7','AS-09.cost_price；AS-27.cost_price；AS-36.unit_cost/cogs/gross_margin_rate；AS-41.unit_cost/gross_margin_rate'],
]
style_sheet(ws8, hdr8, srows, [20, 10, 90],
 '字段变更血缘影响分析报告·汇总统计', freeze=4)

ws9 = wb.create_sheet('口径说明')
notes9 = [
 '1. 核查范围：附件02字段级血缘登记表（11条资产间边）+附件03报表消费字段（15份）+附件04指标口径（13项）+附件05变更申请单；基准日2025-11-10。',
 '2. 追踪方法：自AS-09.cost_price出发沿作业边正向遍历（LT-02），资产内派生字段按LT-04传导（AS-36.cogs/gross_margin_rate由unit_cost派生）。',
 '3. 影响判定：报表消费字段命中受影响字段即判定受影响（LT-03）；指标公式含成本字段即判定受影响；未登记直连链路单列风险（LT-05）。',
 '4. 关键结果：影响资产3个中间层+变更源；影响报表3份；影响指标5项；未登记链路风险1条（RPT-14）。',
 '5. 收入/价格/SKU分支与成本分支在AS-36汇合但字段独立，故revenue_usd/unit_price等不受本次成本变更影响。',
 '6. 本报告为变更前影响评估，不含成本数值重算；历史重述金额须在实施阶段另行测算。',
]
for i, n in enumerate(notes9, 1):
    ws9.cell(i, 1, n).alignment = __import__('openpyxl').styles.Alignment(wrap_text=True, vertical='top')
ws9.column_dimensions['A'].width = 130
wb.save(os.path.join(DEL, '字段变更血缘影响分析报告.xlsx'))

json.dump(dict(
    impacted_assets=sorted(impacted_assets),
    impacted_reports=[r[0] for r in impacted_reports],
    impacted_metrics=impacted_metrics,
    impacted_asset_fields=sorted([list(x) for x in impacted_asset_fields]),
), open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1)
print('deliverable + derived.json written')
