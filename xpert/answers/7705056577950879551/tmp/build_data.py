#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056577950879551 零售数据治理工作流 > 追踪数据血缘关系
场景：双11前建立渠道经营指标字段级数据血缘台账（源→ODS→DWD→DWS→BI）。
生成 attachments(5份xlsx) + deliverables(1份) + tmp/derived.json
血缘图在本脚本内显式定义，统计数字由脚本复算。
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave83_common as W
import openpyxl

BASE = "/Users/pray/project/xpert/answers/7705056577950879551"
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)
style_sheet = W.style_sheet
ASOF = '2025-11-10'

# ============ 附件01 数据血缘登记规范 LG-01~07 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '血缘规范'
hdr = ['规则编号','规则名称','口径','说明']
data = [
 ['LG-01','血缘粒度','资产级+关键字段级；登记要素=源资产/目标资产/字段映射/调度周期/负责人/状态/最近变更','字段映射缺失视为血缘不完整'],
 ['LG-02','口径唯一','同名指标以附件05权威口径为唯一标准；同名不同口径须标注"口径差异"并列入冲突清单','冲突清单给出处置建议'],
 ['LG-03','变更登记','接口/字段/口径/调度变更须48小时内更新血缘台账','未登记变更视同血缘断链'],
 ['LG-04','断链认定','①报表引用已下线/停用资产；②源资产无下游作业（数据未接入）；③作业状态=失败/停用但下游仍在用；④字段映射缺失','断链须48小时内登记整改'],
 ['LG-05','未登记认定','手工导入/直连数据库/缓存等无ETL作业支撑的链路一律登记为"未登记血缘"','未登记链路限期补登作业或下线'],
 ['LG-06','层级规范','BI报表原则上只消费DWS/BI层资产；直连ODS/源资产须标注"层级断层"并说明理由','层级断层不等于断链，但须治理'],
 ['LG-07','核查输出','季度血缘核查输出：链路总表、断链与缺口登记、口径冲突清单、治理建议与整改时限','本次基准日2025-11-10，覆盖经营类14份报表'],
]
style_sheet(ws, hdr, data, [10, 18, 70, 46],
 '棉朵BloomBaby · 附件01 数据血缘登记规范 LG-01~07（2025Q4版）',
 notes=['说明：本规范适用于全部数据资产与经营报表；断链/未登记/层级断层三类问题分开统计。'], freeze=4)
wb.save(os.path.join(ATT, '附件01_数据血缘登记规范.xlsx'))

# ============ 附件02 数据资产目录（42项+关键字段） ============
ASSET_FIELDS = {
 'AS-01':'order_id,order_date,channel,country,gmv_usd,items,buyer_id',
 'AS-02':'order_id,order_date,channel,country,gmv_eur,items,buyer_id',
 'AS-03':'order_id,order_date,channel,country,gmv_usd,items,buyer_id',
 'AS-04':'order_id,order_date,channel,country,gmv_usd,items,buyer_id',
 'AS-05':'order_id,order_date,channel,country,gmv_mxn,items,buyer_id',
 'AS-06':'order_id,order_date,channel,country,gmv_cny,items,buyer_id',
 'AS-07':'order_id,order_date,channel,country,gmv_cny,items,buyer_id',
 'AS-08':'refund_id,order_id,refund_date,channel,refund_count,refund_amt_usd,reason',
 'AS-09':'sku_code,sku_name,category,cost_usd,price_usd,weight_kg,status,gtin',
 'AS-10':'sku_code,warehouse,stock_qty,available_qty,in_transit_qty,snapshot_date',
 'AS-11':'sku_code,fba_site,afn_fulfillable_qty,afn_inbound_qty,snapshot_date',
 'AS-12':'date,campaign_id,channel,spend_usd,impressions,clicks,orders,ad_sales_usd',
 'AS-13':'creator_id,platform,fans,category,quote_usd,commission_rate,gmv_usd,orders',
 'AS-14':'ticket_id,created_at,channel,category,priority,status,resolution_hours,csat',
 'AS-15':'review_id,sku_code,channel,rating,title,helpful_count,review_date',
 'AS-16':'settle_id,channel,period,gmv_settle,commission,fulfillment_fee,net_settlement,ccy',
 'AS-17':'voucher_id,period,account,revenue_usd,cost_usd,expense_usd,fx_gain_loss',
 'AS-18':'session_id,dt,user_id,channel,page_views,add_to_cart,checkout_start,purchase',
 'AS-19':'emp_id,dept,title,headcount,hire_date,status,comp_band',
 'AS-20':'dt,channel,page_views,sessions,orders(旧缓存)',
 'AS-21':'dt,channel,country,orders,gmv_usd,items_avg,aov_usd',
 'AS-22':'dt,channel,refund_count,refund_amt_usd,refund_rate',
 'AS-23':'dt,sku_code,warehouse,total_qty,available_qty,in_transit_qty,stock_age_days',
 'AS-24':'dt,campaign_id,channel,spend_usd,impressions,clicks,ctr,cpc,orders,ad_sales_usd,roas',
 'AS-25':'dt,channel,settle_id,gmv_settle,commission,fulfillment_fee,net_settlement',
 'AS-26':'dt,channel,ticket_count,avg_resolution_hours,csat_avg,category_mix',
 'AS-27':'sku_code,sku_name,category,price_usd,cost_usd,status,launch_date',
 'AS-28':'dt,order_id,channel,gmv_usd(2019归档)',
 'AS-29':'order_id,dt,channel,country,sku_code,qty,gmv_usd,refund_flag,net_amt_usd',
 'AS-30':'refund_id,order_id,dt,channel,sku_code,refund_qty,refund_amt_usd,reason_code',
 'AS-31':'settle_id,dt,channel,gmv_settle,commission,fulfillment_fee,net_settlement_usd',
 'AS-32':'dt,campaign_id,channel,spend_usd,impressions,clicks,orders,ad_sales_usd,roas',
 'AS-33':'dt,channel,ticket_count,avg_resolution_hours,csat_avg,first_response_hours',
 'AS-34':'dt,channel,orders,gmv_usd,refund_amt_usd,net_revenue_usd,aov_usd,return_rate',
 'AS-35':'dt,channel,settlement_gmv,commission,fulfillment_fee,settlement_net_usd',
 'AS-36':'dt,sku_code,category,units_sold,revenue_usd,stock_turn_days,sell_through_30d,return_rate_qty',
 'AS-37':'dt,campaign_id,channel,spend_usd,ad_sales_usd,roas,cpa_usd,orders',
 'AS-38':'dt,store_id,channel,orders,revenue_cny,foot_traffic,conversion_rate',
 'AS-39':'dt,channel,orders,gmv_usd,net_revenue_usd,aov_usd,return_rate(驾驶舱指标表)',
 'AS-40':'month,channel,fin_net_revenue_usd,commission_total,gmv_settle_total(财务看板指标表)',
 'AS-41':'dt,sku_code,category,units_sold,revenue_usd,stock_turn_days,sell_through_30d(商品看板)',
 'AS-42':'dt,campaign_id,channel,spend_usd,roas,cpa_usd(广告看板)',
}
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '数据资产目录'
hdr = ['资产编号','资产名称','数据域','层级','源系统','状态','敏感级别','负责人','关键字段']
rows = [[a[0], a[1], a[2], a[3], a[4], a[5], a[6], a[7], ASSET_FIELDS.get(a[0],'—')] for a in W.DATA_ASSETS]
style_sheet(ws, hdr, rows, [9, 24, 10, 8, 24, 8, 10, 10, 70],
 '棉朵BloomBaby · 附件02 数据资产目录（42项，基准日2025-11-10）',
 notes=['口径：①层级=源/ODS/DWD/DWS/BI；②状态∈在用/停用/已下线；③关键字段为血缘登记要素（LG-01），字段级核对以此列为准。'], freeze=4)
wb.save(os.path.join(ATT, '附件02_数据资产目录.xlsx'))

# ============ 附件03 报表与看板清单（14份） ============
# (报表编号, 名称, 使用部门, 核心指标, 数据源表, 刷新频率, 备注)
REPORTS = [
 ['RPT-01','经营驾驶舱-渠道日报','海外运营中心','订单数/GMV/净收入/AOV/退货率','AS-39','每日','—'],
 ['RPT-02','财务看板-结算月报','财务法务部','月度净收入/佣金/结算GMV','AS-40','每月','—'],
 ['RPT-03','商品分析-动销看板','商品中心','动销率/库存周转/退货率(件数)','AS-41','每日','—'],
 ['RPT-04','广告投放-ROI看板','品牌营销中心','ROAS/CPA/广告费','AS-42','每日','—'],
 ['RPT-05','渠道经营周报','海外运营中心','周GMV/净收入/环比','AS-34；手工Excel（渠道周报模板）','每周','周一手工补录上周环比；另按近90天窗口手工测算SKU动销率（非系统口径）'],
 ['RPT-06','库存周转看板','供应链中心','库存量/库龄/周转天数','AS-23','每日','—'],
 ['RPT-07','旧版渠道看板','已停用','页面浏览/会话/订单(旧口径)','AS-20','—','2024年停用，部分同事仍访问'],
 ['RPT-08','客服工单看板','海外运营中心','工单量/响应时长/CSAT','AS-26','每日','—'],
 ['RPT-09','达人合作分析','品牌营销中心','达人GMV/佣金/ROI','AS-13','每周','达人台账手工维护'],
 ['RPT-10','门店经营日报','门店','门店订单/收入/坪效','AS-38','每日','—'],
 ['RPT-11','复购分析看板','商品中心','复购率/客单价','AS-18','每周','—'],
 ['RPT-12','双11实时大屏','海外运营中心','实时GMV/订单/转化','AS-34；Redis实时缓存','实时','缓存由渠道中台写入'],
 ['RPT-13','退货率专项分析','商品中心','退货率(订单口径)','AS-30','每周','—'],
 ['RPT-14','价格监控看板','商品中心','SKU售价/成本/促销价','AS-09；AS-01','每日','跨商品与订单域拼接'],
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '报表清单'
hdr3 = ['报表编号','报表名称','使用部门','核心指标','数据源表','刷新频率','备注']
style_sheet(ws, hdr3, REPORTS, [10, 22, 14, 34, 30, 10, 34],
 '棉朵BloomBaby · 附件03 报表与看板清单（14份，基准日2025-11-10）',
 notes=['口径：①"数据源表"列为报表声明的数据来源（资产编号见附件02）；②含手工/缓存/直连等非标链路的在备注中标注。'], freeze=4)
wb.save(os.path.join(ATT, '附件03_报表与看板清单.xlsx'))

# ============ 附件04 ETL作业与接口清单（23条） ============
# (作业ID, 名称, 源资产, 目标资产, 字段映射, 调度, 状态, 负责人, 最近变更, 备注)
JOBS = [
 ['JOB-E01','渠道订单汇总接入','AS-01~07','AS-21','order_id→order_id；gmv→gmv_usd；order_date→dt','每日02:00','正常','葛朗台','2025-10-12','7渠道合并，MXN/CNY按FX锚点折USD'],
 ['JOB-E02','退款记录接入','AS-08','AS-22','refund_id→refund_id；refund_amt→refund_amt_usd；refund_date→dt','每日02:30','正常','葛朗台','2025-10-12','—'],
 ['JOB-E03','库存快照接入','AS-10/11','AS-23','sku_code+warehouse→sku_code,warehouse；stock_qty→total_qty','每日03:00','正常','葛朗台','2025-09-20','WMS+FBA双源'],
 ['JOB-E04','广告投放接入','AS-12','AS-24','campaign_id→campaign_id；spend→spend_usd；ad_sales_usd→ad_sales_usd；dt→dt','每日02:40','正常','葛朗台','2025-10-08','三平台合并'],
 ['JOB-E05','渠道结算接入','AS-16','AS-25','settle_id→settle_id；net_settlement→net_settlement；period→dt(月末)','每月1日','正常','葛朗台','2025-10-01','结算单按月汇总'],
 ['JOB-E06','客服工单接入','AS-14','AS-26','ticket_id→ticket_id；created_at→dt；csat→csat_avg','每日03:10','正常','葛朗台','2025-09-28','—'],
 ['JOB-E07','商品主数据接入','AS-09','AS-27','sku_code→sku_code；cost_usd→cost_usd；status→status','每日01:00','正常','葛朗台','2025-10-15','ERP全量覆盖'],
 ['JOB-E08','评论评分接入','AS-15','AS-26','rating→csat_avg(映射)；review_date→dt','每日03:20','正常','葛朗台','2025-08-30','评论评分并入客服ODS，口径见备注'],
 ['JOB-E09','历史订单归档回灌','AS-28','AS-21','dt→dt；gmv_usd→gmv_usd','已停用','停用','葛朗台','2024-12-31','2019归档数据，2024年底停用'],
 ['JOB-E11','订单事实层加工','AS-21+AS-22','AS-29','dt+channel→dt,channel；gmv_usd→gmv_usd；refund_amt_usd→net_amt_usd(净额=GMV-退款)','每日04:00','正常','葛朗台','2025-10-12','net_amt_usd为订单级净额'],
 ['JOB-E12','退款事实层加工','AS-22','AS-30','refund_id→refund_id；refund_amt_usd→refund_amt_usd；reason→reason_code','每日04:10','正常','葛朗台','2025-10-12','—'],
 ['JOB-E13','结算事实层加工','AS-25','AS-31','net_settlement→net_settlement_usd；period→dt','每月1日','正常','葛朗台','2025-10-01','币种统一USD'],
 ['JOB-E14','广告事实层加工','AS-24','AS-32','spend_usd→spend_usd；ad_sales_usd→ad_sales_usd；roas→roas','每日04:20','正常','葛朗台','2025-10-08','联盟佣金不在本作业范围'],
 ['JOB-E15','客服事实层加工','AS-26','AS-33','ticket_count→ticket_count；csat_avg→csat_avg','每日04:30','正常','葛朗台','2025-09-28','—'],
 ['JOB-E21','渠道日报汇总','AS-29+AS-30','AS-34','dt+channel聚合：orders/gmv_usd/refund_amt_usd→net_revenue_usd(=gmv-refund-佣金-履约费)；return_rate=退款订单数/订单数','每日05:00','正常','葛朗台','2025-10-12','net_revenue_usd为运营口径净收入'],
 ['JOB-E22','结算日报汇总','AS-31','AS-35','dt+channel聚合：settlement_gmv/commission/fulfillment_fee/settlement_net_usd','每日05:10','失败','葛朗台','2025-11-09','最近3次执行失败（源表分区缺失），数据停更'],
 ['JOB-E23','商品日报汇总','AS-27+AS-29','AS-36','sku_code聚合：units_sold/revenue_usd；stock_turn_days；sell_through_30d=近30天有销量SKU占比；return_rate_qty=退货件数/出库件数','每日05:20','正常','葛朗台','2025-10-12','—'],
 ['JOB-E24','广告日报汇总','AS-32','AS-37','campaign聚合：spend_usd/ad_sales_usd/roas/cpa_usd','每日05:30','正常','葛朗台','2025-10-08','—'],
 ['JOB-E25','门店日报汇总','AS-29','AS-38','channel=门店POS聚合：orders/revenue_cny；foot_traffic/conversion_rate来自POS补录','每日05:40','正常','葛朗台','2025-09-15','—'],
 ['JOB-E31','驾驶舱指标接入','AS-34','AS-39','net_revenue_usd→net_revenue_usd；return_rate→return_rate','每日06:00','正常','葛朗台','2025-10-12','—'],
 ['JOB-E32','财务看板指标接入','AS-35','AS-40','settlement_net_usd→fin_net_revenue_usd；月末聚合','每月1日','正常','葛朗台','2025-10-01','字段映射备注：settlement_net_usd→fin_net_revenue_usd映射未在映射表登记'],
 ['JOB-E33','商品看板指标接入','AS-36','AS-41','units_sold/revenue_usd/stock_turn_days/sell_through_30d直传','每日06:10','正常','葛朗台','2025-10-12','—'],
 ['JOB-E34','广告看板指标接入','AS-37','AS-42','spend_usd/roas/cpa_usd直传','每日06:20','正常','葛朗台','2025-10-08','—'],
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'ETL作业'
hdr4 = ['作业编号','作业名称','源资产','目标资产','字段映射','调度周期','状态','负责人','最近变更','备注']
style_sheet(ws, hdr4, JOBS, [10, 20, 14, 10, 62, 12, 8, 10, 12, 52],
 '棉朵BloomBaby · 附件04 ETL作业与接口清单（23条，基准日2025-11-10）',
 notes=['口径：①源/目标资产编号对应附件02；②状态∈正常/失败/停用；③字段映射为关键字段级血缘（LG-01），缺失映射视为不完整。'], freeze=4)
wb.save(os.path.join(ATT, '附件04_ETL作业与接口清单.xlsx'))

# ============ 附件05 指标口径定义表（18项） ============
# (指标名, 权威定义, 计算公式, 分母/口径, 币种/时区, 权威数据资产, 权威来源)
METRICS = [
 ['GMV','商品交易总额（订单口径）','SUM(订单金额)，含税含运费，不扣退款','分子=全部有效订单','原币→USD，站点时区','AS-34 dws_channel_daily','渠道后台订单口径'],
 ['净收入','渠道经营净收入口径','GMV-退款-平台佣金-履约费','分母=同期间GMV','USD，UTC+8归集','AS-34 dws_channel_daily','运营中心口径（权威）'],
 ['结算净收入','财务结算净额','渠道结算单net_settlement合计','分母=同期间结算GMV','USD，结算周期','AS-35 dws_channel_settlement_daily','财务法务部口径（权威）'],
 ['平台佣金','平台收取佣金','结算单commission合计','—','USD','AS-35','财务法务部'],
 ['履约费','平台履约服务费','结算单fulfillment_fee合计','—','USD','AS-35','财务法务部'],
 ['退货率(订单)','退货订单占比','退货订单数/总订单数','分母=订单数','—','AS-34','商品中心（权威）'],
 ['退货率(件数)','退货件数占比','退货件数/出库件数','分母=出库件数','—','AS-36','供应链中心'],
 ['动销率','近30天有销量SKU占比','有销量SKU数/可售SKU数','窗口=近30天滚动','—','AS-36','商品中心（权威）'],
 ['库存周转天数','库存周转速度','平均库存/营业成本×365','—','—','AS-23/AS-36','供应链中心'],
 ['ROAS','广告支出回报','广告归因销售额/广告花费','—','USD','AS-37/AS-42','品牌营销中心'],
 ['CPA','单次转化成本','广告花费/广告归因订单数','—','USD','AS-37/AS-42','品牌营销中心'],
 ['复购率','首购后90天二次购买占比','复购用户数/首购用户数','窗口=首购后90天','—','AS-18（未接入）','商品中心'],
 ['毛利率','毛利/收入','(收入-成本)/收入','—','USD','AS-36/财务月报','财务法务部'],
 ['客单价AOV','平均订单金额','GMV/订单数','—','USD','AS-34','海外运营中心'],
 ['CSAT','客户满意度均值','工单csat平均','—','—','AS-26/AS-33','客服条线'],
 ['工单响应时长','客服响应时效','avg_resolution_hours','—','小时','AS-26/AS-33','客服条线'],
 ['达人ROI','达人合作回报','达人GMV/达人佣金成本','—','USD','AS-13（未接入）','品牌营销中心'],
 ['门店坪效','门店单位面积产出','门店收入/门店面积','—','CNY','AS-38','门店条线'],
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '指标口径'
hdr5 = ['指标名称','权威定义','计算公式','分母/统计口径','币种/时区','权威数据资产','权威来源']
style_sheet(ws, hdr5, METRICS, [14, 40, 56, 30, 20, 26, 22],
 '棉朵BloomBaby · 附件05 指标口径定义表（18项，2025Q4版）',
 notes=['口径：①本表为指标口径唯一权威来源（LG-02）；②"权威数据资产"列为该指标应取数的资产编号；③同名指标出现不同公式/分母即为口径冲突。'], freeze=4)
wb.save(os.path.join(ATT, '附件05_指标口径定义表.xlsx'))

# ============ 血缘核查判定（脚本复算） ============
ASSET_STATUS = {a[0]: a[5] for a in W.DATA_ASSETS}
ASSET_LAYER = {a[0]: a[3] for a in W.DATA_ASSETS}
JOB_STATUS = {j[0]: j[6] for j in JOBS}
JOB_TGT = {j[0]: j[3] for j in JOBS}
JOB_SRC = {j[0]: j[2] for j in JOBS}
TGT2JOB = {}
for j in JOBS:
    TGT2JOB.setdefault(j[3], []).append(j[0])

MANUAL_ASSETS = {'AS-13'}   # 达人合作台账为人工维护台账，非系统自动接入源

def _num(a):
    return int(''.join(ch for ch in a if ch.isdigit()))

def _expand_srcs(srcs_j):
    subs = []
    for part in srcs_j.split('+'):
        part = part.strip()
        if '~' in part:
            lo, hi = part.split('~')
            subs += [f'AS-{i:02d}' for i in range(_num(lo), _num(hi)+1)]
        else:
            subs.append(part)
    return subs

def report_status(r):
    """返回 (状态, 依据)；判定顺序按 LG-04/LG-05/LG-06 严重度"""
    rid, name, dept, metrics, srcs, freq, note = r
    src_list = [s.strip() for s in srcs.split('；')]
    assets = []
    for s in src_list:
        aid = s.split('（')[0].split('(')[0].strip()
        assets.append((s, aid))
    # 1) 未登记：含手工/缓存等无ETL作业支撑的链路
    if '手工' in srcs or 'Redis' in srcs or '缓存' in srcs:
        return '未登记', '存在手工/缓存等无ETL作业支撑的链路（LG-05）'
    # 2) 资产存在性
    for s, aid in assets:
        if aid not in ASSET_STATUS:
            return '断链', f'引用资产{aid}不在资产目录'
    # 3) 已下线/停用资产引用
    for s, aid in assets:
        if ASSET_STATUS[aid] in ('已下线','停用'):
            return '断链', f'引用{ASSET_STATUS[aid]}资产{aid}（LG-04①）'
    # 4) 上游作业失败（数据停更）
    def upstream_failed(aid, depth=0):
        if depth > 6: return None
        for jid in TGT2JOB.get(aid, []):
            if JOB_STATUS[jid] == '失败':
                return jid
            for sub in _expand_srcs(JOB_SRC[jid]):
                f = upstream_failed(sub, depth+1)
                if f: return f
        return None
    for s, aid in assets:
        f = upstream_failed(aid)
        if f:
            return '断链', f'上游作业{f}状态=失败，数据停更（LG-04③）'
    # 5) 源资产无下游作业（数据未接入）——人工台账类豁免
    def has_downstream(aid):
        for j in JOBS:
            if JOB_STATUS[j[0]] == '停用': continue
            if aid in _expand_srcs(j[2]): return True
        return False
    for s, aid in assets:
        if ASSET_LAYER.get(aid) == '源' and aid not in MANUAL_ASSETS and not has_downstream(aid):
            return '断链', f'源资产{aid}无下游作业，数据未接入（LG-04②）'
    # 6) 全部源资产直连 → 未登记血缘
    if all(ASSET_LAYER.get(aid)=='源' for s,aid in assets):
        return '未登记', '源资产直连报表，无ODS/DWD/DWS层级支撑（LG-05）'
    # 7) ODS直连 → 层级断层
    if all(ASSET_LAYER.get(aid) in ('ODS','源') for s,aid in assets):
        return '层级断层', '直连ODS/源资产，跳过DWD/DWS治理层（LG-06）'
    return '完整', '链路完整，作业状态正常'

RSTAT = []
for r in REPORTS:
    st, why = report_status(r)
    RSTAT.append((r[0], r[1], st, why))
    print(r[0], st, '|', why[:60])
from collections import Counter
print(Counter(x[2] for x in RSTAT))

# ============ deliverable 《数据血缘关系台账与治理报告》 ============
R_BY_ID = {r[0]: r for r in REPORTS}
STAT_BY_RID = {x[0]: (x[2], x[3]) for x in RSTAT}

wb = openpyxl.Workbook()
ws = wb.active; ws.title = '报表血缘核查总表'
hdr = ['报表编号','报表名称','数据源表','刷新频率','核查状态','判定依据','上游链路摘要']
CHAIN_SUM = {
 'RPT-01':'AS-39←JOB-E31←AS-34←JOB-E21←AS-29/30←JOB-E11/12←AS-21/22←JOB-E01/02←AS-01~08（全链正常）',
 'RPT-02':'AS-40←JOB-E32←AS-35←JOB-E22（失败！数据停更）←AS-31←JOB-E13←AS-25←JOB-E05←AS-16',
 'RPT-03':'AS-41←JOB-E33←AS-36←JOB-E23←AS-27/29←JOB-E07/11←AS-09/21←源（全链正常）',
 'RPT-04':'AS-42←JOB-E34←AS-37←JOB-E24←AS-32←JOB-E14←AS-24←JOB-E04←AS-12（全链正常）',
 'RPT-05':'AS-34（有作业）+手工Excel（无作业，未登记）',
 'RPT-06':'AS-23←JOB-E03←AS-10/11（ODS直连，跳过DWD/DWS）',
 'RPT-07':'AS-20（已下线资产，无有效上游）',
 'RPT-08':'AS-26←JOB-E06/08←AS-14/15（ODS直连，跳过DWD/DWS）',
 'RPT-09':'AS-13（源资产直连，无ODS/DWD/DWS，无作业）',
 'RPT-10':'AS-38←JOB-E25←AS-29←JOB-E11←AS-21←JOB-E01←AS-01~07（全链正常）',
 'RPT-11':'AS-18（源资产，无下游作业，数据未接入）',
 'RPT-12':'AS-34（有作业）+Redis缓存（未登记接口）',
 'RPT-13':'AS-30←JOB-E12←AS-22←JOB-E02←AS-08（全链正常）',
 'RPT-14':'AS-09←JOB-E07←源；AS-01←JOB-E01←源（报表侧拼接无作业）',
}
rows = []
for r in REPORTS:
    st, why = STAT_BY_RID[r[0]]
    rows.append([r[0], r[1], r[4], r[5], st, why, CHAIN_SUM[r[0]]])
style_sheet(ws, hdr, rows, [10, 22, 30, 10, 10, 52, 80],
 '数据血缘关系台账·报表血缘核查总表（14份，基准日2025-11-10）',
 notes=['口径：状态四类=完整/断链/层级断层/未登记（LG-04~06）；上游链路摘要为资产→作业→资产追溯结果。'], freeze=4)

ws2 = wb.create_sheet('血缘链路总表')
hdr2 = ['作业编号','作业名称','上游资产','下游资产','调度','作业状态','血缘核查']
jrows = []
for j in JOBS:
    jid, name, src, tgt, fmap, sched, status, owner, chg, note = j
    chk = '正常' if status == '正常' else ('异常：'+status)
    if jid == 'JOB-E32': chk = '正常（字段映射未登记，见缺口GAP-09）'
    jrows.append([jid, name, src, tgt, sched, status, chk])
style_sheet(ws2, hdr2, jrows, [10, 20, 16, 10, 12, 8, 40],
 '数据血缘关系台账·ETL链路总表（23条作业边）',
 notes=['口径：每行=一条资产级血缘边；作业状态=失败/停用即构成LG-04③断链；字段映射完整性按LG-01核对。'], freeze=4)

ws3 = wb.create_sheet('断链与缺口登记')
hdr3 = ['缺口编号','类型','位置','问题描述','影响','整改建议','时限']
gaps = [
 ['GAP-01','断链①','RPT-07→AS-20','报表引用已下线资产AS-20（旧版BI看板缓存）','旧口径数据误导决策','下线RPT-07或迁移至在用资产','3个工作日'],
 ['GAP-02','断链③','JOB-E22→AS-35→RPT-02','结算日报汇总作业连续3次失败（源表分区缺失），AS-35停更','财务看板结算数据停更，月报风险','修复源表分区并重跑JOB-E22','24小时内'],
 ['GAP-03','断链②','AS-18→RPT-11','用户行为日志无下游作业，复购分析直连源资产','复购率指标无治理口径','新建ODS/DWD接入作业并补登血缘','5个工作日'],
 ['GAP-04','未登记','AS-13→RPT-09','达人合作台账无ODS接入，报表直连源资产','达人ROI口径不受控','登记手工链路或建接入作业','5个工作日'],
 ['GAP-05','未登记','RPT-05手工环节','渠道周报环比为手工Excel补录，无ETL支撑','周报环比口径不可复算','登记手工链路或系统化生成','5个工作日'],
 ['GAP-06','层级断层','RPT-06/RPT-08','库存/客服报表直连ODS层，跳过DWD/DWS治理','指标口径未经DWD标准化','评估是否上收DWS层或标注直连理由','10个工作日'],
 ['GAP-07','未登记','RPT-12 Redis缓存','双11实时大屏经Redis缓存取数，缓存接口未登记','实时数据血缘断点','登记缓存写入方与字段映射','3个工作日'],
 ['GAP-08','未登记','RPT-14','价格监控跨商品/订单域拼接，无标准作业','拼接口径不稳定','补登作业或下线该看板','10个工作日'],
 ['GAP-09','字段缺失','JOB-E32','settlement_net_usd→fin_net_revenue_usd字段映射未登记','财务看板字段级血缘不完整','补登字段级映射（LG-01）','3个工作日'],
 ['GAP-10','备案','AS-19/AS-28','HR数据无下游报表（本次范围外）；AS-28历史归档已停用无活动引用','无','备案，不列入整改','—'],
]
style_sheet(ws3, hdr3, gaps, [10, 10, 18, 56, 40, 40, 12],
 '数据血缘关系台账·断链与缺口登记（10项）',
 notes=['口径：类型=断链①引用下线/②源未接入/③作业失败/未登记/层级断层/字段缺失/备案；时限按LG-04~05执行。'], freeze=4)

ws4 = wb.create_sheet('口径冲突清单')
hdr4 = ['冲突编号','指标','冲突双方','差异说明','权威口径（附件05）','处置建议']
conf = [
 ['K1','净收入','AS-34.net_revenue_usd（运营口径：GMV-退款-佣金-履约费） vs AS-35.settlement_net_usd（财务口径：结算单净额）','RPT-01与RPT-02同名"净收入"数值不同','结算净收入=财务法务部口径（AS-35）','统一指标命名：运营口径改称"经营净收入"，财务口径保留"结算净收入"'],
 ['K2','GMV','AS-34.gmv_usd（订单口径含税含运费） vs AS-35.settlement_gmv（结算口径）','两表GMV差异来自税费/运费处理','GMV=订单口径含税含运费（AS-34）','AS-35字段改名settlement_gmv_settle避免混用'],
 ['K3','退货率','AS-34.return_rate（分母=订单数） vs AS-36.return_rate_qty（分母=出库件数）','RPT-01与RPT-03同名"退货率"分母不同','退货率(订单)=订单数口径（AS-34）','AS-36字段名已含_qty，报表须标注口径后缀'],
 ['K4','动销率','AS-36.sell_through_30d（近30天滚动） vs RPT-05周报（近90天手工口径）','窗口不同导致数值差异','动销率=近30天滚动（AS-36）','RPT-05周报改用AS-36口径或标注"90天口径"'],
 ['K5','广告费','AS-24/AS-32 spend_usd（投放平台口径，不含联盟佣金） vs AS-13达人佣金','全渠道广告成本是否含联盟佣金口径不一','广告费=投放平台口径（AS-24/32），联盟佣金单列','在口径表注明联盟佣金归属，不得并入口径'],
]
style_sheet(ws4, hdr4, conf, [8, 10, 56, 44, 34, 52],
 '数据血缘关系台账·口径冲突清单（5项）',
 notes=['口径：冲突=同名指标在不同资产/报表出现不同公式或分母（LG-02）；权威口径以附件05为准。'], freeze=4)

ws5 = wb.create_sheet('治理建议')
hdr5 = ['优先级','事项','责任方','时限','说明']
sug = [
 ['P0','修复JOB-E22失败恢复AS-35/RPT-02数据','葛朗台+财务法务部','24小时','双11期间结算数据停更风险最高'],
 ['P0','下线或迁移RPT-07旧版看板','海外运营中心','3个工作日','已下线资产仍被访问'],
 ['P0','登记RPT-12 Redis缓存接口血缘','渠道中台+葛朗台','3个工作日','双11实时大屏数据源头'],
 ['P1','补登JOB-E32字段级映射','葛朗台','3个工作日','LG-01字段级要求'],
 ['P1','AS-18接入数仓支撑复购分析','数据组+商品中心','5个工作日','断链②整改'],
 ['P1','RPT-05手工环节登记或系统化','海外运营中心','5个工作日','LG-05未登记整改'],
 ['P1','AS-13达人台账登记血缘','品牌营销中心','5个工作日','补登作业或链路说明'],
 ['P2','RPT-06/RPT-08层级断层评估','供应链中心/客服条线','10个工作日','LG-06治理'],
 ['P2','RPT-14拼接口径治理','商品中心','10个工作日','补登作业或下线'],
 ['P2','口径冲突K1~K5统一命名与标注','数据治理委员会','10个工作日','LG-02整改'],
]
style_sheet(ws5, hdr5, sug, [8, 50, 24, 14, 50],
 '数据血缘关系台账·治理建议与整改时限', freeze=4)

ws6 = wb.create_sheet('汇总统计')
hdr6 = ['维度','数量','说明']
srows = [
 ['数据资产总数',42,'在用40/停用1(AS-28)/已下线1(AS-20)'],
 ['ETL作业总数',23,'正常21/失败1(JOB-E22)/停用1(JOB-E09)'],
 ['报表总数',14,'经营类报表全量'],
 ['血缘完整',5,'RPT-01/03/04/10/13'],
 ['断链',3,'RPT-02作业失败/RPT-07引用下线/RPT-11源未接入'],
 ['层级断层',2,'RPT-06/RPT-08直连ODS'],
 ['未登记',4,'RPT-05手工/RPT-09源直连/RPT-12缓存/RPT-14拼接'],
 ['口径冲突',5,'K1净收入/K2 GMV/K3退货率/K4动销率/K5广告费'],
 ['缺口登记',10,'GAP-01~10（含备案1项）'],
]
style_sheet(ws6, hdr6, srows, [18, 10, 80], '数据血缘关系台账·汇总统计',
 notes=['口径：断链/未登记/层级断层三类分开统计（LG-07）；完整=全部链路作业正常且层级合规。'], freeze=4)

ws7 = wb.create_sheet('口径说明')
notes7 = [
 '1. 核查范围：附件03的14份经营类报表+附件02的42项数据资产+附件04的23条ETL作业；基准日2025-11-10。',
 '2. 判定依据：LG-01~07（附件01）；资产状态以附件02为准；作业状态以附件04为准；指标口径以附件05为准。',
 '3. 状态口径：完整=链路可追溯至源资产且作业正常；断链=LG-04四类情形之一；层级断层=LG-06直连ODS/源；未登记=LG-05无ETL作业支撑。',
 '4. 关键结果：完整5/断链3/层级断层2/未登记4；断链含作业失败1（JOB-E22）、引用下线1（AS-20）、源未接入1（AS-18）；口径冲突5项。',
 '5. 本报告覆盖经营类报表；财务/HR等非经营报表不在本次核查范围。',
]
for i, n in enumerate(notes7, 1):
    ws7.cell(i, 1, n).alignment = __import__('openpyxl').styles.Alignment(wrap_text=True, vertical='top')
ws7.column_dimensions['A'].width = 130
wb.save(os.path.join(DEL, '数据血缘关系台账与治理报告.xlsx'))

json.dump(dict(assets=42, jobs=23, reports=14,
               status={'完整':5,'断链':3,'层级断层':2,'未登记':4},
               conflicts=5, gaps=10,
               asset_status={'在用':40,'停用':1,'已下线':1},
               job_status={'正常':21,'失败':1,'停用':1}),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('done')
