#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037526643658515 监控指标数据质量（P2 meta_hit=false）
场景：棉朵BloomBaby 双12大促后全渠道经营看板 6 维 DQC 日巡检监控（基准日 2025-12-15 08:00 CST）。
覆盖完整性、及时性、准确性、一致性、唯一性、有效性 6 维度 × 24 条核心 DQC 规则，
监测国内+跨境 10 渠道与 6 仓网 8 张核心表，定位 ETL 延迟、订单主键重复、汇率空值与口径漂移异常，
执行 P0 发布阻断门禁并输出《双12大促后经营看板DQC质量巡检与发布阻断报告》。
产出：attachments 5 份 + deliverables 1 份 + tmp/stats.json。
"""
import json
import os
import sys
from datetime import datetime

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037526643658515'
INSPECT_TIME = '2025-12-15 08:00:00 CST'
BIZ_DATE = '2025-12-14'
PROMO_WINDOW = '2025-12-12~2025-12-14'
REFRESH_WINDOW = '2025-12-15 08:30:00 CST'

# ============================================================
# 1. 基础口径与规则元数据（写入附件01与附件05，同时驱动检查）
# ============================================================
FX_STD = {'CNY': 1.00, 'USD': 7.10, 'EUR': 7.80, 'MXN': 0.41}
FX_RANGE = {
    'CNY': (1.00, 1.00),
    'USD': (6.80, 7.50),
    'EUR': (7.40, 8.20),
    'MXN': (0.35, 0.48),
}

DIMENSIONS = [
    ('完整性', 20, '字段空值率、分渠道/分仓分区齐备性'),
    ('及时性', 15, 'ETL调度完成时刻相对SLA截止时间偏移'),
    ('准确性', 20, '跨层GMV/汇率折算/履约件数与公式重算误差率'),
    ('一致性', 20, '指标字典v3.0口径对齐、历史快照稳定性、跨视图勾稽'),
    ('唯一性', 15, '明细与汇总表业务主键及物流单号重复率'),
    ('有效性', 10, '汇率合法区间、订单金额/枚举合法性与SKU主数据匹配'),
]

# 24条DQC规则定义：(id, dim, weight, sev, table, field_scope, op, thresh, unit, desc, module, owner)
RULES_DEF = [
    ('DQC-01', '完整性', 6, 'P0', 'dwd_omni_order_detail', 'fx_rate_to_cny空值率', '<=', 0.00, '%',
     '全渠道订单明细折算汇率空值率必须为0.00%（fx_rate_to_cny NULL行数/全表总行数）', '跨境站点与汇率折算看板', '跨境财务数据组'),
    ('DQC-02', '完整性', 6, 'P0', 'ods_cb_order_raw/ods_dom_order_raw', '全渠道分区缺失数', '==', 0, '个',
     '10大国内及跨境渠道2025-12-14分区须全部就绪且非零行', '全渠道经营总览看板', '数据平台ETL组'),
    ('DQC-03', '完整性', 4, 'P1', 'dwd_inv_fulfillment_detail', '已发货单waybill_id空值率', '<=', 0.50, '%',
     '仓配已发货履约单物流单号空值率须<=0.50%', '国内仓配与履约时效看板', '供应链数据组'),
    ('DQC-04', '完整性', 4, 'P2', 'dws_member_retention_d', '国内会员unionid填充率', '>=', 95.00, '%',
     '国内直营与小程序会员日汇总unionid有效填充率须>=95.00%', '国内会员与私域复购看板', '会员运营数据组'),

    ('DQC-05', '及时性', 5, 'P0', 'ads_exec_omni_dashboard_d', '看板总表SLA延迟(07:00)', '<=', 0, '分钟',
     'ads_exec_omni_dashboard_d须在07:00:00 CST前完成（延迟<=0分钟）', '全渠道经营总览看板', '数据平台ETL组'),
    ('DQC-06', '及时性', 4, 'P1', 'dwd_omni_order_detail', 'DWD订单明细SLA延迟(06:00)', '<=', 15, '分钟',
     'dwd_omni_order_detail相对06:00:00 SLA容忍延迟<=15分钟', '全渠道经营总览看板', '数据平台ETL组'),
    ('DQC-07', '及时性', 3, 'P1', 'dwd_inv_fulfillment_detail', '仓配履约SLA延迟(06:15)', '<=', 15, '分钟',
     'dwd_inv_fulfillment_detail相对06:15:00 SLA容忍延迟<=15分钟', '国内仓配与履约时效看板', '供应链数据组'),
    ('DQC-08', '及时性', 3, 'P2', 'dim_fx_rate_daily', '汇率维表SLA延迟(05:30)', '<=', 0, '分钟',
     'dim_fx_rate_daily拉取作业须在05:30:00 CST前结束调度', '跨境站点与汇率折算看板', '跨境财务数据组'),

    ('DQC-09', '准确性', 6, 'P0', 'ads_exec_omni_dashboard_d', '全渠道支付GMV跨层误差率', '<=', 0.10, '%',
     '|ADS输出支付GMV(CNY)-ODS去重标准折算GMV|/ODS去重标准折算GMV<=0.10%', '全渠道经营总览看板', '指标治理组'),
    ('DQC-10', '准确性', 6, 'P0', 'ads_exec_omni_dashboard_d', '跨境GMV汇率重算误差率', '<=', 0.05, '%',
     '|ADS跨境GMV(CNY)-Σ(去重原币×标准汇率)|/Σ(去重原币×标准汇率)<=0.05%', '跨境站点与汇率折算看板', '跨境财务数据组'),
    ('DQC-11', '准确性', 4, 'P1', 'dwd_inv_fulfillment_detail', '国内仓配出库件数误差率', '<=', 0.20, '%',
     '|ADS国内履约件数-WMS实出件数|/WMS实出件数<=0.20%', '国内仓配与履约时效看板', '供应链数据组'),
    ('DQC-12', '准确性', 4, 'P2', 'ads_exec_omni_dashboard_d', '看板客单价重算误差', '<=', 0.01, '元',
     '|ADS展示客单价-round(ADS_GMV/ADS订单数,2)|<=0.01元', '全渠道经营总览看板', 'BI看板运维组'),

    ('DQC-13', '一致性', 6, 'P0', 'ads_exec_omni_dashboard_d', '净GMV指标口径漂移率', '<=', 0.30, '%',
     '同基数下|ADS现行SQL试算净GMV-指标字典v3.0标准净GMV|/标准净GMV<=0.30%', '双12净GMV与毛利复盘看板', '指标治理组'),
    ('DQC-14', '一致性', 6, 'P1', 'ads_exec_omni_dashboard_d', '12-13历史快照重跑漂移率', '<=', 0.10, '%',
     '|昨日重跑12-13 GMV-原封存快照GMV|/原封存快照GMV<=0.10%', '全渠道经营总览看板', '数据平台ETL组'),
    ('DQC-15', '一致性', 4, 'P1', 'dws_channel_sku_sales_d', '分渠道vs分SKU汇总差额', '<=', 10.00, '元',
     '|Σ(分渠道GMV)-Σ(分SKU GMV)|<=10.00 CNY', '全渠道经营总览看板', 'BI看板运维组'),
    ('DQC-16', '一致性', 4, 'P2', 'dwd_inv_fulfillment_detail', '仓网门店编码映射一致率', '==', 100.00, '%',
     'HZ-DC01/CD-DC02/SH-S01/CD-S01及海外仓主数据编码一致率==100.00%', '国内仓配与履约时效看板', '供应链数据组'),

    ('DQC-17', '唯一性', 6, 'P0', 'dwd_omni_order_detail', '订单明细复合主键重复率', '<=', 0.00, '%',
     '(总行数-去重复合主键数)/总行数==0.00%（主键：channel_code+order_id+sku_code）', '全渠道经营总览看板', '数据平台ETL组'),
    ('DQC-18', '唯一性', 4, 'P1', 'dws_channel_sku_sales_d', '渠道SKU日表主键重复数', '==', 0, '行',
     '(biz_date,channel_code,sku_code)重复行数==0', '全渠道经营总览看板', '数据平台ETL组'),
    ('DQC-19', '唯一性', 3, 'P1', 'dim_fx_rate_daily', '汇率维表主键重复行数', '==', 0, '行',
     '(rate_date,src_ccy,tgt_ccy)重复行数==0', '跨境站点与汇率折算看板', '跨境财务数据组'),
    ('DQC-20', '唯一性', 2, 'P2', 'dwd_inv_fulfillment_detail', '物流履约单号重复率', '<=', 0.10, '%',
     'waybill_id重复行数/总行数<=0.10%（允许极少量一单多包拆分）', '国内仓配与履约时效看板', '供应链数据组'),

    ('DQC-21', '有效性', 3, 'P0', 'dim_fx_rate_daily', '汇率区间与非空合法率', '==', 100.00, '%',
     '12条汇率记录非空且落在法定区间(USD[6.8,7.5]/EUR[7.4,8.2]/MXN[0.35,0.48])比例==100.00%', '跨境站点与汇率折算看板', '跨境财务数据组'),
    ('DQC-22', '有效性', 3, 'P1', 'dwd_omni_order_detail', '金额非负与状态枚举合法率', '>=', 99.90, '%',
     'qty>0、order_amt>=0且order_status在5个标准枚举内的记录占比>=99.90%', '全渠道经营总览看板', '数据平台ETL组'),
    ('DQC-23', '有效性', 2, 'P2', 'dws_channel_sku_sales_d', '棉朵标准SKU字典匹配率', '>=', 99.50, '%',
     'SKU编码匹配棉朵BloomBaby 27个标准SKU主数据比例>=99.50%', '国内仓配与履约时效看板', '商品中心数据组'),
    ('DQC-24', '有效性', 2, 'P2', 'ads_exec_omni_dashboard_d', '输出币种CNY与日期合规率', '==', 100.00, '%',
     '看板汇总表币种全为CNY且日期符合YYYY-MM-DD格式比例==100.00%', '全渠道经营总览看板', 'BI看板运维组'),
]

GATE_RULES = [
    ('GATE-01', 'P0规则一票阻断', '任意P0级别DQC规则校验为FAIL', '触发对应看板及全渠道经营总览看板强制P0发布阻断（BLOCK），冻结08:30 CST刷新'),
    ('GATE-02', '综合质量分门禁', '24条规则加权综合得分 < 85.0分', '触发全局发布阻断（BLOCK）；[85.0,95.0)且无P0失败为带告警条件放行；≥95.0且无P0失败为正常放行'),
    ('GATE-03', '维度健康度底线', '任一维度得分率 < 60.0%', '该维度强关联指标卡片禁示并挂维护提示牌'),
    ('GATE-04', '模块独立隔离放行', '模块依赖的所有DQC规则100%通过且不依赖被阻断核心总表', '允许该模块独立准点刷新上线（ISOLATED_PASS），不受全局总览阻断连带冻结'),
    ('GATE-05', '解封复检条件', '全部P0异常修复重跑并复检通过 + 综合得分 ≥ 85.0', '经指标治理组与数据平台负责人双签后执行临时补刷放行'),
]

DASHBOARD_MODULES = [
    ('MOD-01', '全渠道经营总览看板', ['DQC-01', 'DQC-02', 'DQC-05', 'DQC-06', 'DQC-09', 'DQC-12', 'DQC-14', 'DQC-15', 'DQC-17', 'DQC-22', 'DQC-24'],
     '核心经营管理层每日08:30早会主看板（含支付GMV/订单/客单价）'),
    ('MOD-02', '跨境站点与汇率折算看板', ['DQC-01', 'DQC-02', 'DQC-05', 'DQC-08', 'DQC-10', 'DQC-17', 'DQC-19', 'DQC-21'],
     'Amazon US/EU、Shopify、TikTok US、Mercado Libre MX 统一CNY视图'),
    ('MOD-03', '双12净GMV与毛利复盘看板', ['DQC-05', 'DQC-09', 'DQC-13', 'DQC-17', 'DQC-22'],
     '严格遵循指标字典v3.0净GMV口径（剔除取消单与未发货仅退款）'),
    ('MOD-04', '国内会员与私域复购看板', ['DQC-04', 'DQC-05', 'DQC-17', 'DQC-24'],
     '微信小程序商城/天猫/京东/直营店会员复购与私域资产分析'),
    ('MOD-05', '国内仓配与履约时效看板', ['DQC-03', 'DQC-07', 'DQC-11', 'DQC-16', 'DQC-20', 'DQC-23'],
     'HZ-DC01/CD-DC02/SH-S01/CD-S01 独立WMS直连履约监控模块'),
]

# ============================================================
# 2. 原始监测输入数据（写入附件02/03/04，脚本仅基于原始数据计算）
# ============================================================
ETL_JOBS = [
    # task_id, table, layer, scope, sla_str, finish_str, status, rows, avg7d, remark
    ('JOB-01', 'ods_cb_order_raw', 'ODS层', '跨境订单', '2025-12-15 05:00:00', '2025-12-15 05:12:00', 'SUCCESS', 21638, 18400, 'Amazon US接口重试补采引入148条重复订单行'),
    ('JOB-02', 'ods_dom_order_raw', 'ODS层', '国内订单', '2025-12-15 05:00:00', '2025-12-15 04:56:00', 'SUCCESS', 20862, 17900, '微信小程序支付回调重复写入164条记录'),
    ('JOB-03', 'dim_fx_rate_daily', 'DIM层', '汇率维表', '2025-12-15 05:30:00', '2025-12-15 05:24:00', 'SUCCESS', 12, 12, '调度按时结束，但12-14 MXN/CNY接口超时写入NULL'),
    ('JOB-04', 'dwd_omni_order_detail', 'DWD层', '全渠道明细', '2025-12-15 06:00:00', '2025-12-15 06:52:00', 'DELAYED_SUCCESS', 42500, 36300, '因双12尾单量增及上游重跑，超SLA 52分钟完成且未去重'),
    ('JOB-05', 'dwd_inv_fulfillment_detail', 'DWD层', '仓配履约', '2025-12-15 06:15:00', '2025-12-15 06:10:00', 'SUCCESS', 38200, 33100, '直连WMS及海外仓单据流，准点完成'),
    ('JOB-06', 'dws_channel_sku_sales_d', 'DWS层', '渠道SKU汇总', '2025-12-15 06:30:00', '2025-12-15 07:14:00', 'DELAYED_SUCCESS', 1980, 1920, '受dwd_omni_order_detail延迟传导延后44分钟'),
    ('JOB-07', 'dws_member_retention_d', 'DWS层', '国内会员私域', '2025-12-15 06:30:00', '2025-12-15 06:28:00', 'SUCCESS', 12600, 11200, '准点完成，部分门店新客未回传unionid'),
    ('JOB-08', 'ads_exec_omni_dashboard_d', 'ADS层', '经营看板总表', '2025-12-15 07:00:00', '2025-12-15 07:38:00', 'DELAYED_SUCCESS', 360, 360, '延迟38分钟完成；下游BI刷新前被DQC门禁拦截'),
]

# 10大渠道分渠道明细：(ch_code, ch_name, region, ccy, ods_clean_orders, ods_clean_gmv_orig, dup_rows, dup_gmv_orig, dwd_fx_used, part_ready, avg7d_orders)
CHANNEL_RAW = [
    ('AMZ-US', 'Amazon US', '跨境', 'USD', 8200, 615000.00, 148, 11840.00, 7.10, '是', 7100),
    ('AMZ-EU', 'Amazon EU-DE', '跨境', 'EUR', 3100, 248000.00, 0, 0.00, 7.80, '是', 2750),
    ('SHP-NA', 'Shopify独立站-北美', '跨境', 'USD', 2400, 216000.00, 0, 0.00, 7.10, '是', 2050),
    ('SHP-EU', 'Shopify独立站-欧洲', '跨境', 'EUR', 1350, 108000.00, 0, 0.00, 7.80, '是', 1120),
    ('TT-US', 'TikTok Shop US', '跨境', 'USD', 4600, 230000.00, 0, 0.00, 7.10, '是', 3980),
    ('ML-MX', 'Mercado Libre MX', '跨境', 'MXN', 1840, 1288000.00, 0, 0.00, None, '是', 1560),
    ('TM-CN', '天猫国际/国内旗舰', '国内', 'CNY', 8100, 2106000.00, 0, 0.00, 1.00, '是', 6950),
    ('JD-CN', '京东全球购/自营', '国内', 'CNY', 5200, 1248000.00, 0, 0.00, 1.00, '是', 4500),
    ('WX-CN', '微信小程序商城', '国内', 'CNY', 6400, 1856000.00, 164, 48260.00, 1.00, '是', 5400),
    ('ST-CN', '线下直营旗舰店(SH-S01/CD-S01)', '国内', 'CNY', 998, 359280.00, 0, 0.00, 1.00, '是', 890),
]

# 汇率维表原始12条快照
FX_SNAPSHOT = [
    ('2025-12-12', 'CNY', 'CNY', 1.00, '基准固定', '成功'),
    ('2025-12-12', 'USD', 'CNY', 7.10, '中国外汇交易中心', '成功'),
    ('2025-12-12', 'EUR', 'CNY', 7.80, '中国外汇交易中心', '成功'),
    ('2025-12-12', 'MXN', 'CNY', 0.41, 'Reuters跨境汇源', '成功'),
    ('2025-12-13', 'CNY', 'CNY', 1.00, '基准固定', '成功'),
    ('2025-12-13', 'USD', 'CNY', 7.10, '中国外汇交易中心', '成功'),
    ('2025-12-13', 'EUR', 'CNY', 7.80, '中国外汇交易中心', '成功'),
    ('2025-12-13', 'MXN', 'CNY', 0.41, 'Reuters跨境汇源', '成功'),
    ('2025-12-14', 'CNY', 'CNY', 1.00, '基准固定', '成功'),
    ('2025-12-14', 'USD', 'CNY', 7.10, '中国外汇交易中心', '成功'),
    ('2025-12-14', 'EUR', 'CNY', 7.80, '中国外汇交易中心', '成功'),
    ('2025-12-14', 'MXN', 'CNY', None, 'Reuters跨境汇源', '空值异常(接口超时)'),
]

# 探查原始指标（与CHANNEL_RAW及ETL_JOBS保持严格同源）
PROFILE_RAW = {
    'dwd_omni_order_detail': {
        'total_rows': 42500,
        'distinct_pk': 42188,
        'fx_null_rows': 1840,         # ML-MX 1840笔
        'invalid_amt_enum_rows': 96,  # 负金额测试单18 + UNKNOWN_STATUS枚举78
    },
    'dwd_inv_fulfillment_detail': {
        'total_rows': 38200,
        'waybill_null_rows': 92,
        'waybill_dup_rows': 18,
        'valid_wh_mapping_rows': 38200,
    },
    'dws_member_retention_d': {
        'total_rows': 12600,
        'unionid_null_rows': 794,     # 填充11806 = 93.70%
    },
    'dws_channel_sku_sales_d': {
        'total_rows': 1980,
        'distinct_pk': 1980,
        'valid_sku_rows': 1980,
    },
    'dim_fx_rate_daily': {
        'total_rows': len(FX_SNAPSHOT),
        'distinct_pk': len({(r[0], r[1], r[2]) for r in FX_SNAPSHOT}),
    },
    'ads_exec_omni_dashboard_d': {
        'total_rows': 360,
        'valid_ccy_date_rows': 360,
    },
}

# 净GMV扣减原始项（用于计算v3.0标准口径 vs ADS旧口径漂移）
# (item_name, amount_cny, deduct_v3, deduct_ads_legacy, main_channels, note)
NET_GMV_DEDUCTIONS = [
    ('已收货退货退款额', 1180000.00, True, True, '全渠道通用', 'v2.0与v3.0均剔除'),
    ('平台满减补贴净扣减', 980000.00, True, True, '天猫/京东/Amazon/TikTok', 'v2.0与v3.0均剔除'),
    ('大促后取消单金额(CANCELLED)', 262400.00, True, False, '天猫国际/京东/Shopify', 'v3.0要求剔除；ADS旧SQL未迁移导致漏扣'),
    ('未发货仅退款金额(REFUND_UNSHIPPED)', 156100.00, True, False, '天猫国际/微信小程序/TikTok', 'v3.0要求剔除；ADS旧SQL沿用发货后退款逻辑漏扣'),
]

# 国内仓配WMS vs ADS履约出库件数核对（与38,200条履约单对应，一单可含多件）
WAREHOUSE_FULFILLMENT = [
    ('HZ-DC01', '杭州总仓', '国内总仓', 24800, 24810, '是', '微差10件属跨零点回传'),
    ('CD-DC02', '成都仓', '国内区域仓', 13600, 13605, '是', '微差5件属跨零点回传'),
    ('SH-S01', '上海直营旗舰店', '国内直营店', 1650, 1650, '是', '完全一致'),
    ('CD-S01', '成都直营体验店', '国内直营店', 1200, 1200, '是', '完全一致'),
]

OVERSEAS_PARTITIONS = [
    ('US-WEST-DC', '美西海外仓', '跨境海外仓', 11200, '是'),
    ('US-EAST-DC', '美东海外仓', '跨境海外仓', 6400, '是'),
    ('EU-DE-DC', '欧洲德国仓', '跨境海外仓', 5800, '是'),
    ('MX-CDMX-DC', '墨西哥海外仓', '跨境海外仓', 2100, '是'),
]

OTHER_CROSS_VIEWS = {
    'ads_sku_sum_gmv_cny': 16011504.00,  # ADS分SKU汇总GMV之和（与ADS分渠道之和对比）
    'ads_aov_displayed': 376.74,         # ADS看板展示客单价 = round(16011504 / 42500, 2)
    't2_1213_frozen_gmv_cny': 17850000.00,
    't2_1213_rerun_gmv_cny': 17852450.00,
}

# 异常样本明细（用于附件03展示真实坏数据证据）
ANOMALY_SAMPLES = [
    ('dwd_omni_order_detail', 'AMZ-US', 'AMZ-US-20251214-88201', 'BB-1000', '主键重复', '128.00 USD', '7.10', '同order_id+sku重复落库2次（共148条）'),
    ('dwd_omni_order_detail', 'AMZ-US', 'AMZ-US-20251214-88219', 'CS-200', '主键重复', '139.00 USD', '7.10', 'Amazon API超时重试补采未做UPSERT去重'),
    ('dwd_omni_order_detail', 'WX-CN', 'WX-20251214-51092', 'NB-DB01', '主键重复', '198.00 CNY', '1.00', '微信支付异步回调重放双写（共164条）'),
    ('dwd_omni_order_detail', 'WX-CN', 'WX-20251214-51145', 'BF-150', '主键重复', '158.00 CNY', '1.00', '同订单并发通知写入重复流水'),
    ('dwd_omni_order_detail', 'ML-MX', 'ML-MX-20251214-30112', 'FW-80', '汇率空值', '680.00 MXN', 'NULL', '2025-12-14 MXN/CNY缺失导致gmv_cny被置NULL/0'),
    ('dwd_omni_order_detail', 'ML-MX', 'ML-MX-20251214-30188', 'SC-250', '汇率空值', '720.00 MXN', 'NULL', '共1,840笔ML-MX订单CNY金额丢失'),
    ('dim_fx_rate_daily', '公共维表', '2025-12-14|MXN|CNY', '-', '汇率空值', 'NULL', 'NULL', 'Reuters汇源超时返回NULL，作业未拦截空值'),
    ('dwd_omni_order_detail', 'SHP-NA', 'SHP-20251214-10934', 'FM-02', '有效性异常', '-19.90 USD', '7.10', '测试退款冲销单负金额落入订单明细（共18条）'),
    ('dwd_omni_order_detail', 'TT-US', 'TT-20251214-77401', 'TK-100', '枚举非法', '24.90 USD', '7.10', 'order_status=UNKNOWN_STATUS未映射（共78条）'),
    ('dws_member_retention_d', 'ST-CN', 'MEM-SH-20251214-0921', '-', 'unionid缺失', '329.00 CNY', '1.00', '线下门店POS导购开卡未回传微信unionid（共794行）'),
]

# ============================================================
# 3. 确定性重算引擎（所有派生指标均由此产出，绝不硬编码结果）
# ============================================================
def parse_ts(s):
    return datetime.strptime(s, '%Y-%m-%d %H:%M:%S')


def eval_threshold(val, op, thresh):
    if op == '<=':
        return val <= thresh
    if op == '>=':
        return val >= thresh
    if op == '==':
        return val == thresh
    raise ValueError(f'Unknown op: {op}')


def run_dqc_engine():
    # 3.1 渠道级和跨层金额重算
    ch_calc = []
    for row in CHANNEL_RAW:
        code, name, region, ccy, clean_ord, clean_orig, dup_cnt, dup_orig, dwd_fx, part_ok, avg7 = row
        std_fx = FX_STD[ccy]
        clean_cny = round(clean_orig * std_fx, 2)
        dup_inflate_cny = round(dup_orig * std_fx, 2)
        effective_fx = 0.0 if dwd_fx is None else dwd_fx
        ads_orders = clean_ord + dup_cnt
        ads_cny = round((clean_orig + dup_orig) * effective_fx, 2)
        diff_cny = round(ads_cny - clean_cny, 2)
        ch_calc.append(dict(
            code=code, name=name, region=region, ccy=ccy, std_fx=std_fx,
            clean_orders=clean_ord, clean_orig=clean_orig, clean_cny=clean_cny,
            dup_rows=dup_cnt, dup_orig=dup_orig, dup_inflate_cny=dup_inflate_cny,
            dwd_fx=dwd_fx, ads_orders=ads_orders, ads_cny=ads_cny, diff_cny=diff_cny,
            part_ok=part_ok, avg7d_orders=avg7,
        ))

    clean_total_orders = sum(x['clean_orders'] for x in ch_calc)
    dup_total_rows = sum(x['dup_rows'] for x in ch_calc)
    dwd_total_rows = clean_total_orders + dup_total_rows
    assert dwd_total_rows == PROFILE_RAW['dwd_omni_order_detail']['total_rows']
    assert clean_total_orders == PROFILE_RAW['dwd_omni_order_detail']['distinct_pk']

    clean_pay_gmv_cny = round(sum(x['clean_cny'] for x in ch_calc), 2)
    ads_pay_gmv_cny = round(sum(x['ads_cny'] for x in ch_calc), 2)
    dup_inflate_total_cny = round(sum(x['dup_inflate_cny'] for x in ch_calc), 2)
    fx_missing_drop_cny = round(sum(x['clean_cny'] for x in ch_calc if x['dwd_fx'] is None), 2)
    pay_gmv_net_diff_cny = round(ads_pay_gmv_cny - clean_pay_gmv_cny, 2)
    pay_gmv_abs_diff_cny = round(sum(abs(x['diff_cny']) for x in ch_calc), 2)
    pay_gmv_err_pct = round(abs(pay_gmv_net_diff_cny) / clean_pay_gmv_cny * 100, 2)

    cb_list = [x for x in ch_calc if x['region'] == '跨境']
    clean_cb_gmv_cny = round(sum(x['clean_cny'] for x in cb_list), 2)
    ads_cb_gmv_cny = round(sum(x['ads_cny'] for x in cb_list), 2)
    cb_diff_cny = round(ads_cb_gmv_cny - clean_cb_gmv_cny, 2)
    cb_err_pct = round(abs(cb_diff_cny) / clean_cb_gmv_cny * 100, 2)

    # 3.2 净GMV与口径漂移重算
    deduct_v3_total = round(sum(x[1] for x in NET_GMV_DEDUCTIONS if x[2]), 2)
    deduct_legacy_total = round(sum(x[1] for x in NET_GMV_DEDUCTIONS if x[3]), 2)
    clean_net_gmv_cny = round(clean_pay_gmv_cny - deduct_v3_total, 2)
    legacy_net_gmv_on_clean_cny = round(clean_pay_gmv_cny - deduct_legacy_total, 2)
    ads_net_gmv_cny = round(ads_pay_gmv_cny - deduct_legacy_total, 2)
    pure_drift_cny = round(legacy_net_gmv_on_clean_cny - clean_net_gmv_cny, 2)
    pure_drift_pct = round(abs(pure_drift_cny) / clean_net_gmv_cny * 100, 2)
    net_gmv_final_diff_cny = round(ads_net_gmv_cny - clean_net_gmv_cny, 2)
    net_gmv_final_diff_pct = round(abs(net_gmv_final_diff_cny) / clean_net_gmv_cny * 100, 2)

    # 3.3 ETL时效与仓配核对
    etl_delay = {}
    for j in ETL_JOBS:
        delay_min = int((parse_ts(j[5]) - parse_ts(j[4])).total_seconds() // 60)
        etl_delay[j[1]] = delay_min

    wms_qty = sum(w[3] for w in WAREHOUSE_FULFILLMENT)
    ads_fulfill_qty = sum(w[4] for w in WAREHOUSE_FULFILLMENT)
    fulfill_diff_qty = abs(ads_fulfill_qty - wms_qty)
    fulfill_err_pct = round(fulfill_diff_qty / wms_qty * 100, 2)

    # 3.4 24条DQC规则逐条从原始数据计算观测值
    dwd_p = PROFILE_RAW['dwd_omni_order_detail']
    inv_p = PROFILE_RAW['dwd_inv_fulfillment_detail']
    mem_p = PROFILE_RAW['dws_member_retention_d']
    sku_p = PROFILE_RAW['dws_channel_sku_sales_d']
    fx_p = PROFILE_RAW['dim_fx_rate_daily']
    ads_p = PROFILE_RAW['ads_exec_omni_dashboard_d']

    fx_valid_cnt = 0
    for r in FX_SNAPSHOT:
        rate = r[3]
        lo, hi = FX_RANGE[r[1]]
        if rate is not None and lo <= rate <= hi:
            fx_valid_cnt += 1

    aov_calc = round(ads_pay_gmv_cny / dwd_total_rows, 2)
    aov_err = round(abs(OTHER_CROSS_VIEWS['ads_aov_displayed'] - aov_calc), 2)
    t2_diff = abs(OTHER_CROSS_VIEWS['t2_1213_rerun_gmv_cny'] - OTHER_CROSS_VIEWS['t2_1213_frozen_gmv_cny'])
    t2_err_pct = round(t2_diff / OTHER_CROSS_VIEWS['t2_1213_frozen_gmv_cny'] * 100, 3)
    cross_view_diff = round(abs(ads_pay_gmv_cny - OTHER_CROSS_VIEWS['ads_sku_sum_gmv_cny']), 2)

    # 观测值字典（rule_id -> (numeric_val, display_str, root_cause_or_note)）
    obs = {
        'DQC-01': (
            round(dwd_p['fx_null_rows'] / dwd_p['total_rows'] * 100, 2),
            f"{dwd_p['fx_null_rows']}/{dwd_p['total_rows']} ({dwd_p['fx_null_rows']/dwd_p['total_rows']*100:.2f}%)",
            'ML-MX站点1,840笔订单因12-14 MXN/CNY汇率为NULL导致折算字段空值'
        ),
        'DQC-02': (
            sum(1 for x in ch_calc if x['part_ok'] != '是' or x['clean_orders'] <= 0),
            f"缺失{sum(1 for x in ch_calc if x['part_ok'] != '是' or x['clean_orders'] <= 0)}个 (10/10通道就绪)",
            '国内与跨境全部10渠道分区均正常产出且无零行分区'
        ),
        'DQC-03': (
            round(inv_p['waybill_null_rows'] / inv_p['total_rows'] * 100, 2),
            f"{inv_p['waybill_null_rows']}/{inv_p['total_rows']} ({inv_p['waybill_null_rows']/inv_p['total_rows']*100:.2f}%)",
            '空值率在0.50%容差以内'
        ),
        'DQC-04': (
            round((mem_p['total_rows'] - mem_p['unionid_null_rows']) / mem_p['total_rows'] * 100, 2),
            f"{mem_p['total_rows']-mem_p['unionid_null_rows']}/{mem_p['total_rows']} ({(mem_p['total_rows']-mem_p['unionid_null_rows'])/mem_p['total_rows']*100:.2f}%)",
            'SH-S01/CD-S01部分导购开卡未采集微信unionid（缺794行）'
        ),
        'DQC-05': (
            etl_delay['ads_exec_omni_dashboard_d'],
            f"+{etl_delay['ads_exec_omni_dashboard_d']}分钟 (07:38完成)",
            '受dwd_omni_order_detail延迟传导，超07:00 SLA 38分钟'
        ),
        'DQC-06': (
            etl_delay['dwd_omni_order_detail'],
            f"+{etl_delay['dwd_omni_order_detail']}分钟 (06:52完成)",
            '双12尾单峰值叠加AMZ-US补采重跑，超06:00 SLA 52分钟'
        ),
        'DQC-07': (
            etl_delay['dwd_inv_fulfillment_detail'],
            f"{etl_delay['dwd_inv_fulfillment_detail']}分钟 (06:10完成)",
            '提前5分钟完成，满足06:15 SLA'
        ),
        'DQC-08': (
            etl_delay['dim_fx_rate_daily'],
            f"{etl_delay['dim_fx_rate_daily']}分钟 (05:24完成)",
            '调度准时结束，但未阻断空汇率写入（由DQC-01/DQC-21捕获）'
        ),
        'DQC-09': (
            pay_gmv_err_pct,
            f"净偏{pay_gmv_net_diff_cny:+,.2f}元 ({pay_gmv_err_pct:.2f}%；绝对偏{pay_gmv_abs_diff_cny:,.2f}元)",
            '重复主键虚增+132,324.00元与MXN汇率空值漏算-528,080.00元正负相抵'
        ),
        'DQC-10': (
            cb_err_pct,
            f"净偏{cb_diff_cny:+,.2f}元 ({cb_err_pct:.2f}%)",
            'AMZ-US重复虚增+84,064.00元与ML-MX缺失-528,080.00元共同导致'
        ),
        'DQC-11': (
            fulfill_err_pct,
            f"差{fulfill_diff_qty}件/{wms_qty}件 ({fulfill_err_pct:.2f}%)",
            '仅HZ-DC01/CD-DC02存在15件跨零点时间窗微差，在0.20%以内'
        ),
        'DQC-12': (
            aov_err,
            f"{aov_err:.2f}元 (展示{OTHER_CROSS_VIEWS['ads_aov_displayed']:.2f} vs 重算{aov_calc:.2f})",
            '看板口径下客单价计算公式自洽'
        ),
        'DQC-13': (
            pure_drift_pct,
            f"纯口径漂移+{pure_drift_cny:,.2f}元 ({pure_drift_pct:.2f}%；ADS终值差{net_gmv_final_diff_cny:+,.2f}元)",
            'ADS沿用旧SQL未剔除取消单262,400元与未发货仅退款156,100元（合计+418,500元）'
        ),
        'DQC-14': (
            t2_err_pct,
            f"+{t2_diff:,.2f}元 ({t2_err_pct:.3f}%)",
            '12-13历史快照重跑稳定在0.10%门限以内'
        ),
        'DQC-15': (
            cross_view_diff,
            f"{cross_view_diff:.2f}元",
            'ADS内部分渠道与分SKU视图加总相等（16,011,504.00元），但均含上游重复与漏算'
        ),
        'DQC-16': (
            round(inv_p['valid_wh_mapping_rows'] / inv_p['total_rows'] * 100, 2),
            f"{inv_p['valid_wh_mapping_rows']}/{inv_p['total_rows']} (100.00%)",
            '全部仓网与门店编码严格匹配主数据字典'
        ),
        'DQC-17': (
            round((dwd_p['total_rows'] - dwd_p['distinct_pk']) / dwd_p['total_rows'] * 100, 2),
            f"{dwd_p['total_rows']-dwd_p['distinct_pk']}/{dwd_p['total_rows']} ({(dwd_p['total_rows']-dwd_p['distinct_pk'])/dwd_p['total_rows']*100:.2f}%)",
            'AMZ-US 148条 + 微信小程序 164条 = 312条主键重复，虚增GMV 132,324.00元'
        ),
        'DQC-18': (
            sku_p['total_rows'] - sku_p['distinct_pk'],
            f"{sku_p['total_rows']-sku_p['distinct_pk']}行 ({sku_p['distinct_pk']}/{sku_p['total_rows']})",
            '日汇总层主键无重复'
        ),
        'DQC-19': (
            fx_p['total_rows'] - fx_p['distinct_pk'],
            f"{fx_p['total_rows']-fx_p['distinct_pk']}行 ({fx_p['distinct_pk']}/{fx_p['total_rows']})",
            '汇率维表主键无重复（空值发生在值字段而非主键）'
        ),
        'DQC-20': (
            round(inv_p['waybill_dup_rows'] / inv_p['total_rows'] * 100, 2),
            f"{inv_p['waybill_dup_rows']}/{inv_p['total_rows']} ({inv_p['waybill_dup_rows']/inv_p['total_rows']*100:.2f}%)",
            '18条属合规一单多包裹拆分，低于0.10%门限'
        ),
        'DQC-21': (
            round(fx_valid_cnt / fx_p['total_rows'] * 100, 2),
            f"{fx_valid_cnt}/{fx_p['total_rows']} ({fx_valid_cnt/fx_p['total_rows']*100:.2f}%)",
            '2025-12-14 MXN/CNY=NULL未落入合法汇率区间[0.35,0.48]'
        ),
        'DQC-22': (
            round((dwd_p['total_rows'] - dwd_p['invalid_amt_enum_rows']) / dwd_p['total_rows'] * 100, 2),
            f"{dwd_p['total_rows']-dwd_p['invalid_amt_enum_rows']}/{dwd_p['total_rows']} ({(dwd_p['total_rows']-dwd_p['invalid_amt_enum_rows'])/dwd_p['total_rows']*100:.2f}%)",
            '含负金额测试单18条与UNKNOWN_STATUS未映射枚举78条（异常96条=0.23%）'
        ),
        'DQC-23': (
            round(sku_p['valid_sku_rows'] / sku_p['total_rows'] * 100, 2),
            f"{sku_p['valid_sku_rows']}/{sku_p['total_rows']} (100.00%)",
            '全部SKU均匹配棉朵BloomBaby 27标准SKU主数据'
        ),
        'DQC-24': (
            round(ads_p['valid_ccy_date_rows'] / ads_p['total_rows'] * 100, 2),
            f"{ads_p['valid_ccy_date_rows']}/{ads_p['total_rows']} (100.00%)",
            '看板表输出币种全部为CNY且日期格式合规'
        ),
    }

    rule_results = []
    for r in RULES_DEF:
        rid, dim, wt, sev, tbl, scope, op, thresh, unit, desc, mod, owner = r
        val, disp, note = obs[rid]
        passed = eval_threshold(val, op, thresh)
        earned = wt if passed else 0
        rule_results.append(dict(
            rule_id=rid, dim=dim, weight=wt, sev=sev, table=tbl, scope=scope,
            op=op, thresh=thresh, unit=unit, desc=desc, module=mod, owner=owner,
            actual_val=val, actual_disp=disp, status='PASS' if passed else 'FAIL',
            earned=earned, note=note,
        ))

    # 3.5 六维汇总
    dim_summary = []
    for dim_name, dim_wt, dim_desc in DIMENSIONS:
        sub = [x for x in rule_results if x['dim'] == dim_name]
        assert sum(x['weight'] for x in sub) == dim_wt
        n_tot = len(sub)
        n_pass = sum(1 for x in sub if x['status'] == 'PASS')
        n_fail = n_tot - n_pass
        earned = sum(x['earned'] for x in sub)
        score_pct = round(earned / dim_wt * 100, 2)
        pass_rate_pct = round(n_pass / n_tot * 100, 2)
        dim_summary.append(dict(
            dim=dim_name, desc=dim_desc, rules=n_tot, pass_cnt=n_pass, fail_cnt=n_fail,
            pass_rate_pct=pass_rate_pct, max_weight=dim_wt, earned=earned,
            score_pct=score_pct, under_60=(score_pct < 60.0),
            failed_ids=[x['rule_id'] for x in sub if x['status'] == 'FAIL'],
        ))

    total_score = sum(x['earned'] for x in rule_results)
    total_pass = sum(1 for x in rule_results if x['status'] == 'PASS')
    total_fail = len(rule_results) - total_pass
    overall_pass_rate = round(total_pass / len(rule_results) * 100, 2)
    p0_fails = [x['rule_id'] for x in rule_results if x['status'] == 'FAIL' and x['sev'] == 'P0']
    p1_fails = [x['rule_id'] for x in rule_results if x['status'] == 'FAIL' and x['sev'] == 'P1']
    p2_fails = [x['rule_id'] for x in rule_results if x['status'] == 'FAIL' and x['sev'] == 'P2']

    # 3.6 发布门禁与模块裁决
    gate_hits = {
        'GATE-01': len(p0_fails) > 0,
        'GATE-02': total_score < 85.0,
        'GATE-03': any(d['under_60'] for d in dim_summary),
        'GATE-04': True,  # 存在完全达标独立模块可隔离放行
        'GATE-05': False, # 尚未整改复检
    }
    global_decision = 'P0阻断发布(BLOCK)' if (gate_hits['GATE-01'] or gate_hits['GATE-02']) else '放行'

    rule_map = {x['rule_id']: x for x in rule_results}
    module_decisions = []
    for mid, mname, deps, mdesc in DASHBOARD_MODULES:
        dep_fails = [d for d in deps if rule_map[d]['status'] == 'FAIL']
        dep_p0 = [d for d in dep_fails if rule_map[d]['sev'] == 'P0']
        dep_p1 = [d for d in dep_fails if rule_map[d]['sev'] == 'P1']
        if dep_p0:
            dec = 'P0阻断(BLOCK)'
            action = '冻结08:30刷新，回退2025-12-13可用快照并挂P0维护公告'
        elif dep_p1:
            dec = 'P1告警降级(DEGRADE)'
            action = '带告警标识上线'
        elif dep_fails:
            dec = 'P2提示放行(WARN)'
            action = '放行刷新并24h内补齐'
        else:
            dec = '独立隔离放行(ISOLATED_PASS)'
            action = '依赖6项DQC规则100%通过，准点08:30刷新上线'
        module_decisions.append(dict(
            module_id=mid, module_name=mname, desc=mdesc,
            dep_count=len(deps), dep_rules=deps,
            fail_rules=dep_fails, p0_fails=dep_p0,
            decision=dec, action=action,
        ))

    return dict(
        ch_calc=ch_calc,
        summary=dict(
            clean_total_orders=clean_total_orders,
            dup_total_rows=dup_total_rows,
            dwd_total_rows=dwd_total_rows,
            dup_rate_pct=round(dup_total_rows / dwd_total_rows * 100, 2),
            clean_pay_gmv_cny=clean_pay_gmv_cny,
            ads_pay_gmv_cny=ads_pay_gmv_cny,
            dup_inflate_total_cny=dup_inflate_total_cny,
            fx_missing_drop_cny=fx_missing_drop_cny,
            pay_gmv_net_diff_cny=pay_gmv_net_diff_cny,
            pay_gmv_abs_diff_cny=pay_gmv_abs_diff_cny,
            pay_gmv_err_pct=pay_gmv_err_pct,
            clean_cb_gmv_cny=clean_cb_gmv_cny,
            ads_cb_gmv_cny=ads_cb_gmv_cny,
            cb_diff_cny=cb_diff_cny,
            cb_err_pct=cb_err_pct,
            deduct_v3_total=deduct_v3_total,
            deduct_legacy_total=deduct_legacy_total,
            clean_net_gmv_cny=clean_net_gmv_cny,
            legacy_net_gmv_on_clean_cny=legacy_net_gmv_on_clean_cny,
            ads_net_gmv_cny=ads_net_gmv_cny,
            pure_drift_cny=pure_drift_cny,
            pure_drift_pct=pure_drift_pct,
            net_gmv_final_diff_cny=net_gmv_final_diff_cny,
            net_gmv_final_diff_pct=net_gmv_final_diff_pct,
            wms_qty=wms_qty,
            ads_fulfill_qty=ads_fulfill_qty,
            fulfill_diff_qty=fulfill_diff_qty,
            fulfill_err_pct=fulfill_err_pct,
            total_rules=len(rule_results),
            pass_count=total_pass,
            fail_count=total_fail,
            overall_pass_rate=overall_pass_rate,
            total_score=total_score,
            p0_fails=p0_fails,
            p1_fails=p1_fails,
            p2_fails=p2_fails,
            global_decision=global_decision,
            gate_hits=gate_hits,
        ),
        dim_summary=dim_summary,
        rule_results=rule_results,
        module_decisions=module_decisions,
    )


# ============================================================
# 4. Excel 辅助写入
# ============================================================
def write_table(wb, sheet_name, title, headers, rows, widths):
    ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for row in rows:
        ws.append(row)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'
    return ws


# ============================================================
# 5. 生成 5 份输入附件
# ============================================================
def generate_attachments():
    # ---------- 附件01 DQC规则配置与权重字典 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    write_table(
        wb, '六维权重与门禁口径',
        f'棉朵BloomBaby 经营看板 6 维 DQC 权重与门禁口径（基准日 {INSPECT_TIME}）',
        ['维度名称', '维度权重(总100)', '核心检查内容', '维度得分公式', '低分底线阈值'],
        [[d[0], d[1], d[2], '∑(通过规则权重)/维度权重×100%', '得分率 < 60.0% 触发维度下线告警(GATE-03)'] for d in DIMENSIONS],
        [14, 16, 40, 34, 42]
    )
    write_table(
        wb, '24条DQC规则明细',
        '全渠道经营看板 24 条核心 DQC 校验规则字典（DQC-01 ~ DQC-24）',
        ['规则ID', '所属维度', '规则权重', '严重级别', '目标数据表', '校验指标/字段',
         '运算符', '阈值', '单位', '规则计算口径说明', '依赖看板模块', '责任组'],
        [[r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8], r[9], r[10], r[11]] for r in RULES_DEF],
        [10, 12, 10, 10, 26, 22, 8, 10, 8, 52, 24, 18]
    )
    write_table(
        wb, '汇率与币种基准口径',
        'CNY 统一视图币种折算与汇率监控基准口径（2025-12-12~12-14）',
        ['原币币种', '目标币种', '标准基准汇率', '合法区间下限', '合法区间上限', '调度SLA截止', '空值容忍度', '适用渠道'],
        [
            ['CNY', 'CNY', 1.00, 1.00, 1.00, '05:30:00 CST', '0.00%', '天猫国际/国内旗舰、京东全球购/自营、微信小程序、直营店SH-S01/CD-S01'],
            ['USD', 'CNY', 7.10, 6.80, 7.50, '05:30:00 CST', '0.00%', 'Amazon US、Shopify独立站-北美、TikTok Shop US'],
            ['EUR', 'CNY', 7.80, 7.40, 8.20, '05:30:00 CST', '0.00%', 'Amazon EU-DE、Shopify独立站-欧洲'],
            ['MXN', 'CNY', 0.41, 0.35, 0.48, '05:30:00 CST', '0.00%', 'Mercado Libre MX'],
        ],
        [12, 12, 14, 14, 14, 16, 12, 54]
    )
    wb.save(os.path.join(ATT, '附件01_DQC规则配置与权重字典.xlsx'))

    # ---------- 附件02 重点数据表ETL调度与时效监控日志 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    etl_rows = [
        [j[0], j[1], j[2], j[3], BIZ_DATE, j[4], j[5], j[6], j[7], j[8], j[9]]
        for j in ETL_JOBS
    ]
    write_table(
        wb, 'ETL调度与时效日志',
        f'重点数据表晨间 ETL 调度监控日志（巡检时间 {INSPECT_TIME}，业务日期 {BIZ_DATE}）',
        ['作业ID', '数据表名', '数仓分层', '业务域', '业务日期', 'SLA截止时间', '实际完成时间',
         '调度状态', '产出总行数', '近7日均值行数', '执行日志备注'],
        etl_rows,
        [10, 26, 10, 14, 12, 20, 20, 16, 12, 14, 52]
    )
    part_rows = []
    for c in CHANNEL_RAW:
        part_rows.append([BIZ_DATE, '渠道订单分区', c[0], c[1], c[2], c[3], c[9], c[4] + c[6], c[10]])
    for w in WAREHOUSE_FULFILLMENT:
        part_rows.append([BIZ_DATE, '国内仓网履约分区(出库件数)', w[0], w[1], w[2], 'CNY', w[5], w[3], w[3]])
    for ow in OVERSEAS_PARTITIONS:
        part_rows.append([BIZ_DATE, '海外仓网履约分区(出库件数)', ow[0], ow[1], ow[2], '多币种', ow[4], ow[3], ow[3]])
    write_table(
        wb, '分渠道与分仓分区监控',
        f'2025-12-14 渠道与仓网分区就绪监控明细（共{len(part_rows)}个分区）',
        ['业务日期', '分区类型', '编码', '名称', '所属域', '原币种', '分区就绪标志', '当日原始记录数', '近7日均值'],
        part_rows,
        [12, 14, 12, 28, 12, 10, 14, 16, 12]
    )
    write_table(
        wb, '时效与分区口径说明',
        'ETL 时效与分区完整性判定口径',
        ['口径项', '说明'],
        [
            ['延迟分钟数', '实际完成时间 - SLA截止时间（分钟）；正数表示超SLA延迟，负数或0表示准点/提前'],
            ['P0看板时效(DQC-05)', 'ads_exec_omni_dashboard_d 为早会核心看板总表，SLA 07:00:00 CST 零容忍（延迟<=0分钟）'],
            ['DWD层时效(DQC-06/07)', '允许相对SLA截止时间不超过15分钟容忍窗口'],
            ['分区完整性(DQC-02)', '10大线上线下渠道分区标志均须为「是」且当日有效订单>0'],
        ],
        [24, 88]
    )
    wb.save(os.path.join(ATT, '附件02_重点数据表ETL调度与时效监控日志.xlsx'))

    # ---------- 附件03 表字段空值重复与合规探查样本 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    dwd_p = PROFILE_RAW['dwd_omni_order_detail']
    inv_p = PROFILE_RAW['dwd_inv_fulfillment_detail']
    mem_p = PROFILE_RAW['dws_member_retention_d']
    sku_p = PROFILE_RAW['dws_channel_sku_sales_d']
    fx_p = PROFILE_RAW['dim_fx_rate_daily']
    ads_p = PROFILE_RAW['ads_exec_omni_dashboard_d']

    prof_rows = [
        ['dwd_omni_order_detail', dwd_p['total_rows'], dwd_p['distinct_pk'],
         dwd_p['total_rows'] - dwd_p['distinct_pk'], 'fx_rate_to_cny', dwd_p['fx_null_rows'],
         'order_amt>=0且5枚举', dwd_p['invalid_amt_enum_rows'], '主键=(channel_code,order_id,sku_code)'],
        ['dwd_inv_fulfillment_detail', inv_p['total_rows'], inv_p['total_rows'] - inv_p['waybill_dup_rows'],
         inv_p['waybill_dup_rows'], 'waybill_id(已发货)', inv_p['waybill_null_rows'],
         'warehouse_code主数据映射', inv_p['total_rows'] - inv_p['valid_wh_mapping_rows'], '18条waybill重复属一单多包裹'],
        ['dws_member_retention_d', mem_p['total_rows'], mem_p['total_rows'],
         0, 'unionid', mem_p['unionid_null_rows'],
         'member_id非空', 0, '门店导购开卡缺unionid导致794行空值'],
        ['dws_channel_sku_sales_d', sku_p['total_rows'], sku_p['distinct_pk'],
         0, 'sku_code', 0,
         '棉朵27标准SKU匹配', sku_p['total_rows'] - sku_p['valid_sku_rows'], '主键=(biz_date,channel_code,sku_code)'],
        ['dim_fx_rate_daily', fx_p['total_rows'], fx_p['distinct_pk'],
         0, 'fx_rate', 1,
         '法定区间[6.8,7.5]/[7.4,8.2]/[0.35,0.48]', 1, '2025-12-14 MXN/CNY=NULL'],
        ['ads_exec_omni_dashboard_d', ads_p['total_rows'], ads_p['total_rows'],
         0, 'currency/biz_date', 0,
         'CNY且YYYY-MM-DD', ads_p['total_rows'] - ads_p['valid_ccy_date_rows'], '表层格式与币种规范'],
    ]
    write_table(
        wb, '表字段质量探查统计',
        f'重点表原始质量探查计数（{BIZ_DATE} 批次，07:45 CST 探查产出）',
        ['数据表名', '总行数', '主键去重数', '主键/单号重复数', '重点监控空值字段',
         '空值行数', '有效性校验规则', '有效性异常行数', '探查说明'],
        prof_rows,
        [26, 12, 12, 16, 18, 12, 28, 16, 40]
    )
    fx_rows = [
        [r[0], r[1], r[2], 'NULL' if r[3] is None else f'{r[3]:.2f}', r[4], r[5]]
        for r in FX_SNAPSHOT
    ]
    write_table(
        wb, '汇率维表每日快照',
        'dim_fx_rate_daily 近3日汇率快照（2025-12-12 ~ 2025-12-14）',
        ['汇率日期', '源币种', '目标币种', '汇率值', '数据来源', '拉取状态'],
        fx_rows,
        [14, 10, 10, 14, 22, 22]
    )
    write_table(
        wb, '异常样本明细',
        '质量探查抽样坏数据明细（重复主键 / 汇率空值 / 非法枚举 / 缺失unionid）',
        ['所在表', '渠道/域', '主键/单号', 'SKU编码', '异常类型', '原币金额', '写入汇率', '异常样本说明'],
        ANOMALY_SAMPLES,
        [24, 10, 24, 12, 14, 14, 10, 48]
    )
    wb.save(os.path.join(ATT, '附件03_表字段空值重复与合规探查样本.xlsx'))

    # ---------- 附件04 跨层指标对账与口径漂移明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ch_rows = []
    for c in CHANNEL_RAW:
        code, name, region, ccy, clean_ord, clean_orig, dup_cnt, dup_orig, dwd_fx, _, _ = c
        std_fx = FX_STD[ccy]
        ads_cny = round((clean_orig + dup_orig) * (0.0 if dwd_fx is None else dwd_fx), 2)
        ch_rows.append([
            code, name, region, ccy, std_fx, clean_ord, clean_orig,
            dup_cnt, dup_orig, 'NULL' if dwd_fx is None else dwd_fx,
            clean_ord + dup_cnt, ads_cny
        ])
    write_table(
        wb, '分渠道GMV与汇率折算对账',
        f'2025-12-14 分渠道支付 GMV 跨层原始对账输入表（CNY 统一视图）',
        ['渠道编码', '渠道名称', '区域口径', '原币种', '标准基准汇率', 'ODS去重订单数',
         'ODS去重原币GMV', 'DWD重复行数', 'DWD重复原币GMV', 'DWD实际汇率',
         'ADS输出订单数', 'ADS输出支付GMV(CNY)'],
        ch_rows,
        [10, 28, 10, 10, 14, 14, 16, 12, 16, 12, 14, 20]
    )
    ded_rows = [
        [d[0], d[1], '是' if d[2] else '否', '是' if d[3] else '否', d[4], d[5]]
        for d in NET_GMV_DEDUCTIONS
    ]
    write_table(
        wb, '净GMV口径拆解与扣减明细',
        f'2025-12-14 全渠道净GMV扣减项明细（指标字典v3.0 vs ADS现行旧SQL口径）',
        ['扣减项名称', '当日金额(CNY)', '标准v3.0口径是否剔除', 'ADS现行SQL是否剔除', '主要涉及渠道', '口径差异说明'],
        ded_rows,
        [28, 16, 20, 20, 26, 48]
    )
    ads_sum_cny = round(sum((c[5] + c[7]) * (0.0 if c[8] is None else c[8]) for c in CHANNEL_RAW), 2)
    dwd_rows_total = sum(c[4] + c[6] for c in CHANNEL_RAW)
    wh_rows = [
        ['国内仓配出库件数对账', w[0], w[1], w[3], w[4], w[4] - w[3], w[6]]
        for w in WAREHOUSE_FULFILLMENT
    ]
    wh_rows.extend([
        ['ADS跨视图对账', 'ALL-CH vs ALL-SKU', '分渠道GMV合计 vs 分SKU GMV合计',
         ads_sum_cny, OTHER_CROSS_VIEWS['ads_sku_sum_gmv_cny'],
         round(OTHER_CROSS_VIEWS['ads_sku_sum_gmv_cny'] - ads_sum_cny, 2), 'ADS内部两视图一致'],
        ['ADS公式校验', 'AOV', f'看板展示客单价(元) vs GMV/{dwd_rows_total}行',
         OTHER_CROSS_VIEWS['ads_aov_displayed'],
         round(ads_sum_cny / dwd_rows_total, 2),
         round(round(ads_sum_cny / dwd_rows_total, 2) - OTHER_CROSS_VIEWS['ads_aov_displayed'], 2),
         f'{dwd_rows_total}行下客单价计算自洽'],
        ['历史快照回溯', '2025-12-13', '12-13封存快照 vs 昨日重跑GMV(CNY)',
         OTHER_CROSS_VIEWS['t2_1213_frozen_gmv_cny'],
         OTHER_CROSS_VIEWS['t2_1213_rerun_gmv_cny'],
         OTHER_CROSS_VIEWS['t2_1213_rerun_gmv_cny'] - OTHER_CROSS_VIEWS['t2_1213_frozen_gmv_cny'],
         '历史快照漂移0.014%<0.10%'],
    ])
    write_table(
        wb, '仓配履约与看板视图核对',
        '国内仓配WMS对账、ADS跨视图自洽及12-13历史快照核对',
        ['核对类别', '编码/日期', '核对对象', '基准/封存值', '实际/重跑值', '差额', '核对备注'],
        wh_rows,
        [16, 18, 30, 16, 16, 14, 34]
    )
    wb.save(os.path.join(ATT, '附件04_跨层指标对账与口径漂移明细.xlsx'))

    # ---------- 附件05 发布门禁策略与异常处置SOP ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    write_table(
        wb, '发布门禁裁决矩阵',
        f'全渠道经营看板发布门禁策略（每日刷新时间 {REFRESH_WINDOW}）',
        ['门禁编号', '门禁名称', '触发条件', '强制动作'],
        [[g[0], g[1], g[2], g[3]] for g in GATE_RULES],
        [12, 20, 44, 60]
    )
    write_table(
        wb, '看板模块依赖映射表',
        '经营看板 5 大模块与 24 条 DQC 规则依赖关系',
        ['模块ID', '看板模块名称', '依赖规则数量', '依赖DQC规则清单', '模块业务用途'],
        [[m[0], m[1], len(m[2]), ', '.join(m[2]), m[3]] for m in DASHBOARD_MODULES],
        [10, 28, 14, 52, 46]
    )
    write_table(
        wb, '异常分级处置与SLA台账',
        'DQC 异常分级处置 SOP 与响应时效标准',
        ['异常级别', '响应SLA', '整改时限', '触发发布门禁', '标准处置流程与解封验收要求'],
        [
            ['P0（阻断级）', '15分钟内响应', '2025-12-15 10:30 CST前', '强制阻断对应看板及总览看板(GATE-01)',
             '立即冻结08:30刷新；回退可用历史快照；修复上游/补录汇率/去重回刷并全量复检DQC 100%通过后双签放行'],
            ['P1（严重预警）', '30分钟内响应', '当日14:00 CST前', '带告警提示降级或触发关联告警',
             '定位ETL耗时瓶颈或异常枚举过滤规则，当日午盘前完成热修复并补采验证'],
            ['P2（提示关注）', '2小时内响应', '24小时内（次日批次前）', '不阻断独立模块放行，记录技术债台账',
             '通知对应业务/门店运维侧补全采集字段（如unionid），纳入次日DQC追踪'],
        ],
        [16, 16, 22, 34, 62]
    )
    wb.save(os.path.join(ATT, '附件05_发布门禁策略与异常处置SOP.xlsx'))


# ============================================================
# 6. 生成交付物：《双12大促后经营看板DQC质量巡检与发布阻断报告.xlsx》
# ============================================================
def generate_deliverable(res):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    s = res['summary']

    # Sheet 1: 巡检总览与发布门禁裁决
    ov_rows = [
        ['巡检基准时间', INSPECT_TIME, '双12大促后日常晨间门禁巡检'],
        ['目标业务日期', BIZ_DATE, f'覆盖大促后复盘窗口 {PROMO_WINDOW}'],
        ['统一视图口径', 'CNY人民币统一视图', '基准汇率：USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41'],
        ['DQC规则总数 / 通过 / 失败', f"{s['total_rules']} / {s['pass_count']} / {s['fail_count']}", f"规则通过率 = {s['overall_pass_rate']:.2f}%"],
        ['六维加权综合质量得分', f"{s['total_score']} / 100", '低于85.0分触发GATE-02全局阻断'],
        ['P0 / P1 / P2 失败规则数', f"P0={len(s['p0_fails'])} / P1={len(s['p1_fails'])} / P2={len(s['p2_fails'])}",
         f"P0失败：{', '.join(s['p0_fails'])}"],
        ['门禁命中状态', f"GATE-01={s['gate_hits']['GATE-01']} | GATE-02={s['gate_hits']['GATE-02']} | GATE-03={s['gate_hits']['GATE-03']} | GATE-04={s['gate_hits']['GATE-04']}",
         '4个维度低于60%底线（完整性50%/及时性40%/准确性40%/有效性40%）'],
        ['全局发布门禁最终裁决', s['global_decision'], f"冻结 {REFRESH_WINDOW} 主看板刷新；仅MOD-05独立隔离放行"],
        ['支付GMV跨层偏差(CNY)', f"净偏 {s['pay_gmv_net_diff_cny']:+,.2f}元（{s['pay_gmv_err_pct']:.2f}%）",
         f"ODS真值 {s['clean_pay_gmv_cny']:,.2f} vs ADS输出 {s['ads_pay_gmv_cny']:,.2f}（绝对偏差 {s['pay_gmv_abs_diff_cny']:,.2f}元）"],
        ['异常拆解：重复主键 vs 汇率空值', f"重复虚增 +{s['dup_inflate_total_cny']:,.2f}元 | 汇率缺失 -{s['fx_missing_drop_cny']:,.2f}元",
         f"重复{s['dup_total_rows']}行({s['dup_rate_pct']:.2f}%)；ML-MX 1,840笔MXN折算丢失"],
        ['净GMV口径漂移(v3.0 vs 旧SQL)', f"纯口径漂移 +{s['pure_drift_cny']:,.2f}元（{s['pure_drift_pct']:.2f}%）",
         f"标准v3.0净GMV={s['clean_net_gmv_cny']:,.2f}；ADS终值={s['ads_net_gmv_cny']:,.2f}（正负对冲掩盖真问题）"],
    ]
    write_table(
        wb, '巡检总览与发布门禁裁决',
        '双12大促后经营看板 DQC 质量巡检总览与发布门禁裁决',
        ['巡检指标项', '重算核心结果', '证据与门禁裁决说明'],
        ov_rows,
        [28, 38, 66]
    )

    # Sheet 2: 六维质量得分汇总
    dim_rows = [
        [d['dim'], d['rules'], d['pass_cnt'], d['fail_cnt'], f"{d['pass_rate_pct']:.2f}%",
         d['max_weight'], d['earned'], f"{d['score_pct']:.2f}%",
         '是(<60%告警)' if d['under_60'] else '否(达标)',
         ', '.join(d['failed_ids']) if d['failed_ids'] else '全部通过', d['desc']]
        for d in res['dim_summary']
    ]
    dim_rows.append([
        '合计', s['total_rules'], s['pass_count'], s['fail_count'], f"{s['overall_pass_rate']:.2f}%",
        100, s['total_score'], f"{s['total_score']:.2f}%",
        '全局阻断(<85分)', ', '.join(s['p0_fails'] + s['p1_fails'] + s['p2_fails']), '六维加权总评'
    ])
    write_table(
        wb, '六维质量得分汇总',
        'DQC 六大质量维度得分与通过率汇总（总分 51/100，通过率 58.33%）',
        ['质量维度', '规则数', '通过数', '失败数', '规则通过率', '维度满分',
         '实得分数', '维度得分率', '触发GATE-03(<60%)', '失败规则ID', '维度口径'],
        dim_rows,
        [12, 10, 10, 10, 12, 10, 10, 12, 18, 28, 34]
    )

    # Sheet 3: 24条DQC规则校验明细
    r_rows = [
        [r['rule_id'], r['dim'], r['weight'], r['sev'], r['table'], r['scope'],
         f"{r['op']} {r['thresh']}{r['unit']}", r['actual_disp'], r['status'],
         r['earned'], r['module'], r['note']]
        for r in res['rule_results']
    ]
    write_table(
        wb, '24条DQC规则校验明细',
        '24 条核心 DQC 规则逐条校验明细与得分矩阵',
        ['规则ID', '维度', '权重', '严重级', '目标数据表', '校验字段/指标',
         '门限阈值', '实测观测值', '校验结果', '实得权重', '关联看板模块', '异常原因/依据'],
        r_rows,
        [10, 10, 8, 8, 26, 22, 14, 34, 10, 10, 24, 52]
    )

    # Sheet 4: 重点表与跨层金额对账
    rec_rows = []
    for x in res['ch_calc']:
        rec_rows.append([
            x['code'], x['name'], x['region'], x['ccy'], x['std_fx'],
            x['clean_orders'], x['clean_orig'], x['clean_cny'],
            x['dup_rows'], x['dup_inflate_cny'],
            'NULL' if x['dwd_fx'] is None else x['dwd_fx'],
            x['ads_orders'], x['ads_cny'], x['diff_cny'],
            '重复虚增' if x['dup_rows'] > 0 else ('汇率空值丢失' if x['dwd_fx'] is None else '完全一致')
        ])
    rec_rows.append([
        'ALL', '全渠道支付GMV合计(CNY)', '全渠道', 'CNY', '-',
        s['clean_total_orders'], '-', s['clean_pay_gmv_cny'],
        s['dup_total_rows'], s['dup_inflate_total_cny'], '-',
        s['dwd_total_rows'], s['ads_pay_gmv_cny'], s['pay_gmv_net_diff_cny'],
        f"绝对误差合计{s['pay_gmv_abs_diff_cny']:,.2f}元"
    ])
    rec_rows.append([
        'CB', '跨境站点GMV小计(CNY)', '跨境', 'CNY', '-',
        sum(x['clean_orders'] for x in res['ch_calc'] if x['region'] == '跨境'), '-', s['clean_cb_gmv_cny'],
        sum(x['dup_rows'] for x in res['ch_calc'] if x['region'] == '跨境'),
        sum(x['dup_inflate_cny'] for x in res['ch_calc'] if x['region'] == '跨境'), '-',
        sum(x['ads_orders'] for x in res['ch_calc'] if x['region'] == '跨境'),
        s['ads_cb_gmv_cny'], s['cb_diff_cny'], f"跨境误差率{s['cb_err_pct']:.2f}%"
    ])
    rec_rows.append([
        'NET', '全渠道净GMV(v3.0标准 vs ADS)', '全渠道', 'CNY', '-',
        '-', '-', s['clean_net_gmv_cny'],
        '-', s['pure_drift_cny'], '-',
        '-', s['ads_net_gmv_cny'], s['net_gmv_final_diff_cny'],
        f"纯口径漂移+{s['pure_drift_cny']:,.2f}元({s['pure_drift_pct']:.2f}%)被数据误差正负掩盖"
    ])
    write_table(
        wb, '重点表与跨层金额对账',
        '分渠道支付 GMV 汇率折算与净 GMV 口径漂移跨层对账表（CNY）',
        ['渠道编码', '渠道/指标名称', '区域', '原币种', '标准汇率', 'ODS去重订单',
         'ODS去重原币', '标准折算GMV(CNY)', '重复行数', '重复虚增(CNY)',
         'DWD汇率', 'ADS订单数', 'ADS输出(CNY)', '终值偏差(CNY)', '差异归因'],
        rec_rows,
        [10, 26, 8, 8, 10, 12, 14, 16, 10, 14, 10, 12, 16, 14, 34]
    )

    # Sheet 5: 看板模块阻断与隔离清单
    mod_rows = [
        [m['module_id'], m['module_name'], m['dep_count'], ', '.join(m['dep_rules']),
         ', '.join(m['fail_rules']) if m['fail_rules'] else '无',
         ', '.join(m['p0_fails']) if m['p0_fails'] else '无',
         m['decision'], m['action']]
        for m in res['module_decisions']
    ]
    write_table(
        wb, '看板模块阻断与隔离清单',
        '2025-12-15 08:30 CST 经营看板分模块发布门禁裁决清单',
        ['模块ID', '看板模块名称', '依赖规则数', '依赖规则清单', '失败规则清单',
         'P0阻断规则', '模块发布裁决', '执行处置动作'],
        mod_rows,
        [10, 26, 12, 34, 24, 20, 22, 52]
    )

    # Sheet 6: 根因定位与整改放行计划
    fix_rows = [
        ['FIX-01', 'P0', 'DQC-01/DQC-10/DQC-21', 'dim_fx_rate_daily & dwd_omni_order_detail',
         '汇率缺失空值(-528,080.00元)', '跨境财务数据组', '15分钟响应 / 09:30前完成',
         '补录2025-12-14 MXN/CNY=0.41，维表作业增加非空及区间强校验，重跑DWD/ADS补齐ML-MX 1,840笔订单CNY值'],
        ['FIX-02', 'P0', 'DQC-17/DQC-09', 'dwd_omni_order_detail',
         '订单主键重复(+132,324.00元)', '数据平台ETL组', '15分钟响应 / 10:00前完成',
         '在ODS->DWD引入(channel_code,order_id,sku_code)窗口去重及MERGE幂等写入，清除AMZ-US 148条与微信小程序164条重复行'],
        ['FIX-03', 'P0', 'DQC-13', 'ads_exec_omni_dashboard_d',
         '净GMV口径漂移(+418,500.00元, 3.03%)', '指标治理组', '15分钟响应 / 10:15前完成',
         '切换ADS层SQL至指标字典v3.0口径，显式剔除CANCELLED取消单262,400元与未发货仅退款156,100元'],
        ['FIX-04', 'P0', 'DQC-05/DQC-06', 'dwd_omni_order_detail & ads_exec_omni_dashboard_d',
         '晨间ETL任务延迟(+52m/+38m)', '数据平台ETL组', '30分钟响应 / 次日批次前优化',
         '大促窗口扩容DWD Spark并发度并将调度基线前移30分钟，保障07:00 CST前准点产出'],
        ['FIX-05', 'P1', 'DQC-22', 'dwd_omni_order_detail',
         '测试负金额与UNKNOWN_STATUS枚举(96条)', '数据平台ETL组', '30分钟响应 / 14:00前完成',
         '在DWD清洗层过滤测试冲销单(18条)并补充TikTok US新状态码枚举映射(78条)'],
        ['FIX-06', 'P2', 'DQC-04', 'dws_member_retention_d',
         '门店新客unionid缺失(794行, 93.70%)', '会员运营数据组', '2小时响应 / 24h内整改',
         '协同SH-S01/CD-S01门店POS升级强校验引导扫码绑定微信unionid'],
    ]
    write_table(
        wb, '根因定位与整改放行计划',
        'DQC 异常根因定位、责任团队 SLA 与解封重跑放行计划',
        ['整改项', '优先级', '关联规则', '影响表', '异常定性与金额影响', '责任团队', 'SLA与完成期限', '技术整改与解封验证动作'],
        fix_rows,
        [10, 10, 20, 30, 28, 16, 22, 64]
    )

    wb.save(os.path.join(DEL, '双12大促后经营看板DQC质量巡检与发布阻断报告.xlsx'))


def build_stats(res):
    s = res['summary']
    return dict(
        tid=TID,
        scenario='棉朵BloomBaby 双12大促后全渠道经营看板6维DQC日巡检监控与发布阻断',
        inspect_time=INSPECT_TIME,
        biz_date=BIZ_DATE,
        fx_baseline=FX_STD,
        summary=s,
        dimensions=res['dim_summary'],
        channels=res['ch_calc'],
        rules={r['rule_id']: r for r in res['rule_results']},
        modules=res['module_decisions'],
    )


def main():
    res = run_dqc_engine()
    generate_attachments()
    generate_deliverable(res)
    stats = build_stats(res)
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    s = res['summary']
    print('generated attachments=5 deliverables=1 stats=', sp)
    print(f"Rules: {s['pass_count']}/{s['total_rules']} ({s['overall_pass_rate']}%), Score={s['total_score']}/100")
    print(f"P0_FAIL={s['p0_fails']}, P1_FAIL={s['p1_fails']}, P2_FAIL={s['p2_fails']}")
    print(f"Decision={s['global_decision']}")
    print(f"CleanPayGMV={s['clean_pay_gmv_cny']:,.2f}, ADSPayGMV={s['ads_pay_gmv_cny']:,.2f}, NetDiff={s['pay_gmv_net_diff_cny']:+,.2f} ({s['pay_gmv_err_pct']}%)")
    print(f"DupInflate=+{s['dup_inflate_total_cny']:,.2f}, FXMissing=-{s['fx_missing_drop_cny']:,.2f}, PureDrift=+{s['pure_drift_cny']:,.2f} ({s['pure_drift_pct']}%)")
    for d in res['dim_summary']:
        print(f"  Dim {d['dim']}: {d['pass_cnt']}/{d['rules']} ({d['pass_rate_pct']}%), score={d['earned']}/{d['max_weight']} ({d['score_pct']}%)")


if __name__ == '__main__':
    main()
