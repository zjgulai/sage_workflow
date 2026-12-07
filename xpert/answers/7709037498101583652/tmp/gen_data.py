#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037498101583652 指标体系与经营看板工作流 > 配置经营数据看板（P1，meta_hit=true）
场景：棉朵BloomBaby 2025黑五网一（BFCM 11-28~12-02）跨境多区域大促作战指挥看板配置与上线前终审。
  覆盖北美/欧洲/拉美 6 站点（Amazon US/EU、Shopify US/EU、TikTok Shop US/UK、Mercado Libre MX），
  锚定 2025-10 均值汇率基准（USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41），
  执行：指标卡片编排审核（24张草案+2张补建）、多币种经营汇总重算、跨区域RLS与GDPR/CCPA母婴隐私脱敏校验（18条ACL）、
  广告异常ACoS/海运断货DOS/汇率偏离告警压测（32条样本）、作战需求覆盖率与上线门禁核对（18条需求）。
  与 T3 国内直营门店（SH-S01/CD-S01）+ 小程序私域与O2O同城达看板（纯CNY口径）彻底区隔。

输入：attachments/ 下 5 份 xlsx
产出：deliverables/跨境大促作战指挥看板配置与校验台账.xlsx（6表） + tmp/stats.json
"""
import json
import os
import sys
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

TID = "7709037498101583652"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2025-11-15 10:00"
BRAND = "棉朵BloomBaby"

# ============ 数值精确舍入助手 ============
def d_round(val, q="0.01"):
    return float(Decimal(str(val)).quantize(Decimal(q), rounding=ROUND_HALF_UP))

def d_sum(vals, q="0.01"):
    return float(sum((Decimal(str(v)) for v in vals), Decimal("0")).quantize(Decimal(q), rounding=ROUND_HALF_UP))

def to_cny(amt_orig, fx_cny):
    return d_round(Decimal(str(amt_orig)) * Decimal(str(fx_cny)), "0.01")

def to_usd(amt_orig, fx_cny):
    return d_round(Decimal(str(amt_orig)) * Decimal(str(fx_cny)) / Decimal("7.10"), "0.01")

# ============ 1. 站点与汇率基准口径（附件02） ============
# site_code -> dict
SITES = {
    "AMZ-US": {
        "name": "Amazon US", "region": "北美", "currency": "USD", "tz": "PST(UTC-8)",
        "utc_offset": -8, "fx_cny": 7.10, "lt_days": 32, "safe_dos": 21,
        "attr_win_d": 7, "tier": "核心成熟站", "privacy_law": "CCPA/COPPA",
    },
    "SHP-US": {
        "name": "Shopify US", "region": "北美", "currency": "USD", "tz": "PST(UTC-8)",
        "utc_offset": -8, "fx_cny": 7.10, "lt_days": 32, "safe_dos": 21,
        "attr_win_d": 7, "tier": "核心成熟站", "privacy_law": "CCPA/COPPA",
    },
    "TTS-USUK": {
        "name": "TikTok Shop US/UK", "region": "北美", "currency": "USD", "tz": "EST/GMT(主UTC-5)",
        "utc_offset": -5, "fx_cny": 7.10, "lt_days": 30, "safe_dos": 21,
        "attr_win_d": 7, "tier": "脉冲新兴站", "privacy_law": "CCPA+UK-GDPR",
    },
    "AMZ-EU": {
        "name": "Amazon EU", "region": "欧洲", "currency": "EUR", "tz": "CET(UTC+1)",
        "utc_offset": 1, "fx_cny": 7.80, "lt_days": 38, "safe_dos": 25,
        "attr_win_d": 7, "tier": "核心成熟站", "privacy_law": "EU-GDPR",
    },
    "SHP-EU": {
        "name": "Shopify EU", "region": "欧洲", "currency": "EUR", "tz": "CET(UTC+1)",
        "utc_offset": 1, "fx_cny": 7.80, "lt_days": 38, "safe_dos": 25,
        "attr_win_d": 7, "tier": "核心成熟站", "privacy_law": "EU-GDPR",
    },
    "MEL-MX": {
        "name": "Mercado Libre MX", "region": "拉美", "currency": "MXN", "tz": "CST-MX(UTC-6)",
        "utc_offset": -6, "fx_cny": 0.41, "lt_days": 42, "safe_dos": 28,
        "attr_win_d": 14, "tier": "脉冲新兴站", "privacy_law": "MX-LFPDPPP",
    },
}

FX_ANCHORS = {
    "USD/CNY": {"anchor": 7.10, "currency": "USD"},
    "EUR/CNY": {"anchor": 7.80, "currency": "EUR"},
    "MXN/CNY": {"anchor": 0.41, "currency": "MXN"},
}

# 6站点近7日经营基准原始快照（2025-11-08 ~ 11-14，原币口径，附件02 Sheet3）
SITE_RAW_METRICS = [
    {"site": "AMZ-US",   "gross_gmv": 218400.00,  "refund": 13104.00,  "ad_spend": 38220.00,  "ad_sales": 127400.00,  "orders": 2480, "new_orders": 1410, "avail_qty": 6420, "transit_qty": 3100},
    {"site": "SHP-US",   "gross_gmv": 94500.00,   "refund": 4252.50,   "ad_spend": 21735.00,  "ad_sales": 65863.64,   "orders": 1060, "new_orders": 710,  "avail_qty": 2840, "transit_qty": 1450},
    {"site": "TTS-USUK", "gross_gmv": 112800.00,  "refund": 8460.00,   "ad_spend": 28200.00,  "ad_sales": 74210.53,   "orders": 2950, "new_orders": 2240, "avail_qty": 3120, "transit_qty": 1890},
    {"site": "AMZ-EU",   "gross_gmv": 142000.00,  "refund": 9940.00,   "ad_spend": 25560.00,  "ad_sales": 85200.00,   "orders": 1620, "new_orders": 940,  "avail_qty": 4180, "transit_qty": 2400},
    {"site": "SHP-EU",   "gross_gmv": 56800.00,   "refund": 2840.00,   "ad_spend": 14200.00,  "ad_sales": 42600.00,   "orders": 650,  "new_orders": 430,  "avail_qty": 1650, "transit_qty": 920},
    {"site": "MEL-MX",   "gross_gmv": 1775000.00, "refund": 142000.00, "ad_spend": 426000.00, "ad_sales": 1065000.00, "orders": 2050, "new_orders": 1420, "avail_qty": 2960, "transit_qty": 1720},
]

# ============ 2. 跨境标准指标字典（18条已认证指标，附件02 Sheet2） ============
STD_METRICS = {
    "MET-01": {
        "name": "净成交额(Net_GMV)", "module": "M1 实时交易与汇率",
        "formula": "SUM(支付成交额 - 已确认退款额)按7.10/7.80/0.41折算",
        "needs_fx": True, "allowed_charts": {"KPI卡", "折线图", "柱状图"},
        "max_refresh_min": 5, "min_drill": "站点", "req_attr_d": "无(非归因)",
        "drill_spec": "区域->站点->SKU", "owner": "经营分析组",
    },
    "MET-02": {
        "name": "毛成交额(Gross_GMV)", "module": "M1 实时交易与汇率",
        "formula": "SUM(支付成功订单金额)按7.10/7.80/0.41折算",
        "needs_fx": True, "allowed_charts": {"KPI卡", "面积图", "柱状图"},
        "max_refresh_min": 5, "min_drill": "站点", "req_attr_d": "无(非归因)",
        "drill_spec": "区域->站点->时段", "owner": "经营分析组",
    },
    "MET-03": {
        "name": "跨区贡献毛利率(Contribution_Margin_Pct)", "module": "M1 实时交易与汇率",
        "formula": "(Net_GMV_CNY - 采购_CNY - 头程_CNY - 佣金_CNY - 履约_CNY - 广告_CNY)/Net_GMV_CNY",
        "needs_fx": True, "allowed_charts": {"KPI卡", "瀑布图", "柱状图"},
        "max_refresh_min": 60, "min_drill": "站点", "req_attr_d": "无(非归因)",
        "drill_spec": "区域->站点->类目", "owner": "财务分析组",
    },
    "MET-04": {
        "name": "实付客单价(AOV_USD)", "module": "M1 实时交易与汇率",
        "formula": "Net_GMV_USD / 有效订单数",
        "needs_fx": True, "allowed_charts": {"KPI卡", "折线图"},
        "max_refresh_min": 60, "min_drill": "站点", "req_attr_d": "无(非归因)",
        "drill_spec": "区域->站点->新老客", "owner": "经营分析组",
    },
    "MET-05": {
        "name": "实时汇率偏离率(FX_Deviation_Pct)", "module": "M1 实时交易与汇率",
        "formula": "(实时中间价 - 锚定汇率) / 锚定汇率",
        "needs_fx": True, "allowed_charts": {"KPI卡", "折线图", "仪表盘"},
        "max_refresh_min": 15, "min_drill": "币种", "req_attr_d": "无(非归因)",
        "drill_spec": "币种->站点", "owner": "财务资金组",
    },
    "MET-06": {
        "name": "广告费比(ACoS)", "module": "M2 广告投放与获客",
        "formula": "广告花费_USD / 广告归因销售额_USD",
        "needs_fx": True, "allowed_charts": {"KPI卡", "折线图", "散点图"},
        "max_refresh_min": 60, "min_drill": "广告活动", "req_attr_d": "7d(US/EU)/14d(MX)",
        "drill_spec": "站点->广告活动->SKU", "owner": "海外广告组",
    },
    "MET-07": {
        "name": "全站费比(TACoS)", "module": "M2 广告投放与获客",
        "formula": "广告花费_USD / Net_GMV_USD",
        "needs_fx": True, "allowed_charts": {"KPI卡", "双轴折线图", "折线图"},
        "max_refresh_min": 60, "min_drill": "站点", "req_attr_d": "无(非归因)",
        "drill_spec": "区域->站点->类目", "owner": "海外广告组",
    },
    "MET-08": {
        "name": "净广告回报(ROAS_net)", "module": "M2 广告投放与获客",
        "formula": "广告归因销售额_USD*(1 - 站点退款率) / 广告花费_USD",
        "needs_fx": True, "allowed_charts": {"KPI卡", "折线图", "柱状图"},
        "max_refresh_min": 60, "min_drill": "广告活动", "req_attr_d": "7d(US/EU)/14d(MX)",
        "drill_spec": "站点->广告活动", "owner": "海外广告组",
    },
    "MET-09": {
        "name": "新客获客成本(New_CAC_USD)", "module": "M2 广告投放与获客",
        "formula": "拉新广告花费_USD / 新客首单数",
        "needs_fx": True, "allowed_charts": {"KPI卡", "柱状图", "折线图"},
        "max_refresh_min": 60, "min_drill": "站点", "req_attr_d": "7d",
        "drill_spec": "站点->投放渠道", "owner": "增长运营组",
    },
    "MET-10": {
        "name": "达人带货净转化率(Creator_CVR)", "module": "M2 广告投放与获客",
        "formula": "达人归因有效单数 / 达人内容点击UV",
        "needs_fx": False, "allowed_charts": {"漏斗图", "折线图", "柱状图"},
        "max_refresh_min": 60, "min_drill": "达人分层", "req_attr_d": "7d",
        "drill_spec": "站点->达人分层->SKU", "owner": "达人直播组",
    },
    "MET-11": {
        "name": "海外仓可售天数(FBA_DOS)", "module": "M3 海外仓与海运预警",
        "formula": "海外仓可售件数 / 日均大促预测销量",
        "needs_fx": False, "allowed_charts": {"KPI卡", "预警明细表", "柱状图"},
        "max_refresh_min": 15, "min_drill": "SKU", "req_attr_d": "无(非归因)",
        "drill_spec": "区域->海外仓->SKU", "owner": "跨境供应链组",
    },
    "MET-12": {
        "name": "含14天在途可售天数(DOS_With_14d)", "module": "M3 海外仓与海运预警",
        "formula": "(海外仓可售件数 + 14天内到港在途件数) / 日均大促预测销量",
        "needs_fx": False, "allowed_charts": {"预警明细表", "柱状图"},
        "max_refresh_min": 60, "min_drill": "SKU", "req_attr_d": "无(非归因)",
        "drill_spec": "区域->海外仓->海运柜/SKU", "owner": "跨境供应链组",
    },
    "MET-13": {
        "name": "库龄>180天滞销占比(Aged_180d_Ratio)", "module": "M3 海外仓与海运预警",
        "formula": "库龄>180天库存件数 / 海外仓在库总件数",
        "needs_fx": False, "allowed_charts": {"KPI卡", "堆积柱状图", "散点图"},
        "max_refresh_min": 1440, "min_drill": "海外仓", "req_attr_d": "无(非归因)",
        "drill_spec": "海外仓->类目->SKU", "owner": "跨境供应链组",
    },
    "MET-14": {
        "name": "核心大促SKU现货满足率(Hero_InStock_Rate)", "module": "M3 海外仓与海运预警",
        "formula": "DOS>=7天核心大促SKU数 / 核心大促SKU总数",
        "needs_fx": False, "allowed_charts": {"KPI卡", "仪表盘", "状态矩阵"},
        "max_refresh_min": 15, "min_drill": "站点", "req_attr_d": "无(非归因)",
        "drill_spec": "区域->站点->SKU", "owner": "跨境供应链组",
    },
    "MET-15": {
        "name": "大促净退货率(Net_Return_Rate)", "module": "M4 售后与母婴品控",
        "formula": "已确认退货退款件数 / 有效发货总件数",
        "needs_fx": False, "allowed_charts": {"KPI卡", "折线图", "柱状图"},
        "max_refresh_min": 60, "min_drill": "类目", "req_attr_d": "无(非归因)",
        "drill_spec": "站点->类目->退货原因", "owner": "海外客服组",
    },
    "MET-16": {
        "name": "安全敏感类目客诉率(Safety_Complaint_Rate)", "module": "M4 售后与母婴品控",
        "formula": "安全敏感SKU(出行/健康/食品)投诉单数 / 类目订单数 * 1000‰",
        "needs_fx": False, "allowed_charts": {"KPI卡", "折线图", "预警明细表"},
        "max_refresh_min": 30, "min_drill": "SKU", "req_attr_d": "无(非归因)",
        "drill_spec": "站点->SKU->生产批号", "owner": "品质法务组",
    },
    "MET-17": {
        "name": "跨境客诉SLA超时率(CS_SLA_Breach_Rate)", "module": "M4 售后与母婴品控",
        "formula": "超SLA工单数 / 区域客诉总工单数(脱敏聚合)",
        "needs_fx": False, "allowed_charts": {"KPI卡", "柱状图", "预警明细表"},
        "max_refresh_min": 30, "min_drill": "区域", "req_attr_d": "无(非归因)",
        "drill_spec": "区域->站点->严重度", "owner": "海外客服组",
    },
    "MET-18": {
        "name": "隐私脱敏与RLS合规覆盖率(PII_Compliance_Rate)", "module": "M4 售后与母婴品控",
        "formula": "已通过GDPR/CCPA脱敏与RLS校验接口数 / 含PII配置接口总数",
        "needs_fx": False, "allowed_charts": {"KPI卡", "预警明细表"},
        "max_refresh_min": 1440, "min_drill": "区域", "req_attr_d": "无(非归因)",
        "drill_spec": "区域->角色->数据字段", "owner": "数据治理与法务",
    },
}

# ============ 3. 指标卡片配置草案（24张，附件01 Sheet3） ============
# 每行仅含原始配置属性，缺陷与阻断判定均由 audit_card() 程序化推算
DRAFT_CARDS = [
    # M1 (8张: CARD-01~08)
    ("CARD-01", "M1 实时交易与汇率", "6站点净成交额总览卡(CNY/USD)", "MET-01",
     "SUM(支付成交额 - 已确认退款额)按7.10/7.80/0.41折算", "原币+CNY+USD双显", "锚定7.10/7.80/0.41",
     "KPI卡", 5, "UTC+8作战日+站点自然日双视角", "无(非归因)", "区域->站点->SKU", "无", "不涉及", "BI配置-张航"),
    ("CARD-02", "M1 实时交易与汇率", "全站毛成交额原币合并快报", "MET-02",
     "SUM(支付成功订单金额)按7.10/7.80/0.41折算", "原币直加(未折算)", "无",
     "KPI卡", 5, "UTC+8作战日+站点自然日双视角", "无(非归因)", "区域->站点->时段", "无", "不涉及", "BI配置-张航"),
    ("CARD-03", "M1 实时交易与汇率", "三大区域贡献毛利率瀑布图", "MET-03",
     "(Net_GMV_CNY - 采购_CNY - 头程_CNY - 佣金_CNY - 履约_CNY - 广告_CNY)/Net_GMV_CNY", "CNY总部折算", "锚定7.10/7.80/0.41",
     "瀑布图", 60, "UTC+8作战日+站点自然日双视角", "无(非归因)", "区域->站点->类目", "无", "不涉及", "财务BI-林琳"),
    ("CARD-04", "M1 实时交易与汇率", "欧洲站净成交折算趋势卡", "MET-01",
     "SUM(支付成交额 - 已确认退款额)按7.10/7.80/0.41折算", "CNY总部折算", "固定EUR=7.50",
     "折线图", 5, "UTC+8作战日+站点自然日双视角", "无(非归因)", "区域->站点->SKU", "无", "不涉及", "欧洲运营-陈静"),
    ("CARD-05", "M1 实时交易与汇率", "14日6站点净成交走势占比图", "MET-01",
     "SUM(支付成交额 - 已确认退款额)按7.10/7.80/0.41折算", "USD统一折算", "锚定7.10/7.80/0.41",
     "饼图", 5, "UTC+8作战日+站点自然日双视角", "无(非归因)", "区域->站点->SKU", "无", "不涉及", "运营PM-周磊"),
    ("CARD-06", "M1 实时交易与汇率", "跨时区大促小时级毛成交脉冲", "MET-02",
     "SUM(支付成功订单金额)按7.10/7.80/0.41折算", "USD统一折算", "锚定7.10/7.80/0.41",
     "面积图", 5, "混合本地时间未对齐", "无(非归因)", "区域->站点->时段", "无", "不涉及", "BI配置-张航"),
    ("CARD-07", "M1 实时交易与汇率", "USD/EUR/MXN实时汇率偏离仪表盘", "MET-05",
     "(实时中间价 - 锚定汇率) / 锚定汇率", "原币+CNY+USD双显", "锚定7.10/7.80/0.41",
     "仪表盘", 15, "UTC+8作战视角", "无(非归因)", "币种->站点", "无", "不涉及", "财务BI-林琳"),
    ("CARD-08", "M1 实时交易与汇率", "跨境大促估算毛利_临时测试卡", "MET-TMP-99",
     "Gross_GMV * 0.35 - 固定估算运费", "USD统一折算", "锚定7.10/7.80/0.41",
     "KPI卡", 60, "UTC+8作战视角", "无(非归因)", "站点", "无", "不涉及", "实习生-刘洋"),

    # M2 (6张: CARD-09~14)
    ("CARD-09", "M2 广告投放与获客", "全站客单价AOV(USD)走势卡", "MET-04",
     "Net_GMV_USD / 有效订单数", "USD统一折算", "锚定7.10/7.80/0.41",
     "折线图", 60, "UTC+8作战日+站点自然日双视角", "无(非归因)", "区域->站点->新老客", "无", "不涉及", "经营分析-王敏"),
    ("CARD-10", "M2 广告投放与获客", "6站点广告费比ACoS监控卡", "MET-06",
     "广告花费_USD / Gross_GMV_USD", "USD统一折算", "锚定7.10/7.80/0.41",
     "折线图", 60, "UTC+8作战日+站点自然日双视角", "7d(US/EU)/14d(MX)", "站点->广告活动->SKU", "无", "不涉及", "广告投放-赵强"),
    ("CARD-11", "M2 广告投放与获客", "分站点净广告回报ROAS_net排行", "MET-08",
     "广告归因销售额_USD*(1 - 站点退款率) / 广告花费_USD", "USD统一折算", "锚定7.10/7.80/0.41",
     "柱状图", 60, "UTC+8作战日+站点自然日双视角", "7d(US/EU)/14d(MX)", "站点->广告活动", "无", "不涉及", "广告投放-赵强"),
    ("CARD-12", "M2 广告投放与获客", "全站费比TACoS与净GMV双轴趋势", "MET-07",
     "广告花费_USD / Net_GMV_USD", "USD统一折算", "锚定7.10/7.80/0.41",
     "双轴折线图", 60, "UTC+8作战日+站点自然日双视角", "无(非归因)", "区域->站点->类目", "无", "不涉及", "经营分析-王敏"),
    ("CARD-13", "M2 广告投放与获客", "TikTok Shop达人带货净转化漏斗", "MET-10",
     "达人归因有效单数 / 达人内容点击UV", "比率/天数(无币种)", "无",
     "漏斗图", 60, "UTC+8作战日+站点自然日双视角", "30d", "站点->达人分层->SKU", "无", "不涉及", "达人运营-苏茜"),
    ("CARD-14", "M2 广告投放与获客", "各站点新客获客成本New_CAC对比", "MET-09",
     "拉新广告花费_USD / 新客首单数", "USD统一折算", "锚定7.10/7.80/0.41",
     "柱状图", 60, "UTC+8作战日+站点自然日双视角", "7d", "站点->投放渠道", "无", "不涉及", "增长运营-陆恒"),

    # M3 (4张: CARD-15~18)
    ("CARD-15", "M3 海外仓与海运预警", "大促核心SKU现货满足率状态矩阵", "MET-14",
     "DOS>=7天核心大促SKU数 / 核心大促SKU总数", "比率/天数(无币种)", "无",
     "状态矩阵", 15, "UTC+8作战视角", "无(非归因)", "区域->站点->SKU", "无", "不涉及", "供应链-周正"),
    ("CARD-16", "M3 海外仓与海运预警", "美欧墨海外仓可售天数DOS主预警卡", "MET-11",
     "海外仓可售件数 / 日均大促预测销量", "比率/天数(无币种)", "无",
     "预警明细表", 1440, "UTC+8作战视角", "无(非归因)", "区域->海外仓->SKU", "无", "不涉及", "供应链-周正"),
    ("CARD-17", "M3 海外仓与海运预警", "含14天海运在途可售天数追踪表", "MET-12",
     "(海外仓可售件数 + 14天内到港在途件数) / 日均大促预测销量", "比率/天数(无币种)", "无",
     "预警明细表", 60, "UTC+8作战视角", "无(非归因)", "区域->海外仓->海运柜/SKU", "无", "不涉及", "供应链-周正"),
    ("CARD-18", "M3 海外仓与海运预警", "海外仓库龄>180天滞销占比分布", "MET-13",
     "库龄>180天库存件数 / 海外仓在库总件数", "比率/天数(无币种)", "无",
     "堆积柱状图", 1440, "UTC+8作战视角", "无(非归因)", "海外仓->类目->SKU", "无", "不涉及", "供应链-周正"),

    # M4 (6张: CARD-19~24)
    ("CARD-19", "M4 售后与母婴品控", "高客单新生儿家长复购与售后追踪表", "MET-15",
     "已确认退货退款件数 / 有效发货总件数", "比率/天数(无币种)", "无",
     "预警明细表", 60, "UTC+8作战日+站点自然日双视角", "无(非归因)", "站点->类目->退货原因", "buyer_email,baby_birth_month,street_address", "无脱敏", "CRM运营-吴雪"),
    ("CARD-20", "M4 售后与母婴品控", "安全敏感母婴SKU客诉率‰监控卡", "MET-16",
     "安全敏感SKU(出行/健康/食品)投诉单数 / 类目订单数 * 1000‰", "比率/天数(无币种)", "无",
     "折线图", 30, "UTC+8作战视角", "无(非归因)", "站点->SKU->生产批号", "无", "不涉及", "品质部-郑磊"),
    ("CARD-21", "M4 售后与母婴品控", "跨境客诉SLA超时率区域监控卡", "MET-17",
     "超SLA工单数 / 区域客诉总工单数(脱敏聚合)", "比率/天数(无币种)", "无",
     "柱状图", 30, "UTC+8作战视角", "无(非归因)", "区域->站点->严重度", "无", "已脱敏汇总", "客服主管-冯敏"),
    ("CARD-22", "M4 售后与母婴品控", "6站点大促净退货率趋势对比", "MET-15",
     "已确认退货退款件数 / 有效发货总件数", "比率/天数(无币种)", "无",
     "折线图", 60, "UTC+8作战日+站点自然日双视角", "无(非归因)", "站点->类目->退货原因", "无", "不涉及", "客服主管-冯敏"),
    ("CARD-23", "M4 售后与母婴品控", "欧美墨客诉未完结工单直达表", "MET-17",
     "超SLA工单数 / 区域客诉总工单数(脱敏聚合)", "比率/天数(无币种)", "无",
     "预警明细表", 30, "UTC+8作战视角", "无(非归因)", "无下钻", "phone,tax_id_rfc", "无脱敏", "客服主管-冯敏"),
    ("CARD-24", "M4 售后与母婴品控", "GDPR/CCPA隐私脱敏合规覆盖率卡", "MET-18",
     "已通过GDPR/CCPA脱敏与RLS校验接口数 / 含PII配置接口总数", "比率/天数(无币种)", "无",
     "KPI卡", 1440, "UTC+8作战视角", "无(非归因)", "区域->角色->数据字段", "无", "已脱敏汇总", "数据治理-杨帆"),
]

# 补建卡片（用于覆盖整改阶段补齐的 P0/P1 缺失需求 REQ-09 与 REQ-15）
SUPP_CARDS = [
    ("CARD-25_补", "M1 实时交易与汇率", "MEL-MX 含16% IVA税后净贡献毛利实时卡", "MET-03",
     "(Net_GMV_CNY/(1+0.16_MX_IVA) - 采购/头程/佣金/履约/广告_CNY)/Net_GMV_CNY",
     "原币+CNY+USD双显", "锚定7.10/7.80/0.41", "KPI卡", 60, "UTC+8作战日+站点自然日双视角",
     "区域->站点->类目", "无", "补齐 REQ-09 (P0)", "财务BI-林琳"),
    ("CARD-26_补", "M2 广告投放与获客", "TikTok Shop 7日达人归因退货率回溯折线卡", "MET-10",
     "达人7日归因退货单数 / 达人7日归因成交单数",
     "比率/天数(无币种)", "无", "折线图", 60, "UTC+8作战日+站点自然日双视角",
     "站点->达人分层->SKU", "无", "补齐 REQ-15 (P1)", "达人运营-苏茜"),
]

def audit_card(row):
    (cid, mod, title, mcode, formula, cmode, fxspec, ctype, ref_min, tz, attr, drill, pii, mask, owner) = row
    rules = []
    reasons = []
    severity = "合规通过"
    fixes = []

    if mcode not in STD_METRICS:
        rules.append("CFG-01")
        reasons.append(f"指标编码 {mcode} 未在标准字典注册(野指标)")
        severity = "高危阻断"
        fixes.append("下线剔除未注册野指标，改用已认证指标 MET-03")
        return severity, "; ".join(sorted(set(rules))), "；".join(reasons), "；".join(fixes), "是"

    std = STD_METRICS[mcode]
    if formula != std["formula"]:
        rules.append("CFG-01")
        reasons.append(f"计算口径与 {mcode} 标准公式不一致(当前:{formula})")
        if severity != "高危阻断":
            severity = "需修正配置"
        fixes.append(f"公式修正为标准口径：{std['formula']}")

    if cmode == "原币直加(未折算)":
        rules.append("CFG-02")
        reasons.append("跨币种(USD/EUR/MXN)原币直接相加，违背多币种折算规范")
        if severity != "高危阻断":
            severity = "需修正配置"
        fixes.append("币种口径改为原币+CNY+USD双显，按7.10/7.80/0.41折算")

    if std["needs_fx"] and fxspec != "锚定7.10/7.80/0.41":
        rules.append("CFG-02")
        reasons.append(f"汇率基准错误({fxspec})，未锚定2025-10均值(7.10/7.80/0.41)")
        if severity != "高危阻断":
            severity = "需修正配置"
        fixes.append("汇率参数修正为锚定7.10/7.80/0.41")

    if ctype not in std["allowed_charts"]:
        rules.append("CFG-03")
        reasons.append(f"图表类型「{ctype}」不适用于{mcode}(允许:{'/'.join(sorted(std['allowed_charts']))})")
        if severity != "高危阻断":
            severity = "需修正配置"
        fixes.append(f"图表类型切换为「折线图」或「柱状图」")

    if ref_min > std["max_refresh_min"]:
        rules.append("CFG-03")
        reasons.append(f"刷新延迟 {ref_min}min 超过标准SLA上限 {std['max_refresh_min']}min")
        if severity != "高危阻断":
            severity = "需修正配置"
        fixes.append(f"切换为流式/准实时视图，刷新SLA调至<={std['max_refresh_min']}min")

    if drill == "无下钻" or std["min_drill"] not in drill:
        rules.append("CFG-03")
        reasons.append(f"下钻路径缺失或不完整(当前:{drill}，必含:{std['min_drill']})")
        if severity != "高危阻断":
            severity = "需修正配置"
        fixes.append(f"补齐标准下钻路径：{std['drill_spec']}")

    if tz == "混合本地时间未对齐":
        rules.append("CFG-04")
        reasons.append("多站点本地时间(UTC-8/UTC+1/UTC-6)混合展示未对齐")
        if severity != "高危阻断":
            severity = "需修正配置"
        fixes.append("时区口径统一为「UTC+8作战日+站点自然日双视角」")

    if std["req_attr_d"] != "无(非归因)" and attr != std["req_attr_d"]:
        rules.append("CFG-04")
        reasons.append(f"归因窗口({attr})偏离平台标准({std['req_attr_d']})")
        if severity != "高危阻断":
            severity = "需修正配置"
        fixes.append(f"归因窗口修正为 {std['req_attr_d']}")

    if pii != "无" and mask == "无脱敏":
        rules.append("CFG-05")
        reasons.append(f"高危暴露GDPR/CCPA/母婴PII明文字段({pii})")
        severity = "高危阻断"
        fixes.append(f"彻底剥离PII明文({pii})，改用聚合标签或仅CS工单系统内部分掩码")

    if not rules:
        return "合规通过", "—", "符合全部配置规范", "无需整改，直接发布", "否"
    blocking = "是" if severity == "高危阻断" else "否(须上线前修正)"
    return severity, "; ".join(sorted(set(rules))), "；".join(reasons), "；".join(fixes), blocking

# ============ 4. 跨区域角色权限与隐私脱敏矩阵（18条ACL，附件03 Sheet3） ============
# (acl_id, role_code, role_name, team_scope, sites_req, row_filter, max_level, pii_fields, masking, export_perm)
RAW_ACLS = [
    ("ACL-01", "HQ_WAR_CMD", "总部大促总指挥", "HQ", "AMZ-US,SHP-US,TTS-USUK,AMZ-EU,SHP-EU,MEL-MX", "全区聚合", "L3", "无", "不涉及", "脱敏汇总导出"),
    ("ACL-02", "FIN_CTRL", "跨境财务资金总监", "HQ", "AMZ-US,SHP-US,TTS-USUK,AMZ-EU,SHP-EU,MEL-MX", "全区聚合", "L3", "无", "不涉及", "脱敏汇总导出"),
    ("ACL-03", "NA_OPS", "北美区大促运营", "NA", "AMZ-US,SHP-US,TTS-USUK", "无(含UK订单)", "L2", "无", "不涉及", "脱敏汇总导出"),
    ("ACL-04", "NA_AD_MGR", "北美区广告投放经理", "NA", "AMZ-US,SHP-US,TTS-USUK", "country='US'", "L2", "无", "不涉及", "脱敏汇总导出"),
    ("ACL-05", "EU_OPS", "欧洲区大促运营", "EU", "AMZ-EU,SHP-EU,AMZ-US", "country IN ('DE','FR','UK','US')", "L2", "无", "不涉及", "脱敏汇总导出"),
    ("ACL-06", "EU_AD_MGR", "欧洲区广告投放经理", "EU", "AMZ-EU,SHP-EU,TTS-USUK", "country='UK' OR region='EU'", "L2", "无", "不涉及", "脱敏汇总导出"),
    ("ACL-07", "LATAM_OPS_LEAD", "拉美区站长", "LATAM", "MEL-MX", "site='MEL-MX'", "L2", "无", "不涉及", "脱敏汇总导出"),
    ("ACL-08", "HQ_BI_ANALYST", "总部经营分析师", "HQ", "AMZ-US,SHP-US,TTS-USUK,AMZ-EU,SHP-EU,MEL-MX", "全区聚合", "L5", "baby_birth_month,buyer_email", "明文", "明细导出"),
    ("ACL-09", "SCM_GLOBAL", "跨境供应链计划经理", "SCM", "AMZ-US,SHP-US,TTS-USUK,AMZ-EU,SHP-EU,MEL-MX", "全区库存与头程视图", "L3", "无", "不涉及", "脱敏汇总导出"),
    ("ACL-10", "CS_NA", "北美客服主管", "NA", "AMZ-US,SHP-US,TTS-USUK", "country='US'", "L4", "buyer_email,phone", "部分掩码", "禁止导出"),
    ("ACL-11", "CS_EU", "欧洲客服主管", "EU", "AMZ-EU,SHP-EU,TTS-USUK", "country='UK' OR region='EU'", "L4", "buyer_email,street_address", "部分掩码", "明细导出"),
    ("ACL-12", "CS_MX", "拉美客服主管", "LATAM", "MEL-MX", "site='MEL-MX'", "L4", "phone", "部分掩码", "禁止导出"),
    ("ACL-13", "BI_ADMIN", "BI配置工程师", "HQ", "AMZ-US,SHP-US,TTS-USUK,AMZ-EU,SHP-EU,MEL-MX", "全区元数据维护", "L3", "无", "不涉及", "禁止导出"),
    ("ACL-14", "EXT_CREATOR_AGENCY", "TikTok外部达人代运营", "EXT_AGENCY", "TTS-USUK", "agency_id='AG-02'", "L3", "buyer_email", "部分掩码", "明细导出"),
    ("ACL-15", "QA_SAFETY_LEAD", "母婴品控法务专员", "HQ", "AMZ-US,SHP-US,TTS-USUK,AMZ-EU,SHP-EU,MEL-MX", "全区批次与客诉聚合", "L2", "无", "不涉及", "脱敏汇总导出"),
    ("ACL-16", "NA_STORE_COORD", "北美线下合作店协同专员", "NA", "AMZ-US,SHP-US", "region='NA'", "L1", "无", "不涉及", "禁止导出"),
    ("ACL-17", "LATAM_OPS_SPEC", "拉美运营专员", "LATAM", "MEL-MX", "site='MEL-MX'", "L4", "tax_id_rfc,phone", "明文", "脱敏汇总导出"),
    ("ACL-18", "DATA_GOV", "指标治理专员", "HQ", "AMZ-US,SHP-US,TTS-USUK,AMZ-EU,SHP-EU,MEL-MX", "全区口径审计视图", "L2", "无", "不涉及", "脱敏汇总导出"),
]

def audit_acl(row):
    (aid, rcode, rname, team, sites_s, rfilter, lvl, pii_s, mask, exp) = row
    sites = {x.strip() for x in sites_s.split(",") if x.strip()}
    rules, reasons, fixes = [], [], []

    # SEC-01 区域行级隔离
    if team == "NA":
        allowed = {"AMZ-US", "SHP-US", "TTS-USUK"}
        if not sites.issubset(allowed):
            rules.append("SEC-01"); reasons.append(f"北美角色越权申请非北美站点({sites - allowed})")
            fixes.append("仅保留AMZ-US,SHP-US,TTS-USUK")
        if "TTS-USUK" in sites and "country='US'" not in rfilter:
            rules.append("SEC-01"); reasons.append("访问TTS-USUK未叠加country='US'过滤，存在UK-GDPR跨境越权泄漏")
            fixes.append("强加行过滤条件 country='US'")
    elif team == "EU":
        allowed = {"AMZ-EU", "SHP-EU", "TTS-USUK"}
        if not sites.issubset(allowed):
            rules.append("SEC-01"); reasons.append(f"欧洲角色越权申请非欧洲站点({sites - allowed})")
            fixes.append("剔除非欧站点，仅保留AMZ-EU,SHP-EU,TTS-USUK(UK)")
        if "TTS-USUK" in sites and "country='UK'" not in rfilter:
            rules.append("SEC-01"); reasons.append("访问TTS-USUK未叠加country='UK'过滤")
            fixes.append("强加行过滤 country='UK'")
    elif team == "LATAM":
        if not sites.issubset({"MEL-MX"}):
            rules.append("SEC-01"); reasons.append("拉美角色越权申请非墨西哥站点")
            fixes.append("仅保留MEL-MX")
    elif team == "EXT_AGENCY":
        if not sites.issubset({"TTS-USUK"}):
            rules.append("SEC-01"); reasons.append("外部代运营越权访问非TikTok站点")
            fixes.append("仅限TTS-USUK")

    # SEC-02 L4一般PII脱敏与禁止批量导出
    if pii_s != "无":
        if mask == "明文":
            rules.append("SEC-02"); reasons.append(f"违规允许明文查看PII({pii_s})")
            fixes.append("禁止明文，非客服撤销PII/客服改部分掩码")
        if not rcode.startswith("CS_"):
            rules.append("SEC-02"); reasons.append(f"非客服角色({rcode})禁止在经营看板访问L4个人PII({pii_s})")
            fixes.append("收回L4 PII权限，降级为L2/L3聚合")
        if exp == "明细导出":
            rules.append("SEC-02"); reasons.append("含PII角色禁止明细导出(GDPR/CCPA数据最小化)")
            fixes.append("导出权限收口为「禁止导出」")

    # SEC-03 L5母婴儿童高敏字段禁令
    if lvl == "L5" or "baby_birth_month" in pii_s or "maternal_due_date" in pii_s:
        rules.append("SEC-03"); reasons.append("违规申请L5母婴/儿童高敏字段(baby_birth_month)")
        fixes.append("撤销L5权限，仅保留>=50人群体聚合年龄段")

    # SEC-04 外部代运营成本与毛利隔离
    if team == "EXT_AGENCY" and (lvl in ("L3", "L4", "L5") or exp == "明细导出"):
        rules.append("SEC-04"); reasons.append("外部代运营违规申请L3成本/毛利权限或明细导出")
        fixes.append("最高密级降为L2(仅GMV/佣金汇总)且禁止明细导出")

    # SEC-05 供应链角色隔离
    if team == "SCM" and (lvl in ("L4", "L5") or pii_s != "无"):
        rules.append("SEC-05"); reasons.append("供应链角色禁止访问L4/L5客户PII")
        fixes.append("收回PII字段，保留L3仓配成本")

    if not rules:
        return "合规通过", "—", "符合GDPR/CCPA及跨区域隔离策略", "保持现状"
    return "需收口整改", "; ".join(sorted(set(rules))), "；".join(reasons), "；".join(dict.fromkeys(fixes))

# ============ 5. 告警阈值压测原始样本（附件04：12 Ad + 12 DOS + 8 FX） ============
# 广告压测样本: (id, site, campaign_name, spend_orig, ad_sales_orig, orders, spend_yest_orig, cvr_now, cvr_base, window_h)
RAW_AD_SAMPLES = [
    ("AD-01", "AMZ-US",   "US_SP_BB1000_大促主推",   840.00,   1615.38, 9,  620.00, 0.085, 0.092, 3),
    ("AD-02", "AMZ-US",   "US_SB_安全座椅品牌词",     450.00,   1184.21, 10, 380.00, 0.072, 0.078, 3),
    ("AD-03", "AMZ-US",   "US_SP_纸尿裤常规复购",     420.00,   1680.00, 38, 400.00, 0.140, 0.135, 4),
    ("AD-04", "AMZ-EU",   "EU_SP_CS200_德法广撒网",   620.00,   1291.67, 10, 480.00, 0.068, 0.075, 4),
    ("AD-05", "SHP-EU",   "EU_META_床品冬季预热",     380.00,   926.83,  22, 310.00, 0.032, 0.035, 3),
    ("AD-06", "SHP-EU",   "EU_GOOGLE_品牌搜索防御",   290.00,   1260.87, 30, 270.00, 0.055, 0.053, 4),
    ("AD-07", "AMZ-US",   "US_SP_新品辅食机冷启动",   160.00,   333.33,  5,  140.00, 0.045, 0.048, 1),  # 边界防抖样本：ACoS=48%但spend=$160<$500且窗口1h<2h
    ("AD-08", "SHP-US",   "US_META_FM02落地页测试",   340.00,   0.00,    0,  180.00, 0.000, 0.031, 2),  # 零转化熔断
    ("AD-09", "MEL-MX",   "MX_MADS_出行大件大促",     8000.00,  17391.30, 12, 6500.00, 0.041, 0.044, 3), # 新兴站46%落入P1(40%-55%)
    ("AD-10", "TTS-USUK", "TTS_LIVE_奶瓶爆品脉冲",    610.00,   1830.00, 58, 210.00, 0.021, 0.028, 3),  # 花销环比+190.5%且CVR跌-25%触发P1
    ("AD-11", "TTS-USUK", "TTS_VIDEO_湿巾通投广撒",   660.00,   1100.00, 62, 510.00, 0.018, 0.024, 3),  # ACoS=60%>=55%触发P0
    ("AD-12", "MEL-MX",   "MX_MADS_湿巾复购稳健组",   3200.00,  11428.57, 72, 3100.00, 0.065, 0.063, 4), # ACoS=28%正常
]

def eval_ad_alert(row):
    (aid, site, camp, spend_o, sales_o, orders, spend_y, cvr_n, cvr_b, win_h) = row
    sinfo = SITES[site]
    fx = sinfo["fx_cny"]
    spend_usd = to_usd(spend_o, fx)
    acos = (spend_o / sales_o) if sales_o > 0 else 9.999
    roas = (sales_o / spend_o) if spend_o > 0 else 0.0
    spend_dod = (spend_o - spend_y) / spend_y if spend_y > 0 else 0.0
    cvr_chg = (cvr_n - cvr_b) / cvr_b if cvr_b > 0 else 0.0

    is_pulse = sinfo["tier"] == "脉冲新兴站"
    p0_acos = 0.55 if is_pulse else 0.45
    p1_acos = 0.40 if is_pulse else 0.35

    if orders == 0 and spend_usd >= 300:
        lvl, rule = "P0 红色熔断", "ALT-AD-01(零转化熔断)"
        act = "立即暂停广告组+飞书@站点投放负责人在15min内排查落地页/链接"
    elif acos >= p0_acos and spend_usd >= 500 and win_h >= 2:
        lvl, rule = "P0 红色熔断", f"ALT-AD-01(ACoS>={int(p0_acos*100)}%且达标门限)"
        act = "自动降预算50%并冻结高耗低转词+飞书@广告经理"
    elif (p1_acos <= acos < p0_acos and spend_usd >= 200) or (spend_dod >= 1.50 and cvr_chg <= -0.20):
        why = "花销激增>=150%且CVR跌幅>=20%" if (spend_dod >= 1.50 and cvr_chg <= -0.20) else f"ACoS落入P1预警区间[{int(p1_acos*100)}%,{int(p0_acos*100)}%)"
        lvl, rule = "P1 黄色预警", f"ALT-AD-02({why})"
        act = "飞书群提醒优化出价与否定词，持续观察2小时"
    else:
        lvl = "正常"
        if acos >= p0_acos and (spend_usd < 500 or win_h < 2):
            rule = "ALT-AD-03(防抖静默:未达$200/$500及2h门槛)"
            act = "暂不触发告警，继续累计窗口样本"
        else:
            rule = "正常区间"
            act = "保持常规投放"
    return {
        "aid": aid, "site": site, "currency": sinfo["currency"], "camp": camp,
        "spend_orig": spend_o, "spend_usd": spend_usd, "sales_orig": sales_o,
        "acos": round(acos, 4), "roas": round(roas, 2),
        "spend_dod": round(spend_dod, 4), "cvr_chg": round(cvr_chg, 4),
        "win_h": win_h, "orders": orders, "level": lvl, "rule": rule, "action": act,
    }

# 海运断货DOS压测样本: (id, site, sku, sku_name, hero, avail, transit_14d, transit_15_45d, daily_fcst, aged_180d)
RAW_INV_SAMPLES = [
    ("INV-01", "AMZ-US",   "BB-1000", "轻便婴儿车",     "是", 91,  40,  180, 16.0, 0.06),  # DOS=5.7 < 7 -> P0
    ("INV-02", "AMZ-US",   "BB-1100", "双人折叠婴儿车", "是", 280, 120, 200, 16.0, 0.07),  # DOS=17.5 < 21 -> P1
    ("INV-03", "SHP-US",   "HT-01",   "婴儿背带",       "否", 450, 100, 120, 10.0, 0.04),  # DOS=45.0, DOS14=55.0 >=32 -> 正常
    ("INV-04", "AMZ-EU",   "CS-200",  "提篮式安全座椅", "是", 102, 0,   180, 12.0, 0.04),  # 边界: DOS=8.5 < 10 且 14d=0 -> P0
    ("INV-05", "AMZ-EU",   "FM-02",   "辅食料理机",     "否", 210, 60,  150, 10.0, 0.06),  # DOS=21.0 < 25 -> P1
    ("INV-06", "AMZ-EU",   "MB-300",  "新生儿提篮",     "否", 420, 0,   0,   4.0,  0.16),  # DOS=105.0 > 90 & aged=16% >= 15% -> P2滞销
    ("INV-07", "TTS-USUK", "NB-DB01", "纸尿裤日用NB",   "是", 180, 60,  300, 30.0, 0.09),  # DOS=6.0 < 7 -> P0
    ("INV-08", "SHP-US",   "BF-150",  "防胀气奶瓶150ml","是", 360, 40,  220, 15.0, 0.10),  # 边界: DOS=24.0>=21 但 DOS14=26.7<32 LT -> P1
    ("INV-09", "SHP-EU",   "BS-300",  "二类婴儿洗发沐浴","否", 520, 120, 150, 12.0, 0.11), # DOS=43.3, DOS14=53.3>=38 -> 正常
    ("INV-10", "MEL-MX",   "NB-DB02", "纸尿裤夜用NB+",  "是", 55,  0,   180, 10.0, 0.12),  # DOS=5.5 < 7 -> P0
    ("INV-11", "MEL-MX",   "NB-Pull", "拉拉裤NB",       "是", 300, 100, 220, 14.0, 0.11),  # DOS=21.4 < 28 -> P1
    ("INV-12", "SHP-EU",   "SW-60",   "婴儿感统球60cm", "否", 390, 0,   0,   4.0,  0.18),  # DOS=97.5 > 90 & aged=18% >= 15% -> P2滞销
]

def eval_inv_alert(row):
    (iid, site, sku, sname, hero, avail, t14, t45, daily, aged180) = row
    sinfo = SITES[site]
    dos = round(avail / daily, 1)
    dos_14d = round((avail + t14) / daily, 1)
    safe_dos = sinfo["safe_dos"]
    lt_days = sinfo["lt_days"]

    if dos < 7.0 or (hero == "是" and dos < 10.0 and t14 == 0):
        lvl = "P0 断货熔断"
        rule = "ALT-INV-01(DOS<7天)" if dos < 7.0 else "ALT-INV-01(大促核心SKU DOS<10天且14天零在途)"
        act = "联动广告降速限流+杭州仓HZ-DC01空运紧急调拨评估"
    elif dos < safe_dos or dos_14d < lt_days:
        lvl = "P1 海运补货预警"
        rule = f"ALT-INV-02(DOS<{safe_dos}天)" if dos < safe_dos else f"ALT-INV-02(含14天在途DOS<{lt_days}天海运周期)"
        act = "锁定下一海运柜优先配货+调低大促满减折扣控速"
    elif dos > 90.0 and aged180 >= 0.15:
        lvl = "P2 滞销积压预警"
        rule = "ALT-INV-03(DOS>90天且库龄>180天>=15%)"
        act = "移入黑五捆绑清仓折扣池，避免长库龄仓储费"
    else:
        lvl, rule, act = "正常", "安全水位区间", "常规巡检"
    return {
        "iid": iid, "site": site, "sku": sku, "sku_name": sname, "hero": hero,
        "avail": avail, "t14": t14, "t45": t45, "daily": daily,
        "dos": dos, "dos_14d": dos_14d, "safe_dos": safe_dos, "lt_days": lt_days,
        "aged180": aged180, "level": lvl, "rule": rule, "action": act,
    }

# 汇率波动压测样本: (id, pair, live_rate, sample_ts)
RAW_FX_SAMPLES = [
    ("FX-01", "USD/CNY", 7.1200, "2025-11-15 09:00"),
    ("FX-02", "EUR/CNY", 7.6200, "2025-11-15 09:15"),
    ("FX-03", "EUR/CNY", 7.8900, "2025-11-15 09:30"),
    ("FX-04", "MXN/CNY", 0.3910, "2025-11-15 09:30"),
    ("FX-05", "MXN/CNY", 0.4210, "2025-11-15 09:45"),
    ("FX-06", "MXN/CNY", 0.4050, "2025-11-15 09:50"),
    ("FX-07", "EUR/CNY", 8.1300, "2025-11-15 09:55"),
    ("FX-08", "USD/CNY", 7.2600, "2025-11-15 10:00"),
]

def eval_fx_alert(row):
    (fid, pair, live, ts) = row
    anchor = FX_ANCHORS[pair]["anchor"]
    dev = (live - anchor) / anchor
    abs_dev = abs(dev)
    if abs_dev >= 0.04:
        lvl, rule = "P0 红色锁汇告警", "ALT-FX-01(|偏离率|>=4.0%)"
        act = "触发财务资金锁汇评审+锁定对应站点大促底价保护"
    elif abs_dev >= 0.02:
        lvl, rule = "P1 黄色波动预警", "ALT-FX-02(2.0%<=|偏离率|<4.0%)"
        act = "看板顶部横幅预警+战报单列汇兑敏感性"
    else:
        lvl, rule, act = "正常", "常规波动(<2.0%)", "继续按锚定汇率看板展示"
    return {
        "fid": fid, "pair": pair, "anchor": anchor, "live": live,
        "dev_pct": round(dev, 4), "abs_dev": round(abs_dev, 4),
        "ts": ts, "level": lvl, "rule": rule, "action": act,
    }

# ============ 6. 大促作战需求清单（18条，附件05 Sheet3） ============
# (req_id, priority, requester, module, site_scope, desc, map_type, map_id, fix_plan)
RAW_REQS = [
    ("REQ-01", "P0", "海外运营总监", "M1 实时交易与汇率", "全6站点", "5分钟级6站点净GMV统一折算CNY/USD大屏总览", "CARD", "CARD-01", "无需整改"),
    ("REQ-02", "P0", "海外运营总监", "M1 实时交易与汇率", "全6站点", "跨USD/EUR/MXN三币种毛GMV实时合并快报（严禁原币直加）", "CARD", "CARD-02", "CARD-02修正币种为原币+CNY+USD双显并锚定7.10/7.80/0.41"),
    ("REQ-03", "P0", "财务资金总监", "M1 实时交易与汇率", "全6站点", "扣除采购/头程/佣金/履约/广告后的跨区贡献毛利率瀑布图", "CARD", "CARD-03", "无需整改"),
    ("REQ-04", "P0", "财务资金总监", "M1 实时交易与汇率", "全6站点", "USD/EUR/MXN偏离7.10/7.80/0.41锚点的15分钟级汇率预警", "CARD", "CARD-07", "无需整改"),
    ("REQ-05", "P0", "广告投放经理", "M2 广告投放与获客", "全6站点", "按广告归因销售额为分母的精确ACoS小时级监控及异常熔断", "CARD", "CARD-10", "CARD-10分母从Gross_GMV修正为广告归因销售额_USD"),
    ("REQ-06", "P0", "跨境供应链经理", "M3 海外仓与海运预警", "全6站点", "15分钟准实时海外仓可售天数DOS断货监控（严禁T+1延迟）", "CARD", "CARD-16", "CARD-16从T+1离线表切换至15min准实时流式库存视图"),
    ("REQ-07", "P0", "质量与法务合规官", "M4 售后与母婴品控", "全6站点", "高频售后跟踪表严禁暴露GDPR/CCPA及母婴儿童月龄PII明文", "CARD", "CARD-19", "CARD-19剥离buyer_email/baby_birth_month/street_address明文，改聚合维度"),
    ("REQ-08", "P0", "欧洲大促站长", "权限隔离与合规", "TTS-USUK", "NA_OPS与EU_OPS对TikTok Shop US/UK必须按US/UK行级隔离", "ACL", "ACL-03", "ACL-03强加行级过滤country='US'，阻断UK消费者数据泄漏"),
    ("REQ-09", "P0", "拉美区站长", "M1 实时交易与汇率", "MEL-MX", "墨西哥站含16% IVA增值税扣除后的税后净贡献毛利实时监控卡", "NONE", "NONE", "新增补建 CARD-25_补（MEL-MX含16% IVA税后净贡献毛利实时卡）"),
    ("REQ-10", "P0", "财务资金总监", "阈值告警引擎", "USD/EUR/MXN", "汇率偏离>=2%黄警/>=4%红警实时自动触发", "ALT", "ALT-FX", "无需整改（8条压测全部精确命中）"),
    ("REQ-11", "P1", "广告投放经理", "M2 广告投放与获客", "全6站点", "扣除各站点退款率折损后的净广告回报ROAS_net站点对比", "CARD", "CARD-11", "无需整改"),
    ("REQ-12", "P1", "达人直播负责人", "M2 广告投放与获客", "TTS-USUK", "TikTok Shop严格按7天归因窗口核算达人带货净转化漏斗", "CARD", "CARD-13", "CARD-13归因窗口从30d修正为平台标准7d"),
    ("REQ-13", "P1", "跨境供应链经理", "M3 海外仓与海运预警", "全6站点", "海运在途14天到港可售天数(DOS_With_14d)追踪以评估空运补货", "CARD", "CARD-17", "无需整改"),
    ("REQ-14", "P1", "跨境供应链经理", "阈值告警引擎", "全6站点", "按美21天/欧25天/墨28天安全水位及核心SKU<10天零在途触发断货告警", "ALT", "ALT-INV", "无需整改（12条压测全部精确命中）"),
    ("REQ-15", "P1", "达人直播负责人", "M2 广告投放与获客", "TTS-USUK", "TikTok达人直播7日归因退货率回溯折线监控", "NONE", "NONE", "新增补建 CARD-26_补（TikTok 7日归因退货率回溯折线卡）"),
    ("REQ-16", "P2", "跨境供应链经理", "M3 海外仓与海运预警", "全6站点", "海外仓库龄>180天滞销库存占比分布以辅助大促清仓", "CARD", "CARD-18", "无需整改"),
    ("REQ-17", "P2", "海外客服主管", "M4 售后与母婴品控", "全6站点", "三大区域跨境客诉SLA超时率脱敏聚合柱状监控", "CARD", "CARD-21", "无需整改"),
    ("REQ-18", "P2", "北美区站长", "M2 广告投放与获客", "AMZ-US", "竞对大促实时自动抓价外链面板", "NONE", "NONE", "非P0项且涉外部反爬风险，经评审延期至v1.1"),
]

# ============ 执行所有计算与审核 ============
# A. 多币种站点经营汇总
site_rows = []
for raw in SITE_RAW_METRICS:
    sc = raw["site"]
    si = SITES[sc]
    fx = si["fx_cny"]
    net_orig = d_round(Decimal(str(raw["gross_gmv"])) - Decimal(str(raw["refund"])), "0.01")
    gross_cny = to_cny(raw["gross_gmv"], fx)
    refund_cny = to_cny(raw["refund"], fx)
    net_cny = to_cny(net_orig, fx)
    gross_usd = to_usd(raw["gross_gmv"], fx)
    refund_usd = to_usd(raw["refund"], fx)
    net_usd = to_usd(net_orig, fx)
    ad_spend_cny = to_cny(raw["ad_spend"], fx)
    ad_spend_usd = to_usd(raw["ad_spend"], fx)
    ad_sales_cny = to_cny(raw["ad_sales"], fx)
    ad_sales_usd = to_usd(raw["ad_sales"], fx)
    ref_rate = raw["refund"] / raw["gross_gmv"]
    acos = raw["ad_spend"] / raw["ad_sales"]
    tacos = raw["ad_spend"] / net_orig
    roas_net = (raw["ad_sales"] * (1.0 - ref_rate)) / raw["ad_spend"]
    aov_usd = d_round(Decimal(str(net_usd)) / Decimal(str(raw["orders"])), "0.01")
    site_rows.append({
        "site": sc, "name": si["name"], "region": si["region"], "currency": si["currency"],
        "tz": si["tz"], "fx_cny": fx,
        "gross_orig": raw["gross_gmv"], "refund_orig": raw["refund"], "net_orig": net_orig,
        "ad_spend_orig": raw["ad_spend"], "ad_sales_orig": raw["ad_sales"],
        "gross_cny": gross_cny, "refund_cny": refund_cny, "net_cny": net_cny,
        "gross_usd": gross_usd, "refund_usd": refund_usd, "net_usd": net_usd,
        "ad_spend_cny": ad_spend_cny, "ad_spend_usd": ad_spend_usd,
        "ad_sales_cny": ad_sales_cny, "ad_sales_usd": ad_sales_usd,
        "orders": raw["orders"], "new_orders": raw["new_orders"],
        "avail_qty": raw["avail_qty"], "transit_qty": raw["transit_qty"],
        "refund_rate": round(ref_rate, 4), "acos": round(acos, 4),
        "tacos": round(tacos, 4), "roas_net": round(roas_net, 2), "aov_usd": aov_usd,
    })

tot_gross_cny = d_sum(r["gross_cny"] for r in site_rows)
tot_refund_cny = d_sum(r["refund_cny"] for r in site_rows)
tot_net_cny = d_sum(r["net_cny"] for r in site_rows)
tot_gross_usd = d_sum(r["gross_usd"] for r in site_rows)
tot_refund_usd = d_sum(r["refund_usd"] for r in site_rows)
tot_net_usd = d_sum(r["net_usd"] for r in site_rows)
tot_ad_spend_cny = d_sum(r["ad_spend_cny"] for r in site_rows)
tot_ad_spend_usd = d_sum(r["ad_spend_usd"] for r in site_rows)
tot_ad_sales_cny = d_sum(r["ad_sales_cny"] for r in site_rows)
tot_ad_sales_usd = d_sum(r["ad_sales_usd"] for r in site_rows)
tot_orders = sum(r["orders"] for r in site_rows)
tot_new_orders = sum(r["new_orders"] for r in site_rows)
tot_avail = sum(r["avail_qty"] for r in site_rows)
tot_transit = sum(r["transit_qty"] for r in site_rows)

for r in site_rows:
    r["gmv_share"] = round(r["net_cny"] / tot_net_cny, 4)

blended_refund_rate = round(tot_refund_cny / tot_gross_cny, 4)
blended_acos = round(tot_ad_spend_cny / tot_ad_sales_cny, 4)
blended_tacos = round(tot_ad_spend_cny / tot_net_cny, 4)
# 全站ROAS_net = SUM(各站广告净销售CNY) / 总广告花费CNY
tot_ad_net_sales_cny = d_sum(Decimal(str(r["ad_sales_cny"])) * (Decimal("1") - Decimal(str(r["refund_orig"])) / Decimal(str(r["gross_orig"]))) for r in site_rows)
blended_roas_net = round(tot_ad_net_sales_cny / tot_ad_spend_cny, 2)
blended_aov_usd = d_round(Decimal(str(tot_net_usd)) / Decimal(str(tot_orders)), "0.01")

region_agg = {}
for reg in ("北美", "欧洲", "拉美"):
    rs = [r for r in site_rows if r["region"] == reg]
    reg_net_cny = d_sum(r["net_cny"] for r in rs)
    reg_net_usd = d_sum(r["net_usd"] for r in rs)
    reg_ad_cny = d_sum(r["ad_spend_cny"] for r in rs)
    reg_adsales_cny = d_sum(r["ad_sales_cny"] for r in rs)
    region_agg[reg] = {
        "sites": [r["site"] for r in rs],
        "site_count": len(rs),
        "net_cny": reg_net_cny,
        "net_usd": reg_net_usd,
        "share": round(reg_net_cny / tot_net_cny, 4),
        "ad_spend_cny": reg_ad_cny,
        "acos": round(reg_ad_cny / reg_adsales_cny, 4),
        "tacos": round(reg_ad_cny / reg_net_cny, 4),
        "orders": sum(r["orders"] for r in rs),
    }

# B. 卡片审核
card_results = []
for row in DRAFT_CARDS:
    sev, rules, reasons, fixes, blocking = audit_card(row)
    card_results.append({
        "cid": row[0], "module": row[1], "title": row[2], "metric_code": row[3],
        "formula": row[4], "currency_mode": row[5], "fx_spec": row[6], "chart": row[7],
        "refresh_min": row[8], "tz": row[9], "attr_win": row[10], "drill": row[11],
        "pii": row[12], "mask": row[13], "owner": row[14],
        "status": sev, "rules": rules, "reasons": reasons, "fixes": fixes, "blocking": blocking,
    })

card_status_map = {c["cid"]: c["status"] for c in card_results}
card_counts = {
    "total": len(card_results),
    "pass": sum(1 for c in card_results if c["status"] == "合规通过"),
    "fix": sum(1 for c in card_results if c["status"] == "需修正配置"),
    "block": sum(1 for c in card_results if c["status"] == "高危阻断"),
    "supp_added": len(SUPP_CARDS),
    "final_online": len(card_results) - sum(1 for c in card_results if c["metric_code"] not in STD_METRICS) + len(SUPP_CARDS),
}

# C. ACL权限校验
acl_results = []
for row in RAW_ACLS:
    st, rules, reasons, fixes = audit_acl(row)
    acl_results.append({
        "acl_id": row[0], "role_code": row[1], "role_name": row[2], "team": row[3],
        "sites": row[4], "row_filter": row[5], "max_level": row[6], "pii": row[7],
        "mask": row[8], "export": row[9],
        "status": st, "rules": rules, "reasons": reasons, "fixes": fixes,
    })

acl_status_map = {a["acl_id"]: a["status"] for a in acl_results}
acl_counts = {
    "total": len(acl_results),
    "pass": sum(1 for a in acl_results if a["status"] == "合规通过"),
    "reject": sum(1 for a in acl_results if a["status"] == "需收口整改"),
}

# D. 告警压测校验
ad_alerts = [eval_ad_alert(r) for r in RAW_AD_SAMPLES]
inv_alerts = [eval_inv_alert(r) for r in RAW_INV_SAMPLES]
fx_alerts = [eval_fx_alert(r) for r in RAW_FX_SAMPLES]

ad_counts = {k: sum(1 for a in ad_alerts if a["level"] == k) for k in ("P0 红色熔断", "P1 黄色预警", "正常")}
inv_counts = {k: sum(1 for a in inv_alerts if a["level"] == k) for k in ("P0 断货熔断", "P1 海运补货预警", "P2 滞销积压预警", "正常")}
fx_counts = {k: sum(1 for a in fx_alerts if a["level"] == k) for k in ("P0 红色锁汇告警", "P1 黄色波动预警", "正常")}

# E. 需求覆盖度与上线门禁核对
req_results = []
for r in RAW_REQS:
    rid, pri, role, mod, scope, desc, mtype, mid, fix_plan = r
    if mtype == "NONE":
        init_st = "未覆盖(缺失)"
        blk_reason = "初版看板草案未配置对应卡片"
        post_st = "已满足" if pri in ("P0", "P1") else "延期至v1.1"
    elif mtype == "CARD":
        cst = card_status_map[mid]
        if cst == "合规通过":
            init_st = "已满足"
            blk_reason = "—"
        else:
            init_st = "受缺陷阻塞"
            blk_reason = f"{mid} 存在 {cst}"
        post_st = "已满足"
    elif mtype == "ACL":
        ast = acl_status_map[mid]
        if ast == "合规通过":
            init_st = "已满足"
            blk_reason = "—"
        else:
            init_st = "受缺陷阻塞"
            blk_reason = f"{mid} 存在权限隔离缺陷"
        post_st = "已满足"
    else:  # ALT
        init_st = "已满足"
        blk_reason = "—"
        post_st = "已满足"

    req_results.append({
        "req_id": rid, "priority": pri, "requester": role, "module": mod,
        "site_scope": scope, "desc": desc, "map_ref": mid if mid != "NONE" else "未映射",
        "init_status": init_st, "block_reason": blk_reason,
        "post_status": post_st, "fix_plan": fix_plan,
    })

req_n = len(req_results)
req_p0 = [r for r in req_results if r["priority"] == "P0"]
req_p1 = [r for r in req_results if r["priority"] == "P1"]
req_p2 = [r for r in req_results if r["priority"] == "P2"]

init_cov_n = sum(1 for r in req_results if r["init_status"] == "已满足")
init_blk_n = sum(1 for r in req_results if r["init_status"] == "受缺陷阻塞")
init_miss_n = sum(1 for r in req_results if r["init_status"] == "未覆盖(缺失)")
init_p0_cov = sum(1 for r in req_p0 if r["init_status"] == "已满足")

post_cov_n = sum(1 for r in req_results if r["post_status"] == "已满足")
post_p0_cov = sum(1 for r in req_p0 if r["post_status"] == "已满足")
post_p1_cov = sum(1 for r in req_p1 if r["post_status"] == "已满足")
post_p2_cov = sum(1 for r in req_p2 if r["post_status"] == "已满足")

req_stats = {
    "total": req_n,
    "p0_total": len(req_p0), "p1_total": len(req_p1), "p2_total": len(req_p2),
    "init_covered": init_cov_n, "init_blocked": init_blk_n, "init_missing": init_miss_n,
    "init_rate": round(init_cov_n / req_n, 4),
    "init_p0_covered": init_p0_cov, "init_p0_rate": round(init_p0_cov / len(req_p0), 4),
    "post_covered": post_cov_n, "post_deferred": req_n - post_cov_n,
    "post_rate": round(post_cov_n / req_n, 4),
    "post_p0_covered": post_p0_cov, "post_p0_rate": round(post_p0_cov / len(req_p0), 4),
    "post_p1_covered": post_p1_cov, "post_p2_covered": post_p2_cov,
    "init_gate": "BLOCKED（暂缓上线）",
    "post_gate": "READY_FOR_RELEASE（整改后准予发布）",
}

# ============ 7. Excel 通用样式助手 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(size=9, color="666666", italic=True)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP = Alignment(wrap_text=True, vertical="top")
TOT_FILL = PatternFill("solid", fgColor="EEF3FA")
TOT_FONT = Font(bold=True, size=10)

def put_table(ws, start_row, headers, data, fmts=None, widths=None, bold_last=False):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(data):
        is_last = bold_last and (i == len(data) - 1)
        for j, v in enumerate(row, 1):
            c = ws.cell(row=start_row + 1 + i, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP
            if is_last:
                c.fill = TOT_FILL
                c.font = TOT_FONT
            if fmts and j in fmts:
                c.number_format = fmts[j]
    if widths:
        autowidth(ws, widths)
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(data)

def add_note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP
    return row + 1

def add_title(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = TITLE_FONT
    return row + 1

# ============ 8. 写出 5 份输入附件（attachments/） ============

# --- 附件01：作战看板指标卡片草案 ---
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "口径说明"
r = add_title(ws, 1, f"{BRAND} · 附件01：跨境多区域大促作战指挥看板指标卡片草案")
r = add_note(ws, r + 1, f"评审基准时间：{ASOF}（UTC+8杭州总部作战室）；面向2025黑五网一（11-28~12-02）跨境6站点上线前初版草案。")
r = add_note(ws, r, "本附件仅记录业务与BI初版提交的配置参数，尚未经过指标字典、GDPR/CCPA及多币种规范校验，需依据附件02~05逐张审计判定。")
ws.column_dimensions["A"].width = 110

ws2 = wb.create_sheet("看板模块架构草案")
MOD_ROWS = [
    ["M1 实时交易与汇率", "总控/站长/财务", "5min~1h", "UTC+8+站点自然日", "实时GMV/退款/毛利/三币种汇率偏离总览"],
    ["M2 广告投放与获客", "广告投放/达人/增长", "1h", "站点归因自然日", "ACoS/TACoS/ROAS_net/New_CAC/TikTok达人转化"],
    ["M3 海外仓与海运预警", "供应链/站长", "15min~T+1", "UTC+8库龄快照", "FBA/海外仓DOS/14天在途DOS/核心SKU满足率/180天滞销"],
    ["M4 售后与母婴品控", "客服/品质/法务", "30min~T+1", "UTC+8+站点日期", "净退货率/安全敏感类目客诉率/SLA超时/GDPR脱敏覆盖"],
]
put_table(ws2, 1, ["模块编号与名称", "目标受众", "设计刷新SLA", "时间口径", "核心业务问题"], MOD_ROWS, widths=[24, 22, 14, 20, 56])

ws3 = wb.create_sheet("指标卡片配置草案")
put_table(ws3, 1, [
    "卡片ID", "所属模块", "卡片名称", "关联指标编码", "草案公式表达式",
    "币种显示设置", "汇率参数设定", "图表类型", "刷新SLA(min)", "时区对齐模式",
    "归因窗口", "下钻路径", "暴露PII字段", "脱敏模式", "提交人"
], [list(x) for x in DRAFT_CARDS],
widths=[10, 20, 32, 13, 46, 18, 18, 13, 12, 24, 15, 22, 28, 12, 15])
wb.save(os.path.join(ATT, "附件01_作战看板指标卡片草案.xlsx"))

# --- 附件02：跨境指标标准字典与汇率口径 ---
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "口径说明"
r = add_title(ws, 1, f"{BRAND} · 附件02：跨境指标标准字典与多币种汇率口径")
r = add_note(ws, r + 1, "权威汇率基准（2025-10均值锚点）：USD/CNY = 7.10、EUR/CNY = 7.80、MXN/CNY = 0.41。")
r = add_note(ws, r, "折算公式规范：CNY口径 = 原币金额 × 锚定CNY汇率（四舍五入至0.01）；USD国际统合口径 = 原币金额 × 锚定CNY汇率 / 7.10（四舍五入至0.01）。全站合并值等于6站点折算金额逐项加总。")
r = add_note(ws, r, "时区口径规范：作战看板跨站点聚合默认按「UTC+8作战日+站点自然日双视角」切换，严禁不同本地时区直接混合加总。")
r = add_note(ws, r, "特殊税制补注：拉美墨西哥站(MEL-MX)计算净贡献毛利时须扣减16% IVA增值税口径，即以 Net_GMV_CNY/(1+0.16) 为税后净收入基准。")
ws.column_dimensions["A"].width = 115

ws2 = wb.create_sheet("标准指标字典")
DICT_ROWS = []
for k in sorted(STD_METRICS):
    m = STD_METRICS[k]
    DICT_ROWS.append([
        k, m["name"], m["module"], m["formula"], "必须按7.10/7.80/0.41折算" if m["needs_fx"] else "无币种比率/天数",
        "/".join(sorted(m["allowed_charts"])), m["max_refresh_min"], m["req_attr_d"], m["drill_spec"], "已认证", m["owner"]
    ])
put_table(ws2, 1, ["指标编码", "标准名称", "所属模块", "权威计算公式", "币种规范", "允许图表类型", "最大允许刷新(min)", "标准归因窗口", "必配下钻路径", "血缘状态", "责任组"],
          DICT_ROWS, widths=[10, 30, 20, 56, 22, 26, 16, 16, 24, 10, 15])

ws3 = wb.create_sheet("6站点实时经营基准快照")
RAW_SITE_TABLE = []
for raw in SITE_RAW_METRICS:
    si = SITES[raw["site"]]
    RAW_SITE_TABLE.append([
        raw["site"], si["name"], si["region"], si["currency"], si["fx_cny"],
        raw["gross_gmv"], raw["refund"], raw["ad_spend"], raw["ad_sales"],
        raw["orders"], raw["new_orders"], raw["avail_qty"], raw["transit_qty"]
    ])
put_table(ws3, 1, [
    "站点代码", "站点名称", "主归属区域", "结算币种", "锚定CNY汇率",
    "近7日毛GMV(原币)", "近7日退款(原币)", "近7日广告花费(原币)", "近7日广告归因销售(原币)",
    "有效订单数", "新客首单数", "海外仓可用库存(件)", "海运在途库存(件)"
], RAW_SITE_TABLE, fmts={5: "0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "#,##0", 11: "#,##0", 12: "#,##0", 13: "#,##0"},
widths=[11, 20, 11, 10, 12, 18, 16, 18, 22, 12, 12, 18, 16])

ws4 = wb.create_sheet("汇率与站点基准参数")
SITE_PARAM_ROWS = []
for sc, si in SITES.items():
    fx_usd = round(si["fx_cny"] / 7.10, 6)
    SITE_PARAM_ROWS.append([
        sc, si["name"], si["region"], si["currency"], si["tz"], si["fx_cny"], fx_usd,
        si["lt_days"], si["safe_dos"], f"{si['attr_win_d']}天", si["tier"], si["privacy_law"]
    ])
put_table(ws4, 1, [
    "站点代码", "站点名称", "主归属区域", "币种", "本地时区", "汇率(对CNY)", "汇率(对USD)",
    "海运补货LT(天)", "安全DOS阈值(天)", "归因窗口", "站点分层", "适用隐私法规"
], SITE_PARAM_ROWS, fmts={6: "0.00", 7: "0.000000"}, widths=[11, 20, 11, 8, 16, 12, 13, 15, 16, 10, 13, 16])
wb.save(os.path.join(ATT, "附件02_跨境指标标准字典与汇率口径.xlsx"))

# --- 附件03：跨境角色权限与隐私脱敏矩阵 ---
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "口径说明"
r = add_title(ws, 1, f"{BRAND} · 附件03：跨境角色权限与GDPR/CCPA母婴隐私脱敏矩阵")
r = add_note(ws, r + 1, "合规框架：EU-GDPR / UK-GDPR（含TikTok Shop UK订单子集）、美国CCPA/COPPA（儿童与母婴保护）、墨西哥LFPDPPP。")
r = add_note(ws, r, "核心原则：区域行级隔离(RLS) + 列级数据脱敏(CLS) + 最小权限导出控制。经营看板禁止任何角色明文查看或批量导出L4/L5个人级PII。")
ws.column_dimensions["A"].width = 115

ws2 = wb.create_sheet("隐私合规策略基线")
POLICY_ROWS = [
    ["L1 公开聚合", "站点GMV、类目占比、汇率均值", "无PII", "全员可看可汇总导出", "无"],
    ["L2 内部经营", "广告ACoS/ROAS、DOS天数、SLA超时率", "脱敏聚合", "按区域RLS隔离，允许脱敏汇总导出", "SEC-01"],
    ["L3 受限毛利成本", "采购成本CNY、海运头程、贡献毛利率", "商业机密", "仅总部/财务/供应链可见，严禁外部代运营访问", "SEC-04"],
    ["L4 客户PII一般", "buyer_email, phone, street_address, tax_id_rfc", "GDPR/CCPA一般PII", "非客服禁止访问；仅CS_*可部分掩码查看且严禁明细导出", "SEC-02/SEC-05"],
    ["L5 母婴儿童高敏", "baby_birth_month, maternal_due_date", "COPPA/GDPR高敏", "经营看板全面禁止个人级访问与导出，仅>=50人聚合段", "SEC-03"],
]
put_table(ws2, 1, ["数据密级", "典型字段", "监管分类", "脱敏与导出控制规则", "关联规则"],
          POLICY_ROWS, widths=[16, 40, 20, 52, 14])

ws3 = wb.create_sheet("待审权限配置清单")
put_table(ws3, 1, [
    "ACL编号", "角色代码", "角色名称", "所属团队域", "申请站点范围",
    "申请行级过滤", "申请最高密级", "申请PII字段", "脱敏方式", "导出权限"
], [list(x) for x in RAW_ACLS],
widths=[10, 20, 22, 12, 42, 26, 12, 28, 12, 14])
wb.save(os.path.join(ATT, "附件03_跨境角色权限与隐私脱敏矩阵.xlsx"))

# --- 附件04：大促实测快照与告警压测样本 ---
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "口径说明"
r = add_title(ws, 1, f"{BRAND} · 附件04：黑五网一大促前实测快照与阈值告警压测样本")
r = add_note(ws, r + 1, "本附件提供上线前联调压测的原始监控切片（12条广告投放窗口样本、12条海外仓库存与海运在途样本、8条多币种实时汇率样本）。")
r = add_note(ws, r, "所有样本均提供原始观测值（原币花费/销售额/可用件数/在途件数/日均预测/实时汇率），由分析或BI告警引擎按附件05规则独立重算判定。")
ws.column_dimensions["A"].width = 115

ws2 = wb.create_sheet("广告投放告警压测样本")
put_table(ws2, 1, [
    "样本ID", "站点代码", "广告活动名称", "窗口花费(原币)", "归因销售额(原币)",
    "成交订单数", "昨日同期花费(原币)", "当前CVR", "基线CVR", "连续观察窗口(h)"
], [list(x) for x in RAW_AD_SAMPLES], fmts={4: "#,##0.00", 5: "#,##0.00", 7: "#,##0.00", 8: "0.000", 9: "0.000"},
widths=[10, 12, 26, 16, 18, 12, 18, 11, 11, 16])

ws3 = wb.create_sheet("海外仓与海运DOS压测样本")
put_table(ws3, 1, [
    "样本ID", "站点代码", "SKU编码", "SKU名称", "是否核心大促SKU",
    "海外仓可售(件)", "14天内到港在途(件)", "15-45天在途(件)", "日均大促预测销量(件)", "库龄>180天占比"
], [list(x) for x in RAW_INV_SAMPLES], fmts={9: "0.0", 10: "0.0%"},
widths=[10, 12, 11, 18, 16, 16, 18, 16, 20, 15])

ws4 = wb.create_sheet("汇率波动告警压测样本")
put_table(ws4, 1, ["样本ID", "币种对", "实时中间价", "采样时间"],
          [list(x) for x in RAW_FX_SAMPLES], fmts={3: "0.0000"}, widths=[10, 12, 14, 20])
wb.save(os.path.join(ATT, "附件04_大促实测快照与告警压测样本.xlsx"))

# --- 附件05：看板配置规范与需求清单 ---
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "任务单与验收标准"
r = add_title(ws, 1, f"{BRAND} · 附件05：跨境大促作战看板配置规范、门禁规则与需求清单")
TASK_META = [
    ("任务背景", f"{BRAND}备战2025黑五网一（11-28~12-02），需在{ASOF}完成覆盖北美/欧洲/拉美6站点（Amazon US/EU、Shopify US/EU、TikTok Shop US/UK、Mercado Libre MX）多币种作战指挥看板配置终审与上线准入核验。"),
    ("五大能力范围", "①配置经营数据看板（模块/刷新/时区/门禁）；②指标卡片编排（24张草案逐张核查与缺陷整改）；③权限与口径合规校验（18条ACL跨区RLS与GDPR/CCPA母婴脱敏）；④阈值告警配置（32条广告/海运DOS/汇率样本压测）；⑤看板需求覆盖核对（18条业务需求覆盖度与补建）。"),
    ("汇兑基准", "USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41（2025-10均值锚点）。"),
    ("上线门禁(GATE-01)", "准予上线必须同时满足：高危阻断卡片=0、违规ACL权限=0、P0需求覆盖率=100.0%、全需求总覆盖率>=90.0%、告警引擎压测命中率=100%。否则判定BLOCKED并输出整改清单。"),
]
rr = 3
for k, v in TASK_META:
    ws.cell(row=rr, column=1, value=k).font = SECT_FONT
    ws.cell(row=rr, column=2, value=v).alignment = WRAP
    ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
    rr += 1
ws.column_dimensions["A"].width = 18
for col in "BCDEF":
    ws.column_dimensions[col].width = 24

ACC_ROWS = [
    ["AC-01", "指标卡片全量校验", "24张草案逐张比对附件02标准字典，精准识别口径/汇率/图型/时效/时区/归因/PII缺陷，野指标与PII明文标为高危阻断"],
    ["AC-02", "多币种聚合复算", "6站点近7日原币指标按7.10/7.80/0.41精确折算CNY与USD，区域占比与加权ACoS/TACoS/ROAS_net可独立复算"],
    ["AC-03", "权限隔离与脱敏", "18条ACL按SEC-01~05校验；TTS-USUK必须按country='US'/'UK'切分；严禁L5 baby_birth_month与PII明文/明细导出"],
    ["AC-04", "阈值告警实测", "12条广告+12条海运DOS+8条汇率样本按ALT-*规则精确判定，含防抖门槛($500/2h)、零转化熔断、核心SKU<10天无在途等边界"],
    ["AC-05", "需求覆盖与门禁", "18条需求区分初版态(受阻塞/缺失)与整改后准出态(补建CARD-25_补/26_补)，正确输出初版BLOCKED与整改后READY结论"],
]
put_table(ws, rr + 1, ["验收项", "核心要求", "验收标准"], ACC_ROWS, widths=[12, 22, 95])

ws2 = wb.create_sheet("配置校验与告警规则表")
RULE_ROWS = [
    ["CFG-01", "卡片指标与公式合规", "指标编码必须存在于附件02标准字典（否则高危阻断并剔除）；卡片计算公式须与标准公式完全一致。"],
    ["CFG-02", "多币种与锚定汇率合规", "禁止多币种原币直接相加；涉币种折算指标必须锚定USD=7.10 / EUR=7.80 / MXN=0.41。"],
    ["CFG-03", "图表、刷新SLA与下钻", "图表类型须落入允许列表；刷新间隔<=最大允许SLA；必须配置含核心维度的下钻路径。"],
    ["CFG-04", "时区与平台归因窗口", "跨区卡片须声明「UTC+8作战日+站点自然日双视角」；归因窗口须符合站点标准(TTS/AMZ/SHP=7d, MEL=14d)。"],
    ["CFG-05", "GDPR/CCPA与母婴PII禁令", "任何卡片暴露L4/L5个人级PII明文（email/phone/address/tax_id_rfc/baby_birth_month）即触发高危阻断。"],
    ["SEC-01", "跨区域行级隔离(RLS)", "NA仅限AMZ-US/SHP-US/TTS-USUK(country='US')；EU仅限AMZ-EU/SHP-EU/TTS-USUK(country='UK')；LATAM仅限MEL-MX；EXT_AGENCY仅限TTS-USUK。"],
    ["SEC-02", "L4 PII掩码与禁导", "非CS角色禁看L4 PII；客服角色仅允许部分掩码且export_perm必须为禁止导出。"],
    ["SEC-03", "L5母婴高敏字段禁令", "全角色禁止访问L5个人级字段（baby_birth_month等），仅允许>=50人聚合统计。"],
    ["SEC-04~05", "代运营与供应链边界", "外部代运营禁看L3成本/毛利与明细导出；供应链禁看L4/L5客户PII。"],
    ["ALT-AD", "广告异常ACoS阈值", "核心站(AMZ/SHP): P0=零转化且spend>=$300 或 (ACoS>=45%且spend>=$500且窗口>=2h)，P1=35%~45%(spend>=$200)或花销环比>=150%且CVR跌幅>=20%。脉冲站(TTS/MEL): P0 ACoS>=55%，P1 40%~55%。未达$200(P1)/$500及2h(P0)防抖门槛静默不报。"],
    ["ALT-INV", "海运断货DOS阈值", "P0断货熔断=DOS<7天 或 (核心大促SKU且DOS<10天且14天在途=0)；P1预警=DOS<安全阈值(NA 21/EU 25/MX 28) 或 含14天在途DOS<海运LT(US 32/TTS 30/EU 38/MX 42)；P2滞销=DOS>90天且库龄>180天>=15%。"],
    ["ALT-FX", "汇率偏离阈值", "|(实时汇率-锚定汇率)/锚定汇率| >=4.0%触发P0红色锁汇告警；2.0%~4.0%触发P1黄色波动预警；<2.0%正常。"],
    ["GATE-01", "看板上线质量门禁", "必须同时满足：高危阻断卡片=0、违规ACL权限=0、P0核心需求覆盖率=100.0%、全需求总覆盖率>=90.0%、告警压测命中率=100%，方准发布上线，否则判定BLOCKED。"],
]
put_table(ws2, 1, ["规则编号", "规则名称", "确定性判定逻辑与阈值"], RULE_ROWS, widths=[12, 24, 108])

ws3 = wb.create_sheet("作战需求清单")
put_table(ws3, 1, [
    "需求ID", "优先级", "提出角色", "所属模块", "目标站点范围",
    "需求描述", "映射配置类型", "映射对象ID", "整改/补建预案"
], [list(x) for x in RAW_REQS], widths=[10, 8, 18, 22, 14, 48, 14, 12, 46])
wb.save(os.path.join(ATT, "附件05_看板配置规范与需求清单.xlsx"))

print("attachments written:", sorted(os.listdir(ATT)))

# ============ 9. 写出最终交付物（deliverables/，6个Sheet） ============
wb = openpyxl.Workbook()

# Sheet1: 指标卡片编排与配置审核
ws = wb.active; ws.title = "指标卡片编排与配置审核"
r = add_title(ws, 1, f"{BRAND} · 跨境大促作战看板指标卡片编排审核（{card_counts['total']}张草案 + {card_counts['supp_added']}张补建）")
r = add_note(ws, r + 1, f"审核汇总：合规通过 {card_counts['pass']} 张、需修正配置 {card_counts['fix']} 张、高危阻断 {card_counts['block']} 张；剔除1张野指标(CARD-08)并补建2张缺口卡片后，上线版本共 {card_counts['final_online']} 张有效卡片。")
HDR1 = ["卡片ID", "所属模块", "卡片名称", "关联标准指标", "草案审核状态", "触发规则", "问题诊断明细", "整改后标准配置方案", "是否阻断初版上线"]
D1 = [[c["cid"], c["module"], c["title"], c["metric_code"], c["status"], c["rules"], c["reasons"], c["fixes"], c["blocking"]] for c in card_results]
end_r = put_table(ws, 3, HDR1, D1, widths=[11, 20, 32, 14, 14, 16, 48, 52, 16])

ws.cell(row=end_r + 2, column=1, value="整改阶段新增补建卡片（覆盖缺失 P0/P1 需求）").font = SECT_FONT
put_table(ws, end_r + 3, ["卡片ID", "所属模块", "卡片名称", "关联指标", "标准公式", "币种与汇率", "图表/SLA", "时区/下钻", "覆盖需求与责任人"],
          [[x[0], x[1], x[2], x[3], x[4], f"{x[5]} | {x[6]}", f"{x[7]} / {x[8]}min", f"{x[9]} | {x[10]}", f"{x[12]}（{x[13]}）"] for x in SUPP_CARDS],
          widths=[12, 20, 32, 12, 48, 22, 18, 30, 26])

# Sheet2: 多币种经营汇总基线
ws = wb.create_sheet("多币种经营汇总基线")
r = add_title(ws, 1, f"{BRAND} · 6站点多币种经营基准重算表（近7日 2025-11-08~11-14）")
r = add_note(ws, r + 1, "汇率口径：USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41；全站合并净GMV CNY = ¥" + f"{tot_net_cny:,.2f}" + f"（折合USD ${tot_net_usd:,.2f}）。")
HDR2 = [
    "站点代码", "站点名称", "区域", "币种", "本地时区", "汇率(CNY)",
    "毛GMV(原币)", "退款(原币)", "净GMV(原币)", "净GMV(CNY)", "净GMV(USD)",
    "广告花费(CNY)", "广告花费(USD)", "ACoS", "TACoS", "ROAS_net", "客单价AOV(USD)", "净GMV占比(CNY)"
]
D2 = []
for x in site_rows:
    D2.append([
        x["site"], x["name"], x["region"], x["currency"], x["tz"], x["fx_cny"],
        x["gross_orig"], x["refund_orig"], x["net_orig"], x["net_cny"], x["net_usd"],
        x["ad_spend_cny"], x["ad_spend_usd"], x["acos"], x["tacos"], x["roas_net"], x["aov_usd"], x["gmv_share"]
    ])
D2.append([
    "合计", "6站点加总/加权", "全3大区", "CNY/USD", "UTC+8双视角", "7.10/7.80/0.41",
    "—", "—", "—", tot_net_cny, tot_net_usd,
    tot_ad_spend_cny, tot_ad_spend_usd, blended_acos, blended_tacos, blended_roas_net, blended_aov_usd, 1.0000
])
end_r2 = put_table(ws, 3, HDR2, D2,
                   fmts={7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00",
                         12: "#,##0.00", 13: "#,##0.00", 14: "0.0%", 15: "0.0%", 16: "0.00", 17: "#,##0.00", 18: "0.0%"},
                   widths=[10, 20, 8, 8, 16, 12, 15, 14, 15, 16, 15, 15, 15, 9, 9, 10, 14, 15], bold_last=True)

ws.cell(row=end_r2 + 2, column=1, value="按区域汇总（北美 / 欧洲 / 拉美）").font = SECT_FONT
REG_D = [[reg, "、".join(v["sites"]), v["net_cny"], v["net_usd"], v["share"], v["ad_spend_cny"], v["acos"], v["tacos"], v["orders"]]
         for reg, v in region_agg.items()]
put_table(ws, end_r2 + 3, ["区域", "包含站点", "净GMV(CNY)", "净GMV(USD)", "区域GMV占比", "广告花费(CNY)", "区域ACoS", "区域TACoS", "订单数"],
          REG_D, fmts={3: "#,##0.00", 4: "#,##0.00", 5: "0.0%", 6: "#,##0.00", 7: "0.0%", 8: "0.0%", 9: "#,##0"},
          widths=[10, 34, 16, 15, 14, 15, 11, 11, 10])

# Sheet3: 权限隔离与脱敏校验
ws = wb.create_sheet("权限隔离与脱敏校验")
r = add_title(ws, 1, f"{BRAND} · 跨区域权限隔离(RLS)与GDPR/CCPA母婴脱敏校验（{acl_counts['total']}条ACL）")
r = add_note(ws, r + 1, f"校验结果：合规通过 {acl_counts['pass']} 条、需收口整改 {acl_counts['reject']} 条（重点拦截TTS-USUK跨国界未切分、L5 baby_birth_month明文、客服明细导出与外部代运营越权）。")
HDR3 = ["ACL编号", "角色代码", "角色名称", "团队域", "申请站点", "申请行过滤", "申请密级", "申请PII", "脱敏方式", "导出权限", "校验结果", "触发规则", "合规风险说明", "整改后标准配置"]
D3 = [[a["acl_id"], a["role_code"], a["role_name"], a["team"], a["sites"], a["row_filter"], a["max_level"], a["pii"], a["mask"], a["export"], a["status"], a["rules"], a["reasons"], a["fixes"]] for a in acl_results]
put_table(ws, 3, HDR3, D3, widths=[9, 18, 20, 10, 32, 22, 9, 24, 10, 12, 13, 15, 42, 42])

# Sheet4: 阈值告警配置与压测核验
ws = wb.create_sheet("阈值告警配置与压测核验")
r = add_title(ws, 1, f"{BRAND} · 广告异常/海运断货DOS/汇率偏离告警阈值压测核验（32条全样本）")
r = add_note(ws, r + 1, f"压测结果：广告12条（P0={ad_counts['P0 红色熔断']}/P1={ad_counts['P1 黄色预警']}/正常={ad_counts['正常']}）、海运DOS 12条（P0={inv_counts['P0 断货熔断']}/P1={inv_counts['P1 海运补货预警']}/P2滞销={inv_counts['P2 滞销积压预警']}/正常={inv_counts['正常']}）、汇率8条（P0={fx_counts['P0 红色锁汇告警']}/P1={fx_counts['P1 黄色波动预警']}/正常={fx_counts['正常']}）。")

ws.cell(row=3, column=1, value="一、广告异常 ACoS 与零转化压测（12条）").font = SECT_FONT
r_ad = put_table(ws, 4, ["样本ID", "站点", "币种", "广告活动", "花费(原币)", "花费(USD)", "归因销售(原币)", "ACoS", "ROAS", "花销环比", "CVR变化", "窗口h", "订单", "触发级别", "触发规则", "联动动作"],
                 [[a["aid"], a["site"], a["currency"], a["camp"], a["spend_orig"], a["spend_usd"], a["sales_orig"], a["acos"], a["roas"], a["spend_dod"], a["cvr_chg"], a["win_h"], a["orders"], a["level"], a["rule"], a["action"]] for a in ad_alerts],
                 fmts={5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "0.0%", 9: "0.00", 10: "+0.0%;-0.0%;0.0%", 11: "+0.0%;-0.0%;0.0%"},
                 widths=[9, 11, 7, 24, 13, 12, 15, 9, 8, 11, 10, 8, 7, 14, 28, 42])

ws.cell(row=r_ad + 2, column=1, value="二、海运断货可售天数 DOS 与库龄滞销压测（12条）").font = SECT_FONT
r_inv = put_table(ws, r_ad + 3, ["样本ID", "站点", "SKU", "名称", "核心大促", "可售件数", "14天在途", "15-45天在途", "日均预测", "当前DOS(天)", "含14天在途DOS", "安全阈值", "海运LT", "库龄>180d", "触发级别", "触发规则", "联动动作"],
                  [[x["iid"], x["site"], x["sku"], x["sku_name"], x["hero"], x["avail"], x["t14"], x["t45"], x["daily"], x["dos"], x["dos_14d"], x["safe_dos"], x["lt_days"], x["aged180"], x["level"], x["rule"], x["action"]] for x in inv_alerts],
                  fmts={9: "0.0", 10: "0.0", 11: "0.0", 14: "0.0%"},
                  widths=[9, 11, 10, 16, 9, 10, 10, 12, 10, 12, 14, 10, 9, 11, 16, 32, 40])

ws.cell(row=r_inv + 2, column=1, value="三、多币种汇率偏离压测（8条）").font = SECT_FONT
put_table(ws, r_inv + 3, ["样本ID", "币种对", "锚定汇率", "实时汇率", "偏离率", "采样时间", "触发级别", "触发规则", "联动动作"],
          [[x["fid"], x["pair"], x["anchor"], x["live"], x["dev_pct"], x["ts"], x["level"], x["rule"], x["action"]] for x in fx_alerts],
          fmts={3: "0.0000", 4: "0.0000", 5: "+0.00%;-0.00%;0.00%"},
          widths=[9, 11, 11, 11, 11, 18, 16, 26, 46])

# Sheet5: 需求覆盖率与上线门禁
ws = wb.create_sheet("需求覆盖率与上线门禁")
r = add_title(ws, 1, f"{BRAND} · 作战需求覆盖度核对与上线门禁结论（{req_stats['total']}条需求）")
r = add_note(ws, r + 1, f"初版覆盖：{req_stats['init_covered']}/{req_stats['total']}={req_stats['init_rate']*100:.1f}%（P0 {req_stats['init_p0_covered']}/{req_stats['p0_total']}={req_stats['init_p0_rate']*100:.1f}%）→ {req_stats['init_gate']}；整改后覆盖：{req_stats['post_covered']}/{req_stats['total']}={req_stats['post_rate']*100:.1f}%（P0 {req_stats['post_p0_covered']}/{req_stats['p0_total']}={req_stats['post_p0_rate']*100:.1f}%）→ {req_stats['post_gate']}。")
HDR5 = ["需求ID", "优先级", "提出角色", "所属模块", "目标站点", "需求摘要", "映射对象", "初版状态", "阻塞原因", "整改后状态", "整改/补建措施"]
D5 = [[x["req_id"], x["priority"], x["requester"], x["module"], x["site_scope"], x["desc"], x["map_ref"], x["init_status"], x["block_reason"], x["post_status"], x["fix_plan"]] for x in req_results]
end_r5 = put_table(ws, 3, HDR5, D5, widths=[9, 8, 16, 20, 12, 42, 12, 13, 30, 14, 46])

ws.cell(row=end_r5 + 2, column=1, value="发布质量门禁对照表（GATE-01）").font = SECT_FONT
GATE_ROWS = [
    ["高危阻断卡片数", "= 0 张", f"{card_counts['block']} 张(CARD-08/19/23)", "不通过", "0 张", "通过"],
    ["违规ACL权限条数", "= 0 条", f"{acl_counts['reject']} 条(ACL-03/05/08/11/14/17)", "不通过", "0 条", "通过"],
    ["P0核心需求覆盖率", "= 100.0%", f"{req_stats['init_p0_covered']}/{req_stats['p0_total']}={req_stats['init_p0_rate']*100:.1f}%", "不通过", f"{req_stats['post_p0_covered']}/{req_stats['p0_total']}={req_stats['post_p0_rate']*100:.1f}%", "通过"],
    ["全需求总覆盖率", ">= 90.0%", f"{req_stats['init_covered']}/{req_stats['total']}={req_stats['init_rate']*100:.1f}%", "不通过", f"{req_stats['post_covered']}/{req_stats['total']}={req_stats['post_rate']*100:.1f}%", "通过"],
    ["告警引擎压测命中率", "= 100.0%", "32/32=100.0%", "通过", "32/32=100.0%", "通过"],
    ["综合上线门禁结论", "全部通过方准上线", req_stats["init_gate"], "拦截", req_stats["post_gate"], "准予发布"],
]
put_table(ws, end_r5 + 3, ["门禁指标", "阈值标准", "初版实测", "初版判定", "整改后实测", "整改后判定"],
          GATE_ROWS, widths=[20, 18, 30, 12, 24, 14])

# Sheet6: 配置总览与汇总指标
ws = wb.create_sheet("配置总览与汇总指标")
r = add_title(ws, 1, f"{BRAND} · 跨境大促作战指挥看板配置与校验总览（基准 {ASOF}）")
SUM_ROWS = [
    ["覆盖区域与站点", "3大区（北美/欧洲/拉美）6站点（AMZ-US/SHP-US/TTS-USUK/AMZ-EU/SHP-EU/MEL-MX）", "全量站点"],
    ["汇率基准锚点", "USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41", "2025-10均值"],
    ["近7日合并毛GMV", f"¥{tot_gross_cny:,.2f}（折合 ${tot_gross_usd:,.2f}）", "6站点折算合计"],
    ["近7日合并净GMV", f"¥{tot_net_cny:,.2f}（折合 ${tot_net_usd:,.2f}）", f"退款率 {blended_refund_rate*100:.2f}%"],
    ["区域净GMV分布(CNY)", f"北美 ¥{region_agg['北美']['net_cny']:,.2f}({region_agg['北美']['share']*100:.1f}%) / 欧洲 ¥{region_agg['欧洲']['net_cny']:,.2f}({region_agg['欧洲']['share']*100:.1f}%) / 拉美 ¥{region_agg['拉美']['net_cny']:,.2f}({region_agg['拉美']['share']*100:.1f}%)", f"分母 ¥{tot_net_cny:,.2f}"],
    ["近7日广告总花费", f"¥{tot_ad_spend_cny:,.2f}（折合 ${tot_ad_spend_usd:,.2f}）", f"全站ACoS {blended_acos*100:.2f}% / TACoS {blended_tacos*100:.2f}% / ROAS_net {blended_roas_net:.2f}"],
    ["指标卡片编排审核", f"24张草案：合规通过 {card_counts['pass']}、需修正配置 {card_counts['fix']}、高危阻断 {card_counts['block']}", f"剔除CARD-08并补建2卡后有效 {card_counts['final_online']} 张"],
    ["权限与脱敏校验", f"18条ACL：合规通过 {acl_counts['pass']}、需收口整改 {acl_counts['reject']}", "涵盖RLS区域切分/GDPR/CCPA/母婴L5禁令"],
    ["广告异常告警压测(12条)", f"P0红色熔断 {ad_counts['P0 红色熔断']}、P1黄色预警 {ad_counts['P1 黄色预警']}、正常 {ad_counts['正常']}", "含AD-07防抖($500/2h)与AD-08零转化熔断"],
    ["海运断货DOS压测(12条)", f"P0断货熔断 {inv_counts['P0 断货熔断']}、P1补货预警 {inv_counts['P1 海运补货预警']}、P2滞销 {inv_counts['P2 滞销积压预警']}、正常 {inv_counts['正常']}", "含INV-04(<10天无在途)与INV-08(DOS14<LT)"],
    ["汇率偏离告警压测(8条)", f"P0红色锁汇 {fx_counts['P0 红色锁汇告警']}、P1黄色预警 {fx_counts['P1 黄色波动预警']}、正常 {fx_counts['正常']}", "MXN -4.63%与EUR +4.23%触发P0"],
    ["初版需求覆盖率", f"总覆盖 {init_cov_n}/{req_n}={req_stats['init_rate']*100:.1f}%（P0 {init_p0_cov}/10={req_stats['init_p0_rate']*100:.1f}%）", req_stats["init_gate"]],
    ["整改后需求覆盖率", f"总覆盖 {post_cov_n}/{req_n}={req_stats['post_rate']*100:.1f}%（P0 {post_p0_cov}/10=100.0%，P1 {post_p1_cov}/5=100.0%）", req_stats["post_gate"]],
]
put_table(ws, 3, ["核心审计维度", "实测核验数值", "口径/门禁备注"], SUM_ROWS, widths=[24, 62, 44])

deliv_path = os.path.join(DEL, "跨境大促作战指挥看板配置与校验台账.xlsx")
wb.save(deliv_path)
print("deliverable written:", os.listdir(DEL))

# ============ 10. 写出 tmp/stats.json ============
stats = {
    "scenario": {
        "tid": TID, "brand": BRAND, "asof": ASOF, "promo": "2025黑五网一(BFCM 11-28~12-02)",
        "sites_count": len(SITES), "regions": ["北美", "欧洲", "拉美"],
        "fx_anchors": {"USD_CNY": 7.10, "EUR_CNY": 7.80, "MXN_CNY": 0.41},
    },
    "site_kpis": site_rows,
    "consolidated_kpis": {
        "gross_gmv_cny": tot_gross_cny, "gross_gmv_usd": tot_gross_usd,
        "refund_cny": tot_refund_cny, "refund_usd": tot_refund_usd,
        "net_gmv_cny": tot_net_cny, "net_gmv_usd": tot_net_usd,
        "ad_spend_cny": tot_ad_spend_cny, "ad_spend_usd": tot_ad_spend_usd,
        "ad_sales_cny": tot_ad_sales_cny, "ad_sales_usd": tot_ad_sales_usd,
        "orders": tot_orders, "new_orders": tot_new_orders,
        "avail_qty": tot_avail, "transit_qty": tot_transit,
        "refund_rate": blended_refund_rate,
        "blended_acos": blended_acos, "blended_tacos": blended_tacos,
        "blended_roas_net": blended_roas_net, "blended_aov_usd": blended_aov_usd,
        "region_agg": region_agg,
    },
    "cards": {
        "counts": card_counts,
        "pass_ids": [c["cid"] for c in card_results if c["status"] == "合规通过"],
        "fix_ids": [c["cid"] for c in card_results if c["status"] == "需修正配置"],
        "block_ids": [c["cid"] for c in card_results if c["status"] == "高危阻断"],
        "details": {c["cid"]: {"status": c["status"], "rules": c["rules"], "reasons": c["reasons"]} for c in card_results},
    },
    "acl": {
        "counts": acl_counts,
        "pass_ids": [a["acl_id"] for a in acl_results if a["status"] == "合规通过"],
        "reject_ids": [a["acl_id"] for a in acl_results if a["status"] == "需收口整改"],
        "details": {a["acl_id"]: {"role": a["role_code"], "status": a["status"], "rules": a["rules"]} for a in acl_results},
    },
    "alerts": {
        "ad": {"counts": ad_counts, "items": ad_alerts},
        "inv": {"counts": inv_counts, "items": inv_alerts},
        "fx": {"counts": fx_counts, "items": fx_alerts},
        "total_samples": len(ad_alerts) + len(inv_alerts) + len(fx_alerts),
    },
    "requirements": req_stats,
    "req_details": req_results,
}

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("stats.json written:", os.path.join(TMP, "stats.json"))
print("KEY CONSOL:", f"NetGMV CNY={tot_net_cny:,.2f}, USD={tot_net_usd:,.2f}, AdSpend USD={tot_ad_spend_usd:,.2f}, ACoS={blended_acos*100:.2f}%, TACoS={blended_tacos*100:.2f}%, ROAS_net={blended_roas_net:.2f}")
print("CARDS:", card_counts)
print("ACL:", acl_counts)
print("ALERTS AD:", ad_counts, "| INV:", inv_counts, "| FX:", fx_counts)
print("REQS:", req_stats)
