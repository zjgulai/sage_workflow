#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037477776723748 技术服务与事件响应工作流 > 识别技术事件等级（P1，meta_hit=true）
场景：棉朵BloomBaby 黑五网一大促保障周（2025-11-24 ~ 2025-11-30，UTC）跨境全渠道
  （Shopify独立站 US&EU / Amazon US&EU / TikTok Shop US&UK / Mercado Libre MX）
  14起技术事件上报单等级判定（USD主口径，EUR/MXN按7.80/0.41对7.10交叉折算USD备查）。
与 T5（年货节国内全链路、CNY口径、15起、母婴隐私及优惠券条款）彻底区分。
流程：
  1. 写入5份原始输入附件（附件01~05）
  2. 基于原始输入表严格按 R-01~R-07 逐单重算受理、USD折算、基线占比、I/S分档、矩阵初判、大促保底、经理覆盖与自报偏差
  3. 输出多Sheet审计交付物《黑五网一跨境全渠道技术事件定级报告.xlsx》及 tmp/stats.json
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

TID = "7709037477776723748"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

# ============ 1. 汇率与核心口径常量（附件01 & 附件03 声明） ============
FX_CNY = {"USD": 7.10, "EUR": 7.80, "MXN": 0.41}
USD_BASE = 7.10

def d2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

def to_usd(amount, ccy):
    val = Decimal(str(amount)) * Decimal(str(FX_CNY[ccy])) / Decimal(str(USD_BASE))
    return float(val.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))

def usd_to_cny(amount_usd):
    val = Decimal(str(amount_usd)) * Decimal(str(USD_BASE))
    return float(val.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))

def rsum2(xs):
    return float(sum((Decimal(str(x)) for x in xs), Decimal("0.00")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))

def rround1(num, den):
    if den == 0:
        return 0.0
    return float((Decimal(str(num)) / Decimal(str(den)) * Decimal("100")).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))

# ============ 2. 渠道业务基线（附件03） ============
# key: (channel_name, phase) -> (currency, orders_per_h, gmv_orig_per_h, market)
CHANNEL_BASELINES = {
    ("Shopify US", "预热期"):          ("USD", 45,  3600.00,  "US"),
    ("Shopify US", "峰值保障窗"):      ("USD", 140, 12600.00, "US"),
    ("Shopify EU", "预热期"):          ("EUR", 25,  1850.00,  "DE/FR/NL"),
    ("Shopify EU", "峰值保障窗"):      ("EUR", 75,  6000.00,  "DE/FR/NL"),
    ("Amazon US", "预热期"):           ("USD", 80,  5200.00,  "US"),
    ("Amazon US", "峰值保障窗"):       ("USD", 220, 15400.00, "US"),
    ("Amazon EU(DE)", "预热期"):       ("EUR", 40,  2400.00,  "DE"),
    ("Amazon EU(DE)", "峰值保障窗"):   ("EUR", 110, 7150.00,  "DE"),
    ("TikTok Shop US", "预热期"):      ("USD", 60,  2400.00,  "US"),
    ("TikTok Shop US", "峰值保障窗"):  ("USD", 180, 8100.00,  "US"),
    ("TikTok Shop UK", "预热期"):      ("USD", 30,  1200.00,  "UK"),
    ("TikTok Shop UK", "峰值保障窗"):  ("USD", 85,  3655.00,  "UK"),
    ("Mercado Libre MX", "预热期"):    ("MXN", 35,  38500.00, "MX"),
    ("Mercado Libre MX", "峰值保障窗"):("MXN", 95,  114000.00,"MX"),
}

CALENDAR = [
    ("2025-11-24", "周一", "预热期",     "黑五蓄水首日，常规高危基线", "否", "EUR/MXN同步巡检"),
    ("2025-11-25", "周二", "预热期",     "黑五蓄水期，欧洲/美区加购放量", "否", "PII/合规巡检加强"),
    ("2025-11-26", "周三", "预热期",     "黑五预热收尾，海外仓备货锁定", "否", "平台履约SLA红线监控"),
    ("2025-11-27", "周四", "预热期",     "感恩节前夜蓄水峰值切换前窗口", "否", "税费与结算网关巡检"),
    ("2025-11-28", "周五", "峰值保障窗", "Black Friday 正式峰值日（72h保障启动）", "是", "F-01/F-03重点激活"),
    ("2025-11-29", "周六", "峰值保障窗", "黑五周末延续高峰（欧美达人直播夜）", "是", "F-01/F-03重点激活"),
    ("2025-11-30", "周日", "峰值保障窗", "Cyber Monday 前夜收官尖峰", "是", "F-01/F-04重点激活"),
]

# ============ 3. 等级矩阵与规则表（附件01） ============
MATRIX = {
    ("I4", "S4"): "P1", ("I4", "S3"): "P1", ("I4", "S2"): "P2", ("I4", "S1"): "P2",
    ("I3", "S4"): "P1", ("I3", "S3"): "P2", ("I3", "S2"): "P2", ("I3", "S1"): "P3",
    ("I2", "S4"): "P2", ("I2", "S3"): "P2", ("I2", "S2"): "P3", ("I2", "S1"): "P3",
    ("I1", "S4"): "P3", ("I1", "S3"): "P3", ("I1", "S2"): "P4", ("I1", "S1"): "P4",
}
SEV_NUM = {"P1": 1, "P2": 2, "P3": 3, "P4": 4}
NUM_SEV = {1: "P1", 2: "P2", 3: "P3", 4: "P4"}

SLA_GUIDE = {
    "P1": ("5分钟内响应 / 15分钟内升级至技术VP与跨境业务负责人", "1小时内恢复或完成止损切流，24小时内输出复盘与CAPA"),
    "P2": ("10分钟内响应 / 30分钟内通知值班经理与渠道运营", "2小时内恢复，48小时内完成根因分析"),
    "P3": ("30分钟内响应 / 当班SRE与模块负责人介入", "4小时内处理或纳入次日版本修复"),
    "P4": ("2小时内响应 / 登记日常缺陷队列", "24小时内修复或例行排期"),
}

# ============ 4. 14起原始事件上报台账（附件02） ============
# (id, report_time_utc, phase, main_ch, affected_channels, countries, sys_layer,
#  core_checkout_block, rep_cov_pct, rep_dur_min, orig_ccy, rep_gmv_orig, rep_direct_orig,
#  loss_desc, rep_orders, rep_sla_risk, skus, compliance_flag, self_level, reporter_role, summary)
RAW_INCIDENTS = [
    ("INC-BF-001", "2025-11-28 14:20", "峰值保障窗", "Shopify US",
     "Shopify US, Shopify EU, TikTok Shop US", "US, DE, UK", "全球CDN边缘鉴权与Stripe/PayPal支付网关",
     "是", 85, 65, "USD", 16500.00, 1200.00,
     "独立站结账超时弃单+重复扣款网关手续费", 180, 0, "BB-1000, CS-200, NB-DB01", "无", "P2", "IT服务台专员",
     "黑五美东早高峰全球CDN边缘鉴权异常叠加Stripe/PayPal 3DS超时，Shopify US/EU及TikTok外链商品卡结账失败"),
    ("INC-BF-002", "2025-11-25 09:40", "预热期", "Amazon EU(DE)",
     "Amazon EU(DE)", "DE", "欧洲站客服工单日志同步插件",
     "否", 18, 20, "EUR", 0.00, 1400.00,
     "GDPR合规应急响应与外部缓存清理费用", 22, 0, "BF-150, BS-300", "PII/GDPR明文暴露风险", "P3", "技术运营专员",
     "德国站售后工单导出同步至未加密缓存桶，暴露22名欧洲母婴买家姓名地址等PII明文，20分钟后发现关闭"),
    ("INC-BF-003", "2025-11-28 21:15", "峰值保障窗", "TikTok Shop US",
     "TikTok Shop US", "US", "达人直播间短视频购物车Landing组件",
     "否", 35, 25, "USD", 1200.00, 2300.00,
     "直播弃单GMV损失+美区达人坑位费及付费投流空耗", 26, 0, "BB-1000, NB-DB01", "无", "P3", "技术运营专员",
     "美区黑五头部母婴达人直播专场专属商品卡短链跳转白屏25分钟，投放流空耗明显"),
    ("INC-BF-004", "2025-11-28 21:28", "峰值保障窗", "TikTok Shop US",
     "TikTok Shop US", "US", "达人直播间短视频购物车Landing组件",
     "否", 30, 18, "USD", 1100.00, 500.00,
     "达人运营侧重复统计的直播商品卡跳转失败损失", 20, 0, "BB-1000", "无", "P2", "技术运营专员",
     "直播间助理发现商品卡打开慢后二次提交工单，经核验与INC-BF-003为同一短链网关故障"),
    ("INC-BF-005", "2025-11-29 11:10", "峰值保障窗", "Shopify EU",
     "Shopify EU", "DE, FR, NL", "欧洲区Klarna/SOFORT本地支付结账组件",
     "是", 65, 28, "EUR", 8500.00, 300.00,
     "欧盟区Klarna结账失败预估损失（切流Adyen前初报）", 95, 0, "MB-300, CM-90", "无", "P1", "IT服务台专员",
     "Shopify EU Klarna支付网关SSL证书轮换异常，9分钟内SRE切流至Adyen备用渠道并短信唤回部分订单"),
    ("INC-BF-006", "2025-11-24 03:30", "预热期", "Shopify US",
     "Shopify US", "US", "Shopify Checkout API 生产告警规则",
     "是", 50, 15, "USD", 3200.00, 0.00,
     "值班告警误按峰值流速估算的潜在弃单", 40, 0, "全站通用", "无", "P2", "运维工程师",
     "凌晨架构组按报备窗口执行黑五灰度压测脚本误触生产504告警规则，实际C端买家零影响"),
    ("INC-BF-007", "2025-11-26 16:00", "预热期", "Mercado Libre MX",
     "Mercado Libre MX", "MX", "墨西哥海外仓面单回传Webhook服务",
     "否", 40, 25, "MXN", 5500.00, 16500.00,
     "少量取消订单GMV+墨西哥站延迟发货SLA罚金备付与加急调拨费", 5, 118, "FW-80, SC-250", "履约SLA红线风险", "P2", "技术运营专员",
     "墨西哥海外仓ERP推送运单号至Mercado Libre MX超时25分钟，累计118单临近平台24h发货考核红线"),
    ("INC-BF-008", "2025-11-28 06:30", "峰值保障窗", "Amazon US",
     "Amazon US, Amazon EU(DE), Shopify US", "US, DE", "全球OMS-SP-API跨平台库存扣减中心",
     "否", 45, 32, "USD", 3900.00, 1200.00,
     "美区初期统计的缺货取消订单及跨区调拨加急成本", 42, 68, "CS-200, MB-300", "履约SLA红线风险", "P2", "SRE工程师",
     "Amazon SP-API限流叠加黑五早间并发锁竞争，初始仅发现美区42单超卖，后续追查波及德站与独立站"),
    ("INC-BF-009", "2025-11-27 15:45", "预热期", "Amazon EU(DE)",
     "Amazon EU(DE)", "DE", "欧盟VAT税费试算与电子发票引擎",
     "否", 32, 35, "EUR", 550.00, 1450.00,
     "错误税率退差赔付及人工重开VAT发票合规处理费", 22, 0, "FM-02, BS-4P", "跨境税费超扣合规风险", "P2", "IT服务台专员",
     "德国站部分辅食及家居订单VAT税率映射错配导致超扣与发票校验失败，持续35分钟回滚修复"),
    ("INC-BF-010", "2025-11-29 19:00", "峰值保障窗", "TikTok Shop UK",
     "TikTok Shop UK", "UK", "英国站PDP商品详情页尺码图组件",
     "否", 12, 12, "USD", 96.00, 0.00,
     "部分买家未加载折叠说明图放弃下单", 6, 0, "BB-1000", "无", "P2", "技术运营专员",
     "英国站BB-1000婴儿车折叠尺寸图CDN回源慢12分钟，主加购按钮正常但收到6条买家评论质疑"),
    ("INC-BF-011", "2025-11-28 06:55", "峰值保障窗", "Amazon EU(DE)",
     "Amazon EU(DE)", "DE", "全球OMS-SP-API跨平台库存扣减中心",
     "否", 30, 25, "EUR", 980.00, 200.00,
     "德国站单侧统计的库存同步滞后超卖损失", 15, 44, "CS-200", "无", "P3", "IT服务台专员",
     "德国站运营在发现FBA/海外仓同步延迟后另起工单，经SRE核验属INC-BF-008同一SP-API限流事件子集"),
    ("INC-BF-012", "2025-11-24 10:15", "预热期", "Amazon US",
     "Amazon US", "US", "内部BI评价情感打标离线ETL任务",
     "否", 4, 10, "USD", 0.00, 120.00,
     "离线计算任务重跑与人工核对工时成本", 0, 0, "内部报表模块", "无", "P3", "运维工程师",
     "美区VOC评论离线打标脚本阻塞10分钟，C端前端零感知、零订单受损，仅内部运营日报推迟发布"),
    ("INC-BF-013", "2025-11-27 04:20", "预热期", "Mercado Libre MX",
     "Mercado Libre MX", "MX", "墨西哥站汇率监控前端展示看板",
     "否", 15, 8, "MXN", 12000.00, 0.00,
     "监控看板误红时按均值估算的假定影响", 10, 0, "监控面板", "无", "P3", "运维工程师",
     "本地ISP网络抖动引发墨西哥站汇率探针短暂超时告警，核查平台真实交易回调与订单零异常"),
    ("INC-BF-014", "2025-11-30 17:30", "峰值保障窗", "Shopify US",
     "Shopify US", "US", "Shopify Apple Pay 快捷结账签名服务",
     "是", 25, 18, "USD", 1170.00, 0.00,
     "iOS端Apple Pay快捷支付签名失败流失订单", 16, 0, "BF-250, SC-250, TK-100", "无", "P2", "SRE工程师",
     "网一收官前夕美区Shopify独立站Apple Pay快捷结账签名验证超时18分钟，其余信用卡/PayPal通道正常"),
]

# ============ 5. SRE核验与值班经理覆盖记录（附件04） ============
# (id, verify_status, master_id, ver_ch_cnt, ver_country_cnt, ver_core_block, ver_cov_pct,
#  ver_dur_min, ver_orders, ver_gmv_orig, ver_direct_orig, ver_sla_risk, verify_evidence)
SRE_VERIFICATIONS = {
    "INC-BF-001": ("真实故障", "", 3, 3, "是", 92, 75, 248, 21400.00, 1800.00, 0,
                   "链路追踪确认波及Shopify US/EU及TikTok外链直购3渠道，真实中断75分钟，受损248单/GMV损失$21,400（较初报多出EU与TikTok外链长尾）"),
    "INC-BF-002": ("真实故障", "", 1, 1, "否", 18, 20, 22, 0.00, 1400.00, 0,
                   "审计日志确认22条含买家PII明文记录暴露于未加密缓存桶20分钟，已完成清理及GDPR应急通报，直接应急合规处置费€1,400"),
    "INC-BF-003": ("真实故障", "", 1, 1, "否", 35, 25, 26, 1200.00, 2300.00, 0,
                   "TikTok Shop US达人直播间网关日志核实白屏25分钟，受损26单/GMV $1,200，投放与坑位空耗计费流水核实$2,300"),
    "INC-BF-004": ("重复上报", "INC-BF-003", 1, 1, "否", 0, 0, 0, 0.00, 0.00, 0,
                   "报错TraceID与网关实例均指向INC-BF-003同一短链服务故障，归并至主单核算，本单剔除防止重复计损"),
    "INC-BF-005": ("真实故障", "", 1, 3, "是", 65, 28, 38, 2100.00, 300.00, 0,
                   "支付网关流水确认9分钟内切流Adyen并成功唤回大部分Klarna失败单，最终不可追回GMV仅€2,100（38单）、手续费€300"),
    "INC-BF-006": ("误报-测试演练", "", 1, 1, "否", 0, 0, 0, 0.00, 0.00, 0,
                   "压测平台工单CR-2025-1124核实为灰度流量回放触发告警规则，生产真实买家请求成功率99.98%、零订单损失"),
    "INC-BF-007": ("真实故障", "", 1, 1, "否", 40, 25, 5, 5500.00, 16500.00, 118,
                   "墨西哥海外仓队列核实同步阻塞25分钟，取消5单(MX$5,500)，118单濒临Mercado Libre 24h发货SLA罚金线(MX$16,500备付)"),
    "INC-BF-008": ("真实故障", "", 3, 2, "否", 72, 40, 86, 7800.00, 2100.00, 112,
                   "全局OMS审计合并INC-BF-011子现象后，核实波及Amazon US/EU(DE)及Shopify US共3渠道、40分钟、超卖受损86单($7,800)+调拨赔付$2,100，履约超时风险112单"),
    "INC-BF-009": ("真实故障", "", 1, 1, "否", 32, 35, 22, 550.00, 1450.00, 0,
                   "税务引擎流水核实错误VAT规则运行35分钟，影响22单（退单GMV€550、退税补开与合规处理成本€1,450）"),
    "INC-BF-010": ("真实故障", "", 1, 1, "否", 12, 12, 6, 96.00, 0.00, 0,
                   "CDN回源监控确认仅英国站BB-1000局部尺码图加载慢12分钟，主加购正常，实际流失长尾配件单6笔($96)"),
    "INC-BF-011": ("重复上报", "INC-BF-008", 1, 1, "否", 0, 0, 0, 0.00, 0.00, 0,
                   "德国站SP-API库存同步延迟与INC-BF-008为同一OMS锁竞争根因，该部分损单已纳入INC-BF-008全量口径，本单剔除"),
    "INC-BF-012": ("真实故障", "", 1, 1, "否", 4, 10, 0, 0.00, 120.00, 0,
                   "内部BI调度日志确认离线ETL重跑延迟10分钟，C端商城0请求报错、0订单受损，仅内部运维重跑工时成本$120"),
    "INC-BF-013": ("误报-无真实故障", "", 1, 1, "否", 0, 0, 0, 0.00, 0.00, 0,
                   "探针侧本地ISP丢包导致看板误红，Mercado Libre MX官方API回调与订单生成连续平稳，真实零故障零损失"),
    "INC-BF-014": ("真实故障", "", 1, 1, "是", 25, 18, 16, 1170.00, 0.00, 0,
                   "Shopify支付日志确认Apple Pay快捷按钮签名失败18分钟，影响25%结账流量，损失16单/$1,170；其余支付通道正常"),
}

# 值班经理覆盖审批记录：(override_id, inc_id, action, delta_steps, manager, approve_time, reason)
MANAGER_OVERRIDES = {
    "INC-BF-005": ("OVR-BF-01", "降级覆盖", 1, "张明远（技术值班经理）", "2025-11-29 11:55",
                   "9分钟内已成功切换备用Adyen通道并短信唤回82% Klarna挂起订单，不可追回损失仅€2,400（$2,636.62<$5,000），打破F-01保底批准从P2降至P3"),
    "INC-BF-010": ("OVR-BF-02", "升级覆盖", -1, "林致远（技术值班经理）", "2025-11-29 19:35",
                   "虽矩阵为P4，但正值黑五英国站核心主推款BB-1000集中推广且已出现6条宝妈负面评论质疑，特批由P4升至P3限1小时排查发券安抚"),
}

# ============ 6. 核心定级引擎（严格按 R-01 ~ R-07 从输入计算） ============
def calc_baseline_gmv_usd(affected_channels_str, phase):
    chs = [c.strip() for c in affected_channels_str.split(",") if c.strip()]
    hr_usd = 0.0
    for ch in chs:
        ccy, _, gmv_orig, _ = CHANNEL_BASELINES[(ch, phase)]
        hr_usd = rsum2([hr_usd, to_usd(gmv_orig, ccy)])
    return hr_usd

def judge_impact_tier(total_usd, orders, dur_min, ratio_pct, compliance_flag, direct_usd):
    reasons = []
    # I4
    i4 = False
    if total_usd >= 15000:
        i4 = True; reasons.append(f"总经济损失${total_usd:,.2f}≥$15,000")
    if orders >= 150:
        i4 = True; reasons.append(f"受损订单{orders}单≥150单")
    if dur_min >= 60:
        i4 = True; reasons.append(f"核心阻断时长{dur_min}min≥60min")
    if direct_usd >= 5000:
        i4 = True; reasons.append(f"直接资损${direct_usd:,.2f}≥$5,000")
    if i4:
        return "I4", "；".join(reasons)

    # I3
    i3 = False
    if total_usd >= 5000:
        i3 = True; reasons.append(f"总经济损失${total_usd:,.2f}≥$5,000")
    if orders >= 50:
        i3 = True; reasons.append(f"受损订单{orders}单≥50单")
    if dur_min >= 30:
        i3 = True; reasons.append(f"故障时长{dur_min}min≥30min")
    if ratio_pct >= 40.0:
        i3 = True; reasons.append(f"同窗基线GMV损失占比{ratio_pct:.1f}%≥40%")
    if i3:
        return "I3", "；".join(reasons)

    # I2
    i2 = False
    if total_usd >= 1000:
        i2 = True; reasons.append(f"总经济损失${total_usd:,.2f}≥$1,000")
    if orders >= 15:
        i2 = True; reasons.append(f"受损订单{orders}单≥15单")
    if dur_min >= 15:
        i2 = True; reasons.append(f"异常时长{dur_min}min≥15min")
    if ratio_pct >= 15.0:
        i2 = True; reasons.append(f"同窗基线GMV损失占比{ratio_pct:.1f}%≥15%")
    if i2:
        return "I2", "；".join(reasons)

    return "I1", f"四项指标均未触及I2阈值（损失${total_usd:,.2f}<$1,000、{orders}单<15、{dur_min}min<15、占比{ratio_pct:.1f}%<15%）"

def judge_scope_tier(ch_cnt, country_cnt, core_block, cov_pct, orders):
    if ch_cnt >= 3 or (cov_pct >= 80 and country_cnt >= 2):
        why = f"波及{ch_cnt}个跨境渠道(≥3)" if ch_cnt >= 3 else f"流量覆盖{cov_pct}%≥80%且跨{country_cnt}国"
        return "S4", why
    if ch_cnt == 2 or (core_block == "是" and cov_pct >= 50):
        why = f"波及{ch_cnt}个渠道" if ch_cnt == 2 else f"单渠道核心交易阻断且覆盖率{cov_pct}%≥50%"
        return "S3", why
    if orders >= 5 or cov_pct >= 10:
        return "S2", f"单渠道局部波及（受损{orders}单/覆盖{cov_pct}%，未达50%核心全阻断）"
    return "S1", f"极小范围/内部模块（受损{orders}单<5且覆盖{cov_pct}%<10%）"

def apply_floor_rules(matrix_lvl, phase, core_block, total_usd, compliance_flag, direct_usd, sla_risk, ch_cnt):
    # 返回 (post_floor_lvl, triggered_rules_str)
    floors = []
    # F-01: 峰值保障窗 + 核心交易/支付结账阻断
    if phase == "峰值保障窗" and core_block == "是":
        if total_usd >= 10000 or ch_cnt >= 2:
            floors.append(("F-01", "P1", f"峰值保障窗核心交易阻断且损失${total_usd:,.2f}≥$10,000或跨{ch_cnt}渠道"))
        else:
            floors.append(("F-01", "P2", "峰值保障窗核心交易/支付结账链路阻断保底P2"))
    # F-02a / F-02b: 合规/安全/税费
    if "PII" in compliance_flag or "PCI" in compliance_flag:
        floors.append(("F-02a", "P1", "涉及PII/PCI-DSS敏感数据暴露合规风险保底P1"))
    elif "税费" in compliance_flag or "超扣" in compliance_flag:
        floors.append(("F-02b", "P2", "涉及跨境税费错算超扣合规风险保底P2"))
    # F-03: 大促广告/达人直播空耗 >= $2,000
    if "空耗" in compliance_flag or ("直播" in compliance_flag) or False:
        pass
    # Check direct loss description from incident via passed flag or caller
    # We'll handle F-03 explicitly via direct_ad_waste param in main loop
    if sla_risk >= 100:
        floors.append(("F-04", "P2", f"平台履约超时风险{sla_risk}单≥100单触发账户健康红线保底P2"))
    return floors

RECORDS = []
for row in RAW_INCIDENTS:
    (iid, rtime, phase, main_ch, aff_chs, countries, sys_layer,
     core_block, rep_cov, rep_dur, ccy, rep_gmv_orig, rep_direct_orig,
     loss_desc, rep_orders, rep_sla_risk, skus, comp_flag, self_lvl, rep_role, summary) = row

    v_status, master_id, v_ch_cnt, v_ctry_cnt, v_core, v_cov, v_dur, v_orders, v_gmv_orig, v_direct_orig, v_sla_risk, v_evid = SRE_VERIFICATIONS[iid]

    rep_gmv_usd = to_usd(rep_gmv_orig, ccy)
    rep_direct_usd = to_usd(rep_direct_orig, ccy)
    rep_total_usd = rsum2([rep_gmv_usd, rep_direct_usd])

    if v_status != "真实故障":
        accept_status = f"不予受理-{v_status}"
        rec = dict(
            iid=iid, rtime=rtime, phase=phase, main_ch=main_ch, aff_chs=aff_chs,
            countries=countries, sys_layer=sys_layer, core_block=core_block,
            ccy=ccy, rep_cov=rep_cov, rep_dur=rep_dur, rep_orders=rep_orders,
            rep_gmv_orig=rep_gmv_orig, rep_direct_orig=rep_direct_orig,
            rep_gmv_usd=rep_gmv_usd, rep_direct_usd=rep_direct_usd, rep_total_usd=rep_total_usd,
            rep_sla_risk=rep_sla_risk, skus=skus, comp_flag=comp_flag, self_lvl=self_lvl,
            rep_role=rep_role, summary=summary, loss_desc=loss_desc,
            accept_status=accept_status, valid=False, v_status=v_status, master_id=master_id or "—",
            v_ch_cnt=v_ch_cnt, v_ctry_cnt=v_ctry_cnt, v_core=v_core, v_cov=v_cov, v_dur=v_dur,
            v_orders=v_orders, v_gmv_orig=v_gmv_orig, v_direct_orig=v_direct_orig,
            v_gmv_usd=0.0, v_direct_usd=0.0, v_total_usd=0.0, v_total_cny=0.0, v_sla_risk=v_sla_risk,
            v_evid=v_evid, hr_base_usd=0.0, win_base_usd=0.0, base_ratio_pct=0.0,
            impact_tier="—", impact_why="无效单剔除，不参与定级",
            scope_tier="—", scope_why="无效单剔除，不参与定级",
            matrix_lvl="—", floor_rules="—", floor_why="—", post_floor_lvl="—",
            ovr_id="—", ovr_action="—", ovr_reason="—", final_lvl="无效剔除",
            bias_type=f"无效-{v_status}", bias_steps=0, bias_why=v_evid,
            sla_resp="不触发（归档留痕）", sla_fix="不触发"
        )
        RECORDS.append(rec)
        continue

    # Valid incident calculation (R-02 ~ R-07)
    v_gmv_usd = to_usd(v_gmv_orig, ccy)
    v_direct_usd = to_usd(v_direct_orig, ccy)
    v_total_usd = rsum2([v_gmv_usd, v_direct_usd])
    v_total_cny = usd_to_cny(v_total_usd)

    hr_base_usd = calc_baseline_gmv_usd(aff_chs, phase)
    win_base_usd = float((Decimal(str(hr_base_usd)) * Decimal(str(v_dur)) / Decimal("60")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
    base_ratio_pct = rround1(v_gmv_usd, win_base_usd)

    impact_tier, impact_why = judge_impact_tier(v_total_usd, v_orders, v_dur, base_ratio_pct, comp_flag, v_direct_usd)
    scope_tier, scope_why = judge_scope_tier(v_ch_cnt, v_ctry_cnt, v_core, v_cov, v_orders)
    matrix_lvl = MATRIX[(impact_tier, scope_tier)]

    # Floor rules R-05
    floors = apply_floor_rules(matrix_lvl, phase, v_core, v_total_usd, comp_flag, v_direct_usd, v_sla_risk, v_ch_cnt)
    # F-03: 投流/达人直播空耗 >= $2,000 USD
    if ("空耗" in loss_desc or "投流" in loss_desc) and v_direct_usd >= 2000.0:
        floors.append(("F-03", "P2", f"大促达人直播/广告投流空耗${v_direct_usd:,.2f}≥$2,000保底P2"))

    if floors:
        best_floor_num = min(SEV_NUM[f[1]] for f in floors)
        post_num = min(SEV_NUM[matrix_lvl], best_floor_num)
        post_floor_lvl = NUM_SEV[post_num]
        floor_rules = "+".join(f[0] for f in floors)
        floor_why = "；".join(f"{f[0]}({f[1]}):{f[2]}" for f in floors)
    else:
        post_floor_lvl = matrix_lvl
        floor_rules = "未触发"
        floor_why = "未命中大促高危保底条款"

    # Override R-06
    if iid in MANAGER_OVERRIDES:
        ovr_id, ovr_act, delta, ovr_mgr, ovr_t, ovr_rsn = MANAGER_OVERRIDES[iid]
        final_num = max(1, min(4, SEV_NUM[post_floor_lvl] + delta))
        final_lvl = NUM_SEV[final_num]
        ovr_action = f"{ovr_act}（{post_floor_lvl}→{final_lvl}，{ovr_mgr}）"
        ovr_reason = ovr_rsn
    else:
        ovr_id = "—"
        ovr_action = "无覆盖"
        ovr_reason = "—"
        final_lvl = post_floor_lvl

    # Self-report bias R-07
    # bias_steps = SEV_NUM[self_lvl] - SEV_NUM[final_lvl]
    # >0 means self_lvl is larger number (e.g. P3=3 vs P1=1) -> under-estimated (低估)
    # <0 means self_lvl is smaller number (e.g. P1=1 vs P3=3) -> over-estimated (高估)
    bias_steps = SEV_NUM[self_lvl] - SEV_NUM[final_lvl]
    if bias_steps == 0:
        bias_type = "一致"
        bias_why = "自报等级与最终认定等级完全一致"
    elif bias_steps > 0:
        bias_type = "低估"
        reasons_b = []
        if v_total_usd > rep_total_usd:
            reasons_b.append(f"初报漏算跨站/长尾损失（初报${rep_total_usd:,.2f} vs 核验${v_total_usd:,.2f}）")
        if floor_rules != "未触发" and SEV_NUM[post_floor_lvl] < SEV_NUM[matrix_lvl]:
            reasons_b.append(f"忽略大促高危保底规则({floor_rules})导致漏判")
        if not reasons_b:
            reasons_b.append("对跨渠道并发波及与时长低估")
        bias_why = f"低估{bias_steps}档（自报{self_lvl}→终定{final_lvl}）：" + "；".join(reasons_b)
    else:
        bias_type = "高估"
        reasons_b = []
        if rep_total_usd > v_total_usd:
            reasons_b.append(f"未折算止损/切流实际损失而高估（初报${rep_total_usd:,.2f} vs 核验${v_total_usd:,.2f}）")
        if iid in MANAGER_OVERRIDES and MANAGER_OVERRIDES[iid][1] == "降级覆盖":
            reasons_b.append("未考虑备用通道止损后值班经理特批降级")
        if not reasons_b:
            reasons_b.append("局部或后台故障未达高影响阈值即主观报高")
        bias_why = f"高估{abs(bias_steps)}档（自报{self_lvl}→终定{final_lvl}）：" + "；".join(reasons_b)

    sla_resp, sla_fix = SLA_GUIDE[final_lvl]

    rec = dict(
        iid=iid, rtime=rtime, phase=phase, main_ch=main_ch, aff_chs=aff_chs,
        countries=countries, sys_layer=sys_layer, core_block=core_block,
        ccy=ccy, rep_cov=rep_cov, rep_dur=rep_dur, rep_orders=rep_orders,
        rep_gmv_orig=rep_gmv_orig, rep_direct_orig=rep_direct_orig,
        rep_gmv_usd=rep_gmv_usd, rep_direct_usd=rep_direct_usd, rep_total_usd=rep_total_usd,
        rep_sla_risk=rep_sla_risk, skus=skus, comp_flag=comp_flag, self_lvl=self_lvl,
        rep_role=rep_role, summary=summary, loss_desc=loss_desc,
        accept_status="已受理-有效事件", valid=True, v_status=v_status, master_id="—",
        v_ch_cnt=v_ch_cnt, v_ctry_cnt=v_ctry_cnt, v_core=v_core, v_cov=v_cov, v_dur=v_dur,
        v_orders=v_orders, v_gmv_orig=v_gmv_orig, v_direct_orig=v_direct_orig,
        v_gmv_usd=v_gmv_usd, v_direct_usd=v_direct_usd, v_total_usd=v_total_usd,
        v_total_cny=v_total_cny, v_sla_risk=v_sla_risk, v_evid=v_evid,
        hr_base_usd=hr_base_usd, win_base_usd=win_base_usd, base_ratio_pct=base_ratio_pct,
        impact_tier=impact_tier, impact_why=impact_why,
        scope_tier=scope_tier, scope_why=scope_why,
        matrix_lvl=matrix_lvl, floor_rules=floor_rules, floor_why=floor_why,
        post_floor_lvl=post_floor_lvl, ovr_id=ovr_id, ovr_action=ovr_action, ovr_reason=ovr_reason,
        final_lvl=final_lvl, bias_type=bias_type, bias_steps=bias_steps, bias_why=bias_why,
        sla_resp=sla_resp, sla_fix=sla_fix
    )
    RECORDS.append(rec)

VALID_RECS = [r for r in RECORDS if r["valid"]]
INVALID_RECS = [r for r in RECORDS if not r["valid"]]

# ============ 7. 统计聚合（stats.json 真值） ============
def count_by(recs, key):
    out = {}
    for r in recs:
        out[r[key]] = out.get(r[key], 0) + 1
    return out

final_dist = {lvl: sum(1 for r in VALID_RECS if r["final_lvl"] == lvl) for lvl in ("P1", "P2", "P3", "P4")}
matrix_dist = {lvl: sum(1 for r in VALID_RECS if r["matrix_lvl"] == lvl) for lvl in ("P1", "P2", "P3", "P4")}
post_floor_dist = {lvl: sum(1 for r in VALID_RECS if r["post_floor_lvl"] == lvl) for lvl in ("P1", "P2", "P3", "P4")}
impact_dist = {t: sum(1 for r in VALID_RECS if r["impact_tier"] == t) for t in ("I4", "I3", "I2", "I1")}
scope_dist = {s: sum(1 for r in VALID_RECS if r["scope_tier"] == s) for s in ("S4", "S3", "S2", "S1")}
bias_dist = {b: sum(1 for r in VALID_RECS if r["bias_type"] == b) for b in ("一致", "低估", "高估")}

total_rep_usd_all = rsum2(r["rep_total_usd"] for r in RECORDS)
total_rep_usd_invalid = rsum2(r["rep_total_usd"] for r in INVALID_RECS)
total_rep_usd_valid = rsum2(r["rep_total_usd"] for r in VALID_RECS)
total_ver_gmv_usd = rsum2(r["v_gmv_usd"] for r in VALID_RECS)
total_ver_direct_usd = rsum2(r["v_direct_usd"] for r in VALID_RECS)
total_ver_usd = rsum2(r["v_total_usd"] for r in VALID_RECS)
total_ver_cny = rsum2(r["v_total_cny"] for r in VALID_RECS)
total_ver_orders = sum(r["v_orders"] for r in VALID_RECS)
total_sla_risk = sum(r["v_sla_risk"] for r in VALID_RECS)

floor_promoted_ids = [r["iid"] for r in VALID_RECS if r["post_floor_lvl"] != r["matrix_lvl"]]
floor_triggered_ids = [r["iid"] for r in VALID_RECS if r["floor_rules"] != "未触发"]
ovr_ids = [r["iid"] for r in VALID_RECS if r["ovr_id"] != "—"]

# Channel summary (by main_ch for valid incidents, also full submitted count)
ch_agg = {}
for r in RECORDS:
    ch = r["main_ch"]
    if ch not in ch_agg:
        ch_agg[ch] = dict(submitted=0, valid=0, invalid=0, ccy=r["ccy"],
                          v_gmv_orig=0.0, v_direct_orig=0.0, v_gmv_usd=0.0, v_direct_usd=0.0,
                          v_total_usd=0.0, v_orders=0, p1=0, p2=0, p3=0, p4=0)
    ch_agg[ch]["submitted"] += 1
    if r["valid"]:
        ch_agg[ch]["valid"] += 1
        ch_agg[ch]["v_gmv_orig"] = rsum2([ch_agg[ch]["v_gmv_orig"], r["v_gmv_orig"]])
        ch_agg[ch]["v_direct_orig"] = rsum2([ch_agg[ch]["v_direct_orig"], r["v_direct_orig"]])
        ch_agg[ch]["v_gmv_usd"] = rsum2([ch_agg[ch]["v_gmv_usd"], r["v_gmv_usd"]])
        ch_agg[ch]["v_direct_usd"] = rsum2([ch_agg[ch]["v_direct_usd"], r["v_direct_usd"]])
        ch_agg[ch]["v_total_usd"] = rsum2([ch_agg[ch]["v_total_usd"], r["v_total_usd"]])
        ch_agg[ch]["v_orders"] += r["v_orders"]
        ch_agg[ch][r["final_lvl"].lower()] += 1
    else:
        ch_agg[ch]["invalid"] += 1

ccy_agg = {}
for r in VALID_RECS:
    c = r["ccy"]
    if c not in ccy_agg:
        ccy_agg[c] = dict(valid=0, fx_to_cny=FX_CNY[c], gmv_orig=0.0, direct_orig=0.0,
                          total_orig=0.0, gmv_usd=0.0, direct_usd=0.0, total_usd=0.0)
    ccy_agg[c]["valid"] += 1
    ccy_agg[c]["gmv_orig"] = rsum2([ccy_agg[c]["gmv_orig"], r["v_gmv_orig"]])
    ccy_agg[c]["direct_orig"] = rsum2([ccy_agg[c]["direct_orig"], r["v_direct_orig"]])
    ccy_agg[c]["total_orig"] = rsum2([ccy_agg[c]["total_orig"], r["v_gmv_orig"], r["v_direct_orig"]])
    ccy_agg[c]["gmv_usd"] = rsum2([ccy_agg[c]["gmv_usd"], r["v_gmv_usd"]])
    ccy_agg[c]["direct_usd"] = rsum2([ccy_agg[c]["direct_usd"], r["v_direct_usd"]])
    ccy_agg[c]["total_usd"] = rsum2([ccy_agg[c]["total_usd"], r["v_total_usd"]])

# ============ 8. xlsx 样式工具（复用 xlsx_common + 细表边框） ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP = Alignment(wrap_text=True, vertical="top")

def put_table(ws, start_row, headers, data, fmts=None, widths=None):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(data):
        for j, v in enumerate(row, 1):
            c = ws.cell(row=start_row + 1 + i, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP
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

def add_title(ws, row, text, ncol=6):
    if row == 1:
        write_title(ws, text, ncol)
        ws.cell(row=1, column=1).font = TITLE_FONT
        return 2
    c = ws.cell(row=row, column=1, value=text)
    c.font = TITLE_FONT
    return row + 1

# ============ 9. 生成 5 份输入附件 ============

# --- 附件01：跨境事件定级规则与矩阵 ---
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "口径说明"
r = add_title(ws, 1, "附件01 · 黑五网一跨境全渠道技术事件定级规则与矩阵（唯一判定依据）", 6)
r = add_note(ws, r + 1, "保障周期：2025-11-24 00:00 ~ 2025-11-30 23:59 (UTC)，含预热期(11-24~11-27)与黑五网一峰值保障窗(11-28~11-30)。")
r = add_note(ws, r, "主计量币种：USD；EUR/MXN统一通过CNY交叉基准折算USD：USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41，公式 USD=round(原币×原币对CNY/7.10, 2)。")
r = add_note(ws, r, "定级链路：R-01受理剔除 → R-02业务影响档(I1~I4) × R-03影响范围档(S1~S4) → R-04矩阵初判 → R-05大促高危保底 → R-06值班经理覆盖 → R-07自报偏差标注。")
ws.column_dimensions["A"].width = 110

ws2 = wb.create_sheet("规则明细")
RULES_TBL = [
    ("R-01", "受理与指标核验",
     "受理保障周内14起上报单，先核验剔除两类无效单：①重复上报（与已有主单同一根因/同一故障窗，归并主单不重复计损）；②误报无效（测试演练/探针抖动且零真实故障零损失）。所有有效事件的时长、受损订单、GMV损失、直接资损、履约风险单数、流量覆盖率均以附件04《监控核验与值班经理覆盖记录》的SRE核验实测值为唯一计算基准。",
     "全部14起上报单"),
    ("R-02", "业务影响档判定",
     "基于总业务经济损失USD（=GMV损失USD+直接资损/空耗USD）、核验受损订单数、核验故障时长(分钟)、同窗基线GMV损失占比（=GMV损失USD / (受影响渠道小时基线GMV_USD×时长/60)）及单起直接资损，按「任一指标命中即取最高档(Max-Tier Wins)」判定I4/I3/I2/I1四档。",
     "全部有效事件"),
    ("R-03", "影响范围档判定",
     "按受影响跨境渠道数、涉事国家市场数、核心交易链路阻断状态、渠道流量覆盖率及受损订单规模判定S4/S3/S2/S1：S4(≥3渠道 或 覆盖≥80%且≥2国)；S3(2渠道 或 单渠道核心阻断且覆盖≥50%)；S2(单渠道局部，受损订单≥5或覆盖≥10%)；S1(极小范围/内部后台，受损<5单且覆盖<10%)。",
     "全部有效事件"),
    ("R-04", "等级矩阵映射",
     "按「业务影响档(I1~I4) × 影响范围档(S1~S4)」4×4矩阵（见等级矩阵映射表）唯一映射得出矩阵初判等级（P1/P2/P3/P4，P1最高、P4最低）。",
     "全部有效事件"),
    ("R-05", "大促保底升级",
     "应用大促高危保底条款F-01~F-04（取矩阵初判与保底等级的较高等级即较小P值）：F-01黑五峰值核心交易保底（>=10k或跨多渠道保底P1，否则P2）；F-02a涉及PII/PCI合规暴露保底P1；F-02b跨境税费超扣合规保底P2；F-03大促投流/直播空耗≥$2,000保底P2；F-04平台履约超时风险单≥100保底P2。",
     "全部有效事件"),
    ("R-06", "值班经理覆盖",
     "值班经理凭附件04书面覆盖审批单可执行「升级覆盖」或「降级覆盖」（一档）。R-06人工覆盖优先级高于R-05保底规则：若凭备用切流止损证据批准打破保底降级，须在交付物标注『打破保底-值班经理特批降级』；无覆盖单则最终等级=保底调整后等级。",
     "有覆盖单的事件"),
    ("R-07", "自报偏差标注",
     "对比有效事件的「上报自报等级」与「最终认定等级」计算偏差档数（自报数值-终定数值）：=0为一致；>0为低估（漏报，大促重点整改）；<0为高估（虚报）。逐单标注偏差归因与对应SLA响应要求。",
     "全部有效事件"),
]
put_table(ws2, 1, ["规则编号", "规则名称", "规则内容", "适用范围"], RULES_TBL, widths=[10, 18, 108, 18])

ws3 = wb.create_sheet("业务影响与范围分档阈值")
TH_ROWS = [
    ("业务影响档", "I4（极高）", "总经济损失≥$15,000 或 受损订单≥150单 或 核心阻断时长≥60分钟 或 直接资损≥$5,000", "任一命中即达I4"),
    ("业务影响档", "I3（高）",   "未达I4，且 总经济损失≥$5,000 或 受损订单≥50单 或 时长≥30分钟 或 同窗基线GMV损失占比≥40%", "任一命中即达I3"),
    ("业务影响档", "I2（中）",   "未达I3，且 总经济损失≥$1,000 或 受损订单≥15单 或 时长≥15分钟 或 同窗基线GMV损失占比≥15%", "任一命中即达I2"),
    ("业务影响档", "I1（低）",   "四项指标均低于I2阈值（损失<$1,000 且 订单<15 且 时长<15分钟 且 基线占比<15%）", "兜底低影响"),
    ("影响范围档", "S4（全渠道全局）", "核验影响渠道数≥3 或 (流量覆盖率≥80% 且 涉事国家数≥2)", "跨平台/全球网关级"),
    ("影响范围档", "S3（多站或核心全局）", "未达S4，且 影响渠道数=2 或 (核心交易链路阻断=是 且 流量覆盖率≥50%)", "双站点或主力核心全阻"),
    ("影响范围档", "S2（单站局部）", "未达S3~S4，且 (核验受损订单数≥5 或 流量覆盖率≥10%)", "单站点部分功能/客群"),
    ("影响范围档", "S1（极小/内部）", "未达S2~S4（单渠道非核心 且 受损订单<5 且 流量覆盖率<10%）", "内部后台/长尾极微影响"),
]
put_table(ws3, 1, ["维度", "档位", "判定条件", "说明"], TH_ROWS, widths=[14, 20, 82, 24])

ws4 = wb.create_sheet("等级矩阵映射表")
M_ROWS = [[imp, MATRIX[(imp, "S4")], MATRIX[(imp, "S3")], MATRIX[(imp, "S2")], MATRIX[(imp, "S1")]]
          for imp in ("I4", "I3", "I2", "I1")]
put_table(ws4, 1, ["业务影响档 \\ 影响范围档", "S4（全局）", "S3（多站/核心）", "S2（单站局部）", "S1（极小/内部）"],
          M_ROWS, widths=[26, 16, 18, 18, 18])

ws5 = wb.create_sheet("大促保底升级条款")
FL_ROWS = [
    ("F-01", "峰值保障窗核心交易保底", "保障阶段=峰值保障窗(11-28~11-30) 且 核心交易链路阻断=是", "总损失≥$10,000或跨≥2渠道→P1；否则→P2"),
    ("F-02a", "PII/PCI合规安全保底", "合规标记含 PII 或 PCI-DSS 敏感数据暴露风险", "保底不低于 P1"),
    ("F-02b", "跨境税费超扣合规保底", "合规标记含 税费/超扣 合规罚款风险", "保底不低于 P2"),
    ("F-03", "达人直播/投流空耗保底", "资损含直播或广告投流空耗 且 核验直接资损≥$2,000 USD", "保底不低于 P2"),
    ("F-04", "平台履约SLA红线保底", "核验履约超时风险单数≥100单（触发Amazon/TikTok/Mercado Libre红线）", "保底不低于 P2"),
]
put_table(ws5, 1, ["条款编号", "条款名称", "触发条件", "保底等级"], FL_ROWS, widths=[10, 24, 58, 36])
wb.save(os.path.join(ATT, "附件01_跨境事件定级规则与矩阵.xlsx"))

# --- 附件02：黑五技术事件上报台账 ---
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "口径说明"
r = add_title(ws, 1, "附件02 · 黑五网一跨境全渠道技术事件上报台账（14起原始上报单）", 6)
r = add_note(ws, r + 1, "时间范围：2025-11-24 ~ 2025-11-30 (UTC)。包含跨渠道上报的原币种(USD/EUR/MXN)初报损失、自报等级与故障现象。")
r = add_note(ws, r, "注意：本表为一线运营/客服/运维提交的初始上报数据，包含重复上报与误报单，且部分自报指标与SRE实际追踪值存在偏差，最终判定须结合附件04核验实测值执行。")
ws.column_dimensions["A"].width = 110

ws2 = wb.create_sheet("事件上报单明细")
H02 = ["事件ID", "上报时间UTC", "保障阶段", "主报渠道", "受影响渠道列表", "涉事国家", "故障系统/链路",
       "核心交易阻断", "自报流量覆盖%", "自报时长min", "原币币种", "自报GMV损失(原币)", "自报直接资损(原币)",
       "资损说明", "自报受损订单", "自报履约风险单", "涉事SKU/模块", "合规与安全标记", "自报等级", "上报人角色", "事件现象摘要"]
D02 = [[r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8], r[9], r[10], r[11], r[12],
        r[13], r[14], r[15], r[16], r[17], r[18], r[19], r[20]] for r in RAW_INCIDENTS]
put_table(ws2, 1, H02, D02, fmts={12: "#,##0.00", 13: "#,##0.00"},
          widths=[12, 17, 12, 16, 32, 12, 30, 12, 12, 12, 9, 16, 16, 34, 12, 13, 22, 22, 9, 14, 48])
wb.save(os.path.join(ATT, "附件02_黑五技术事件上报台账.xlsx"))

# --- 附件03：渠道基线与大促保障窗口 ---
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "口径说明"
r = add_title(ws, 1, "附件03 · 跨境渠道业务基线、汇率基准与保障窗口日历", 6)
r = add_note(ws, r + 1, "交叉汇率基准（2025-10均价锚点，与BRAND_BIBLE一致）：USD/CNY=7.10，EUR/CNY=7.80，MXN/CNY=0.41。")
r = add_note(ws, r, "同窗基线GMV_USD = Σ(受影响渠道对应保障期小时基线GMV_USD) × (核验时长min / 60)，用于 R-02 基线GMV损失占比判定。其中TikTok Shop UK按跨境美元结算口径计入USD。")
ws.column_dimensions["A"].width = 110

ws2 = wb.create_sheet("汇率与币种折算基准")
FX_ROWS = [
    ["USD", "美元", 7.10, round(7.10 / 7.10, 6), "USD主口径（Shopify US / Amazon US / TikTok Shop US&UK）"],
    ["EUR", "欧元", 7.80, round(7.80 / 7.10, 6), "EUR→USD = 原币 × (7.80 / 7.10)，四舍五入至美分"],
    ["MXN", "墨西哥比索", 0.41, round(0.41 / 7.10, 6), "MXN→USD = 原币 × (0.41 / 7.10)，四舍五入至美分"],
]
put_table(ws2, 1, ["币种", "名称", "对CNY汇率", "折算USD系数(对7.10)", "适用说明"], FX_ROWS,
          fmts={3: "0.00", 4: "0.000000"}, widths=[8, 14, 12, 20, 56])

ws3 = wb.create_sheet("渠道分时段业务基线")
BL_ROWS = []
for (ch, ph), (ccy, ord_h, gmv_h, mkt) in CHANNEL_BASELINES.items():
    gmv_usd_h = to_usd(gmv_h, ccy)
    aov_usd = round(gmv_usd_h / ord_h, 2)
    BL_ROWS.append([ch, ph, mkt, ccy, ord_h, gmv_h, gmv_usd_h, aov_usd, 100])
put_table(ws3, 1, ["渠道/站点", "保障阶段", "国家市场", "结算币种", "小时基线订单数", "小时基线GMV(原币)",
                   "小时基线GMV(USD)", "平均客单价(USD)", "履约SLA红线(单)"],
          BL_ROWS, fmts={6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00"},
          widths=[18, 13, 12, 9, 14, 18, 18, 15, 16])

ws4 = wb.create_sheet("保障窗口日历")
put_table(ws4, 1, ["日期", "星期", "保障阶段", "大促节奏说明", "峰值保底F-01激活", "重点巡检项"],
          CALENDAR, widths=[12, 7, 13, 38, 18, 24])
wb.save(os.path.join(ATT, "附件03_渠道基线与大促保障窗口.xlsx"))

# --- 附件04：监控核验与值班经理覆盖记录 ---
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "口径说明"
r = add_title(ws, 1, "附件04 · SRE监控流水核验与值班经理覆盖审批记录", 6)
r = add_note(ws, r + 1, "本附件提供14起上报单的SRE真实链路追踪核验结论、实测指标（R-01唯一计算基准）以及技术值班经理书面覆盖审批单。")
ws.column_dimensions["A"].width = 110

ws2 = wb.create_sheet("SRE监控与流水核验记录")
H04 = ["事件ID", "核验结论", "关联主单ID", "核验渠道数", "核验国家数", "核心交易阻断", "核验流量覆盖%",
       "核验时长min", "核验受损订单", "原币币种", "核验GMV损失(原币)", "核验直接资损(原币)", "核验履约风险单", "核验日志与流水证据"]
D04 = []
for row in RAW_INCIDENTS:
    iid = row[0]
    ccy = row[10]
    vs, mid, chn, ctn, core, cov, dur, ords, gmv, dirl, slar, ev = SRE_VERIFICATIONS[iid]
    D04.append([iid, vs, mid or "—", chn, ctn, core, cov, dur, ords, ccy, gmv, dirl, slar, ev])
put_table(ws2, 1, H04, D04, fmts={11: "#,##0.00", 12: "#,##0.00"},
          widths=[12, 16, 12, 11, 11, 12, 12, 12, 12, 9, 18, 18, 13, 62])

ws3 = wb.create_sheet("值班经理覆盖审批记录")
OVR_ROWS = [[v[0], k, v[1], f"{'+' if v[2]>0 else ''}{v[2]}档", v[3], v[4], v[5]] for k, v in MANAGER_OVERRIDES.items()]
put_table(ws3, 1, ["覆盖单号", "事件ID", "覆盖动作", "级别调整方向", "审批值班经理", "审批时间UTC", "书面覆盖依据与止损证据"],
          OVR_ROWS, widths=[12, 12, 12, 13, 22, 17, 68])
wb.save(os.path.join(ATT, "附件04_监控核验与值班经理覆盖记录.xlsx"))

# --- 附件05：任务单与验收标准 ---
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "任务单"
r = add_title(ws, 1, "附件05 · 黑五网一跨境技术事件定级任务单与验收标准", 6)
TASK_ROWS = [
    ("任务背景", "2025年黑五网一大促保障周（2025-11-24~11-30 UTC），棉朵BloomBaby跨境全渠道（Shopify独立站 US&EU / Amazon US&EU / TikTok Shop US&UK / Mercado Libre MX）共收到14起技术事件上报单。现需在保障周复盘会上输出权威事件定级结果并纠偏一线自报高低估问题。"),
    ("定级目标", "①按R-01受理并剔除重复/误报无效单；②按R-02折算USD主口径并结合附件03基线判定业务影响档(I1~I4)；③按R-03判定影响范围档(S1~S4)；④按R-04矩阵映射初判等级；⑤按R-05应用大促高危保底升级规则(F-01~F-04)并按R-06应用值班经理覆盖；⑥按R-07统计自报高估/低估偏差并输出6表交付物《黑五网一跨境全渠道技术事件定级报告.xlsx》。"),
    ("输入清单", "附件01_跨境事件定级规则与矩阵.xlsx；附件02_黑五技术事件上报台账.xlsx；附件03_渠道基线与大促保障窗口.xlsx；附件04_监控核验与值班经理覆盖记录.xlsx；附件05_任务单与验收标准.xlsx。"),
    ("交付物结构", "黑五网一跨境全渠道技术事件定级报告.xlsx，含6个Sheet：事件定级总表 / 受理剔除与口径核验 / 等级分布与矩阵核验 / 渠道与币种损失汇总 / 自报偏差与改进建议 / 汇总指标。"),
    ("质量红线", "所有金额以USD为主口径（EUR/MXN通过7.80/0.41对7.10交叉折算并保留两位小数）；全部指标须由附件04 SRE核验值复算；百分比须标明分母；严禁遗漏打破保底特批降级标注。"),
]
rr = 3
for k, v in TASK_ROWS:
    ws.cell(row=rr, column=1, value=k).font = SECT_FONT
    ws.cell(row=rr, column=2, value=v).alignment = WRAP
    ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
    rr += 1
ws.column_dimensions["A"].width = 14
for col in "BCDEF":
    ws.column_dimensions[col].width = 24

ws2 = wb.create_sheet("验收标准")
ACC = [
    ("AC-01", "受理剔除完整", "14起上报单全量受理判定：剔除重复上报2起(INC-BF-004/011)、误报无效2起(INC-BF-006/013)，有效事件10起；无效单不计入损失汇总与定级分布"),
    ("AC-02", "多币种USD折算一致", "EUR/MXN按7.80/0.41对7.10交叉折算USD（四舍五入至美分）；有效事件核验GMV损失、直接资损、总经济损失USD及CNY参考均可由明细精确加总复算"),
    ("AC-03", "影响与范围分档准确", "严格以附件04实测值及附件03小时基线按时长占比判定I1~I4与S1~S4；逐单写明命中阈值依据与同窗基线GMV损失占比"),
    ("AC-04", "矩阵与保底升级准确", "R-04矩阵映射正确；R-05保底条款F-01~F-04逐一检核（含F-02a升INC-BF-002至P1、F-03升INC-BF-003至P2、F-04升INC-BF-007至P2、F-01升INC-BF-014至P2）"),
    ("AC-05", "值班经理覆盖与优先级", "R-06覆盖单OVR-BF-01(INC-BF-005降P3，标注打破保底)与OVR-BF-02(INC-BF-010升P3)应用准确；无覆盖单保持保底后等级"),
    ("AC-06", "自报偏差与SLA归因", "正确统计10起有效事件自报偏差分布（一致/低估/高估及档数），区分无效单，并逐单匹配R-07对应响应与复盘SLA"),
    ("AC-07", "交付物6表一致", "6个Sheet齐全且汇总表与明细表加总100%一致；百分比明确标注分母"),
]
put_table(ws2, 1, ["编号", "验收项", "验收标准"], ACC, widths=[9, 20, 92])

ws3 = wb.create_sheet("偏差归因与响应SLA规范")
SLA_TBL = [[k, v[0], v[1]] for k, v in SLA_GUIDE.items()]
put_table(ws3, 1, ["最终等级", "响应与升级SLA", "恢复与复盘SLA"], SLA_TBL, widths=[12, 48, 52])
wb.save(os.path.join(ATT, "附件05_任务单与验收标准.xlsx"))
print("attachments written:", sorted(os.listdir(ATT)))

# ============ 10. 生成交付物：《黑五网一跨境全渠道技术事件定级报告.xlsx》 ============
wb = openpyxl.Workbook()

# Sheet 1: 事件定级总表
ws = wb.active; ws.title = "事件定级总表"
r_ = add_title(ws, 1, f"黑五网一跨境全渠道技术事件定级总表（共{len(RECORDS)}起：有效{len(VALID_RECS)}起 / 剔除{len(INVALID_RECS)}起，USD主口径）", 12)
r_ = add_note(ws, r_ + 1, "规则依据：附件01 R-01~R-07；实测数据依据：附件04；汇率锚点：USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41。")
H_DLV1 = ["事件ID", "保障阶段", "主报渠道", "受理状态", "关联主单", "原币币种", "核验GMV损失(USD)", "核验直接资损(USD)",
          "核验总损失(USD)", "折合CNY参考", "核验受损订单", "核验时长min", "同窗基线GMV(USD)", "基线损失占比%",
          "业务影响档", "影响范围档", "矩阵初判", "大促保底条款", "保底后等级", "经理覆盖动作",
          "最终认定等级", "自报等级", "自报偏差", "偏差归因与依据说明", "响应SLA"]
D_DLV1 = []
for x in RECORDS:
    bias_txt = f"{x['bias_type']}({abs(x['bias_steps'])}档)" if x["valid"] and x["bias_steps"] != 0 else x["bias_type"]
    D_DLV1.append([
        x["iid"], x["phase"], x["main_ch"], x["accept_status"], x["master_id"], x["ccy"],
        x["v_gmv_usd"], x["v_direct_usd"], x["v_total_usd"], x["v_total_cny"],
        x["v_orders"], x["v_dur"], x["win_base_usd"], x["base_ratio_pct"],
        x["impact_tier"], x["scope_tier"], x["matrix_lvl"], x["floor_rules"], x["post_floor_lvl"],
        x["ovr_action"], x["final_lvl"], x["self_lvl"], bias_txt,
        (f"{x['impact_why']}；{x['scope_why']}；{x['bias_why']}" if x["valid"] else x["v_evid"]),
        x["sla_resp"]
    ])
put_table(ws, 3, H_DLV1, D_DLV1,
          fmts={7: "$#,##0.00", 8: "$#,##0.00", 9: "$#,##0.00", 10: "¥#,##0.00", 13: "$#,##0.00", 14: "0.0"},
          widths=[12, 12, 16, 18, 12, 8, 16, 16, 16, 15, 11, 11, 16, 12, 10, 10, 9, 14, 10, 26, 12, 9, 14, 62, 34])

# Sheet 2: 受理剔除与口径核验
ws2 = wb.create_sheet("受理剔除与口径核验")
add_title(ws2, 1, f"事件受理剔除与自报vsSRE核验差异明细（剔除{len(INVALID_RECS)}起无效单，规避虚增损失${total_rep_usd_invalid:,.2f}）", 10)
H_DLV2 = ["事件ID", "受理归类", "关联主单", "渠道", "原币币种", "自报总损失(USD)", "核验总损失(USD)",
          "损失核验差额(USD)", "自报订单", "核验订单", "SRE核验差异与剔除证据"]
D_DLV2 = []
for x in RECORDS:
    diff_usd = rsum2([x["v_total_usd"], -x["rep_total_usd"]])
    D_DLV2.append([
        x["iid"], x["accept_status"], x["master_id"], x["main_ch"], x["ccy"],
        x["rep_total_usd"], x["v_total_usd"], diff_usd, x["rep_orders"], x["v_orders"], x["v_evid"]
    ])
put_table(ws2, 3, H_DLV2, D_DLV2,
          fmts={6: "$#,##0.00", 7: "$#,##0.00", 8: "$#,##0.00"},
          widths=[12, 18, 12, 17, 9, 16, 16, 16, 10, 10, 64])

# Sheet 3: 等级分布与矩阵核验
ws3 = wb.create_sheet("等级分布与矩阵核验")
add_title(ws3, 1, "最终事件等级分布、矩阵→保底→覆盖演变及保底条款统计", 8)
D_LVL = []
for lvl in ("P1", "P2", "P3", "P4"):
    ids = "、".join(x["iid"] for x in VALID_RECS if x["final_lvl"] == lvl) or "—"
    lvl_usd = rsum2(x["v_total_usd"] for x in VALID_RECS if x["final_lvl"] == lvl)
    D_LVL.append([lvl, matrix_dist[lvl], post_floor_dist[lvl], final_dist[lvl],
                  pct(final_dist[lvl], len(VALID_RECS)), lvl_usd, ids])
D_LVL.append(["有效合计", len(VALID_RECS), len(VALID_RECS), len(VALID_RECS), "100.0%（分母=10）", total_ver_usd, "10起有效事件"])
r_next = put_table(ws3, 3, ["事件等级", "矩阵初判件数", "保底调整后件数", "最终认定件数", "占有效事件比", "核验总损失(USD)", "最终事件ID清单"],
                   D_LVL, fmts={6: "$#,##0.00"}, widths=[12, 14, 15, 14, 18, 17, 46])

ws3.cell(row=r_next + 2, column=1, value="大促保底升级与值班经理覆盖专项清单").font = SECT_FONT
FL_OVR_ROWS = []
for x in VALID_RECS:
    if x["floor_rules"] != "未触发" or x["ovr_id"] != "—":
        tag = "打破保底-值班经理特批降级" if x["iid"] == "INC-BF-005" else ("特批升级" if x["ovr_id"] != "—" else "大促保底生效")
        FL_OVR_ROWS.append([x["iid"], x["matrix_lvl"], x["floor_rules"], x["post_floor_lvl"],
                            x["ovr_id"], x["final_lvl"], tag,
                            x["ovr_reason"] if x["ovr_id"] != "—" else x["floor_why"]])
put_table(ws3, r_next + 3, ["事件ID", "矩阵初判", "命中保底条款", "保底后等级", "覆盖单号", "最终等级", "治理标记", "依据说明"],
          FL_OVR_ROWS, widths=[12, 10, 14, 11, 12, 10, 26, 62])

# Sheet 4: 渠道与币种损失汇总
ws4 = wb.create_sheet("渠道与币种损失汇总")
add_title(ws4, 1, "分跨境渠道与结算币种事件及经济损失汇总（USD主口径）", 10)
D_CH = []
for ch, v in ch_agg.items():
    D_CH.append([ch, v["submitted"], v["valid"], v["invalid"], v["ccy"], v["v_gmv_orig"], v["v_direct_orig"],
                 v["v_gmv_usd"], v["v_direct_usd"], v["v_total_usd"], v["v_orders"],
                 f"P1:{v['p1']} P2:{v['p2']} P3:{v['p3']} P4:{v['p4']}"])
D_CH.append(["全渠道合计", len(RECORDS), len(VALID_RECS), len(INVALID_RECS), "USD折算", "—", "—",
             total_ver_gmv_usd, total_ver_direct_usd, total_ver_usd, total_ver_orders,
             f"P1:{final_dist['P1']} P2:{final_dist['P2']} P3:{final_dist['P3']} P4:{final_dist['P4']}"])
r_c = put_table(ws4, 3, ["主报渠道", "上报总数", "有效数", "无效剔除", "原币", "核验GMV损失(原币)", "核验直接资损(原币)",
                         "GMV损失(USD)", "直接资损(USD)", "总经济损失(USD)", "受损订单", "最终等级分布"],
                D_CH, fmts={6: "#,##0.00", 7: "#,##0.00", 8: "$#,##0.00", 9: "$#,##0.00", 10: "$#,##0.00"},
                widths=[18, 10, 9, 10, 9, 18, 18, 15, 15, 16, 10, 22])

ws4.cell(row=r_c + 2, column=1, value="分币种交叉折算汇总（有效事件）").font = SECT_FONT
D_CCY = [[c, v["valid"], v["fx_to_cny"], round(v["fx_to_cny"] / USD_BASE, 6), v["gmv_orig"], v["direct_orig"],
          v["total_orig"], v["total_usd"], usd_to_cny(v["total_usd"])] for c, v in ccy_agg.items()]
D_CCY.append(["合计", len(VALID_RECS), "—", "—", "—", "—", "—", total_ver_usd, total_ver_cny])
put_table(ws4, r_c + 3, ["币种", "有效事件数", "对CNY汇率", "折USD系数", "GMV损失(原币)", "直接资损(原币)", "原币总损失", "折算总损失(USD)", "折算CNY参考"],
          D_CCY, fmts={3: "0.00", 4: "0.000000", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "$#,##0.00", 9: "¥#,##0.00"},
          widths=[9, 12, 12, 13, 16, 16, 16, 17, 17])

# Sheet 5: 自报偏差与改进建议
ws5 = wb.create_sheet("自报偏差与改进建议")
add_title(ws5, 1, f"一线自报等级偏差分析与大促响应改进建议（有效{len(VALID_RECS)}起）", 7)
D_BIAS = []
for bt, desc_action in [
    ("低估", "重点治理：建立跨渠道并发自动关联与大促保底强制弹窗校验，严禁忽略PII合规与达人投流空耗指标"),
    ("高估", "机制优化：区分内部离线任务与C端核心故障，明确备用通道秒级切流止损后的降级申请通道"),
    ("一致", "标杆推广：固化海外仓SLA红线预警与Apple Pay局部通道定量口径，纳入一线培训案例"),
]:
    rs = [x for x in VALID_RECS if x["bias_type"] == bt]
    ids = "、".join(x["iid"] for x in rs) or "—"
    max_gap = max((abs(x["bias_steps"]) for x in rs), default=0)
    D_BIAS.append([bt, len(rs), pct(len(rs), len(VALID_RECS)), f"最大偏差{max_gap}档", ids, desc_action])
D_BIAS.append(["有效合计", len(VALID_RECS), "100.0%（分母=10）", "—", f"另剔除无效单{len(INVALID_RECS)}起", "整体准确率=3/10=30.0%（分母=10）"])
r_b = put_table(ws5, 3, ["偏差类型", "事件数", "占有效事件比", "偏差幅度", "事件ID清单", "管理改进措施"],
                D_BIAS, widths=[12, 9, 18, 14, 34, 62])

ws5.cell(row=r_b + 2, column=1, value="有效事件自报偏差逐单复盘明细").font = SECT_FONT
D_B2 = [[x["iid"], x["rep_role"], x["self_lvl"], x["matrix_lvl"], x["post_floor_lvl"], x["final_lvl"],
         x["bias_type"], x["bias_steps"], x["bias_why"]] for x in VALID_RECS]
put_table(ws5, r_b + 3, ["事件ID", "上报角色", "自报等级", "矩阵初判", "保底后", "最终等级", "偏差方向", "偏差档数(+低/-高)", "偏差归因"],
          D_B2, widths=[12, 14, 9, 9, 9, 9, 10, 16, 66])

# Sheet 6: 汇总指标
ws6 = wb.create_sheet("汇总指标")
add_title(ws6, 1, "黑五网一跨境全渠道技术事件定级核心汇总指标", 4)
SUM_ROWS = [
    ["保障周期", "2025-11-24 ~ 2025-11-30 (UTC)", "含预热期11-24~27、峰值保障窗11-28~30"],
    ["上报事件总数", len(RECORDS), "起（跨7个跨境渠道站点）"],
    ["无效单剔除数", len(INVALID_RECS), f"起（重复上报{sum(1 for r in INVALID_RECS if r['v_status']=='重复上报')}起、误报无效{sum(1 for r in INVALID_RECS if r['v_status'].startswith('误报'))}起）"],
    ["有效定级事件数", len(VALID_RECS), "起（分母基准）"],
    ["最终等级分布", f"P1={final_dist['P1']} / P2={final_dist['P2']} / P3={final_dist['P3']} / P4={final_dist['P4']}", "起（合计10起有效事件）"],
    ["矩阵初判分布", f"P1={matrix_dist['P1']} / P2={matrix_dist['P2']} / P3={matrix_dist['P3']} / P4={matrix_dist['P4']}", "起（保底与覆盖调整前）"],
    ["大促保底触发与升级", f"触发{len(floor_triggered_ids)}起 / 实际升档{len(floor_promoted_ids)}起", f"实际升档：{'、'.join(floor_promoted_ids)}"],
    ["值班经理覆盖", f"{len(ovr_ids)}起", "OVR-BF-01(INC-BF-005打破保底P2→P3)、OVR-BF-02(INC-BF-010 P4→P3)"],
    ["自报准确率（一致）", pct(bias_dist["一致"], len(VALID_RECS)), "分母=10有效事件"],
    ["自报低估（漏报）", pct(bias_dist["低估"], len(VALID_RECS)), f"共{bias_dist['低估']}起（含INC-BF-002漏报2档）"],
    ["自报高估（虚报）", pct(bias_dist["高估"], len(VALID_RECS)), f"共{bias_dist['高估']}起（含INC-BF-005虚报2档）"],
    ["无效单剔除虚增损失", f"${total_rep_usd_invalid:,.2f}", "USD（重复与误报初报虚增部分）"],
    ["有效事件核验GMV损失", f"${total_ver_gmv_usd:,.2f}", "USD（按7.80/0.41对7.10交叉折算）"],
    ["有效事件核验直接资损", f"${total_ver_direct_usd:,.2f}", "USD（赔付/空耗/SLA罚金/合规处置）"],
    ["有效事件核验总经济损失", f"${total_ver_usd:,.2f}", f"USD（折合CNY ¥{total_ver_cny:,.2f}，按7.10）"],
    ["有效事件核验受损订单", total_ver_orders, "单（另含平台履约超时风险单230单）"],
]
put_table(ws6, 3, ["核心指标", "数值", "口径/备注"], SUM_ROWS, widths=[24, 42, 56])

wrap_all(ws, min_row=4)
dlv_path = os.path.join(DEL, "黑五网一跨境全渠道技术事件定级报告.xlsx")
wb.save(dlv_path)
print("deliverable written:", sorted(os.listdir(DEL)))

# ============ 11. 输出 stats.json ============
stats = dict(
    scenario=dict(
        brand="棉朵BloomBaby",
        scope="跨境全渠道（Shopify US/EU、Amazon US/EU(DE)、TikTok Shop US/UK、Mercado Libre MX）",
        context="黑五网一大促保障周技术事件等级识别",
        window="2025-11-24 ~ 2025-11-30 (UTC)",
        peak_window="2025-11-28 ~ 2025-11-30 (UTC)",
        primary_currency="USD",
        fx_cny=FX_CNY,
    ),
    counts=dict(
        submitted=len(RECORDS),
        invalid=len(INVALID_RECS),
        duplicate=sum(1 for r in INVALID_RECS if r["v_status"] == "重复上报"),
        false_positive=sum(1 for r in INVALID_RECS if r["v_status"].startswith("误报")),
        valid=len(VALID_RECS),
        duplicate_ids=[r["iid"] for r in INVALID_RECS if r["v_status"] == "重复上报"],
        false_positive_ids=[r["iid"] for r in INVALID_RECS if r["v_status"].startswith("误报")],
    ),
    tiers=dict(
        impact_dist=impact_dist,
        scope_dist=scope_dist,
        matrix_dist=matrix_dist,
        post_floor_dist=post_floor_dist,
        final_dist=final_dist,
        final_ids={lvl: [r["iid"] for r in VALID_RECS if r["final_lvl"] == lvl] for lvl in ("P1", "P2", "P3", "P4")},
    ),
    governance=dict(
        floor_triggered_n=len(floor_triggered_ids),
        floor_triggered_ids=floor_triggered_ids,
        floor_promoted_n=len(floor_promoted_ids),
        floor_promoted_ids=floor_promoted_ids,
        override_n=len(ovr_ids),
        override_ids=ovr_ids,
        override_detail={r["iid"]: dict(ovr_id=r["ovr_id"], post_floor=r["post_floor_lvl"], final=r["final_lvl"], action=r["ovr_action"])
                         for r in VALID_RECS if r["ovr_id"] != "—"},
    ),
    bias=dict(
        dist=bias_dist,
        match_pct=rround1(bias_dist["一致"], len(VALID_RECS)),
        under_pct=rround1(bias_dist["低估"], len(VALID_RECS)),
        over_pct=rround1(bias_dist["高估"], len(VALID_RECS)),
        under_ids=[r["iid"] for r in VALID_RECS if r["bias_type"] == "低估"],
        over_ids=[r["iid"] for r in VALID_RECS if r["bias_type"] == "高估"],
        match_ids=[r["iid"] for r in VALID_RECS if r["bias_type"] == "一致"],
    ),
    totals=dict(
        rep_usd_all=total_rep_usd_all,
        rep_usd_invalid=total_rep_usd_invalid,
        rep_usd_valid=total_rep_usd_valid,
        ver_gmv_usd=total_ver_gmv_usd,
        ver_direct_usd=total_ver_direct_usd,
        ver_total_usd=total_ver_usd,
        ver_total_cny=total_ver_cny,
        ver_orders=total_ver_orders,
        ver_sla_risk_orders=total_sla_risk,
    ),
    channels=ch_agg,
    currencies=ccy_agg,
    incidents=[
        {k: r[k] for k in ("iid", "phase", "main_ch", "ccy", "accept_status", "valid", "master_id",
                           "rep_total_usd", "v_gmv_orig", "v_direct_orig", "v_gmv_usd", "v_direct_usd",
                           "v_total_usd", "v_total_cny", "v_orders", "v_dur", "v_cov", "v_sla_risk",
                           "hr_base_usd", "win_base_usd", "base_ratio_pct",
                           "impact_tier", "scope_tier", "matrix_lvl", "floor_rules", "post_floor_lvl",
                           "ovr_id", "final_lvl", "self_lvl", "bias_type", "bias_steps")}
        for r in RECORDS
    ],
)

# 自检断言
assert len(RECORDS) == 14
assert len(VALID_RECS) == 10
assert sum(final_dist.values()) == 10
assert sum(bias_dist.values()) == 10
assert rsum2([total_ver_gmv_usd, total_ver_direct_usd]) == total_ver_usd
assert len(os.listdir(ATT)) == 5
for fn in os.listdir(ATT):
    assert os.path.getsize(os.path.join(ATT, fn)) >= 3000, f"{fn} too small"
assert os.path.getsize(dlv_path) >= 3000, "deliverable too small"

stats_path = os.path.join(TMP, "stats.json")
with open(stats_path, "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
print("stats written:", stats_path)
print("KEY SUMMARY:", json.dumps({
    "counts": stats["counts"],
    "final_dist": stats["tiers"]["final_dist"],
    "matrix_dist": stats["tiers"]["matrix_dist"],
    "floor_promoted": stats["governance"]["floor_promoted_ids"],
    "override": stats["governance"]["override_ids"],
    "bias": stats["bias"]["dist"],
    "totals": stats["totals"],
}, ensure_ascii=False))
