#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
wave_41 T1 (7709037467140198198) 数据与交付物生成器
场景：黑五网一开售日（2025-11-28 18:00 PST 快照）棉朵BloomBaby 北美三渠道 48 笔待分流订单规则匹配
产出：
  - attachments/ 5 份输入 xlsx
  - deliverables/ 北美黑五订单处理规则匹配结果表.xlsx (6 sheets)
  - tmp/stats.json (全部核心统计指标，由脚本从明细实时重算)
"""
import json
import os
import sys
from collections import Counter, defaultdict
from datetime import datetime
from openpyxl import Workbook

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
import xlsx_common as xc  # noqa: E402

ATT_DIR = os.path.join(PKG, "attachments")
DLV_DIR = os.path.join(PKG, "deliverables")
os.makedirs(ATT_DIR, exist_ok=True)
os.makedirs(DLV_DIR, exist_ok=True)

SNAPSHOT_STR = "2025-11-28 18:00"
SNAPSHOT_DT = datetime.strptime(SNAPSHOT_STR, "%Y-%m-%d %H:%M")
USD_CNY = 7.10

# 1. SKU 主数据与北美仓配库存（全部来自棉朵BloomBaby SKU 体系）
SKUS = [
    # code, name, category, unit_price_usd, weight_kg, is_oversize, compliance, fba_usw, us_la_wh, us_ny_wh
    ("BB-1000", "轻便折叠婴儿车标准版", "大件出行", 269.00, 7.8, "Y", "CPSIA+JPMA+ASTM F833", 45, 18, 12),
    ("BB-1000Pro", "高景观双向婴儿车Pro", "大件出行", 389.00, 9.6, "Y", "CPSIA+JPMA+ASTM F833", 0, 0, 0),
    ("CS-200", "提篮式婴儿安全座椅", "大件出行", 229.00, 6.4, "Y", "FMVSS 213+CPSIA", 2, 16, 10),
    ("MB-300", "便携新生儿安全提篮", "大件出行", 159.00, 4.2, "Y", "CPSIA+ASTM F2050", 28, 1, 9),
    ("CM-90", "透气护脊婴儿床垫", "家居大件", 139.00, 5.1, "Y", "CPSIA+16 CFR 1241", 20, 15, 8),
    ("NB-DB01-S", "有机棉日用纸尿裤S码箱装", "耗材纸品", 42.00, 2.4, "N", "CPSIA通用儿童品", 120, 85, 60),
    ("NB-DB01-M", "有机棉夜用纸尿裤M码箱装", "耗材纸品", 46.00, 2.6, "N", "CPSIA通用儿童品", 95, 2, 40),
    ("NB-DB01-L", "有机棉拉拉裤L码箱装", "耗材纸品", 48.00, 2.7, "N", "CPSIA通用儿童品", 80, 65, 50),
    ("FW-80", "纯水手口婴儿湿巾12包装", "耗材纸品", 24.00, 3.1, "N", "FDA化妆品备案", 150, 110, 75),
    ("BF-150", "防胀气PPSU宽口奶瓶套装", "喂养器具", 34.00, 0.5, "N", "FDA食品接触+BPA Free", 110, 90, 55),
    ("FM-02", "多功能蒸汽婴儿辅食机", "喂养电器", 119.00, 2.3, "N", "UL认证+FDA食品接触", 0, 2, 0),
    ("SC-250", "重力球防漏吸管杯双支装", "喂养器具", 26.00, 0.4, "N", "FDA食品接触+BPA Free", 130, 95, 60),
    ("BS-4", "新疆长绒棉婴儿床品四件套", "婴童家居", 79.00, 1.4, "N", "CPSIA+OEKO-TEX", 60, 48, 30),
    ("MP-60", "防水透气隔尿垫三片装", "婴童家居", 29.00, 0.8, "N", "CPSIA+OEKO-TEX", 90, 70, 45),
    ("BS-300", "氨基酸婴儿洗发沐浴二合一", "婴童洗护", 22.00, 0.6, "N", "FDA温和洗护备案", 140, 100, 65),
    ("TK-100", "蒙氏早教实木感官积木盒", "益智玩具", 58.00, 1.5, "N", "ASTM F963+CPC", 75, 55, 35),
]
SKU_MAP = {s[0]: {
    "code": s[0], "name": s[1], "category": s[2], "unit_price_usd": s[3],
    "weight_kg": s[4], "is_oversize": s[5], "compliance": s[6],
    "FBA-USW": s[7], "US-LA-WH": s[8], "US-NY-WH": s[9],
} for s in SKUS}

# 2. 10 条规则优先级库（严格按 priority 1..10 首匹配执行）
RULES = [
    {
        "id": "R01", "priority": 1, "name": "欺诈高危拦截",
        "condition": "风控分>=80 OR AVS/CVV校验='AVS_FAIL' OR 历史拒付='Y'",
        "channel_id": "CH-RISK", "channel_name": "风控人工核验队列",
        "mode": "人工", "sla_h": 1.0, "level": "P0",
        "action": "冻结出库，启动卡主身份/账单地址二次核验，24h未通过自动撤单退款",
    },
    {
        "id": "R02", "priority": 2, "name": "支付异常挂起",
        "condition": "支付状态 IN ('PENDING_CAPTURE','PARTIAL_PAID','AUTH_EXPIRED')",
        "channel_id": "CH-PAY", "channel_name": "支付对账挂起队列",
        "mode": "人工", "sla_h": 2.0, "level": "P0",
        "action": "暂停下发WMS，触发支付网关实收状态重查与补款/重新授权通知",
    },
    {
        "id": "R03", "priority": 3, "name": "地址异常与偏远大件拦截",
        "condition": "地址状态 IN ('INVALID','PO_BOX_OVERSIZE','UNVERIFIED') OR (收货州 IN ('AK','HI','PR') AND 是否大件='Y')",
        "channel_id": "CH-ADDR", "channel_name": "地址核验客服队列",
        "mode": "人工", "sla_h": 4.0, "level": "P1",
        "action": "拦截打单，发送邮件/短信请买家确认有效街道地址或补缴偏远大件附加费",
    },
    {
        "id": "R04", "priority": 4, "name": "全仓缺货/备仓不足转预售",
        "condition": "库存状态='OOS_ALL' OR (库存状态='OOS_PRIMARY' AND 备仓可用='N')",
        "channel_id": "CH-BO", "channel_name": "缺货调度与预售队列",
        "mode": "人工", "sla_h": 4.0, "level": "P1",
        "action": "转入黑五缺货预售池，4h内推送补货ETA、推荐替代SKU或启动免责退款",
    },
    {
        "id": "R05", "priority": 5, "name": "主仓缺货自动切备仓",
        "condition": "库存状态='OOS_PRIMARY' AND 备仓可用='Y'",
        "channel_id": "CH-REROUTE", "channel_name": "跨仓自动调拨通道",
        "mode": "自动", "sla_h": 6.0, "level": "P1",
        "action": "OMS自动切换至有货备仓（US-LA-WH/US-NY-WH）锁定库存并重新路由面单",
    },
    {
        "id": "R06", "priority": 6, "name": "高价值VIP优先保价通道",
        "condition": "(订单金额USD>=350 OR 客户等级='VIP') AND 风控分<60 AND 支付状态='PAID'",
        "channel_id": "CH-VIP", "channel_name": "VIP优先保价专线",
        "mode": "自动", "sla_h": 4.0, "level": "P1",
        "action": "优先波次拣货+强制签名保价(Signature Required)+黑五VIP赠品复核",
    },
    {
        "id": "R07", "priority": 7, "name": "大件出行品合规专线",
        "condition": "是否大件='Y' AND 支付状态='PAID' AND 风控分<60",
        "channel_id": "CH-BULKY", "channel_name": "北美大件合规专线",
        "mode": "自动", "sla_h": 8.0, "level": "P2",
        "action": "核验CPSIA/JPMA安全标签与防震加固外箱，分配UPS Ground/卡派大件专线",
    },
    {
        "id": "R08", "priority": 8, "name": "TikTok达人直播加急履约",
        "condition": "渠道='TikTok Shop US' AND 促销标签='BFCM_LIVE' AND 件数<=4 AND 支付状态='PAID' AND 风控分<60",
        "channel_id": "CH-TT-FAST", "channel_name": "TikTok 24h履约快道",
        "mode": "自动", "sla_h": 6.0, "level": "P1",
        "action": "匹配TikTok Shop 48h揽收考核，优先小单快拣波次出库并回传追踪号",
    },
    {
        "id": "R09", "priority": 9, "name": "常规标准自动直发",
        "condition": "支付状态='PAID' AND 地址状态='VALID' AND 库存状态='IN_STOCK' AND 风控分<60 AND 订单金额USD<350 AND 是否大件='N'",
        "channel_id": "CH-STD", "channel_name": "标准自动履约通道",
        "mode": "自动", "sla_h": 12.0, "level": "P2",
        "action": "OMS自动下发主仓标准波次打单发货，常规快递履约",
    },
    {
        "id": "R10", "priority": 10, "name": "兜底人工审核队列",
        "condition": "DEFAULT（未命中R01~R09的剩余订单，含60<=风控分<80灰区单）",
        "channel_id": "CH-FALLBACK", "channel_name": "兜底人工审核队列",
        "mode": "人工", "sla_h": 6.0, "level": "P1",
        "action": "转人工复核台核查中风险特征或规则缺口，6h内给出放行/转拦截结论并反馈规则优化",
    },
]
RULE_MAP = {r["id"]: r for r in RULES}

# 3. 10 个分流通道产能与SLA配置（单班次6h产能上限）
CHANNELS = [
    ("CH-RISK", "风控人工核验队列", "交易风控组", "人工", 1.0, 5, "85%预警/>100%过载", "风控专员优先处理P0高危单，超载时调配北美夜班风控支援"),
    ("CH-PAY", "支付对账挂起队列", "支付结算组", "人工", 2.0, 4, "85%预警/>100%过载", "对接Stripe/PayPal/Amazon Pay网关排查未入账单，超载启动财务值班支援"),
    ("CH-ADDR", "地址核验客服队列", "北美客服组", "人工", 4.0, 6, "85%预警/>100%过载", "批量触发地址修正模板邮件+SMS，超载由外包客服队列分担"),
    ("CH-BO", "缺货调度与预售队列", "供应链调度组", "人工", 4.0, 4, "85%预警/>100%过载", "核对在途海运/空运补货ETA，超载启动自动预售通知模板"),
    ("CH-REROUTE", "跨仓自动调拨通道", "OMS自动路由", "自动", 6.0, 10, "85%预警/>100%过载", "自动切仓并回写WMS，关注美东/美西跨区运费溢价"),
    ("CH-VIP", "VIP优先保价专线", "VIP履约专班", "自动", 4.0, 8, "85%预警/>100%过载", "高客单优先波次+保价签收，超载可向大件/快道借调打包工位"),
    ("CH-BULKY", "北美大件合规专线", "大件仓配组", "自动", 8.0, 8, "85%预警/>100%过载", "UPS Ground/卡派预约提货，高峰期需提前锁定尾程车次"),
    ("CH-TT-FAST", "TikTok 24h履约快道", "直播履约专班", "自动", 6.0, 6, "85%预警/>100%过载", "严守TikTok 48h揽收SLA，预警/过载时开放标准通道波次协同"),
    ("CH-STD", "标准自动履约通道", "北美主仓波次", "自动", 12.0, 20, "85%预警/>100%过载", "常规自动化打单发货，承担黑五主力单量"),
    ("CH-FALLBACK", "兜底人工审核队列", "订单异常处理组", "人工", 6.0, 5, "85%预警/>100%过载", "兜底率健康线<=10%，复核中风险灰区单并沉淀新规则"),
]
CH_MAP = {c[0]: {
    "id": c[0], "name": c[1], "team": c[2], "mode": c[3], "sla_h": c[4],
    "capacity": c[5], "threshold": c[6], "note": c[7]
} for c in CHANNELS}

# 4. 48 笔北美黑五待分流订单原始明细（2025-11-28 18:00 PST 快照）
# 字段: order_id, channel, order_time, cust_id, cust_tier, cb_hist, sku, qty, pay_method, pay_status, avs_cvv, risk_score, state, addr_status, promo_tag, remark
RAW_ORDERS = [
    # --- R01 欺诈高危拦截 (6单，超产能5 -> 120% 过载！含多种触发条件与抢占) ---
    ("BF-US-1001", "Shopify独立站", "2025-11-28 16:20", "C-US-8801", "VIP", "N", "BB-1000", 2, "Stripe", "PAID", "PASS", 88, "CA", "VALID", "BFCM_SITE", "高风控分88触发R01拦截（VIP大额大件单）"),
    ("BF-US-1002", "Shopify独立站", "2025-11-28 16:45", "C-US-8802", "Normal", "N", "CS-200", 2, "Shop Pay", "PAID", "AVS_FAIL", 54, "TX", "VALID", "BFCM_SITE", "账单邮编AVS校验失败触发R01，抢占R06/R07"),
    ("BF-US-1003", "Amazon US", "2025-11-28 17:10", "C-US-8803", "Normal", "Y", "NB-DB01-S", 2, "Amazon Pay", "PAID", "PASS", 42, "WA", "VALID", "REGULAR", "历史有恶意拒付记录触发R01，抢占R09"),
    ("BF-US-1004", "TikTok Shop US", "2025-11-28 16:30", "C-US-8804", "Normal", "N", "FM-02", 3, "TikTok Pay", "PAID", "PASS", 82, "FL", "VALID", "BFCM_LIVE", "直播间高风险账号(风控82)+主备仓不足触发R01，抢占R04"),
    ("BF-US-1005", "Shopify独立站", "2025-11-28 17:25", "C-US-8805", "VIP", "Y", "BS-4", 2, "PayPal", "PENDING_CAPTURE", "PASS", 76, "NY", "VALID", "BFCM_SITE", "历史拒付+待扣款，R01抢占R02"),
    ("BF-US-1006", "Shopify独立站", "2025-11-28 15:50", "C-US-8806", "Normal", "N", "BF-150", 3, "Stripe", "PAID", "AVS_FAIL", 85, "IL", "INVALID", "BFCM_SITE", "高风控+AVS失败+无效地址，R01抢占R03"),

    # --- R02 支付异常挂起 (4单，产能4 -> 100% 预警！) ---
    ("BF-US-1007", "Shopify独立站", "2025-11-28 15:30", "C-US-8807", "VIP", "N", "BB-1000", 1, "PayPal", "PENDING_CAPTURE", "PASS", 28, "CA", "VALID", "BFCM_SITE", "PayPal授权待扣款，VIP大件单"),
    ("BF-US-1008", "Amazon US", "2025-11-28 16:40", "C-US-8808", "Normal", "N", "TK-100", 2, "Amazon Pay", "PARTIAL_PAID", "PASS", 31, "OR", "VALID", "BFCM_SITE", "礼品卡+信用卡组合支付仅部分入账"),
    ("BF-US-1009", "TikTok Shop US", "2025-11-28 15:10", "C-US-8809", "Normal", "N", "FW-80", 3, "TikTok Pay", "AUTH_EXPIRED", "PASS", 25, "GA", "VALID", "BFCM_LIVE", "预授权已过期需重拉支付"),
    ("BF-US-1010", "Shopify独立站", "2025-11-28 17:05", "C-US-8810", "Normal", "N", "CM-90", 1, "Stripe", "PENDING_CAPTURE", "PASS", 35, "NJ", "UNVERIFIED", "BFCM_SITE", "待扣款且地址未核验，R02抢占R03"),

    # --- R03 地址异常与偏远大件拦截 (5单，产能6 -> 83.3% 正常) ---
    ("BF-US-1011", "Shopify独立站", "2025-11-28 13:20", "C-US-8811", "Normal", "N", "NB-DB01-L", 2, "Shop Pay", "PAID", "PASS", 22, "CA", "INVALID", "BFCM_SITE", "门牌号缺失USPS校验无效"),
    ("BF-US-1012", "Amazon US", "2025-11-28 14:40", "C-US-8812", "VIP", "N", "BB-1000", 1, "Amazon Pay", "PAID", "PASS", 18, "OH", "PO_BOX_OVERSIZE", "BFCM_SITE", "大件婴儿车填PO Box无法派送，R03抢占R06/R07"),
    ("BF-US-1013", "TikTok Shop US", "2025-11-28 15:00", "C-US-8813", "Normal", "N", "SC-250", 2, "TikTok Pay", "PAID", "PASS", 30, "TX", "UNVERIFIED", "BFCM_LIVE", "新小区地址未在USPS库中验证，R03抢占R08"),
    ("BF-US-1014", "Shopify独立站", "2025-11-28 13:30", "C-US-8814", "Normal", "N", "CS-200", 1, "Stripe", "PAID", "PASS", 24, "AK", "VALID", "BFCM_SITE", "阿拉斯加AK+大件安全座椅触发偏远大件拦截，R03抢占R07"),
    ("BF-US-1015", "Amazon US", "2025-11-28 14:15", "C-US-8815", "VIP", "N", "MB-300", 1, "Amazon Pay", "PAID", "PASS", 19, "HI", "VALID", "BFCM_SITE", "夏威夷HI+大件提篮触发偏远大件拦截，R03抢占R06/R07"),

    # --- R04 全仓缺货/备仓不足转预售 (3单，产能4 -> 75% 正常) ---
    ("BF-US-1016", "Shopify独立站", "2025-11-28 13:10", "C-US-8816", "VIP", "N", "BB-1000Pro", 1, "Shop Pay", "PAID", "PASS", 15, "CA", "VALID", "BFCM_SITE", "BB-1000Pro全仓0库存(OOS_ALL)，R04抢占R06/R07"),
    ("BF-US-1017", "Amazon US", "2025-11-28 14:20", "C-US-8817", "Normal", "N", "BB-1000Pro", 1, "Amazon Pay", "PAID", "PASS", 20, "NY", "VALID", "BFCM_SITE", "BB-1000Pro全仓缺货(OOS_ALL)，R04抢占R06/R07"),
    ("BF-US-1018", "Shopify独立站", "2025-11-28 15:40", "C-US-8818", "Normal", "N", "FM-02", 3, "Stripe", "PAID", "PASS", 27, "WA", "VALID", "BFCM_SITE", "主仓US-LA-WH仅2件<3且备仓US-NY-WH为0(OOS_PRIMARY+备仓N)，R04抢占R06"),

    # --- R05 主仓缺货自动切备仓 (4单，产能10 -> 40% 正常) ---
    ("BF-US-1019", "Amazon US", "2025-11-28 12:30", "C-US-8819", "Normal", "N", "CS-200", 3, "Amazon Pay", "PAID", "PASS", 21, "IL", "VALID", "BFCM_SITE", "Amazon主仓FBA-USW仅2件<3，US-LA-WH(16)可切仓，R05抢占R06/R07"),
    ("BF-US-1020", "Shopify独立站", "2025-11-28 14:00", "C-US-8820", "VIP", "N", "MB-300", 2, "Shop Pay", "PAID", "PASS", 16, "MA", "VALID", "BFCM_SITE", "US-LA-WH仅1件<2，备仓US-NY-WH(9)可切仓，R05抢占R06/R07"),
    ("BF-US-1021", "TikTok Shop US", "2025-11-28 11:20", "C-US-8821", "Normal", "N", "NB-DB01-M", 3, "TikTok Pay", "PAID", "PASS", 29, "FL", "VALID", "BFCM_LIVE", "US-LA-WH仅2件<3，备仓US-NY-WH(40)可切仓，R05抢占R08"),
    ("BF-US-1022", "Shopify独立站", "2025-11-28 15:15", "C-US-8822", "Normal", "N", "NB-DB01-M", 4, "PayPal", "PAID", "PASS", 23, "PA", "VALID", "BFCM_SITE", "US-LA-WH仅2件<4，备仓US-NY-WH(40)可切仓"),

    # --- R06 高价值VIP优先保价通道 (6单，产能8 -> 75% 正常) ---
    ("BF-US-1023", "Shopify独立站", "2025-11-28 13:45", "C-US-8823", "VIP", "N", "BB-1000", 2, "Shop Pay", "PAID", "PASS", 14, "CA", "VALID", "BFCM_SITE", "VIP+高额$538+大件，R06抢占R07"),
    ("BF-US-1024", "Amazon US", "2025-11-28 14:30", "C-US-8824", "Normal", "N", "CM-90", 3, "Amazon Pay", "PAID", "PASS", 26, "TX", "VALID", "BFCM_SITE", "普通客户高额$417>=350+大件，R06抢占R07"),
    ("BF-US-1025", "Shopify独立站", "2025-11-28 15:20", "C-US-8825", "VIP", "N", "BS-4", 2, "Stripe", "PAID", "PASS", 18, "NY", "VALID", "BFCM_SITE", "VIP客户常规家居单$158，R06抢占R09"),
    ("BF-US-1026", "TikTok Shop US", "2025-11-28 13:50", "C-US-8826", "VIP", "N", "TK-100", 2, "TikTok Pay", "PAID", "PASS", 22, "WA", "VALID", "BFCM_LIVE", "VIP直播单，R06抢占R08/R09"),
    ("BF-US-1027", "Amazon US", "2025-11-28 16:10", "C-US-8827", "Normal", "N", "BS-4", 5, "Amazon Pay", "PAID", "PASS", 32, "NJ", "VALID", "BFCM_SITE", "团购大单$395>=350触发高价值保价"),
    ("BF-US-1028", "Shopify独立站", "2025-11-28 14:05", "C-US-8828", "VIP", "N", "BF-150", 3, "Shop Pay", "PAID", "PASS", 12, "CO", "VALID", "REGULAR", "VIP复购奶瓶单$102，R06抢占R09"),

    # --- R07 大件出行品合规专线 (4单，产能8 -> 50% 正常) ---
    ("BF-US-1029", "Amazon US", "2025-11-28 09:30", "C-US-8829", "Normal", "N", "BB-1000", 1, "Amazon Pay", "PAID", "PASS", 19, "CA", "VALID", "BFCM_SITE", "标准婴儿车大件单$269<350"),
    ("BF-US-1030", "Shopify独立站", "2025-11-28 10:45", "C-US-8830", "Normal", "N", "CS-200", 1, "Stripe", "PAID", "PASS", 28, "TX", "VALID", "BFCM_SITE", "安全座椅大件单$229<350"),
    ("BF-US-1031", "Amazon US", "2025-11-28 12:15", "C-US-8831", "Normal", "N", "MB-300", 1, "Amazon Pay", "PAID", "PASS", 24, "GA", "VALID", "REGULAR", "新生儿安全提篮大件单$159"),
    ("BF-US-1032", "TikTok Shop US", "2025-11-28 11:00", "C-US-8832", "Normal", "N", "CM-90", 1, "TikTok Pay", "PAID", "PASS", 33, "NC", "VALID", "BFCM_LIVE", "直播间大件床垫单，R07抢占R08"),

    # --- R08 TikTok达人直播加急履约 (5单，产能6 -> 83.3% 正常；设6单则100%预警！咱们设5单或6单，看总数48) ---
    # 咱们检查总数：6+4+5+3+4+6+4 = 32单，还剩16单：R08=6单(100%预警), R09=7单(含边界单qty=5), R10=3单(兜底率6.25%<=10%) -> 32+6+7+3 = 48单！完美！
    ("BF-US-1033", "TikTok Shop US", "2025-11-28 11:30", "C-US-8833", "Normal", "N", "NB-DB01-S", 2, "TikTok Pay", "PAID", "PASS", 25, "CA", "VALID", "BFCM_LIVE", "达人直播爆款纸尿裤2箱，R08抢占R09"),
    ("BF-US-1034", "TikTok Shop US", "2025-11-28 12:20", "C-US-8834", "Normal", "N", "FW-80", 4, "TikTok Pay", "PAID", "PASS", 21, "TX", "VALID", "BFCM_LIVE", "件数=4边界命中R08，R08抢占R09"),
    ("BF-US-1035", "TikTok Shop US", "2025-11-28 13:15", "C-US-8835", "Normal", "N", "BF-150", 2, "TikTok Pay", "PAID", "PASS", 18, "FL", "VALID", "BFCM_LIVE", "直播奶瓶套装2件，R08抢占R09"),
    ("BF-US-1036", "TikTok Shop US", "2025-11-28 14:50", "C-US-8836", "Normal", "N", "SC-250", 3, "TikTok Pay", "PAID", "PASS", 29, "NY", "VALID", "BFCM_LIVE", "直播吸管杯3件，R08抢占R09"),
    ("BF-US-1037", "TikTok Shop US", "2025-11-28 16:00", "C-US-8837", "Normal", "N", "BS-300", 2, "TikTok Pay", "PAID", "PASS", 34, "OH", "VALID", "BFCM_LIVE", "直播洗护2瓶，R08抢占R09"),
    ("BF-US-1038", "TikTok Shop US", "2025-11-28 16:40", "C-US-8838", "Normal", "N", "TK-100", 1, "TikTok Pay", "PAID", "PASS", 20, "AZ", "VALID", "BFCM_LIVE", "直播早教积木1盒，R08抢占R09"),

    # --- R09 常规标准自动直发 (7单，产能20 -> 35% 正常) ---
    ("BF-US-1039", "TikTok Shop US", "2025-11-28 12:00", "C-US-8839", "Normal", "N", "FW-80", 5, "TikTok Pay", "PAID", "PASS", 27, "CA", "VALID", "BFCM_LIVE", "边界案例：TikTok直播但件数=5>4不满足R08，落入R09标准直发"),
    ("BF-US-1040", "Amazon US", "2025-11-28 05:30", "C-US-8840", "Normal", "N", "NB-DB01-S", 3, "Amazon Pay", "PAID", "PASS", 15, "WA", "VALID", "BFCM_SITE", "常规纸尿裤直发（下单超12h已逾期）"),
    ("BF-US-1041", "Amazon US", "2025-11-28 07:00", "C-US-8841", "Normal", "N", "NB-DB01-L", 2, "Amazon Pay", "PAID", "PASS", 18, "OR", "VALID", "BFCM_SITE", "常规拉拉裤直发（临期预警剩余1h）"),
    ("BF-US-1042", "Shopify独立站", "2025-11-28 10:15", "C-US-8842", "Normal", "N", "MP-60", 3, "Shop Pay", "PAID", "PASS", 22, "IL", "VALID", "BFCM_SITE", "常规隔尿垫直发"),
    ("BF-US-1043", "Shopify独立站", "2025-11-28 11:45", "C-US-8843", "Normal", "N", "BF-150", 2, "PayPal", "PAID", "PASS", 19, "MA", "VALID", "REGULAR", "常规奶瓶直发"),
    ("BF-US-1044", "Amazon US", "2025-11-28 13:30", "C-US-8844", "Normal", "N", "BS-300", 4, "Amazon Pay", "PAID", "PASS", 14, "VA", "VALID", "BFCM_SITE", "常规洗护直发"),
    ("BF-US-1045", "Shopify独立站", "2025-11-28 15:00", "C-US-8845", "Normal", "N", "NB-DB01-S", 2, "Stripe", "PAID", "PASS", 26, "HI", "VALID", "BFCM_SITE", "边界案例：夏威夷HI但非大件(has_oversize=N)，不触发R03，落入R09标准直发"),

    # --- R10 兜底人工审核队列 (3单，产能5 -> 60% 正常，兜底率 3/48=6.25% <= 10% 健康线) ---
    ("BF-US-1046", "Shopify独立站", "2025-11-28 11:30", "C-US-8846", "Normal", "N", "BS-4", 2, "Stripe", "PAID", "PASS", 68, "CA", "VALID", "BFCM_SITE", "中风险灰区单(风控分68∈[60,80))，未命中R01与R09，落入R10兜底"),
    ("BF-US-1047", "Amazon US", "2025-11-28 12:40", "C-US-8847", "VIP", "N", "BB-1000", 1, "Amazon Pay", "PAID", "PASS", 72, "TX", "VALID", "BFCM_SITE", "VIP大件但风控分72>=60不满足R06/R07，落入R10兜底复核"),
    ("BF-US-1048", "TikTok Shop US", "2025-11-28 14:20", "C-US-8848", "Normal", "N", "TK-100", 2, "TikTok Pay", "PAID", "PASS", 64, "FL", "VALID", "BFCM_LIVE", "TikTok直播单但风控分64>=60不满足R08/R09，落入R10兜底复核"),
]


def evaluate_stock(channel, sku_code, qty):
    sku = SKU_MAP[sku_code]
    if channel == "Amazon US":
        primary_wh = "FBA-USW"
        primary_qty = sku["FBA-USW"]
        backup_qty = max(sku["US-LA-WH"], sku["US-NY-WH"])
        backup_wh = "US-LA-WH" if sku["US-LA-WH"] >= qty else ("US-NY-WH" if sku["US-NY-WH"] >= qty else "-")
    else:
        primary_wh = "US-LA-WH"
        primary_qty = sku["US-LA-WH"]
        backup_qty = sku["US-NY-WH"]
        backup_wh = "US-NY-WH" if sku["US-NY-WH"] >= qty else "-"

    if primary_qty >= qty:
        return "IN_STOCK", "N/A", primary_wh, "-"
    if primary_qty == 0 and backup_qty == 0:
        return "OOS_ALL", "N", primary_wh, "-"
    if backup_qty >= qty:
        return "OOS_PRIMARY", "Y", primary_wh, backup_wh
    return "OOS_PRIMARY", "N", primary_wh, "-"


def check_rule(rid, rec):
    if rid == "R01":
        return rec["risk_score"] >= 80 or rec["avs_cvv"] == "AVS_FAIL" or rec["cb_hist"] == "Y"
    if rid == "R02":
        return rec["pay_status"] in ("PENDING_CAPTURE", "PARTIAL_PAID", "AUTH_EXPIRED")
    if rid == "R03":
        return (rec["addr_status"] in ("INVALID", "PO_BOX_OVERSIZE", "UNVERIFIED")
                or (rec["state"] in ("AK", "HI", "PR") and rec["is_oversize"] == "Y"))
    if rid == "R04":
        return rec["stock_status"] == "OOS_ALL" or (rec["stock_status"] == "OOS_PRIMARY" and rec["backup_avail"] == "N")
    if rid == "R05":
        return rec["stock_status"] == "OOS_PRIMARY" and rec["backup_avail"] == "Y"
    if rid == "R06":
        return (rec["amount_usd"] >= 350.0 or rec["cust_tier"] == "VIP") and rec["risk_score"] < 60 and rec["pay_status"] == "PAID"
    if rid == "R07":
        return rec["is_oversize"] == "Y" and rec["pay_status"] == "PAID" and rec["risk_score"] < 60
    if rid == "R08":
        return (rec["channel"] == "TikTok Shop US" and rec["promo_tag"] == "BFCM_LIVE"
                and rec["qty"] <= 4 and rec["pay_status"] == "PAID" and rec["risk_score"] < 60)
    if rid == "R09":
        return (rec["pay_status"] == "PAID" and rec["addr_status"] == "VALID"
                and rec["stock_status"] == "IN_STOCK" and rec["risk_score"] < 60
                and rec["amount_usd"] < 350.0 and rec["is_oversize"] == "N")
    if rid == "R10":
        return True
    raise ValueError(rid)


def process_orders():
    results = []
    for row in RAW_ORDERS:
        (oid, channel, otime_str, cid, tier, cb_hist, sku_code, qty,
         pay_method, pay_status, avs_cvv, risk, state, addr_status, promo, remark) = row
        sku = SKU_MAP[sku_code]
        amount_usd = round(sku["unit_price_usd"] * qty, 2)
        amount_cny = round(amount_usd * USD_CNY, 2)
        odt = datetime.strptime(otime_str, "%Y-%m-%d %H:%M")
        wait_h = round((SNAPSHOT_DT - odt).total_seconds() / 3600.0, 2)
        stock_status, backup_avail, primary_wh, backup_wh = evaluate_stock(channel, sku_code, qty)

        rec = {
            "order_id": oid,
            "channel": channel,
            "order_time": otime_str,
            "wait_h": wait_h,
            "cust_id": cid,
            "cust_tier": tier,
            "cb_hist": cb_hist,
            "sku": sku_code,
            "sku_name": sku["name"],
            "category": sku["category"],
            "qty": qty,
            "unit_price_usd": sku["unit_price_usd"],
            "amount_usd": amount_usd,
            "amount_cny": amount_cny,
            "pay_method": pay_method,
            "pay_status": pay_status,
            "avs_cvv": avs_cvv,
            "risk_score": risk,
            "state": state,
            "addr_status": addr_status,
            "promo_tag": promo,
            "is_oversize": sku["is_oversize"],
            "primary_wh": primary_wh,
            "backup_wh": backup_wh,
            "stock_status": stock_status,
            "backup_avail": backup_avail,
            "remark": remark,
        }

        matched = []
        for r in RULES[:-1]:  # R01..R09
            if check_rule(r["id"], rec):
                matched.append(r["id"])
        if not matched:
            hit_id = "R10"
            secondary = []
        else:
            hit_id = matched[0]
            secondary = matched[1:]

        hit_rule = RULE_MAP[hit_id]
        sla_h = hit_rule["sla_h"]
        rem_sla = round(sla_h - wait_h, 2)
        if rem_sla < 0:
            sla_status = "已逾期"
        elif rem_sla <= 1.0:
            sla_status = "临期预警"
        else:
            sla_status = "正常"

        rec.update({
            "hit_rule": hit_id,
            "hit_rule_name": hit_rule["name"],
            "priority": hit_rule["priority"],
            "channel_id": hit_rule["channel_id"],
            "channel_name": hit_rule["channel_name"],
            "mode": hit_rule["mode"],
            "sla_h": sla_h,
            "level": hit_rule["level"],
            "rem_sla_h": rem_sla,
            "sla_status": sla_status,
            "secondary_rules": ",".join(secondary) if secondary else "无",
            "secondary_list": secondary,
            "action": hit_rule["action"],
        })
        results.append(rec)
    return results


def build_attachments(results):
    # 附件01_订单处理规则优先级库.xlsx
    wb = Workbook()
    ws = wb.active
    ws.title = "规则优先级表"
    xc.write_title(ws, "棉朵BloomBaby 北美黑五订单处理规则优先级库（首匹配 First-Match）", 9)
    headers = ["规则ID", "优先级", "规则名称", "触发条件表达式", "分流通道ID", "分流通道名称", "处理方式", "目标SLA(h)", "标准处理动作"]
    ws.append(headers)
    xc.style_header(ws, 2, len(headers))
    for r in RULES:
        ws.append([r["id"], r["priority"], r["name"], r["condition"], r["channel_id"],
                   r["channel_name"], r["mode"], r["sla_h"], r["action"]])
    xc.wrap_all(ws)
    xc.autowidth(ws, [10, 8, 22, 52, 14, 20, 10, 12, 46])

    ws2 = wb.create_sheet("优先级冲突裁决说明")
    xc.write_title(ws2, "首匹配优先级裁决与多规则抢占审计规范", 3)
    ws2.append(["规则条款", "核心要求", "典型案例说明"])
    xc.style_header(ws2, 2, 3)
    notes = [
        ("C-01 首匹配原则", "严格按优先级 1→10 顺序逐条校验，命中第一条满足全部条件的规则即确定分流通道并停止向下分配。", "订单同时满足 R01（风控分>=80）与 R06（VIP/高额）时，必须命中 R01 拦截，严禁放行至 VIP 通道。"),
        ("C-02 抢占审计留痕", "若订单除命中规则外还满足更低优先级的其他规则（R01~R09），须在明细表「次级满足规则」列完整列出，用于量化异常对履约通道的拦截影响。", "例如 BF-US-1002 命中 R01，次级满足 R06,R07；BF-US-1014（AK大件）命中 R03，次级满足 R07。"),
        ("C-03 兜底规则隔离", "仅当订单不满足 R01~R09 任何一条时，方可落入 R10 兜底人工审核队列；严禁将已命中上游规则的订单误归兜底。", "60<=风控分<80 且支付/地址/库存均正常的灰区订单不触发 R01 也不满足 R06~R09 的风控<60门槛，自然落入 R10。"),
        ("C-04 边界条件严格校验", "所有数值比较严格区分 >= / <= / < / >：风控高危>=80、正常放行<60、高额>=350USD、TikTok快道件数<=4、偏远州大件需同时满足州∈{AK,HI,PR}且是否大件='Y'。", "TikTok直播件数=5>4不满足R08而落入R09；夏威夷HI非大件单不满足R03而落入R09。"),
    ]
    for n in notes:
        ws2.append(list(n))
    xc.wrap_all(ws2)
    xc.autowidth(ws2, [22, 48, 52])
    wb.save(os.path.join(ATT_DIR, "附件01_订单处理规则优先级库.xlsx"))

    # 附件02_北美黑五待分流订单明细.xlsx
    wb = Workbook()
    ws = wb.active
    ws.title = "待分流订单明细"
    xc.write_title(ws, f"棉朵BloomBaby 北美黑五网一待分流订单明细（快照时间：{SNAPSHOT_STR} PST，共48单）", 17)
    headers = ["订单号", "渠道", "下单时间(PST)", "已等待时长(h)", "客户ID", "客户等级", "历史拒付",
               "SKU编码", "品名", "件数", "订单金额(USD)", "支付方式", "支付状态", "AVS/CVV校验",
               "风控分", "收货州", "地址状态", "促销标签", "业务备注"]
    # Adjust title merge to 19 cols
    ws.unmerge_cells(start_row=1, start_column=1, end_row=1, end_column=17)
    xc.write_title(ws, f"棉朵BloomBaby 北美黑五网一待分流订单明细（快照时间：{SNAPSHOT_STR} PST，共48单）", len(headers))
    ws.append(headers)
    xc.style_header(ws, 2, len(headers))
    for r in results:
        ws.append([
            r["order_id"], r["channel"], r["order_time"], r["wait_h"], r["cust_id"],
            r["cust_tier"], r["cb_hist"], r["sku"], r["sku_name"], r["qty"],
            r["amount_usd"], r["pay_method"], r["pay_status"], r["avs_cvv"],
            r["risk_score"], r["state"], r["addr_status"], r["promo_tag"], r["remark"]
        ])
    xc.wrap_all(ws)
    xc.autowidth(ws, [13, 15, 17, 12, 12, 10, 9, 13, 24, 7, 13, 13, 16, 12, 8, 8, 16, 12, 34])
    wb.save(os.path.join(ATT_DIR, "附件02_北美黑五待分流订单明细.xlsx"))

    # 附件03_SKU特征与北美仓配库存.xlsx
    wb = Workbook()
    ws = wb.active
    ws.title = "SKU主数据与仓配库存"
    headers = ["SKU编码", "品名", "类目", "单价(USD)", "单件重量(kg)", "是否大件", "合规认证要求",
               "FBA-USW可售库存", "US-LA-WH可售库存", "US-NY-WH可售库存"]
    xc.write_title(ws, f"棉朵BloomBaby 北美核心SKU特征与分仓可售库存快照（{SNAPSHOT_STR} PST）", len(headers))
    ws.append(headers)
    xc.style_header(ws, 2, len(headers))
    for s in SKUS:
        ws.append(list(s))
    xc.wrap_all(ws)
    xc.autowidth(ws, [13, 26, 12, 11, 13, 10, 24, 16, 16, 16])

    ws2 = wb.create_sheet("渠道主备仓映射与库存口径")
    xc.write_title(ws2, "北美三渠道主备仓映射与库存状态判定口径", 4)
    ws2.append(["渠道", "主仓编码", "备仓编码", "库存状态判定口径（按单笔订单件数对比静态快照）"])
    xc.style_header(ws2, 2, 4)
    wh_rules = [
        ("Amazon US", "FBA-USW", "US-LA-WH / US-NY-WH", "主仓可售>=订单件数→IN_STOCK；主仓=0且两备仓均为0→OOS_ALL；主仓<件数且任一备仓>=件数→OOS_PRIMARY(备仓可用=Y)；主仓<件数且两备仓均<件数→OOS_PRIMARY(备仓可用=N)。"),
        ("Shopify独立站", "US-LA-WH", "US-NY-WH", "主仓可售>=订单件数→IN_STOCK；主仓=0且备仓=0→OOS_ALL；主仓<件数且备仓>=件数→OOS_PRIMARY(备仓可用=Y)；主仓<件数且备仓<件数→OOS_PRIMARY(备仓可用=N)。"),
        ("TikTok Shop US", "US-LA-WH", "US-NY-WH", "同Shopify独立站：优先美西自营海外仓US-LA-WH出库，不足时校验美东合作仓US-NY-WH；全仓缺货或备仓不足均命中R04。"),
    ]
    for w in wh_rules:
        ws2.append(list(w))
    xc.wrap_all(ws2)
    xc.autowidth(ws2, [18, 14, 22, 68])
    wb.save(os.path.join(ATT_DIR, "附件03_SKU特征与北美仓配库存.xlsx"))

    # 附件04_分流通道SLA与负载均衡配置.xlsx
    wb = Workbook()
    ws = wb.active
    ws.title = "分流通道与SLA配置"
    headers = ["通道ID", "通道名称", "负责团队", "处理方式", "目标SLA(h)", "单班次产能上限(单)", "负载预警阈值", "调度与扩容说明"]
    xc.write_title(ws, "棉朵BloomBaby 北美黑五分流通道 SLA 与单班次（6h）产能配置表", len(headers))
    ws.append(headers)
    xc.style_header(ws, 2, len(headers))
    for c in CHANNELS:
        ws.append(list(c))
    xc.wrap_all(ws)
    xc.autowidth(ws, [13, 20, 16, 10, 12, 18, 18, 48])

    ws2 = wb.create_sheet("SLA与负载判定口径")
    xc.write_title(ws2, "SLA 逾期状态与通道负载均衡判定口径", 3)
    ws2.append(["指标项", "计算公式 / 判定标准", "备注"])
    xc.style_header(ws2, 2, 3)
    sla_notes = [
        ("已等待时长(h)", "(2025-11-28 18:00 PST - 下单时间PST) 换算小时，保留2位小数", "与附件02已等待时长列一致"),
        ("剩余SLA缓冲(h)", "命中通道目标SLA(h) - 已等待时长(h)", "负值表示已超出SLA的逾期小时数"),
        ("SLA状态分级", "剩余SLA<0 → 已逾期；0<=剩余SLA<=1.0 → 临期预警；剩余SLA>1.0 → 正常", "已逾期单须在审计清单中优先督办"),
        ("通道产能利用率(%)", "通道分配单数 / 单班次产能上限 × 100%", "保留1位小数"),
        ("通道负载状态", "利用率>100% → 过载；85%<=利用率<=100% → 预警；利用率<85% → 正常", "过载与预警通道须给出具体支援/分流建议"),
    ]
    for s in sla_notes:
        ws2.append(list(s))
    xc.wrap_all(ws2)
    xc.autowidth(ws2, [22, 52, 38])
    wb.save(os.path.join(ATT_DIR, "附件04_分流通道SLA与负载均衡配置.xlsx"))

    # 附件05_任务单与验收口径说明.xlsx
    wb = Workbook()
    ws = wb.active
    ws.title = "任务单与核心口径"
    xc.write_title(ws, "棉朵BloomBaby 北美黑五订单处理规则匹配任务单与口径锚点", 3)
    ws.append(["口径项", "权威定义", "依据来源"])
    xc.style_header(ws, 2, 3)
    brief_rows = [
        ("任务场景与快照基准", "2025年黑五网一开售日（2025-11-28 18:00 PST 快照），北美三渠道（Shopify独立站/Amazon US/TikTok Shop US）共48笔待分流订单规则匹配。", "附件02"),
        ("币种与汇率基准", "所有金额、阈值以 USD 为主口径；同步按 USD/CNY = 7.10 折算人民币（保留2位小数，四舍五入至分）作为总部财务汇报备查口径。", "棉朵BloomBaby 2025-10汇率锚点"),
        ("规则匹配机制", "严格执行首匹配优先级（Priority 1→10，R01→R10），每笔订单仅命中唯一一条主规则；同时记录满足的更低优先级次级规则用于抢占审计。", "附件01"),
        ("跨表特征关联", "每笔订单的「是否大件」「主仓/备仓」「库存状态」「备仓可用性」须通过 SKU编码+渠道 关联附件03实时判定，不得主观臆断。", "附件02+附件03"),
        ("自动直发率定义", "命中处理方式为「自动」的通道（R05/R06/R07/R08/R09）单数 / 总单数 48。", "附件01+附件04"),
        ("异常拦截率定义", "命中人工异常拦截队列（R01/R02/R03/R04）单数 / 总单数 48。", "附件01+附件04"),
        ("兜底率健康阈值", "命中 R10 兜底人工审核队列单数 / 总单数 48；健康线为 <= 10.0%，超线须强制启动规则补全评审。", "附件04"),
        ("SLA与负载均衡", "按附件04计算每单剩余SLA与状态（已逾期/临期预警/正常），按通道计算产能利用率（>100%过载、>=85%预警）。", "附件04"),
    ]
    for b in brief_rows:
        ws.append(list(b))
    xc.wrap_all(ws)
    xc.autowidth(ws, [22, 64, 24])

    ws2 = wb.create_sheet("交付物验收标准")
    xc.write_title(ws2, "《北美黑五订单处理规则匹配结果表.xlsx》验收标准（AC-01~AC-07）", 3)
    ws2.append(["验收项", "具体要求", "否决条件"])
    xc.style_header(ws2, 2, 3)
    acs = [
        ("AC-01 48单全覆盖与唯一命中", "48笔订单逐单完成规则匹配，无漏单、无重复分配，每单严格对应唯一主规则与分流通道。", "缺单或一单分配多通道"),
        ("AC-02 首匹配优先级零错判", "多条件重叠订单严格按 R01→R10 优先级裁决，并准确列出次级满足规则。", "高危/支付/地址/缺货单被错误放行至VIP或标准通道"),
        ("AC-03 跨表库存与大件特征准确", "准确关联附件03判定 OOS_ALL / OOS_PRIMARY(备仓Y/N) / IN_STOCK 及是否大件。", "未关联附件03导致缺货单或偏远大件单漏判"),
        ("AC-04 边界条件严格落地", "准确裁决 TikTok直播件数=4(命中R08) vs 件数=5(落入R09)、HI非大件(落入R09) vs AK/HI大件(命中R03)、中风险60~79(落入R10)。", "边界条件判断错误"),
        ("AC-05 SLA与负载评估可复算", "逐单剩余SLA与逾期/临期状态、10通道产能利用率与过载/预警状态全部可由附件02+04复算。", "SLA起算错误或漏报过载通道"),
        ("AC-06 双币种口径自洽", "USD金额与按7.10折算的CNY金额在明细与汇总表完全勾稽一致。", "汇率错用或明细加总不等于汇总"),
        ("AC-07 6表结构完整可审计", "交付物须含：订单规则匹配明细、规则命中与抢占汇总、分流通道与SLA负载评估、渠道与特征维度交叉、兜底与异常审计清单、汇总指标。", "缺逐单明细或缺少兜底/抢占审计表"),
    ]
    for a in acs:
        ws2.append(list(a))
    xc.wrap_all(ws2)
    xc.autowidth(ws2, [26, 56, 36])
    wb.save(os.path.join(ATT_DIR, "附件05_任务单与验收口径说明.xlsx"))


def compute_stats_and_deliverable(results):
    total_orders = len(results)
    total_usd = round(sum(r["amount_usd"] for r in results), 2)
    total_cny = round(sum(r["amount_cny"] for r in results), 2)

    # By rule
    rule_stats = {}
    secondary_counter = Counter()
    for r in results:
        for sr in r["secondary_list"]:
            secondary_counter[sr] += 1

    for rule in RULES:
        rid = rule["id"]
        sub = [r for r in results if r["hit_rule"] == rid]
        cnt = len(sub)
        usd = round(sum(r["amount_usd"] for r in sub), 2)
        cny = round(sum(r["amount_cny"] for r in sub), 2)
        avg_risk = round(sum(r["risk_score"] for r in sub) / cnt, 1) if cnt else 0.0
        overdue = sum(1 for r in sub if r["sla_status"] == "已逾期")
        near = sum(1 for r in sub if r["sla_status"] == "临期预警")
        rule_stats[rid] = {
            "rule_id": rid, "priority": rule["priority"], "name": rule["name"],
            "channel_id": rule["channel_id"], "channel_name": rule["channel_name"],
            "mode": rule["mode"], "sla_h": rule["sla_h"],
            "count": cnt, "share_pct": round(cnt / total_orders * 100, 1),
            "amount_usd": usd, "amount_cny": cny,
            "preempted_count": secondary_counter[rid],
            "avg_risk": avg_risk, "overdue": overdue, "near": near,
        }

    # By channel_id (load balancing)
    ch_stats = {}
    overloaded_chs = []
    warning_chs = []
    for c in CHANNELS:
        cid = c[0]
        cap = c[5]
        sub = [r for r in results if r["channel_id"] == cid]
        cnt = len(sub)
        util = round(cnt / cap * 100, 1)
        if util > 100.0:
            load_status = "过载"
            overloaded_chs.append(cid)
        elif util >= 85.0:
            load_status = "预警"
            warning_chs.append(cid)
        else:
            load_status = "正常"
        overdue = sum(1 for r in sub if r["sla_status"] == "已逾期")
        near = sum(1 for r in sub if r["sla_status"] == "临期预警")
        ch_stats[cid] = {
            "channel_id": cid, "channel_name": c[1], "team": c[2], "mode": c[3],
            "sla_h": c[4], "capacity": cap, "count": cnt, "util_pct": util,
            "load_status": load_status, "overdue": overdue, "near": near,
            "amount_usd": round(sum(r["amount_usd"] for r in sub), 2),
            "amount_cny": round(sum(r["amount_cny"] for r in sub), 2),
            "note": c[7],
        }

    # By sales channel
    sales_channels = ["Shopify独立站", "Amazon US", "TikTok Shop US"]
    sc_stats = {}
    for sc in sales_channels:
        sub = [r for r in results if r["channel"] == sc]
        cnt = len(sub)
        auto_cnt = sum(1 for r in sub if r["mode"] == "自动")
        abn_cnt = sum(1 for r in sub if r["hit_rule"] in ("R01", "R02", "R03", "R04"))
        fb_cnt = sum(1 for r in sub if r["hit_rule"] == "R10")
        od_cnt = sum(1 for r in sub if r["sla_status"] == "已逾期")
        sc_stats[sc] = {
            "count": cnt,
            "amount_usd": round(sum(r["amount_usd"] for r in sub), 2),
            "amount_cny": round(sum(r["amount_cny"] for r in sub), 2),
            "auto_count": auto_cnt,
            "auto_rate_pct": round(auto_cnt / cnt * 100, 1) if cnt else 0.0,
            "abnormal_count": abn_cnt,
            "abnormal_rate_pct": round(abn_cnt / cnt * 100, 1) if cnt else 0.0,
            "fallback_count": fb_cnt,
            "fallback_rate_pct": round(fb_cnt / cnt * 100, 1) if cnt else 0.0,
            "overdue_count": od_cnt,
        }

    auto_total = sum(1 for r in results if r["mode"] == "自动")
    manual_total = sum(1 for r in results if r["mode"] == "人工")
    abn_total = sum(1 for r in results if r["hit_rule"] in ("R01", "R02", "R03", "R04"))
    fb_total = sum(1 for r in results if r["hit_rule"] == "R10")
    preempt_orders = [r for r in results if r["secondary_list"]]
    overdue_orders = [r for r in results if r["sla_status"] == "已逾期"]
    near_orders = [r for r in results if r["sla_status"] == "临期预警"]

    # Build Deliverable Workbook (6 sheets)
    wb = Workbook()

    # Sheet 1: 订单规则匹配明细
    ws1 = wb.active
    ws1.title = "订单规则匹配明细"
    h1 = [
        "订单号", "渠道", "下单时间(PST)", "已等待(h)", "客户等级", "SKU编码", "品名", "件数",
        "订单金额(USD)", "折算金额(CNY)", "支付状态", "AVS校验", "风控分", "收货州", "地址状态",
        "是否大件", "主仓", "库存状态", "备仓可用", "命中规则ID", "命中规则名称", "优先级",
        "分流通道ID", "分流通道名称", "处理方式", "目标SLA(h)", "剩余SLA(h)", "SLA状态",
        "次级满足规则(抢占审计)", "标准处理动作"
    ]
    xc.write_title(ws1, f"棉朵BloomBaby 北美黑五订单处理规则匹配明细（48单｜基准 {SNAPSHOT_STR} PST｜USD/CNY=7.10）", len(h1))
    ws1.append(h1)
    xc.style_header(ws1, 2, len(h1))
    for r in results:
        ws1.append([
            r["order_id"], r["channel"], r["order_time"], r["wait_h"], r["cust_tier"],
            r["sku"], r["sku_name"], r["qty"], r["amount_usd"], r["amount_cny"],
            r["pay_status"], r["avs_cvv"], r["risk_score"], r["state"], r["addr_status"],
            r["is_oversize"], r["primary_wh"], r["stock_status"], r["backup_avail"],
            r["hit_rule"], r["hit_rule_name"], r["priority"], r["channel_id"], r["channel_name"],
            r["mode"], r["sla_h"], r["rem_sla_h"], r["sla_status"], r["secondary_rules"], r["action"]
        ])
    xc.wrap_all(ws1)
    xc.autowidth(ws1, [12, 14, 16, 9, 9, 12, 22, 6, 12, 12, 15, 10, 7, 7, 15, 8, 10, 12, 8, 10, 20, 7, 12, 18, 8, 10, 10, 10, 18, 38])

    # Sheet 2: 规则命中与抢占汇总
    ws2 = wb.create_sheet("规则命中与抢占汇总")
    h2 = ["规则ID", "优先级", "规则名称", "分流通道ID", "处理方式", "命中单数", "单量占比(%)",
          "涉及金额(USD)", "折算金额(CNY)", "被高优规则抢占次数", "平均风控分", "已逾期单数", "临期预警单数"]
    xc.write_title(ws2, "R01~R10 规则命中分布与优先级抢占汇总", len(h2))
    ws2.append(h2)
    xc.style_header(ws2, 2, len(h2))
    for rule in RULES:
        st = rule_stats[rule["id"]]
        ws2.append([
            st["rule_id"], st["priority"], st["name"], st["channel_id"], st["mode"],
            st["count"], st["share_pct"], st["amount_usd"], st["amount_cny"],
            st["preempted_count"], st["avg_risk"], st["overdue"], st["near"]
        ])
    ws2.append([
        "合计", "-", "全部10条规则", "-", f"自动{auto_total}/人工{manual_total}",
        total_orders, 100.0, total_usd, total_cny,
        sum(secondary_counter.values()), round(sum(r["risk_score"] for r in results) / total_orders, 1),
        len(overdue_orders), len(near_orders)
    ])
    xc.wrap_all(ws2)
    xc.autowidth(ws2, [10, 8, 22, 13, 14, 10, 12, 14, 14, 18, 12, 12, 12])

    # Sheet 3: 分流通道与SLA负载评估
    ws3 = wb.create_sheet("分流通道与SLA负载评估")
    h3 = ["通道ID", "通道名称", "负责团队", "处理方式", "目标SLA(h)", "单班产能上限",
          "分配单数", "产能利用率(%)", "负载状态", "已逾期单数", "临期预警单数", "涉及金额(USD)", "调度与扩容建议"]
    xc.write_title(ws3, "10大分流通道 SLA 监控与单班次（6h）负载均衡评估", len(h3))
    ws3.append(h3)
    xc.style_header(ws3, 2, len(h3))
    for c in CHANNELS:
        st = ch_stats[c[0]]
        ws3.append([
            st["channel_id"], st["channel_name"], st["team"], st["mode"], st["sla_h"],
            st["capacity"], st["count"], st["util_pct"], st["load_status"],
            st["overdue"], st["near"], st["amount_usd"], st["note"]
        ])
    total_cap = sum(c[5] for c in CHANNELS)
    ws3.append([
        "合计", "10大分流通道", "-", f"自动{auto_total}/人工{manual_total}", "-",
        total_cap, total_orders, round(total_orders / total_cap * 100, 1),
        f"过载{len(overloaded_chs)}/预警{len(warning_chs)}", len(overdue_orders), len(near_orders),
        total_usd, "优先支援CH-RISK(120%过载)，紧盯CH-PAY与CH-TT-FAST(100%预警)"
    ])
    xc.wrap_all(ws3)
    xc.autowidth(ws3, [12, 20, 14, 14, 10, 13, 10, 13, 14, 11, 11, 13, 42])

    # Sheet 4: 渠道与特征维度交叉
    ws4 = wb.create_sheet("渠道与特征维度交叉")
    h4 = ["销售渠道", "订单数", "订单占比(%)", "金额(USD)", "折算金额(CNY)", "自动通道单数",
          "自动直发率(%)", "异常拦截单数(R01-R04)", "异常拦截率(%)", "兜底单数(R10)", "兜底率(%)", "已逾期单数"]
    xc.write_title(ws4, "北美三渠道规则匹配效率与异常分布交叉表", len(h4))
    ws4.append(h4)
    xc.style_header(ws4, 2, len(h4))
    for sc in sales_channels:
        st = sc_stats[sc]
        ws4.append([
            sc, st["count"], round(st["count"] / total_orders * 100, 1),
            st["amount_usd"], st["amount_cny"], st["auto_count"], st["auto_rate_pct"],
            st["abnormal_count"], st["abnormal_rate_pct"], st["fallback_count"],
            st["fallback_rate_pct"], st["overdue_count"]
        ])
    ws4.append([
        "合计", total_orders, 100.0, total_usd, total_cny, auto_total,
        round(auto_total / total_orders * 100, 1), abn_total,
        round(abn_total / total_orders * 100, 1), fb_total,
        round(fb_total / total_orders * 100, 1), len(overdue_orders)
    ])
    xc.wrap_all(ws4)
    xc.autowidth(ws4, [16, 10, 12, 13, 14, 13, 13, 20, 13, 12, 11, 11])

    # Sheet 5: 兜底与异常审计清单
    ws5 = wb.create_sheet("兜底与异常审计清单")
    h5 = ["审计类型", "订单号", "渠道", "SKU", "金额(USD)", "命中规则", "次级满足规则", "SLA状态", "剩余SLA(h)", "审计原因与处置建议"]
    xc.write_title(ws5, "兜底规则(R10)、多规则抢占与SLA已逾期订单专项审计清单", len(h5))
    ws5.append(h5)
    xc.style_header(ws5, 2, len(h5))
    for r in results:
        tags = []
        if r["hit_rule"] == "R10":
            tags.append("R10兜底")
        if r["secondary_list"]:
            tags.append("多规则抢占")
        if r["sla_status"] == "已逾期":
            tags.append("SLA已逾期")
        if tags:
            ws5.append([
                "+".join(tags), r["order_id"], r["channel"], r["sku"], r["amount_usd"],
                f"{r['hit_rule']}-{r['hit_rule_name']}", r["secondary_rules"],
                r["sla_status"], r["rem_sla_h"], r["remark"]
            ])
    xc.wrap_all(ws5)
    xc.autowidth(ws5, [22, 13, 15, 12, 12, 24, 16, 10, 11, 46])

    # Sheet 6: 汇总指标
    ws6 = wb.create_sheet("汇总指标")
    xc.write_title(ws6, "棉朵BloomBaby 北美黑五订单规则匹配核心指标总览", 3)
    ws6.append(["指标项", "数值", "口径说明"])
    xc.style_header(ws6, 2, 3)
    kpis = [
        ("快照基准时间", f"{SNAPSHOT_STR} PST", "黑五网一开售日北美运营快照"),
        ("待分流订单总数", f"{total_orders} 单", "Shopify独立站 / Amazon US / TikTok Shop US 三渠道全量"),
        ("订单总金额(USD)", f"${total_usd:,.2f}", "48笔订单明细汇总"),
        ("折算总金额(CNY)", f"¥{total_cny:,.2f}", "按 USD/CNY = 7.10 折算"),
        ("自动通道订单数与占比", f"{auto_total} 单（{round(auto_total/total_orders*100,1)}%）", "R05/R06/R07/R08/R09 自动路由通道合计"),
        ("人工通道订单数与占比", f"{manual_total} 单（{round(manual_total/total_orders*100,1)}%）", "R01/R02/R03/R04/R10 人工审核/异常处理通道合计"),
        ("异常拦截单数与占比(R01-R04)", f"{abn_total} 单（{round(abn_total/total_orders*100,1)}%）", "欺诈/支付/地址/缺货四类前置异常拦截"),
        ("兜底规则(R10)单数与兜底率", f"{fb_total} 单（{round(fb_total/total_orders*100,2)}%）", "健康阈值 <=10.0%，当前达标；3单均为60<=风控分<80灰区单"),
        ("多规则抢占审计单数", f"{len(preempt_orders)} 单（共抢占 {sum(secondary_counter.values())} 次次级规则）", "严格执行首匹配优先级，杜绝异常单穿透放行"),
        ("SLA已逾期 / 临期预警 / 正常", f"已逾期 {len(overdue_orders)} 单 / 临期预警 {len(near_orders)} 单 / 正常 {total_orders - len(overdue_orders) - len(near_orders)} 单", "基于附件04各通道目标SLA与已等待时长核算"),
        ("过载通道(>100%)", f"{', '.join(overloaded_chs)}（{len(overloaded_chs)}个）", "CH-RISK 6/5=120.0%，须立即增派风控支援"),
        ("预警通道(85%~100%)", f"{', '.join(warning_chs)}（{len(warning_chs)}个）", "CH-PAY 4/4=100.0%、CH-TT-FAST 6/6=100.0%"),
    ]
    for k in kpis:
        ws6.append(list(k))
    xc.wrap_all(ws6)
    xc.autowidth(ws6, [28, 36, 52])

    dlv_path = os.path.join(DLV_DIR, "北美黑五订单处理规则匹配结果表.xlsx")
    wb.save(dlv_path)

    # Stats JSON
    stats = {
        "tid": "7709037467140198198",
        "snapshot": f"{SNAPSHOT_STR} PST",
        "usd_cny": USD_CNY,
        "total_orders": total_orders,
        "total_usd": total_usd,
        "total_cny": total_cny,
        "auto_total": auto_total,
        "auto_rate_pct": round(auto_total / total_orders * 100, 1),
        "manual_total": manual_total,
        "manual_rate_pct": round(manual_total / total_orders * 100, 1),
        "abnormal_total": abn_total,
        "abnormal_rate_pct": round(abn_total / total_orders * 100, 1),
        "fallback_total": fb_total,
        "fallback_rate_pct": round(fb_total / total_orders * 100, 2),
        "preempt_order_count": len(preempt_orders),
        "preempt_total_events": sum(secondary_counter.values()),
        "overdue_count": len(overdue_orders),
        "overdue_ids": [r["order_id"] for r in overdue_orders],
        "near_count": len(near_orders),
        "near_ids": [r["order_id"] for r in near_orders],
        "normal_sla_count": total_orders - len(overdue_orders) - len(near_orders),
        "overloaded_channels": overloaded_chs,
        "warning_channels": warning_chs,
        "fallback_ids": [r["order_id"] for r in results if r["hit_rule"] == "R10"],
        "rule_stats": rule_stats,
        "channel_stats": ch_stats,
        "sales_channel_stats": sc_stats,
        "boundary_cases": {
            "BF-US-1034": {"hit": next(r["hit_rule"] for r in results if r["order_id"] == "BF-US-1034"), "note": "TikTok直播件数=4<=4命中R08"},
            "BF-US-1039": {"hit": next(r["hit_rule"] for r in results if r["order_id"] == "BF-US-1039"), "note": "TikTok直播件数=5>4不满足R08落入R09"},
            "BF-US-1014": {"hit": next(r["hit_rule"] for r in results if r["order_id"] == "BF-US-1014"), "note": "AK+大件命中R03"},
            "BF-US-1015": {"hit": next(r["hit_rule"] for r in results if r["order_id"] == "BF-US-1015"), "note": "HI+大件命中R03"},
            "BF-US-1045": {"hit": next(r["hit_rule"] for r in results if r["order_id"] == "BF-US-1045"), "note": "HI非大件不满足R03落入R09"},
            "BF-US-1018": {"hit": next(r["hit_rule"] for r in results if r["order_id"] == "BF-US-1018"), "note": "OOS_PRIMARY且备仓不足(N)命中R04"},
            "BF-US-1019": {"hit": next(r["hit_rule"] for r in results if r["order_id"] == "BF-US-1019"), "note": "OOS_PRIMARY且备仓可用(Y)命中R05"},
        },
    }
    with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
    print(f"Generated 5 attachments + 1 deliverable + stats.json | orders={total_orders}, USD={total_usd}, CNY={total_cny}")
    print(f"Rules: " + ", ".join(f"{k}:{v['count']}" for k, v in rule_stats.items()))
    print(f"Auto={auto_total}({stats['auto_rate_pct']}%), Abn={abn_total}({stats['abnormal_rate_pct']}%), FB={fb_total}({stats['fallback_rate_pct']}%)")
    print(f"SLA: overdue={len(overdue_orders)}, near={len(near_orders)}, normal={stats['normal_sla_count']}")
    print(f"Preempt: {len(preempt_orders)} orders ({sum(secondary_counter.values())} events) | Overload={overloaded_chs} | Warn={warning_chs}")


if __name__ == "__main__":
    res = process_orders()
    build_attachments(res)
    compute_stats_and_deliverable(res)
