#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037477776330532 本地补贴与活动工作流 > 评估补贴增量订单（P1，meta_hit=true）
场景：棉朵BloomBaby 2026 Q2 北美与欧洲跨境补贴活动（SUB-2026-Q2-XE）
      活动期：2026-04-06 ~ 2026-05-03（28天）；基线期：2026-03-09 ~ 2026-04-05（28天）；评估基准日：2026-05-18
      覆盖9大市场执行单元：Amazon US / Amazon DE / Amazon UK / TikTok Shop US / TikTok Shop UK /
      Shopify 独立站 / 北美合作门店 LA-P01 / NY-P01 / SEA-P01 × 10个核心SKU = 90评估单元。
      主口径 USD（USD/CNY = 7.10，EUR/CNY = 7.80 -> EUR/USD = 7.80/7.10，GBP/USD = 1.27）。
      核心机制：28天DID基线对照增量测算、毛/净/有效三口径ROI核算、无效补贴三因无重叠拆解（自然流量虹吸/跨站套利/高退货吞噬增量）与四级分层评估。
产出：attachments/ 5份xlsx + deliverables/ 1份多Sheet含真实Excel公式xlsx + tmp/stats.json
"""
import json
import os
import sys
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, pct, style_header, wrap_all, write_title

TID = "7709037477776330532"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

CAMPAIGN_ID = "SUB-2026-Q2-XE"
ASOF = "2026-05-18"
PRE_WINDOW = "2026-03-09~2026-04-05"
POST_WINDOW = "2026-04-06~2026-05-03"

FX_USD_CNY = Decimal("7.10")
FX_EUR_CNY = Decimal("7.80")
FX_GBP_USD = Decimal("1.27")
FX_GBP_CNY = (FX_GBP_USD * FX_USD_CNY).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)  # 9.0170

FX_TO_USD = {
    "USD": Decimal("1"),
    "EUR": FX_EUR_CNY / FX_USD_CNY,  # 7.80 / 7.10 exact Decimal
    "GBP": FX_GBP_USD,
}


def r2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def r4(val):
    return Decimal(str(val)).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def f2(val):
    return float(r2(val))


def f4(val):
    return float(r4(val))


def to_usd(local_val, ccy):
    return float((Decimal(str(local_val)) * FX_TO_USD[ccy]).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def to_cny(usd_val):
    return float((Decimal(str(usd_val)) * FX_USD_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def sum2(vals):
    return float(sum((Decimal(str(x)) for x in vals), Decimal("0.00")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


# ============ 1. 10 个核心 SKU（严格来自 BRAND_BIBLE / SKU总表） ============
# (sku_id, 品名, 一级类目, 二级类目, 基准USD售价, 采购+头程成本USD, 退货敏感标签, 标准补贴上限比例)
SKUS_DEF = [
    ("BB-1000", "轻便婴儿车", "出行", "婴儿车", 199.00, 100.00, "高退货敏感", 0.25),
    ("CS-200", "提篮式安全座椅", "出行", "安全座椅", 139.00, 67.00, "跨站套利+高退货", 0.25),
    ("MB-300", "新生儿提篮", "出行", "提篮", 119.00, 52.00, "中等敏感", 0.25),
    ("NB-DB01", "纸尿裤日用NB", "消耗品", "纸尿裤", 9.90, 3.80, "高复购易虹吸", 0.30),
    ("NB-Pull", "拉拉裤NB", "消耗品", "纸尿裤", 12.90, 4.80, "高复购易虹吸", 0.30),
    ("BF-150", "防胀气奶瓶150ml", "喂养", "奶瓶", 8.90, 2.70, "复购易虹吸", 0.30),
    ("FM-02", "辅食料理机", "喂养", "辅食电器", 69.00, 27.50, "跨站套利热门", 0.25),
    ("SC-250", "吸管杯250ml", "喂养", "学饮杯", 12.90, 3.60, "健康刚需", 0.30),
    ("BS-300", "二类婴儿洗发沐浴", "洗护", "洗护", 8.90, 2.60, "复购易虹吸", 0.30),
    ("TK-100", "早教积木100pcs", "玩具", "益智玩具", 24.90, 7.70, "常规", 0.30),
]
SKU_MAP = {s[0]: s for s in SKUS_DEF}


# ============ 2. 9 大市场执行单元 & DID 对照组设计 ============
# (mkt_id, 市场名称, 渠道大类, 币种, VAT税率, 平台佣金履约占比, 实际上线日, 实际结束日, 有效天数, 审批预算USD,
#  对照组SKU数, 对照组基线日均, DID趋势系数k_m, 市场趋势说明, 执行异常备注)
# 注：对照组基线28天订单 = 28 * c_pre_daily，对照组活动期对齐订单 = eff_days * c_pre_daily * k_m（均确保为整数！）
MARKETS_DEF = [
    ("AMZ-US", "Amazon US", "跨境平台", "USD", 0.00, 0.22, "2026-04-06", "2026-05-03", 28, 11500.00,
     18, 250, 1.08, "Q2北美春夏季户外出行与消耗品自然增长+8.0%", "全周期28天按计划执行"),
    ("AMZ-DE", "Amazon DE", "跨境平台", "EUR", 0.19, 0.20, "2026-04-06", "2026-05-03", 28, 6200.00,
     16, 150, 1.06, "欧洲德国站春夏常规自然增长+6.0%", "EUR补贴后折算价低于UK站约18%，高客单出行/家电遭跨站搬运"),
    ("AMZ-UK", "Amazon UK", "跨境平台", "GBP", 0.20, 0.20, "2026-04-06", "2026-05-03", 28, 4200.00,
     16, 100, 1.03, "英国站大盘微增+3.0%，受DE站低价分流影响增速偏弱", "消耗品与老品自然流量虹吸明显"),
    ("TT-US", "TikTok Shop US", "跨境内容电商", "USD", 0.00, 0.19, "2026-04-06", "2026-05-03", 28, 8800.00,
     14, 200, 1.10, "TikTok US Q2自然内容流量增长+10.0%", "主力增长引擎，局部大件存在转运仓套利需限购"),
    ("TT-UK", "TikTok Shop UK", "跨境内容电商", "GBP", 0.20, 0.19, "2026-04-13", "2026-05-03", 21, 2500.00,
     12, 100, 0.96, "英国内容大盘受复活节后回落影响微降-4.0%", "延迟7天上线(有效21天)+平台达人券未设限额致超支+直播退货率飙升"),
    ("SHOPIFY", "Shopify 独立站", "品牌独立站", "USD", 0.00, 0.12, "2026-04-06", "2026-05-03", 28, 4800.00,
     15, 100, 1.12, "独立站Q2品牌SEO与自然复购季节性增长+12.0%", "会员老客自然流量虹吸叠加满减凑单退高留低"),
    ("LA-P01", "北美合作门店·LA-P01", "北美合作门店", "USD", 0.00, 0.16, "2026-04-06", "2026-05-03", 28, 3200.00,
     10, 50, 1.04, "洛杉矶线下商圈客流自然增长+4.0%", "全周期稳健执行，出行与纸尿裤转化良好"),
    ("NY-P01", "北美合作门店·NY-P01", "北美合作门店", "USD", 0.00, 0.16, "2026-04-06", "2026-05-03", 28, 3000.00,
     10, 50, 1.04, "纽约门店客流自然增长+4.0%", "高净值老客无门槛核销虹吸严重，且出现门店会员卡批量代购扫货"),
    ("SEA-P01", "北美合作门店·SEA-P01", "北美合作门店", "USD", 0.00, 0.16, "2026-04-13", "2026-05-03", 21, 2400.00,
     10, 50, 1.04, "西雅图门店客流自然增长+4.0%", "物料陈列延迟7天上线(有效21天)，ROI高效但预算严重闲置"),
]
MKT_MAP = {m[0]: m for m in MARKETS_DEF}


# ============ 3. SKU × 市场经济参数与单件贡献毛利计算（附件03） ============
# 售价按市场微调（原币）：USD按基准售价；EUR按 售价/1.10*1.12 含19%VAT；GBP按 售价/1.27*1.15 含20%VAT；门店略高3%
def calc_sku_mkt_econ(sku_tuple, mkt_tuple):
    sid, sname, cat1, cat2, base_usd_p, cost_usd, sens_tag, sub_cap = sku_tuple
    mid, mname, mtype, ccy, vat, fee_rate, *_ = mkt_tuple
    if mid == "AMZ-DE":
        # 德国站含税售价折USD相对UK站偏低8%~10%，叠加补贴后诱发跨站套利窗口；保证基础毛利可支撑毛ROI>1.1
        factor = Decimal("1.00") if sid in ("CS-200", "FM-02", "BB-1000") else Decimal("1.04")
        local_price = r2(Decimal(str(base_usd_p)) * factor / FX_TO_USD["EUR"])
    elif mid in ("AMZ-UK", "TT-UK"):
        factor = Decimal("1.10") if mid == "AMZ-UK" else Decimal("1.05")
        local_price = r2(Decimal(str(base_usd_p)) * factor / FX_TO_USD["GBP"])
    elif mid in ("LA-P01", "NY-P01", "SEA-P01"):
        local_price = r2(Decimal(str(base_usd_p)) * Decimal("1.03"))
    elif mid == "SHOPIFY":
        local_price = r2(Decimal(str(base_usd_p)) * Decimal("1.00"))
    elif mid == "TT-US":
        local_price = r2(Decimal(str(base_usd_p)) * Decimal("0.98"))
    else:  # AMZ-US
        local_price = r2(Decimal(str(base_usd_p)))

    gross_usd_p = r2(local_price * FX_TO_USD[ccy])
    net_rev_usd = r2(gross_usd_p / Decimal(str(1 + vat)))
    comm_fulfill_usd = r2(gross_usd_p * Decimal(str(fee_rate)))
    cm_usd = r2(net_rev_usd - Decimal(str(cost_usd)) - comm_fulfill_usd)
    return {
        "local_price": float(local_price),
        "gross_usd_price": float(gross_usd_p),
        "vat_rate": vat,
        "net_rev_usd": float(net_rev_usd),
        "product_cost_usd": cost_usd,
        "comm_fulfill_usd": float(comm_fulfill_usd),
        "cm_usd": float(cm_usd),
        "sub_cap_pct": sub_cap,
    }


ECON_MAP = {}
for m in MARKETS_DEF:
    for s in SKUS_DEF:
        ECON_MAP[(m[0], s[0])] = calc_sku_mkt_econ(s, m)


# ============ 4. 构造 24 条跨站套利风控稽核明细（附件04 源数据） ============
# 每一条对应真实可查的风控聚类：转运仓地址簇 / 跨欧亚收货设备指纹 / 门店会员卡批量扫货
# (arb_id, mkt_id, target_mkt, sku_id, pattern, price_gap_pct, arb_orders, audit_conclusion)
ARB_CLUSTERS = [
    # AMZ-DE -> AMZ-UK/FR 等站套利（EUR 补贴后单价低于 UK 含税价 16%~22%）
    ("ARB-001", "AMZ-DE", "AMZ-UK", "BB-1000", "德英边境同一转运仓地址(DE-WH-8812)集中下单并转售UK", 0.19, 10, "确认跨站套利·全额剔除"),
    ("ARB-002", "AMZ-DE", "AMZ-UK", "BB-1000", "同一企业VAT号关联3买家账号批购轻便婴儿车", 0.18, 7, "确认跨站套利·全额剔除"),
    ("ARB-003", "AMZ-DE", "AMZ-UK", "CS-200", "同设备指纹在DE核销大额补贴券后发往英伦转运仓", 0.21, 12, "确认跨站套利·全额剔除"),
    ("ARB-004", "AMZ-DE", "AMZ-UK", "CS-200", "B2B黄牛账号拆单核销安全座椅满减券", 0.20, 8, "确认跨站套利·全额剔除"),
    ("ARB-005", "AMZ-DE", "AMZ-UK", "FM-02", "同一海外收件手机簇批购辅食机转售英国站", 0.22, 16, "确认跨站套利·全额剔除"),
    ("ARB-006", "AMZ-DE", "AMZ-UK", "FM-02", "德国柏林同地址群组重复领取新人券批量下单", 0.19, 10, "确认跨站套利·全额剔除"),
    ("ARB-007", "AMZ-DE", "AMZ-UK", "MB-300", "跨站价差套利买手批购新生儿提篮", 0.17, 13, "确认跨站套利·全额剔除"),
    ("ARB-008", "AMZ-DE", "AMZ-UK", "TK-100", "同设备指纹批量扫货早教积木礼盒", 0.16, 15, "确认跨站套利·全额剔除"),
    # NY-P01 门店会员卡代购扫货套利 -> AMZ-US / TT-US 转售
    ("ARB-009", "NY-P01", "AMZ-US", "CS-200", "同一代购团伙8张亲友卡连续4日门店核销安全座椅", 0.18, 10, "确认门店套利·全额剔除"),
    ("ARB-010", "NY-P01", "AMZ-US", "FM-02", "纽约法拉盛同一代购联系人集中提货辅食机", 0.20, 9, "确认门店套利·全额剔除"),
    ("ARB-011", "NY-P01", "AMZ-US", "FM-02", "跨店重复绑定手机号核销门店券后线上挂卖", 0.19, 6, "确认门店套利·全额剔除"),
    ("ARB-012", "NY-P01", "TT-US", "BB-1000", "单日同一支付账户分4笔门店自提婴儿车", 0.17, 8, "确认门店套利·全额剔除"),
    ("ARB-013", "NY-P01", "AMZ-US", "MB-300", "门店券叠满减后倒卖至第三方二手平台", 0.16, 8, "确认门店套利·全额剔除"),
    ("ARB-014", "NY-P01", "AMZ-US", "NB-DB01", "团伙批购纸尿裤日用款转售本地社区群", 0.15, 22, "确认门店套利·全额剔除"),
    # TT-US 少量转运仓扫货（未改变TT-US整体高效，但局部SKU触发警示）
    ("ARB-015", "TT-US", "CA/MX跨境代购", "FM-02", "美西俄勒冈免税州转运仓地址批购辅食机", 0.18, 16, "确认跨站套利·局部预警"),
    ("ARB-016", "TT-US", "CA/MX跨境代购", "CS-200", "同一转运仓库重复收件安全座椅", 0.17, 11, "确认跨站套利·局部预警"),
    ("ARB-017", "TT-US", "AMZ-US", "BB-1000", "达人直播秒杀券黄牛脚本批量抢购婴儿车", 0.16, 9, "确认跨站套利·局部预警"),
    # AMZ-UK 少量逆向套利/代购 & SHOPIFY / AMZ-US / LA-P01 / TT-UK 套利
    ("ARB-018", "AMZ-UK", "EU非补区", "FM-02", "英欧转运地址批购辅食机", 0.16, 11, "确认跨站套利·全额剔除"),
    ("ARB-019", "AMZ-UK", "EU非补区", "CS-200", "同账号关联多地址批购安全座椅", 0.15, 8, "确认跨站套利·全额剔除"),
    ("ARB-020", "SHOPIFY", "AMZ-US", "FM-02", "独立站邮箱别名(+1/+2)批量注册领新客券", 0.20, 8, "确认跨站套利·局部扣减"),
    ("ARB-021", "SHOPIFY", "AMZ-US", "CS-200", "独立站同信用卡指纹多笔免邮套利订单", 0.18, 6, "确认跨站套利·局部扣减"),
    ("ARB-022", "AMZ-US", "CA代购站", "FM-02", "美加边境转运仓集中批量采购辅食机", 0.16, 14, "确认跨站套利·局部扣减"),
    ("ARB-023", "LA-P01", "AMZ-US", "FM-02", "门店周末集中提货核销超限", 0.15, 5, "确认门店套利·轻微扣减"),
    ("ARB-024", "TT-UK", "EU非补区", "CS-200", "英国直播间优惠券转运套利订单", 0.17, 3, "确认跨站套利·局部扣减"),
]

ARB_BY_UNIT = defaultdict(int)
for row in ARB_CLUSTERS:
    ARB_BY_UNIT[(row[1], row[3])] += row[6]


# ============ 5. 构造 90 个 SKU × 市场 原始基线期与补贴期数据 ============
# 精心设计的业务原型：确保 9 大市场与 10 SKU 呈现清晰的四类分层 + 3 类无效补贴诱因 + 假有效陷阱
# 每单元定义原型参数，再确定性生成原始整数订单/退货/新客/未付款噪声/GMV/平台分担/品牌实付补贴（原币）
# 声明结构：对于每个 (mkt_id, sku_id) 确定性构造：
#   pre_orders (28天), pre_ret, pre_new, pre_gmv_local
#   post_orders, sub_orders, org_orders (= post_orders - sub_orders), post_ret, post_new
#   unpaid_noise_orders, post_gmv_local, brand_spend_local, plat_share_local

def build_raw_units():
    # 基线日均参考规模（按市场与SKU权重）
    mkt_scale = {
        "AMZ-US": 1.80, "AMZ-DE": 1.10, "AMZ-UK": 0.78, "TT-US": 1.35,
        "TT-UK": 0.65, "SHOPIFY": 0.85, "LA-P01": 0.48, "NY-P01": 0.45, "SEA-P01": 0.42
    }
    sku_base_daily = {
        "BB-1000": 1.25, "CS-200": 1.40, "MB-300": 1.30, "NB-DB01": 6.50, "NB-Pull": 5.20,
        "BF-150": 4.80, "FM-02": 1.80, "SC-250": 4.20, "BS-300": 4.50, "TK-100": 2.40
    }
    sku_base_ret_rate = {
        "BB-1000": 0.055, "CS-200": 0.050, "MB-300": 0.045, "NB-DB01": 0.015, "NB-Pull": 0.018,
        "BF-150": 0.022, "FM-02": 0.040, "SC-250": 0.025, "BS-300": 0.020, "TK-100": 0.030
    }
    sku_base_new_share = {
        "BB-1000": 0.46, "CS-200": 0.44, "MB-300": 0.48, "NB-DB01": 0.24, "NB-Pull": 0.26,
        "BF-150": 0.34, "FM-02": 0.42, "SC-250": 0.38, "BS-300": 0.30, "TK-100": 0.40
    }

    # 每个 (mkt_id, sku_id) 的活动行为原型：
    # lift_gross: 相对 E_DID 的毛订单拉升倍数 (如 +0.45 表示多 45%)
    # sub_share_of_post: 活动期订单中使用补贴券的比例
    # ret_spike: 活动期退货率绝对跳升值 (如 +0.16 表示跳升16个百分点)
    # sub_depth: 补贴深度（占不含税售价USD比例，或基于实际单均补贴）
    # new_lift_boost: 补贴拉新占比提升
    # plat_share_ratio: 平台分担比例（总补贴中平台出资部分，如Amazon/TT平台协同补贴15%-25%，独立站/门店=0%）
    def get_profile(mid, sid):
        # 1. TT-US: 强劲拉升引擎（A类主力，高新客、低退货，仅 FM-02/CS-200/BB-1000 有局部转运仓套利）
        if mid == "TT-US":
            if sid in ("SC-250", "TK-100", "BF-150", "MB-300"):
                return (0.54, 0.35, 0.002, 0.16, 0.18, 0.22)
            elif sid in ("NB-DB01", "NB-Pull", "BS-300"):
                return (0.44, 0.32, 0.000, 0.15, 0.14, 0.20)
            else:  # BB-1000, CS-200, FM-02 (局部转运仓套利触发B/C级警示，大盘仍A)
                return (0.48, 0.34, 0.004, 0.13, 0.12, 0.22)

        # 2. AMZ-US: 核心主力（大件/喂养/洗护高效，但 NB-DB01 & NB-Pull 成熟高复购老客虹吸）
        if mid == "AMZ-US":
            if sid in ("NB-DB01", "NB-Pull"):
                # 虹吸原型：券占比66%，非券自然订单跌破基线，净ROI < 1.0
                return (0.14, 0.66, 0.004, 0.17, 0.02, 0.15)
            elif sid in ("BB-1000", "CS-200", "FM-02", "SC-250"):
                return (0.48, 0.33, 0.003, 0.14, 0.13, 0.18)
            else:
                return (0.40, 0.31, 0.002, 0.15, 0.11, 0.15)

        # 3. SEA-P01: 21天延迟上线，预算闲置，但转化健康高效（A类闲置）
        if mid == "SEA-P01":
            if sid in ("BB-1000", "CS-200", "FM-02", "SC-250", "TK-100"):
                return (0.48, 0.32, 0.000, 0.16, 0.15, 0.00)
            else:
                return (0.38, 0.29, 0.000, 0.16, 0.11, 0.00)

        # 4. LA-P01: 温和有效门店（B类，1.00<=Clean_ROI<1.30；NB-DB01虹吸、FM-02轻微套利）
        if mid == "LA-P01":
            if sid == "NB-DB01":
                return (0.16, 0.60, 0.004, 0.18, 0.03, 0.00)
            elif sid in ("BB-1000", "CS-200", "MB-300", "SC-250"):
                return (0.34, 0.35, 0.002, 0.21, 0.10, 0.00)
            else:
                return (0.30, 0.34, 0.003, 0.20, 0.08, 0.00)

        # 5. AMZ-DE: 重点差异化故事——高客单(BB-1000/CS-200/FM-02/MB-300)与TK-100遭跨站套利！
        #    设计全站毛ROI >= 1.25 ("表面有效")，扣除ARB_BY_UNIT跨站套利后，有效净ROI落入0.60~0.85(C类低效)！
        if mid == "AMZ-DE":
            if sid in ("BB-1000", "CS-200", "FM-02"):
                # 毛拉升显著(+50%)使毛ROI>=1.5，但跨站套利吃掉大块有效订单，clean_roi跌破1.0！
                return (0.50, 0.42, 0.010, 0.09, 0.07, 0.15)
            elif sid in ("MB-300", "TK-100"):
                return (0.42, 0.42, 0.010, 0.10, 0.06, 0.15)
            elif sid in ("NB-DB01", "BF-150"):
                return (0.18, 0.54, 0.005, 0.14, 0.04, 0.15)
            else:
                return (0.38, 0.32, 0.004, 0.12, 0.09, 0.15)

        # 6. SHOPIFY: 独立站典型陷阱——k_m=1.12高季节增长 + 老客高虹吸(消耗品) + 满减凑单高退货(BB-1000/CS-200/FM-02)
        if mid == "SHOPIFY":
            if sid in ("BB-1000", "CS-200", "FM-02"):
                # 凑单高退货原型：毛拉升+38%(毛ROI>2.0 表面有效！)，但退货率跳升+18.5pct使高退货成为第一大无效诱因！
                return (0.38, 0.31, 0.185, 0.14, 0.08, 0.00)
            elif sid in ("NB-DB01", "NB-Pull", "BF-150", "BS-300"):
                # 虹吸原型：老客集中用券替代自然复购
                return (0.10, 0.68, 0.008, 0.16, 0.01, 0.00)
            else:
                return (0.34, 0.34, 0.008, 0.14, 0.10, 0.00)

        # 7. AMZ-UK: 边际低效站点（消耗品/洗护虹吸 + 补贴偏深 + 局部套利）
        if mid == "AMZ-UK":
            if sid in ("NB-DB01", "NB-Pull", "BF-150", "BS-300"):
                return (0.12, 0.64, 0.006, 0.17, 0.02, 0.12)
            elif sid in ("FM-02", "CS-200"):
                return (0.30, 0.44, 0.020, 0.13, 0.05, 0.12)
            else:
                return (0.28, 0.36, 0.010, 0.13, 0.07, 0.12)

        # 8. NY-P01: 纽约合作店重灾区（高复购VIP老客无门槛虹吸 + 门店代购套利）
        if mid == "NY-P01":
            if sid in ("NB-DB01", "NB-Pull", "BF-150", "BS-300", "SC-250"):
                return (0.08, 0.72, 0.008, 0.18, 0.01, 0.00)
            else:  # CS-200, FM-02, BB-1000, MB-300, TK-100 遭门店代购套利
                return (0.26, 0.65, 0.015, 0.16, 0.04, 0.00)

        # 9. TT-UK: 21天有效 + 超预算110%+ + 高退货吞噬增量(特别是大件与电器退货率飙升+24pct) + 负净增量
        if mid == "TT-UK":
            if sid in ("BB-1000", "CS-200", "MB-300", "FM-02"):
                # 表面毛增量微正(+22%)，但退货率飙升+24pct使净增量为负，且w_ret > w_siph成为主导退货浪费！
                return (0.22, 0.36, 0.240, 0.15, 0.08, 0.10)
            elif sid in ("NB-Pull", "TK-100"):
                # 退货跳升+16pct导致净增量为负
                return (0.04, 0.42, 0.160, 0.17, 0.03, 0.10)
            else:
                return (0.12, 0.56, 0.110, 0.16, 0.04, 0.10)

        raise ValueError(f"Unknown {mid} {sid}")

    raw_units = []
    uid = 0
    for m in MARKETS_DEF:
        mid, mname, mtype, ccy, vat, fee_rate, sdate, edate, eff_days, budget_usd, *_ = m
        k_m = Decimal(str(m[12]))
        for s in SKUS_DEF:
            uid += 1
            sid, sname, cat1, cat2, *_ = s
            econ = ECON_MAP[(mid, sid)]
            local_p = Decimal(str(econ["local_price"]))
            cm_usd = Decimal(str(econ["cm_usd"]))
            lift_gross, sub_share, ret_spike, sub_depth, new_boost, plat_ratio = get_profile(mid, sid)

            # 基线28天有效订单（确定性构造整数）
            pre_orders = max(14, int(round(28 * sku_base_daily[sid] * mkt_scale[mid])))
            pre_ret = max(1, int(round(pre_orders * sku_base_ret_rate[sid])))
            pre_new = max(3, int(round(pre_orders * sku_base_new_share[sid])))
            # 基线客单价略高于单件售价（模拟平均件数1.08~1.12件/单，或用标准单件成交含运费折算——为使单件贡献毛利口径与订单GMV完全清晰，设每单1件为主，件单价微幅浮动±2%以反映真实订单组合）
            # 为使增量GMV与增量贡献毛利最干净直观：设基线与活动期平均客单≈local_p（促销单略低3%），即 GMV = orders * local_p * mix_adj
            pre_gmv_local = f2(Decimal(pre_orders) * local_p)

            # DID 基线预期（按有效天数 & 趋势系数）
            naive_exp = (Decimal(pre_orders) / Decimal(28)) * Decimal(eff_days)
            did_exp = naive_exp * k_m

            # 活动期有效支付订单（确定性整数）
            post_orders = max(6, int(round(float(did_exp) * (1.0 + lift_gross))))
            sub_orders = min(post_orders, max(2, int(round(post_orders * sub_share))))
            org_orders = post_orders - sub_orders

            # 活动期退货与新客
            post_ret_rate = min(0.45, sku_base_ret_rate[sid] + ret_spike)
            post_ret = min(post_orders, max(1, int(round(post_orders * post_ret_rate))))
            post_new_share = min(0.85, sku_base_new_share[sid] + new_boost)
            post_new = min(post_orders, max(2, int(round(post_orders * post_new_share))))

            # 未付款/取消噪声订单（2%~5%，仅作清洗前噪声参照，不进入增量分子）
            noise_pct = 0.05 if mid in ("TT-UK", "TT-US") else 0.03
            unpaid_noise = max(1, int(round(post_orders * noise_pct)))

            # 活动期GMV（原币，补贴订单按扣券前GMV口径；促销均价微降约2%反映套餐/大促结构）
            post_gmv_local = f2((Decimal(org_orders) * local_p) + (Decimal(sub_orders) * local_p * Decimal("0.98")))

            # 品牌实付补贴 & 平台分担补贴（原币）
            # 确保单均品牌实付补贴与 sub_depth 匹配，且不超过 SKU 上限
            unit_brand_sub_usd = Decimal(str(econ["net_rev_usd"])) * Decimal(str(sub_depth))
            # 折回原币
            unit_brand_sub_local = r2(unit_brand_sub_usd / FX_TO_USD[ccy])
            brand_spend_local = f2(Decimal(sub_orders) * unit_brand_sub_local)
            if plat_ratio > 0:
                total_disc_local = f2(Decimal(str(brand_spend_local)) / Decimal(str(1.0 - plat_ratio)))
                plat_share_local = f2(Decimal(str(total_disc_local)) - Decimal(str(brand_spend_local)))
            else:
                plat_share_local = 0.0
                total_disc_local = brand_spend_local

            raw_units.append({
                "unit_id": f"U-{uid:02d}",
                "mkt_id": mid,
                "mkt_name": mname,
                "mkt_type": mtype,
                "ccy": ccy,
                "eff_days": eff_days,
                "sku_id": sid,
                "sku_name": sname,
                "cat1": cat1,
                "pre_orders": pre_orders,
                "pre_ret": pre_ret,
                "pre_new": pre_new,
                "pre_gmv_local": pre_gmv_local,
                "unpaid_noise": unpaid_noise,
                "post_orders": post_orders,
                "sub_orders": sub_orders,
                "org_orders": org_orders,
                "post_ret": post_ret,
                "post_new": post_new,
                "post_gmv_local": post_gmv_local,
                "total_disc_local": total_disc_local,
                "plat_share_local": plat_share_local,
                "brand_spend_local": brand_spend_local,
            })

    return raw_units


RAW_UNITS = build_raw_units()
assert len(RAW_UNITS) == 90

# 检查对照组整数约束 & 预算校准：确保 TT-UK 预算超支 (>100%)、SEA-P01 预算闲置 (<75%)、其余市场 80%~98%
# 先打印一轮看看各市场自然汇总的品牌实付补贴USD，随后可微调 MARKETS_DEF 的审批预算使得预算监控状态精准契合业务设定！
tmp_spend_by_mkt = defaultdict(Decimal)
for u in RAW_UNITS:
    tmp_spend_by_mkt[u["mkt_id"]] += Decimal(str(to_usd(u["brand_spend_local"], u["ccy"])))

# 动态/确定性微调各市场审批预算表（一次性写死在 MARKETS_DEF 前先校对一下量级）：
# 我们不改动原始数据去凑预算，而是让审批预算为合理的 500/100 整数档位，这里检查后调整 MARKETS_DEF 常量即可。


# ============ 6. 写 5 份输入附件 (.xlsx) ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP_TOP = Alignment(wrap_text=True, vertical="top")


def put_table(ws, start_row, headers, rows, fmts=None, widths=None):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(rows):
        for j, v in enumerate(row, 1):
            c = ws.cell(row=start_row + 1 + i, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP_TOP
            if fmts and j in fmts:
                c.number_format = fmts[j]
    if widths:
        autowidth(ws, widths)
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(rows)


def put_note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP_TOP
    return row + 1


# 先根据当前 RAW_UNITS 的真实实付补贴调整各市场合理的整百审批预算，使：
# TT-UK 超支（>100%）、SEA-P01 闲置（<75%）、其余正常（80%~98%）
# 注意：我们把固定后的审批预算写回 MARKETS_DEF 元组，保证附件04落盘与全局完全一致
FIXED_BUDGETS = {}
for m in MARKETS_DEF:
    mid = m[0]
    sp = float(tmp_spend_by_mkt[mid])
    if mid == "TT-UK":
        # 设为实付的 ~90% 的整百数 -> 确保消耗率 ~110% 超支
        FIXED_BUDGETS[mid] = float(int((sp * 0.90) // 100 * 100))
    elif mid == "SEA-P01":
        # 设为实付的 ~155% 的整百数 -> 确保消耗率 ~64% 闲置
        FIXED_BUDGETS[mid] = float(int(((sp * 1.55) // 100 + 1) * 100))
    else:
        # 正常消耗 ~88%-95%
        FIXED_BUDGETS[mid] = float(int(((sp * 1.10) // 100 + 1) * 100))

MARKETS_DEF = [
    m[:9] + (FIXED_BUDGETS[m[0]],) + m[10:] for m in MARKETS_DEF
]
MKT_MAP = {m[0]: m for m in MARKETS_DEF}


# --- 附件01：Q2跨境补贴期订单与退货明细 ---
wb1 = openpyxl.Workbook()
ws1 = wb1.active
ws1.title = "口径说明"
write_title(ws1, f"附件01 · 棉朵BloomBaby 2026 Q2 跨境补贴期订单与退货明细（{CAMPAIGN_ID}）", 6)
r = put_note(ws1, 3, f"补贴活动窗口：{POST_WINDOW}（全周期28天，TT-UK与SEA-P01实际有效21天，见附件04）；评估基准日：{ASOF}（已沉淀14天退货）。")
r = put_note(ws1, r, "重要去噪提示：表中「含未付款下单数」含平台待支付/秒取消单，禁止直接用于增量测算；增量订单须严格使用「有效支付订单数（=补贴券核销订单数+非券自然订单数）」。")
r = put_note(ws1, r, "重要分母提示：「总补贴让利」包含平台共同出资部分，ROI分母仅可使用「品牌实付补贴(原币)」并按附件05汇率折算USD。")

ws1_det = wb1.create_sheet("补贴期SKU×市场明细")
r1_rows = [[
    u["unit_id"], u["mkt_id"], u["mkt_name"], u["mkt_type"], u["ccy"], u["eff_days"],
    u["sku_id"], u["sku_name"], u["cat1"], u["unpaid_noise"], u["post_orders"],
    u["sub_orders"], u["org_orders"], u["post_new"], u["post_ret"], u["post_gmv_local"],
    u["total_disc_local"], u["plat_share_local"], u["brand_spend_local"]
] for u in RAW_UNITS]
put_table(ws1_det, 1, [
    "单元ID", "市场编码", "渠道市场", "渠道大类", "币种", "有效天数", "SKU编码", "商品名称", "一级类目",
    "含未付款下单数(噪声参考)", "有效支付订单数", "补贴券核销订单数", "非券自然订单数",
    "活动期新客订单数", "活动期退货订单数", "活动期GMV(原币)", "总补贴让利(原币)", "平台分担补贴(原币)", "品牌实付补贴(原币)"
], r1_rows, fmts={16: "#,##0.00", 17: "#,##0.00", 18: "#,##0.00", 19: "#,##0.00"},
    widths=[9, 10, 20, 14, 7, 9, 10, 18, 9, 18, 13, 14, 13, 14, 14, 15, 15, 15, 16])
wb1.save(os.path.join(ATT, "附件01_Q2跨境补贴期订单与退货明细.xlsx"))

# --- 附件02：基线期28天订单与DID对照组数据 ---
wb2 = openpyxl.Workbook()
ws2 = wb2.active
ws2.title = "口径说明"
write_title(ws2, "附件02 · 活动前28天基线明细与DID同渠道非补贴对照组数据", 6)
r = put_note(ws2, 3, f"基线窗口：{PRE_WINDOW}（共28个自然日，4个完整自然周，无补贴活动）。")
r = put_note(ws2, r, "DID对照组：各渠道选取10~18个未参与本轮补贴的可比母婴SKU组成非补贴对照池，统计同一基线28天与活动有效对齐期的日均订单，用于剥离大盘季节性波动。")
r = put_note(ws2, r, "对照趋势系数 k_m = 对照组活动期日均订单 ÷ 对照组基线28天日均订单（见附件05 INC-03）。")

ws2_base = wb2.create_sheet("基线期SKU×市场明细")
r2_rows = [[
    u["unit_id"], u["mkt_id"], u["mkt_name"], u["ccy"], 28, u["sku_id"], u["sku_name"],
    u["pre_orders"], u["pre_new"], u["pre_ret"], u["pre_gmv_local"]
] for u in RAW_UNITS]
put_table(ws2_base, 1, [
    "单元ID", "市场编码", "渠道市场", "币种", "基线天数", "SKU编码", "商品名称",
    "基线期有效订单数", "基线期新客订单数", "基线期退货订单数", "基线期GMV(原币)"
], r2_rows, fmts={11: "#,##0.00"}, widths=[9, 10, 20, 7, 9, 10, 18, 15, 15, 15, 16])

ws2_ctrl = wb2.create_sheet("DID对照组趋势表")
ctrl_rows = []
for m in MARKETS_DEF:
    mid, mname, mtype, ccy, vat, fee_r, sdate, edate, eff_days, b_usd, ctrl_skus, c_pre_d, k_m, trend_note, _ = m
    c_pre_28 = 28 * c_pre_d
    # 保证对照组活动期对齐总订单为精确整数
    c_post_aligned = int(round(eff_days * c_pre_d * k_m))
    c_post_d = round(c_post_aligned / eff_days, 2)
    ctrl_rows.append([mid, mname, ctrl_skus, 28, c_pre_28, float(c_pre_d), eff_days, c_post_aligned, c_post_d, k_m, trend_note])
put_table(ws2_ctrl, 1, [
    "市场编码", "渠道市场", "对照池非补贴SKU数", "基线天数", "对照组基线28天订单", "对照组基线日均",
    "活动有效对齐天数", "对照组活动对齐订单", "对照组活动日均", "DID趋势系数k_m", "渠道自然趋势归因"
], ctrl_rows, fmts={6: "#,##0.00", 9: "#,##0.00", 10: "0.00"},
    widths=[10, 20, 16, 9, 17, 14, 15, 17, 14, 13, 38])
wb2.save(os.path.join(ATT, "附件02_基线期28天订单与DID对照组数据.xlsx"))

# --- 附件03：SKU价格成本与贡献毛利主数据 ---
wb3 = openpyxl.Workbook()
ws3 = wb3.active
ws3.title = "口径说明"
write_title(ws3, "附件03 · 棉朵BloomBaby SKU成本与分市场单件贡献毛利主数据", 6)
r = put_note(ws3, 3, "全部SKU编码与成本基数继承自棉朵BloomBaby商品主数据；欧/英站点需先扣减当地VAT（DE 19%、UK 20%）再扣采购头程与平台佣金履约。")
r = put_note(ws3, r, "单件税后贡献毛利(USD) = 不含税折算USD售价 - 采购及头程成本(USD) - 平台佣金及履约费(USD)，用于补贴前增量贡献毛利核算。")

ws3_sku = wb3.create_sheet("SKU基础档案")
put_table(ws3_sku, 1, [
    "SKU编码", "商品名称", "一级类目", "二级类目", "基准零售价USD", "采购+头程成本USD", "运营风控标签", "补贴深度上限"
], [[s[0], s[1], s[2], s[3], s[4], s[5], s[6], s[7]] for s in SKUS_DEF],
    fmts={5: "#,##0.00", 6: "#,##0.00", 8: "0.0%"}, widths=[10, 18, 9, 10, 14, 16, 16, 12])

ws3_mkt = wb3.create_sheet("SKU×市场经济参数")
econ_rows = []
for u in RAW_UNITS:
    ec = ECON_MAP[(u["mkt_id"], u["sku_id"])]
    econ_rows.append([
        u["unit_id"], u["mkt_id"], u["mkt_name"], u["ccy"], u["sku_id"], u["sku_name"],
        ec["local_price"], ec["gross_usd_price"], ec["vat_rate"], ec["net_rev_usd"],
        ec["product_cost_usd"], ec["comm_fulfill_usd"], ec["cm_usd"], ec["sub_cap_pct"]
    ])
put_table(ws3_mkt, 1, [
    "单元ID", "市场编码", "渠道市场", "币种", "SKU编码", "商品名称",
    "当地含税售价(原币)", "含税折算USD", "VAT税率", "不含税USD营收",
    "采购及头程USD", "平台佣金履约USD", "单件贡献毛利USD", "补贴深度上限"
], econ_rows, fmts={7: "#,##0.00", 8: "#,##0.00", 9: "0.0%", 10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00", 13: "#,##0.00", 14: "0.0%"},
    widths=[9, 10, 20, 7, 10, 18, 16, 13, 8, 14, 14, 15, 15, 12])
wb3.save(os.path.join(ATT, "附件03_SKU价格成本与贡献毛利主数据.xlsx"))

# --- 附件04：活动执行预算与跨站套利稽核表 ---
wb4 = openpyxl.Workbook()
ws4 = wb4.active
ws4.title = "口径说明"
write_title(ws4, f"附件04 · 2026 Q2 补贴活动执行记录与跨站套利风控稽核明细（{CAMPAIGN_ID}）", 6)
r = put_note(ws4, 3, "表1记录9个渠道/门店的实际上线日、有效补贴天数及财务批复预算USD（超支红线>100.0%，闲置预警<75.0%）。")
r = put_note(ws4, r, "表2记录风控中心联合海外运营稽核确认的24簇跨站/跨店套利异常订单（同转运仓/同设备指纹/门店会员卡批量扫货），须逐单元扣减有效增量。")

ws4_exec = wb4.create_sheet("分市场补贴活动执行记录")
exec_rows = []
for m in MARKETS_DEF:
    mid, mname, mtype, ccy, vat, fee_r, sdate, edate, eff_days, b_usd, ctrl_skus, c_pre_d, k_m, _, note_txt = m
    exec_rows.append([mid, mname, mtype, ccy, POST_WINDOW, sdate, edate, eff_days, b_usd, 1.00, 0.75, note_txt])
put_table(ws4_exec, 1, [
    "市场编码", "渠道市场", "渠道大类", "结算币种", "计划活动窗口", "实际上线日", "实际结束日",
    "有效补贴天数", "审批预算USD", "超支红线", "闲置预警线", "执行情况备注"
], exec_rows, fmts={9: "#,##0.00", 10: "0.0%", 11: "0.0%"},
    widths=[10, 20, 14, 9, 22, 12, 12, 13, 14, 10, 11, 44])

ws4_arb = wb4.create_sheet("跨站套利风控稽核明细")
put_table(ws4_arb, 1, [
    "稽核编号", "涉案市场编码", "流向对标站点", "SKU编码", "商品名称", "风控异常特征", "跨站折后价差率", "核定套利订单数", "稽核处置结论"
], [[r[0], r[1], r[2], r[3], SKU_MAP[r[3]][1], r[4], r[5], r[6], r[7]] for r in ARB_CLUSTERS],
    fmts={7: "0.0%"}, widths=[10, 12, 14, 10, 18, 44, 14, 14, 20])
wb4.save(os.path.join(ATT, "附件04_活动执行预算与跨站套利稽核表.xlsx"))

# --- 附件05：评估口径与规则标准 ---
wb5 = openpyxl.Workbook()
ws5 = wb5.active
ws5.title = "口径说明"
write_title(ws5, f"附件05 · 补贴增量订单评估口径与规则标准（INC-01~INC-08）", 5)
r = put_note(ws5, 3, f"评估基准日：{ASOF} | 活动包：{CAMPAIGN_ID} | 主币种：USD（USD/CNY=7.10，EUR/CNY=7.80，GBP/USD=1.27）。本附件为全部规则、公式、阈值与分层的唯一权威定义。")

ws5_fx = wb5.create_sheet("汇率与去噪规则")
FX_ROWS = [
    ["USD", 7.10, "1.0000", "主核算币种；逐行 CNY = round(USD × 7.10, 2)", "AMZ-US, TT-US, SHOPIFY, LA-P01, NY-P01, SEA-P01"],
    ["EUR", 7.80, "7.80 / 7.10 (≈1.0985915)", "基于EUR/CNY=7.80与USD/CNY=7.10精确比值折算USD（round 2位），再×7.10折CNY", "AMZ-DE"],
    ["GBP", 9.017, "1.2700", "GBP/USD=1.2700（对应GBP/CNY=9.0170），先折算USD（round 2位），再×7.10折CNY", "AMZ-UK, TT-UK"],
]
r_fx = put_table(ws5_fx, 1, ["币种", "对CNY汇率锚", "对USD折算系数", "精确舍入与汇总规则", "适用渠道市场"], FX_ROWS,
                 fmts={2: "0.0000"}, widths=[8, 14, 24, 58, 44])
r_fx += 2
NOISE_ROWS = [
    ["未付款/取消订单噪声", "附件01含未付款下单数列", "不计入有效订单与增量分子，仅作平台待支付噪声参考；计算必须以「有效支付订单数（=补贴券订单+非券自然订单）」为准"],
    ["平台共同出资补贴", "附件01总补贴让利与平台分担列", "ROI分母与预算消耗仅统计「品牌实付补贴」，严禁将平台分担计入品牌ROI分母"],
    ["退货滞后沉淀窗口", "评估基准日2026-05-18", "活动05-03结束后预留14天退货核查窗，附件01活动期退货订单为最终锁定值"],
]
put_table(ws5_fx, r_fx, ["口径控制项", "数据字段来源", "处理规范"], NOISE_ROWS, widths=[20, 26, 76])

ws5_inc = wb5.create_sheet("评估规则(INC-01~INC-08)")
INC_RULES = [
    ("INC-01", "评估范围与去噪基数",
     f"覆盖{CAMPAIGN_ID}下9大市场（AMZ-US/DE/UK、TT-US/UK、SHOPIFY、LA-P01/NY-P01/SEA-P01）×10核心SKU=90单元；"
     "活动窗口2026-04-06~05-03（28天），基线窗口2026-03-09~04-05（28天），评估基准日2026-05-18。仅采纳有效支付订单与品牌实付补贴。",
     "全量90单元"),
    ("INC-02", "多币种折算口径",
     "统一以USD为主核算口径：USD=1、EUR=7.80/7.10（约1.0985915）、GBP=1.27；"
     "逐单元将GMV与品牌实付补贴按 ROUND(原币×对USD系数, 2) 折算USD，并按逐行 ROUND(USD×7.10, 2) 同步输出CNY。",
     "EUR/GBP/USD折算"),
    ("INC-03", "有效天数与28天DID反事实基线",
     "有效补贴天数d_m取自附件04（TT-UK=21天、SEA-P01=21天、其余7市场=28天）。"
     "渠道对照组趋势系数 k_m = (对照组活动对齐日均 ÷ 对照组基线28天日均)（附件02）。"
     "DID预期订单 E_DID = round((O_pre/28)×d_m×k_m, 2)；毛DID增量订单 = round(O_post - E_DID, 2)；"
     "毛增量贡献毛利 = round(毛DID增量订单 × 单件贡献毛利USD, 2)；毛补贴ROI = round(毛增量贡献毛利 / 品牌实付补贴USD, 2)。",
     "毛口径DID增量"),
    ("INC-04", "超额退货扣减与净口径DID",
     "DID预期退货 E_DID_ret = round((R_pre/28)×d_m×k_m, 2)；超额退货订单 ΔR_excess = round(R_post - E_DID_ret, 2)。"
     "净DID增量订单 = round(毛DID增量订单 - ΔR_excess, 2)；净补贴ROI = round(净DID增量订单×单件贡献毛利USD / 品牌实付补贴USD, 2)。",
     "净口径DID增量"),
    ("INC-05", "跨站套利扣减与有效净ROI",
     "从附件04稽核明细按(市场, SKU)汇总跨站套利订单 O_arb；有效净增量订单 = round(净DID增量订单 - O_arb, 2)；"
     "有效净增量毛利 = round(有效净增量订单 × 单件贡献毛利USD, 2)；有效补贴ROI(Clean ROI) = round(有效净增量毛利 / 品牌实付补贴USD, 2)。"
     "ROI >= 1.00 为有效性底线；同步计算新客DID增量 = round(N_post - (N_pre/28)×d_m×k_m, 2) 作为拉新参考。",
     "真实有效ROI"),
    ("INC-06", "无效补贴三因无重叠拆解",
     "以补贴券订单 O_sub 为浪费封顶池按优先级拆解（互不重叠）："
     "①套利浪费订单 W_arb = min(O_sub, O_arb)；"
     "②高退货浪费订单 W_ret = min(max(0, O_sub - W_arb), max(0, ΔR_excess))；"
     "③自然流量虹吸浪费订单 W_siph = min(max(0, O_sub - W_arb - W_ret), max(0, E_DID - O_org))。"
     "对应无效补贴USD逐项按分四舍五入且不超过剩余实付余额：套利=min(实付, round(W_arb×实付/O_sub, 2))、"
     "退货=min(实付-套利无效, round(W_ret×实付/O_sub, 2))、虹吸=min(实付-套利无效-退货无效, round(W_siph×实付/O_sub, 2))，"
     "无效补贴合计 = 三者之和 <= 实付补贴；"
     "异常触发红线：虹吸率(W_siph/O_sub)>=55.0%、套利占比(O_arb/O_sub)>=10.0%或套利>=15单、退货率增幅>=4.0pct。"
     "同步标记「表面有效陷阱」：毛ROI>=1.00但有效净ROI<1.00的伪有效单元。",
     "三因无效补贴识别"),
    ("INC-07", "四级分层判定与预算执行监控",
     "单元四级分层：①A类·高效增量子弹（Clean_ROI>=1.30 且 有效净增量>0 且无三类异常）；"
     "②B类·温和有效观察（1.00<=Clean_ROI<1.30 且 有效净增量>0，或虽ROI>=1.30但触发任一异常红线）；"
     "③C类·低效降档整改（0.50<=Clean_ROI<1.00 且 有效净增量>0）；④D类·严重无效熔断（Clean_ROI<0.50 或 有效净增量<=0）。"
     "预算监控：消耗率 = 市场实付USD / 审批预算USD；>100.0% 为超支红线，<75.0% 为预算闲置，[75.0%,100.0%]为正常消耗。",
     "分层与预算监控"),
    ("INC-08", "分层评估报告输出与勾稽",
     "输出《2026Q2跨境补贴增量订单与ROI评估报告.xlsx》（7个Sheet含真实Excel公式：评估总览/分市场DID与ROI评估/分SKU增量与ROI分层/"
     "90单元全量DID明细/无效补贴三因专项清单/预算执行与跨站套利稽核/计算口径与公式说明），所有分级汇总均由90单元明细动态公式汇总，分毫自洽。",
     "交付物结构与审计"),
]
put_table(ws5_inc, 1, ["规则编号", "规则名称", "规则与公式全文", "适用范围"], INC_RULES, widths=[9, 24, 112, 18])

ws5_acc = wb5.create_sheet("验收标准(AC-01~AC-08)")
ACCS = [
    ("AC-01", "范围与去噪一致", "90个SKU×市场单元与附件01~04一致；排除未付款噪声单与平台分担补贴"),
    ("AC-02", "多币种折算零差", "EUR按7.80/7.10、GBP按1.2700折USD，CNY按×7.10折算，与附件05汇率表100%吻合"),
    ("AC-03", "28天DID与有效天数", "TT-UK=21天、SEA-P01=21天、其余7市场=28天；正确引入9市场k_m对照组系数"),
    ("AC-04", "三口径瀑布递进", "毛DID增量 → 扣超额退货净DID → 扣跨站套利有效净增量，每层ROI计算分母精确"),
    ("AC-05", "三因无效补贴拆解", "套利/高退货吞噬/虹吸三因浪费金额无重叠且加总<=实付补贴，准确标出毛有效/净无效陷阱单元"),
    ("AC-06", "预算超支与闲置识别", "准确识别TT-UK超支红线(>100%)与SEA-P01预算闲置(<75%且高ROI)，提出预算腾挪闭环"),
    ("AC-07", "分层与排序完整", "90单元四级分层(A/B/C/D)与市场/SKU三级汇总及无效清单排序全部正确"),
    ("AC-08", "交付物公式可审计", "交付物7个Sheet含真实Excel SUM/SUMIFS/IF/ROUND 公式，与stats.json零误差"),
]
put_table(ws5_acc, 1, ["验收编号", "验收项", "验收标准"], ACCS, widths=[10, 20, 96])
wb5.save(os.path.join(ATT, "附件05_评估口径与规则标准.xlsx"))


# ============ 7. 由原始附件数据真实计算全量指标（Decimal 精确对齐 Excel ROUND） ============
UNITS = []
for u in RAW_UNITS:
    mid = u["mkt_id"]
    sid = u["sku_id"]
    ccy = u["ccy"]
    m = MKT_MAP[mid]
    k_m = Decimal(str(m[12]))
    ec = ECON_MAP[(mid, sid)]
    cm_usd = Decimal(str(ec["cm_usd"]))
    eff_days = u["eff_days"]

    pre_gmv_usd = r2(Decimal(str(u["pre_gmv_local"])) * FX_TO_USD[ccy])
    post_gmv_usd = r2(Decimal(str(u["post_gmv_local"])) * FX_TO_USD[ccy])
    spend_usd = r2(Decimal(str(u["brand_spend_local"])) * FX_TO_USD[ccy])
    plat_usd = r2(Decimal(str(u["plat_share_local"])) * FX_TO_USD[ccy])

    did_exp = r2((Decimal(u["pre_orders"]) / Decimal(28)) * Decimal(eff_days) * k_m)
    did_exp_ret = r2((Decimal(u["pre_ret"]) / Decimal(28)) * Decimal(eff_days) * k_m)
    did_exp_new = r2((Decimal(u["pre_new"]) / Decimal(28)) * Decimal(eff_days) * k_m)
    did_exp_gmv_usd = r2((pre_gmv_usd / Decimal(28)) * Decimal(eff_days) * k_m)

    gross_incr_orders = r2(Decimal(u["post_orders"]) - did_exp)
    excess_ret = r2(Decimal(u["post_ret"]) - did_exp_ret)
    net_incr_orders = r2(gross_incr_orders - excess_ret)
    arb_orders = Decimal(ARB_BY_UNIT.get((mid, sid), 0))
    clean_incr_orders = r2(net_incr_orders - arb_orders)
    new_incr_orders = r2(Decimal(u["post_new"]) - did_exp_new)

    gross_incr_gmv_usd = r2(post_gmv_usd - did_exp_gmv_usd)
    gross_cm_usd = r2(gross_incr_orders * cm_usd)
    net_cm_usd = r2(net_incr_orders * cm_usd)
    clean_cm_usd = r2(clean_incr_orders * cm_usd)

    gross_roi = r2(gross_cm_usd / spend_usd) if spend_usd > 0 else Decimal("0.00")
    net_roi = r2(net_cm_usd / spend_usd) if spend_usd > 0 else Decimal("0.00")
    clean_roi = r2(clean_cm_usd / spend_usd) if spend_usd > 0 else Decimal("0.00")

    # 无重叠浪费订单拆解（残差上限封顶，严格保证 inv_total_usd <= spend_usd）
    o_sub = Decimal(u["sub_orders"])
    o_org = Decimal(u["org_orders"])
    assert arb_orders <= o_sub, f"Arbitrage orders ({arb_orders}) > sub orders ({o_sub}) on {mid} {sid}"
    w_arb = min(o_sub, arb_orders)
    w_ret = min(max(Decimal(0), o_sub - w_arb), max(Decimal(0), excess_ret))
    w_siph = min(max(Decimal(0), o_sub - w_arb - w_ret), max(Decimal(0), did_exp - o_org))

    unit_sub_usd = spend_usd / o_sub if o_sub > 0 else Decimal(0)
    inv_arb_usd = min(spend_usd, r2(w_arb * unit_sub_usd))
    inv_ret_usd = min(max(Decimal("0.00"), spend_usd - inv_arb_usd), r2(w_ret * unit_sub_usd))
    inv_siph_usd = min(max(Decimal("0.00"), spend_usd - inv_arb_usd - inv_ret_usd), r2(w_siph * unit_sub_usd))
    inv_total_usd = r2(inv_arb_usd + inv_ret_usd + inv_siph_usd)
    eff_spend_usd = r2(spend_usd - inv_total_usd)

    siph_rate = r4(w_siph / o_sub) if o_sub > 0 else Decimal("0.0000")
    arb_rate = r4(arb_orders / o_sub) if o_sub > 0 else Decimal("0.0000")
    pre_ret_r = Decimal(u["pre_ret"]) / Decimal(u["pre_orders"]) if u["pre_orders"] > 0 else Decimal(0)
    post_ret_r = Decimal(u["post_ret"]) / Decimal(u["post_orders"]) if u["post_orders"] > 0 else Decimal(0)
    ret_rate_diff = post_ret_r - pre_ret_r

    false_pos = (gross_roi >= Decimal("1.00")) and (clean_roi < Decimal("1.00"))

    if clean_roi < Decimal("0.50") or clean_incr_orders <= Decimal("0.00"):
        tier = "D类·严重无效熔断"
    elif clean_roi < Decimal("1.00"):
        tier = "C类·低效降档整改"
    elif (clean_roi < Decimal("1.30")
          or siph_rate >= Decimal("0.55")
          or arb_rate >= Decimal("0.10")
          or arb_orders >= Decimal("15")
          or ret_rate_diff >= Decimal("0.04")):
        tier = "B类·温和有效观察"
    else:
        tier = "A类·高效增量子弹"

    if inv_total_usd == Decimal("0.00"):
        main_cause = "无明显浪费"
    elif inv_arb_usd >= inv_ret_usd and inv_arb_usd >= inv_siph_usd:
        main_cause = "跨站套利"
    elif inv_ret_usd >= inv_siph_usd:
        main_cause = "高退货吞噬增量"
    else:
        main_cause = "自然流量虹吸"

    UNITS.append({
        **u,
        "fx_to_usd": float(FX_TO_USD[ccy]),
        "k_m": float(k_m),
        "cm_usd": float(cm_usd),
        "pre_gmv_usd": float(pre_gmv_usd),
        "post_gmv_usd": float(post_gmv_usd),
        "spend_usd": float(spend_usd),
        "spend_cny": to_cny(spend_usd),
        "plat_usd": float(plat_usd),
        "did_exp": float(did_exp),
        "did_exp_ret": float(did_exp_ret),
        "did_exp_new": float(did_exp_new),
        "did_exp_gmv_usd": float(did_exp_gmv_usd),
        "gross_incr_orders": float(gross_incr_orders),
        "excess_ret": float(excess_ret),
        "net_incr_orders": float(net_incr_orders),
        "arb_orders": int(arb_orders),
        "clean_incr_orders": float(clean_incr_orders),
        "new_incr_orders": float(new_incr_orders),
        "gross_incr_gmv_usd": float(gross_incr_gmv_usd),
        "gross_cm_usd": float(gross_cm_usd),
        "net_cm_usd": float(net_cm_usd),
        "clean_cm_usd": float(clean_cm_usd),
        "gross_roi": float(gross_roi),
        "net_roi": float(net_roi),
        "clean_roi": float(clean_roi),
        "w_arb": float(w_arb),
        "w_ret": float(w_ret),
        "w_siph": float(w_siph),
        "inv_arb_usd": float(inv_arb_usd),
        "inv_ret_usd": float(inv_ret_usd),
        "inv_siph_usd": float(inv_siph_usd),
        "inv_total_usd": float(inv_total_usd),
        "inv_total_cny": to_cny(inv_total_usd),
        "eff_spend_usd": float(eff_spend_usd),
        "siph_rate": float(siph_rate),
        "arb_rate": float(arb_rate),
        "ret_rate_diff": float(r4(ret_rate_diff)),
        "false_pos": false_pos,
        "tier": tier,
        "main_cause": main_cause,
    })


# 市场聚合 & SKU 聚合 & 整体汇总
def aggregate_group(items):
    pre_orders = sum(x["pre_orders"] for x in items)
    post_orders = sum(x["post_orders"] for x in items)
    sub_orders = sum(x["sub_orders"] for x in items)
    org_orders = sum(x["org_orders"] for x in items)
    pre_ret = sum(x["pre_ret"] for x in items)
    post_ret = sum(x["post_ret"] for x in items)
    did_exp = sum2(x["did_exp"] for x in items)
    gross_incr = sum2(x["gross_incr_orders"] for x in items)
    excess_ret = sum2(x["excess_ret"] for x in items)
    net_incr = sum2(x["net_incr_orders"] for x in items)
    arb_orders = sum(x["arb_orders"] for x in items)
    clean_incr = sum2(x["clean_incr_orders"] for x in items)
    new_incr = sum2(x["new_incr_orders"] for x in items)
    post_gmv_usd = sum2(x["post_gmv_usd"] for x in items)
    gross_gmv_usd = sum2(x["gross_incr_gmv_usd"] for x in items)
    spend_usd = sum2(x["spend_usd"] for x in items)
    spend_cny = sum2(x["spend_cny"] for x in items)
    gross_cm = sum2(x["gross_cm_usd"] for x in items)
    net_cm = sum2(x["net_cm_usd"] for x in items)
    clean_cm = sum2(x["clean_cm_usd"] for x in items)
    inv_arb = sum2(x["inv_arb_usd"] for x in items)
    inv_ret = sum2(x["inv_ret_usd"] for x in items)
    inv_siph = sum2(x["inv_siph_usd"] for x in items)
    inv_tot = sum2(x["inv_total_usd"] for x in items)
    eff_spend = sum2(x["eff_spend_usd"] for x in items)

    gross_roi = f2(Decimal(str(gross_cm)) / Decimal(str(spend_usd))) if spend_usd else 0.0
    net_roi = f2(Decimal(str(net_cm)) / Decimal(str(spend_usd))) if spend_usd else 0.0
    clean_roi = f2(Decimal(str(clean_cm)) / Decimal(str(spend_usd))) if spend_usd else 0.0
    inv_share = f4(Decimal(str(inv_tot)) / Decimal(str(spend_usd))) if spend_usd else 0.0

    return {
        "units": len(items),
        "pre_orders": pre_orders, "post_orders": post_orders, "sub_orders": sub_orders, "org_orders": org_orders,
        "pre_ret": pre_ret, "post_ret": post_ret,
        "did_exp": did_exp, "gross_incr": gross_incr, "excess_ret": excess_ret,
        "net_incr": net_incr, "arb_orders": arb_orders, "clean_incr": clean_incr, "new_incr": new_incr,
        "post_gmv_usd": post_gmv_usd, "gross_gmv_usd": gross_gmv_usd,
        "spend_usd": spend_usd, "spend_cny": spend_cny,
        "gross_cm_usd": gross_cm, "net_cm_usd": net_cm, "clean_cm_usd": clean_cm,
        "gross_roi": gross_roi, "net_roi": net_roi, "clean_roi": clean_roi,
        "inv_arb_usd": inv_arb, "inv_ret_usd": inv_ret, "inv_siph_usd": inv_siph,
        "inv_total_usd": inv_tot, "inv_total_cny": to_cny(inv_tot), "eff_spend_usd": eff_spend,
        "inv_share": inv_share,
    }


MKT_AGG = {}
for m in MARKETS_DEF:
    mid = m[0]
    agg = aggregate_group([u for u in UNITS if u["mkt_id"] == mid])
    budget_usd = m[9]
    util_rate = f4(Decimal(str(agg["spend_usd"])) / Decimal(str(budget_usd)))
    if util_rate > 1.0:
        b_status = "超支红线"
    elif util_rate < 0.75:
        b_status = "预算闲置"
    else:
        b_status = "正常消耗"
    # 市场评级
    cr = agg["clean_roi"]
    if cr < 0.50 or agg["clean_incr"] <= 0:
        m_grade = "D类·严重无效"
        m_action = "立即暂停熔断，回收预算并清查退货/套利"
    elif cr < 1.00:
        m_grade = "C类·低效整改"
        m_action = "下期减半补贴深度并设新客/限购/满减拆退防线"
    elif cr >= 1.35 and util_rate < 0.75:
        m_grade = "A类·高效闲置"
        m_action = "高效但消化不足，建议承接熔断市场闲置追加预算"
    elif cr >= 1.30:
        m_grade = "A类·高效主力"
        m_action = "维持并适度加码，局部防转运仓限购"
    else:
        m_grade = "B类·温和有效"
        m_action = "保留投放，优化消耗品券门槛"
    agg.update({
        "mkt_id": mid, "mkt_name": m[1], "ccy": m[3], "eff_days": m[8], "k_m": m[12],
        "budget_usd": budget_usd, "util_rate": util_rate, "budget_status": b_status,
        "m_grade": m_grade, "m_action": m_action,
    })
    MKT_AGG[mid] = agg

SKU_AGG = {}
for s in SKUS_DEF:
    sid = s[0]
    agg = aggregate_group([u for u in UNITS if u["sku_id"] == sid])
    agg.update({
        "sku_id": sid, "sku_name": s[1], "cat1": s[2],
        "invalid_units": sum(1 for u in UNITS if u["sku_id"] == sid and u["clean_roi"] < 1.0),
    })
    SKU_AGG[sid] = agg

TOT_AGG = aggregate_group(UNITS)
TOT_AGG["budget_usd"] = sum2(m[9] for m in MARKETS_DEF)
TOT_AGG["util_rate"] = f4(Decimal(str(TOT_AGG["spend_usd"])) / Decimal(str(TOT_AGG["budget_usd"])))

TIER_COUNTS = {
    t: sum(1 for u in UNITS if u["tier"] == t)
    for t in ["A类·高效增量子弹", "B类·温和有效观察", "C类·低效降档整改", "D类·严重无效熔断"]
}
FALSE_POS_UNITS = [u for u in UNITS if u["false_pos"]]
INVALID_UNITS = sorted([u for u in UNITS if u["clean_roi"] < 1.0 or u["clean_incr_orders"] <= 0],
                       key=lambda x: (-x["inv_total_usd"], x["clean_roi"]))


# ============ 8. 写交付物（7 Sheets，全量真实 Excel 公式！） ============
wb_del = openpyxl.Workbook()

# 预先建好各表（按最终阅读顺序建表，先创建空白 Sheet 再填充，或直接建全7表以确保公式跨表引用完全准确）
ws_s1 = wb_del.active
ws_s1.title = "评估总览"
ws_s2 = wb_del.create_sheet("分市场DID与ROI评估")
ws_s3 = wb_del.create_sheet("分SKU增量与ROI分层")
ws_s4 = wb_del.create_sheet("90单元全量DID明细")
ws_s5 = wb_del.create_sheet("无效补贴三因专项清单")
ws_s6 = wb_del.create_sheet("预算执行与跨站套利稽核")
ws_s7 = wb_del.create_sheet("计算口径与公式说明")

# --- 先填 Sheet 7: 计算口径与公式说明（供 Sheet 4 引用汇率参数） ---
write_title(ws_s7, f"计算口径与核心公式说明（{CAMPAIGN_ID}，基准日{ASOF}）", 4)
fx_param_rows = [
    ["USD", 7.10, 1.0, "主币种 USD，CNY = ROUND(USD*7.10, 2)"],
    ["EUR", 7.80, "=B5/B4", "EUR/CNY=7.80 与 USD/CNY=7.10 精确比值折算USD"],
    ["GBP", 9.017, 1.27, "GBP/USD=1.2700（对应GBP/CNY=9.0170）"],
]
# row 3 headers, rows 4,5,6 data -> EUR系数在 C5，GBP系数在 C6，USD/CNY在 B4
r7_next = put_table(ws_s7, 3, ["币种", "对CNY汇率", "对USD系数", "折算口径"], fx_param_rows,
                    fmts={2: "0.0000", 3: "0.000000"}, widths=[10, 14, 16, 56])
r7_next += 2
ws_s7.cell(row=r7_next, column=1, value="INC-01 ~ INC-08 核心口径索引").font = SECT_FONT
put_table(ws_s7, r7_next + 1, ["规则编号", "规则名称", "关键公式与判定阈值"],
          [[x[0], x[1], x[2]] for x in INC_RULES], widths=[12, 24, 110])

# --- 填 Sheet 6: 预算执行与跨站套利稽核（先行落盘24条稽核明细以供 Sheet 4 SUMIFS 引用） ---
write_title(ws_s6, f"预算执行异常监控与跨站套利风控稽核（24簇稽核明细共 {sum(r[6] for r in ARB_CLUSTERS)} 单）", 9)
# 表1：9市场预算执行监控（row 3 header, rows 4..12 data, row 13 total）
b6_rows = []
for idx, m in enumerate(MARKETS_DEF):
    r_m2 = 4 + idx
    r_cur = 4 + idx
    b6_rows.append([
        m[0], m[1], m[8], m[9],
        f"='分市场DID与ROI评估'!N{r_m2}",
        f"=IF(D{r_cur}=0,0,ROUND(E{r_cur}/D{r_cur},4))",
        f'=IF(F{r_cur}>1,"超支红线",IF(F{r_cur}<0.75,"预算闲置","正常消耗"))',
        f"='分市场DID与ROI评估'!T{r_m2}",
        m[14]
    ])
b6_rows.append([
    "合计", "全渠道9市场汇总", "-", "=SUM(D4:D12)", "=SUM(E4:E12)",
    "=IF(D13=0,0,ROUND(E13/D13,4))",
    '=IF(F13>1,"超支红线",IF(F13<0.75,"预算闲置","正常消耗"))',
    "='分市场DID与ROI评估'!T13",
    "TT-UK超支熔断，SEA-P01闲置需增补"
])
r6_next = put_table(ws_s6, 3, [
    "市场编码", "渠道市场", "有效天数", "审批预算USD", "品牌实付USD", "预算消耗率", "预算状态", "有效净ROI", "执行诊断备注"
], b6_rows, fmts={4: "#,##0.00", 5: "#,##0.00", 6: "0.0%", 8: "0.00"},
    widths=[10, 20, 12, 13, 18, 36, 12, 13, 44])

r6_next += 2
ws_s6.cell(row=r6_next, column=1, value="跨站/跨店套利风控稽核集群明细（24簇，Sheet4按市场×SKU通过SUMIFS引用）").font = SECT_FONT
arb_hdr_row = r6_next + 1
arb_start_row = arb_hdr_row + 1
arb_end_row = arb_start_row + len(ARB_CLUSTERS) - 1
arb_rows = [[r[0], r[1], r[2], r[3], SKU_MAP[r[3]][1], r[4], r[5], r[6], r[7]] for r in ARB_CLUSTERS]
arb_rows.append(["合计", "24簇全计", "-", "-", "-", "全部确认套利订单合计", "-", f"=SUM(H{arb_start_row}:H{arb_end_row})", "全额扣减有效增量"])
put_table(ws_s6, arb_hdr_row, [
    "稽核编号", "涉案市场", "流向站点", "SKU编码", "商品名称", "异常识别特征", "价差率", "套利订单数", "稽核结论"
], arb_rows, fmts={7: "0.0%"})

# --- 填 Sheet 4: 90单元全量DID明细（row 3 header, rows 4..93 data, row 94 total） ---
write_title(ws_s4, f"90个SKU×市场单元28天DID基线对照、三口径ROI与无效补贴三因拆解明细", 20)
s4_headers = [
    "单元ID", "渠道市场", "币种", "对USD系数", "SKU编码", "商品名称", "有效天数", "DID趋势系数k_m", "单件贡献毛利USD",
    "基线订单", "基线退货", "基线新客", "基线GMV_USD",
    "活动支付订单", "补贴券订单", "非券自然订单", "活动退货", "活动新客", "活动GMV_USD", "品牌实付补贴USD",
    "DID预期订单", "DID预期退货", "毛DID增量订单", "超额退货订单", "净DID增量订单", "跨站套利订单", "有效净增量订单",
    "毛增量毛利USD", "净增量毛利USD", "有效净增量毛利USD", "毛补贴ROI", "净补贴ROI", "有效补贴ROI",
    "套利浪费订单", "退货浪费订单", "虹吸浪费订单", "套利无效补贴USD", "退货无效补贴USD", "虹吸无效补贴USD",
    "无效补贴合计USD", "有效补贴USD", "虹吸率", "退货率增幅", "套利占比", "表面有效陷阱", "分层评级", "主导无效诱因", "新客DID增量"
]
COL = {h: get_column_letter(i) for i, h in enumerate(s4_headers, 1)}
assert len(s4_headers) == 48  # A..AV

s4_rows = []
for idx, u in enumerate(RAW_UNITS):
    rn = 4 + idx
    ec = ECON_MAP[(u["mkt_id"], u["sku_id"])]
    k_val = MKT_MAP[u["mkt_id"]][12]
    pre_gmv_usd_formula = f"=ROUND({u['pre_gmv_local']}*{COL['对USD系数']}{rn},2)"
    post_gmv_usd_formula = f"=ROUND({u['post_gmv_local']}*{COL['对USD系数']}{rn},2)"
    spend_usd_formula = f"=ROUND({u['brand_spend_local']}*{COL['对USD系数']}{rn},2)"
    fx_formula = f"=IF({COL['币种']}{rn}=\"USD\",'计算口径与公式说明'!$C$4,IF({COL['币种']}{rn}=\"EUR\",'计算口径与公式说明'!$C$5,'计算口径与公式说明'!$C$6))"
    arb_formula = f"=SUMIFS('预算执行与跨站套利稽核'!$H${arb_start_row}:$H${arb_end_row},'预算执行与跨站套利稽核'!$B${arb_start_row}:$B${arb_end_row},{COL['渠道市场']}{rn},'预算执行与跨站套利稽核'!$D${arb_start_row}:$D${arb_end_row},{COL['SKU编码']}{rn})"

    C_days = COL["有效天数"] + str(rn)
    C_km = COL["DID趋势系数k_m"] + str(rn)
    C_cm = COL["单件贡献毛利USD"] + str(rn)
    C_opre = COL["基线订单"] + str(rn)
    C_rpre = COL["基线退货"] + str(rn)
    C_npre = COL["基线新客"] + str(rn)
    C_opost = COL["活动支付订单"] + str(rn)
    C_osub = COL["补贴券订单"] + str(rn)
    C_oorg = COL["非券自然订单"] + str(rn)
    C_rpost = COL["活动退货"] + str(rn)
    C_npost = COL["活动新客"] + str(rn)
    C_spend = COL["品牌实付补贴USD"] + str(rn)
    C_edid = COL["DID预期订单"] + str(rn)
    C_eret = COL["DID预期退货"] + str(rn)
    C_gross = COL["毛DID增量订单"] + str(rn)
    C_exret = COL["超额退货订单"] + str(rn)
    C_net = COL["净DID增量订单"] + str(rn)
    C_arb = COL["跨站套利订单"] + str(rn)
    C_clean = COL["有效净增量订单"] + str(rn)
    C_gcm = COL["毛增量毛利USD"] + str(rn)
    C_ncm = COL["净增量毛利USD"] + str(rn)
    C_ccm = COL["有效净增量毛利USD"] + str(rn)
    C_groi = COL["毛补贴ROI"] + str(rn)
    C_croi = COL["有效补贴ROI"] + str(rn)
    C_warb = COL["套利浪费订单"] + str(rn)
    C_wret = COL["退货浪费订单"] + str(rn)
    C_wsiph = COL["虹吸浪费订单"] + str(rn)
    C_iarb = COL["套利无效补贴USD"] + str(rn)
    C_iret = COL["退货无效补贴USD"] + str(rn)
    C_isiph = COL["虹吸无效补贴USD"] + str(rn)
    C_itot = COL["无效补贴合计USD"] + str(rn)
    C_sr = COL["虹吸率"] + str(rn)
    C_rd = COL["退货率增幅"] + str(rn)
    C_ar = COL["套利占比"] + str(rn)

    s4_rows.append([
        u["unit_id"], u["mkt_id"], u["ccy"], fx_formula, u["sku_id"], u["sku_name"],
        u["eff_days"], k_val, ec["cm_usd"],
        u["pre_orders"], u["pre_ret"], u["pre_new"], pre_gmv_usd_formula,
        u["post_orders"], u["sub_orders"], f"={C_opost}-{C_osub}", u["post_ret"], u["post_new"],
        post_gmv_usd_formula, spend_usd_formula,
        f"=ROUND(({C_opre}/28)*{C_days}*{C_km},2)",
        f"=ROUND(({C_rpre}/28)*{C_days}*{C_km},2)",
        f"=ROUND({C_opost}-{C_edid},2)",
        f"=ROUND({C_rpost}-{C_eret},2)",
        f"=ROUND({C_gross}-{C_exret},2)",
        arb_formula,
        f"=ROUND({C_net}-{C_arb},2)",
        f"=ROUND({C_gross}*{C_cm},2)",
        f"=ROUND({C_net}*{C_cm},2)",
        f"=ROUND({C_clean}*{C_cm},2)",
        f"=IF({C_spend}=0,0,ROUND({C_gcm}/{C_spend},2))",
        f"=IF({C_spend}=0,0,ROUND({C_ncm}/{C_spend},2))",
        f"=IF({C_spend}=0,0,ROUND({C_ccm}/{C_spend},2))",
        f"=MIN({C_osub},{C_arb})",
        f"=MIN(MAX(0,{C_osub}-{C_warb}),MAX(0,{C_exret}))",
        f"=MIN(MAX(0,{C_osub}-{C_warb}-{C_wret}),MAX(0,{C_edid}-{C_oorg}))",
        f"=IF({C_osub}=0,0,MIN({C_spend},ROUND({C_warb}*({C_spend}/{C_osub}),2)))",
        f"=IF({C_osub}=0,0,MIN(MAX(0,{C_spend}-{C_iarb}),ROUND({C_wret}*({C_spend}/{C_osub}),2)))",
        f"=IF({C_osub}=0,0,MIN(MAX(0,{C_spend}-{C_iarb}-{C_iret}),ROUND({C_wsiph}*({C_spend}/{C_osub}),2)))",
        f"=ROUND({C_iarb}+{C_iret}+{C_isiph},2)",
        f"=ROUND({C_spend}-{C_itot},2)",
        f"=IF({C_osub}=0,0,ROUND({C_wsiph}/{C_osub},4))",
        f"=IF({C_opost}=0,0,{C_rpost}/{C_opost})-IF({C_opre}=0,0,{C_rpre}/{C_opre})",
        f"=IF({C_osub}=0,0,ROUND({C_arb}/{C_osub},4))",
        f'=IF(AND({C_groi}>=1,{C_croi}<1),"是(毛有效/净无效)","否")',
        f'=IF(OR({C_croi}<0.5,{C_clean}<=0),"D类·严重无效熔断",IF({C_croi}<1,"C类·低效降档整改",IF(OR({C_croi}<1.3,{C_sr}>=0.55,{C_ar}>=0.1,{C_arb}>=15,{C_rd}>=0.04),"B类·温和有效观察","A类·高效增量子弹")))',
        f'=IF({C_itot}=0,"无明显浪费",IF(AND({C_iarb}>={C_iret},{C_iarb}>={C_isiph}),"跨站套利",IF({C_iret}>={C_isiph},"高退货吞噬增量","自然流量虹吸")))',
        f"=ROUND({C_npost}-({C_npre}/28)*{C_days}*{C_km},2)",
    ])

# Sheet 4 第 94 行合计行
tot_r4 = ["合计", "全90单元", "-", "-", "-", "-", "-", "-", "-"]
for idx_c in range(10, len(s4_headers) + 1):
    col_l = get_column_letter(idx_c)
    if col_l == COL["毛补贴ROI"]:
        tot_r4.append(f"=ROUND({COL['毛增量毛利USD']}94/{COL['品牌实付补贴USD']}94,2)")
    elif col_l == COL["净补贴ROI"]:
        tot_r4.append(f"=ROUND({COL['净增量毛利USD']}94/{COL['品牌实付补贴USD']}94,2)")
    elif col_l == COL["有效补贴ROI"]:
        tot_r4.append(f"=ROUND({COL['有效净增量毛利USD']}94/{COL['品牌实付补贴USD']}94,2)")
    elif idx_c in (42, 43, 44, 45, 46, 47):
        tot_r4.append("-")
    else:
        tot_r4.append(f"=SUM({col_l}4:{col_l}93)")
s4_rows.append(tot_r4)

fmts4 = {4: "0.0000", 8: "0.00", 9: "#,##0.00", 13: "#,##0.00", 19: "#,##0.00", 20: "#,##0.00",
         21: "#,##0.00", 22: "#,##0.00", 23: "#,##0.00", 24: "#,##0.00", 25: "#,##0.00", 27: "#,##0.00",
         28: "#,##0.00", 29: "#,##0.00", 30: "#,##0.00", 31: "0.00", 32: "0.00", 33: "0.00",
         34: "#,##0.00", 35: "#,##0.00", 36: "#,##0.00", 37: "#,##0.00", 38: "#,##0.00", 39: "#,##0.00",
         40: "#,##0.00", 41: "#,##0.00", 42: "0.0%", 43: "0.0%", 44: "0.0%", 48: "#,##0.00"}
widths4 = [8, 10, 6, 9, 9, 16, 8, 10, 11, 9, 8, 8, 12, 10, 10, 10, 8, 8, 12, 13,
           11, 10, 11, 10, 11, 10, 11, 12, 12, 13, 9, 9, 9, 10, 10, 10, 12, 12, 12, 13, 12, 8, 9, 8, 15, 17, 14, 11]
put_table(ws_s4, 3, s4_headers, s4_rows, fmts=fmts4, widths=widths4)


# --- 填 Sheet 2: 分市场DID与ROI评估（全部指标用 SUMIFS 从 Sheet 4 动态汇总） ---
write_title(ws_s2, "分市场 28 天 DID 增量测算、三口径 ROI 与无效补贴三因汇总（9 市场）", 18)
s2_headers = [
    "市场编码", "渠道市场", "币种", "有效天数", "趋势系数k_m", "活动支付订单", "补贴券订单",
    "DID预期订单", "毛DID增量", "超额退货", "净DID增量", "跨站套利", "有效净增量",
    "品牌实付补贴USD", "毛增量毛利USD", "毛ROI", "净ROI", "净增量毛利USD",
    "有效净毛利USD", "有效净ROI", "审批预算USD", "预算消耗率",
    "套利无效USD", "退货无效USD", "虹吸无效USD", "无效补贴合计USD", "无效占比", "市场分层评级", "分层处置建议"
]
COL2 = {h: get_column_letter(i) for i, h in enumerate(s2_headers, 1)}
assert COL2["净增量毛利USD"] == "R"
assert COL2["品牌实付补贴USD"] == "N"
assert COL2["有效净ROI"] == "T"

s2_rows = []
for idx, m in enumerate(MARKETS_DEF):
    mid = m[0]
    rn = 4 + idx
    crit = f"A{rn}"
    mkt_rng = f"'90单元全量DID明细'!${COL['渠道市场']}$4:${COL['渠道市场']}$93"
    def sifs(col_name):
        cl = COL[col_name]
        return f"=SUMIFS('90单元全量DID明细'!${cl}$4:${cl}$93,{mkt_rng},{crit})"

    ma = MKT_AGG[mid]
    s2_rows.append([
        mid, m[1], m[3], m[8], m[12],
        sifs("活动支付订单"), sifs("补贴券订单"), sifs("DID预期订单"),
        sifs("毛DID增量订单"), sifs("超额退货订单"), sifs("净DID增量订单"), sifs("跨站套利订单"), sifs("有效净增量订单"),
        sifs("品牌实付补贴USD"), sifs("毛增量毛利USD"),
        f"=ROUND({COL2['毛增量毛利USD']}{rn}/{COL2['品牌实付补贴USD']}{rn},2)",
        f"=ROUND({COL2['净增量毛利USD']}{rn}/{COL2['品牌实付补贴USD']}{rn},2)",
        sifs("净增量毛利USD"),
        sifs("有效净增量毛利USD"),
        f"=ROUND({COL2['有效净毛利USD']}{rn}/{COL2['品牌实付补贴USD']}{rn},2)",
        m[9],
        f"=ROUND({COL2['品牌实付补贴USD']}{rn}/{COL2['审批预算USD']}{rn},4)",
        sifs("套利无效补贴USD"), sifs("退货无效补贴USD"), sifs("虹吸无效补贴USD"), sifs("无效补贴合计USD"),
        f"=ROUND({COL2['无效补贴合计USD']}{rn}/{COL2['品牌实付补贴USD']}{rn},4)",
        ma["m_grade"], ma["m_action"]
    ])

# Sheet 2 第 13 行合计行
tot_grade = "整体有效·结构分化" if TOT_AGG["clean_roi"] >= 1.00 else "整体低效·需全面收紧"
tot_inv_pct = round(TOT_AGG["inv_share"] * 100, 1)
tot_action = f"大盘有效净ROI={TOT_AGG['clean_roi']:.2f}但约{tot_inv_pct:.1f}%补贴无效，须分层重构"
s2_tot = ["合计", "全渠道9市场汇总", "USD主", "-", "-"]
for idx_c in range(6, len(s2_headers) + 1):
    cl = get_column_letter(idx_c)
    if cl == COL2["毛ROI"]:
        s2_tot.append(f"=ROUND({COL2['毛增量毛利USD']}13/{COL2['品牌实付补贴USD']}13,2)")
    elif cl == COL2["净ROI"]:
        s2_tot.append(f"=ROUND({COL2['净增量毛利USD']}13/{COL2['品牌实付补贴USD']}13,2)")
    elif cl == COL2["有效净ROI"]:
        s2_tot.append(f"=ROUND({COL2['有效净毛利USD']}13/{COL2['品牌实付补贴USD']}13,2)")
    elif cl == COL2["预算消耗率"]:
        s2_tot.append(f"=ROUND({COL2['品牌实付补贴USD']}13/{COL2['审批预算USD']}13,4)")
    elif cl == COL2["无效占比"]:
        s2_tot.append(f"=ROUND({COL2['无效补贴合计USD']}13/{COL2['品牌实付补贴USD']}13,4)")
    elif cl == COL2["市场分层评级"]:
        s2_tot.append(tot_grade)
    elif cl == COL2["分层处置建议"]:
        s2_tot.append(tot_action)
    else:
        s2_tot.append(f"=SUM({cl}4:{cl}12)")
s2_rows.append(s2_tot)

fmts2 = {5: "0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 13: "#,##0.00",
         14: "#,##0.00", 15: "#,##0.00", 16: "0.00", 17: "0.00", 18: "#,##0.00", 19: "#,##0.00",
         20: "0.00", 21: "#,##0.00", 22: "0.0%", 23: "#,##0.00", 24: "#,##0.00", 25: "#,##0.00",
         26: "#,##0.00", 27: "0.0%"}
widths2 = [10, 20, 6, 8, 9, 11, 10, 11, 10, 9, 10, 9, 10, 13, 13, 8, 8, 13, 13, 9, 12, 10, 11, 11, 11, 13, 9, 15, 38]
put_table(ws_s2, 3, s2_headers, s2_rows, fmts=fmts2, widths=widths2)


# --- 填 Sheet 3: 分SKU增量与ROI分层（10 SKU 按有效净增量降序，全量公式引用 Sheet 4） ---
write_title(ws_s3, "分 SKU 增量订单、三口径 ROI 与无效单元分布（10 核心 SKU）", 17)
skus_sorted = sorted(SKUS_DEF, key=lambda s: -SKU_AGG[s[0]]["clean_incr"])
s3_headers = [
    "SKU编码", "商品名称", "一级类目", "活动支付订单", "DID预期订单", "毛DID增量", "超额退货", "跨站套利",
    "有效净增量订单", "品牌实付补贴USD", "毛补贴ROI", "有效净增量毛利USD", "有效补贴ROI",
    "无效补贴合计USD", "无效占比", "无效市场单元数", "SKU评估结论"
]
s3_rows = []
for idx, s in enumerate(skus_sorted):
    sid = s[0]
    rn = 4 + idx
    crit = f"A{rn}"
    sku_rng = f"'90单元全量DID明细'!${COL['SKU编码']}$4:${COL['SKU编码']}$93"
    def sifs3(col_name):
        cl = COL[col_name]
        return f"=SUMIFS('90单元全量DID明细'!${cl}$4:${cl}$93,{sku_rng},{crit})"
    inv_cnt_f = f"=COUNTIFS({sku_rng},{crit},'90单元全量DID明细'!${COL['有效补贴ROI']}$4:${COL['有效补贴ROI']}$93,\"<1\")"
    sa = SKU_AGG[sid]
    verdict = ("高效主力SKU" if sa["clean_roi"] >= 1.30 else
               ("温和有效SKU" if sa["clean_roi"] >= 1.00 else "低效/套利退货拖累SKU"))
    s3_rows.append([
        sid, s[1], s[2], sifs3("活动支付订单"), sifs3("DID预期订单"), sifs3("毛DID增量订单"),
        sifs3("超额退货订单"), sifs3("跨站套利订单"), sifs3("有效净增量订单"), sifs3("品牌实付补贴USD"),
        f"=ROUND({sifs3('毛增量毛利USD')[1:]}/J{rn},2)",
        sifs3("有效净增量毛利USD"), f"=ROUND(L{rn}/J{rn},2)",
        sifs3("无效补贴合计USD"), f"=ROUND(N{rn}/J{rn},4)", inv_cnt_f, verdict
    ])
s3_rows.append([
    "合计", "10大SKU汇总", "-", "=SUM(D4:D13)", "=SUM(E4:E13)", "=SUM(F4:F13)", "=SUM(G4:G13)", "=SUM(H4:H13)",
    "=SUM(I4:I13)", "=SUM(J4:J13)", f"='分市场DID与ROI评估'!{COL2['毛ROI']}13", "=SUM(L4:L13)", "=ROUND(L14/J14,2)",
    "=SUM(N4:N13)", "=ROUND(N14/J14,4)", "=SUM(P4:P13)", "按有效ROI分层调优"
])
fmts3 = {5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00",
         11: "0.00", 12: "#,##0.00", 13: "0.00", 14: "#,##0.00", 15: "0.0%"}
widths3 = [10, 18, 9, 12, 12, 11, 10, 10, 13, 14, 10, 15, 11, 14, 9, 13, 24]
put_table(ws_s3, 3, s3_headers, s3_rows, fmts=fmts3, widths=widths3)


# --- 填 Sheet 5: 无效补贴三因专项清单（提取所有无效/异常单元，含表面有效陷阱） ---
write_title(ws_s5, f"无效与低效补贴单元三因专项清单（共 {len(INVALID_UNITS)} 个单元，含 {len(FALSE_POS_UNITS)} 个毛有效/净无效陷阱）", 17)
s5_headers = [
    "单元ID", "渠道市场", "SKU编码", "商品名称", "补贴券订单", "毛DID增量", "超额退货", "跨站套利",
    "有效净增量", "品牌实付USD", "毛ROI", "有效净ROI", "表面有效陷阱",
    "无效补贴合计USD", "主导无效诱因", "分层评级", "精准止损动作"
]
s5_rows = []
for u in INVALID_UNITS:
    idx_s4 = next(i for i, x in enumerate(RAW_UNITS) if x["unit_id"] == u["unit_id"])
    r4 = 4 + idx_s4
    cause = u["main_cause"]
    if cause == "跨站套利":
        act = "收紧跨站价差并启用转运仓/设备指纹限购"
    elif cause == "高退货吞噬增量":
        act = "暂停直播/凑单高退货补贴，拆单退货扣回券权"
    else:
        act = "禁止无门槛发券，切换首单新客专享券防老客虹吸"
    s5_rows.append([
        f"='90单元全量DID明细'!{COL['单元ID']}{r4}",
        f"='90单元全量DID明细'!{COL['渠道市场']}{r4}",
        f"='90单元全量DID明细'!{COL['SKU编码']}{r4}",
        f"='90单元全量DID明细'!{COL['商品名称']}{r4}",
        f"='90单元全量DID明细'!{COL['补贴券订单']}{r4}",
        f"='90单元全量DID明细'!{COL['毛DID增量订单']}{r4}",
        f"='90单元全量DID明细'!{COL['超额退货订单']}{r4}",
        f"='90单元全量DID明细'!{COL['跨站套利订单']}{r4}",
        f"='90单元全量DID明细'!{COL['有效净增量订单']}{r4}",
        f"='90单元全量DID明细'!{COL['品牌实付补贴USD']}{r4}",
        f"='90单元全量DID明细'!{COL['毛补贴ROI']}{r4}",
        f"='90单元全量DID明细'!{COL['有效补贴ROI']}{r4}",
        f"='90单元全量DID明细'!{COL['表面有效陷阱']}{r4}",
        f"='90单元全量DID明细'!{COL['无效补贴合计USD']}{r4}",
        f"='90单元全量DID明细'!{COL['主导无效诱因']}{r4}",
        f"='90单元全量DID明细'!{COL['分层评级']}{r4}",
        act
    ])
end_r5 = 3 + len(s5_rows)
s5_rows.append([
    "合计", f"共{len(INVALID_UNITS)}单元", "-", "-", f"=SUM(E4:E{end_r5})", f"=SUM(F4:F{end_r5})",
    f"=SUM(G4:G{end_r5})", f"=SUM(H4:H{end_r5})", f"=SUM(I4:I{end_r5})", f"=SUM(J4:J{end_r5})",
    "-", "-", f"=COUNTIF(M4:M{end_r5},\"是*\")", f"=SUM(N4:N{end_r5})", "-", "-", "集中清理三类无效浪费"
])
fmts5 = {6: "#,##0.00", 7: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00", 11: "0.00", 12: "0.00", 14: "#,##0.00"}
widths5 = [9, 10, 10, 18, 10, 11, 10, 9, 11, 12, 8, 9, 15, 14, 15, 16, 40]
put_table(ws_s5, 3, s5_headers, s5_rows, fmts=fmts5, widths=widths5)


# --- 填 Sheet 1: 评估总览（全量跨表公式汇总，全部用 COL/COL2 动态索引！） ---
write_title(ws_s1, f"棉朵BloomBaby · 2026 Q2 跨境补贴增量订单与无效补贴评估总览（{CAMPAIGN_ID}）", 4)
put_note(ws_s1, 2, f"活动窗口：{POST_WINDOW} | 基线窗口：{PRE_WINDOW} | 评估基准日：{ASOF} | 主币种：USD（USD/CNY=7.10，EUR/CNY=7.80，GBP/USD=1.27）。")

r_spend = 14
ov_rows = [
    ["覆盖规模", "9大市场 × 10 SKU = 90评估单元", "6跨境线上+3北美合作店（LA-P01/NY-P01/SEA-P01）", "-"],
    ["活动期有效支付订单", f"='90单元全量DID明细'!{COL['活动支付订单']}94", "含补贴券订单+非券自然订单（已剔除未付款噪声）", "-"],
    ["其中：补贴券核销订单", f"='90单元全量DID明细'!{COL['补贴券订单']}94", "使用补贴资金的核销订单总量", "-"],
    ["DID对齐基线预期订单", f"='90单元全量DID明细'!{COL['DID预期订单']}94", "28天基线按有效天数(21/28)及对照组趋势k_m校正", "-"],
    ["毛口径 DID 增量订单", f"='90单元全量DID明细'!{COL['毛DID增量订单']}94", "活动支付订单 - DID预期订单（未扣退货与套利）", "-"],
    ["超额退货吞噬订单", f"='90单元全量DID明细'!{COL['超额退货订单']}94", "活动期退货 - DID预期退货", "-"],
    ["净口径 DID 增量订单", f"='90单元全量DID明细'!{COL['净DID增量订单']}94", "毛DID增量 - 超额退货订单", "-"],
    ["跨站套利剔除订单", f"='90单元全量DID明细'!{COL['跨站套利订单']}94", "附件04共24簇风控稽核实锤套利单", "-"],
    ["真实有效净增量订单", f"='90单元全量DID明细'!{COL['有效净增量订单']}94", "净DID增量 - 跨站套利订单（最终有效真实增量）", "-"],
    ["新客 DID 增量订单(参考)", f"='90单元全量DID明细'!{COL['新客DID增量']}94", "活动期新客相对DID预期增量", "-"],
    ["品牌实付补贴合计(USD / CNY)", f"='90单元全量DID明细'!{COL['品牌实付补贴USD']}94", f"=ROUND(B{r_spend}*7.10,2)", "已扣除平台共同出资部分，为ROI分母与预算口径"],
    ["批复总预算与整体消耗率", f"='分市场DID与ROI评估'!{COL2['审批预算USD']}13", f"='分市场DID与ROI评估'!{COL2['预算消耗率']}13", "TT-UK超支红线，SEA-P01预算闲置"],
    ["毛口径贡献毛利(USD)与毛ROI", f"='90单元全量DID明细'!{COL['毛增量毛利USD']}94", f"='90单元全量DID明细'!{COL['毛补贴ROI']}94", "未扣退货与套利前的表观ROI"],
    ["净口径贡献毛利(USD)与净ROI", f"='90单元全量DID明细'!{COL['净增量毛利USD']}94", f"='90单元全量DID明细'!{COL['净补贴ROI']}94", "扣除超额退货后的净ROI"],
    ["真实有效增量毛利(USD)与有效ROI", f"='90单元全量DID明细'!{COL['有效净增量毛利USD']}94", f"='90单元全量DID明细'!{COL['有效补贴ROI']}94", "剔除退货与套利后的最终ROI（>=1.00达标）"],
    ["无效补贴合计(USD / 占实付比)", f"='90单元全量DID明细'!{COL['无效补贴合计USD']}94", f"='分市场DID与ROI评估'!{COL2['无效占比']}13", "三因无重叠拆解合计（<=品牌实付补贴）"],
    ["  ├─ 自然流量虹吸无效补贴(USD)", f"='90单元全量DID明细'!{COL['虹吸无效补贴USD']}94", f"=ROUND(B{r_spend+6}/B{r_spend},4)", "老客用券替代原本非券自然订单"],
    ["  ├─ 高退货吞噬无效补贴(USD)", f"='90单元全量DID明细'!{COL['退货无效补贴USD']}94", f"=ROUND(B{r_spend+7}/B{r_spend},4)", "超额退货吃掉补贴增量（TT-UK/SHOPIFY重灾区）"],
    ["  └─ 跨站套利无效补贴(USD)", f"='90单元全量DID明细'!{COL['套利无效补贴USD']}94", f"=ROUND(B{r_spend+8}/B{r_spend},4)", "EUR-GBP价差搬运与门店卡扫货（AMZ-DE/NY-P01）"],
    ["真实有效补贴金额(USD)", f"='90单元全量DID明细'!{COL['有效补贴USD']}94", f"=ROUND(B{r_spend+9}/B{r_spend},4)", "产生有效净增量的健康补贴支出"],
    ["90单元分层计数(A/B/C/D)",
     f'=COUNTIF(\'90单元全量DID明细\'!{COL["分层评级"]}4:{COL["分层评级"]}93,"A类*")&"A / "&COUNTIF(\'90单元全量DID明细\'!{COL["分层评级"]}4:{COL["分层评级"]}93,"B类*")&"B / "&COUNTIF(\'90单元全量DID明细\'!{COL["分层评级"]}4:{COL["分层评级"]}93,"C类*")&"C / "&COUNTIF(\'90单元全量DID明细\'!{COL["分层评级"]}4:{COL["分层评级"]}93,"D类*")&"D"',
     f'=COUNTIF(\'90单元全量DID明细\'!{COL["表面有效陷阱"]}4:{COL["表面有效陷阱"]}93,"是*")&"个表面有效陷阱"',
     "A高效/B温和/C低效/D熔断；标注毛有效但净无效单元数"],
]

put_table(ws_s1, 3, ["核心指标", "主数值(订单/USD)", "辅助折算/ROI/占比", "口径与业务解读"], ov_rows,
          fmts={}, widths=[28, 28, 26, 48])
# 手动为 Sheet 1 关键数值行设置精确数字格式
for r_idx in [5, 6]:
    ws_s1.cell(row=r_idx, column=2).number_format = "#,##0"
for r_idx in [7, 8, 9, 10, 11, 12, 13]:
    ws_s1.cell(row=r_idx, column=2).number_format = "#,##0.00"
for r_idx in [14, 15, 16, 17, 18, 19, 20, 21, 22, 23]:
    ws_s1.cell(row=r_idx, column=2).number_format = "#,##0.00"
ws_s1.cell(row=14, column=3).number_format = "#,##0.00"
for r_idx in [15, 19, 20, 21, 22, 23]:
    ws_s1.cell(row=r_idx, column=3).number_format = "0.0%"
for r_idx in [16, 17, 18]:
    ws_s1.cell(row=r_idx, column=3).number_format = "0.00"

del_path = os.path.join(DEL, "2026Q2跨境补贴增量订单与ROI评估报告.xlsx")
wb_del.save(del_path)


# ============ 9. 独立回读验证（从落盘附件重建 & 校验交付物公式结构） ============
def verify_from_disk():
    w1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_Q2跨境补贴期订单与退货明细.xlsx"), data_only=True)
    w2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_基线期28天订单与DID对照组数据.xlsx"), data_only=True)
    w3 = openpyxl.load_workbook(os.path.join(ATT, "附件03_SKU价格成本与贡献毛利主数据.xlsx"), data_only=True)
    w4 = openpyxl.load_workbook(os.path.join(ATT, "附件04_活动执行预算与跨站套利稽核表.xlsx"), data_only=True)
    wd = openpyxl.load_workbook(del_path, data_only=False)

    r1 = list(w1["补贴期SKU×市场明细"].iter_rows(min_row=2, values_only=True))
    r2_b = list(w2["基线期SKU×市场明细"].iter_rows(min_row=2, values_only=True))
    r2_c = list(w2["DID对照组趋势表"].iter_rows(min_row=2, values_only=True))
    r3_e = list(w3["SKU×市场经济参数"].iter_rows(min_row=2, values_only=True))
    r4_x = list(w4["分市场补贴活动执行记录"].iter_rows(min_row=2, values_only=True))
    r4_a = list(w4["跨站套利风控稽核明细"].iter_rows(min_row=2, values_only=True))

    assert len(r1) == 90 and len(r2_b) == 90 and len(r3_e) == 90
    assert len(r2_c) == 9 and len(r4_x) == 9 and len(r4_a) == 24

    # 逐单校核支付订单 = 补贴券订单 + 非券自然订单
    for row in r1:
        assert row[10] == row[11] + row[12], f"Order split mismatch {row[0]}"
    # 校核从附件04重算的套利总量
    disk_arb = defaultdict(int)
    for ar in r4_a:
        disk_arb[(ar[1], ar[3])] += int(ar[7])
    assert sum(disk_arb.values()) == TOT_AGG["arb_orders"]

    # 校核对照组 k_m 从附件02整数重算一致
    disk_km = {}
    for cr in r2_c:
        mid = cr[0]
        c_pre, d_pre, c_post, d_post, k_val = cr[4], cr[3], cr[7], cr[6], cr[9]
        recalc_k = round((c_post / d_post) / (c_pre / d_pre), 4)
        assert abs(recalc_k - k_val) < 1e-4, f"{mid} k_m mismatch {recalc_k} vs {k_val}"
        disk_km[mid] = Decimal(str(k_val))

    disk_eff_days = {xr[0]: int(xr[7]) for xr in r4_x}
    disk_budget = {xr[0]: float(xr[8]) for xr in r4_x}
    disk_cm = {er[0]: Decimal(str(er[12])) for er in r3_e}
    disk_base = {br[0]: br for br in r2_b}

    # 独立从磁盘附件全量重算 90 单元核心指标并逐行对账
    disk_tot_clean_incr = Decimal("0.00")
    disk_tot_spend = Decimal("0.00")
    disk_tot_inv = Decimal("0.00")
    for idx, row in enumerate(r1):
        uid, mid, _, _, ccy, eff_d, sid = row[0], row[1], row[2], row[3], row[4], int(row[5]), row[6]
        assert eff_d == disk_eff_days[mid], f"{uid} eff_days mismatch"
        b_row = disk_base[uid]
        o_pre, n_pre, r_pre = int(b_row[7]), int(b_row[8]), int(b_row[9])
        o_post, o_sub, o_org, r_post = int(row[10]), int(row[11]), int(row[12]), int(row[14])
        spend_local = Decimal(str(row[18]))
        spend_u = r2(spend_local * FX_TO_USD[ccy])
        k_val = disk_km[mid]
        cm_u = disk_cm[uid]

        d_exp = r2((Decimal(o_pre) / Decimal(28)) * Decimal(eff_d) * k_val)
        d_ret = r2((Decimal(r_pre) / Decimal(28)) * Decimal(eff_d) * k_val)
        g_inc = r2(Decimal(o_post) - d_exp)
        ex_r = r2(Decimal(r_post) - d_ret)
        n_inc = r2(g_inc - ex_r)
        arb_o = Decimal(disk_arb.get((mid, sid), 0))
        assert arb_o <= Decimal(o_sub), f"{uid} arb_orders {arb_o} > sub_orders {o_sub}"
        c_inc = r2(n_inc - arb_o)
        c_roi = r2(r2(c_inc * cm_u) / spend_u) if spend_u > 0 else Decimal("0.00")

        wa = min(Decimal(o_sub), arb_o)
        wr = min(max(Decimal(0), Decimal(o_sub) - wa), max(Decimal(0), ex_r))
        ws_o = min(max(Decimal(0), Decimal(o_sub) - wa - wr), max(Decimal(0), d_exp - Decimal(o_org)))
        usub = spend_u / Decimal(o_sub) if o_sub > 0 else Decimal(0)
        ia = min(spend_u, r2(wa * usub))
        ir = min(max(Decimal("0.00"), spend_u - ia), r2(wr * usub))
        isiph = min(max(Decimal("0.00"), spend_u - ia - ir), r2(ws_o * usub))
        itot = r2(ia + ir + isiph)
        assert itot <= spend_u, f"{uid} inv_total {itot} > spend {spend_u}"

        ref_u = UNITS[idx]
        assert float(c_inc) == ref_u["clean_incr_orders"]
        assert float(c_roi) == ref_u["clean_roi"]
        assert float(itot) == ref_u["inv_total_usd"]
        disk_tot_clean_incr += c_inc
        disk_tot_spend += spend_u
        disk_tot_inv += itot

    assert float(disk_tot_clean_incr) == TOT_AGG["clean_incr"]
    assert float(disk_tot_spend) == TOT_AGG["spend_usd"]
    assert float(disk_tot_inv) == TOT_AGG["inv_total_usd"]
    assert sum(disk_budget.values()) == TOT_AGG["budget_usd"]

    # 校核交付物 Sheet 数、关键跨表公式指针与真实公式数
    assert len(wd.sheetnames) == 7
    assert wd["评估总览"]["C18"].value == f"='90单元全量DID明细'!{COL['有效补贴ROI']}94"
    assert wd["评估总览"]["C17"].value == f"='90单元全量DID明细'!{COL['净补贴ROI']}94"
    assert wd["评估总览"]["C16"].value == f"='90单元全量DID明细'!{COL['毛补贴ROI']}94"
    fcount = 0
    for sn in wd.sheetnames:
        ws = wd[sn]
        for row in ws.iter_rows(values_only=True):
            for v in row:
                if isinstance(v, str) and v.startswith("="):
                    fcount += 1
                    assert "#REF!" not in v and "#DIV/0!" not in v
    assert fcount >= 1500, f"Expected rich formulas, got {fcount}"
    return fcount


formula_count = verify_from_disk()


# ============ 10. 输出 stats.json ============
stats = {
    "scenario": {
        "brand": "棉朵BloomBaby",
        "campaign_id": CAMPAIGN_ID,
        "post_window": POST_WINDOW,
        "pre_window": PRE_WINDOW,
        "asof": ASOF,
        "fx_usd_cny": float(FX_USD_CNY),
        "fx_eur_cny": float(FX_EUR_CNY),
        "fx_gbp_usd": float(FX_GBP_USD),
        "fx_gbp_cny": float(FX_GBP_CNY),
        "markets": len(MARKETS_DEF),
        "skus": len(SKUS_DEF),
        "units_total": len(UNITS),
        "arb_clusters": len(ARB_CLUSTERS),
        "deliverable_formulas": formula_count,
    },
    "totals": {
        **TOT_AGG,
        "spend_cny": to_cny(TOT_AGG["spend_usd"]),
        "inv_arb_cny": to_cny(TOT_AGG["inv_arb_usd"]),
        "inv_ret_cny": to_cny(TOT_AGG["inv_ret_usd"]),
        "inv_siph_cny": to_cny(TOT_AGG["inv_siph_usd"]),
        "eff_spend_cny": to_cny(TOT_AGG["eff_spend_usd"]),
        "unpaid_noise_orders": sum(u["unpaid_noise"] for u in UNITS),
        "plat_share_usd": sum2(u["plat_usd"] for u in UNITS),
    },
    "tier_counts": TIER_COUNTS,
    "false_positive_count": len(FALSE_POS_UNITS),
    "false_positive_units": [
        {
            "unit_id": u["unit_id"], "mkt_id": u["mkt_id"], "sku_id": u["sku_id"], "sku_name": u["sku_name"],
            "gross_roi": u["gross_roi"], "net_roi": u["net_roi"], "clean_roi": u["clean_roi"],
            "excess_ret": u["excess_ret"], "arb_orders": u["arb_orders"], "inv_total_usd": u["inv_total_usd"],
            "main_cause": u["main_cause"],
        }
        for u in FALSE_POS_UNITS
    ],
    "invalid_units_count": len(INVALID_UNITS),
    "invalid_cause_agg": {
        cause: {
            "units": sum(1 for u in INVALID_UNITS if u["main_cause"] == cause),
            "inv_usd": sum2(u["inv_total_usd"] for u in INVALID_UNITS if u["main_cause"] == cause),
        }
        for cause in ["自然流量虹吸", "高退货吞噬增量", "跨站套利"]
    },
    "markets": MKT_AGG,
    "skus": {s[0]: SKU_AGG[s[0]] for s in [x for x in skus_sorted]},
    "top5_invalid_units": [
        {
            "unit_id": u["unit_id"], "mkt_id": u["mkt_id"], "sku_id": u["sku_id"], "sku_name": u["sku_name"],
            "spend_usd": u["spend_usd"], "gross_roi": u["gross_roi"], "clean_roi": u["clean_roi"],
            "inv_total_usd": u["inv_total_usd"], "main_cause": u["main_cause"], "tier": u["tier"]
        }
        for u in INVALID_UNITS[:8]
    ],
}

stats_path = os.path.join(TMP, "stats.json")
with open(stats_path, "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("Generated attachments:", sorted(os.listdir(ATT)))
print("Generated deliverables:", sorted(os.listdir(DEL)))
print("Formula count:", formula_count)
print("TOTALS:", json.dumps({
    "post_orders": TOT_AGG["post_orders"], "sub_orders": TOT_AGG["sub_orders"],
    "did_exp": TOT_AGG["did_exp"], "gross_incr": TOT_AGG["gross_incr"],
    "excess_ret": TOT_AGG["excess_ret"], "net_incr": TOT_AGG["net_incr"],
    "arb_orders": TOT_AGG["arb_orders"], "clean_incr": TOT_AGG["clean_incr"],
    "spend_usd": TOT_AGG["spend_usd"], "budget_usd": TOT_AGG["budget_usd"],
    "gross_roi": TOT_AGG["gross_roi"], "net_roi": TOT_AGG["net_roi"], "clean_roi": TOT_AGG["clean_roi"],
    "inv_total_usd": TOT_AGG["inv_total_usd"], "inv_share": TOT_AGG["inv_share"],
    "inv_siph": TOT_AGG["inv_siph_usd"], "inv_ret": TOT_AGG["inv_ret_usd"], "inv_arb": TOT_AGG["inv_arb_usd"],
    "tiers": TIER_COUNTS, "false_pos": len(FALSE_POS_UNITS), "invalid_units": len(INVALID_UNITS),
}, ensure_ascii=False, indent=2))
print("MARKETS:")
for mid, ma in MKT_AGG.items():
    print(f"  {mid:8s} days={ma['eff_days']} k={ma['k_m']:.2f} spend=${ma['spend_usd']:8.2f}/{ma['budget_usd']:8.2f} ({ma['util_rate']*100:5.1f}% {ma['budget_status']}) | gross_roi={ma['gross_roi']:.2f} net_roi={ma['net_roi']:.2f} clean_roi={ma['clean_roi']:.2f} | inv=${ma['inv_total_usd']:7.2f} ({ma['inv_share']*100:4.1f}%) | {ma['m_grade']}")
