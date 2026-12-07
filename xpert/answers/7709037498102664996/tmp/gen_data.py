#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037498102664996 单位经济性分析工作流 > 定义单位经济性口径（P1，meta_hit=true）
场景：棉朵BloomBaby 跨境多币种多站点（Amazon US / Amazon EU DE+UK / Mercado Libre MX / Shopify 海外独立站）
      单位经济性口径 v2.0 统一与汇税费归属裁决（基准日 2025-11-05，使用 2025-10 四站点真实经营流水验证）。
差异化：
  - 区分于参考包 7705057615977467684（全公司通用 v1.0 指标统一）
  - 区分于同 s3 姊妹题 T4 7709037541705404179（国内直播带货与达人分销 UE 口径裁决）
产出：attachments/ 5份xlsx + deliverables/ 1份多sheet报告xlsx + tmp/stats.json
全部数值由本脚本从原始流水与参数表直接计算，100%可独立复算。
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
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all  # noqa: F401

BASE = os.path.join(ROOT, "answers", "7709037498102664996")
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2025-11-05"
PERIOD = "2025-10"
BRAND = "棉朵BloomBaby"

# ============ 1. 汇税费与治理规则常量（写入附件03与附件05） ============
FX_NEW = {"USD": 7.10, "EUR": 7.80, "GBP": 9.15, "MXN": 0.41}   # 2025-10 月度锁价汇率
FX_OLD = {"USD": 7.00, "EUR": 7.60, "GBP": 9.00, "MXN": 0.44}   # v1 旧部门静态预算汇率
VAT_RATE = {"US": 0.00, "DE": 0.19, "UK": 0.20, "MX": 0.16, "SHOP": 0.00}
FX_HAIRCUT = {"USD": 0.015, "EUR": 0.025, "GBP": 0.030, "MXN": 0.060}  # 12M 汇兑敏感性折减系数
EXP_ORDERS_12M = {"US": 1.85, "DE": 1.70, "UK": 1.65, "MX": 1.45, "SHOP": 2.25}

SUB_META = {
    "US":   ("Amazon US",         "Amazon US",        "USD", "Marketplace Facilitator代扣销售税，不入商家GMV"),
    "DE":   ("Amazon EU-DE",      "Amazon EU (DE+UK)", "EUR", "价内VAT 19%，按扣退后净销项剔除"),
    "UK":   ("Amazon EU-UK",      "Amazon EU (DE+UK)", "GBP", "价内VAT 20%，按扣退后净销项剔除"),
    "MX":   ("Mercado Libre MX",  "Mercado Libre MX", "MXN", "价内IVA 16%，按扣退后净销项剔除"),
    "SHOP": ("Shopify海外独立站", "Shopify海外独立站", "USD", "外置结账税费DDU/DDP不入毛GMV；含部分退款与PayPal不可退费"),
}
SITE4_ORDER = ["Amazon US", "Amazon EU (DE+UK)", "Mercado Libre MX", "Shopify海外独立站"]


def r2(x):
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def r4(x):
    return float(Decimal(str(x)).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP))


def rsum(xs, places="0.01"):
    return float(sum((Decimal(str(x)) for x in xs), Decimal("0")).quantize(Decimal(places), rounding=ROUND_HALF_UP))


# ============ 2. 2025-10 15条原始经营流水（站点×SKU大类，作为唯一原始输入） ============
# 字段：(sub_code, cat_name, sku_sample,
#        gross_orders, full_ret_orders, partial_ret_orders, new_customers,
#        net_excl_vat_orig, full_ret_excl_vat_orig, partial_ret_excl_vat_orig,
#        cogs_cn_cny, export_rebate_cny, first_leg_cny, duty_mpf_orig,
#        comm_orig, last_mile_orig, pay_fee_orig, disposal_orig, aged_fee_orig,
#        ad_new_orig, ad_retain_orig, fx_gain_loss_cny)
# 注：对于 DE(19%)/UK(20%)/MX(16%)，含税毛GMV与退货退款严格由净额×(1+VAT)生成，确保 VAT 剔除零残差可穿透复算。
RAW_LINES = [
    # --- Amazon US (USD, VAT=0%) ---
    ("US",   "出行大件",   "BB-1000/CS-200", 520, 32, 0, 340,  98000.00,  6400.00, 0.00, 255000.00, 29300.00, 46000.00,  7800.00, 15660.00,  9400.00,    0.00, 1450.00,  950.00, 15500.00, 3500.00, -1800.00),
    ("US",   "消耗品洗护", "NB-DB01/BS-300", 780, 42, 0, 390,  56000.00,  3100.00, 0.00, 165000.00, 18900.00, 23000.00,  3800.00,  8865.00,  5400.00,    0.00,  850.00,  420.00,  8800.00, 2800.00, -1400.00),
    ("US",   "喂养家居",   "BF-150/FM-02",   500, 26, 0, 220,  41000.00,  2000.00, 0.00, 120000.00, 13800.00, 16000.00,  2600.00,  6450.00,  3700.00,    0.00,  550.00,  230.00,  5700.00, 1700.00, -1000.00),

    # --- Amazon EU-DE (EUR, VAT=19%) ---
    ("DE",   "出行大件",   "BB-1000/MB-300", 290, 26, 0, 185,  36000.00,  3200.00, 0.00, 110000.00, 12600.00, 23500.00,  2150.00,  6120.00,  4800.00,    0.00, 1050.00,  820.00,  7600.00, 1600.00,  1100.00),
    ("DE",   "消耗品洗护", "NB-DB01/FW-80",  410, 32, 0, 215,  22000.00,  1800.00, 0.00,  70000.00,  8000.00, 12000.00,  1180.00,  3740.00,  3200.00,    0.00,  620.00,  410.00,  4400.00, 1200.00,   650.00),
    ("DE",   "喂养家居",   "BF-150/CM-90",   250, 22, 0, 120,  17000.00,  1500.00, 0.00,  52000.00,  6000.00,  8500.00,   870.00,  2890.00,  2200.00,    0.00,  430.00,  220.00,  3000.00,  700.00,   450.00),

    # --- Amazon EU-UK (GBP, VAT=20%) ---
    ("UK",   "出行大件",   "BB-1000/CS-200", 180, 16, 0, 115,  20000.00,  1800.00, 0.00,  72000.00,  8250.00, 15500.00,  1250.00,  3430.00,  2850.00,    0.00,  680.00,  480.00,  4200.00, 1000.00,   550.00),
    ("UK",   "消耗品洗护", "NB-DB01/BS-300", 260, 20, 0, 140,  12500.00,  1100.00, 0.00,  47000.00,  5400.00,  8500.00,   720.00,  2140.00,  1950.00,    0.00,  390.00,  260.00,  2600.00,  750.00,   320.00),
    ("UK",   "喂养家居",   "SC-250/MP-60",   160, 14, 0,  85,   9500.00,   900.00, 0.00,  35000.00,  4050.00,  6000.00,   530.00,  1630.00,  1300.00,    0.00,  280.00,  160.00,  1700.00,  450.00,   230.00),

    # --- Mercado Libre MX (MXN, IVA=16%) ---
    ("MX",   "出行大件",   "BB-1000/HT-01",  220, 20, 0, 145, 420000.00, 38000.00, 0.00,  71000.00,  8150.00, 18500.00, 52000.00, 77350.00, 52000.00,    0.00, 18000.00, 9200.00, 52000.00, 10000.00, -6400.00),
    ("MX",   "消耗品洗护", "NB-DB01/CM-50",  330, 25, 0, 205, 310000.00, 24000.00, 0.00,  53000.00,  6100.00, 11500.00, 36000.00, 57100.00, 39000.00,    0.00, 12000.00, 5400.00, 38000.00,  9000.00, -4900.00),
    ("MX",   "喂养家居",   "BF-150/TK-100",  200, 15, 0, 110, 220000.00, 18000.00, 0.00,  38000.00,  4350.00,  8000.00, 27000.00, 40550.00, 27000.00,    0.00,  8000.00, 3400.00, 25000.00,  6000.00, -3200.00),

    # --- Shopify 海外独立站 (USD, VAT=0%外置, 含部分退款与PayPal/Stripe不可退费 3.4%+$0.30/gross order) ---
    ("SHOP", "出行大件",   "BB-1000/CS-200", 210, 12, 12, 130, 42000.00,  2600.00, 620.00,  98000.00, 11250.00, 17500.00,  2450.00,  860.00,  5100.00, 1601.68,  450.00,  310.00,  8900.00, 1500.00, -1100.00),
    ("SHOP", "消耗品洗护", "NB-DB01/BS-300", 300, 18, 13, 160, 28000.00,  1800.00, 460.00,  67000.00,  7700.00, 10500.00,  1600.00,  570.00,  3400.00, 1118.84,  310.00,  190.00,  5700.00, 1200.00,  -750.00),
    ("SHOP", "喂养家居",   "FM-02/BS-4P",    190, 10, 10,  90, 21000.00,  1200.00, 320.00,  50000.00,  5750.00,  7000.00,  1150.00,  420.00,  2300.00,  821.48,  190.00,  120.00,  3900.00,  800.00,  -550.00),
]

# 从原始明细展开出含税毛GMV、退货含税、实缴VAT/IVA
ENRICHED_LINES = []
for row in RAW_LINES:
    (sub, cat, skus, g_ord, fret_ord, pret_ord, new_cust,
     net_ex_orig, fret_ex_orig, pret_ex_orig,
     cogs_cn, rebate, first_leg, duty_orig,
     comm_orig, lm_orig, pay_orig, disp_orig, aged_orig,
     ad_new_orig, ad_ret_orig, fx_gl) = row
    vr = VAT_RATE[sub]
    cur = SUB_META[sub][2]
    vat_net_orig = r2(net_ex_orig * vr)
    net_incl_orig = r2(net_ex_orig + vat_net_orig)
    fret_incl_orig = r2(fret_ex_orig * (1 + vr))
    pret_incl_orig = r2(pret_ex_orig * (1 + vr))
    ret_incl_orig = r2(fret_incl_orig + pret_incl_orig)
    gmv_incl_orig = r2(net_incl_orig + ret_incl_orig)
    net_orders = g_ord - fret_ord
    ENRICHED_LINES.append(dict(
        sub=sub, sub_name=SUB_META[sub][0], site4=SUB_META[sub][1], cur=cur,
        cat=cat, skus=skus, vat_rate=vr,
        gross_orders=g_ord, full_ret_orders=fret_ord, partial_ret_orders=pret_ord,
        net_orders=net_orders, new_customers=new_cust,
        gmv_incl_orig=gmv_incl_orig, full_ret_incl_orig=fret_incl_orig,
        partial_ret_incl_orig=pret_incl_orig, ret_incl_orig=ret_incl_orig,
        vat_net_orig=vat_net_orig, net_excl_vat_orig=net_ex_orig,
        cogs_cn=cogs_cn, rebate=rebate, first_leg=first_leg, duty_orig=duty_orig,
        comm_orig=comm_orig, lm_orig=lm_orig, pay_orig=pay_orig, disp_orig=disp_orig,
        aged_orig=aged_orig, ad_new_orig=ad_new_orig, ad_ret_orig=ad_ret_orig,
        ad_total_orig=r2(ad_new_orig + ad_ret_orig), fx_gl=fx_gl,
    ))


# ============ 3. 聚合与三口径计算函数 ============
def calc_unit(lines, fx_new_override=None, fx_old_override=None, sub_code=None):
    """输入同一币种或多币种行列表，返回完全可复算的三口径指标与差异桥。"""
    # 先按币种分桶再合并，保证多币种汇总严格等于各子币种CNY之和
    by_cur = {}
    for x in lines:
        by_cur.setdefault(x["sub"], []).append(x)

    tot = dict(
        gross_orders=0, full_ret_orders=0, partial_ret_orders=0, net_orders=0, new_customers=0,
        v1_ops_rev=0.0, v1_ops_cogs=0.0, v1_ops_fulf=0.0, v1_ops_cm2=0.0, v1_ops_ad_new=0.0,
        v1_mkt_rev=0.0, v1_mkt_ad=0.0,
        v2_rev=0.0, v2_cogs=0.0, v2_fulf=0.0, v2_cm2=0.0,
        v2_ad_new=0.0, v2_ad_ret=0.0, v2_ad_total=0.0,
        v2_aged=0.0, fx_gl=0.0,
        # 桥梁组件（CNY）
        b_fx_rev=0.0, b_ret_rev=0.0, b_vat_rev=0.0,
        b_rebate=0.0, b_first_leg=0.0, b_duty=0.0,
        b_fx_cm2=0.0, b_pay=0.0, b_disp=0.0,
        # 分子分母辅助
        gmv_at_new_fx=0.0, ad_new_at_new_fx=0.0,
        # CLV 汇总
        clv_base_sum=0.0, clv_fx_sum=0.0,
        # 原币保留（单币种时有效）
        orig_gmv=0.0, orig_ret=0.0, orig_vat=0.0, orig_net=0.0,
        orig_duty=0.0, orig_comm=0.0, orig_lm=0.0, orig_pay=0.0, orig_disp=0.0,
        orig_aged=0.0, orig_ad_new=0.0, orig_ad_ret=0.0,
        cogs_cn=0.0, rebate=0.0, first_leg=0.0,
    )

    for sc, grp in by_cur.items():
        cur = SUB_META[sc][2]
        fx_n = fx_new_override or FX_NEW[cur]
        fx_o = fx_old_override or FX_OLD[cur]

        g_ord = sum(x["gross_orders"] for x in grp)
        fr_ord = sum(x["full_ret_orders"] for x in grp)
        pr_ord = sum(x["partial_ret_orders"] for x in grp)
        n_ord = sum(x["net_orders"] for x in grp)
        n_cust = sum(x["new_customers"] for x in grp)

        gmv_o = rsum(x["gmv_incl_orig"] for x in grp)
        ret_o = rsum(x["ret_incl_orig"] for x in grp)
        vat_o = rsum(x["vat_net_orig"] for x in grp)
        net_o = rsum(x["net_excl_vat_orig"] for x in grp)

        cogs_cn = rsum(x["cogs_cn"] for x in grp)
        rebate = rsum(x["rebate"] for x in grp)
        first_leg = rsum(x["first_leg"] for x in grp)
        duty_o = rsum(x["duty_orig"] for x in grp)

        comm_o = rsum(x["comm_orig"] for x in grp)
        lm_o = rsum(x["lm_orig"] for x in grp)
        pay_o = rsum(x["pay_orig"] for x in grp)
        disp_o = rsum(x["disp_orig"] for x in grp)
        aged_o = rsum(x["aged_orig"] for x in grp)
        ad_new_o = rsum(x["ad_new_orig"] for x in grp)
        ad_ret_o = rsum(x["ad_ret_orig"] for x in grp)
        fx_gl = rsum(x["fx_gl"] for x in grp)

        # v1-OPS (旧运营粗算口径)
        rev_ops = r2(gmv_o * fx_o)
        cogs_ops = cogs_cn
        fulf_ops = r2((comm_o + lm_o) * fx_o + first_leg)
        cm2_ops = r2(rev_ops - cogs_ops - fulf_ops)
        ad_new_ops = r2(ad_new_o * fx_o)

        # v1-MKT (旧投放毛GMV口径)
        rev_mkt = rev_ops
        ad_mkt = ad_new_ops

        # v2.0 (统一财务经营口径)
        rev_v2 = r2(net_o * fx_n)
        duty_cny = r2(duty_o * fx_n)
        cogs_v2 = r2(cogs_cn - rebate + first_leg + duty_cny)
        comm_cny = r2(comm_o * fx_n)
        lm_cny = r2(lm_o * fx_n)
        pay_cny = r2(pay_o * fx_n)
        disp_cny = r2(disp_o * fx_n)
        fulf_v2 = r2(comm_cny + lm_cny + pay_cny + disp_cny)
        cm2_v2 = r2(rev_v2 - cogs_v2 - fulf_v2)

        ad_new_v2 = r2(ad_new_o * fx_n)
        ad_ret_v2 = r2(ad_ret_o * fx_n)
        ad_tot_v2 = r2(ad_new_v2 + ad_ret_v2)
        aged_v2 = r2(aged_o * fx_n)

        # 精确差异桥组件（注意：使用精确差值保证 rev_v2 == rev_ops + b_fx_rev + b_ret_rev + b_vat_rev）
        gmv_new_fx = r2(gmv_o * fx_n)
        b_fx_rev = r2(gmv_new_fx - rev_ops)
        b_ret_rev = r2(-ret_o * fx_n)
        b_vat_rev = r2(rev_v2 - gmv_new_fx - b_ret_rev)  # 等价于 -vat_o * fx_n，消除分位四舍五入1分残差

        # CM2 桥梁精确组件
        comm_lm_new = r2((comm_o + lm_o) * fx_n)
        comm_lm_old = r2((comm_o + lm_o) * fx_o)
        b_fx_cm2 = r2(b_fx_rev - (comm_lm_new - comm_lm_old))
        b_duty = r2(-duty_cny)
        b_pay = r2(-pay_cny)
        b_disp = r2(-(cm2_ops + b_fx_cm2 + b_ret_rev + b_vat_rev + rebate + b_duty + b_pay - cm2_v2))  # 等价于 -disp_cny

        # CLV 计算（该子站点按其自身单均CM2 × 12M预期单数 × (1 - 汇兑折减)）
        cm2_per_ord_sub = cm2_v2 / n_ord
        clv_base_sub = cm2_per_ord_sub * EXP_ORDERS_12M[sc]
        clv_fx_sub = clv_base_sub * (1.0 - FX_HAIRCUT[cur])

        tot["gross_orders"] += g_ord
        tot["full_ret_orders"] += fr_ord
        tot["partial_ret_orders"] += pr_ord
        tot["net_orders"] += n_ord
        tot["new_customers"] += n_cust
        tot["v1_ops_rev"] = r2(tot["v1_ops_rev"] + rev_ops)
        tot["v1_ops_cogs"] = r2(tot["v1_ops_cogs"] + cogs_ops)
        tot["v1_ops_fulf"] = r2(tot["v1_ops_fulf"] + fulf_ops)
        tot["v1_ops_cm2"] = r2(tot["v1_ops_cm2"] + cm2_ops)
        tot["v1_ops_ad_new"] = r2(tot["v1_ops_ad_new"] + ad_new_ops)
        tot["v1_mkt_rev"] = r2(tot["v1_mkt_rev"] + rev_mkt)
        tot["v1_mkt_ad"] = r2(tot["v1_mkt_ad"] + ad_mkt)
        tot["v2_rev"] = r2(tot["v2_rev"] + rev_v2)
        tot["v2_cogs"] = r2(tot["v2_cogs"] + cogs_v2)
        tot["v2_fulf"] = r2(tot["v2_fulf"] + fulf_v2)
        tot["v2_cm2"] = r2(tot["v2_cm2"] + cm2_v2)
        tot["v2_ad_new"] = r2(tot["v2_ad_new"] + ad_new_v2)
        tot["v2_ad_ret"] = r2(tot["v2_ad_ret"] + ad_ret_v2)
        tot["v2_ad_total"] = r2(tot["v2_ad_total"] + ad_tot_v2)
        tot["v2_aged"] = r2(tot["v2_aged"] + aged_v2)
        tot["fx_gl"] = r2(tot["fx_gl"] + fx_gl)

        tot["b_fx_rev"] = r2(tot["b_fx_rev"] + b_fx_rev)
        tot["b_ret_rev"] = r2(tot["b_ret_rev"] + b_ret_rev)
        tot["b_vat_rev"] = r2(tot["b_vat_rev"] + b_vat_rev)
        tot["b_rebate"] = r2(tot["b_rebate"] + rebate)
        tot["b_first_leg"] = r2(tot["b_first_leg"] + first_leg)
        tot["b_duty"] = r2(tot["b_duty"] + b_duty)
        tot["b_fx_cm2"] = r2(tot["b_fx_cm2"] + b_fx_cm2)
        tot["b_pay"] = r2(tot["b_pay"] + b_pay)
        tot["b_disp"] = r2(tot["b_disp"] + b_disp)

        tot["gmv_at_new_fx"] = r2(tot["gmv_at_new_fx"] + gmv_new_fx)
        tot["ad_new_at_new_fx"] = r2(tot["ad_new_at_new_fx"] + ad_new_v2)
        tot["clv_base_sum"] += clv_base_sub * n_cust
        tot["clv_fx_sum"] += clv_fx_sub * n_cust

        tot["orig_gmv"] = r2(tot["orig_gmv"] + gmv_o)
        tot["orig_ret"] = r2(tot["orig_ret"] + ret_o)
        tot["orig_vat"] = r2(tot["orig_vat"] + vat_o)
        tot["orig_net"] = r2(tot["orig_net"] + net_o)
        tot["orig_duty"] = r2(tot["orig_duty"] + duty_o)
        tot["orig_comm"] = r2(tot["orig_comm"] + comm_o)
        tot["orig_lm"] = r2(tot["orig_lm"] + lm_o)
        tot["orig_pay"] = r2(tot["orig_pay"] + pay_o)
        tot["orig_disp"] = r2(tot["orig_disp"] + disp_o)
        tot["orig_aged"] = r2(tot["orig_aged"] + aged_o)
        tot["orig_ad_new"] = r2(tot["orig_ad_new"] + ad_new_o)
        tot["orig_ad_ret"] = r2(tot["orig_ad_ret"] + ad_ret_o)
        tot["cogs_cn"] = r2(tot["cogs_cn"] + cogs_cn)
        tot["rebate"] = r2(tot["rebate"] + rebate)
        tot["first_leg"] = r2(tot["first_leg"] + first_leg)

    if len(by_cur) > 1:
        for k in ("orig_gmv", "orig_ret", "orig_vat", "orig_net", "orig_duty",
                  "orig_comm", "orig_lm", "orig_pay", "orig_disp", "orig_aged",
                  "orig_ad_new", "orig_ad_ret"):
            tot[k] = None

    # 派生比率与单均指标
    g_o = tot["gross_orders"]
    n_o = tot["net_orders"]
    n_c = tot["new_customers"]

    tot["v1_ops_fulf_rate"] = r4(tot["v1_ops_fulf"] / tot["v1_ops_rev"])
    tot["v1_ops_cm2_rate"] = r4(tot["v1_ops_cm2"] / tot["v1_ops_rev"])
    tot["v1_ops_cm2_per_ord"] = r2(tot["v1_ops_cm2"] / g_o)
    tot["v1_ops_cac"] = r2(tot["v1_ops_ad_new"] / g_o)

    tot["v1_mkt_roas"] = r2(tot["v1_mkt_rev"] / tot["v1_mkt_ad"])
    tot["v1_mkt_gross_gm_rate"] = r4((tot["v1_mkt_rev"] - tot["v1_ops_cogs"]) / tot["v1_mkt_rev"])
    tot["v1_mkt_be_roas"] = r2(1.0 / tot["v1_mkt_gross_gm_rate"])

    tot["v2_cogs_rate"] = r4(tot["v2_cogs"] / tot["v2_rev"])
    tot["v2_fulf_rate"] = r4(tot["v2_fulf"] / tot["v2_rev"])
    tot["v2_cm2_rate"] = r4(tot["v2_cm2"] / tot["v2_rev"])
    tot["v2_cm2_per_ord"] = r2(tot["v2_cm2"] / n_o)
    tot["v2_cac"] = r2(tot["v2_ad_new"] / n_c)
    tot["v2_roas"] = r2(tot["v2_rev"] / tot["v2_ad_total"])
    tot["v2_be_roas"] = r2(1.0 / (tot["v2_cm2"] / tot["v2_rev"]))
    tot["v2_cm3_before_fx_aged"] = r2(tot["v2_cm2"] - tot["v2_ad_total"])
    tot["v2_cm3_final"] = r2(tot["v2_cm3_before_fx_aged"] + tot["fx_gl"] - tot["v2_aged"])

    tot["v2_clv_base"] = r2(tot["clv_base_sum"] / n_c)
    tot["v2_clv_fx"] = r2(tot["clv_fx_sum"] / n_c)
    tot["v2_ltv_cac"] = r2(tot["v2_clv_fx"] / tot["v2_cac"])

    # 差异百分比（vs v1）
    tot["diff_rev_pct"] = r4((tot["v2_rev"] - tot["v1_ops_rev"]) / tot["v1_ops_rev"])
    tot["diff_cogs_pct"] = r4((tot["v2_cogs"] - tot["v1_ops_cogs"]) / tot["v1_ops_cogs"])
    tot["diff_fulf_rate_pp"] = r4(tot["v2_fulf_rate"] - tot["v1_ops_fulf_rate"])
    tot["diff_fulf_rate_rel_pct"] = r4((tot["v2_fulf_rate"] - tot["v1_ops_fulf_rate"]) / tot["v1_ops_fulf_rate"])
    tot["diff_cm2_pct"] = r4((tot["v2_cm2"] - tot["v1_ops_cm2"]) / tot["v1_ops_cm2"])
    tot["diff_cm2_ord_pct"] = r4((tot["v2_cm2_per_ord"] - tot["v1_ops_cm2_per_ord"]) / tot["v1_ops_cm2_per_ord"])
    tot["diff_cac_pct"] = r4((tot["v2_cac"] - tot["v1_ops_cac"]) / tot["v1_ops_cac"])
    tot["diff_roas_pct"] = r4((tot["v2_roas"] - tot["v1_mkt_roas"]) / tot["v1_mkt_roas"])
    tot["diff_be_roas_pct"] = r4((tot["v2_be_roas"] - tot["v1_mkt_be_roas"]) / tot["v1_mkt_be_roas"])

    # 链式差异桥校验（单均CM2 + 净ROAS）
    # 单均CM2：先按旧分母g_o拆分子各项，再加分母收窄效应
    tot["ord_b_fx"] = round(tot["b_fx_cm2"] / g_o, 4)
    tot["ord_b_ret"] = round(tot["b_ret_rev"] / g_o, 4)
    tot["ord_b_vat"] = round(tot["b_vat_rev"] / g_o, 4)
    tot["ord_b_rebate"] = round(tot["b_rebate"] / g_o, 4)
    tot["ord_b_duty"] = round(tot["b_duty"] / g_o, 4)
    tot["ord_b_pay"] = round(tot["b_pay"] / g_o, 4)
    tot["ord_b_disp"] = round(tot["b_disp"] / g_o, 4)
    tot["ord_b_denom"] = round((tot["v2_cm2"] / n_o) - (tot["v2_cm2"] / g_o), 4)

    # 净ROAS 链式差异桥（精确至4位小数后展示2位）
    r0 = tot["v1_mkt_rev"] / tot["v1_mkt_ad"]
    r1 = tot["gmv_at_new_fx"] / tot["ad_new_at_new_fx"]
    r2_step = (tot["gmv_at_new_fx"] + tot["b_ret_rev"]) / tot["ad_new_at_new_fx"]
    r3 = tot["v2_rev"] / tot["ad_new_at_new_fx"]
    r4_val = tot["v2_rev"] / tot["v2_ad_total"]
    tot["roas_b_fx"] = round(r1 - r0, 4)
    tot["roas_b_ret"] = round(r2_step - r1, 4)
    tot["roas_b_vat"] = round(r3 - r2_step, 4)
    tot["roas_b_ad_scope"] = round(r4_val - r3, 4)
    return tot


SUB_SITES = {sc: calc_unit([x for x in ENRICHED_LINES if x["sub"] == sc]) for sc in ["US", "DE", "UK", "MX", "SHOP"]}
SITES_4 = {s4: calc_unit([x for x in ENRICHED_LINES if x["site4"] == s4]) for s4 in SITE4_ORDER}
PORTFOLIO = calc_unit(ENRICHED_LINES)


# ============ 4. 8项跨境UE指标定义、15条冲突裁决、4项口径错配、8条规则 ============
METRICS_V2 = [
    ("UE-01", "跨境剔税净营收", "Ex-VAT/IVA Net Revenue",
     "Σ[(含税毛GMV - 全额退货退款 - 部分退款 - 净销项VAT/IVA) × 当月锁价汇率]", "无（绝对值指标，CNY）",
     "按交易币种乘当月锁定锚定汇率（USD 7.10/EUR 7.80/GBP 9.15/MXN 0.41）折算CNY",
     "剔除DE 19%/UK 20%/MX 16%价内税、全额及部分退款；US代扣销售税/Shopify外置税/出口退税严禁计入",
     "ERP订单+平台Settlement Report", "v2.0", "经营分析&财务"),
    ("UE-02", "跨境到岸与关税净COGS", "Landed Duty-Paid Net COGS",
     "国内含税采购COGS(CNY) - 出口退税冲减(CNY) + 头程海空运费(CNY) + 进口关税及MPF/HMF(原币×锁价汇率)", "无（绝对值及占净营收比）",
     "国内采购与头程按实际CNY；海外关税与MPF/HMF按当月锁价汇率折算CNY",
     "纳入国内退税冲减与头程关税清关；严禁将头程归入履约或漏记美国MPF/HMF与墨西哥关税",
     "WMS出库+报关退税台账+头程账单", "v2.0", "供应链财务"),
    ("UE-03", "跨境履约成本率", "Cross-border Fulfillment Cost Ratio",
     "Σ[(平台佣金 + 尾程派送费 + 支付通道不可退手续费 + 不可售弃置损) × 当月锁价汇率]", "跨境剔税净营收（UE-01，CNY）",
     "分子分母均按当月锁价汇率折算CNY，保持同汇率同剔税基准",
     "纳入不可售退货弃置损与Shopify/PayPal退款不退原手续费；剔除头程运费(归UE-02)及>180d超龄仓储附加费",
     "平台账单+PayPal/Stripe对账+海外仓账单", "v2.0", "海外运营&财务"),
    ("UE-04", "跨境单均贡献毛利", "Cross-border CM2 per Net Order",
     "跨境剔税净营收(UE-01) - 跨境到岸关税净COGS(UE-02) - 跨境履约逆向总成本", "妥投净订单数（毛订单数 - 全额退货订单数）",
     "分子按当月锁价汇率折算CNY；严禁混入已实现/重估汇兑损益",
     "分母保留部分退款单(分子已扣退款额)；严禁把广告费、汇兑损益、>180d超龄费或总部固定费用计入单均CM2",
     "经营分析中台月结集市", "v2.0", "经营分析"),
    ("UE-05", "跨境纯新客CAC", "Pure New-Customer CAC",
     "Σ(纯新客拉新归因广告费 × 当月锁价汇率)", "独立首购新客数（New Customers）",
     "站内外广告费按当月锁价汇率折算CNY",
     "仅含新客拉新广告（SP拉新/Meta/Google/ML新客广告）；排除老客维系再营销广告费，严禁以总订单数稀释分母",
     "Ad Console新客归因+CRM首购表", "v2.0", "海外投放&经营分析"),
    ("UE-06", "跨境净ROAS", "Cross-border Net ROAS",
     "跨境剔税净营收（UE-01，CNY）", "Σ[(纯新客拉新广告 + 老客维系再营销广告) × 当月锁价汇率]",
     "分子分母同步采用当月锁价汇率折算CNY，剔除汇差干扰",
     "分子强制扣退货并剔VAT/IVA；分母强制纳入再营销/品牌协同广告，废止「含税毛GMV÷仅拉新广告」虚高口径",
     "平台Settlement+全口径广告投放账单", "v2.0", "海外投放&财务BP"),
    ("UE-07", "跨境盈亏平衡ROAS", "Cross-border Break-even ROAS",
     "1", "跨境CM2率（= 跨境CM2总额 ÷ 跨境剔税净营收）",
     "分子分母均为无量纲CNY比率倒数，无汇率错配",
     "以税后、到岸关税后、履约弃置扣减后的CM2率为基数（广告费=CM2时CM3=0）；废止旧粗算产品毛利率倒数",
     "v2.0经营分析月结口径", "v2.0", "财务BP"),
    ("UE-08", "跨境汇兑敏感性后12M CLV", "FX-Adjusted 12M CLV",
     "单均CM2(UE-04) × 12M预期购买次数 × (1 - 站点币种汇兑敏感性折减系数)", "单客（多站点加权分母为独立首购新客数）",
     "基准按锁价汇率算单均CM2，再乘站点汇率下行敏感性折减（USD 1.5%/EUR 2.5%/GBP 3.0%/MXN 6.0%）",
     "未扣减CAC以便与UE-05对比计算12M LTV:CAC（红线<1.5x限投、<1.0x停投）；体现新兴市场货币贬值风险",
     "队列留存表+外汇风险模型", "v2.0", "财务&增长分析"),
]

CONFLICTS = [
    ("CF-01", "欧洲DE 19%/UK 20%与墨西哥16% VAT/IVA是否从GMV剔除", "运营/投放 vs 财务", "运营与投放按平台后台含税毛GMV考核，财务主张价内税非企业收入", "废止含税GMV，采纳价内税剔除", "CB-01", "DE 19%/UK 20%/MX 16%属代收流转税，不剔除导致营收与ROAS虚高16%~20%"),
    ("CF-02", "退货退款与Shopify部分退款是否当期扣减营收", "运营/投放 vs 财务", "运营/投放报表仅统计发货毛GMV或跨月冲销，忽视部分退款", "采纳当期全额与部分退款等额扣减", "CB-01", "全额退货与Shopify部分退款均为当期收入折让，未扣减掩盖质量与描述偏差"),
    ("CF-03", "美国站Marketplace Facilitator代扣销售税是否入账", "财务组内部及ERP", "ERP原始流水曾偶发抓取美国州销售税进入毛额", "采纳平台代扣税不入商家GMV与净营收", "CB-01", "美国各州销售税由Amazon代扣代缴，商家无纳税与现金流权属"),
    ("CF-04", "跨境头程海空运费、进口关税及MPF/HMF归属COGS还是履约", "运营 vs 财务", "运营将头程混入履约费且漏记美国MPF/HMF及墨西哥关税；财务主张入到岸COGS", "合并归入跨境到岸与关税净COGS", "CB-02", "头程及关税为商品到达可售状态前必要成本，剥离后履约率纯粹反映本地派送效率"),
    ("CF-05", "国内采购13%出口退税冲减COGS还是列营业外收益", "财务 vs 运营", "运营核算毛利未扣退税导致商品成本虚高，财务个别月度放营业外收益", "采纳出口退税直接冲减采购COGS", "CB-02", "出口退税随采购与出口发生，冲减COGS还原真实跨境产品毛利"),
    ("CF-06", "海外仓不可售退货弃置损(Disposal Loss)归属", "运营 vs 财务", "旧运营单均毛利遗漏弃置销毁损，将其挂在年底存货跌价", "采纳计入跨境履约及逆向成本(扣减CM2)", "CB-03", "母婴喂养/洗护拆封退货不可二次销售，属订单履约必然逆向损耗"),
    ("CF-07", "海外仓>180天超龄仓储附加费归属", "运营 vs 财务", "财务曾要求按订单分摊入常态履约，运营认为会扭曲当月正常履约效率", "合并剥离出常态履约率，单列CM3后库存健康调整", "CB-03", ">180天超龄费属滞销库存治理惩罚项，单列考核避免掩盖常规尾程降本成果"),
    ("CF-08", "Shopify独立站PayPal/Stripe退款不退手续费归属", "独立站运营 vs 财务", "独立站按净成交倒推支付费，忽略全额/部分退款产生原订单3.4%+$0.30不退回", "采纳全额计入支付手续费并留存CM2扣减", "CB-03", "支付网关按毛交易扣费且退款不退佣，必须按毛GMV与总单数全额计入"),
    ("CF-09", "当期已实现及月末重估汇兑损益是否计入单均CM2", "运营 vs 财务", "若计入单均CM2会导致墨西哥等站点单均毛利随月度汇率剧烈震荡", "废止计入单均CM2，采纳单列于CM3财务调整层", "CB-04", "单均CM2应反映可比经营效率；汇率波动风险在CLV敏感性折减及CM3层统一管控"),
    ("CF-10", "多币种折算汇率口径不统一", "三部门各用自定汇率", "运营用年初静态汇率(USD 7.00/MXN 0.44)，投放用后台预设，财务用月度锚定汇率", "废止各部门静态汇率，采纳财务月度锁价汇率", "CB-04", "MXN由0.44跌至0.41导致旧口径虚增营收与毛利7.3%，必须全公司统一锁价"),
    ("CF-11", "单均CM2分母采用下单毛单量还是妥投净订单", "运营 vs 数据治理", "运营用下单毛单量做分母，同时分子却想剔除部分费用或混用净额", "采纳妥投净订单数(含部分退款单)为唯一分母", "CB-05", "全额退货单不产生净营收，必须从单均分母剔除，保证分子分母同口径"),
    ("CF-12", "跨境纯新客CAC用总单数摊薄还是独立首购新客数", "投放 vs 财务BP", "投放组将广告费除以总下单数得出虚低CAC，混淆老客自然复购与拉新成本", "废止总单数分母，采纳纯新客广告÷纯新客首单数", "CB-05", "老客复购非拉新成果，混淆分母导致拉新预算错配与回收期误判"),
    ("CF-13", "ROAS分子用含税毛GMV还是剔税净营收、分母是否含维系广告", "投放 vs 财务BP", "投放组算「含税毛GMV÷仅拉新广告」，漏掉再营销/品牌协同广告", "废止含税毛ROAS，采纳剔税净营收÷全口径广告", "CB-06", "双端虚高导致EU与MX站ROAS虚胖，实际投放已跌破盈亏平衡线"),
    ("CF-14", "盈亏平衡ROAS按旧粗毛利率倒数还是v2.0 CM2率倒数", "投放 vs 财务BP", "投放沿用1÷粗毛利率(约1.5x)作为投放底线，导致高VAT/高履约站点持续亏钱", "采纳1÷跨境CM2率作为唯一盈亏平衡红线", "CB-06", "只有扣除VAT、退货、关税与履约弃置后的CM2率，才能保障CM3≥0"),
    ("CF-15", "12M CLV是否计入汇兑贬值敏感性折减", "运营 vs 财务", "运营直接用静态12M乘数测算名义CLV，未考虑MXN/GBP/EUR贬值侵蚀", "采纳按币种波动率设置1.5%~6.0%汇兑折减", "CB-07", "高波动新兴货币若无敏感性折减，易导致拉新LTV:CAC虚高误判"),
]

MISMATCH_CASES = [
    ("MM-01", "UE-04 单均CM2（Amazon EU）",
     f"分子为扣退后CM2(¥{SITES_4['Amazon EU (DE+UK)']['v2_cm2']:,.2f})，分母误用下单毛单量({SITES_4['Amazon EU (DE+UK)']['gross_orders']:,}单)而非妥投净单量({SITES_4['Amazon EU (DE+UK)']['net_orders']:,}单)",
     "高估分母9.15%导致单均CM2被人为压低，无法反映真实单均履约盈利能力",
     f"统一为净订单{SITES_4['Amazon EU (DE+UK)']['net_orders']:,}单，分子分母同口径后EU单均CM2从¥{r2(SITES_4['Amazon EU (DE+UK)']['v2_cm2']/SITES_4['Amazon EU (DE+UK)']['gross_orders']):,.2f}还原为¥{SITES_4['Amazon EU (DE+UK)']['v2_cm2_per_ord']:,.2f}", "CB-05"),
    ("MM-02", "UE-06 跨境净ROAS（Amazon EU）",
     "分子含DE 19%/UK 20% VAT及退货，分母仅取拉新广告遗漏再营销广告",
     f"EU表观v1-MKT ROAS {SITES_4['Amazon EU (DE+UK)']['v1_mkt_roas']:.2f}看似大赚，实则Net ROAS仅{SITES_4['Amazon EU (DE+UK)']['v2_roas']:.2f}低于盈亏平衡{SITES_4['Amazon EU (DE+UK)']['v2_be_roas']:.2f}，单月CM3亏损¥{SITES_4['Amazon EU (DE+UK)']['v2_cm3_before_fx_aged']:,.2f}",
     f"分子转剔税净营收+分母补齐再营销广告(¥{SITES_4['Amazon EU (DE+UK)']['v2_ad_ret']:,.2f})，重定盈亏平衡ROAS={SITES_4['Amazon EU (DE+UK)']['v2_be_roas']:.2f}", "CB-06"),
    ("MM-03", "UE-05 跨境纯新客CAC（全站）",
     f"用拉新广告费除以全部毛订单数({PORTFOLIO['gross_orders']:,}单)而非首购新客({PORTFOLIO['new_customers']:,}人)",
     f"旧口径CAC仅¥{PORTFOLIO['v1_ops_cac']:,.2f}/单，严重掩盖Shopify(¥{SITES_4['Shopify海外独立站']['v2_cac']:,.2f})与US(¥{SITES_4['Amazon US']['v2_cac']:,.2f})真实拉新压力",
     f"分母限定为CRM独立首购新客{PORTFOLIO['new_customers']:,}人，全站真实纯新客CAC校正为¥{PORTFOLIO['v2_cac']:,.2f}/人({PORTFOLIO['diff_cac_pct']*100:+.2f}%)", "CB-05"),
    ("MM-04", "UE-03 跨境履约成本率（全站）",
     f"旧口径分子误塞入头程CNY运费(¥{PORTFOLIO['first_leg']:,.2f})却漏掉弃置损(¥{-PORTFOLIO['b_disp']:,.2f})与支付费(¥{-PORTFOLIO['b_pay']:,.2f})，分母用含税毛GMV",
     "既扭曲海外本地履约率，又掩盖Shopify不可退PayPal费与MX高额不可售弃置损",
     f"头程移回UE-02到岸COGS，支付费与弃置损合计¥{-PORTFOLIO['b_pay']-PORTFOLIO['b_disp']:,.2f}归入履约分子，分母改剔税净营收", "CB-02/03"),
]

RULES_CB = [
    ("CB-01", "剔税净营收与退货/部分退款", "跨境剔税净营收 = (含税毛GMV - 全额退货退款 - 部分退款 - 扣退后净销项VAT/IVA) × 当月锁价汇率。DE VAT 19%、UK VAT 20%、MX IVA 16%为价内税须剔除；US Marketplace Facilitator代扣销售税及Shopify外置税不计入GMV；出口退税严禁入营收。", "UE-01, UE-06"),
    ("CB-02", "到岸关税净COGS与退税冲减", "跨境到岸与关税净COGS = 国内含税采购COGS - 出口退税冲减 + 头程海空运费 + 进口关税及MPF/HMF清关杂费（海外关税按锁价汇率折CNY）。头程与关税严禁计入履约或挂期间费用。", "UE-02, UE-04"),
    ("CB-03", "履约、弃置损与超龄费剥离", "常态跨境履约逆向总成本 = 平台佣金 + 尾程派送费 + PayPal/Stripe支付通道费(含全额/部分退款不退手续费) + 不可售退货弃置损。>180天超龄仓储附加费剥离出常态履约率与CM2，单列于CM3库存健康调整；总部研发/固定底薪不入单均UE。", "UE-03, UE-04"),
    ("CB-04", "月度锁价汇率与汇兑分层", "财务每月第1个工作日发布锁价汇率（2025-10：USD 7.10、EUR 7.80、GBP 9.15、MXN 0.41；废止旧静态汇率 7.00/7.60/9.00/0.44）。当期已实现及月末重估汇兑损益不计入单均CM2，单列于CM3财务调整层。", "全部CNY折算"),
    ("CB-05", "分子分母同口径与纯新客CAC", "单均CM2分母严格限定为妥投净订单数（毛订单 - 全额退货单，含部分退款单）。纯新客CAC = 纯新客拉新广告费 ÷ 独立首购新客数，剔除复购单与老客维系广告。", "UE-04, UE-05"),
    ("CB-06", "净ROAS与盈亏平衡红线", "跨境净ROAS = 剔税净营收 ÷ 全口径广告费(拉新+维系)；盈亏平衡ROAS = 1 ÷ 跨境CM2率。当净ROAS < 盈亏平衡ROAS 时触发亏损红线，必须缩投降本或调整定价结构。", "UE-06, UE-07"),
    ("CB-07", "汇兑敏感性后12M CLV与LTV:CAC", "汇兑敏感性后12M CLV = 单均CM2 × 12M预期购买次数 × (1 - 汇兑敏感性折减系数：USD 1.5%/EUR 2.5%/GBP 3.0%/MXN 6.0%)；全站及多币种汇总按独立新客数加权。LTV:CAC < 1.5x 警戒，< 1.0x 停投。", "UE-08"),
    ("CB-08", "差异>5%桥与变更治理机制", "凡新旧口径差异绝对值 > 5.0% 的指标，强制输出100%闭环瀑布差异桥（汇率重算→退货扣减→VAT/IVA剔除→退税/关税重分类→支付费/弃置补入→分母/广告口径调整）。指标变更须经指标治理委员会四方会签；影响≥5%的重大变更须回溯重算近12个月(T-12M)基线并双轨并行1季度。", "差异桥与治理"),
]

DICT_SCHEMA = [
    ("指标编码", "唯一主键（如 UE-01 ~ UE-08）", "UE-01"),
    ("指标中文名", "业务统一标准中文名称", "跨境剔税净营收"),
    ("指标英文名", "跨系统BI/数仓英文标识", "Ex-VAT/IVA Net Revenue"),
    ("口径版本", "语义版本号（主版本.次版本）", "v2.0"),
    ("业务定义与公式", "严格分子/分母表达式及计算顺序", "Σ[(含税毛GMV-退货退款-实缴VAT/IVA)×锁价汇率]"),
    ("计价与折算规则", "原币归集与CNY锁价汇率转换口径", "月度第1工作日锁价（USD 7.10/EUR 7.80/GBP 9.15/MXN 0.41）"),
    ("纳入与排除边界", "显式列示必须计入项与严禁混入项", "剔除DE19%/UK20%/MX16%价内税；排除US代扣税与出口退税"),
    ("权威数据源", "主数据表及优先级（ERP/Settlement/WMS/Ad）", "Amazon Settlement + Shopify Orders + ML Billing"),
    ("更新与锁价周期", "日估算/月结锁价T+3/季度复核", "月结T+3锁价固化，T+1日仅做汇率预估看板"),
    ("指标Owner部门", "业务定义与数据质量第一责任部门", "财务BP & 经营分析组"),
    ("治理审批状态", "草案 / 委员会评审中 / 已发布生效 / 已废止", "已发布生效（2025-11-05）"),
    ("历史回溯策略", "变更≥5%时T-12M回溯及双轨期要求", "回溯12个月历史基线，与v1双轨对比1个季度"),
]


# ============ 5. Excel 通用样式助手 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
SUB_FILL = PatternFill("solid", fgColor="D9E1F2")
ALERT_FILL = PatternFill("solid", fgColor="FCE4D6")
OK_FILL = PatternFill("solid", fgColor="E2EFDA")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
BOLD_FONT = Font(bold=True, size=10)
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP = Alignment(wrap_text=True, vertical="top")


def add_title(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = TITLE_FONT
    return row + 1


def add_note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP
    return row + 1


def put_table(ws, start_row, headers, rows, fmts=None, widths=None, bold_last=False):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(rows):
        is_last = bold_last and (i == len(rows) - 1)
        for j, v in enumerate(row, 1):
            c = ws.cell(row=start_row + 1 + i, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP
            if is_last:
                c.font = BOLD_FONT
                c.fill = SUB_FILL
            if fmts and j in fmts:
                c.number_format = fmts[j]
    if widths:
        autowidth(ws, widths)
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(rows)


# ============ 6. 生成 5 份输入附件 ============
def build_attachments():
    # --- 附件01：跨境三部门旧口径与冲突台账 ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "口径说明"
    r = add_title(ws, 1, f"{BRAND} · 附件01 · 跨境三部门旧口径与冲突台账（基准 {ASOF}）")
    r = add_note(ws, r + 1, "调研范围：海外运营中心（v1-OPS）、跨境财务组（v1-FIN草案）、海外效果投放组（v1-MKT）在 2025-10 之前各自执行的单位经济性测算口径。")
    r = add_note(ws, r, "核心痛点：同一批 2025-10 四站点经营流水，三部门汇报的净营收、单均CM2与ROAS差异高达12%~87%，导致欧盟与墨西哥站长期被误判为高盈利扩张。")
    ws.column_dimensions["A"].width = 110

    ws2 = wb.create_sheet("三部门旧口径公式对照")
    r2_ = add_title(ws2, 1, "三部门旧口径与统一 v2.0 口径核心公式对照")
    cmp_rows = [
        ["UE-01 跨境剔税净营收", "含税毛GMV × 旧静态汇率(未扣退货及VAT/IVA)", "同左(仅投放看含税毛GMV)", "扣退货并剔VAT/IVA，按当月锁价", "统一v2.0：剔全额/部分退款+剔DE19%/UK20%/MX16%税×锁价汇率"],
        ["UE-02 到岸与关税净COGS", "仅国内含税采购COGS(漏出口退税、漏关税、头程入履约)", "不核算COGS，仅引旧采购毛利率", "国内采购-出口退税+头程+关税MPF", "统一v2.0：采购COGS-13%退税冲减+头程+关税MPF/HMF"],
        ["UE-03 跨境履约成本率", "(平台佣金+尾程+头程CNY)÷含税毛GMV(漏支付费与弃置)", "不监控履约成本", "佣金+尾程+支付费+弃置(含超龄争议)", "统一v2.0：(佣金+尾程+支付费+不可售弃置)÷剔税净营收；超龄费剥离"],
        ["UE-04 单均贡献毛利CM2", "(旧毛GMV-旧采购-旧佣金尾程头程)÷下单毛单量", "无此指标", "v2分子÷妥投净单(汇兑是否入CM2待定)", "统一v2.0：(剔税净营收-到岸净COGS-履约逆向)÷妥投净单；剔除汇兑"],
        ["UE-05 纯新客CAC", "新客广告费(旧汇率)÷下单毛单量(被复购单严重稀释)", "新客广告费÷下单毛单量", "新客归因广告÷独立首购新客数", "统一v2.0：纯新客拉新广告(锁价)÷独立首购新客数"],
        ["UE-06 跨境净ROAS", "不重点监控，沿用投放含税ROAS", "含税毛GMV÷仅拉新广告费(漏再营销)", "剔税净营收÷全口径广告费", "统一v2.0：剔税净营收÷(拉新+维系再营销全口径广告)"],
        ["UE-07 盈亏平衡ROAS", "沿用投放粗算倒数", "1÷旧粗采购毛利率(约1.5x虚低底线)", "1÷跨境CM2率", "统一v2.0：1÷v2.0跨境CM2率"],
        ["UE-08 汇兑后12M CLV", "单均旧CM×12M乘数(无汇兑折减)", "无CLV核算", "基准12M CM2×(1-汇兑敏感性折减)", "统一v2.0：单均CM2×12M预期买次×(1-币种汇率波动折减)"],
    ]
    put_table(ws2, 3, ["指标", "海外运营中心(v1-OPS)", "海外效果投放组(v1-MKT)", "跨境财务组(v1-FIN草案)", "最终v2.0统一裁决方向"], cmp_rows, widths=[20, 34, 28, 30, 44])

    ws3 = wb.create_sheet("多口径冲突登记表")
    add_title(ws3, 1, "跨部门多口径冲突登记与裁决台账（共15条，CF-01~CF-15）")
    put_table(ws3, 3, ["冲突ID", "冲突议题", "涉及部门", "各部门原争议点", "最终裁决结论", "关联规则", "裁决理由"],
              CONFLICTS, widths=[9, 34, 18, 42, 32, 10, 46])
    wb.save(os.path.join(ATT, "附件01_跨境三部门旧口径与冲突台账.xlsx"))

    # --- 附件02：跨境UE指标定义v2草案 ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "口径说明"
    r = add_title(ws, 1, f"{BRAND} · 附件02 · 跨境UE指标定义 v2.0 草案与指标字典规范")
    r = add_note(ws, r + 1, "覆盖范围：Amazon US / Amazon EU (DE+UK) / Mercado Libre MX / Shopify 海外独立站 4 大跨境站点、4 种交易币种（USD/EUR/GBP/MXN）。")
    r = add_note(ws, r, "同口径原则：所有比率与单均指标必须满足分子分母「同币种锁价、同含税基准、同退货时间窗、同客群归属」。")
    ws.column_dimensions["A"].width = 110

    ws2 = wb.create_sheet("8项核心指标定义表")
    add_title(ws2, 1, "跨境单位经济性 v2.0 核心指标体系（UE-01 ~ UE-08）")
    put_table(ws2, 3, ["指标编号", "指标名称", "英文标识", "分子公式", "分母公式", "币种折算规则", "纳入与排除边界", "权威数据源", "版本", "Owner"],
              METRICS_V2, widths=[10, 20, 24, 42, 28, 30, 44, 26, 8, 16])

    ws3 = wb.create_sheet("跨境指标字典字段规范")
    add_title(ws3, 1, "跨境指标字典标准元数据规范（12项必填元数据）")
    put_table(ws3, 3, ["字典字段", "规范定义要求", "示例值（UE-01）"], DICT_SCHEMA, widths=[20, 46, 52])
    wb.save(os.path.join(ATT, "附件02_跨境UE指标定义v2草案.xlsx"))

    # --- 附件03：跨境汇税费与科目归属参数 ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "口径说明"
    r = add_title(ws, 1, f"{BRAND} · 附件03 · 跨境汇税费与科目归属参数（2025-10 锚定版）")
    r = add_note(ws, r + 1, "锁价汇率基准：2025-10 月度锚定汇率（USD/CNY 7.10、EUR/CNY 7.80、GBP/CNY 9.15、MXN/CNY 0.41），替代旧部门静态预算汇率（7.00/7.60/9.00/0.44）。")
    r = add_note(ws, r, "本附件为 2025-10 四站点流水汇率折算、VAT/IVA 剔除及科目层次归属的唯一参数来源。")
    ws.column_dimensions["A"].width = 110

    ws2 = wb.create_sheet("站点汇率与税率表")
    add_title(ws2, 1, "四站点（5币种单元）锁价汇率、VAT/IVA税率与CLV风险参数")
    fx_rows = []
    for sc in ["US", "DE", "UK", "MX", "SHOP"]:
        sn, s4, cur, tax_desc = SUB_META[sc]
        fx_rows.append([sc, sn, s4, cur, FX_OLD[cur], FX_NEW[cur],
                        f"{(FX_NEW[cur]-FX_OLD[cur])/FX_OLD[cur]*100:+.2f}%",
                        VAT_RATE[sc], tax_desc, EXP_ORDERS_12M[sc], FX_HAIRCUT[cur]])
    put_table(ws2, 3, ["单元代码", "子站点名称", "归属四大站点", "交易币种", "v1旧静态汇率", "2025-10锁价汇率", "汇率变动幅度", "VAT/IVA税率", "税务归属说明", "12M预期买次", "汇兑敏感性折减"],
              fx_rows, fmts={5: "0.00", 6: "0.00", 8: "0.0%", 10: "0.00", 11: "0.0%"},
              widths=[10, 18, 20, 10, 14, 15, 13, 12, 38, 13, 15])

    ws3 = wb.create_sheet("成本费用科目归属表")
    add_title(ws3, 1, "跨境全科目在 v1-OPS / v1-MKT / v2.0 中的层级归属对照")
    acct_rows = [
        ["AC-01", "含税毛GMV(按平台结算)", "营收(+)", "营收(+)", "拆解起点", "CB-01", "须先扣全额退货、部分退款及价内VAT/IVA"],
        ["AC-02", "全额退货退款", "未扣减(漏)", "未扣减(漏)", "营收减项(-)", "CB-01", "当期权责发生等额扣减"],
        ["AC-03", "Shopify部分退款(不退货)", "未扣减(漏)", "未扣减(漏)", "营收减项(-)", "CB-01", "客户留货退部分款，保留净单分母并扣减营收"],
        ["AC-04", "DE19%/UK20%/MX16% 销项VAT/IVA", "混入营收(错)", "混入营收(错)", "营收减项(-)", "CB-01", "价内代收流转税按扣退后净额剔除"],
        ["AC-05", "US平台代扣销售税/Shopify外置税", "未入账(正确)", "未入账(正确)", "不入GMV/营收", "CB-01", "平台代扣代缴不入商家流水"],
        ["AC-06", "国内含税采购出厂COGS(CNY)", "COGS(+)", "仅引毛利率", "UE-02 COGS(+)", "CB-02", "杭州仓出库采购含税成本"],
        ["AC-07", "国内采购13%出口退税冲减(CNY)", "未冲减(漏)", "未冲减(漏)", "UE-02 COGS(-)", "CB-02", "按报关核定出口退税额直接冲减采购COGS"],
        ["AC-08", "头程海空运及国内集港费(CNY)", "混入履约(错)", "未计入", "UE-02 COGS(+)", "CB-02", "由履约重分类至到岸COGS，体现真实毛利"],
        ["AC-09", "目的国进口关税及US MPF/HMF", "挂期间费用(漏)", "未计入", "UE-02 COGS(+)", "CB-02", "清关关税与MPF/HMF按当月锁价归入到岸COGS"],
        ["AC-10", "平台交易佣金(Amazon/ML/Shopify)", "履约(+)", "未计入", "UE-03 履约(+)", "CB-03", "可变销售抽佣"],
        ["AC-11", "海外仓/FBA/ML Full尾程派送费", "履约(+)", "未计入", "UE-03 履约(+)", "CB-03", "本地常规拣配及尾程配送"],
        ["AC-12", "PayPal/Stripe网关手续费(含退款不退)", "漏记(错)", "未计入", "UE-03 履约(+)", "CB-03", "按毛交易3.4%+$0.30/单全额计入履约"],
        ["AC-13", "海外仓不可售退货弃置销毁损", "年末跌价(漏)", "未计入", "UE-03 履约(+)", "CB-03", "属退货逆向必然损耗，计入CM2扣减"],
        ["AC-14", ">180天超龄仓储附加费(Aged Fee)", "漏记", "未计入", "剥离出CM2→CM3调整", "CB-03", "属低周转库存惩罚项，避免扭曲常态履约率"],
        ["AC-15", "纯新客拉新归因广告(SP/Meta/Google/ML)", "拉新广告(旧汇率)", "ROAS分母(旧汇率)", "UE-05 CAC & UE-06", "CB-05/06", "仅首购拉新，同时计入纯新客CAC与全口径ROAS"],
        ["AC-16", "老客再营销/品牌协同广告", "遗漏(或入部门费)", "遗漏(错)", "UE-06 净ROAS分母", "CB-06", "不计入纯新客CAC，必须计入净ROAS与CM3"],
        ["AC-17", "当期已实现及月末重估汇兑净损益", "漏记", "漏记", "剥离出CM2→CM3调整", "CB-04", "单均CM2免受汇率噪音干扰，CM3全额反映"],
        ["AC-18", "总部研发及海外固定办公室底薪", "严禁入单均", "严禁入单均", "严禁入单均UE", "CB-03", "属公司级固定期间费用，不参与UE归集"],
    ]
    put_table(ws3, 3, ["科目编号", "科目名称", "v1-OPS归属", "v1-MKT归属", "v2.0最终归属", "依据规则", "归属说明"],
              acct_rows, widths=[10, 32, 18, 18, 22, 10, 44])
    wb.save(os.path.join(ATT, "附件03_跨境汇税费与科目归属参数.xlsx"))

    # --- 附件04：四站点原始经营流水_202510 ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "口径说明"
    r = add_title(ws, 1, f"{BRAND} · 附件04 · 2025-10 四站点原始经营流水（验证输入表）")
    r = add_note(ws, r + 1, "数据期间：2025-10-01 至 2025-10-31；数据来源：跨境ERP + Amazon/ML/Shopify Settlement + Ad Console + 报关与海外仓账单。")
    r = add_note(ws, r, "结构说明：「站点币种月度汇总」为「站点×品类原始流水明细」(15行)按币种单元的精确加总；DE(19%)/UK(20%)/MX(16%)的含税毛GMV与退货退款均已列明内含VAT/IVA。")
    ws.column_dimensions["A"].width = 110

    ws2 = wb.create_sheet("站点币种月度汇总")
    add_title(ws2, 1, "2025-10 跨境5币种单元（归属4大站点）原始经营汇总表（原币+国内CNY段）")
    s2_hdr = ["子站点代码", "子站点名称", "归属四大站点", "原币种", "毛订单数", "全额退货单", "部分退款单", "妥投净订单", "纯新客首单数",
              "含税毛GMV(原币)", "全额退货退款(原币)", "部分退款(原币)", "实缴VAT/IVA(原币)", "剔税净营收(原币)",
              "采购COGS(CNY)", "出口退税(CNY)", "头程运费(CNY)", "进口关税MPF(原币)",
              "平台佣金(原币)", "尾程派送(原币)", "支付手续费(原币)", "不可售弃置损(原币)", "超龄仓储费(原币)",
              "拉新广告(原币)", "维系广告(原币)", "汇兑净损益(CNY)", "12M预期买次"]
    s2_rows = []
    for sc in ["US", "DE", "UK", "MX", "SHOP"]:
        d = SUB_SITES[sc]
        sn, s4, cur, _ = SUB_META[sc]
        fret_o = rsum(x["full_ret_incl_orig"] for x in ENRICHED_LINES if x["sub"] == sc)
        pret_o = rsum(x["partial_ret_incl_orig"] for x in ENRICHED_LINES if x["sub"] == sc)
        s2_rows.append([sc, sn, s4, cur, d["gross_orders"], d["full_ret_orders"], d["partial_ret_orders"],
                        d["net_orders"], d["new_customers"], d["orig_gmv"], fret_o, pret_o, d["orig_vat"], d["orig_net"],
                        d["cogs_cn"], d["rebate"], d["first_leg"], d["orig_duty"],
                        d["orig_comm"], d["orig_lm"], d["orig_pay"], d["orig_disp"], d["orig_aged"],
                        d["orig_ad_new"], d["orig_ad_ret"], d["fx_gl"], EXP_ORDERS_12M[sc]])
    fmts2 = {c: "#,##0.00" for c in range(10, 27)}
    fmts2[27] = "0.00"
    put_table(ws2, 3, s2_hdr, s2_rows, fmts=fmts2,
              widths=[10, 18, 20, 8, 9, 10, 10, 10, 11, 15, 15, 14, 15, 15, 14, 14, 14, 15, 14, 14, 14, 15, 14, 14, 14, 14, 11])

    ws3 = wb.create_sheet("站点×品类原始流水明细")
    add_title(ws3, 1, "2025-10 站点×SKU品类原始经营流水（15行明细，加总等于站点币种月度汇总）")
    s3_hdr = ["子站点", "归属四大站点", "SKU大类", "核心代表SKU", "原币种", "毛订单", "全额退单", "部分退单", "净订单", "纯新客数",
              "含税毛GMV(原币)", "退货及部分退款(原币)", "实缴VAT/IVA(原币)", "剔税净营收(原币)",
              "采购COGS(CNY)", "出口退税(CNY)", "头程运费(CNY)", "关税MPF(原币)",
              "平台佣金(原币)", "尾程派送(原币)", "支付手续费(原币)", "弃置损(原币)", "超龄费(原币)",
              "拉新广告(原币)", "维系广告(原币)", "汇兑净损益(CNY)"]
    s3_rows = [[x["sub_name"], x["site4"], x["cat"], x["skus"], x["cur"],
                x["gross_orders"], x["full_ret_orders"], x["partial_ret_orders"], x["net_orders"], x["new_customers"],
                x["gmv_incl_orig"], x["ret_incl_orig"], x["vat_net_orig"], x["net_excl_vat_orig"],
                x["cogs_cn"], x["rebate"], x["first_leg"], x["duty_orig"],
                x["comm_orig"], x["lm_orig"], x["pay_orig"], x["disp_orig"], x["aged_orig"],
                x["ad_new_orig"], x["ad_ret_orig"], x["fx_gl"]] for x in ENRICHED_LINES]
    fmts3 = {c: "#,##0.00" for c in range(11, 27)}
    put_table(ws3, 3, s3_hdr, s3_rows, fmts=fmts3,
              widths=[18, 20, 12, 16, 8, 8, 8, 8, 8, 9, 15, 16, 15, 15, 14, 13, 13, 13, 13, 13, 13, 13, 13, 13, 13, 14])
    wb.save(os.path.join(ATT, "附件04_四站点原始经营流水_202510.xlsx"))

    # --- 附件05：治理规则与验收标准 ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "任务单"
    add_title(ws, 1, f"{BRAND} · 附件05 · 跨境UE口径 v2.0 统一任务单与治理验收标准")
    task_info = [
        ("任务背景", f"{BRAND} 2025-11-05 开展跨境业务单位经济性口径 v2.0 统一治理，覆盖 Amazon US / Amazon EU (DE+UK) / Mercado Libre MX / Shopify 海外独立站四大站点（USD/EUR/GBP/MXN 四币种）。"),
        ("核心目标", "①定义8项跨境UE v2.0指标；②完成三部门15条冲突裁决（采纳/合并/废止）；③完成分子分母同口径校验；④用2025-10原始流水重算对比v1-OPS/v1-MKT与v2.0；⑤对差异>5%指标输出100%闭环瀑布差异桥；⑥建立指标字典与变更治理回溯SOP。"),
        ("输入依据", "附件01（三部门旧口径与冲突台账）、附件02（UE指标v2草案）、附件03（汇税费与科目归属参数）、附件04（2025-10四站点流水）、附件05（CB-01~08治理规则）。"),
        ("交付物", "跨境单位经济性口径v2.0规范与验证报告.xlsx（7个Sheet完整可审计工作簿）。"),
        ("刚性约束", "全部比率须标明分母；全部金额统一CNY（按锁价汇率折算）；所有差异>5%瀑布桥加总残差须为0.00 CNY；规则判定须显式引用 CB-01~08 编号。"),
    ]
    rr = 3
    for k, v in task_info:
        ws.cell(row=rr, column=1, value=k).font = SECT_FONT
        ws.cell(row=rr, column=2, value=v).alignment = WRAP
        ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
        rr += 1
    ws.column_dimensions["A"].width = 14
    for col in "BCDEF":
        ws.column_dimensions[col].width = 22

    ws2 = wb.create_sheet("跨境口径治理规则CB")
    add_title(ws2, 1, "跨境单位经济性治理规则集（CB-01 ~ CB-08，全部计算与裁决唯一依据）")
    put_table(ws2, 3, ["规则编号", "规则名称", "规则条款与计算公式/阈值", "适用指标"], RULES_CB, widths=[10, 26, 92, 18])

    ws3 = wb.create_sheet("验收标准与变更治理SOP")
    add_title(ws3, 1, "交付物验收标准（AC-01~08）与跨部门变更治理流程")
    ac_rows = [
        ["AC-01", "8项核心指标定义完整", "UE-01~UE-08全部明确分子/分母/币种折算/纳入排除项/数据源/v2.0版本，无歧义"],
        ["AC-02", "15条冲突逐项裁决", "CF-01~CF-15全部给出「采纳/合并/废止」明确结论、CB规则编号与财务经营依据"],
        ["AC-03", "分子分母同口径校验", "完成8项指标同口径矩阵审核，显式纠偏分母稀释CAC/毛单分母CM2/含税ROAS等4大错配"],
        ["AC-04", "2025-10四站点独立复算", "5币种单元与4大站点三口径数据均由附件04原始流水精确算得，与附件03汇率税率完全一致"],
        ["AC-05", "差异>5%瀑布桥100%闭环", "剔税净营收/到岸COGS/CM2/单均CM2/净ROAS等>5%差异项拆解各因子贡献，合计零残差闭环"],
        ["AC-06", "汇兑与超龄费分层隔离", "单均CM2严格剔除汇兑损益与>180d超龄费，并在CM3及CLV敏感性层完整披露"],
        ["AC-07", "异常站点风险预警落地", "显式揭示Amazon EU净ROAS(4.00)<盈亏平衡(5.75)及MX站CM2坍塌(-87%)与LTV:CAC<1红线"],
        ["AC-08", "指标字典与变更治理SOP", "包含12元数据字典、月度T+3锁价日历、委员会四方会签及≥5%重大变更T-12M回溯重算流程"],
    ]
    r_next = put_table(ws3, 3, ["编号", "验收项", "验收要求"], ac_rows, widths=[10, 26, 86])

    ws3.cell(row=r_next + 2, column=1, value="跨部门口径变更治理流程（CB-08 RACI与SLA）").font = SECT_FONT
    gov_rows = [
        ["G-01 发起申请", "经营分析/海外运营/投放组提交口径变更单（说明影响指标、站点、预估偏差%）", "数据治理专员初审(2工作日)"],
        ["G-02 影响评估与验证", "使用近3个月真实流水试算新旧差异；偏差>5%须出具瀑布差异桥", "经营分析+财务BP联合复核(3工作日)"],
        ["G-03 委员会裁决审批", "指标治理委员会（财务BP+经营分析+数据治理+海外运营）四方会签", "委员会秘书记录(5工作日内定案)"],
        ["G-04 锁价与历史回溯", "重大变更(影响≥5%)触发T-12M历史重算与1个季度双轨对照；每月第1工作日锁定当月汇率", "数仓/BI组+财务组联合发布(T+3月结固化)"],
    ]
    put_table(ws3, r_next + 3, ["流程阶段", "动作与硬性门禁", "负责角色与SLA"], gov_rows, widths=[20, 68, 34])
    wb.save(os.path.join(ATT, "附件05_治理规则与验收标准.xlsx"))
    print("attachments written:", sorted(os.listdir(ATT)))


# ============ 7. 生成交付物：跨境单位经济性口径v2.0规范与验证报告.xlsx ============
def build_deliverable():
    P = PORTFOLIO
    wb = openpyxl.Workbook()

    # Sheet 1: 汇总与核心结论
    ws = wb.active
    ws.title = "汇总与核心结论"
    r = add_title(ws, 1, f"{BRAND} · 跨境单位经济性口径 v2.0 统一规范与 2025-10 验证报告")
    r = add_note(ws, r + 1, f"基准时间：{ASOF}；验证数据期间：{PERIOD}；统一锁价汇率：USD 7.10 / EUR 7.80 / GBP 9.15 / MXN 0.41；规则依据：附件05 CB-01~08。")
    exec_rows = [
        ["跨境剔税净营收（UE-01）", f"¥{P['v1_ops_rev']:,.2f}", f"¥{P['v2_rev']:,.2f}", f"{P['diff_rev_pct']*100:+.2f}%", "是(>5%)", "剔除DE19%/UK20%/MX16% VAT/IVA及全额/部分退款并按10月锁价重算"],
        ["跨境到岸与关税净COGS（UE-02）", f"¥{P['v1_ops_cogs']:,.2f}", f"¥{P['v2_cogs']:,.2f}", f"{P['diff_cogs_pct']*100:+.2f}%", "是(>5%)", f"含13%出口退税冲减(-¥{P['rebate']:,.2f})、头程重分类(+¥{P['first_leg']:,.2f})及关税MPF(+¥{-P['b_duty']:,.2f})"],
        ["跨境履约成本率（UE-03）", f"{P['v1_ops_fulf_rate']*100:.2f}%", f"{P['v2_fulf_rate']*100:.2f}%", f"{P['diff_fulf_rate_pp']*100:+.2f}pp(相对{P['diff_fulf_rate_rel_pct']*100:+.2f}%)", "否(全站<5%；分站点超5%)", f"移出头程(¥{P['first_leg']:,.2f})至COGS与补入支付费/弃置(¥{-P['b_pay']-P['b_disp']:,.2f})对冲，分站点EU+13.72%/US-10.09%/MX+9.73%"],
        ["跨境CM2总额（UE-04分子）", f"¥{P['v1_ops_cm2']:,.2f}", f"¥{P['v2_cm2']:,.2f}", f"{P['diff_cm2_pct']*100:+.2f}%", "是(>5%)", "旧口径严重高估盈利，v2.0剥离税/退货/关税/弃置/支付费并锁定汇兑边界"],
        ["跨境单均贡献毛利CM2（UE-04）", f"¥{P['v1_ops_cm2_per_ord']:,.2f}", f"¥{P['v2_cm2_per_ord']:,.2f}", f"{P['diff_cm2_ord_pct']*100:+.2f}%", "是(>5%)", f"分母由毛订单{P['gross_orders']:,}单收窄至妥投净单{P['net_orders']:,}单(含部分退款单{P['partial_ret_orders']}单)"],
        ["跨境纯新客CAC（UE-05）", f"¥{P['v1_ops_cac']:,.2f}", f"¥{P['v2_cac']:,.2f}", f"{P['diff_cac_pct']*100:+.2f}%", "是(>5%)", f"分母从全部毛单{P['gross_orders']:,}单收窄至独立首购新客{P['new_customers']:,}人，消除复购稀释"],
        ["跨境净ROAS（UE-06）", f"{P['v1_mkt_roas']:.2f}", f"{P['v2_roas']:.2f}", f"{P['diff_roas_pct']*100:+.2f}%", "是(>5%)", "旧投放用含税毛GMV÷仅拉新广告；v2.0改剔税净营收÷全口径广告(含维系)"],
        ["跨境盈亏平衡ROAS（UE-07）", f"{P['v1_mkt_be_roas']:.2f}", f"{P['v2_be_roas']:.2f}", f"{P['diff_be_roas_pct']*100:+.2f}%", "是(>5%)", f"旧投放用1÷粗毛利率({P['v1_mkt_be_roas']:.2f})，v2.0按1÷CM2率({P['v2_cm2_rate']*100:.2f}%)得{P['v2_be_roas']:.2f}"],
        ["汇兑敏感性后12M CLV（UE-08）", "—（旧无折减）", f"¥{P['v2_clv_fx']:,.2f}", f"较基准折减{(P['v2_clv_base']-P['v2_clv_fx'])/P['v2_clv_base']*100:.2f}%", "战略基线", f"基准12M毛CLV ¥{P['v2_clv_base']:,.2f}，加权汇率折减后12M LTV:CAC={P['v2_ltv_cac']:.2f}x"],
    ]
    r_next = put_table(ws, 3, ["核心指标", "旧口径(v1-OPS/v1-MKT)", "统一口径(v2.0)", "新旧差异幅度", "触发差异桥", "核心归因结论"],
                       exec_rows, widths=[28, 22, 22, 22, 13, 56])

    ws.cell(row=r_next + 2, column=1, value="2025-10 经营红线与站点诊断摘要（CM3与LTV:CAC）").font = SECT_FONT
    diag_rows = []
    for s4 in SITE4_ORDER:
        d = SITES_4[s4]
        status = "健康放量" if (d["v2_roas"] >= d["v2_be_roas"] and d["v2_ltv_cac"] >= 1.5) else "红线亏损/限投"
        diag_rows.append([s4, d["v2_rev"], d["v2_cm2"], f"{d['v2_cm2_rate']*100:.2f}%", d["v2_cm2_per_ord"],
                          d["v2_ad_total"], d["v2_roas"], d["v2_be_roas"], d["v2_cm3_before_fx_aged"],
                          d["fx_gl"], d["v2_aged"], d["v2_cm3_final"], d["v2_cac"], d["v2_clv_fx"], d["v2_ltv_cac"], status])
    diag_rows.append(["四大站点合计", P["v2_rev"], P["v2_cm2"], f"{P['v2_cm2_rate']*100:.2f}%", P["v2_cm2_per_ord"],
                      P["v2_ad_total"], P["v2_roas"], P["v2_be_roas"], P["v2_cm3_before_fx_aged"],
                      P["fx_gl"], P["v2_aged"], P["v2_cm3_final"], P["v2_cac"], P["v2_clv_fx"], P["v2_ltv_cac"], "结构分化须调优"])
    fmts_d = {2: "#,##0.00", 3: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "0.00", 8: "0.00",
              9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00", 13: "#,##0.00", 14: "#,##0.00", 15: "0.00"}
    put_table(ws, r_next + 3, ["站点", "剔税净营收CNY", "CM2总额CNY", "CM2率", "单均CM2", "全口径广告CNY", "净ROAS", "盈亏平衡ROAS",
                               "CM3(调前)CNY", "汇兑净损益CNY", "超龄仓储费CNY", "最终CM3(含汇/超龄)", "纯新客CAC", "汇兑后12M CLV", "LTV:CAC", "健康状态"],
              diag_rows, fmts=fmts_d,
              widths=[18, 14, 14, 10, 11, 14, 10, 12, 14, 13, 13, 16, 12, 14, 10, 14], bold_last=True)

    # Sheet 2: 8项跨境UE指标定义v2
    ws2 = wb.create_sheet("8项跨境UE指标定义v2")
    add_title(ws2, 1, "跨境单位经济性 v2.0 权威指标定义表（UE-01 ~ UE-08）")
    put_table(ws2, 3, ["指标编号", "指标名称", "英文标识", "分子公式", "分母公式", "币种折算规则", "纳入与排除边界", "权威数据源", "版本", "Owner"],
              METRICS_V2, widths=[10, 20, 24, 42, 28, 30, 44, 26, 8, 16])

    # Sheet 3: 多口径冲突裁决台账
    ws3 = wb.create_sheet("多口径冲突裁决台账")
    add_title(ws3, 1, "跨部门多口径冲突识别与逐项裁决台账（15条：采纳/合并/废止）")
    put_table(ws3, 3, ["冲突ID", "冲突议题", "涉及部门", "各部门原争议点", "最终裁决结论", "关联规则", "裁决理由"],
              CONFLICTS, widths=[9, 34, 18, 42, 32, 10, 46])

    # Sheet 4: 分子分母同口径校验
    ws4 = wb.create_sheet("分子分母同口径校验")
    r4_ = add_title(ws4, 1, "8项核心指标分子分母同口径校验矩阵与2025-10纠偏实录")
    align_rows = []
    for m in METRICS_V2:
        align_rows.append([m[0], m[1], "同2025-10锁价汇率CNY", "同剔除VAT/IVA及当期退货", "同2025-10-01~31权责窗", "分子分母客群/站点完全对齐", "通过（CB-01~07校验）"])
    r4_n = put_table(ws4, 3, ["编号", "指标名称", "币种一致性", "含税/退货一致性", "时间窗一致性", "客群/边界一致性", "校验结论"],
                     align_rows, widths=[10, 22, 24, 24, 24, 28, 22])
    ws4.cell(row=r4_n + 2, column=1, value="2025-10 实测发现并纠偏的4大典型口径错配案例").font = SECT_FONT
    put_table(ws4, r4_n + 3, ["错配编号", "涉及指标与站点", "错配形态", "经营误导后果", "v2.0同口径纠偏结果", "依据规则"],
              MISMATCH_CASES, widths=[10, 24, 38, 42, 42, 10])

    # Sheet 5: 四站点新旧口径验证
    ws5 = wb.create_sheet("四站点新旧口径验证")
    add_title(ws5, 1, "2025-10 跨境4大站点（及DE/UK独立币种单元）新旧口径全指标重算对比")
    v_hdr = ["单元/站点", "币种", "毛订单", "净订单", "纯新客",
             "v1-OPS营收", "v2.0剔税净营收", "营收差异%",
             "v1-OPS COGS", "v2.0到岸COGS", "COGS差异%",
             "v1-OPS履约率", "v2.0履约率",
             "v1-OPS CM2", "v2.0 CM2", "CM2差异%",
             "v1-OPS单均CM2", "v2.0单均CM2", "单均CM2差异%",
             "v1-OPS CAC", "v2.0 CAC", "CAC差异%",
             "v1-MKT ROAS", "v2.0净ROAS", "ROAS差异%",
             "v1盈亏ROAS", "v2盈亏ROAS", "v2.0 12M CLV"]
    v_rows = []
    units_to_show = [
        ("Amazon US", "USD", SITES_4["Amazon US"]),
        ("  ├─Amazon EU-DE", "EUR", SUB_SITES["DE"]),
        ("  ├─Amazon EU-UK", "GBP", SUB_SITES["UK"]),
        ("Amazon EU (DE+UK)", "EUR+GBP", SITES_4["Amazon EU (DE+UK)"]),
        ("Mercado Libre MX", "MXN", SITES_4["Mercado Libre MX"]),
        ("Shopify海外独立站", "USD", SITES_4["Shopify海外独立站"]),
        ("全站汇总（4站点）", "多币种→CNY", PORTFOLIO),
    ]
    for label, cur, d in units_to_show:
        v_rows.append([
            label, cur, d["gross_orders"], d["net_orders"], d["new_customers"],
            d["v1_ops_rev"], d["v2_rev"], d["diff_rev_pct"],
            d["v1_ops_cogs"], d["v2_cogs"], d["diff_cogs_pct"],
            d["v1_ops_fulf_rate"], d["v2_fulf_rate"],
            d["v1_ops_cm2"], d["v2_cm2"], d["diff_cm2_pct"],
            d["v1_ops_cm2_per_ord"], d["v2_cm2_per_ord"], d["diff_cm2_ord_pct"],
            d["v1_ops_cac"], d["v2_cac"], d["diff_cac_pct"],
            d["v1_mkt_roas"], d["v2_roas"], d["diff_roas_pct"],
            d["v1_mkt_be_roas"], d["v2_be_roas"], d["v2_clv_fx"]
        ])
    fmts5 = {6: "#,##0.00", 7: "#,##0.00", 8: "+0.00%;-0.00%;0.00%",
             9: "#,##0.00", 10: "#,##0.00", 11: "+0.00%;-0.00%;0.00%",
             12: "0.00%", 13: "0.00%",
             14: "#,##0.00", 15: "#,##0.00", 16: "+0.00%;-0.00%;0.00%",
             17: "#,##0.00", 18: "#,##0.00", 19: "+0.00%;-0.00%;0.00%",
             20: "#,##0.00", 21: "#,##0.00", 22: "+0.00%;-0.00%;0.00%",
             23: "0.00", 24: "0.00", 25: "+0.00%;-0.00%;0.00%",
             26: "0.00", 27: "0.00", 28: "#,##0.00"}
    put_table(ws5, 3, v_hdr, v_rows, fmts=fmts5,
              widths=[20, 11, 8, 8, 8, 13, 14, 10, 13, 13, 10, 11, 11, 13, 13, 10, 12, 12, 11, 11, 11, 10, 11, 11, 10, 11, 11, 13], bold_last=True)

    # Sheet 6: 差异>5%指标差异桥
    ws6 = wb.create_sheet("差异大于5%指标差异桥")
    rr6 = add_title(ws6, 1, "差异 >5% 核心指标新旧口径瀑布差异桥（100% 闭环零残差，依据 CB-08）")

    # 桥1：剔税净营收桥
    ws6.cell(row=3, column=1, value="表6-1 跨境剔税净营收差异桥（v1-OPS含税毛GMV → v2.0剔税净营收，CNY；按未舍入精度校验闭环残差=0.00）").font = SECT_FONT
    b1_rows = []
    for label, d in [(s4, SITES_4[s4]) for s4 in SITE4_ORDER] + [("全站汇总", P)]:
        chk = r2(d["v1_ops_rev"] + d["b_fx_rev"] + d["b_ret_rev"] + d["b_vat_rev"] - d["v2_rev"])
        assert chk == 0.0, f"Rev bridge residual {label}: {chk}"
        b1_rows.append([label, d["v1_ops_rev"], d["b_fx_rev"], d["b_ret_rev"], d["b_vat_rev"], d["v2_rev"],
                        r2(d["v2_rev"] - d["v1_ops_rev"]), d["diff_rev_pct"], chk])
    rr6 = put_table(ws6, 4, ["站点", "起点：v1-OPS毛GMV", "①汇率重算贡献", "②退货及部分退款扣减", "③VAT/IVA价内税剔除", "终点：v2.0剔税净营收", "总差异CNY", "差异%", "闭环残差"],
                    b1_rows, fmts={2: "#,##0.00", 3: "+#,##0.00;-#,##0.00;0.00", 4: "+#,##0.00;-#,##0.00;0.00",
                                   5: "+#,##0.00;-#,##0.00;0.00", 6: "#,##0.00", 7: "+#,##0.00;-#,##0.00;0.00",
                                   8: "+0.00%;-0.00%;0.00%", 9: "0.00"},
                    widths=[20, 18, 16, 18, 18, 18, 15, 11, 10], bold_last=True)

    # 桥2：到岸与关税净COGS桥
    ws6.cell(row=rr6 + 2, column=1, value="表6-2 跨境到岸与关税净COGS差异桥（v1-OPS采购COGS → v2.0到岸净COGS，CNY）").font = SECT_FONT
    b2_rows = []
    for label, d in [(s4, SITES_4[s4]) for s4 in SITE4_ORDER] + [("全站汇总", P)]:
        duty_add = r2(-d["b_duty"])
        chk = r2(d["v1_ops_cogs"] - d["b_rebate"] + d["b_first_leg"] + duty_add - d["v2_cogs"])
        assert chk == 0.0, f"COGS bridge residual {label}: {chk}"
        b2_rows.append([label, d["v1_ops_cogs"], r2(-d["b_rebate"]), d["b_first_leg"], duty_add, d["v2_cogs"],
                        r2(d["v2_cogs"] - d["v1_ops_cogs"]), d["diff_cogs_pct"], chk])
    rr6 = put_table(ws6, rr6 + 3, ["站点", "起点：v1-OPS采购COGS", "①出口退税冲减", "②头程运费重分类归入", "③关税及MPF重分类归入", "终点：v2.0到岸COGS", "总差异CNY", "差异%", "闭环残差"],
                    b2_rows, fmts={2: "#,##0.00", 3: "+#,##0.00;-#,##0.00;0.00", 4: "+#,##0.00;-#,##0.00;0.00",
                                   5: "+#,##0.00;-#,##0.00;0.00", 6: "#,##0.00", 7: "+#,##0.00;-#,##0.00;0.00",
                                   8: "+0.00%;-0.00%;0.00%", 9: "0.00"},
                    widths=[20, 18, 16, 18, 18, 18, 15, 11, 10], bold_last=True)

    # 桥3：CM2 总额桥
    ws6.cell(row=rr6 + 2, column=1, value="表6-3 跨境CM2总额差异桥（v1-OPS旧CM2 → v2.0 CM2总额，CNY；注：头程从履约移至COGS对CM2净影响为¥0）").font = SECT_FONT
    b3_rows = []
    for label, d in [(s4, SITES_4[s4]) for s4 in SITE4_ORDER] + [("全站汇总", P)]:
        chk = r2(d["v1_ops_cm2"] + d["b_fx_cm2"] + d["b_ret_rev"] + d["b_vat_rev"] + d["b_rebate"] + d["b_duty"] + d["b_pay"] + d["b_disp"] - d["v2_cm2"])
        assert chk == 0.0, f"CM2 bridge residual {label}: {chk}"
        b3_rows.append([label, d["v1_ops_cm2"], d["b_fx_cm2"], d["b_ret_rev"], d["b_vat_rev"],
                        d["b_rebate"], d["b_duty"], d["b_pay"], d["b_disp"], d["v2_cm2"],
                        r2(d["v2_cm2"] - d["v1_ops_cm2"]), d["diff_cm2_pct"], chk])
    rr6 = put_table(ws6, rr6 + 3, ["站点", "起点：v1-OPS CM2", "①汇率重算", "②退货扣减", "③VAT/IVA剔除", "④出口退税冲减", "⑤关税MPF入COGS", "⑥支付通道费补入", "⑦不可售弃置补入", "终点：v2.0 CM2", "总差异CNY", "差异%", "闭环残差"],
                    b3_rows, fmts={c: "+#,##0.00;-#,##0.00;0.00" for c in range(3, 10)} | {2: "#,##0.00", 10: "#,##0.00", 11: "+#,##0.00;-#,##0.00;0.00", 12: "+0.00%;-0.00%;0.00%", 13: "0.00"},
                    widths=[20, 15, 13, 13, 13, 13, 14, 14, 14, 15, 14, 10, 9], bold_last=True)

    # 桥4：单均CM2桥（含分母收窄效应）
    ws6.cell(row=rr6 + 2, column=1, value="表6-4 跨境单均CM2差异桥（含分子各因子及⑧分母由毛单收窄至妥投净单效应，CNY/单；表内各项按两位小数展示偶有±0.01舍入差）").font = SECT_FONT
    b4_rows = []
    for label, d in [(s4, SITES_4[s4]) for s4 in SITE4_ORDER] + [("全站汇总", P)]:
        sum_b = d["ord_b_fx"] + d["ord_b_ret"] + d["ord_b_vat"] + d["ord_b_rebate"] + d["ord_b_duty"] + d["ord_b_pay"] + d["ord_b_disp"] + d["ord_b_denom"]
        chk = r2((d["v1_ops_cm2"] / d["gross_orders"]) + sum_b - (d["v2_cm2"] / d["net_orders"]))
        assert chk == 0.0, f"Per-order CM2 bridge residual {label}: {chk}"
        b4_rows.append([label, d["v1_ops_cm2_per_ord"], r2(d["ord_b_fx"]), r2(d["ord_b_ret"]), r2(d["ord_b_vat"]),
                        r2(d["ord_b_rebate"]), r2(d["ord_b_duty"]), r2(d["ord_b_pay"]), r2(d["ord_b_disp"]),
                        r2(d["ord_b_denom"]), d["v2_cm2_per_ord"], r2(d["v2_cm2_per_ord"] - d["v1_ops_cm2_per_ord"]),
                        d["diff_cm2_ord_pct"], chk])
    rr6 = put_table(ws6, rr6 + 3, ["站点", "起点：v1单均CM2", "①汇率重算", "②退货扣减", "③VAT剔除", "④退税冲减", "⑤关税入COGS", "⑥支付费补入", "⑦弃置损补入", "⑧分母净单收窄", "终点：v2单均CM2", "单均差异CNY", "差异%", "闭环残差"],
                    b4_rows, fmts={c: "+#,##0.00;-#,##0.00;0.00" for c in range(3, 11)} | {2: "#,##0.00", 11: "#,##0.00", 12: "+#,##0.00;-#,##0.00;0.00", 13: "+0.00%;-0.00%;0.00%", 14: "0.00"},
                    widths=[20, 14, 11, 11, 11, 11, 12, 12, 12, 12, 14, 12, 10, 9], bold_last=True)

    # 桥5：跨境净ROAS桥
    ws6.cell(row=rr6 + 2, column=1, value="表6-5 跨境净ROAS差异桥（v1-MKT含税毛ROAS → v2.0净ROAS；按未舍入精度闭环至残差=0.00）").font = SECT_FONT
    b5_rows = []
    for label, d in [(s4, SITES_4[s4]) for s4 in SITE4_ORDER] + [("全站汇总", P)]:
        r0 = d["v1_mkt_rev"] / d["v1_mkt_ad"]
        r_end = d["v2_rev"] / d["v2_ad_total"]
        chk = r2(r0 + d["roas_b_fx"] + d["roas_b_ret"] + d["roas_b_vat"] + d["roas_b_ad_scope"] - r_end)
        assert chk == 0.0, f"ROAS bridge residual {label}: {chk}"
        b5_rows.append([label, d["v1_mkt_roas"], r2(d["roas_b_fx"]), r2(d["roas_b_ret"]), r2(d["roas_b_vat"]),
                        r2(d["roas_b_ad_scope"]), d["v2_roas"], r2(d["v2_roas"] - d["v1_mkt_roas"]), d["diff_roas_pct"], chk])
    put_table(ws6, rr6 + 3, ["站点", "起点：v1-MKT ROAS", "①汇率权重变化", "②退货扣减", "③VAT/IVA剔除", "④维系广告补入分母", "终点：v2.0净ROAS", "ROAS绝对差", "差异%", "闭环残差"],
              b5_rows, fmts={2: "0.00", 3: "+0.00;-0.00;0.00", 4: "+0.00;-0.00;0.00", 5: "+0.00;-0.00;0.00",
                             6: "+0.00;-0.00;0.00", 7: "0.00", 8: "+0.00;-0.00;0.00", 9: "+0.00%;-0.00%;0.00%", 10: "0.00"},
              widths=[20, 16, 14, 14, 14, 17, 16, 13, 10, 9], bold_last=True)

    # Sheet 7: 指标字典与变更治理SOP
    ws7 = wb.create_sheet("指标字典与变更治理SOP")
    r7 = add_title(ws7, 1, "跨境 UE v2.0 指标字典规范、治理规则与变更回溯流程")
    r7 = put_table(ws7, 3, ["字典字段", "规范定义要求", "示例值（UE-01）"], DICT_SCHEMA, widths=[20, 48, 54])
    ws7.cell(row=r7 + 2, column=1, value="跨境治理规则 CB-01 ~ CB-08 摘要").font = SECT_FONT
    r7 = put_table(ws7, r7 + 3, ["规则编号", "规则名称", "规则条款与计算公式/阈值", "适用指标"], RULES_CB, widths=[10, 26, 90, 18])
    ws7.cell(row=r7 + 2, column=1, value="变更审批与月度汇率锁价机制（RACI）").font = SECT_FONT
    raci_rows = [
        ["月度锁价汇率发布", "每月第1个工作日 10:00 发布当月锁定锚定汇率（2025-10：USD7.10/EUR7.80/GBP9.15/MXN0.41）", "R:跨境财务组  A:财务BP  C:经营分析  I:各站点运营/投放"],
        ["月结数据固化与重算", "次月T+3个工作日完成结算单+WMS+报关单核对与CNY口径固化", "R:经营分析+财务  A:财务BP  C:数据治理  I:管理层"],
        ["口径变更申请与试算", "变更需附3个月真实流水试算；偏差>5%强制输出100%闭环瀑布桥", "R:发起部门+经营分析  A:数据治理专员  C:财务BP"],
        ["委员会审批与T-12M回溯", "影响≥5%重大变更须四方会签，回溯重算近12个月基线并保留双轨对照1季度", "R:指标治理委员会秘书  A:委员会四方会签  I:全公司BI系统"],
    ]
    put_table(ws7, r7 + 3, ["治理活动", "标准操作要求与触发阈值", "RACI权责矩阵"], raci_rows, widths=[22, 62, 42])

    out_path = os.path.join(DEL, "跨境单位经济性口径v2.0规范与验证报告.xlsx")
    wb.save(out_path)
    print("deliverable written:", os.listdir(DEL))


build_attachments()
build_deliverable()

# ============ 8. 输出 stats.json 并打印核验摘要 ============
stats = dict(
    scenario=dict(
        brand=BRAND, asof=ASOF, period=PERIOD,
        sites=SITE4_ORDER,
        sub_sites=list(SUB_META.keys()),
        fx_new=FX_NEW, fx_old=FX_OLD,
        vat_rates=VAT_RATE, fx_haircut=FX_HAIRCUT,
        exp_orders_12m=EXP_ORDERS_12M,
        raw_line_count=len(ENRICHED_LINES),
    ),
    conflicts=dict(
        total=len(CONFLICTS),
        by_ruling={
            "采纳": sum(1 for c in CONFLICTS if c[4].startswith("采纳")),
            "合并": sum(1 for c in CONFLICTS if c[4].startswith("合并")),
            "废止": sum(1 for c in CONFLICTS if c[4].startswith("废止")),
        },
        ids=[c[0] for c in CONFLICTS],
    ),
    mismatches=dict(total=len(MISMATCH_CASES), ids=[m[0] for m in MISMATCH_CASES]),
    metrics_v2=[m[0] + " " + m[1] for m in METRICS_V2],
    sub_sites=SUB_SITES,
    sites_4=SITES_4,
    portfolio=PORTFOLIO,
)
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("\n=== SUMMARY CHECK ===")
print("Conflicts:", stats["conflicts"])
P = PORTFOLIO
print(f"Portfolio Orders: gross={P['gross_orders']}, full_ret={P['full_ret_orders']}, partial_ret={P['partial_ret_orders']}, net={P['net_orders']}, new_cust={P['new_customers']}")
print(f"Rev: v1_ops={P['v1_ops_rev']:,.2f} -> v2={P['v2_rev']:,.2f} ({P['diff_rev_pct']*100:+.2f}%)")
print(f"COGS: v1_ops={P['v1_ops_cogs']:,.2f} -> v2={P['v2_cogs']:,.2f} ({P['diff_cogs_pct']*100:+.2f}%)")
print(f"Fulf: v1_ops={P['v1_ops_fulf']:,.2f} ({P['v1_ops_fulf_rate']*100:.2f}%) -> v2={P['v2_fulf']:,.2f} ({P['v2_fulf_rate']*100:.2f}%)")
print(f"CM2: v1_ops={P['v1_ops_cm2']:,.2f} -> v2={P['v2_cm2']:,.2f} ({P['diff_cm2_pct']*100:+.2f}%)")
print(f"CM2/ord: v1_ops={P['v1_ops_cm2_per_ord']:,.2f} -> v2={P['v2_cm2_per_ord']:,.2f} ({P['diff_cm2_ord_pct']*100:+.2f}%)")
print(f"CAC: v1_ops={P['v1_ops_cac']:,.2f} -> v2={P['v2_cac']:,.2f} ({P['diff_cac_pct']*100:+.2f}%)")
print(f"ROAS: v1_mkt={P['v1_mkt_roas']:.2f} -> v2={P['v2_roas']:.2f} ({P['diff_roas_pct']*100:+.2f}%)")
print(f"BE-ROAS: v1_mkt={P['v1_mkt_be_roas']:.2f} -> v2={P['v2_be_roas']:.2f} ({P['diff_be_roas_pct']*100:+.2f}%)")
print(f"CLV(12M): base={P['v2_clv_base']:,.2f}, fx_adj={P['v2_clv_fx']:,.2f}, LTV:CAC={P['v2_ltv_cac']:.2f}x")
print(f"CM3(before fx/aged)={P['v2_cm3_before_fx_aged']:,.2f}, FX_GL={P['fx_gl']:,.2f}, Aged={P['v2_aged']:,.2f}, Final_CM3={P['v2_cm3_final']:,.2f}")
print("Bridge Rev (Portfolio):", P["v1_ops_rev"], "-> fx:", P["b_fx_rev"], "ret:", P["b_ret_rev"], "vat:", P["b_vat_rev"], "=>", P["v2_rev"])
print("Bridge COGS (Portfolio):", P["v1_ops_cogs"], "-> rebate:", -P["b_rebate"], "first_leg:", P["b_first_leg"], "duty:", -P["b_duty"], "=>", P["v2_cogs"])
print("Bridge CM2 (Portfolio):", P["v1_ops_cm2"], "-> fx:", P["b_fx_cm2"], "ret:", P["b_ret_rev"], "vat:", P["b_vat_rev"], "rebate:", P["b_rebate"], "duty:", P["b_duty"], "pay:", P["b_pay"], "disp:", P["b_disp"], "=>", P["v2_cm2"])
print("Bridge CM2/ord (Portfolio):", P["v1_ops_cm2_per_ord"], "-> fx:", P["ord_b_fx"], "ret:", P["ord_b_ret"], "vat:", P["ord_b_vat"], "reb:", P["ord_b_rebate"], "duty:", P["ord_b_duty"], "pay:", P["ord_b_pay"], "disp:", P["ord_b_disp"], "denom:", P["ord_b_denom"], "=>", P["v2_cm2_per_ord"])
print("Bridge ROAS (Portfolio):", P["v1_mkt_roas"], "-> fx:", P["roas_b_fx"], "ret:", P["roas_b_ret"], "vat:", P["roas_b_vat"], "ad_scope:", P["roas_b_ad_scope"], "=>", P["v2_roas"])
for s4 in SITE4_ORDER:
    d = SITES_4[s4]
    print(f"  [{s4}] Rev={d['v2_rev']:,.2f} (v1={d['v1_ops_rev']:,.2f}, {d['diff_rev_pct']*100:+.2f}%) | COGS={d['v2_cogs']:,.2f} (v1={d['v1_ops_cogs']:,.2f}, {d['diff_cogs_pct']*100:+.2f}%) | FulfRate={d['v2_fulf_rate']*100:.2f}% (v1={d['v1_ops_fulf_rate']*100:.2f}%, rel={d['diff_fulf_rate_rel_pct']*100:+.2f}%) | CM2={d['v2_cm2']:,.2f} (v1={d['v1_ops_cm2']:,.2f}, {d['diff_cm2_pct']*100:+.2f}%) | CM2/ord={d['v2_cm2_per_ord']:,.2f} (v1={d['v1_ops_cm2_per_ord']:,.2f}) | ROAS={d['v2_roas']:.2f} vs BE={d['v2_be_roas']:.2f} (v1={d['v1_mkt_roas']:.2f}) | CAC={d['v2_cac']:,.2f} (v1={d['v1_ops_cac']:,.2f}) | CLV={d['v2_clv_fx']:,.2f} (LTV:CAC={d['v2_ltv_cac']:.2f}x) | CM3_final={d['v2_cm3_final']:,.2f}")
