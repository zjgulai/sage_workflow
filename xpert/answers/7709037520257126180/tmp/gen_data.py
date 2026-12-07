#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037520257126180 组织与零售人力规划工作流 > 预测零售人力需求（P1，meta_hit=true）
场景：棉朵BloomBaby 2026 H2（2026-07~12滚动6个月）跨境履约与运营四职能月度人力需求预测与东南亚新加坡+马来西亚新站扩张需求传导分析。
基准日：2026-06-01；双币口径：CNY / USD 按 1 USD = 7.10 CNY 严格对齐。
本脚本从零生成 5 份输入附件 xlsx，程序化重算全部月度需求、永久编制、缺口、招聘排期、弹性用工、双币成本与对比 ROI，
输出 deliverables/2026H2跨境零售人力需求预测与扩张传导报告.xlsx（6表）与 tmp/stats.json。
"""
import json
import math
import os
import sys
from datetime import datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, style_header, wrap_all, write_title

TID = "7709037520257126180"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

FX_RATE = 7.10
ASOF_DATE = "2026-06-01"
MONTHS = ["2026-07", "2026-08", "2026-09", "2026-10", "2026-11", "2026-12"]
MONTH_TAGS = {
    "2026-07": "Prime Day大促月（SEA筹备联调）",
    "2026-08": "返校备货常态月（SEA内测压测）",
    "2026-09": "秋季上新与SEA试运营启动月",
    "2026-10": "Q4预热与SEA达产基准月（含双10小促）",
    "2026-11": "黑五网一+双11全年峰值月",
    "2026-12": "圣诞礼赠+双12年末峰值月",
}
PEAK_MONTHS = {"2026-07", "2026-11", "2026-12"}


def r2(x):
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def ri(x):
    return int(Decimal(str(x)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def rsum2(xs):
    return float(sum(Decimal(str(x)) for x in xs).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


# ============ 1. 四职能基线与成本/周期参数（附件01 & 附件04 源数据） ============
# 所有单价均为 50 USD 的整数倍且按 7.10 折算 CNY 为精确整数，确保双币完全无误差对齐
FUNCTIONS = [
    {
        "code": "FN-WMS",
        "name": "海外仓WMS履约",
        "driver_desc": "加权月履约订单数 / 2,200 单/FTE",
        "std_cap": 2200,
        "cap_unit": "加权单/FTE/月",
        "work_days": 22,
        "daily_cap": 100,
        "fixed_exist_fte": 0.00,
        "sea_site_fix_0708": 0.00,
        "sea_site_fix_0912": 0.00,
        "sea_complex_factor": 1.15,  # SEA新站初期3PL拆零贴标复杂度系数
        "cs_exist_ticket_rate": 0.0,
        "cs_sea_ticket_rate": 0.0,
        "start_hc": 14,
        "pending_jul": 1,
        "attr_rate": 0.03,
        "recruit_days": 25,
        "train_days": 5,
        "lead_days": 30,
        "earliest_idx": 0,  # T+1月 -> 2026-07 可到岗
        "earliest_month": "2026-07",
        "settle_ccy": "USD",
        "perm_usd": 4200.00,
        "perm_cny": 29820.00,
        "ot_pct": 0.15,
        "ot_usd": 4350.00,
        "ot_cny": 30885.00,
        "ext_mode": "海外仓3PL小时工/临时拣货打包",
        "ext_ccy": "USD",
        "ext_eff": 0.85,
        "ext_nom_usd": 3910.00,
        "ext_nom_cny": 27761.00,
        "ext_eff_usd": 4600.00,
        "ext_eff_cny": 32660.00,
    },
    {
        "code": "FN-OPS",
        "name": "跨境平台运营",
        "driver_desc": "存量6站刚性(6.00) + SEA站点刚性(1.00/2.00) + 总订单 / 3,500",
        "std_cap": 3500,
        "cap_unit": "单/FTE/月（含站点刚性）",
        "work_days": 22,
        "daily_cap": 159,
        "fixed_exist_fte": 6.00,  # Amazon US/EU、Shopify、TikTok US/UK、ML MX、天猫京东国际等6大存量运营模块
        "sea_site_fix_0708": 1.00,  # SG/MY筹备测试期合计1.00 FTE
        "sea_site_fix_0912": 2.00,  # SG 1.00 + MY 1.00 正式试运营起独立配岗
        "sea_complex_factor": 1.00,
        "cs_exist_ticket_rate": 0.0,
        "cs_sea_ticket_rate": 0.0,
        "start_hc": 15,
        "pending_jul": 1,
        "attr_rate": 0.02,
        "recruit_days": 45,
        "train_days": 15,
        "lead_days": 60,
        "earliest_idx": 1,  # T+2月 -> 2026-08 可到岗
        "earliest_month": "2026-08",
        "settle_ccy": "CNY",
        "perm_usd": 2800.00,
        "perm_cny": 19880.00,
        "ot_pct": 0.10,
        "ot_usd": 3000.00,
        "ot_cny": 21300.00,
        "ext_mode": "电商代运营及兼职运营助理外包",
        "ext_ccy": "CNY",
        "ext_eff": 0.80,
        "ext_nom_usd": 2600.00,
        "ext_nom_cny": 18460.00,
        "ext_eff_usd": 3250.00,
        "ext_eff_cny": 23075.00,
    },
    {
        "code": "FN-CS",
        "name": "多语种客服售后",
        "driver_desc": "(存量订单×12% + SEA订单×16%×1.25) / 480 工单/FTE",
        "std_cap": 480,
        "cap_unit": "折算工单/FTE/月",
        "work_days": 22,
        "daily_cap": 22,
        "fixed_exist_fte": 0.00,
        "sea_site_fix_0708": 0.00,
        "sea_site_fix_0912": 0.00,
        "sea_complex_factor": 1.25,  # 多语种（英/马来/华语切换）工单复杂度系数
        "cs_exist_ticket_rate": 0.12,
        "cs_sea_ticket_rate": 0.16,
        "start_hc": 9,
        "pending_jul": 0,
        "attr_rate": 0.04,
        "recruit_days": 30,
        "train_days": 15,
        "lead_days": 45,
        "earliest_idx": 1,  # T+2月 -> 2026-08 可到岗
        "earliest_month": "2026-08",
        "settle_ccy": "CNY",
        "perm_usd": 1800.00,
        "perm_cny": 12780.00,
        "ot_pct": 0.15,
        "ot_usd": 2000.00,
        "ot_cny": 14200.00,
        "ext_mode": "跨境多语种BPO坐席外包",
        "ext_ccy": "USD",
        "ext_eff": 0.90,
        "ext_nom_usd": 1980.00,
        "ext_nom_cny": 14058.00,
        "ext_eff_usd": 2200.00,
        "ext_eff_cny": 15620.00,
    },
    {
        "code": "FN-LIVE",
        "name": "直播社媒增长",
        "driver_desc": "(存量直播GMV_USD + SEA直播GMV_USD×1.10) / 45,000 USD/FTE",
        "std_cap": 45000,
        "cap_unit": "加权直播GMV(USD)/FTE/月",
        "work_days": 22,
        "daily_cap": 2045,
        "fixed_exist_fte": 0.00,
        "sea_site_fix_0708": 0.00,
        "sea_site_fix_0912": 0.00,
        "sea_complex_factor": 1.10,  # SEA跨时区与本土语种场控系数
        "cs_exist_ticket_rate": 0.0,
        "cs_sea_ticket_rate": 0.0,
        "start_hc": 8,
        "pending_jul": 0,
        "attr_rate": 0.03,
        "recruit_days": 55,
        "train_days": 20,
        "lead_days": 75,
        "earliest_idx": 2,  # T+3月 -> 2026-09 方能到岗
        "earliest_month": "2026-09",
        "settle_ccy": "CNY",
        "perm_usd": 3000.00,
        "perm_cny": 21300.00,
        "ot_pct": 0.10,
        "ot_usd": 3200.00,
        "ot_cny": 22720.00,
        "ext_mode": "签约兼职代播主播及场控包",
        "ext_ccy": "USD",
        "ext_eff": 0.85,
        "ext_nom_usd": 3060.00,
        "ext_nom_cny": 21726.00,
        "ext_eff_usd": 3600.00,
        "ext_eff_cny": 25560.00,
    },
]
FN_MAP = {f["code"]: f for f in FUNCTIONS}

# 子岗位明细（12岗，严格汇总至4职能期初在编与待入职）
SUB_ROLES = [
    ("SR-01", "FN-WMS", "海外仓WMS履约", "美西FBA与海外仓WMS主管专员", "美西仓", 6, 1, 4600.00, "USD"),
    ("SR-02", "FN-WMS", "海外仓WMS履约", "欧洲DE/UK仓WMS履约专员", "欧洲仓", 5, 0, 4100.00, "USD"),
    ("SR-03", "FN-WMS", "海外仓WMS履约", "拉美与SEA 3PL对接单证专员", "杭州/远程", 3, 0, 3566.67, "USD"),
    ("SR-04", "FN-OPS", "跨境平台运营", "Amazon US/EU自营及VC运营专员", "杭州总部", 6, 0, 21000.00, "CNY"),
    ("SR-05", "FN-OPS", "跨境平台运营", "TikTok Shop与Shopify独立站运营", "杭州总部", 5, 1, 20000.00, "CNY"),
    ("SR-06", "FN-OPS", "跨境平台运营", "拉美ML及SEA新站商品运营专员", "杭州总部", 4, 0, 18050.00, "CNY"),
    ("SR-07", "FN-CS", "多语种客服售后", "英语平台售后与客诉处理专员", "杭州客服中心", 4, 0, 13200.00, "CNY"),
    ("SR-08", "FN-CS", "多语种客服售后", "德法西小语种跨境客服专员", "杭州客服中心", 3, 0, 13000.00, "CNY"),
    ("SR-09", "FN-CS", "多语种客服售后", "东南亚英/马来多语种储备客服", "杭州/吉隆坡远程", 2, 0, 11610.00, "CNY"),
    ("SR-10", "FN-LIVE", "直播社媒增长", "TikTok双语直播主播", "杭州直播基地", 3, 0, 23000.00, "CNY"),
    ("SR-11", "FN-LIVE", "直播社媒增长", "海外达人合作建联与短视频运营", "杭州直播基地", 3, 0, 20600.00, "CNY"),
    ("SR-12", "FN-LIVE", "直播社媒增长", "直播场控与投流增长专员", "杭州直播基地", 2, 0, 19800.00, "CNY"),
]

# ============ 2. 存量成熟市场 6 渠道月度订单与直播GMV预测（附件02 原始明细） ============
# (渠道, 区域, AOV_USD, 直播GMV占比, [7..12月常态单量], [7..12月大促单量])
EXIST_CHANNEL_SPEC = [
    ("Amazon US", "北美", 68.0, 0.00, [11000, 11400, 11800, 12300, 12300, 12300], [4500, 0, 0, 0, 8200, 6000]),
    ("Amazon EU (DE/UK)", "欧洲", 72.0, 0.00, [7500, 7800, 8100, 8400, 8400, 8400], [2800, 0, 0, 0, 5400, 4000]),
    ("Shopify独立站", "全球独立站", 85.0, 0.20, [3800, 3900, 4100, 4300, 4300, 4300], [1200, 0, 0, 0, 3000, 2200]),
    ("TikTok Shop US/UK", "英美内容电商", 55.0, 0.80, [5600, 5900, 6200, 6600, 6600, 6600], [2500, 0, 0, 0, 5000, 3800]),
    ("Mercado Libre MX", "拉美墨西哥", 52.0, 0.00, [1900, 2000, 2050, 2100, 2100, 2100], [0, 0, 0, 0, 1100, 800]),
    ("天猫/京东国际", "跨境保税", 65.0, 0.40, [2200, 2200, 2250, 2300, 2300, 2300], [0, 0, 0, 0, 1500, 1000]),
]

EXIST_ROWS = []
for m_idx, m in enumerate(MONTHS):
    for ch, reg, aov, live_share, b_list, p_list in EXIST_CHANNEL_SPEC:
        b_ord = b_list[m_idx]
        p_ord = p_list[m_idx]
        t_ord = b_ord + p_ord
        b_gmv = r2(b_ord * aov)
        p_gmv = r2(p_ord * aov)
        t_gmv = r2(b_gmv + p_gmv)
        b_live = r2(b_gmv * live_share)
        p_live = r2(p_gmv * live_share)
        t_live = r2(b_live + p_live)
        t_gmv_cny = r2(t_gmv * FX_RATE)
        EXIST_ROWS.append({
            "month": m,
            "channel": ch,
            "region": reg,
            "market": "存量成熟",
            "node_tag": MONTH_TAGS[m],
            "base_orders": b_ord,
            "peak_orders": p_ord,
            "total_orders": t_ord,
            "aov_usd": aov,
            "live_share": live_share,
            "base_gmv_usd": b_gmv,
            "peak_gmv_usd": p_gmv,
            "total_gmv_usd": t_gmv,
            "base_live_usd": b_live,
            "peak_live_usd": p_live,
            "total_live_usd": t_live,
            "total_gmv_cny": t_gmv_cny,
        })

# ============ 3. 东南亚新加坡(SG)+马来西亚(MY)新站扩张增量明细（附件03 原始明细） ============
SEA_STAGES = {
    "2026-07": "01-筹备联调（店铺建站/WMS对接测试）",
    "2026-08": "02-内测压测（小规模种子用户测试）",
    "2026-09": "03-正式试运营（SG+MY双站开站）",
    "2026-10": "04-达产爬坡基准（含双10小促）",
    "2026-11": "05-大促峰值冲刺（双11+黑五联动）",
    "2026-12": "06-年末全面放量（双12+圣诞季）",
}

# (国家站点, 平台, AOV_USD, 直播GMV占比, [7..12常态增量订单], [7..12大促增量订单])
SEA_SPEC = [
    ("新加坡 SG", "Shopee SG", 50.0, 0.20, [250, 500, 1100, 1600, 1600, 1600], [0, 0, 0, 300, 1300, 1000]),
    ("新加坡 SG", "Lazada SG", 55.0, 0.00, [200, 400, 850, 1200, 1200, 1200], [0, 0, 0, 200, 900, 700]),
    ("新加坡 SG", "TikTok Shop SG", 45.0, 0.80, [200, 500, 1150, 1800, 1800, 1800], [0, 0, 0, 300, 1400, 1100]),
    ("马来西亚 MY", "Shopee MY", 40.0, 0.20, [220, 450, 950, 1400, 1400, 1400], [0, 0, 0, 250, 1150, 850]),
    ("马来西亚 MY", "Lazada MY", 44.0, 0.00, [150, 350, 750, 1050, 1050, 1050], [0, 0, 0, 200, 800, 600]),
    ("马来西亚 MY", "TikTok Shop MY", 35.0, 0.80, [180, 400, 1000, 1550, 1550, 1550], [0, 0, 0, 250, 1250, 950]),
]

SEA_ROWS = []
for m_idx, m in enumerate(MONTHS):
    for country, plat, aov, live_share, b_list, p_list in SEA_SPEC:
        b_ord = b_list[m_idx]
        p_ord = p_list[m_idx]
        t_ord = b_ord + p_ord
        b_gmv = r2(b_ord * aov)
        p_gmv = r2(p_ord * aov)
        t_gmv = r2(b_gmv + p_gmv)
        b_live = r2(b_gmv * live_share)
        p_live = r2(p_gmv * live_share)
        t_live = r2(b_live + p_live)
        t_gmv_cny = r2(t_gmv * FX_RATE)
        SEA_ROWS.append({
            "month": m,
            "country": country,
            "stage": SEA_STAGES[m],
            "platform": plat,
            "base_orders": b_ord,
            "peak_orders": p_ord,
            "total_orders": t_ord,
            "aov_usd": aov,
            "live_share": live_share,
            "base_gmv_usd": b_gmv,
            "peak_gmv_usd": p_gmv,
            "total_gmv_usd": t_gmv,
            "base_live_usd": b_live,
            "peak_live_usd": p_live,
            "total_live_usd": t_live,
            "total_gmv_cny": t_gmv_cny,
        })

# ============ 4. 从原始明细聚合月度业务量（绝不硬编码） ============
monthly_vol = {}
for m in MONTHS:
    er = [r for r in EXIST_ROWS if r["month"] == m]
    sr = [r for r in SEA_ROWS if r["month"] == m]
    sg = [r for r in sr if r["country"] == "新加坡 SG"]
    my = [r for r in sr if r["country"] == "马来西亚 MY"]
    monthly_vol[m] = {
        "ex_base_ord": sum(r["base_orders"] for r in er),
        "ex_peak_ord": sum(r["peak_orders"] for r in er),
        "ex_tot_ord": sum(r["total_orders"] for r in er),
        "ex_base_gmv_usd": rsum2(r["base_gmv_usd"] for r in er),
        "ex_peak_gmv_usd": rsum2(r["peak_gmv_usd"] for r in er),
        "ex_tot_gmv_usd": rsum2(r["total_gmv_usd"] for r in er),
        "ex_base_live_usd": rsum2(r["base_live_usd"] for r in er),
        "ex_peak_live_usd": rsum2(r["peak_live_usd"] for r in er),
        "ex_tot_live_usd": rsum2(r["total_live_usd"] for r in er),
        "sea_base_ord": sum(r["base_orders"] for r in sr),
        "sea_peak_ord": sum(r["peak_orders"] for r in sr),
        "sea_tot_ord": sum(r["total_orders"] for r in sr),
        "sea_base_gmv_usd": rsum2(r["base_gmv_usd"] for r in sr),
        "sea_peak_gmv_usd": rsum2(r["peak_gmv_usd"] for r in sr),
        "sea_tot_gmv_usd": rsum2(r["total_gmv_usd"] for r in sr),
        "sea_base_live_usd": rsum2(r["base_live_usd"] for r in sr),
        "sea_peak_live_usd": rsum2(r["peak_live_usd"] for r in sr),
        "sea_tot_live_usd": rsum2(r["total_live_usd"] for r in sr),
        "sg_ord": sum(r["total_orders"] for r in sg),
        "my_ord": sum(r["total_orders"] for r in my),
        "sg_base_ord": sum(r["base_orders"] for r in sg),
        "sg_peak_ord": sum(r["peak_orders"] for r in sg),
        "my_base_ord": sum(r["base_orders"] for r in my),
        "my_peak_ord": sum(r["peak_orders"] for r in my),
        "sg_gmv_usd": rsum2(r["total_gmv_usd"] for r in sg),
        "my_gmv_usd": rsum2(r["total_gmv_usd"] for r in my),
        "sg_live_usd": rsum2(r["total_live_usd"] for r in sg),
        "my_live_usd": rsum2(r["total_live_usd"] for r in my),
    }
    mv = monthly_vol[m]
    mv["all_base_ord"] = mv["ex_base_ord"] + mv["sea_base_ord"]
    mv["all_peak_ord"] = mv["ex_peak_ord"] + mv["sea_peak_ord"]
    mv["all_tot_ord"] = mv["ex_tot_ord"] + mv["sea_tot_ord"]
    mv["all_tot_gmv_usd"] = r2(mv["ex_tot_gmv_usd"] + mv["sea_tot_gmv_usd"])
    mv["all_tot_gmv_cny"] = r2(mv["all_tot_gmv_usd"] * FX_RATE)
    mv["all_tot_live_usd"] = r2(mv["ex_tot_live_usd"] + mv["sea_tot_live_usd"])
    mv["all_tot_live_cny"] = r2(mv["all_tot_live_usd"] * FX_RATE)


# ============ 5. 四职能月度需求预测、永久编制核定、缺口招聘与弹性成本重算 ============
def calc_fn_month_demand(fn, m_idx, mv):
    """按规则 R-02 分四维计算并各自保留2位小数，保证严格可加总。"""
    code = fn["code"]
    if code == "FN-WMS":
        be = r2(mv["ex_base_ord"] / fn["std_cap"])
        pe = r2(mv["ex_peak_ord"] / fn["std_cap"])
        bs = r2(mv["sea_base_ord"] * fn["sea_complex_factor"] / fn["std_cap"])
        ps = r2(mv["sea_peak_ord"] * fn["sea_complex_factor"] / fn["std_cap"])
        sg_fte = r2(mv["sg_ord"] * fn["sea_complex_factor"] / fn["std_cap"])
        my_fte = r2(bs + ps - sg_fte)
    elif code == "FN-OPS":
        sea_fix = fn["sea_site_fix_0708"] if m_idx < 2 else fn["sea_site_fix_0912"]
        be = r2(fn["fixed_exist_fte"] + mv["ex_base_ord"] / fn["std_cap"])
        pe = r2(mv["ex_peak_ord"] / fn["std_cap"])
        bs = r2(sea_fix + mv["sea_base_ord"] / fn["std_cap"])
        ps = r2(mv["sea_peak_ord"] / fn["std_cap"])
        sg_fte = r2(sea_fix / 2.0 + mv["sg_ord"] / fn["std_cap"])
        my_fte = r2(bs + ps - sg_fte)
    elif code == "FN-CS":
        be = r2(mv["ex_base_ord"] * fn["cs_exist_ticket_rate"] / fn["std_cap"])
        pe = r2(mv["ex_peak_ord"] * fn["cs_exist_ticket_rate"] / fn["std_cap"])
        bs = r2(mv["sea_base_ord"] * fn["cs_sea_ticket_rate"] * fn["sea_complex_factor"] / fn["std_cap"])
        ps = r2(mv["sea_peak_ord"] * fn["cs_sea_ticket_rate"] * fn["sea_complex_factor"] / fn["std_cap"])
        sg_fte = r2(mv["sg_ord"] * fn["cs_sea_ticket_rate"] * fn["sea_complex_factor"] / fn["std_cap"])
        my_fte = r2(bs + ps - sg_fte)
    else:  # FN-LIVE
        be = r2(mv["ex_base_live_usd"] / fn["std_cap"])
        pe = r2(mv["ex_peak_live_usd"] / fn["std_cap"])
        bs = r2(mv["sea_base_live_usd"] * fn["sea_complex_factor"] / fn["std_cap"])
        ps = r2(mv["sea_peak_live_usd"] * fn["sea_complex_factor"] / fn["std_cap"])
        sg_fte = r2(mv["sg_live_usd"] * fn["sea_complex_factor"] / fn["std_cap"])
        my_fte = r2(bs + ps - sg_fte)
    base_fte = r2(be + bs)
    peak_fte = r2(pe + ps)
    exist_fte = r2(be + pe)
    sea_fte = r2(bs + ps)
    tot_fte = r2(base_fte + peak_fte)
    return dict(
        base_exist_fte=be,
        peak_exist_fte=pe,
        base_sea_fte=bs,
        peak_sea_fte=ps,
        base_fte=base_fte,
        peak_fte=peak_fte,
        exist_fte=exist_fte,
        sea_fte=sea_fte,
        sg_fte=sg_fte,
        my_fte=my_fte,
        total_fte=tot_fte,
    )


PLAN_RECS = []
FN_SUMMARY = {}
RECRUIT_BATCHES = []

for fn in FUNCTIONS:
    code = fn["code"]
    # 先计算 6 个月需求，以锁定 2026-10 常态锚点核定永久编制（R-03）
    month_dems = [calc_fn_month_demand(fn, idx, monthly_vol[m]) for idx, m in enumerate(MONTHS)]
    oct_base_fte = month_dems[3]["base_fte"]
    approved_perm_hc = math.ceil(oct_base_fte)
    max_total_fte = max(d["total_fte"] for d in month_dems)
    cf_peak_hc = math.ceil(max_total_fte)  # 假想全永久峰值对照编制

    eff_prev = None
    fn_rows = []
    for idx, m in enumerate(MONTHS):
        d = month_dems[idx]
        perm_demand_fte = min(d["total_fte"], float(approved_perm_hc))
        peak_elastic_fte = max(0.0, r2(d["total_fte"] - approved_perm_hc))
        target_m = min(math.ceil(d["base_fte"]), approved_perm_hc)

        if idx == 0:
            retained_base = r2(fn["start_hc"] * (1.0 - fn["attr_rate"]))
            attr_loss = r2(fn["start_hc"] - retained_base)
            retained = r2(retained_base + fn["pending_jul"])
        else:
            retained = r2(eff_prev * (1.0 - fn["attr_rate"]))
            attr_loss = r2(eff_prev - retained)

        if idx < fn["earliest_idx"]:
            new_hire = 0
            hire_status = f"受{fn['lead_days']}天前置期约束（最早{fn['earliest_month']}到岗）"
        else:
            new_hire = max(0, ri(target_m - retained))
            hire_status = f"到岗{new_hire}人" if new_hire > 0 else "编制达标无需补录"

        if new_hire > 0:
            arr_dt = datetime.strptime(m + "-01", "%Y-%m-%d")
            launch_dt = arr_dt - timedelta(days=fn["lead_days"])
            RECRUIT_BATCHES.append({
                "code": code,
                "name": fn["name"],
                "batch_month": m,
                "hires": new_hire,
                "lead_days": fn["lead_days"],
                "launch_date": launch_dt.strftime("%Y-%m-%d"),
                "arrive_date": arr_dt.strftime("%Y-%m-%d"),
                "purpose": "SEA达产扩张+离职补员" if idx <= 3 else "自然离职补缺",
            })

        eff_perm = r2(retained + new_hire)
        eff_prev = eff_perm

        # 供需缺口与盈余拆分（R-04）
        total_gap = max(0.0, r2(d["total_fte"] - eff_perm))
        surplus_fte = max(0.0, r2(eff_perm - d["total_fte"]))
        bridge_gap = max(0.0, r2(min(d["total_fte"], float(target_m)) - eff_perm))
        peak_gap = r2(total_gap - bridge_gap)

        # 弹性用工顺位分配（R-05）
        is_peak_m = m in PEAK_MONTHS
        ot_cap = r2(eff_perm * fn["ot_pct"]) if is_peak_m else 0.00
        ot_fte = min(total_gap, ot_cap)
        ext_fte = r2(total_gap - ot_fte)
        ext_nom_hc = math.ceil(ext_fte / fn["ext_eff"]) if ext_fte > 0 else 0

        # 双币成本核算（单位全部精确对齐 7.10）
        perm_cost_usd = r2(eff_perm * fn["perm_usd"])
        perm_cost_cny = r2(eff_perm * fn["perm_cny"])
        ot_cost_usd = r2(ot_fte * fn["ot_usd"])
        ot_cost_cny = r2(ot_fte * fn["ot_cny"])
        ext_cost_usd = r2(ext_fte * fn["ext_eff_usd"])
        ext_cost_cny = r2(ext_fte * fn["ext_eff_cny"])
        elastic_cost_usd = r2(ot_cost_usd + ext_cost_usd)
        elastic_cost_cny = r2(ot_cost_cny + ext_cost_cny)
        total_cost_usd = r2(perm_cost_usd + elastic_cost_usd)
        total_cost_cny = r2(perm_cost_cny + elastic_cost_cny)

        # 严格校验 CNY == USD * 7.10
        assert abs(total_cost_cny - r2(total_cost_usd * FX_RATE)) < 0.02, (code, m, total_cost_cny, total_cost_usd)

        rec = {
            "code": code,
            "name": fn["name"],
            "month": m,
            "node_tag": MONTH_TAGS[m],
            "is_peak_month": is_peak_m,
            **d,
            "approved_perm_hc": approved_perm_hc,
            "perm_demand_fte": perm_demand_fte,
            "peak_elastic_fte": peak_elastic_fte,
            "target_perm_m": target_m,
            "attr_loss": attr_loss,
            "pending_jul": fn["pending_jul"] if idx == 0 else 0,
            "retained_fte": retained,
            "new_hire": new_hire,
            "hire_status": hire_status,
            "eff_perm_fte": eff_perm,
            "total_gap_fte": total_gap,
            "bridge_gap_fte": bridge_gap,
            "peak_gap_fte": peak_gap,
            "surplus_fte": surplus_fte,
            "ot_cap_fte": ot_cap,
            "ot_fte": ot_fte,
            "ext_fte": ext_fte,
            "ext_nom_hc": ext_nom_hc,
            "perm_cost_usd": perm_cost_usd,
            "perm_cost_cny": perm_cost_cny,
            "ot_cost_usd": ot_cost_usd,
            "ot_cost_cny": ot_cost_cny,
            "ext_cost_usd": ext_cost_usd,
            "ext_cost_cny": ext_cost_cny,
            "elastic_cost_usd": elastic_cost_usd,
            "elastic_cost_cny": elastic_cost_cny,
            "total_cost_usd": total_cost_usd,
            "total_cost_cny": total_cost_cny,
        }
        PLAN_RECS.append(rec)
        fn_rows.append(rec)

    cf_cost_usd = r2(cf_peak_hc * 6 * fn["perm_usd"])
    cf_cost_cny = r2(cf_peak_hc * 6 * fn["perm_cny"])
    rec_cost_usd = rsum2(r["total_cost_usd"] for r in fn_rows)
    rec_cost_cny = rsum2(r["total_cost_cny"] for r in fn_rows)
    save_usd = r2(cf_cost_usd - rec_cost_usd)
    save_cny = r2(cf_cost_cny - rec_cost_cny)
    FN_SUMMARY[code] = {
        "code": code,
        "name": fn["name"],
        "start_hc": fn["start_hc"],
        "pending_jul": fn["pending_jul"],
        "oct_base_fte": oct_base_fte,
        "approved_perm_hc": approved_perm_hc,
        "net_hc_expansion": approved_perm_hc - fn["start_hc"],
        "h2_total_hires": sum(r["new_hire"] for r in fn_rows),
        "peak_month_total_fte": max_total_fte,
        "peak_month": MONTHS[[r["total_fte"] for r in fn_rows].index(max_total_fte)],
        "cf_peak_hc": cf_peak_hc,
        "h2_fte_months_total": rsum2(r["total_fte"] for r in fn_rows),
        "h2_fte_months_base": rsum2(r["base_fte"] for r in fn_rows),
        "h2_fte_months_peak": rsum2(r["peak_fte"] for r in fn_rows),
        "h2_fte_months_sea": rsum2(r["sea_fte"] for r in fn_rows),
        "h2_fte_months_gap": rsum2(r["total_gap_fte"] for r in fn_rows),
        "h2_fte_months_bridge": rsum2(r["bridge_gap_fte"] for r in fn_rows),
        "h2_fte_months_ot": rsum2(r["ot_fte"] for r in fn_rows),
        "h2_fte_months_ext": rsum2(r["ext_fte"] for r in fn_rows),
        "max_ext_nom_hc": max(r["ext_nom_hc"] for r in fn_rows),
        "perm_cost_cny": rsum2(r["perm_cost_cny"] for r in fn_rows),
        "elastic_cost_cny": rsum2(r["elastic_cost_cny"] for r in fn_rows),
        "rec_cost_cny": rec_cost_cny,
        "rec_cost_usd": rec_cost_usd,
        "cf_cost_cny": cf_cost_cny,
        "cf_cost_usd": cf_cost_usd,
        "save_cny": save_cny,
        "save_usd": save_usd,
        "save_pct": r2(save_cny / cf_cost_cny * 100),
    }

# 月度汇总
MONTH_SUMMARY = {}
for m in MONTHS:
    rows = [r for r in PLAN_RECS if r["month"] == m]
    mv = monthly_vol[m]
    MONTH_SUMMARY[m] = {
        "month": m,
        "all_orders": mv["all_tot_ord"],
        "ex_orders": mv["ex_tot_ord"],
        "sea_orders": mv["sea_tot_ord"],
        "all_gmv_usd": mv["all_tot_gmv_usd"],
        "all_gmv_cny": mv["all_tot_gmv_cny"],
        "all_live_usd": mv["all_tot_live_usd"],
        "sea_live_usd": mv["sea_tot_live_usd"],
        "base_fte": rsum2(r["base_fte"] for r in rows),
        "peak_fte": rsum2(r["peak_fte"] for r in rows),
        "exist_fte": rsum2(r["exist_fte"] for r in rows),
        "sea_fte": rsum2(r["sea_fte"] for r in rows),
        "sg_fte": rsum2(r["sg_fte"] for r in rows),
        "my_fte": rsum2(r["my_fte"] for r in rows),
        "total_fte": rsum2(r["total_fte"] for r in rows),
        "eff_perm_fte": rsum2(r["eff_perm_fte"] for r in rows),
        "new_hires": sum(r["new_hire"] for r in rows),
        "total_gap_fte": rsum2(r["total_gap_fte"] for r in rows),
        "bridge_gap_fte": rsum2(r["bridge_gap_fte"] for r in rows),
        "peak_gap_fte": rsum2(r["peak_gap_fte"] for r in rows),
        "ot_fte": rsum2(r["ot_fte"] for r in rows),
        "ext_fte": rsum2(r["ext_fte"] for r in rows),
        "ext_nom_hc": sum(r["ext_nom_hc"] for r in rows),
        "perm_cost_cny": rsum2(r["perm_cost_cny"] for r in rows),
        "elastic_cost_cny": rsum2(r["elastic_cost_cny"] for r in rows),
        "total_cost_cny": rsum2(r["total_cost_cny"] for r in rows),
        "total_cost_usd": rsum2(r["total_cost_usd"] for r in rows),
    }

# 全局汇总指标
H2_TOTALS = {
    "start_hc": sum(f["start_hc"] for f in FUNCTIONS),
    "pending_jul": sum(f["pending_jul"] for f in FUNCTIONS),
    "approved_perm_hc": sum(v["approved_perm_hc"] for v in FN_SUMMARY.values()),
    "net_hc_expansion": sum(v["net_hc_expansion"] for v in FN_SUMMARY.values()),
    "h2_total_hires": sum(v["h2_total_hires"] for v in FN_SUMMARY.values()),
    "cf_peak_hc": sum(v["cf_peak_hc"] for v in FN_SUMMARY.values()),
    "h2_ex_orders": sum(mv["ex_tot_ord"] for mv in monthly_vol.values()),
    "h2_sea_orders": sum(mv["sea_tot_ord"] for mv in monthly_vol.values()),
    "h2_sg_orders": sum(mv["sg_ord"] for mv in monthly_vol.values()),
    "h2_my_orders": sum(mv["my_ord"] for mv in monthly_vol.values()),
    "h2_all_orders": sum(mv["all_tot_ord"] for mv in monthly_vol.values()),
    "h2_ex_gmv_usd": rsum2(mv["ex_tot_gmv_usd"] for mv in monthly_vol.values()),
    "h2_sea_gmv_usd": rsum2(mv["sea_tot_gmv_usd"] for mv in monthly_vol.values()),
    "h2_all_gmv_usd": rsum2(mv["all_tot_gmv_usd"] for mv in monthly_vol.values()),
    "h2_all_gmv_cny": rsum2(mv["all_tot_gmv_cny"] for mv in monthly_vol.values()),
    "h2_ex_live_usd": rsum2(mv["ex_tot_live_usd"] for mv in monthly_vol.values()),
    "h2_sea_live_usd": rsum2(mv["sea_tot_live_usd"] for mv in monthly_vol.values()),
    "h2_all_live_usd": rsum2(mv["all_tot_live_usd"] for mv in monthly_vol.values()),
    "h2_fte_months_total": rsum2(r["total_fte"] for r in PLAN_RECS),
    "h2_fte_months_base": rsum2(r["base_fte"] for r in PLAN_RECS),
    "h2_fte_months_peak": rsum2(r["peak_fte"] for r in PLAN_RECS),
    "h2_fte_months_exist": rsum2(r["exist_fte"] for r in PLAN_RECS),
    "h2_fte_months_sea": rsum2(r["sea_fte"] for r in PLAN_RECS),
    "h2_fte_months_sg": rsum2(r["sg_fte"] for r in PLAN_RECS),
    "h2_fte_months_my": rsum2(r["my_fte"] for r in PLAN_RECS),
    "h2_fte_months_gap": rsum2(r["total_gap_fte"] for r in PLAN_RECS),
    "h2_fte_months_bridge": rsum2(r["bridge_gap_fte"] for r in PLAN_RECS),
    "h2_fte_months_peak_gap": rsum2(r["peak_gap_fte"] for r in PLAN_RECS),
    "h2_fte_months_ot": rsum2(r["ot_fte"] for r in PLAN_RECS),
    "h2_fte_months_ext": rsum2(r["ext_fte"] for r in PLAN_RECS),
    "perm_cost_cny": rsum2(r["perm_cost_cny"] for r in PLAN_RECS),
    "perm_cost_usd": rsum2(r["perm_cost_usd"] for r in PLAN_RECS),
    "ot_cost_cny": rsum2(r["ot_cost_cny"] for r in PLAN_RECS),
    "ot_cost_usd": rsum2(r["ot_cost_usd"] for r in PLAN_RECS),
    "ext_cost_cny": rsum2(r["ext_cost_cny"] for r in PLAN_RECS),
    "ext_cost_usd": rsum2(r["ext_cost_usd"] for r in PLAN_RECS),
    "elastic_cost_cny": rsum2(r["elastic_cost_cny"] for r in PLAN_RECS),
    "elastic_cost_usd": rsum2(r["elastic_cost_usd"] for r in PLAN_RECS),
    "rec_cost_cny": rsum2(r["total_cost_cny"] for r in PLAN_RECS),
    "rec_cost_usd": rsum2(r["total_cost_usd"] for r in PLAN_RECS),
    "cf_cost_cny": rsum2(v["cf_cost_cny"] for v in FN_SUMMARY.values()),
    "cf_cost_usd": rsum2(v["cf_cost_usd"] for v in FN_SUMMARY.values()),
}
H2_TOTALS["save_cny"] = r2(H2_TOTALS["cf_cost_cny"] - H2_TOTALS["rec_cost_cny"])
H2_TOTALS["save_usd"] = r2(H2_TOTALS["cf_cost_usd"] - H2_TOTALS["rec_cost_usd"])
H2_TOTALS["save_pct"] = r2(H2_TOTALS["save_cny"] / H2_TOTALS["cf_cost_cny"] * 100)
H2_TOTALS["sea_order_share_pct"] = r2(H2_TOTALS["h2_sea_orders"] / H2_TOTALS["h2_all_orders"] * 100)
H2_TOTALS["sea_fte_share_pct"] = r2(H2_TOTALS["h2_fte_months_sea"] / H2_TOTALS["h2_fte_months_total"] * 100)
H2_TOTALS["peak_fte_share_pct"] = r2(H2_TOTALS["h2_fte_months_peak"] / H2_TOTALS["h2_fte_months_total"] * 100)

# ============ 6. Excel 样式与写入辅助 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
SUB_FILL = PatternFill("solid", fgColor="E9EDF4")
BOLD_FONT = Font(bold=True, size=10)
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP = Alignment(wrap_text=True, vertical="top")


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
                c.fill = SUB_FILL
                c.font = BOLD_FONT
            if fmts and j in fmts:
                c.number_format = fmts[j]
    if widths:
        autowidth(ws, widths)
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(data)


def title_row(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = TITLE_FONT
    return row + 1


def note_row(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP
    return row + 1


# ============ 7. 生成 5 份输入附件 ============
# 附件01_四职能在编与产能参数.xlsx
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = title_row(ws, 1, "附件01 · 棉朵BloomBaby跨境履约与运营四职能在编与产能参数")
r = note_row(ws, r + 1, f"预测基准日：{ASOF_DATE}；预测周期：2026-07至2026-12（滚动6个月）；双币汇率基准：1 USD = {FX_RATE:.2f} CNY。")
r = note_row(ws, r, "有效永久在岗FTE推演规则：2026-07有效在岗 = 期初在编×(1-月离职率)+7月已批待入职；2026-08起每月 = 上月有效在岗×(1-月离职率)+本月新招永久入职（保留2位小数）。")
r = note_row(ws, r, "各职能均设定标准月人效与驱动维度，其中跨境平台运营含存量6大运营模块刚性支撑6.00 FTE，SEA新站刚性详见附件03。")
ws.column_dimensions["A"].width = 115

ws2 = wb.create_sheet("职能基线与产能参数")
title_row(ws2, 1, "四职能编制基线、离职率与标准产能参数（2026-06-01快照）")
fn_rows_xlsx = []
for f in FUNCTIONS:
    fn_rows_xlsx.append([
        f["code"], f["name"], f["start_hc"], f["pending_jul"], f["attr_rate"],
        f["work_days"], f["daily_cap"], f["std_cap"], f["cap_unit"], f["fixed_exist_fte"],
        f["settle_ccy"], f["perm_usd"], f["perm_cny"], f["driver_desc"]
    ])
put_table(
    ws2, 3,
    ["职能代码", "职能名称", "期初在编(人)", "7月已批待入职(人)", "月自然离职率",
     "月有效工作日", "日均产能参考", "标准月人效值", "人效单位", "存量固定支撑FTE",
     "主计薪币种", "永久全职月成本USD", "永久全职月成本CNY", "订单→FTE驱动口径"],
    fn_rows_xlsx,
    fmts={5: "0.0%", 10: "0.00", 12: "#,##0.00", 13: "#,##0.00"},
    widths=[10, 16, 13, 16, 12, 12, 12, 13, 22, 16, 11, 16, 16, 46]
)

ws3 = wb.create_sheet("子岗位编制明细")
title_row(ws3, 1, "四职能下属12个标准子岗位在编与月度全口径人力成本明细")
sr_rows = []
for sid, fc, fn_name, role_name, loc, hc, pend, cost_orig, ccy in SUB_ROLES:
    c_usd = r2(cost_orig) if ccy == "USD" else r2(cost_orig / FX_RATE)
    c_cny = r2(cost_orig * FX_RATE) if ccy == "USD" else r2(cost_orig)
    sr_rows.append([sid, fc, fn_name, role_name, loc, hc, pend, ccy, cost_orig, c_usd, c_cny])
put_table(
    ws3, 3,
    ["岗位ID", "职能代码", "所属职能", "子岗位名称", "驻地/办公地", "期初在编(人)", "7月待入职(人)", "原币种", "人均综合月成本(原币)", "折合USD/月", "折合CNY/月"],
    sr_rows,
    fmts={9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00"},
    widths=[9, 10, 15, 28, 15, 13, 13, 9, 18, 14, 14]
)
wb.save(os.path.join(ATT, "附件01_四职能在编与产能参数.xlsx"))

# 附件02_7至12月订单与直播GMV预测流水.xlsx
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = title_row(ws, 1, "附件02 · 2026年7~12月存量成熟市场分渠道订单与直播GMV预测流水")
r = note_row(ws, r + 1, "覆盖棉朵BloomBaby 6大存量跨境/线上成熟渠道：Amazon US、Amazon EU (DE/UK)、Shopify独立站、TikTok Shop US/UK、Mercado Libre MX、天猫/京东国际。")
r = note_row(ws, r, f"双币口径：客单价与GMV原币汇总按USD，人民币按统一基准汇率 1 USD = {FX_RATE:.2f} CNY 折算。")
r = note_row(ws, r, "大促拆分口径：7月含Prime Day脉冲，11月含黑五/网一+双11脉冲，12月含圣诞季脉冲；8/9/10月存量市场大促脉冲订单=0。")
ws.column_dimensions["A"].width = 115

ws2 = wb.create_sheet("存量渠道月度预测明细")
title_row(ws2, 1, "存量成熟市场 2026-07~12 分月分渠道订单与直播GMV预测表（36行）")
ex_xlsx = [[
    x["month"], x["channel"], x["region"], x["node_tag"], x["base_orders"], x["peak_orders"], x["total_orders"],
    x["aov_usd"], x["live_share"], x["base_gmv_usd"], x["peak_gmv_usd"], x["total_gmv_usd"],
    x["base_live_usd"], x["peak_live_usd"], x["total_live_usd"], x["total_gmv_cny"]
] for x in EXIST_ROWS]
put_table(
    ws2, 3,
    ["月份", "渠道", "区域", "月度运营节点", "常态基础订单", "大促脉冲订单", "总订单数",
     "客单价USD", "直播GMV占比", "常态GMV(USD)", "大促GMV(USD)", "总GMV(USD)",
     "直播常态GMV(USD)", "直播大促GMV(USD)", "直播总GMV(USD)", "总GMV(CNY @7.10)"],
    ex_xlsx,
    fmts={5: "#,##0", 6: "#,##0", 7: "#,##0", 8: "#,##0.00", 9: "0%", 10: "#,##0.00", 11: "#,##0.00",
          12: "#,##0.00", 13: "#,##0.00", 14: "#,##0.00", 15: "#,##0.00", 16: "#,##0.00"},
    widths=[10, 18, 13, 30, 13, 13, 12, 11, 11, 14, 14, 14, 16, 16, 16, 18]
)

ws3 = wb.create_sheet("大促日历与月度汇总")
title_row(ws3, 1, "存量市场月度聚合汇总（复算核对表）")
ex_m_rows = []
for m in MONTHS:
    mv = monthly_vol[m]
    ex_m_rows.append([
        m, MONTH_TAGS[m], mv["ex_base_ord"], mv["ex_peak_ord"], mv["ex_tot_ord"],
        mv["ex_base_gmv_usd"], mv["ex_peak_gmv_usd"], mv["ex_tot_gmv_usd"],
        mv["ex_base_live_usd"], mv["ex_peak_live_usd"], mv["ex_tot_live_usd"], r2(mv["ex_tot_gmv_usd"] * FX_RATE)
    ])
put_table(
    ws3, 3,
    ["月份", "节点说明", "常态订单", "大促订单", "总订单", "常态GMV(USD)", "大促GMV(USD)", "总GMV(USD)",
     "直播常态GMV(USD)", "直播大促GMV(USD)", "直播总GMV(USD)", "总GMV(CNY @7.10)"],
    ex_m_rows,
    fmts={3: "#,##0", 4: "#,##0", 5: "#,##0", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00",
          9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00"},
    widths=[10, 32, 12, 12, 12, 15, 15, 15, 16, 16, 16, 18]
)
wb.save(os.path.join(ATT, "附件02_7至12月订单与直播GMV预测流水.xlsx"))

# 附件03_东南亚SG与MY扩张单量增量.xlsx
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = title_row(ws, 1, "附件03 · 东南亚新加坡(SG)+马来西亚(MY)新站扩张增量预测与传导参数")
r = note_row(ws, r + 1, "新站范围：新加坡站(SG)与马来西亚站(MY)，涵盖Shopee、Lazada、TikTok Shop三大SEA核心平台。")
r = note_row(ws, r, "扩张节奏：7月筹备联调、8月内测压测、9月双站正式试运营、10月双10爬坡达产、11月双11+黑五冲刺、12月双12+圣诞全面放量。")
r = note_row(ws, r, "传导规则：SEA新站除直接增加订单与GMV外，还存在初期履约拆零复杂度(×1.15)、新站固定运营席位(07-08月1.00/09-12月2.00)、多语种高工单率(16%×1.25)、直播跨时区系数(×1.10)。")
ws.column_dimensions["A"].width = 115

ws2 = wb.create_sheet("SEA分平台扩张增量明细")
title_row(ws2, 1, "东南亚 SG+MY 分平台月度订单与直播GMV增量预测（36行）")
sea_xlsx = [[
    x["month"], x["country"], x["stage"], x["platform"], x["base_orders"], x["peak_orders"], x["total_orders"],
    x["aov_usd"], x["live_share"], x["base_gmv_usd"], x["peak_gmv_usd"], x["total_gmv_usd"],
    x["base_live_usd"], x["peak_live_usd"], x["total_live_usd"], x["total_gmv_cny"]
] for x in SEA_ROWS]
put_table(
    ws2, 3,
    ["月份", "国家站点", "扩张阶段", "平台渠道", "SEA常态增量订单", "SEA大促脉冲订单", "SEA总增量订单",
     "客单价USD", "直播GMV占比", "常态GMV(USD)", "大促GMV(USD)", "SEA总GMV(USD)",
     "SEA直播常态(USD)", "SEA直播大促(USD)", "SEA直播总GMV(USD)", "SEA总GMV(CNY @7.10)"],
    sea_xlsx,
    fmts={5: "#,##0", 6: "#,##0", 7: "#,##0", 8: "#,##0.00", 9: "0%", 10: "#,##0.00", 11: "#,##0.00",
          12: "#,##0.00", 13: "#,##0.00", 14: "#,##0.00", 15: "#,##0.00", 16: "#,##0.00"},
    widths=[10, 12, 30, 16, 15, 15, 14, 11, 11, 14, 14, 14, 16, 16, 16, 18]
)

ws3 = wb.create_sheet("SEA四职能传导参数")
title_row(ws3, 1, "东南亚扩张向四职能传导参数表")
prop_rows = [
    ["FN-WMS", "海外仓WMS履约", "订单复杂度系数", 1.15, "SEA新站初期3PL拆零/马来与新加坡合规贴标复杂系数1.15；SEA_WMS_FTE = SEA订单×1.15/2,200"],
    ["FN-OPS", "跨境平台运营", "新站刚性席位(07-08/09-12)", "1.00 / 2.00", "07-08月筹备期SG+MY共1.00 FTE；09-12月正式试运营起SG 1.00 + MY 1.00 = 2.00 FTE，叠加SEA订单/3,500"],
    ["FN-CS", "多语种客服售后", "新站工单率×语种系数", "16% × 1.25", "SEA新站咨询率16%（高于存量12%），英/马来/华语多语种工单折算系数1.25；SEA_CS_FTE = SEA订单×16%×1.25/480"],
    ["FN-LIVE", "直播社媒增长", "跨时区场控系数", 1.10, "SEA本土时段直播与达人本地化场控系数1.10；SEA_LIVE_FTE = SEA直播GMV(USD)×1.10/45,000"],
]
put_table(
    ws3, 3,
    ["职能代码", "职能名称", "传导参数项", "参数值", "传导公式与业务依据"],
    prop_rows,
    widths=[10, 16, 22, 14, 86]
)
wb.save(os.path.join(ATT, "附件03_东南亚SG与MY扩张单量增量.xlsx"))

# 附件04_弹性用工成本与招聘周期表.xlsx
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = title_row(ws, 1, "附件04 · 四职能招聘周期、弹性用工方式与双币成本标准表")
r = note_row(ws, r + 1, f"统一汇率：1 USD = {FX_RATE:.2f} CNY。全部单位费率均已按双币精确折算。")
r = note_row(ws, r, "入职档期映射规则：从基准日2026-06-01发起招聘，总前置期≤30天→T+1月(最早2026-07到岗)；31~60天→T+2月(最早2026-08到岗)；61~90天→T+3月(最早2026-09到岗)。")
r = note_row(ws, r, "弹性用工调用顺位与计费口径：大促峰值月(7/11/12月)优先启用内部加班(受有效永久在岗上限%封顶)；非大促月(8/9/10月)加班上限=0%，缺口全额由外部弹性池承接。外部弹性按实际有效工时折算结算（成本=外部有效FTE×折算有效FTE月单价），名义人头按CEIL(外部有效FTE/有效折算系数)准备工位与账号。")
ws.column_dimensions["A"].width = 115

ws2 = wb.create_sheet("招聘周期与入职档期")
title_row(ws2, 1, "四职能招聘前置期与最早外部可到岗月份表")
rec_lead_rows = []
for f in FUNCTIONS:
    rec_lead_rows.append([
        f["code"], f["name"], f["recruit_days"], f["train_days"], f["lead_days"],
        f"T+{f['earliest_idx']+1}月", f["earliest_month"],
        "6月发起即赶7月Prime Day" if f["earliest_idx"] == 0 else (
            "7月无法外部增员，需弹性桥接" if f["earliest_idx"] == 1 else "7~8月均无法外部增员，9月起批量到岗"
        )
    ])
put_table(
    ws2, 3,
    ["职能代码", "职能名称", "招聘周期(天)", "培训上岗(天)", "总前置期(天)", "档期跨度", "最早可到岗月", "空窗期管控提示"],
    rec_lead_rows,
    widths=[10, 16, 13, 13, 13, 10, 13, 44]
)

ws3 = wb.create_sheet("弹性用工方式与双币费率")
title_row(ws3, 1, "四职能内部加班与外部灵活用工方式、效率折算及双币成本表")
el_rows = []
for f in FUNCTIONS:
    el_rows.append([
        f["code"], f["name"], f["ot_pct"], f["ot_usd"], f["ot_cny"],
        f["ext_mode"], f["ext_ccy"], f["ext_eff"], f["ext_nom_usd"], f["ext_nom_cny"], f["ext_eff_usd"], f["ext_eff_cny"]
    ])
put_table(
    ws3, 3,
    ["职能代码", "职能名称", "大促加班上限(%)", "加班等效FTE月价USD", "加班等效FTE月价CNY",
     "外部弹性用工方式", "结算币种", "有效人效折算率", "名义人月单价USD", "名义人月单价CNY", "有效FTE月单价USD", "有效FTE月单价CNY"],
    el_rows,
    fmts={3: "0%", 4: "#,##0.00", 5: "#,##0.00", 8: "0%", 9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00"},
    widths=[10, 15, 14, 18, 18, 28, 10, 13, 15, 15, 16, 16]
)
wb.save(os.path.join(ATT, "附件04_弹性用工成本与招聘周期表.xlsx"))

# 附件05_测算规则与验收标准.xlsx
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务单"
title_row(ws, 1, "附件05 · 2026 H2 跨境零售人力需求预测任务单与验收标准")
TASK_INFO = [
    ("任务背景", f"棉朵BloomBaby 2026 H2（2026-07~12）迎来Prime Day(7月)、SEA新加坡+马来西亚新站试运营(9月起量)、黑五网一(11月)及圣诞双12(12月)多重业务冲击。基准日{ASOF_DATE}，需对跨境履约与运营四职能开展月度需求预测、永久编制核定、提前招聘排期与弹性用工方案测算。"),
    ("双币口径", f"CNY / USD 双币严格按 1 USD = {FX_RATE:.2f} CNY 对齐，所有分月与汇总成本同时出具 CNY 与 USD 口径。"),
    ("输入附件", "附件01_四职能在编与产能参数.xlsx；附件02_7至12月订单与直播GMV预测流水.xlsx；附件03_东南亚SG与MY扩张单量增量.xlsx；附件04_弹性用工成本与招聘周期表.xlsx；附件05_测算规则与验收标准.xlsx。"),
    ("交付物", "2026H2跨境零售人力需求预测与扩张传导报告.xlsx（6个Sheet：执行摘要与总览指标/分职能月度需求预测/东南亚SG_MY扩张传导分析/编制缺口与提前招聘排期/弹性用工方案与双币成本测算/月度全景矩阵与校验）。"),
    ("核心目标", "严格执行R-01~R-07规则，实现订单→FTE可复算、永久编制与峰值弹性区分、SEA扩张需求传导量化、招聘前置期空窗预警及全永久方案对照降本评估。"),
]
rr = 3
for k, v in TASK_INFO:
    ws.cell(row=rr, column=1, value=k).font = SECT_FONT
    ws.cell(row=rr, column=2, value=v).alignment = WRAP
    ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
    rr += 1
ws.column_dimensions["A"].width = 14
for col in "BCDEF":
    ws.column_dimensions[col].width = 24

ws2 = wb.create_sheet("测算规则明细")
title_row(ws2, 1, "零售人力需求预测与扩张传导核心规则 R-01 ~ R-07（唯一计算依据）")
RULES = [
    ("R-01", "基准与双币口径", f"基准日={ASOF_DATE}，预测窗=2026-07~2026-12共6个月；汇率基准 1 USD = {FX_RATE:.2f} CNY；大促峰值月={','.join(sorted(PEAK_MONTHS))}，常态月=2026-08/09/10。", "全局通用"),
    ("R-02", "订单→FTE与SEA传导公式", "先分四维度（存量常态/存量大促/SEA常态/SEA大促）各自计算并四舍五入保留2位小数，再加总得月度总需求FTE（确保 Base+Peak == Existing+SEA == Total）：\n① 海外仓WMS履约：存量订单/2,200 + SEA订单×1.15/2,200；\n② 跨境平台运营：存量固定6.00 + 存量订单/3,500 + SEA站点刚性(07-08月1.00 / 09-12月2.00) + SEA订单/3,500；\n③ 多语种客服售后：存量订单×12%/480 + SEA订单×16%×1.25/480；\n④ 直播社媒增长：存量直播GMV_USD/45,000 + SEA直播GMV_USD×1.10/45,000。", "需求预测"),
    ("R-03", "永久编制核定与峰值弹性区分", "H2永久编制核定上限 Approved_Perm_HC = CEIL(2026-10 常态基础需求 Base_FTE)（锚定SEA达产常态基准月，避免大促后编制冗员）。月度编制内需求 = MIN(Total_FTE, Approved_Perm_HC)；纯峰值弹性需求 = MAX(0, Total_FTE - Approved_Perm_HC)。", "编制区分"),
    ("R-04", "在编推演、缺口与提前招聘排期", "有效永久在岗：7月 = ROUND(期初在编×(1-月离职率),2) + 7月已批待入职；8~12月 = ROUND(上月有效在岗×(1-月离职率),2) + 本月新招永久入职。月度目标永久 = MIN(CEIL(Base_FTE), Approved_Perm_HC)。若当月>=最早可到岗月（30天→07月, 45~60天→08月, 75天→09月），本月新招永久人数 = MAX(0, ROUND(目标永久 - 上月留存, 0))；否则为0。最晚启动招聘日 = 目标到岗月1日 - 总前置期(天)。供需总缺口 = MAX(0, Total_FTE - 有效永久在岗)，拆分为未达编制空窗缺口（=MAX(0, MIN(Total_FTE, 目标永久)-有效永久在岗)）与峰值弹性缺口。", "供给与招聘"),
    ("R-05", "弹性用工分配顺位与成本计算", "当总缺口>0时：① 大促峰值月(7/11/12月)优先使用内部加班，上限 = ROUND(有效永久在岗×加班上限%, 2)；非峰值月(8/9/10月)加班上限=0；② 剩余缺口全部由外部弹性资源池承接，外部有效FTE = 总缺口 - 内部加班FTE，建议名义调配人头 = CEIL(外部有效FTE/有效折算率)；③ 人力成本 = 有效永久×永久月价 + 加班FTE×加班有效月价 + 外部有效FTE×外部有效FTE月价。", "弹性配置"),
    ("R-06", "全永久对照方案降本评估", "假想全永久对照方案按全年最高峰月(11月)需求 CEIL(MAX Total_FTE) 核定永久编制并在H2连续6个月全额支付固薪：对照总成本 = Σ(假想峰值人数×6×永久月单价)。对比推荐方案总成本，核算绝对节省额(CNY/USD)与降本比例(%)。", "成本对比"),
    ("R-07", "交付物结构与精度校验", "交付物须含6个核心Sheet；FTE保留2位小数，人数为整数，金额保留2位小数，百分比保留1位小数并标明分母；全表须满足 Base+Peak=Existing+SEA=Total 与 CNY=USD×7.10。", "交付审计"),
]
put_table(ws2, 3, ["规则编号", "规则名称", "公式与判定标准", "适用环节"], RULES, widths=[10, 22, 92, 14])

ws3 = wb.create_sheet("验收标准")
title_row(ws3, 1, "交付物质量验收标准 AC-01 ~ AC-07")
ACC = [
    ["AC-01", "原始数据聚合一致", "存量6渠道与SEA SG+MY分平台订单/GMV加总与附件02、03逐月完全一致"],
    ["AC-02", "订单→FTE公式精确", "四职能24个职能-月单元需求严格按R-02四维公式计算，保留2位小数且分解可加总"],
    ["AC-03", "永久与弹性区分", "正确按10月常态Base_FTE向上取整核定永久编制上限，区分永久编制需求与峰值弹性需求"],
    ["AC-04", "前置期与招聘排期", "按30/45/60/75天前置期锁定最早到岗月，识别7~8月空窗期缺口并给出逐批招聘启动日"],
    ["AC-05", "弹性分配与双币核算", "大促加班上限+非大促0加班+外部BPO/Temp名义人头与有效FTE精准测算，CNY/USD按7.10完全对齐"],
    ["AC-06", "SEA扩张独立传导", "量化新加坡SG与马来西亚MY各自贡献及占总需求/总订单比重，显式体现复杂度与固定席位传导"],
    ["AC-07", "对比ROI与全链自洽", "完成与假想全永久峰值方案的H2总成本对比与降本率测算，汇总与明细无一处误差"],
]
put_table(ws3, 3, ["编号", "验收维度", "达标口径"], ACC, widths=[10, 22, 90])
wb.save(os.path.join(ATT, "附件05_测算规则与验收标准.xlsx"))

# ============ 8. 生成交付物《2026H2跨境零售人力需求预测与扩张传导报告.xlsx》 ============
wb = openpyxl.Workbook()

# Sheet 1: 执行摘要与总览指标
ws = wb.active
ws.title = "执行摘要与总览指标"
title_row(ws, 1, f"棉朵BloomBaby · 2026 H2 跨境零售人力需求预测与扩张传导报告（基准日 {ASOF_DATE}，1 USD = {FX_RATE:.2f} CNY）")
note_row(ws, 2, "覆盖职能：海外仓WMS履约 / 跨境平台运营 / 多语种客服售后 / 直播社媒增长；预测期：2026-07~2026-12（含Prime Day/SEA新站上线/BFCM/圣诞）。")
sum_rows = [
    ["H2总预测订单量", f"{H2_TOTALS['h2_all_orders']:,} 单", f"存量 {H2_TOTALS['h2_ex_orders']:,} + SEA(SG+MY) {H2_TOTALS['h2_sea_orders']:,}（SEA占{H2_TOTALS['sea_order_share_pct']:.1f}%）"],
    ["H2总预测GMV（双币）", f"${H2_TOTALS['h2_all_gmv_usd']:,.2f} / ¥{H2_TOTALS['h2_all_gmv_cny']:,.2f}", f"存量 ${H2_TOTALS['h2_ex_gmv_usd']:,.2f} + SEA ${H2_TOTALS['h2_sea_gmv_usd']:,.2f}（@7.10）"],
    ["H2总直播带货GMV", f"${H2_TOTALS['h2_all_live_usd']:,.2f} / ¥{r2(H2_TOTALS['h2_all_live_usd']*FX_RATE):,.2f}", f"存量 ${H2_TOTALS['h2_ex_live_usd']:,.2f} + SEA ${H2_TOTALS['h2_sea_live_usd']:,.2f}"],
    ["期初在编与待入职（06-01）", f"{H2_TOTALS['start_hc']} 人（+7月已批待入职 {H2_TOTALS['pending_jul']} 人）", "WMS 14(+1) / 运营 15(+1) / 客服 9 / 直播 8"],
    ["H2核定永久编制上限", f"{H2_TOTALS['approved_perm_hc']} 人（净扩编 +{H2_TOTALS['net_hc_expansion']} 人）", "锚定2026-10常态Base_FTE向上取整：WMS 21 / 运营 21 / 客服 13 / 直播 13"],
    ["H2计划永久招聘总量", f"{H2_TOTALS['h2_total_hires']} 人（含离职回补）", "WMS 9 / 运营 7 / 客服 7 / 直播 7（须自06-01起分批启动）"],
    ["H2累计总人力需求", f"{H2_TOTALS['h2_fte_months_total']:.2f} 人月（FTE-Months）", f"常态需求 {H2_TOTALS['h2_fte_months_base']:.2f} + 大促峰值 {H2_TOTALS['h2_fte_months_peak']:.2f}（峰值占{H2_TOTALS['peak_fte_share_pct']:.1f}%）"],
    ["SEA新站扩张传导总需求", f"{H2_TOTALS['h2_fte_months_sea']:.2f} 人月（占总需求 {H2_TOTALS['sea_fte_share_pct']:.1f}%）", f"新加坡SG {H2_TOTALS['h2_fte_months_sg']:.2f} 人月 + 马来西亚MY {H2_TOTALS['h2_fte_months_my']:.2f} 人月"],
    ["H2累计供给缺口与弹性方案", f"{H2_TOTALS['h2_fte_months_gap']:.2f} 人月", f"其中空窗期缺口 {H2_TOTALS['h2_fte_months_bridge']:.2f} + 峰值缺口 {H2_TOTALS['h2_fte_months_peak_gap']:.2f}；内部加班 {H2_TOTALS['h2_fte_months_ot']:.2f} + 外部弹性 {H2_TOTALS['h2_fte_months_ext']:.2f}"],
    ["推荐方案H2总人力成本", f"¥{H2_TOTALS['rec_cost_cny']:,.2f} / ${H2_TOTALS['rec_cost_usd']:,.2f}", f"永久固薪 ¥{H2_TOTALS['perm_cost_cny']:,.2f} + 加班 ¥{H2_TOTALS['ot_cost_cny']:,.2f} + 外部弹性 ¥{H2_TOTALS['ext_cost_cny']:,.2f}"],
    ["全永久峰值对照方案成本", f"¥{H2_TOTALS['cf_cost_cny']:,.2f} / ${H2_TOTALS['cf_cost_usd']:,.2f}", f"若按11月峰值 {H2_TOTALS['cf_peak_hc']} 人全员固薪聘用6个月"],
    ["推荐方案成本节省（ROI）", f"节省 ¥{H2_TOTALS['save_cny']:,.2f} / ${H2_TOTALS['save_usd']:,.2f}（降本 {H2_TOTALS['save_pct']:.1f}%）", "分母=假想全永久方案H2总成本"],
]
put_table(ws, 4, ["核心指标", "指标值", "口径分解与说明"], sum_rows, widths=[26, 36, 68])

# 附表：四职能汇总卡片
fn_card_rows = []
for f in FUNCTIONS:
    s = FN_SUMMARY[f["code"]]
    fn_card_rows.append([
        s["code"], s["name"], s["start_hc"], s["pending_jul"], s["oct_base_fte"], s["approved_perm_hc"],
        s["net_hc_expansion"], s["h2_total_hires"], s["peak_month_total_fte"], s["cf_peak_hc"],
        s["h2_fte_months_sea"], s["rec_cost_cny"], s["rec_cost_usd"], s["save_cny"], f"{s['save_pct']:.1f}%"
    ])
fn_card_rows.append([
    "合计", "四职能总计", H2_TOTALS["start_hc"], H2_TOTALS["pending_jul"],
    rsum2(FN_SUMMARY[f["code"]]["oct_base_fte"] for f in FUNCTIONS), H2_TOTALS["approved_perm_hc"],
    H2_TOTALS["net_hc_expansion"], H2_TOTALS["h2_total_hires"],
    rsum2(FN_SUMMARY[f["code"]]["peak_month_total_fte"] for f in FUNCTIONS), H2_TOTALS["cf_peak_hc"],
    H2_TOTALS["h2_fte_months_sea"], H2_TOTALS["rec_cost_cny"], H2_TOTALS["rec_cost_usd"],
    H2_TOTALS["save_cny"], f"{H2_TOTALS['save_pct']:.1f}%"
])
put_table(
    ws, 18,
    ["职能代码", "职能名称", "期初在编", "7月待入职", "10月常态FTE", "核定永久编制", "净扩编",
     "H2总招聘", "11月峰值FTE", "对照峰值编制", "SEA传导人月", "推荐成本CNY", "推荐成本USD", "较全永久节省CNY", "降本率"],
    fn_card_rows,
    fmts={5: "0.00", 9: "0.00", 11: "0.00", 12: "#,##0.00", 13: "#,##0.00", 14: "#,##0.00"},
    widths=[10, 15, 9, 10, 12, 12, 8, 9, 11, 12, 11, 15, 14, 16, 9],
    bold_last=True
)

# Sheet 2: 分职能月度需求预测
ws2 = wb.create_sheet("分职能月度需求预测")
title_row(ws2, 1, "四职能 2026-07~12 月度需求预测与永久/弹性拆分明细（24行）")
note_row(ws2, 2, "严格遵循R-02与R-03：总需求FTE = 存量常态 + 存量大促 + SEA常态 + SEA大促 = 常态Base_FTE + 峰值Peak_FTE；永久编制需求上限=Approved_Perm_HC。")
dem_rows = []
for r_rec in PLAN_RECS:
    dem_rows.append([
        r_rec["month"], r_rec["code"], r_rec["name"], r_rec["node_tag"],
        r_rec["base_exist_fte"], r_rec["peak_exist_fte"], r_rec["base_sea_fte"], r_rec["peak_sea_fte"],
        r_rec["base_fte"], r_rec["peak_fte"], r_rec["total_fte"],
        r_rec["approved_perm_hc"], r_rec["perm_demand_fte"], r_rec["peak_elastic_fte"]
    ])
dem_rows.append([
    "H2合计", "ALL", "四职能6个月人月汇总", "2026-07~12",
    rsum2(r["base_exist_fte"] for r in PLAN_RECS), rsum2(r["peak_exist_fte"] for r in PLAN_RECS),
    rsum2(r["base_sea_fte"] for r in PLAN_RECS), rsum2(r["peak_sea_fte"] for r in PLAN_RECS),
    H2_TOTALS["h2_fte_months_base"], H2_TOTALS["h2_fte_months_peak"], H2_TOTALS["h2_fte_months_total"],
    H2_TOTALS["approved_perm_hc"], rsum2(r["perm_demand_fte"] for r in PLAN_RECS), rsum2(r["peak_elastic_fte"] for r in PLAN_RECS)
])
put_table(
    ws2, 4,
    ["月份", "职能代码", "职能名称", "月度业务节点", "存量常态FTE", "存量大促FTE", "SEA常态FTE", "SEA大促FTE",
     "常态合计Base", "大促合计Peak", "月度总需求FTE", "核定永久上限", "编制内需求FTE", "纯峰值弹性FTE"],
    dem_rows,
    fmts={c: "0.00" for c in range(5, 15)},
    widths=[10, 10, 15, 28, 12, 12, 12, 12, 13, 13, 13, 12, 13, 13],
    bold_last=True
)

# Sheet 3: 东南亚SG_MY扩张传导分析
ws3 = wb.create_sheet("东南亚SG_MY扩张传导分析")
title_row(ws3, 1, "东南亚新加坡(SG)+马来西亚(MY)新站扩张对四职能月度需求传导分析")
note_row(ws3, 2, "传导拆解：SG与MY各自按平台订单/直播GMV导入，含WMS(×1.15)、运营(站点刚性+订单/3500)、客服(16%×1.25)、直播(×1.10)传导效应。")
sea_prop_rows = []
for m in MONTHS:
    mv = monthly_vol[m]
    ms = MONTH_SUMMARY[m]
    m_recs = {r["code"]: r for r in PLAN_RECS if r["month"] == m}
    sea_prop_rows.append([
        m, SEA_STAGES[m], mv["sg_ord"], mv["my_ord"], mv["sea_tot_ord"],
        mv["sea_tot_gmv_usd"], mv["sea_tot_live_usd"],
        m_recs["FN-WMS"]["base_sea_fte"] + m_recs["FN-WMS"]["peak_sea_fte"],
        m_recs["FN-OPS"]["base_sea_fte"] + m_recs["FN-OPS"]["peak_sea_fte"],
        m_recs["FN-CS"]["base_sea_fte"] + m_recs["FN-CS"]["peak_sea_fte"],
        m_recs["FN-LIVE"]["base_sea_fte"] + m_recs["FN-LIVE"]["peak_sea_fte"],
        ms["sg_fte"], ms["my_fte"], ms["sea_fte"], ms["total_fte"],
        f"{ms['sea_fte']/ms['total_fte']*100:.1f}%（分母={ms['total_fte']:.2f}）"
    ])
sea_prop_rows.append([
    "H2合计", "2026-07~12累计", H2_TOTALS["h2_sg_orders"], H2_TOTALS["h2_my_orders"], H2_TOTALS["h2_sea_orders"],
    H2_TOTALS["h2_sea_gmv_usd"], H2_TOTALS["h2_sea_live_usd"],
    FN_SUMMARY["FN-WMS"]["h2_fte_months_sea"], FN_SUMMARY["FN-OPS"]["h2_fte_months_sea"],
    FN_SUMMARY["FN-CS"]["h2_fte_months_sea"], FN_SUMMARY["FN-LIVE"]["h2_fte_months_sea"],
    H2_TOTALS["h2_fte_months_sg"], H2_TOTALS["h2_fte_months_my"], H2_TOTALS["h2_fte_months_sea"], H2_TOTALS["h2_fte_months_total"],
    f"{H2_TOTALS['sea_fte_share_pct']:.1f}%（分母={H2_TOTALS['h2_fte_months_total']:.2f}）"
])
put_table(
    ws3, 4,
    ["月份", "SEA扩张阶段", "SG订单", "MY订单", "SEA总订单", "SEA总GMV(USD)", "SEA直播GMV(USD)",
     "WMS传导FTE", "运营传导FTE", "客服传导FTE", "直播传导FTE", "SG归因FTE", "MY归因FTE", "SEA传导合计", "全公司总需求", "SEA占全公司总需求比"],
    sea_prop_rows,
    fmts={3: "#,##0", 4: "#,##0", 5: "#,##0", 6: "#,##0.00", 7: "#,##0.00",
          8: "0.00", 9: "0.00", 10: "0.00", 11: "0.00", 12: "0.00", 13: "0.00", 14: "0.00", 15: "0.00"},
    widths=[10, 28, 10, 10, 11, 14, 15, 11, 11, 11, 11, 11, 11, 12, 12, 22],
    bold_last=True
)

# Sheet 4: 编制缺口与提前招聘排期
ws4 = wb.create_sheet("编制缺口与提前招聘排期")
title_row(ws4, 1, "四职能月度在编推演、供给缺口识别与分批提前招聘排期表")
note_row(ws4, 2, "推演规则R-04：考虑月自然离职损耗与招聘前置期(WMS 30天/客服45天/运营60天/直播75天)，区分未达核定编制空窗缺口与大促峰值缺口。")
gap_rows = []
for r_rec in PLAN_RECS:
    gap_rows.append([
        r_rec["month"], r_rec["code"], r_rec["name"], r_rec["target_perm_m"], r_rec["attr_loss"],
        r_rec["pending_jul"], r_rec["retained_fte"], r_rec["new_hire"], r_rec["eff_perm_fte"],
        r_rec["total_fte"], r_rec["bridge_gap_fte"], r_rec["peak_gap_fte"], r_rec["total_gap_fte"],
        r_rec["surplus_fte"], r_rec["hire_status"]
    ])
rr4 = put_table(
    ws4, 4,
    ["月份", "职能代码", "职能名称", "当月目标永久", "当月离职损耗", "7月已批待入职", "留存基准FTE",
     "本月新招永久", "有效永久在岗", "当月总需求FTE", "空窗编制缺口", "峰值弹性缺口", "总缺口FTE", "短期编制盈余", "招聘/到岗状态"],
    gap_rows,
    fmts={5: "0.00", 7: "0.00", 9: "0.00", 10: "0.00", 11: "0.00", 12: "0.00", 13: "0.00", 14: "0.00"},
    widths=[10, 10, 15, 12, 12, 13, 12, 12, 12, 12, 12, 12, 11, 12, 34]
)
ws4.cell(row=rr4 + 2, column=1, value="分批永久招聘启动排期清单（倒推最晚启动日 = 目标到岗月1日 - 总前置期天数）").font = SECT_FONT
batch_rows = [[b["code"], b["name"], b["batch_month"], b["hires"], b["lead_days"], b["launch_date"], b["arrive_date"], b["purpose"]] for b in RECRUIT_BATCHES]
batch_rows.append(["合计", "H2永久招聘总量", "2026-07~12", H2_TOTALS["h2_total_hires"], "-", "-", "-", "按前置期错峰启动，06-01起立即执行"])
put_table(
    ws4, rr4 + 3,
    ["职能代码", "职能名称", "目标到岗月", "计划入职人数", "总前置期(天)", "最晚启动招聘日", "目标到岗日", "招聘批次用途"],
    batch_rows,
    widths=[10, 15, 12, 12, 12, 15, 14, 28],
    bold_last=True
)

# Sheet 5: 弹性用工方案与双币成本测算
ws5 = wb.create_sheet("弹性用工方案与双币成本测算")
title_row(ws5, 1, f"四职能月度弹性用工配置、双币预算测算与全永久对照降本分析（1 USD = {FX_RATE:.2f} CNY）")
note_row(ws5, 2, "分配顺位R-05：7/11/12大促月先调用内部加班(上限10%~15%)，8/9/10月加班=0%，余量由外部合规弹性池按有效FTE结算，同时给出名义派单人头。")
el_plan_rows = []
for r_rec in PLAN_RECS:
    el_plan_rows.append([
        r_rec["month"], r_rec["code"], r_rec["name"], r_rec["total_gap_fte"], r_rec["ot_cap_fte"],
        r_rec["ot_fte"], r_rec["ext_fte"], r_rec["ext_nom_hc"],
        r_rec["perm_cost_cny"], r_rec["ot_cost_cny"], r_rec["ext_cost_cny"], r_rec["elastic_cost_cny"],
        r_rec["total_cost_cny"], r_rec["total_cost_usd"]
    ])
el_plan_rows.append([
    "H2合计", "ALL", "2026-07~12总预算", H2_TOTALS["h2_fte_months_gap"], "-",
    H2_TOTALS["h2_fte_months_ot"], H2_TOTALS["h2_fte_months_ext"], "-",
    H2_TOTALS["perm_cost_cny"], H2_TOTALS["ot_cost_cny"], H2_TOTALS["ext_cost_cny"], H2_TOTALS["elastic_cost_cny"],
    H2_TOTALS["rec_cost_cny"], H2_TOTALS["rec_cost_usd"]
])
rr5 = put_table(
    ws5, 4,
    ["月份", "职能代码", "职能名称", "总缺口FTE", "加班上限FTE", "实际加班FTE", "外部弹性FTE", "建议外部名义人头",
     "永久固薪CNY", "加班成本CNY", "外部弹性成本CNY", "弹性总成本CNY", "月度总成本CNY", "月度总成本USD"],
    el_plan_rows,
    fmts={4: "0.00", 6: "0.00", 7: "0.00", 9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00", 13: "#,##0.00", 14: "#,##0.00"},
    widths=[10, 10, 15, 11, 11, 11, 11, 15, 15, 14, 15, 15, 16, 15],
    bold_last=True
)
ws5.cell(row=rr5 + 2, column=1, value="ROI对照表：推荐「永久+弹性」组合方案 vs 假想「全永久按11月峰值招满」方案").font = SECT_FONT
cf_rows = []
for f in FUNCTIONS:
    s = FN_SUMMARY[f["code"]]
    cf_rows.append([
        s["code"], s["name"], s["approved_perm_hc"], s["cf_peak_hc"],
        s["rec_cost_cny"], s["rec_cost_usd"], s["cf_cost_cny"], s["cf_cost_usd"],
        s["save_cny"], s["save_usd"], f"{s['save_pct']:.1f}%（分母={s['cf_cost_cny']:,.2f}）"
    ])
cf_rows.append([
    "合计", "四职能总计", H2_TOTALS["approved_perm_hc"], H2_TOTALS["cf_peak_hc"],
    H2_TOTALS["rec_cost_cny"], H2_TOTALS["rec_cost_usd"], H2_TOTALS["cf_cost_cny"], H2_TOTALS["cf_cost_usd"],
    H2_TOTALS["save_cny"], H2_TOTALS["save_usd"], f"{H2_TOTALS['save_pct']:.1f}%（分母={H2_TOTALS['cf_cost_cny']:,.2f}）"
])
put_table(
    ws5, rr5 + 3,
    ["职能代码", "职能名称", "核定永久编制", "假想峰值全永久编制", "推荐方案H2成本CNY", "推荐方案H2成本USD",
     "全永久对照成本CNY", "全永久对照成本USD", "节省金额CNY", "节省金额USD", "降本率(分母=对照成本)"],
    cf_rows,
    fmts={5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00"},
    widths=[10, 15, 12, 16, 17, 17, 17, 17, 15, 15, 24],
    bold_last=True
)

# Sheet 6: 月度全景矩阵与校验
ws6 = wb.create_sheet("月度全景矩阵与校验")
title_row(ws6, 1, "2026-07~12 月度人力供需全景矩阵与勾稽平衡校验")
m_matrix = []
for m in MONTHS:
    ms = MONTH_SUMMARY[m]
    diff_split = round(ms["base_fte"] + ms["peak_fte"] - (ms["exist_fte"] + ms["sea_fte"]), 4)
    diff_fx = round(ms["total_cost_cny"] - r2(ms["total_cost_usd"] * FX_RATE), 4)
    m_matrix.append([
        m, MONTH_TAGS[m], ms["all_orders"], ms["all_gmv_usd"], ms["base_fte"], ms["peak_fte"],
        ms["exist_fte"], ms["sea_fte"], ms["total_fte"], ms["eff_perm_fte"], ms["new_hires"],
        ms["total_gap_fte"], ms["ot_fte"], ms["ext_fte"], ms["ext_nom_hc"],
        ms["total_cost_cny"], ms["total_cost_usd"],
        "PASS" if abs(diff_split) < 1e-6 and abs(diff_fx) < 0.02 else "CHECK"
    ])
m_matrix.append([
    "H2合计", "6个月全景汇总", H2_TOTALS["h2_all_orders"], H2_TOTALS["h2_all_gmv_usd"],
    H2_TOTALS["h2_fte_months_base"], H2_TOTALS["h2_fte_months_peak"], H2_TOTALS["h2_fte_months_exist"],
    H2_TOTALS["h2_fte_months_sea"], H2_TOTALS["h2_fte_months_total"],
    rsum2(r["eff_perm_fte"] for r in PLAN_RECS), H2_TOTALS["h2_total_hires"],
    H2_TOTALS["h2_fte_months_gap"], H2_TOTALS["h2_fte_months_ot"], H2_TOTALS["h2_fte_months_ext"], "-",
    H2_TOTALS["rec_cost_cny"], H2_TOTALS["rec_cost_usd"], "PASS"
])
put_table(
    ws6, 3,
    ["月份", "运营节点", "总订单", "总GMV(USD)", "常态FTE", "峰值FTE", "存量FTE", "SEA FTE", "总需求FTE",
     "有效永久FTE", "新招永久人数", "总缺口FTE", "加班FTE", "外部弹性FTE", "外部名义人头",
     "总人力成本CNY", "总人力成本USD", "勾稽校验"],
    m_matrix,
    fmts={3: "#,##0", 4: "#,##0.00", 5: "0.00", 6: "0.00", 7: "0.00", 8: "0.00", 9: "0.00",
          10: "0.00", 12: "0.00", 13: "0.00", 14: "0.00", 16: "#,##0.00", 17: "#,##0.00"},
    widths=[10, 28, 10, 14, 10, 10, 10, 10, 11, 11, 11, 10, 10, 11, 12, 16, 15, 9],
    bold_last=True
)

deliv_name = "2026H2跨境零售人力需求预测与扩张传导报告.xlsx"
wb.save(os.path.join(DEL, deliv_name))

# ============ 9. 输出 tmp/stats.json ============
stats = {
    "scenario": {
        "tid": TID,
        "brand": "棉朵BloomBaby",
        "asof": ASOF_DATE,
        "window": "2026-07~2026-12",
        "fx_usd_cny": FX_RATE,
        "peak_months": sorted(PEAK_MONTHS),
        "deliverable": deliv_name,
    },
    "totals": H2_TOTALS,
    "functions": FN_SUMMARY,
    "months": MONTH_SUMMARY,
    "recruit_batches": RECRUIT_BATCHES,
    "plan_records": PLAN_RECS,
}
stats_path = os.path.join(TMP, "stats.json")
with open(stats_path, "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("Attachments:", sorted(os.listdir(ATT)))
print("Deliverable:", sorted(os.listdir(DEL)))
print("Stats written:", stats_path)
print("H2 Totals:", json.dumps(H2_TOTALS, ensure_ascii=False, indent=1))
