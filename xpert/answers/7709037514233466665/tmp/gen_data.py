#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037514233466665 单位经济性分析工作流 > 计算客户终身价值（P1，meta_hit=true）
场景：棉朵BloomBaby 国内母婴全渠道，母婴育儿分龄队列（5个育儿阶段 C1~C5 × 3大获客源 S1~S3 = 15个细分子队列）
  24个月现金流折现 CLV（DCF-CLV，年化 WACC = 10.0%，月折现口径 DF_m = 1/(1+0.10)^(m/12)）与自然毕业流失+品类跃升建模。
  时间锚点：2025-11-28（完整追踪 2023-12 入组批次 M1~M24 至 2025-11）；全部金额纯人民币 CNY。
  规则 DCF-01~DCF-08 全部显式定义于附件05。
产出：
  - attachments/ × 5 xlsx（≥3000B）
  - deliverables/母婴分龄队列24个月DCF-CLV分析报告.xlsx（7 sheet 可审计台账，≥3000B）
  - tmp/stats.json（全链路自洽计算结果）
"""
import json
import os
import random
import sys
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, style_header, wrap_all, write_title  # noqa: F401

TID = "7709037514233466665"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2025-11-28"
COHORT_ENTRY = "2023-12"
WACC = 0.10
MONTHS = list(range(1, 25))
CAL_MONTHS = {
    m: f"{2023 + (11 + m) // 12:04d}-{(11 + m) % 12 + 1:02d}" for m in MONTHS
}
DF = {m: 1.0 / ((1.0 + WACC) ** (m / 12.0)) for m in MONTHS}


def r2(x):
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def r1(x):
    return float(Decimal(str(x)).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))


def r4(x):
    return float(Decimal(str(x)).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP))


# ============ 1. 静态业务维度与篮子参数（附件01） ============
STAGES = {
    "C1": ("孕中晚期", "孕16周~预产期（未出生建档）", "B1→B2→B3→B4→B5（产后二段激活+跨品类爬坡）"),
    "C2": ("0-6月新生儿", "0~6月龄", "B2→B3→B4→B5（高频纸尿裤切入→辅食/出行高毛利跃升）"),
    "C3": ("7-18月辅食期", "7~18月龄", "B3→B4→B5（辅食喂养高毛利切入→大件出行→学步）"),
    "C4": ("19-36月学步期", "19~36月龄", "B5→B6（拉拉裤与早教→M15起如厕戒断后减速）"),
    "C5": ("3-6岁学龄前", "37~72月龄（平均54月龄入组）", "B5→B6（M10~M18满6岁/72月龄自然毕业悬崖流失）"),
}
STAGE_ORDER = ["C1", "C2", "C3", "C4", "C5"]

SOURCES = {
    "S1": ("私域孕校/老客裂变", "母婴孕校沙龙+老客转介绍+企微社群转化", "低CAC、高信任、最强留存与复购延展"),
    "S2": ("内容种草（小红书/社群）", "小红书达人种草笔记+育儿社群团购转化", "中CAC、强品类心智与跨品类跃升弹性大"),
    "S3": ("公域效果信息流（千川/广点通）", "千川/广点通竞价投放+大促单品直降券", "高CAC、价格敏感、中后期留存衰减快"),
}
SRC_ORDER = ["S1", "S2", "S3"]

# 品类篮子 UE 参数: (篮子名, 代表SKU, 含税典型AOV, 典型退货率, COGS占净营收率, 平台佣金及支付费率, 单均履约物流包材费CNY)
BASKETS = {
    "B1": ("待产囤货基础篮", "BF-150奶瓶/FW-80湿巾/MP-60隔尿垫/SW-01睡袋", 158.0, 0.040, 0.48, 0.06, 14.0),
    "B2": ("新生儿高频耗材篮", "NB-DB01日用纸尿裤/NB-DB02夜用/CM-50护臀膏", 142.0, 0.025, 0.52, 0.06, 13.5),
    "B3": ("辅食喂养进阶篮", "FM-02辅食机/FP-02米粉/SC-250吸管杯/PT-03恒温壶", 228.0, 0.050, 0.43, 0.06, 15.0),
    "B4": ("出行耐用品大件篮", "BB-1000婴儿车/CS-200安全座椅/HT-01背带/CM-90床垫", 420.0, 0.070, 0.45, 0.06, 26.0),
    "B5": ("学步拉拉裤早教篮", "NB-Pull拉拉裤/TK-100早教积木/SW-60感统球/NP-01护栏", 198.0, 0.045, 0.46, 0.06, 15.0),
    "B6": ("学龄前洗护家居篮", "BS-300二类洗护/BS-4P床品4件套/TK-100积木补充装", 132.0, 0.055, 0.50, 0.06, 14.0),
}
BASKET_ORDER = ["B1", "B2", "B3", "B4", "B5", "B6"]


def get_basket(stage, m):
    if stage == "C1":
        if m <= 3:
            return "B1"
        elif m <= 9:
            return "B2"
        elif m <= 14:
            return "B3"
        elif m <= 20:
            return "B4"
        return "B5"
    if stage == "C2":
        if m <= 6:
            return "B2"
        elif m <= 12:
            return "B3"
        elif m <= 19:
            return "B4"
        return "B5"
    if stage == "C3":
        if m <= 9:
            return "B3"
        elif m <= 16:
            return "B4"
        return "B5"
    if stage == "C4":
        return "B5" if m <= 14 else "B6"
    return "B5" if m <= 4 else "B6"


# ============ 2. 原始模拟参数（生成附件02/03/04原始事实表） ============
N0_MAP = {
    ("C1", "S1"): 900, ("C1", "S2"): 1100, ("C1", "S3"): 800,
    ("C2", "S1"): 1000, ("C2", "S2"): 1500, ("C2", "S3"): 1400,
    ("C3", "S1"): 750, ("C3", "S2"): 1200, ("C3", "S3"): 1300,
    ("C4", "S1"): 550, ("C4", "S2"): 950, ("C4", "S3"): 1150,
    ("C5", "S1"): 400, ("C5", "S2"): 700, ("C5", "S3"): 1100,
}

RET_BASE = {
    "C1": [1.00, 0.28, 0.26, 0.43, 0.42, 0.40, 0.39, 0.37, 0.36, 0.35, 0.34, 0.33,
           0.32, 0.31, 0.30, 0.29, 0.28, 0.27, 0.26, 0.25, 0.24, 0.23, 0.22, 0.21],
    "C2": [1.00, 0.48, 0.44, 0.41, 0.39, 0.37, 0.36, 0.35, 0.33, 0.32, 0.31, 0.30,
           0.29, 0.27, 0.26, 0.25, 0.24, 0.23, 0.21, 0.20, 0.19, 0.18, 0.17, 0.16],
    "C3": [1.00, 0.40, 0.36, 0.33, 0.30, 0.28, 0.26, 0.24, 0.22, 0.21, 0.19, 0.18,
           0.17, 0.15, 0.14, 0.13, 0.12, 0.11, 0.10, 0.095, 0.090, 0.085, 0.080, 0.075],
    "C4": [1.00, 0.34, 0.30, 0.27, 0.24, 0.22, 0.20, 0.18, 0.165, 0.15, 0.14, 0.13,
           0.115, 0.10, 0.080, 0.068, 0.058, 0.050, 0.044, 0.039, 0.035, 0.031, 0.028, 0.025],
    "C5": [1.00, 0.27, 0.23, 0.20, 0.18, 0.16, 0.14, 0.12, 0.10, 0.070, 0.048, 0.035,
           0.025, 0.019, 0.015, 0.012, 0.010, 0.009, 0.008, 0.007, 0.006, 0.006, 0.005, 0.005],
}
SRC_RET_MULT = {"S1": 1.15, "S2": 1.00, "S3": 0.85}
SRC_FREQ_BASE = {"S1": 1.16, "S2": 1.08, "S3": 1.02}
STAGE_FREQ_MULT = {"C1": 1.02, "C2": 1.06, "C3": 1.00, "C4": 0.96, "C5": 0.92}

# 获客成本台账原始项: (媒体/达人/孕校直接费, 引流券与裂变奖励补贴, 代理服务费, 错摊固定人力与品牌PR费[须剔除], 跨月归因调整净额)
CAC_LEDGER = {
    ("C1", "S1"): (82800.00, 22500.00, 8100.00, 14400.00, 5400.00),
    ("C1", "S2"): (137500.00, 35200.00, 12650.00, 13200.00, 14850.00),
    ("C1", "S3"): (118400.00, 26400.00, 8800.00, 7200.00, -11200.00),
    ("C2", "S1"): (88000.00, 26000.00, 8000.00, 16000.00, 6000.00),
    ("C2", "S2"): (172500.00, 45000.00, 15000.00, 18000.00, 19500.00),
    ("C2", "S3"): (198800.00, 46200.00, 16800.00, 11200.00, -15400.00),
    ("C3", "S1"): (70500.00, 21000.00, 6750.00, 12000.00, 3750.00),
    ("C3", "S2"): (133200.00, 31200.00, 12000.00, 13200.00, 13200.00),
    ("C3", "S3"): (197600.00, 46800.00, 15600.00, 10400.00, -10400.00),
    ("C4", "S1"): (38500.00, 11550.00, 3850.00, 7700.00, 2200.00),
    ("C4", "S2"): (85500.00, 23750.00, 7600.00, 9500.00, 4750.00),
    ("C4", "S3"): (124200.00, 31050.00, 11500.00, 9200.00, 8050.00),
    ("C5", "S1"): (22800.00, 7200.00, 2400.00, 4800.00, 1200.00),
    ("C5", "S2"): (51800.00, 15400.00, 4900.00, 6300.00, 3500.00),
    ("C5", "S3"): (121000.00, 37400.00, 11000.00, 8800.00, 12100.00),
}

# 跨月归因与错账调整凭证明细（合计严格等于 CAC_LEDGER[k][4]）
ADJ_VOUCHERS = [
    ("ADJ-01", "C1-S1", "2023-11", "2023-12", "跨月调增", 5400.00, "11月下旬合作孕校场次物料尾款于12月建档批次核销归集"),
    ("ADJ-02", "C1-S2", "2023-11", "2023-12", "跨月调增", 14850.00, "11月下旬小红书孕期攻略笔记延迟种草并在12月首购转化的达人助推费补入"),
    ("ADJ-03", "C1-S3", "2023-12", "2024-01", "错账剔除", -11200.00, "12月末千川元旦测试素材空耗错记入本队列，调出至2024-01队列"),
    ("ADJ-04", "C2-S1", "2023-11", "2023-12", "跨月调增", 6000.00, "老客邀请11月种草12月成交的跨月兑现奖励补计"),
    ("ADJ-05", "C2-S2", "2023-11", "2023-12", "跨月调增", 19500.00, "11月新生儿纸尿裤评测笔记产生12月滞后转化的投流加推费用归因调入"),
    ("ADJ-06", "C2-S3", "2023-12", "—", "刷量核减冲回", -15400.00, "广点通信息流异常点击经渠道核实后退费冲回"),
    ("ADJ-07", "C3-S1", "2023-11", "2023-12", "跨月调增", 3750.00, "社区亲子活动11月预付场地费按12月实际到场建档人数分摊调入"),
    ("ADJ-08", "C3-S2", "2023-11", "2023-12", "跨月调增", 13200.00, "11月辅食机种草长图文12月长尾转化对应的达人佣金补计"),
    ("ADJ-09", "C3-S3", "2023-12", "2024-01", "错账剔除", -10400.00, "12月31日跨年大促测试预算错摊至本队列予以剔除"),
    ("ADJ-10", "C4-S1", "2023-11", "2023-12", "跨月调增", 2200.00, "社群拼团跨月老带新礼券成本补计"),
    ("ADJ-11", "C4-S2", "2023-11", "2023-12", "跨月调增", 4750.00, "学步早教积木内容种草跨月长尾归因调增"),
    ("ADJ-12", "C4-S3", "2023-11", "2023-12", "跨月调增", 8050.00, "11月滞后结算的信息流代理返点差额补计归入"),
    ("ADJ-13", "C5-S1", "2023-11", "2023-12", "跨月调增", 1200.00, "门店会员跨月复购转介绍补贴补计"),
    ("ADJ-14", "C5-S2", "2023-11", "2023-12", "跨月调增", 3500.00, "大童洗护种草笔记跨月转化归因调增"),
    ("ADJ-15", "C5-S3", "2023-11", "2023-12", "跨月调增", 12100.00, "11月末预热点击于12月成单的千川滞后归因消耗补计归入"),
]

# 2026 Q1 计划拉新预算基线（总计 ¥2,400,000.00）与渠道产能上限
Q1_BASE = {
    ("C1", "S1"): 130000.0, ("C1", "S2"): 210000.0, ("C1", "S3"): 160000.0,
    ("C2", "S1"): 150000.0, ("C2", "S2"): 280000.0, ("C2", "S3"): 260000.0,
    ("C3", "S1"): 110000.0, ("C3", "S2"): 210000.0, ("C3", "S3"): 250000.0,
    ("C4", "S1"): 60000.0, ("C4", "S2"): 130000.0, ("C4", "S3"): 170000.0,
    ("C5", "S1"): 40000.0, ("C5", "S2"): 80000.0, ("C5", "S3"): 160000.0,
}

Q1_CAP = {
    ("C1", "S1"): (210000.0, "线下孕校排期与产科合作场次上限约+61.5%"),
    ("C1", "S2"): (420000.0, "小红书孕产KOL档期与信息流助推翻倍上限"),
    ("C1", "S3"): (160000.0, "控费观察队列维持基准预算"),
    ("C2", "S1"): (250000.0, "新生儿月子中心与老客裂变池扩张上限约+66.7%"),
    ("C2", "S2"): (520000.0, "小红书科学育儿达人矩阵与社群团长扩量上限"),
    ("C2", "S3"): (260000.0, "控费观察队列维持基准预算"),
    ("C3", "S1"): (180000.0, "辅食育儿社群私域裂变产能上限约+63.6%"),
    ("C3", "S2"): (400000.0, "辅食测评达人内容种草扩量上限"),
    ("C3", "S3"): (250000.0, "警戒队列禁止扩量"),
    ("C4", "S1"): (60000.0, "控费观察队列维持基准预算"),
    ("C4", "S2"): (130000.0, "警戒队列禁止扩量"),
    ("C4", "S3"): (170000.0, "红线停投队列清零释放"),
    ("C5", "S1"): (40000.0, "警戒队列禁止扩量"),
    ("C5", "S2"): (80000.0, "红线停投队列清零释放"),
    ("C5", "S3"): (160000.0, "红线停投队列清零释放"),
}

# 生成 360 行原始月度明细
rng = random.Random(20251128)
RAW_MONTHLY = []
for st in STAGE_ORDER:
    for src in SRC_ORDER:
        cid = f"{st}-{src}"
        n0 = N0_MAP[(st, src)]
        for m in MONTHS:
            r = 1.0 if m == 1 else min(0.95, RET_BASE[st][m - 1] * SRC_RET_MULT[src])
            active = max(1, int(round(n0 * r)))
            b = get_basket(st, m)
            b_mult = 1.18 if b == "B2" else (1.06 if b == "B3" else (0.94 if b == "B4" else 1.0))
            freq = (
                SRC_FREQ_BASE[src] * STAGE_FREQ_MULT[st] * b_mult
                if m > 1
                else (1.08 if src == "S1" else 1.02)
            )
            orders = max(active, int(round(active * freq)))
            _, _, aov, ret_r, _, _, _ = BASKETS[b]
            # Net_Rev 为整数元，保证 GMV - Refund = 整数元，从而 CM1/CM2 精确至分无浮点歧义
            net_rev = float(round(orders * aov * (1.0 - ret_r) * rng.uniform(0.985, 1.015)))
            act_ret = ret_r * rng.uniform(0.92, 1.08)
            refund = r2(net_rev * act_ret / (1.0 - act_ret))
            gmv = r2(net_rev + refund)
            RAW_MONTHLY.append({
                "cid": cid,
                "st": st,
                "src": src,
                "n0": n0,
                "m": m,
                "cal_m": CAL_MONTHS[m],
                "active": active,
                "orders": orders,
                "gmv": gmv,
                "refund": refund,
                "basket": b,
            })

# 校验调整凭证明细汇总是否严格等于 CAC_LEDGER 跨月调整列
adj_check = {}
for v in ADJ_VOUCHERS:
    adj_check[v[1]] = r2(adj_check.get(v[1], 0.0) + v[5])
for (st, src), vals in CAC_LEDGER.items():
    assert r2(adj_check[f"{st}-{src}"]) == r2(vals[4]), f"ADJ mismatch on {st}-{src}"


# ============ 3. 从原始数据全量复算（核心运算引擎） ============
def run_engine(monthly_rows):
    by_cid = {}
    for row in monthly_rows:
        by_cid.setdefault(row["cid"], []).append(row)

    monthly_calc = []
    sub_summary = []

    for st in STAGE_ORDER:
        for src in SRC_ORDER:
            cid = f"{st}-{src}"
            k = (st, src)
            n0 = N0_MAP[k]
            med, coup, ag, fix, cm = CAC_LEDGER[k]
            adj_spend = r2(med + coup + ag + cm)
            adj_cac = r2(adj_spend / n0)
            draft_spend = r2(med + ag + fix)
            draft_cac = r2(draft_spend / n0)

            rows = sorted(by_cid[cid], key=lambda x: x["m"])
            assert len(rows) == 24

            tot_gmv = 0.0
            tot_refund = 0.0
            tot_net_rev = 0.0
            tot_cm1 = 0.0
            tot_fee = 0.0
            tot_ful = 0.0
            tot_cm2 = 0.0
            tot_pv_cm2_unit = 0.0
            tot_orders = 0

            cum_pv = -adj_cac
            cum_nom = -adj_cac
            pv_pb = None
            nom_pb = None
            milestones = {}

            for r in rows:
                m = r["m"]
                b = r["basket"]
                _, _, _, _, cogs_r, fee_r, ful_unit = BASKETS[b]
                net_rev = r2(r["gmv"] - r["refund"])
                cogs = r2(net_rev * cogs_r)
                cm1 = r2(net_rev - cogs)
                fee = r2(net_rev * fee_r)
                ful = r2(r["orders"] * ful_unit)
                cm2 = r2(cm1 - fee - ful)

                ret_rate = r["active"] / n0
                freq_active = r["orders"] / r["active"]
                cm2_per_order = cm2 / r["orders"]
                u_cm2 = cm2 / n0
                df_m = DF[m]
                u_pv_cm2 = u_cm2 * df_m

                tot_gmv = r2(tot_gmv + r["gmv"])
                tot_refund = r2(tot_refund + r["refund"])
                tot_net_rev = r2(tot_net_rev + net_rev)
                tot_cm1 = r2(tot_cm1 + cm1)
                tot_fee = r2(tot_fee + fee)
                tot_ful = r2(tot_ful + ful)
                tot_cm2 = r2(tot_cm2 + cm2)
                tot_pv_cm2_unit += u_pv_cm2
                tot_orders += r["orders"]

                prev_pv = cum_pv
                cum_pv += u_pv_cm2
                if pv_pb is None and cum_pv >= 0:
                    pv_pb = (m - 1) + (-prev_pv) / u_pv_cm2

                prev_nom = cum_nom
                cum_nom += u_cm2
                if nom_pb is None and cum_nom >= 0:
                    nom_pb = (m - 1) + (-prev_nom) / u_cm2

                if m in (1, 3, 6, 9, 12, 15, 18, 24):
                    milestones[m] = dict(
                        ret=ret_rate,
                        basket=b,
                        cm2_ord=r2(cm2_per_order),
                        freq=r2(freq_active),
                        u_cm2=r2(u_cm2),
                    )

                monthly_calc.append(dict(
                    cid=cid, st=st, src=src, n0=n0, m=m, cal_m=r["cal_m"],
                    active=r["active"], ret_pct=round(ret_rate * 100, 2),
                    orders=r["orders"], freq_active=r2(freq_active),
                    basket=b, gmv=r["gmv"], refund=r["refund"], net_rev=net_rev,
                    cogs=cogs, cm1=cm1, fee=fee, ful=ful, cm2=cm2,
                    cm2_per_order=r2(cm2_per_order), u_cm2=round(u_cm2, 4),
                    df=round(df_m, 6), u_pv_cm2=round(u_pv_cm2, 4),
                    cum_pv=r2(cum_pv), cum_nom=r2(cum_nom),
                ))

            nom_clv = r2(tot_cm2 / n0)
            pv_clv = r2(tot_pv_cm2_unit)
            net_clv = r2(pv_clv - adj_cac)
            haircut_cny = r2(nom_clv - pv_clv)
            haircut_pct = round(haircut_cny / nom_clv * 100, 2)

            draft_clv = r2(tot_cm1 / n0)
            nom_cm1_unit = draft_clv
            unit_net_rev = r2(tot_net_rev / n0)
            unit_fee_ful = r2((tot_fee + tot_ful) / n0)

            pv_ratio = r2(pv_clv / adj_cac)
            nom_ratio = r2(nom_clv / adj_cac)
            draft_ratio = r2(draft_clv / draft_cac)

            max_cac_3x = r2(pv_clv / 3.0)
            cac_headroom = r2(max_cac_3x - adj_cac)
            cac_breakeven = pv_clv

            pv_pb_val = r1(pv_pb) if pv_pb is not None else None
            nom_pb_val = r1(nom_pb) if nom_pb is not None else None

            if pv_ratio >= 5.0 and (pv_pb_val is not None and pv_pb_val <= 6.0):
                prio = "P1-核心扩量"
            elif pv_ratio >= 3.5 and (pv_pb_val is not None and pv_pb_val <= 10.0):
                prio = "P2-稳健放量"
            elif pv_ratio >= 3.0:
                prio = "P3-控费观察"
            elif pv_ratio >= 2.0:
                prio = "P4-警戒限投"
            else:
                prio = "P5-红线停投"

            if pv_ratio >= 5.0:
                health = "优秀标杆（≥5.0x）"
            elif pv_ratio >= 3.0:
                health = "健康达标（≥3.0x）"
            elif pv_ratio >= 2.0:
                health = "警戒未达标（2.0x~3.0x）"
            elif pv_ratio >= 1.0:
                health = "红线关停区（1.0x~2.0x）"
            else:
                health = "24M亏损未回本（<1.0x）"

            sub_summary.append(dict(
                cid=cid, k=k, st=st, st_name=STAGES[st][0], src=src, src_name=SOURCES[src][0],
                n0=n0, tot_orders=tot_orders, avg_orders_user=r2(tot_orders / n0),
                tot_gmv=tot_gmv, tot_refund=tot_refund, tot_net_rev=tot_net_rev,
                tot_cm1=tot_cm1, tot_fee=tot_fee, tot_ful=tot_ful, tot_cm2=tot_cm2,
                tot_pv_cm2=r2(tot_pv_cm2_unit * n0),
                unit_net_rev=unit_net_rev, unit_cm1=nom_cm1_unit, unit_fee_ful=unit_fee_ful,
                nom_clv=nom_clv, pv_clv=pv_clv, net_clv=net_clv,
                haircut_cny=haircut_cny, haircut_pct=haircut_pct,
                med_cost=med, coup_cost=coup, ag_cost=ag, fix_exclude=fix, cm_adj=cm,
                adj_spend=adj_spend, adj_cac=adj_cac,
                draft_spend=draft_spend, draft_cac=draft_cac,
                cac_diff=r2(adj_cac - draft_cac),
                cac_diff_pct=round((adj_cac - draft_cac) / draft_cac * 100, 1),
                draft_clv=draft_clv, draft_ratio=draft_ratio,
                nom_ratio=nom_ratio, pv_ratio=pv_ratio,
                pv_pb=pv_pb_val, nom_pb=nom_pb_val,
                pv_pb_str=f"{pv_pb_val:.1f}月" if pv_pb_val is not None else ">24个月（未回本）",
                nom_pb_str=f"{nom_pb_val:.1f}月" if nom_pb_val is not None else ">24个月（未回本）",
                max_cac_3x=max_cac_3x, cac_headroom=cac_headroom, cac_breakeven=cac_breakeven,
                prio=prio, health=health, milestones=milestones,
                draft_misjudge=(
                    "误判达标→实际警戒" if draft_ratio >= 3.0 and pv_ratio < 3.0
                    else ("低估亏损→实际未回本" if draft_ratio >= 1.0 and pv_ratio < 1.0
                          else ("误判安全→实际停投" if draft_ratio >= 2.0 and pv_ratio < 2.0 else "排序/估值虚高"))
                ),
            ))

    return monthly_calc, sub_summary


MONTHLY_CALC, SUBS = run_engine(RAW_MONTHLY)
SUB_MAP = {s["cid"]: s for s in SUBS}


# ============ 4. 聚合（全盘 / 5分龄阶段 / 3获客源） ============
def aggregate_group(rows, group_name):
    n0 = sum(x["n0"] for x in rows)
    adj_spend = r2(sum(x["adj_spend"] for x in rows))
    draft_spend = r2(sum(x["draft_spend"] for x in rows))
    tot_net_rev = r2(sum(x["tot_net_rev"] for x in rows))
    tot_cm1 = r2(sum(x["tot_cm1"] for x in rows))
    tot_cm2 = r2(sum(x["tot_cm2"] for x in rows))
    tot_pv_cm2 = r2(sum(x["pv_clv"] * x["n0"] for x in rows))
    tot_orders = sum(x["tot_orders"] for x in rows)

    adj_cac = r2(adj_spend / n0)
    draft_cac = r2(draft_spend / n0)
    nom_clv = r2(tot_cm2 / n0)
    pv_clv = r2(tot_pv_cm2 / n0)
    net_clv = r2(pv_clv - adj_cac)
    haircut_cny = r2(nom_clv - pv_clv)
    haircut_pct = round(haircut_cny / nom_clv * 100, 2)
    pv_ratio = r2(pv_clv / adj_cac)
    nom_ratio = r2(nom_clv / adj_cac)
    max_cac_3x = r2(pv_clv / 3.0)
    cac_headroom = r2(max_cac_3x - adj_cac)
    return dict(
        group=group_name, n0=n0, tot_orders=tot_orders, avg_orders_user=r2(tot_orders / n0),
        adj_spend=adj_spend, adj_cac=adj_cac, draft_cac=draft_cac,
        tot_net_rev=tot_net_rev, tot_cm1=tot_cm1, tot_cm2=tot_cm2, tot_pv_cm2=tot_pv_cm2,
        nom_clv=nom_clv, pv_clv=pv_clv, net_clv=net_clv,
        haircut_cny=haircut_cny, haircut_pct=haircut_pct,
        pv_ratio=pv_ratio, nom_ratio=nom_ratio,
        max_cac_3x=max_cac_3x, cac_headroom=cac_headroom,
        m12_ret=round(sum(x["milestones"][12]["ret"] * x["n0"] for x in rows) / n0 * 100, 1),
        m24_ret=round(sum(x["milestones"][24]["ret"] * x["n0"] for x in rows) / n0 * 100, 1),
    )


OVERALL = aggregate_group(SUBS, "全盘合计/加权")
BY_STAGE = [aggregate_group([x for x in SUBS if x["st"] == st], f"{st} {STAGES[st][0]}") for st in STAGE_ORDER]
BY_SRC = [aggregate_group([x for x in SUBS if x["src"] == src], f"{src} {SOURCES[src][0]}") for src in SRC_ORDER]

# ============ 5. Q1 预算重配瀑布计算（DCF-08） ============
released_pool = 0.0
q1_rows = []
for s in SUBS:
    k = s["k"]
    base_b = Q1_BASE[k]
    cap_b, cap_note = Q1_CAP[k]
    if s["prio"] == "P5-红线停投":
        after_cut = 0.0
        released_pool += base_b
        action = "停投清零（-100%）"
    elif s["prio"] == "P4-警戒限投":
        cut = r2(base_b * 0.60)
        after_cut = r2(base_b - cut)
        released_pool += cut
        action = f"警戒限投（-60%，余量须控CAC≤¥{s['max_cac_3x']:.2f}）"
    elif s["prio"] == "P3-控费观察":
        after_cut = base_b
        action = f"控费稳量（0%增减，紧盯CAC≤¥{s['max_cac_3x']:.2f}）"
    else:
        after_cut = base_b
        action = "待承接扩量"
    q1_rows.append(dict(
        cid=s["cid"], k=k, st_name=s["st_name"], src_name=s["src_name"],
        prio=s["prio"], pv_ratio=s["pv_ratio"], adj_cac=s["adj_cac"], pv_clv=s["pv_clv"],
        base_b=base_b, cap_b=cap_b, cap_note=cap_note, new_b=after_cut, action=action,
    ))

pool_rem = r2(released_pool)
for qr in sorted([x for x in q1_rows if x["prio"] in ("P1-核心扩量", "P2-稳健放量")], key=lambda x: -x["pv_ratio"]):
    headroom = r2(qr["cap_b"] - qr["new_b"])
    add = min(pool_rem, headroom)
    if add > 0:
        qr["new_b"] = r2(qr["new_b"] + add)
        pool_rem = r2(pool_rem - add)
        hit_cap = "（触及产能上限）" if qr["new_b"] >= qr["cap_b"] else "（承接剩余预算）"
        qr["action"] = f"扩量增投 +¥{add:,.0f}{hit_cap}"
    else:
        qr["action"] = "维持基准（高ROI队列已消化释放池）"

assert pool_rem == 0.0, f"Unallocated pool remains: {pool_rem}"
assert r2(sum(x["base_b"] for x in q1_rows)) == 2400000.0
assert r2(sum(x["new_b"] for x in q1_rows)) == 2400000.0

for qr in q1_rows:
    qr["delta_b"] = r2(qr["new_b"] - qr["base_b"])
    qr["base_users"] = r1(qr["base_b"] / qr["adj_cac"])
    qr["new_users"] = r1(qr["new_b"] / qr["adj_cac"])
    # 按 DCF-08 精确计算：预期24M折现总毛利 = (预算 / Adj_CAC) * 核定PV_CLV
    qr["base_pv_total"] = r2((qr["base_b"] / qr["adj_cac"]) * qr["pv_clv"])
    qr["new_pv_total"] = r2((qr["new_b"] / qr["adj_cac"]) * qr["pv_clv"])
    qr["base_npv"] = r2(qr["base_pv_total"] - qr["base_b"])
    qr["new_npv"] = r2(qr["new_pv_total"] - qr["new_b"])

q1_summary = dict(
    total_budget=2400000.0,
    released_pool=r2(released_pool),
    base_users=r1(sum(x["base_b"] / x["adj_cac"] for x in q1_rows)),
    new_users=r1(sum(x["new_b"] / x["adj_cac"] for x in q1_rows)),
    base_pv=r2(sum(x["base_pv_total"] for x in q1_rows)),
    new_pv=r2(sum(x["new_pv_total"] for x in q1_rows)),
    base_npv=r2(sum(x["base_npv"] for x in q1_rows)),
    new_npv=r2(sum(x["new_npv"] for x in q1_rows)),
)
q1_summary["npv_lift"] = r2(q1_summary["new_npv"] - q1_summary["base_npv"])
q1_summary["npv_lift_pct"] = round(q1_summary["npv_lift"] / q1_summary["base_npv"] * 100, 1)
q1_summary["base_ratio"] = r2(q1_summary["base_pv"] / q1_summary["total_budget"])
q1_summary["new_ratio"] = r2(q1_summary["new_pv"] / q1_summary["total_budget"])

# ============ 6. 通用 XLSX 排版助手 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
SUB_FILL = PatternFill("solid", fgColor="D9E1F2")
WARN_FILL = PatternFill("solid", fgColor="FCE4D6")
GOOD_FILL = PatternFill("solid", fgColor="E2EFDA")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
BOLD_FONT = Font(bold=True, size=10)
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP = Alignment(wrap_text=True, vertical="top")


def add_title(ws, row, text, ncol=10):
    c = ws.cell(row=row, column=1, value=text)
    c.font = TITLE_FONT
    if ncol > 1:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)
    return row + 1


def add_note(ws, row, text, ncol=10):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP
    if ncol > 1:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)
    return row + 1


def put_table(ws, start_row, headers, rows, fmts=None, widths=None, bold_last=False, freeze=True):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    for i, row in enumerate(rows):
        is_last = bold_last and (i == len(rows) - 1)
        for j, val in enumerate(row, 1):
            c = ws.cell(row=start_row + 1 + i, column=j, value=val)
            c.border = THIN
            c.alignment = WRAP
            if is_last:
                c.font = BOLD_FONT
                c.fill = SUB_FILL
            if fmts and j in fmts:
                c.number_format = fmts[j]
    if widths:
        autowidth(ws, widths)
    if freeze:
        ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(rows)


# ============ 7. 生成 5 份原始输入附件 ============

# --- 附件01：分龄队列与品类篮子UE参数 ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = add_title(ws, 1, "附件01 · 棉朵BloomBaby 母婴育儿分龄队列与品类篮子UE参数", 6)
r = add_note(ws, r + 1, f"品牌主体：棉朵BloomBaby；分析基准日：{ASOF}；队列入组批次：{COHORT_ENTRY}（M1=2023-12，M24=2025-11）；币种：纯人民币 CNY。", 6)
r = add_note(ws, r, "本附件定义 5 个育儿分龄队列、3 大获客来源与 6 类消费品类篮子（B1~B6）的单位经济参数（AOV、退货率、COGS费率、平台及支付费率、单均履约物流包材费），用于逐月核算 CM1 与 CM2。", 6)
autowidth(ws, [24, 24, 24, 24, 24, 24])

ws2 = wb.create_sheet("分龄队列与自然毕业定义")
r = add_title(ws2, 1, "五大母婴育儿分龄队列定义（入组批次 2023-12）", 6)
stage_rows = []
for st in STAGE_ORDER:
    n0_st = sum(N0_MAP[(st, src)] for src in SRC_ORDER)
    stage_rows.append([st, STAGES[st][0], STAGES[st][1], n0_st, "72月龄（满6岁入学脱离核心母婴消费）", STAGES[st][2]])
stage_rows.append(["合计", "全分龄队列", "孕16周~6岁", OVERALL["n0"], "仅C5在观察期内大面积触发", "全周期跨品类延续"])
put_table(ws2, 3, ["阶段代码", "育儿阶段", "入组月龄窗", "期初新客数N0", "自然毕业阈值", "24M典型品类演进路径"],
          stage_rows, fmts={4: "#,##0"}, widths=[11, 16, 26, 14, 34, 48], bold_last=True)

ws3 = wb.create_sheet("获客来源与成本归集定义")
r = add_title(ws3, 1, "三大获客来源定义", 5)
src_rows = []
for src in SRC_ORDER:
    n0_src = sum(N0_MAP[(st, src)] for st in STAGE_ORDER)
    src_rows.append([src, SOURCES[src][0], n0_src, SOURCES[src][1], SOURCES[src][2]])
put_table(ws3, 3, ["来源代码", "获客来源", "期初新客数N0", "获客机制与触点", "典型UE特征"],
          src_rows, fmts={3: "#,##0"}, widths=[11, 26, 14, 38, 38])

ws4 = wb.create_sheet("品类篮子UE参数表")
r = add_title(ws4, 1, "六类母婴品类篮子（B1~B6）单位经济参数表（CNY口径）", 9)
r = add_note(ws4, r, "核算公式：净营收 Net_Rev = GMV - 退款退货额；COGS = Net_Rev × COGS费率；CM1 = Net_Rev - COGS；平台及支付费 = Net_Rev × 平台费率；履约费 = 有效订单数 × 单均履约费；CM2 = CM1 - 平台及支付费 - 履约费。", 9)
b_rows = []
for b in BASKET_ORDER:
    bname, skus, aov, retr, cogs_r, fee_r, ful = BASKETS[b]
    est_net = r2(aov * (1 - retr))
    est_cm2 = r2(est_net * (1 - cogs_r - fee_r) - ful)
    b_rows.append([b, bname, skus, aov, retr, cogs_r, fee_r, ful, est_cm2])
put_table(ws4, 4, ["篮子代码", "篮子名称", "代表棉朵BloomBaby SKU", "参考AOV(CNY)", "参考退货率", "COGS占净营收%", "平台及支付费率%", "单均履约物流包材费(CNY/单)", "典型单均CM2参考(CNY)"],
          b_rows, fmts={4: "#,##0.00", 5: "0.0%", 6: "0.0%", 7: "0.0%", 8: "#,##0.00", 9: "#,##0.00"},
          widths=[11, 20, 44, 15, 13, 15, 16, 22, 18])
wb.save(os.path.join(ATT, "附件01_分龄队列与品类篮子UE参数.xlsx"))

# --- 附件02：24个月留存与复购明细（360行） ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = add_title(ws, 1, "附件02 · 15个分龄分渠道子队列 24个月留存与复购明细（M1~M24）", 8)
r = add_note(ws, r + 1, f"统计区间：M1（2023-12首购入组月）至 M24（2025-11），合计 15子队列 × 24月 = 360行，观察截止基准日 {ASOF}。", 8)
r = add_note(ws, r, "字段说明：期初新客数 N0 为固定分母；月活跃留存客户数 Active_Users_m 为当月产生有效下单的去重客户数；当月有效订单数为当月下单总笔数；GMV与退款退货额均以人民币 CNY 计价；主力消费品类篮子（B1~B6）对应附件01参数表。", 8)
autowidth(ws, [22] * 8)

ws2 = wb.create_sheet("分龄分渠道24M月度明细")
r = add_title(ws2, 1, "分龄分渠道 24 个月原始运营流水明细（360行，CNY）", 11)
m_rows = []
for row in RAW_MONTHLY:
    m_rows.append([
        row["cid"], row["st"], STAGES[row["st"]][0], row["src"], SOURCES[row["src"]][0],
        row["n0"], f"M{row['m']}", row["cal_m"], row["active"], row["orders"],
        row["gmv"], row["refund"], row["basket"],
    ])
put_table(ws2, 3, ["子队列ID", "阶段代码", "育儿阶段", "来源代码", "获客来源", "期初新客数N0",
                   "生命周期月序", "日历月", "月活跃留存客户数", "当月有效订单数",
                   "当月GMV_CNY", "当月退款退货额_CNY", "主力品类篮子"],
          m_rows, fmts={6: "#,##0", 9: "#,##0", 10: "#,##0", 11: "#,##0.00", 12: "#,##0.00"},
          widths=[11, 10, 15, 10, 24, 14, 13, 10, 16, 15, 15, 17, 13])
wb.save(os.path.join(ATT, "附件02_24个月留存与复购明细.xlsx"))

# --- 附件03：分渠道分龄获客成本台账 ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = add_title(ws, 1, "附件03 · 棉朵BloomBaby 分渠道分龄获客成本核算台账（2023-12 批次，CNY）", 8)
r = add_note(ws, r + 1, "CAC核定口径（DCF-04）：全可变获客总支出 = 媒体与达人及孕校直接费 + 引流券与裂变奖励补贴 + 代理及平台技术服务费 + 跨月归因与错账调整净额。严格剔除「错摊固定人力与品牌PR费」。", 8)
r = add_note(ws, r, "初稿偏差溯源：增长运营部初稿（附件04）仅取 ERP 中的「媒体费 + 代理费 + 固定人力PR分摊」，遗漏了 CRM 系统的「引流券与裂变奖励补贴」及「跨月归因调整」，导致 S2/S3 CAC 被严重低估。", 8)
autowidth(ws, [22] * 8)

ws2 = wb.create_sheet("分队列获客支出台账")
r = add_title(ws2, 1, "15个子队列获客成本明细台账（CNY）", 9)
cac_rows = []
for st in STAGE_ORDER:
    for src in SRC_ORDER:
        cid = f"{st}-{src}"
        n0 = N0_MAP[(st, src)]
        med, coup, ag, fix, cm = CAC_LEDGER[(st, src)]
        cac_rows.append([cid, STAGES[st][0], SOURCES[src][0], n0, med, coup, ag, fix, cm])
cac_rows.append([
    "合计", "全队列", "全渠道", OVERALL["n0"],
    sum(v[0] for v in CAC_LEDGER.values()),
    sum(v[1] for v in CAC_LEDGER.values()),
    sum(v[2] for v in CAC_LEDGER.values()),
    sum(v[3] for v in CAC_LEDGER.values()),
    sum(v[4] for v in CAC_LEDGER.values()),
])
put_table(ws2, 3, ["子队列ID", "育儿阶段", "获客来源", "期初新客数N0",
                   "媒体与达人及孕校直接费_CNY", "引流券与裂变奖励补贴_CNY",
                   "代理及平台技术服务费_CNY", "错摊固定人力与品牌PR费_CNY(须剔除)", "跨月归因与错账调整净额_CNY"],
          cac_rows, fmts={4: "#,##0", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00"},
          widths=[11, 15, 24, 14, 24, 24, 22, 28, 24], bold_last=True)

ws3 = wb.create_sheet("跨月归因与错账调整明细")
r = add_title(ws3, 1, "跨月归因与错账纠偏调整凭证明细（15笔，与台账调整净额逐一勾稽）", 7)
adj_rows = [list(v) for v in ADJ_VOUCHERS]
adj_rows.append(["合计", "15个子队列", "—", "—", "净调整合计", r2(sum(v[5] for v in ADJ_VOUCHERS)), "严格等于分队列台账跨月调整净额之和"])
put_table(ws3, 3, ["调整单号", "子队列ID", "原入账月份", "归属队列月份", "调整类型", "调整金额_CNY", "凭证与核实说明"],
          adj_rows, fmts={6: "#,##0.00"}, widths=[11, 11, 12, 13, 15, 16, 56], bold_last=True)
wb.save(os.path.join(ATT, "附件03_分渠道分龄获客成本台账.xlsx"))

# --- 附件04：经营初稿与Q1预算基线 ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = add_title(ws, 1, "附件04 · 增长运营部CLV初稿（待核对纠偏）与 2026 Q1 预算基线", 7)
r = add_note(ws, r + 1, "Sheet2 记录增长运营部前期提交的未折现 CLV 初稿：其 CLV 误用 24M 名义商品毛利 CM1（未扣除平台佣金与履约物流包材费，且未按 WACC=10.0% 折现），且初稿 CAC 沿用 ERP 账面错摊口径。", 7)
r = add_note(ws, r, "Sheet3 给出 2026 Q1 母婴拉新计划基准预算（合计 ¥2,400,000.00）及各子队列受线下孕校场地/KOL档期制约的 Q1 渠道产能上限，作为 DCF-08 预算重配的输入约束。", 7)
autowidth(ws, [22] * 7)

ws2 = wb.create_sheet("增长运营部CLV初稿")
r = add_title(ws2, 1, "增长运营部提交 CLV 初稿汇总（未折现CM1口径 + ERP账面CAC，待核对纠偏）", 8)
draft_rows = []
for s in SUBS:
    judge = "达标(≥3.0x)" if s["draft_ratio"] >= 3.0 else ("观察(2.0~3.0x)" if s["draft_ratio"] >= 2.0 else "偏低(<2.0x)")
    draft_rows.append([
        s["cid"], s["st_name"], s["src_name"], s["n0"],
        s["draft_clv"], s["draft_cac"], s["draft_ratio"], judge,
    ])
put_table(ws2, 3, ["子队列ID", "育儿阶段", "获客来源", "期初新客数N0",
                   "初稿24M_CLV(未折现CM1)_CNY", "初稿账面CAC_CNY", "初稿LTV:CAC", "初稿结论"],
          draft_rows, fmts={4: "#,##0", 5: "#,##0.00", 6: "#,##0.00", 7: "0.00\"x\""},
          widths=[11, 15, 24, 14, 24, 17, 14, 18])

ws3 = wb.create_sheet("2026Q1分龄拉新预算与产能上限")
r = add_title(ws3, 1, "2026 Q1 母婴拉新基准预算与渠道产能上限（合计 ¥2,400,000.00）", 6)
q1_input_rows = []
for s in SUBS:
    k = s["k"]
    cap_b, cap_note = Q1_CAP[k]
    q1_input_rows.append([s["cid"], s["st_name"], s["src_name"], Q1_BASE[k], cap_b, cap_note])
q1_input_rows.append(["合计", "全分龄", "全渠道", sum(Q1_BASE.values()), sum(v[0] for v in Q1_CAP.values()), "基准盘子锁定 ¥2,400,000.00 等额重配"])
put_table(ws3, 3, ["子队列ID", "育儿阶段", "获客来源", "Q1基准预算_CNY", "Q1渠道产能上限_CNY", "产能约束说明"],
          q1_input_rows, fmts={4: "#,##0.00", 5: "#,##0.00"}, widths=[11, 15, 24, 18, 20, 44], bold_last=True)
wb.save(os.path.join(ATT, "附件04_经营初稿与Q1预算基线.xlsx"))

# --- 附件05：DCF-CLV分析规则与验收标准 ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = add_title(ws, 1, "附件05 · 母婴分龄队列 24个月 DCF-CLV 分析规则与验收标准", 6)
r = add_note(ws, r + 1, f"时间锚点：{ASOF}；观察窗：2023-12（M1）~ 2025-11（M24）；年化资本成本 WACC = 10.0%；所有金额统一人民币 CNY。", 6)
r = add_note(ws, r, "本附件 DCF-01~DCF-08 为唯一权威计算口径与裁决规则，所有计算阈值、折现公式、成本剔除项、回收期插值及预算重配算法均在此显式锁定。", 6)
autowidth(ws, [22] * 6)

ws2 = wb.create_sheet("计算规则DCF-01~08")
r = add_title(ws2, 1, "DCF-CLV 单位经济分析规则字典（DCF-01 ~ DCF-08）", 4)
RULES = [
    ["DCF-01", "分龄队列边界与观察窗",
     "追踪棉朵BloomBaby国内全渠道2023-12入组批次共14,800名新客（5育儿阶段C1~C5 × 3获客源S1~S3 = 15子队列），截至2025-11-28完整观察24个月（M1=2023-12 至 M24=2025-11）。以期初建档新客数N0为固定分母，月活跃留存率 r_m = Active_Users_m / N0，活跃客月复购频次 = Valid_Orders_m / Active_Users_m。显式监控C1产后M4激活爬坡与C5满72月龄（6岁）自然毕业悬崖流失。",
     "全15子队列×24月"],
    ["DCF-02", "单位经济CM1/CM2核算口径",
     "严禁使用GMV或商品毛利CM1直接充当CLV。逐月按附件02联合附件01篮子参数计算：净营收 Net_Rev_m = GMV_m - 退款退货额_m；COGS_m = Net_Rev_m × COGS费率；商品毛利 CM1_m = Net_Rev_m - COGS_m；平台及支付费 Fee_m = Net_Rev_m × 平台费率；履约费 Ful_m = 有效订单数 × 单均履约费；贡献毛利 CM2_m = CM1_m - Fee_m - Ful_m。单客当月CM2贡献 = CM2_m / N0 = 留存率 × 复购频次 × 单均CM2。",
     "逐月明细与汇总"],
    ["DCF-03", "WACC折现与名义/折现双口径CLV",
     "年化资本成本 WACC = 10.0%。采用期末月末现金流折现口径：月折现因子 DF_m = 1 / (1 + 0.10)^(m/12)，m ∈ {1,2,...,24}；期初t=0获客成本不折现（DF_0=1.0）。名义24M CLV = Σ(CM2_m / N0)；折现24M PV-CLV = Σ((CM2_m / N0) × DF_m)；折现削减额 = 名义CLV - PV-CLV；折现削减幅度% = 削减额 / 名义CLV。中间保留全精度，最终单客指标四舍五入至分（0.01 CNY）。",
     "CLV双口径对比"],
    ["DCF-04", "CAC全可变成本核定与跨月纠偏",
     "核定变动获客总支出 Adj_Spend = 媒体与达人及孕校直接费 + 引流券与裂变奖励补贴 + 代理及平台技术服务费 + 跨月归因与错账调整净额（附件03 15笔调整凭证明细）。必须剔除「错摊固定人力与品牌PR费」（属固定OpEx）。核定 Adj_CAC = Adj_Spend / N0。",
     "CAC核算与核对"],
    ["DCF-05", "Net-CLV、LTV:CAC与线性插值回收期",
     "折现净现值 Net-CLV = PV-CLV - Adj_CAC；折现比率 PV-LTV:CAC = PV-CLV / Adj_CAC；名义比率 = 名义CLV / Adj_CAC（四舍五入保留2位小数）。精确回收期（保留0.1月）：令 CF_0 = -Adj_CAC，CF_m = CF_{m-1} + PV_CM2_m；若存在最小 m∈[1,24] 使 CF_m ≥ 0，则回收期 = (m - 1) + (-CF_{m-1}) / PV_CM2_m；若 CF_24 < 0 则记为「>24个月（未回本）」。名义回收期同理用未折现 CM2_m/N0 插值。",
     "LTV:CAC与回收期"],
    ["DCF-06", "红线判定与最大可承受CAC上限",
     "健康标杆：PV-LTV:CAC ≥ 5.00；健康达标：PV-LTV:CAC ≥ 3.00 且 PV回收期 ≤ 12.0月；警戒未达标：2.00 ≤ PV-LTV:CAC < 3.00；红线停投：< 2.00（其中 < 1.00 为24M亏损未回本）。保障 PV-LTV:CAC ≥ 3.00 对应的最大可承受 CAC 上限阈值 CAC_Max_3x = PV-CLV / 3.0；CAC 安全边际 = CAC_Max_3x - Adj_CAC（负值即超支缺口）。",
     "风控红线与CAC上限"],
    ["DCF-07", "初稿口径冲突识别与差异桥拆解",
     "将附件04增长运营部初稿拆解为四层纠偏桥：①CM1扣减平台费与履约费转CM2；②名义CM2按WACC 10%折现转PV-CLV；③CAC加回漏计引流券补贴、剔除错摊固定人力PR费并计入跨月归因调整得 Adj_CAC；④重新判定达标/警戒/停投状态，识别初稿误判为达标/安全的失真队列。",
     "口径核对与纠偏"],
    ["DCF-08", "5级获客优先级与Q1预算瀑布重配",
     "优先级判定：P1-核心扩量（PV-LTV:CAC ≥ 5.0 且 PV回收期 ≤ 6.0月）；P2-稳健放量（3.5 ≤ PV-LTV:CAC < 5.0 且 PV回收期 ≤ 10.0月，或 ≥5.0但>6月）；P3-控费观察（3.0 ≤ PV-LTV:CAC < 3.5）；P4-警戒限投（2.0 ≤ PV-LTV:CAC < 3.0）；P5-红线停投（PV-LTV:CAC < 2.0）。Q1 ¥240万预算重配算法：P5预算清零释放100%，P4削减60%释放，P3保持不变；释放预算池按 PV-LTV:CAC 从高到低依次注入 P1、P2 队列直至各自 Q1 产能上限（附件04）。预期24M折现总毛利 = (预算/Adj_CAC) × 核定PV-CLV，净现值 NPV = 预期折现总毛利 - 预算。",
     "预算重配与动作"],
]
put_table(ws2, 3, ["规则编号", "规则名称", "完整计算口径与判定阈值", "适用范围"], RULES, widths=[11, 24, 96, 18])

ws3 = wb.create_sheet("月度折现因子参考表")
r = add_title(ws3, 1, "WACC = 10.0% 月度折现因子表（DF_m = 1 / (1 + 0.10)^(m/12)）", 4)
df_rows = [[f"M{m}", CAL_MONTHS[m], m / 12.0, round(DF[m], 6)] for m in MONTHS]
put_table(ws3, 3, ["生命周期月序", "日历月", "折现年数(m/12)", "月度折现因子DF_m"],
          df_rows, fmts={3: "0.0000", 4: "0.000000"}, widths=[14, 12, 16, 20])

ws4 = wb.create_sheet("任务单与验收标准")
r = add_title(ws4, 1, "分析任务单与验收标准（AC-01 ~ AC-08）", 3)
ACC = [
    ["AC-01", "原始明细可复算", "交付物360行月度DCF底稿与附件02+附件01参数逐行核对一致，CM1/CM2公式无跳步"],
    ["AC-02", "双口径CLV与折现准确", "名义CLV与PV-CLV严格按DF_m=1/(1.10)^(m/12)计算，明确呈现折现削减额与削减幅度%"],
    ["AC-03", "留存与跨品类跃升清晰", "完整量化C1产后爬坡、B2→B3→B4单均CM2跃升及C5 3-6岁M10~M24毕业断崖现象"],
    ["AC-04", "CAC口径核对完整", "15队列Adj_CAC加回引流券补贴、剔除固定人力PR费并与15笔跨月调整凭证明细严格勾稽"],
    ["AC-05", "初稿差异桥闭环", "量化对比增长部初稿与核定PV-LTV:CAC偏差，逐一标出初稿误判为达标/安全的失真队列"],
    ["AC-06", "回收期与红线判定准确", "线性插值精确至0.1月，准确识别<3.0红线与<2.0停投队列及24M未回本亏损队列（>24个月）"],
    ["AC-07", "CAC上限与安全边际", "准确给出各队列保障PV-LTV:CAC≥3.0的最大可承受CAC阈值及超支缺口"],
    ["AC-08", "预算重配可审计", "严格按DCF-08瀑布规则重配2026 Q1 ¥240万预算且不超产能上限，给出净现值NPV提升"],
]
put_table(ws4, 3, ["验收编号", "验收项", "验收标准"], ACC, widths=[10, 24, 86])
wb.save(os.path.join(ATT, "附件05_DCF-CLV分析规则与验收标准.xlsx"))
print("attachments written:", sorted(os.listdir(ATT)))

# ============ 8. 生成交付物（7个 Sheet 完整可审计台账） ============
wb = openpyxl.Workbook()

# Sheet 1: 总览与核心结论
ws = wb.active
ws.title = "总览与核心结论"
r = add_title(ws, 1, f"棉朵BloomBaby · 母婴分龄队列 24个月 DCF-CLV 分析报告（基准日 {ASOF}，CNY）", 4)
r = add_note(ws, r + 1, "全部数字由附件01~04原始明细按附件05规则 DCF-01~DCF-08 独立复算生成；WACC=10.0%（月折现因子 1/(1+0.10)^(m/12)），全口径纯人民币 CNY。", 4)

prio_counts = {p: sum(1 for x in SUBS if x["prio"] == p) for p in
               ["P1-核心扩量", "P2-稳健放量", "P3-控费观察", "P4-警戒限投", "P5-红线停投"]}
best_sub = max(SUBS, key=lambda x: x["pv_ratio"])
worst_sub = min(SUBS, key=lambda x: x["pv_ratio"])
c1_s1 = SUB_MAP["C1-S1"]
c2_s1 = SUB_MAP["C2-S1"]
c5_s3 = SUB_MAP["C5-S3"]

kpi_rows = [
    ["观察批次与样本规模", f"{OVERALL['n0']:,} 名新客（15子队列 × 24月 = 360期）", "2023-12入组，M1~M24至2025-11", "DCF-01"],
    ["全盘核定总变动获客支出", f"¥{OVERALL['adj_spend']:,.2f}", f"加权核定 Adj_CAC = ¥{OVERALL['adj_cac']:.2f}/客（初稿 ¥{OVERALL['draft_cac']:.2f}）", "DCF-04"],
    ["全盘24M名义未折现 CLV", f"¥{OVERALL['nom_clv']:.2f}/客", f"全盘24M名义CM2总额 ¥{OVERALL['tot_cm2']:,.2f}", "DCF-02/03"],
    ["全盘24M折现 PV-CLV (WACC=10%)", f"¥{OVERALL['pv_clv']:.2f}/客", f"折现削减 ¥{OVERALL['haircut_cny']:.2f}/客（-{OVERALL['haircut_pct']:.2f}%）", "DCF-03"],
    ["全盘24M折现净现值 Net-CLV", f"¥{OVERALL['net_clv']:.2f}/客", f"全盘总净现值 ¥{r2(OVERALL['tot_pv_cm2'] - OVERALL['adj_spend']):,.2f}", "DCF-05"],
    ["全盘加权 PV-LTV:CAC", f"{OVERALL['pv_ratio']:.2f}x（名义 {OVERALL['nom_ratio']:.2f}x）", f"最大可承受CAC(3x) = ¥{OVERALL['max_cac_3x']:.2f}/客", "DCF-05/06"],
    ["全盘最高 vs 最低子队列剪刀差", f"{best_sub['cid']} {best_sub['pv_ratio']:.2f}x vs {worst_sub['cid']} {worst_sub['pv_ratio']:.2f}x",
     f"极差 {best_sub['pv_ratio'] - worst_sub['pv_ratio']:.2f}x；C1-S1({c1_s1['pv_ratio']:.2f}x)/C2-S1({c2_s1['pv_ratio']:.2f}x) vs {c5_s3['cid']}({c5_s3['pv_ratio']:.2f}x未回本)", "DCF-05/06"],
    ["红线队列识别（PV-LTV:CAC < 3.0）", "共 6 个子队列不达标（3警戒 + 3停投）",
     "P4警戒(2~3x): C3-S3/C4-S2/C5-S1；P5停投(<2x): C4-S3/C5-S2/C5-S3（其中C5-S3=0.92x>24M未回本）", "DCF-06/08"],
    ["初稿误判队列数", "6 个红线队列全部被初稿高估",
     "初稿误将C3-S3(3.95x)/C4-S2(3.74x)/C5-S1(3.62x)判为≥3.0达标，将C5-S3(1.69x)误判为正回报", "DCF-07"],
    ["2026 Q1 ¥240万预算重配提升", f"NPV 从 ¥{q1_summary['base_npv']:,.2f} → ¥{q1_summary['new_npv']:,.2f}",
     f"释放 ¥{q1_summary['released_pool']:,.2f} 注入P1/P2；NPV净增 +¥{q1_summary['npv_lift']:,.2f}（+{q1_summary['npv_lift_pct']:.1f}%），组合PV-LTV:CAC {q1_summary['base_ratio']:.2f}x→{q1_summary['new_ratio']:.2f}x", "DCF-08"],
]
put_table(ws, 4, ["核心经营指标", "核定结果", "口径/构成与决策洞察", "依据规则"],
          kpi_rows, widths=[28, 34, 62, 13])

# Sheet 2: 15队列DCF-CLV明细评估
ws2 = wb.create_sheet("15队列DCF-CLV明细评估")
r = add_title(ws2, 1, "15个母婴分龄×渠道子队列 24个月 DCF-CLV 全口径评估表（CNY）", 17)
s2_rows = []
for s in SUBS:
    s2_rows.append([
        s["cid"], s["st_name"], s["src_name"], s["n0"], s["adj_cac"],
        s["unit_net_rev"], s["unit_cm1"], s["nom_clv"], s["pv_clv"],
        s["haircut_cny"], s["haircut_pct"] / 100.0, s["net_clv"],
        s["nom_ratio"], s["pv_ratio"], s["nom_pb_str"], s["pv_pb_str"],
        s["max_cac_3x"], s["cac_headroom"], s["prio"], s["health"],
    ])
s2_rows.append([
    "全盘加权", "全分龄", "全渠道", OVERALL["n0"], OVERALL["adj_cac"],
    r2(OVERALL["tot_net_rev"] / OVERALL["n0"]), r2(OVERALL["tot_cm1"] / OVERALL["n0"]),
    OVERALL["nom_clv"], OVERALL["pv_clv"], OVERALL["haircut_cny"], OVERALL["haircut_pct"] / 100.0,
    OVERALL["net_clv"], OVERALL["nom_ratio"], OVERALL["pv_ratio"], "—", "—",
    OVERALL["max_cac_3x"], OVERALL["cac_headroom"], "15队列均值", "3优/3健/3观/3警/3停",
])
put_table(ws2, 3, [
    "子队列ID", "育儿阶段", "获客来源", "期初N0", "核定Adj_CAC",
    "24M人均净营收", "24M人均CM1", "名义CLV(CM2)", "折现PV-CLV",
    "折现削减额", "折现削减%", "Net-CLV(NPV)",
    "名义LTV:CAC", "PV-LTV:CAC", "名义回收期", "PV回收期",
    "CAC上限(3.0x)", "CAC安全边际", "优先级分级", "健康度判定",
], s2_rows, fmts={
    4: "#,##0", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00",
    10: "#,##0.00", 11: "0.00%", 12: "#,##0.00", 13: "0.00\"x\"", 14: "0.00\"x\"",
    17: "#,##0.00", 18: "#,##0.00",
}, widths=[10, 14, 22, 9, 12, 13, 12, 13, 12, 11, 10, 12, 12, 12, 11, 15, 13, 13, 13, 20], bold_last=True)

# Sheet 3: 育儿分龄与渠道汇总对比
ws3 = wb.create_sheet("育儿分龄与渠道汇总对比")
r = add_title(ws3, 1, "分育儿阶段与分获客来源 24M DCF-CLV 汇总对比（CNY）", 14)
ws3.cell(row=3, column=1, value="表A：五大育儿分龄队列加权汇总（揭示早期高爬坡 vs C5学龄前毕业断崖）").font = SECT_FONT
st_rows = []
for g in BY_STAGE:
    st_rows.append([
        g["group"], g["n0"], g["avg_orders_user"], g["m12_ret"] / 100.0, g["m24_ret"] / 100.0,
        g["adj_spend"], g["adj_cac"], g["nom_clv"], g["pv_clv"], g["haircut_pct"] / 100.0,
        g["net_clv"], g["pv_ratio"], g["max_cac_3x"], g["cac_headroom"],
    ])
st_rows.append([
    OVERALL["group"], OVERALL["n0"], OVERALL["avg_orders_user"], OVERALL["m12_ret"] / 100.0, OVERALL["m24_ret"] / 100.0,
    OVERALL["adj_spend"], OVERALL["adj_cac"], OVERALL["nom_clv"], OVERALL["pv_clv"], OVERALL["haircut_pct"] / 100.0,
    OVERALL["net_clv"], OVERALL["pv_ratio"], OVERALL["max_cac_3x"], OVERALL["cac_headroom"],
])
r_end = put_table(ws3, 4, [
    "育儿阶段", "期初N0", "24M人均单数", "M12留存%", "M24留存%",
    "核定总获客支出", "加权Adj_CAC", "名义CLV", "折现PV-CLV", "折现削减%",
    "Net-CLV", "PV-LTV:CAC", "CAC上限(3.0x)", "CAC安全边际",
], st_rows, fmts={
    2: "#,##0", 3: "0.00", 4: "0.0%", 5: "0.0%", 6: "#,##0.00", 7: "#,##0.00",
    8: "#,##0.00", 9: "#,##0.00", 10: "0.00%", 11: "#,##0.00", 12: "0.00\"x\"", 13: "#,##0.00", 14: "#,##0.00",
}, widths=[20, 10, 12, 10, 10, 16, 13, 12, 12, 10, 12, 12, 13, 13], bold_last=True, freeze=False)

rr = r_end + 2
ws3.cell(row=rr, column=1, value="表B：三大获客来源加权汇总（揭示私域裂变高性价比 vs 公域信息流边际失血）").font = SECT_FONT
src_t_rows = []
for g in BY_SRC:
    src_t_rows.append([
        g["group"], g["n0"], g["avg_orders_user"], g["m12_ret"] / 100.0, g["m24_ret"] / 100.0,
        g["adj_spend"], g["adj_cac"], g["nom_clv"], g["pv_clv"], g["haircut_pct"] / 100.0,
        g["net_clv"], g["pv_ratio"], g["max_cac_3x"], g["cac_headroom"],
    ])
src_t_rows.append(st_rows[-1])
put_table(ws3, rr + 1, [
    "获客来源", "期初N0", "24M人均单数", "M12留存%", "M24留存%",
    "核定总获客支出", "加权Adj_CAC", "名义CLV", "折现PV-CLV", "折现削减%",
    "Net-CLV", "PV-LTV:CAC", "CAC上限(3.0x)", "CAC安全边际",
], src_t_rows, fmts={
    2: "#,##0", 3: "0.00", 4: "0.0%", 5: "0.0%", 6: "#,##0.00", 7: "#,##0.00",
    8: "#,##0.00", 9: "#,##0.00", 10: "0.00%", 11: "#,##0.00", 12: "0.00\"x\"", 13: "#,##0.00", 14: "#,##0.00",
}, freeze=False, bold_last=True)

# Sheet 4: 留存复购与跨品类跃升轨迹
ws4 = wb.create_sheet("留存复购与跨品类跃升轨迹")
r = add_title(ws4, 1, "15子队列关键里程碑留存率、主力品类篮子及单均CM2跃升轨迹（M1→M24）", 15)
r = add_note(ws4, r, "观察亮点：① C1孕中晚期 M3→M4 产后留存大幅反弹；② C1/C2/C3 随宝宝成长切入 B3(辅食~¥95/单)→B4(出行大件~¥165/单)实现跨品类毛利跃升；③ C5 3-6岁 M9→M12→M24 触发6岁自然毕业断崖（<1%）。", 15)
traj_rows = []
for s in SUBS:
    ms = s["milestones"]
    traj_rows.append([
        s["cid"], s["st_name"], s["src_name"], s["avg_orders_user"],
        ms[3]["ret"], ms[6]["ret"], ms[9]["ret"], ms[12]["ret"], ms[15]["ret"], ms[18]["ret"], ms[24]["ret"],
        f"{ms[1]['basket']}(¥{ms[1]['cm2_ord']:.1f})",
        f"{ms[6]['basket']}(¥{ms[6]['cm2_ord']:.1f})",
        f"{ms[12]['basket']}(¥{ms[12]['cm2_ord']:.1f})",
        f"{ms[18]['basket']}(¥{ms[18]['cm2_ord']:.1f})",
        f"{ms[24]['basket']}(¥{ms[24]['cm2_ord']:.1f})",
    ])
put_table(ws4, 4, [
    "子队列ID", "育儿阶段", "获客来源", "24M人均单数",
    "M3留存%", "M6留存%", "M9留存%", "M12留存%", "M15留存%", "M18留存%", "M24留存%",
    "M1篮子(单均CM2)", "M6篮子(单均CM2)", "M12篮子(单均CM2)", "M18篮子(单均CM2)", "M24篮子(单均CM2)",
], traj_rows, fmts={
    4: "0.00", 5: "0.0%", 6: "0.0%", 7: "0.0%", 8: "0.0%", 9: "0.0%", 10: "0.0%", 11: "0.0%",
}, widths=[10, 14, 22, 12, 9, 9, 9, 9, 9, 9, 9, 15, 15, 15, 15, 15])

# Sheet 5: CAC核对与初稿口径差异桥
ws5 = wb.create_sheet("CAC核对与初稿口径差异桥")
r = add_title(ws5, 1, "CAC全可变成本核对与增长运营部初稿四步纠偏差异桥（CNY）", 15)
r = add_note(ws5, r, "核对公式：核定Adj_CAC = 初稿账面CAC + 漏计引流券裂变补贴/N0 - 错摊固定人力PR/N0 + 跨月归因调整/N0；核定PV-CLV = 初稿CM1 CLV - 单客平台履约费用 - WACC10%折现削减。", 15)
bridge_rows = []
for s in SUBS:
    n0 = s["n0"]
    bridge_rows.append([
        s["cid"], s["st_name"], s["src_name"],
        s["draft_cac"], r2(s["coup_cost"] / n0), r2(-s["fix_exclude"] / n0), r2(s["cm_adj"] / n0),
        s["adj_cac"], s["cac_diff"],
        s["draft_clv"], r2(-s["unit_fee_ful"]), r2(-s["haircut_cny"]), s["pv_clv"],
        s["draft_ratio"], s["pv_ratio"], s["draft_misjudge"],
    ])
put_table(ws5, 4, [
    "子队列ID", "育儿阶段", "获客来源",
    "初稿账面CAC", "+引流券裂变/客", "-剔除固定人力PR/客", "+跨月调整/客",
    "核定Adj_CAC", "CAC纠偏额",
    "初稿CM1_CLV", "-扣平台履约费/客", "-WACC折现削减/客", "核定PV-CLV",
    "初稿LTV:CAC", "核定PV-LTV:CAC", "误判风险诊断",
], bridge_rows, fmts={
    4: "#,##0.00", 5: "+#,##0.00;-#,##0.00;0.00", 6: "+#,##0.00;-#,##0.00;0.00", 7: "+#,##0.00;-#,##0.00;0.00",
    8: "#,##0.00", 9: "+#,##0.00;-#,##0.00;0.00", 10: "#,##0.00", 11: "+#,##0.00;-#,##0.00;0.00",
    12: "+#,##0.00;-#,##0.00;0.00", 13: "#,##0.00", 14: "0.00\"x\"", 15: "0.00\"x\"",
}, widths=[10, 14, 22, 12, 13, 15, 12, 12, 11, 13, 14, 15, 12, 12, 12, 20])

# Sheet 6: Q1预算重配与调优方案
ws6 = wb.create_sheet("Q1预算重配与调优方案")
r = add_title(ws6, 1, "2026 Q1 ¥240.00万 母婴拉新预算瀑布重配与调优方案（按 DCF-08）", 14)
r = add_note(ws6, r, f"重配机制：P5红线停投清零释放 + P4警戒削减60%释放 = ¥{q1_summary['released_pool']:,.2f}，按 PV-LTV:CAC 由高到低依次注入 P1/P2 至产能上限；总预算维持 ¥2,400,000.00。", 14)
q1_del_rows = []
for qr in q1_rows:
    q1_del_rows.append([
        qr["cid"], qr["st_name"], qr["src_name"], qr["prio"], qr["pv_ratio"], qr["adj_cac"],
        qr["base_b"], qr["cap_b"], qr["new_b"], qr["delta_b"],
        qr["base_users"], qr["new_users"], qr["base_npv"], qr["new_npv"], qr["action"],
    ])
q1_del_rows.append([
    "合计", "全队列", "全渠道", "等额预算重配", q1_summary["new_ratio"], "—",
    q1_summary["total_budget"], "—", q1_summary["total_budget"], 0.0,
    q1_summary["base_users"], q1_summary["new_users"], q1_summary["base_npv"], q1_summary["new_npv"],
    f"NPV净增 +¥{q1_summary['npv_lift']:,.2f} (+{q1_summary['npv_lift_pct']:.1f}%)，组合ROI {q1_summary['base_ratio']:.2f}x→{q1_summary['new_ratio']:.2f}x",
])
put_table(ws6, 4, [
    "子队列ID", "育儿阶段", "获客来源", "优先级", "PV-LTV:CAC", "核定Adj_CAC",
    "Q1基准预算_CNY", "Q1产能上限_CNY", "Q1重配预算_CNY", "预算增减_CNY",
    "基准获客数", "重配获客数", "基准预期24M_NPV", "重配预期24M_NPV", "调优执行动作",
], q1_del_rows, fmts={
    5: "0.00\"x\"", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00",
    10: "+#,##0.00;-#,##0.00;0.00", 11: "#,##0.0", 12: "#,##0.0", 13: "#,##0.00", 14: "#,##0.00",
}, widths=[10, 14, 22, 13, 12, 12, 15, 15, 15, 14, 11, 11, 16, 16, 40], bold_last=True)

# Sheet 7: 360行月度DCF现金流底稿
ws7 = wb.create_sheet("360行月度DCF现金流底稿")
r = add_title(ws7, 1, "15子队列 × 24个月 逐月贡献毛利 CM2 与折现现金流审计底稿（360行，CNY）", 17)
mc_rows = []
for x in MONTHLY_CALC:
    mc_rows.append([
        x["cid"], x["st"], x["src"], x["n0"], f"M{x['m']}", x["cal_m"],
        x["active"], x["ret_pct"] / 100.0, x["orders"], x["freq_active"], x["basket"],
        x["net_rev"], x["cm1"], x["fee"], x["ful"], x["cm2"], x["cm2_per_order"],
        x["u_cm2"], x["df"], x["u_pv_cm2"], x["cum_pv"],
    ])
put_table(ws7, 3, [
    "子队列ID", "阶段", "来源", "期初N0", "月序", "日历月",
    "月活数", "留存率", "有效单数", "活跃复购频次", "篮子",
    "净营收CNY", "CM1_CNY", "平台支付费CNY", "履约物流费CNY", "CM2_CNY", "单均CM2",
    "单客名义CM2", "折现因子DF", "单客折现PV_CM2", "累计净PV现金流/客",
], mc_rows, fmts={
    4: "#,##0", 7: "#,##0", 8: "0.0%", 9: "#,##0", 10: "0.00",
    12: "#,##0.00", 13: "#,##0.00", 14: "#,##0.00", 15: "#,##0.00", 16: "#,##0.00",
    17: "#,##0.00", 18: "0.0000", 19: "0.000000", 20: "0.0000", 21: "#,##0.00",
}, widths=[10, 7, 7, 9, 7, 10, 9, 9, 9, 12, 7, 13, 12, 13, 13, 12, 10, 12, 12, 13, 15])

del_path = os.path.join(DEL, "母婴分龄队列24个月DCF-CLV分析报告.xlsx")
wb.save(del_path)
print("deliverable written:", os.listdir(DEL))

# ============ 9. stats.json 全量落盘 ============
stats = dict(
    scenario=dict(
        brand="棉朵BloomBaby",
        domain="国内母婴全渠道",
        anchor=ASOF,
        cohort_entry=COHORT_ENTRY,
        horizon_months=24,
        wacc=WACC,
        discount_formula="1 / (1 + 0.10)^(m/12)",
        currency="CNY",
        sub_cohorts=len(SUBS),
        monthly_rows=len(MONTHLY_CALC),
    ),
    overall=OVERALL,
    by_stage=BY_STAGE,
    by_source=BY_SRC,
    sub_cohorts=[{k: v for k, v in s.items() if k != "k"} for s in SUBS],
    prio_counts=prio_counts,
    red_line_below_3=[s["cid"] for s in SUBS if s["pv_ratio"] < 3.0],
    shutdown_below_2=[s["cid"] for s in SUBS if s["pv_ratio"] < 2.0],
    unrecovered_24m=[s["cid"] for s in SUBS if s["pv_pb"] is None],
    above_5x=[s["cid"] for s in SUBS if s["pv_ratio"] >= 5.0],
    draft_misjudged_below_3=[s["cid"] for s in SUBS if s["draft_ratio"] >= 3.0 and s["pv_ratio"] < 3.0],
    cac_totals=dict(
        media=r2(sum(s["med_cost"] for s in SUBS)),
        coupon_referral=r2(sum(s["coup_cost"] for s in SUBS)),
        agency=r2(sum(s["ag_cost"] for s in SUBS)),
        fixed_excluded=r2(sum(s["fix_exclude"] for s in SUBS)),
        cross_month_adj=r2(sum(s["cm_adj"] for s in SUBS)),
        adj_spend=OVERALL["adj_spend"],
        draft_spend=r2(sum(s["draft_spend"] for s in SUBS)),
    ),
    q1_reallocation=dict(
        summary=q1_summary,
        rows=[{k: v for k, v in x.items() if k != "k"} for x in q1_rows],
    ),
)
stats_path = os.path.join(TMP, "stats.json")
with open(stats_path, "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
print("stats written:", stats_path)
print("OVERALL:", json.dumps(OVERALL, ensure_ascii=False))
print("Q1:", json.dumps(q1_summary, ensure_ascii=False))
