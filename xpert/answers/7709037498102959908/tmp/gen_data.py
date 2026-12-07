#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037498102959908 · 单位经济性分析工作流 > 计算客户终身价值（P1，meta_hit=true）
品牌：棉朵BloomBaby
场景：国内全渠道获客入口（天猫旗舰店/京东自营旗舰/抖音自播/小红书种草转私域小程序/线下体验店）
      × 首购品类入口（纸尿裤湿巾耗材/喂养洗护进阶/婴儿车安全座椅大件）= 15细分队列
      12个月新客 CLV（2024-11入池队列M1~M12至2025-10，基准日2025-11-25，纯CNY）
      与 2026 Q1 ¥120万（¥1,200,000）拉新预算约束重配测算。
与同 s3 姊妹题及参考包差异化：
  - 参考包 7705057532637138724：海外5渠道12M CLV；
  - T3（7709037514233466665）：母婴育儿分龄队列×3获客源24M折现DCF-CLV；
  - 本题 T2：国内5渠道×3首购品类入口15队列12M无折现CLV、首单耗材微亏vs大件慢回收在M4~M6反超、
    纯媒介CAC/标准CAC/含补贴广义CAC口径核对防双扣、以及2026 Q1 ¥120万受约束预算重配测算。

产出：
  - attachments/ 5份输入xlsx（每份 >= 3000B）
  - deliverables/ 全渠道新客CLV与2026Q1预算重配测算表.xlsx（6表可审计台账）
  - tmp/stats.json（全链路精确复算结果，供 spec.json / TASK.md / docs 引用）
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
from scipy.optimize import linprog
from xlsx_common import style_header, autowidth, wrap_all  # noqa: F401

TID = "7709037498102959908"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)


def r2(x):
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def r1(x):
    return float(Decimal(str(x)).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))


ASOF = "2025-11-25"
COHORT_MONTH = "2024-11"
OBS_MONTHS = [
    "2024-11", "2024-12", "2025-01", "2025-02", "2025-03", "2025-04",
    "2025-05", "2025-06", "2025-07", "2025-08", "2025-09", "2025-10",
]
Q1_TOTAL_BUDGET = 1_200_000

CHANNELS = [
    ("XHS_MP", "小红书种草转私域小程序", 0.015, "KOC种草及企微私域裂变激励", 18, 120_000, 420_000,
     "品牌核心私域高留存引擎：单渠道上限35%(¥420,000)防KOC流量采买边际衰减，下限¥120,000"),
    ("STORE", "线下体验店", 0.010, "门店导购首单拉新变动提成", 25, 100_000, 310_000,
     "体验与社区信任高转化渠道：单渠道上限¥310,000匹配门店物理接待承载力，下限¥100,000"),
    ("JD", "京东自营旗舰", 0.065, "京东站内新客首购券品牌分摊", 15, 100_000, 300_000,
     "高确定性家庭补货货架渠道：单渠道上限25%(¥300,000)，下限¥100,000"),
    ("TM", "天猫旗舰店", 0.055, "天猫新客专享礼金渠道激励", 15, 120_000, 300_000,
     "核心公域货架基本盘：单渠道下限10%(¥120,000)稳固大盘声量，上限25%(¥300,000)"),
    ("DY", "抖音自播", 0.060, "抖音直播间新客转化专项激励", 18, 90_000, 240_000,
     "短视频与店播拉新阵地：单渠道下限7.5%(¥90,000)维持直播间日不落基础流速，上限20%(¥240,000)"),
]
CH_META = {c[0]: c for c in CHANNELS}
CH_NAME = {c[0]: c[1] for c in CHANNELS}
FEE_RATE = {c[0]: c[2] for c in CHANNELS}
CH_INC_DESC = {c[0]: c[3] for c in CHANNELS}
CH_INC_UNIT = {c[0]: c[4] for c in CHANNELS}
CH_BOUNDS = {c[0]: (c[5], c[6]) for c in CHANNELS}

CATS = [
    ("DIAPER", "纸尿裤湿巾耗材", "NB-DB01(日用纸尿裤)、NB-DB02(夜用纸尿裤)、NB-Pull(拉拉裤)、FW-80(湿巾80抽)",
     "BS-300(二类洗护)、CM-50(护臀膏)、BF-250(奶瓶)、FM-02(辅食机)、SW-01(睡袋)、CM-90(护脊床垫)"),
    ("FEED", "喂养洗护进阶", "BF-150/250(防胀气奶瓶)、FM-02(辅食料理机)、SC-250(吸管杯)、BS-300(洗护)、CM-50(护臀膏)",
     "NB-DB01/Pull(纸尿裤周期复购)、PT-03(恒温水壶)、TK-100(早教积木)、SW-60(感统球)"),
    ("GEAR", "婴儿车安全座椅大件", "BB-1000(轻便婴儿车)、BB-1100(双人折叠车)、CS-200(提篮安全座椅)、MB-300(新生儿提篮)",
     "BB-Rain(婴儿车雨罩)、SW-01(防惊跳睡袋)、HT-01(婴儿背带)——耐用品极低频复购"),
]
CAT_NAME = {c[0]: c[1] for c in CATS}

# 15个细分队列原始构造参数（完全自洽可复算，无任何隐藏常量）
# mcac=有效纯媒介CAC(元), icac=渠道拉新变动激励(元) -> 标准CAC = mcac + icac
# fix_note = 固定费用与老客剔除审计说明
RAW_SPECS = {
    ("XHS_MP", "DIAPER"): dict(
        N=1200, Nret=45, mcac=72, icac=18, fix=24000,
        fix_note="剔除小红书品牌老客复购再营销人群包花费¥16,000及年度达人框架固定服务费分摊¥8,000",
        m1_gmv=79.0, m1_cogs=41.0, m1_ful=10.0, m1_sub=35.0,
        r=[1.0, 0.56, 0.50, 0.45, 0.40, 0.36, 0.33, 0.30, 0.28, 0.26, 0.24, 0.22],
        f=[1.0, 1.35, 1.40, 1.42, 1.45, 1.45, 1.42, 1.40, 1.38, 1.35, 1.32, 1.30],
        cr=[0.0, 0.26, 0.34, 0.40, 0.44, 0.46, 0.48, 0.50, 0.50, 0.52, 0.52, 0.52],
        sp=148.0, sc=74.0, sf=11.0, cp=245.0, cc=104.0, cf=12.0,
        base_budget=90_000, unit_cap=270_000,
    ),
    ("XHS_MP", "FEED"): dict(
        N=800, Nret=32, mcac=82, icac=18, fix=18000,
        fix_note="剔除小红书品牌老客二次种草触达花费¥12,000及内容制作团队固定底薪分摊¥6,000",
        m1_gmv=198.0, m1_cogs=102.0, m1_ful=14.0, m1_sub=34.0,
        r=[1.0, 0.43, 0.38, 0.34, 0.31, 0.28, 0.26, 0.24, 0.22, 0.20, 0.19, 0.18],
        f=[1.0, 1.25, 1.28, 1.30, 1.32, 1.30, 1.28, 1.25, 1.25, 1.22, 1.20, 1.20],
        cr=[0.0, 0.30, 0.38, 0.42, 0.45, 0.48, 0.50, 0.50, 0.52, 0.52, 0.52, 0.52],
        sp=168.0, sc=82.0, sf=12.0, cp=235.0, cc=106.0, cf=12.0,
        base_budget=80_000, unit_cap=180_000,
    ),
    ("XHS_MP", "GEAR"): dict(
        N=400, Nret=18, mcac=142, icac=18, fix=15000,
        fix_note="剔除小红书老客增购人群误归因投放¥9,500及大件视觉拍摄固定棚拍费分摊¥5,500",
        m1_gmv=849.0, m1_cogs=518.0, m1_ful=62.0, m1_sub=112.0,
        r=[1.0, 0.14, 0.11, 0.09, 0.08, 0.07, 0.06, 0.055, 0.05, 0.045, 0.04, 0.035],
        f=[1.0, 1.10, 1.12, 1.15, 1.15, 1.12, 1.10, 1.10, 1.10, 1.08, 1.08, 1.05],
        cr=[0.0, 0.78, 0.84, 0.86, 0.88, 0.90, 0.90, 0.90, 0.90, 0.90, 0.90, 0.90],
        sp=145.0, sc=72.0, sf=12.0, cp=240.0, cc=108.0, cf=12.0,
        base_budget=40_000, unit_cap=80_000,
    ),
    ("STORE", "DIAPER"): dict(
        N=900, Nret=36, mcac=75, icac=25, fix=62000,
        fix_note="剔除上海/成都线下体验店固定场地租金分摊¥44,000及门店导购固定底薪分摊¥18,000",
        m1_gmv=85.0, m1_cogs=43.0, m1_ful=8.0, m1_sub=28.0,
        r=[1.0, 0.50, 0.44, 0.39, 0.35, 0.32, 0.29, 0.26, 0.24, 0.22, 0.20, 0.18],
        f=[1.0, 1.30, 1.34, 1.36, 1.38, 1.36, 1.34, 1.32, 1.30, 1.28, 1.25, 1.25],
        cr=[0.0, 0.25, 0.34, 0.40, 0.44, 0.46, 0.48, 0.50, 0.50, 0.52, 0.52, 0.52],
        sp=152.0, sc=76.0, sf=9.0, cp=240.0, cc=104.0, cf=10.0,
        base_budget=70_000, unit_cap=200_000,
    ),
    ("STORE", "FEED"): dict(
        N=700, Nret=28, mcac=85, icac=25, fix=48000,
        fix_note="剔除线下体验店固定租金分摊¥33,000及陈列道具折旧与门店保洁水电¥15,000",
        m1_gmv=210.0, m1_cogs=108.0, m1_ful=11.0, m1_sub=40.0,
        r=[1.0, 0.41, 0.36, 0.32, 0.29, 0.26, 0.24, 0.22, 0.20, 0.18, 0.17, 0.16],
        f=[1.0, 1.24, 1.26, 1.28, 1.28, 1.26, 1.24, 1.22, 1.20, 1.18, 1.18, 1.16],
        cr=[0.0, 0.28, 0.35, 0.40, 0.44, 0.46, 0.48, 0.48, 0.50, 0.50, 0.50, 0.50],
        sp=172.0, sc=82.0, sf=10.0, cp=236.0, cc=104.0, cf=10.0,
        base_budget=66_000, unit_cap=165_000,
    ),
    ("STORE", "GEAR"): dict(
        N=500, Nret=22, mcac=135, icac=25, fix=75000,
        fix_note="剔除线下体验店大件展陈区固定租金分摊¥55,000及门店固定人员管理费¥20,000",
        m1_gmv=899.0, m1_cogs=546.0, m1_ful=48.0, m1_sub=154.0,
        r=[1.0, 0.12, 0.09, 0.075, 0.065, 0.055, 0.048, 0.042, 0.038, 0.034, 0.03, 0.028],
        f=[1.0, 1.08, 1.10, 1.10, 1.12, 1.10, 1.08, 1.08, 1.05, 1.05, 1.05, 1.05],
        cr=[0.0, 0.78, 0.84, 0.86, 0.88, 0.90, 0.90, 0.90, 0.90, 0.90, 0.90, 0.90],
        sp=140.0, sc=70.0, sf=10.0, cp=235.0, cc=106.0, cf=10.0,
        base_budget=64_000, unit_cap=80_000,
    ),
    ("JD", "DIAPER"): dict(
        N=1400, Nret=85, mcac=85, icac=15, fix=38000,
        fix_note="剔除京东老客回头客再营销人群包费用¥26,000及京东自营年框固定推广位费¥12,000",
        m1_gmv=79.0, m1_cogs=41.0, m1_ful=10.0, m1_sub=20.0,
        r=[1.0, 0.52, 0.46, 0.41, 0.37, 0.34, 0.31, 0.28, 0.26, 0.24, 0.22, 0.20],
        f=[1.0, 1.34, 1.38, 1.40, 1.42, 1.40, 1.38, 1.35, 1.32, 1.30, 1.28, 1.26],
        cr=[0.0, 0.22, 0.30, 0.36, 0.40, 0.44, 0.46, 0.48, 0.48, 0.50, 0.50, 0.50],
        sp=154.0, sc=75.0, sf=11.0, cp=242.0, cc=104.0, cf=12.0,
        base_budget=100_000, unit_cap=220_000,
    ),
    ("JD", "FEED"): dict(
        N=1000, Nret=60, mcac=95, icac=15, fix=31000,
        fix_note="剔除京东跨渠道已购老客触达费¥21,000及店铺装修/品牌专区固定月费¥10,000",
        m1_gmv=189.0, m1_cogs=94.0, m1_ful=13.0, m1_sub=30.0,
        r=[1.0, 0.38, 0.33, 0.29, 0.26, 0.23, 0.21, 0.19, 0.17, 0.16, 0.15, 0.14],
        f=[1.0, 1.24, 1.26, 1.28, 1.28, 1.26, 1.24, 1.22, 1.20, 1.18, 1.18, 1.15],
        cr=[0.0, 0.26, 0.32, 0.36, 0.40, 0.44, 0.46, 0.48, 0.48, 0.50, 0.50, 0.50],
        sp=172.0, sc=82.0, sf=12.0, cp=240.0, cc=104.0, cf=12.0,
        base_budget=88_000, unit_cap=140_000,
    ),
    ("JD", "GEAR"): dict(
        N=600, Nret=40, mcac=165, icac=15, fix=29000,
        fix_note="剔除京东老客置换大件误归因广告费¥19,000及品类会场固定资源包¥10,000",
        m1_gmv=829.0, m1_cogs=505.0, m1_ful=62.0, m1_sub=64.0,
        r=[1.0, 0.095, 0.075, 0.06, 0.05, 0.042, 0.036, 0.032, 0.028, 0.025, 0.022, 0.020],
        f=[1.0, 1.06, 1.08, 1.10, 1.10, 1.08, 1.08, 1.05, 1.05, 1.05, 1.05, 1.05],
        cr=[0.0, 0.76, 0.80, 0.84, 0.86, 0.88, 0.88, 0.88, 0.88, 0.88, 0.88, 0.88],
        sp=135.0, sc=68.0, sf=12.0, cp=225.0, cc=105.0, cf=12.0,
        base_budget=72_000, unit_cap=100_000,
    ),
    ("TM", "DIAPER"): dict(
        N=1600, Nret=110, mcac=85, icac=15, fix=46000,
        fix_note="剔除天猫品牌老客复购再营销费用¥32,000及天猫旗舰店品宣开屏固定费¥14,000",
        m1_gmv=75.0, m1_cogs=40.0, m1_ful=10.0, m1_sub=27.0,
        r=[1.0, 0.48, 0.42, 0.37, 0.33, 0.30, 0.27, 0.25, 0.23, 0.21, 0.19, 0.17],
        f=[1.0, 1.32, 1.36, 1.38, 1.40, 1.38, 1.36, 1.34, 1.32, 1.30, 1.28, 1.26],
        cr=[0.0, 0.22, 0.30, 0.36, 0.40, 0.44, 0.46, 0.48, 0.48, 0.50, 0.50, 0.50],
        sp=152.0, sc=74.0, sf=11.0, cp=238.0, cc=104.0, cf=12.0,
        base_budget=100_000, unit_cap=210_000,
    ),
    ("TM", "FEED"): dict(
        N=1100, Nret=75, mcac=100, icac=15, fix=35000,
        fix_note="剔除天猫老客会员营销触达费¥24,000及旗舰店日常运营外包固定服务费¥11,000",
        m1_gmv=185.0, m1_cogs=92.0, m1_ful=13.0, m1_sub=32.0,
        r=[1.0, 0.36, 0.31, 0.27, 0.24, 0.21, 0.19, 0.17, 0.155, 0.14, 0.13, 0.12],
        f=[1.0, 1.22, 1.24, 1.26, 1.26, 1.24, 1.22, 1.20, 1.18, 1.18, 1.16, 1.15],
        cr=[0.0, 0.24, 0.30, 0.35, 0.38, 0.42, 0.44, 0.46, 0.46, 0.48, 0.48, 0.48],
        sp=168.0, sc=82.0, sf=12.0, cp=234.0, cc=104.0, cf=12.0,
        base_budget=115_000, unit_cap=140_000,
    ),
    ("TM", "GEAR"): dict(
        N=700, Nret=52, mcac=165, icac=15, fix=41000,
        fix_note="剔除天猫老客复购误归因大件花费¥27,000及大件品专固定年框费分摊¥14,000",
        m1_gmv=819.0, m1_cogs=492.0, m1_ful=62.0, m1_sub=95.0,
        r=[1.0, 0.08, 0.06, 0.048, 0.04, 0.032, 0.028, 0.024, 0.02, 0.018, 0.015, 0.014],
        f=[1.0, 1.05, 1.06, 1.08, 1.08, 1.06, 1.06, 1.05, 1.05, 1.05, 1.05, 1.05],
        cr=[0.0, 0.72, 0.76, 0.80, 0.82, 0.84, 0.86, 0.86, 0.86, 0.86, 0.86, 0.86],
        sp=130.0, sc=66.0, sf=12.0, cp=215.0, cc=102.0, cf=12.0,
        base_budget=90_000, unit_cap=120_000,
    ),
    ("DY", "DIAPER"): dict(
        N=1500, Nret=135, mcac=72, icac=18, fix=58000,
        fix_note="剔除抖音自播间固定场地设备运维及主播固定底薪分摊¥36,000与老客进播误归因¥22,000",
        m1_gmv=69.0, m1_cogs=39.0, m1_ful=10.0, m1_sub=28.0,
        r=[1.0, 0.44, 0.38, 0.33, 0.29, 0.26, 0.23, 0.21, 0.19, 0.17, 0.155, 0.145],
        f=[1.0, 1.28, 1.30, 1.32, 1.34, 1.32, 1.30, 1.28, 1.26, 1.24, 1.22, 1.20],
        cr=[0.0, 0.20, 0.28, 0.34, 0.38, 0.42, 0.44, 0.46, 0.46, 0.48, 0.48, 0.48],
        sp=148.0, sc=73.0, sf=11.0, cp=232.0, cc=102.0, cf=12.0,
        base_budget=90_000, unit_cap=135_000,
    ),
    ("DY", "FEED"): dict(
        N=900, Nret=78, mcac=87, icac=18, fix=44000,
        fix_note="剔除抖音自播专场固定场地运维费¥28,000及老客复购直播间误归因投流¥16,000",
        m1_gmv=169.0, m1_cogs=90.0, m1_ful=13.0, m1_sub=28.0,
        r=[1.0, 0.29, 0.24, 0.20, 0.175, 0.155, 0.135, 0.12, 0.105, 0.095, 0.085, 0.078],
        f=[1.0, 1.18, 1.20, 1.22, 1.22, 1.20, 1.18, 1.16, 1.15, 1.14, 1.12, 1.12],
        cr=[0.0, 0.22, 0.28, 0.32, 0.36, 0.38, 0.40, 0.42, 0.44, 0.44, 0.46, 0.46],
        sp=158.0, sc=80.0, sf=12.0, cp=220.0, cc=100.0, cf=12.0,
        base_budget=63_000, unit_cap=100_000,
    ),
    ("DY", "GEAR"): dict(
        N=500, Nret=45, mcac=162, icac=18, fix=52000,
        fix_note="剔除抖音大件专场固定布景坑位运维¥34,000及老客误归因千川花费¥18,000",
        m1_gmv=769.0, m1_cogs=475.0, m1_ful=65.0, m1_sub=75.0,
        r=[1.0, 0.06, 0.045, 0.036, 0.03, 0.024, 0.02, 0.018, 0.016, 0.014, 0.012, 0.010],
        f=[1.0, 1.05, 1.05, 1.06, 1.06, 1.05, 1.05, 1.05, 1.05, 1.05, 1.05, 1.05],
        cr=[0.0, 0.70, 0.75, 0.78, 0.80, 0.82, 0.82, 0.82, 0.82, 0.82, 0.82, 0.82],
        sp=125.0, sc=65.0, sf=12.0, cp=200.0, cc=98.0, cf=12.0,
        base_budget=72_000, unit_cap=100_000,
    ),
}

# ============ 1. 生成180行队列月度追踪明细与全量精确指标 ============
COHORT_ORDER = [
    (ch[0], cat[0]) for ch in CHANNELS for cat in CATS
]
MONTHLY_ROWS = []
COHORT_RES = {}

for ch, cat in COHORT_ORDER:
    cid = f"{ch}-{cat}"
    d = RAW_SPECS[(ch, cat)]
    N = d["N"]
    Nret = d["Nret"]
    Nraw = N + Nret
    fee_r = FEE_RATE[ch]

    media_spend = r2(N * d["mcac"])
    inc_spend = r2(N * d["icac"])
    raw_spend = r2(media_spend + d["fix"])
    first_sub_total = r2(N * d["m1_sub"])

    std_cac = r2((media_spend + inc_spend) / N)
    pure_media_cac = r2(media_spend / N)
    inc_cac = r2(inc_spend / N)
    first_sub_u = r2(first_sub_total / N)
    broad_cac = r2(std_cac + first_sub_u)

    cum_cm2_total = 0.0
    m1_cm2_total = 0.0
    m2_12_cm2_total = 0.0
    same_cm2_total = 0.0
    cross_cm2_total = 0.0
    cum_curve = []

    for idx in range(12):
        m_num = idx + 1
        m_label = f"M{m_num}"
        ym = OBS_MONTHS[idx]
        if idx == 0:
            A = N
            O_same = N
            O_cross = 0
            g_s = r2(N * d["m1_gmv"])
            c_s = r2(N * d["m1_cogs"])
            f_s = r2(g_s * fee_r)
            l_s = r2(N * d["m1_ful"])
            b_s = first_sub_total
            g_c = c_c = f_c = l_c = b_c = 0.0
        else:
            A = round(N * d["r"][idx])
            O_tot = round(A * d["f"][idx])
            O_cross = round(O_tot * d["cr"][idx])
            O_same = O_tot - O_cross
            g_s = r2(O_same * d["sp"])
            c_s = r2(O_same * d["sc"])
            f_s = r2(g_s * fee_r)
            l_s = r2(O_same * d["sf"])
            b_s = r2(O_same * 6.0)
            g_c = r2(O_cross * d["cp"])
            c_c = r2(O_cross * d["cc"])
            f_c = r2(g_c * fee_r)
            l_c = r2(O_cross * d["cf"])
            b_c = r2(O_cross * 8.0)

        cm2_s = r2(g_s - c_s - f_s - l_s - b_s)
        cm2_c = r2(g_c - c_c - f_c - l_c - b_c)
        cm2_tot = r2(cm2_s + cm2_c)

        MONTHLY_ROWS.append(dict(
            cid=cid, ch=ch, ch_name=CH_NAME[ch], cat=cat, cat_name=CAT_NAME[cat],
            m_num=m_num, m_label=m_label, ym=ym, N=N, A=A,
            O_same=O_same, O_cross=O_cross, O_tot=O_same + O_cross,
            g_s=g_s, g_c=g_c, c_s=c_s, c_c=c_c, f_s=f_s, f_c=f_c,
            l_s=l_s, l_c=l_c, b_s=b_s, b_c=b_c,
            cm2_s=cm2_s, cm2_c=cm2_c, cm2_tot=cm2_tot,
            ret_rate=A / N, freq=(O_same + O_cross) / A if A else 0.0,
        ))

        if idx == 0:
            m1_cm2_total = cm2_tot
        else:
            m2_12_cm2_total = r2(m2_12_cm2_total + cm2_tot)
        same_cm2_total = r2(same_cm2_total + cm2_s)
        cross_cm2_total = r2(cross_cm2_total + cm2_c)
        cum_cm2_total = r2(cum_cm2_total + cm2_tot)
        cum_curve.append(cum_cm2_total / N)

    clv_12m_exact = cum_cm2_total / N
    m1_cm2_u = m1_cm2_total / N
    m2_12_cm2_u = m2_12_cm2_total / N
    cross_cm2_u = cross_cm2_total / N
    same_cm2_u = same_cm2_total / N
    cross_share = cross_cm2_u / clv_12m_exact

    ltv_cac = clv_12m_exact / std_cac
    margin_roi = (clv_12m_exact - std_cac) / std_cac

    # 口径核对：双扣偏差（若误将首单补贴既计入M1净额扣减又计入CAC分母）
    double_count_ratio = clv_12m_exact / broad_cac
    double_count_distort = double_count_ratio - ltv_cac  # 负值=虚低幅度
    # 同口径加回校验（分子加回首单补贴 vs 分母含首单补贴广义CAC）
    unsub_clv = clv_12m_exact + first_sub_u
    unsub_ratio = unsub_clv / broad_cac

    # 回本周期(月)：线性插值至0.1月
    payback = None
    if cum_curve[0] >= std_cac:
        payback = std_cac / cum_curve[0]
    else:
        for i in range(1, 12):
            if cum_curve[i - 1] < std_cac <= cum_curve[i]:
                payback = i + (std_cac - cum_curve[i - 1]) / (cum_curve[i] - cum_curve[i - 1])
                break

    if ltv_cac >= 3.0:
        tier = "绿灯·优（扩投）"
        action = "扩投"
    elif ltv_cac >= 2.0:
        tier = "黄灯·观望（控量提效）"
        action = "观望"
    elif ltv_cac >= 1.0:
        tier = "红灯·停投限投"
        action = "停投限投"
    else:
        tier = "红灯·停投限投（强制关停）"
        action = "强制关停"

    # 红灯区预算约束按DOM-07：LTV:CAC<1.0 上限=0；1.0<=LTV:CAC<2.0 限投上限=30,000
    eff_cap = d["unit_cap"]
    if ltv_cac < 1.0:
        eff_cap = 0
    elif ltv_cac < 2.0:
        eff_cap = min(eff_cap, 30_000)

    COHORT_RES[cid] = dict(
        cid=cid, ch=ch, ch_name=CH_NAME[ch], cat=cat, cat_name=CAT_NAME[cat],
        Nraw=Nraw, Nret=Nret, N=N,
        raw_spend=raw_spend, fix_spend=d["fix"], fix_note=d["fix_note"],
        media_spend=media_spend, inc_spend=inc_spend, first_sub_total=first_sub_total,
        pure_media_cac=pure_media_cac, inc_cac=inc_cac, std_cac=std_cac,
        first_sub_u=first_sub_u, broad_cac=broad_cac,
        m1_cm2_total=m1_cm2_total, m2_12_cm2_total=m2_12_cm2_total,
        same_cm2_total=same_cm2_total, cross_cm2_total=cross_cm2_total,
        cum_cm2_total=cum_cm2_total,
        m1_cm2_u=r2(m1_cm2_u), m2_12_cm2_u=r2(m2_12_cm2_u),
        same_cm2_u=r2(same_cm2_u), cross_cm2_u=r2(cross_cm2_u),
        cross_share=cross_share,
        clv_12m=r2(clv_12m_exact), clv_12m_exact=clv_12m_exact,
        ltv_cac=ltv_cac, margin_roi=margin_roi,
        double_count_ratio=double_count_ratio, double_count_distort=double_count_distort,
        unsub_clv=r2(unsub_clv), unsub_ratio=unsub_ratio,
        payback=r1(payback) if payback is not None else None,
        payback_str=f"{r1(payback):.1f}月" if payback is not None else ">12月（未回本）",
        tier=tier, action=action,
        m1_aov=d["m1_gmv"],
        m2_ret=d["r"][1], m6_ret=d["r"][5], m12_ret=d["r"][11],
        cum_curve=[r2(v) for v in cum_curve],
        cum_curve_exact=cum_curve,
        base_budget=d["base_budget"], unit_cap=eff_cap,
    )

# 排名（按12M LTV:CAC降序）
ranked = sorted(COHORT_RES.values(), key=lambda x: -x["ltv_cac"])
for rk, x in enumerate(ranked, 1):
    x["rank"] = rk

# ============ 2. 渠道汇总、入口汇总与反超月份 ============
CH_AGG = {}
for ch, ch_n, *_ in CHANNELS:
    rows = [COHORT_RES[f"{ch}-{cat[0]}"] for cat in CATS]
    N_sum = sum(r["N"] for r in rows)
    Nraw_sum = sum(r["Nraw"] for r in rows)
    Nret_sum = sum(r["Nret"] for r in rows)
    raw_sp = sum(r["raw_spend"] for r in rows)
    fix_sp = sum(r["fix_spend"] for r in rows)
    med_sp = sum(r["media_spend"] for r in rows)
    inc_sp = sum(r["inc_spend"] for r in rows)
    sub_sp = sum(r["first_sub_total"] for r in rows)
    cm2_tot = sum(r["cum_cm2_total"] for r in rows)
    m1_tot = sum(r["m1_cm2_total"] for r in rows)
    m2_12_tot = sum(r["m2_12_cm2_total"] for r in rows)
    cross_tot = sum(r["cross_cm2_total"] for r in rows)
    w_cac = (med_sp + inc_sp) / N_sum
    w_clv = cm2_tot / N_sum
    w_ratio = w_clv / w_cac
    # DIAPER vs GEAR crossover month within channel
    dc = COHORT_RES[f"{ch}-DIAPER"]["cum_curve_exact"]
    gc = COHORT_RES[f"{ch}-GEAR"]["cum_curve_exact"]
    xm = next((m + 1 for m in range(12) if dc[m] > gc[m]), None)
    CH_AGG[ch] = dict(
        ch=ch, ch_name=ch_n, N=N_sum, Nraw=Nraw_sum, Nret=Nret_sum,
        raw_spend=r2(raw_sp), fix_spend=r2(fix_sp), media_spend=r2(med_sp),
        inc_spend=r2(inc_sp), first_sub_total=r2(sub_sp),
        std_acq_cost=r2(med_sp + inc_sp),
        w_pure_cac=r2(med_sp / N_sum), w_cac=r2(w_cac),
        w_m1_cm2=r2(m1_tot / N_sum), w_m2_12_cm2=r2(m2_12_tot / N_sum),
        w_cross_cm2=r2(cross_tot / N_sum), w_cross_share=cross_tot / cm2_tot,
        w_clv=r2(w_clv), cm2_tot=r2(cm2_tot),
        w_ltv_cac=w_ratio, crossover_m=xm,
    )

for rk, ch_obj in enumerate(sorted(CH_AGG.values(), key=lambda x: -x["w_ltv_cac"]), 1):
    ch_obj["rank"] = rk

CAT_AGG = {}
for cat, cat_n, *_ in CATS:
    rows = [COHORT_RES[f"{ch[0]}-{cat}"] for ch in CHANNELS]
    N_sum = sum(r["N"] for r in rows)
    med_sp = sum(r["media_spend"] for r in rows)
    inc_sp = sum(r["inc_spend"] for r in rows)
    cm2_tot = sum(r["cum_cm2_total"] for r in rows)
    m1_tot = sum(r["m1_cm2_total"] for r in rows)
    m2_12_tot = sum(r["m2_12_cm2_total"] for r in rows)
    cross_tot = sum(r["cross_cm2_total"] for r in rows)
    w_cac = (med_sp + inc_sp) / N_sum
    w_clv = cm2_tot / N_sum
    # Aggregate cumulative curve per month
    agg_curve = []
    for idx in range(12):
        agg_curve.append(sum(r["cum_curve_exact"][idx] * r["N"] for r in rows) / N_sum)
    cat_pb = None
    if agg_curve[0] >= w_cac:
        cat_pb = w_cac / agg_curve[0]
    else:
        for idx in range(1, 12):
            if agg_curve[idx - 1] < w_cac <= agg_curve[idx]:
                cat_pb = idx + (w_cac - agg_curve[idx - 1]) / (agg_curve[idx] - agg_curve[idx - 1])
                break
    CAT_AGG[cat] = dict(
        cat=cat, cat_name=cat_n, N=N_sum,
        std_acq_cost=r2(med_sp + inc_sp), w_cac=r2(w_cac),
        w_m1_cm2=r2(m1_tot / N_sum), w_m2_12_cm2=r2(m2_12_tot / N_sum),
        w_cross_cm2=r2(cross_tot / N_sum), w_cross_share=cross_tot / cm2_tot,
        w_clv=r2(w_clv), cm2_tot=r2(cm2_tot), w_ltv_cac=w_clv / w_cac,
        payback=r1(cat_pb) if cat_pb is not None else None,
        payback_str=f"{r1(cat_pb):.1f}月" if cat_pb is not None else ">12月（未回本）",
        cum_curve=[r2(v) for v in agg_curve],
        cum_curve_exact=agg_curve,
    )

# Aggregate DIAPER vs GEAR crossover month
agg_xm = next(
    (m + 1 for m in range(12)
     if CAT_AGG["DIAPER"]["cum_curve_exact"][m] > CAT_AGG["GEAR"]["cum_curve_exact"][m]),
    None
)

# 全盘汇总
ALL_N = sum(x["N"] for x in COHORT_RES.values())
ALL_NRAW = sum(x["Nraw"] for x in COHORT_RES.values())
ALL_NRET = sum(x["Nret"] for x in COHORT_RES.values())
ALL_RAW_SPEND = r2(sum(x["raw_spend"] for x in COHORT_RES.values()))
ALL_FIX_SPEND = r2(sum(x["fix_spend"] for x in COHORT_RES.values()))
ALL_MEDIA_SPEND = r2(sum(x["media_spend"] for x in COHORT_RES.values()))
ALL_INC_SPEND = r2(sum(x["inc_spend"] for x in COHORT_RES.values()))
ALL_SUB_TOTAL = r2(sum(x["first_sub_total"] for x in COHORT_RES.values()))
ALL_STD_ACQ = r2(ALL_MEDIA_SPEND + ALL_INC_SPEND)
ALL_CM2_TOTAL = r2(sum(x["cum_cm2_total"] for x in COHORT_RES.values()))
ALL_CROSS_TOTAL = r2(sum(x["cross_cm2_total"] for x in COHORT_RES.values()))
ALL_WCAC = ALL_STD_ACQ / ALL_N
ALL_WCLV = ALL_CM2_TOTAL / ALL_N
ALL_WLTV_CAC = ALL_WCLV / ALL_WCAC

# ============ 3. 2026 Q1 ¥120万预算重配 LP 优化 & 贪心核验 ============
cids_list = [f"{ch[0]}-{cat[0]}" for ch in CHANNELS for cat in CATS]
c_vec = [-COHORT_RES[cid]["ltv_cac"] for cid in cids_list]
A_eq = [[1] * len(cids_list)]
b_eq = [Q1_TOTAL_BUDGET]
A_ub, b_ub = [], []
for ch, (mn, mx) in CH_BOUNDS.items():
    A_ub.append([1 if COHORT_RES[cid]["ch"] == ch else 0 for cid in cids_list])
    b_ub.append(mx)
    A_ub.append([-1 if COHORT_RES[cid]["ch"] == ch else 0 for cid in cids_list])
    b_ub.append(-mn)
bounds = [(0, COHORT_RES[cid]["unit_cap"]) for cid in cids_list]
lp_res = linprog(c_vec, A_ub=A_ub, b_ub=b_ub, A_eq=A_eq, b_eq=b_eq, bounds=bounds, method="highs")
assert lp_res.success, f"LP failed: {lp_res.message}"

# 同时做阶梯贪心（先满足单渠道下限，再按LTV:CAC降序填充至单元上限/渠道上限），核验唯一性
greedy = {cid: 0 for cid in cids_list}
ch_used = {ch[0]: 0 for ch in CHANNELS}
for ch, *_ in CHANNELS:
    mn, _ = CH_BOUNDS[ch]
    best_cid = max([cid for cid in cids_list if COHORT_RES[cid]["ch"] == ch],
                   key=lambda k: COHORT_RES[k]["ltv_cac"])
    greedy[best_cid] = mn
    ch_used[ch] += mn

rem = Q1_TOTAL_BUDGET - sum(greedy.values())
for x in ranked:
    cid = x["cid"]
    ch = x["ch"]
    room_u = COHORT_RES[cid]["unit_cap"] - greedy[cid]
    room_ch = CH_BOUNDS[ch][1] - ch_used[ch]
    add = max(0, min(rem, room_u, room_ch))
    greedy[cid] += add
    ch_used[ch] += add
    rem -= add
assert rem == 0

for cid, lp_val in zip(cids_list, lp_res.x):
    assert abs(round(lp_val) - greedy[cid]) < 1e-4, f"LP vs Greedy mismatch on {cid}: {lp_val} vs {greedy[cid]}"

BUDGET_ROWS = []
base_buyers_tot = 0
opt_buyers_tot = 0
base_cm2_tot = 0.0
opt_cm2_tot = 0.0
for cid in cids_list:
    r = COHORT_RES[cid]
    b_bud = r["base_budget"]
    o_bud = greedy[cid]
    assert b_bud % int(r["std_cac"]) == 0
    assert o_bud % int(r["std_cac"]) == 0
    b_buy = int(b_bud // r["std_cac"])
    o_buy = int(o_bud // r["std_cac"])
    b_cm2 = r2(b_buy * r["clv_12m_exact"])
    o_cm2 = r2(o_buy * r["clv_12m_exact"])
    r["opt_budget"] = o_bud
    r["base_buyers"] = b_buy
    r["opt_buyers"] = o_buy
    r["base_cm2"] = b_cm2
    r["opt_cm2"] = o_cm2
    base_buyers_tot += b_buy
    opt_buyers_tot += o_buy
    base_cm2_tot = r2(base_cm2_tot + b_cm2)
    opt_cm2_tot = r2(opt_cm2_tot + o_cm2)
    BUDGET_ROWS.append(r)

assert sum(r["base_budget"] for r in BUDGET_ROWS) == Q1_TOTAL_BUDGET
assert sum(r["opt_budget"] for r in BUDGET_ROWS) == Q1_TOTAL_BUDGET

base_wcac = r2(Q1_TOTAL_BUDGET / base_buyers_tot)
opt_wcac = r2(Q1_TOTAL_BUDGET / opt_buyers_tot)
base_ratio = base_cm2_tot / Q1_TOTAL_BUDGET
opt_ratio = opt_cm2_tot / Q1_TOTAL_BUDGET
cm2_delta = r2(opt_cm2_tot - base_cm2_tot)
base_net_profit = r2(base_cm2_tot - Q1_TOTAL_BUDGET)
opt_net_profit = r2(opt_cm2_tot - Q1_TOTAL_BUDGET)

# 红/黄/绿计数与预算占比
green_n = sum(1 for x in COHORT_RES.values() if x["ltv_cac"] >= 3.0)
yellow_n = sum(1 for x in COHORT_RES.values() if 2.0 <= x["ltv_cac"] < 3.0)
red_n = sum(1 for x in COHORT_RES.values() if x["ltv_cac"] < 2.0)
unrec_n = sum(1 for x in COHORT_RES.values() if x["payback"] is None)

base_red_bud = sum(x["base_budget"] for x in COHORT_RES.values() if x["ltv_cac"] < 2.0)
opt_red_bud = sum(x["opt_budget"] for x in COHORT_RES.values() if x["ltv_cac"] < 2.0)
base_green_bud = sum(x["base_budget"] for x in COHORT_RES.values() if x["ltv_cac"] >= 3.0)
opt_green_bud = sum(x["opt_budget"] for x in COHORT_RES.values() if x["ltv_cac"] >= 3.0)
base_gear_bud = sum(x["base_budget"] for x in COHORT_RES.values() if x["cat"] == "GEAR")
opt_gear_bud = sum(x["opt_budget"] for x in COHORT_RES.values() if x["cat"] == "GEAR")

# ============ 4. xlsx 样式与写入助手 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
SUB_FILL = PatternFill("solid", fgColor="EEF4FB")
GREEN_FILL = PatternFill("solid", fgColor="E2EFDA")
YELLOW_FILL = PatternFill("solid", fgColor="FFF2CC")
RED_FILL = PatternFill("solid", fgColor="FCE4D6")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
BOLD_FONT = Font(bold=True, size=10)
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP = Alignment(wrap_text=True, vertical="top")


def put_table(ws, start_row, headers, data, fmts=None, widths=None, bold_last=False, freeze=True):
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
                c.font = BOLD_FONT
                c.fill = SUB_FILL
            if fmts and j in fmts:
                c.number_format = fmts[j]
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
    if freeze:
        ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(data)


def wtitle(ws, row, text):
    ws.cell(row=row, column=1, value=text).font = TITLE_FONT
    return row + 1


def wnote(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP
    return row + 1


# ============ 5. 附件01 单位经济口径与业务规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = wtitle(ws, 1, "附件01 · 棉朵BloomBaby 国内全渠道单位经济口径与业务规则（DOM-01~DOM-08）")
r = wnote(ws, r + 1, f"评估基准日：{ASOF} | 观测队列：{COHORT_MONTH}入池纯新客M1~M12（2024-11~2025-10） | 规划预算期：2026 Q1（¥1,200,000） | 币种：人民币CNY。")
r = wnote(ws, r, "本附件为全渠道新客CLV测算、CAC口径核对、回收期评估、红黄绿分级与2026 Q1预算重配的唯一权威规则依据。")

ws2 = wb.create_sheet("规则明细")
DOM_RULES = [
    ("DOM-01", "统计边界与新客去重",
     "仅统计2024-11-01至2024-11-30在棉朵BloomBaby国内5大渠道首次下单且满足全渠道OneID去重的品牌纯新客（M1~M12持续观测至2025-10）；"
     "必须严格剔除附件02中的「品牌老客复购误归因人数(人)」，有效去重首购新客数 = 账面下单总客数 - 老客误归因人数。所有金额按剔除退货退款后的有效净成交口径计算。",
     "附件02/03"),
    ("DOM-02", "CM2与12M CLV公式",
     "单月贡献毛利 CM2(元) = 有效净GMV - COGS采购成本 - 平台佣金及支付费 - 履约物流包材费 - 当月优惠及首单补贴（同步拆分为同品类CM2 + 跨品类升级CM2）。"
     "月度活跃留存率 = 当月活跃客户数 / 队列有效新客数；月均活跃复购频次 = (同品类订单 + 跨品类订单) / 当月活跃客户数。"
     "12M CLV(元/人) = Σ_{m=1}^{12}(当月合计CM2 / 队列有效新客数) = 首单M1单客贡献 + M2~M12延续复购贡献；单列跨品类升级贡献(元/人)及其占12M CLV比例。"
     "计算过程中CLV与LTV:CAC保持全精度运算不提前截断，报表展示金额保留2位小数，比率保留2位小数，月数与百分比保留1位小数。",
     "附件03"),
    ("DOM-03", "口径核对与防双扣原则",
     "①费用剔除：严格剔除附件02中「应剔除固定及老客费用」（含门店固定租金/导购底薪分摊、直播间固定场地坑位运维费、品牌老客再营销人群包花费等非新客变动费用），得到有效纯媒介投放费；"
     "②防双重扣减铁律：新客首单价格直降与破价引流补贴已冲减在M1有效净GMV与M1 CM2中（导致耗材M1 CM2微薄或微亏），故主口径标准CAC严禁再重复计入首单补贴；"
     "③口径校验：须同步核算「含首单补贴广义CAC = 标准CAC + 单均首单补贴」及错把补贴双扣后的虚假LTV:CAC，量化双扣偏差幅度。",
     "附件02/03"),
    ("DOM-04", "获客成本CAC核算",
     "纯媒介CAC = 有效纯媒介投放费 / 有效去重首购新客数；"
     "标准CAC（主决策口径，与实付净额CLV同口径匹配）= (有效纯媒介投放费 + 渠道拉新变动激励) / 有效去重首购新客数；"
     "含首单补贴广义CAC = 标准CAC + (新客首单显性补贴成本 / 有效去重首购新客数)，仅配合加回补贴后常规价CLV做辅助交叉校验。",
     "附件02"),
    ("DOM-05", "LTV:CAC、ROI与回收期",
     "12M LTV:CAC = 12M CLV / 标准CAC；12M 毛利ROI = (12M CLV - 标准CAC) / 标准CAC。"
     "回本周期 Payback(月)采用累计单客CM2曲线 C_m 线性插值至0.1月：若 C_1 >= CAC，回本周期 = CAC / C_1；"
     "若 C_{m-1} < CAC <= C_m（m∈{2..12}），回本周期 = (m - 1) + (CAC - C_{m-1}) / (C_m - C_{m-1})；"
     "若 C_{12} < CAC（即12M LTV:CAC < 1.0），如实标注为「>12月（未回本）」，禁止外推虚假回本月份。",
     "交付物"),
    ("DOM-06", "红黄绿健康分级标准",
     "绿灯·优（扩投）：12M LTV:CAC >= 3.0；"
     "黄灯·观望（控量提效）：2.0 <= 12M LTV:CAC < 3.0；"
     "红灯·停投限投：12M LTV:CAC < 2.0（其中 LTV:CAC < 1.0 且12个月内未回本单元列为「强制关停」）。",
     "交付物"),
    ("DOM-07", "2026Q1预算重配约束",
     "规划2026 Q1拉新总预算 ¥1,200,000，目标最大化12M总贡献毛利CM2（等价于最大化组合加权LTV:CAC）。"
     "约束条件：①单渠道预算上下限见附件04；②单单元流量承载上限见附件04（上限内边际CAC与CLV视为线性稳定）；"
     "③红灯约束：LTV:CAC < 1.0 单元强制停投（上限=¥0）；1.0 <= LTV:CAC < 2.0 单元限投（上限<=¥30,000，且仅当绿/黄灯容量饱和后方可分配）。"
     "对比「2026Q1惯性预算方案」与「最优重配方案」的新客产出、加权CAC、12M总CM2增量与组合LTV:CAC提升。",
     "附件04"),
    ("DOM-08", "渠道汇总与反超监测",
     "按5渠道、3首购入口分别加权汇总：加权CAC = Σ总获客成本 / Σ有效新客数，加权CLV = Σ12M总CM2 / Σ有效新客数，加权LTV:CAC = 加权CLV / 加权CAC；"
     "按5渠道加权LTV:CAC进行#1~#5价值排序；逐月追踪各渠道及全盘「纸尿裤湿巾耗材(DIAPER)」累计CLV反超「婴儿车安全座椅大件(GEAR)」的精确月序（M4~M6核心判例）。",
     "交付物"),
]
put_table(ws2, 1, ["规则编号", "规则名称", "规则内容与公式口径", "适用依据"], DOM_RULES, widths=[10, 20, 110, 14])

ws3 = wb.create_sheet("渠道费率与入口映射")
CH_MAP_ROWS = [
    [c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7]] for c in CHANNELS
]
put_table(ws3, 1, ["渠道代码", "渠道名称", "平台佣金及支付费率", "渠道拉新变动激励类型", "单客拉新激励(元)", "Q1预算下限(元)", "Q1预算上限(元)", "渠道定位与约束逻辑"],
          CH_MAP_ROWS, fmts={3: "0.0%", 5: "#,##0.00", 6: "#,##0", 7: "#,##0"},
          widths=[10, 24, 16, 26, 15, 14, 14, 48])
CAT_MAP_ROWS = [[c[0], c[1], c[2], c[3]] for c in CATS]
put_table(ws3, 9, ["入口代码", "首购品类入口", "代表首购SKU（棉朵BloomBaby）", "M2~M12典型跨品类升级SKU"],
          CAT_MAP_ROWS, widths=[10, 20, 48, 56])
wb.save(os.path.join(ATT, "附件01_单位经济口径与业务规则.xlsx"))

# ============ 6. 附件02 分渠道投放与获客台账 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = wtitle(ws, 1, "附件02 · 棉朵BloomBaby 2024-11队列分渠道投放与获客台账")
r = wnote(ws, r + 1, "本表记录2024-11入池队列的原始账面推广支出、老客误归因人数、应剔除固定/老客费用及渠道拉新变动激励、首单显性补贴。")
r = wnote(ws, r, "请严格按DOM-01/03/04核对口径：有效新客数 = 账面下单总客数 - 老客误归因人数；有效纯媒介费 = 账面推广总支出 - 应剔除固定及老客费用。")

ws2 = wb.create_sheet("投放与新客获客台账")
LEDGER_ROWS = []
FIX_AUDIT_ROWS = []
for cid in cids_list:
    x = COHORT_RES[cid]
    LEDGER_ROWS.append([
        x["cid"], x["ch"], x["ch_name"], x["cat"], x["cat_name"],
        x["Nraw"], x["Nret"], x["raw_spend"], x["fix_spend"],
        x["inc_spend"], x["first_sub_total"],
    ])
    FIX_AUDIT_ROWS.append([
        x["cid"], x["ch_name"], x["cat_name"], x["Nret"], x["fix_spend"], x["fix_note"]
    ])

put_table(ws2, 1, [
    "队列ID", "渠道代码", "渠道名称", "入口代码", "首购品类入口",
    "账面下单总客数(人)", "品牌老客误归因人数(人)", "账面推广总支出(元)",
    "应剔除固定及老客费用(元)", "渠道拉新变动激励总额(元)", "新客首单显性补贴成本(元)"
], LEDGER_ROWS, fmts={6: "#,##0", 7: "#,##0", 8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00"},
    widths=[15, 10, 22, 10, 18, 16, 18, 16, 20, 20, 20])

ws3 = wb.create_sheet("固定费用与老客剔除明细")
put_table(ws3, 1, [
    "队列ID", "渠道名称", "首购品类入口", "误归因老客人数(人)", "应剔除费用总额(元)", "剔除明细与审计依据(DOM-01/DOM-03)"
], FIX_AUDIT_ROWS, fmts={4: "#,##0", 5: "#,##0.00"}, widths=[15, 22, 18, 16, 16, 66])
wb.save(os.path.join(ATT, "附件02_分渠道投放与获客台账.xlsx"))

# ============ 7. 附件03 分队列M1-M12留存与复购贡献明细 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = wtitle(ws, 1, "附件03 · 棉朵BloomBaby 2024-11队列 M1~M12 留存与复购贡献明细（180行）")
r = wnote(ws, r + 1, "覆盖5渠道×3首购入口=15个细分队列，在2024-11（M1）至2025-10（M12）连续12个月的真实净成交复购追踪明细。")
r = wnote(ws, r, "会计恒等式：同品类CM2 = 同品类净GMV - 同品类COGS - 同品类佣金支付费 - 同品类履约费 - 同品类补贴；跨品类CM2同理；当月合计CM2 = 同品类CM2 + 跨品类CM2。")

ws2 = wb.create_sheet("M1-M12队列追踪明细")
M_ROWS = []
for m in MONTHLY_ROWS:
    M_ROWS.append([
        m["cid"], m["ch"], m["cat"], m["m_label"], m["ym"],
        m["N"], m["A"], m["O_same"], m["O_cross"],
        m["g_s"], m["g_c"], m["c_s"], m["c_c"],
        m["f_s"], m["f_c"], m["l_s"], m["l_c"],
        m["b_s"], m["b_c"], m["cm2_s"], m["cm2_c"], m["cm2_tot"]
    ])
put_table(ws2, 1, [
    "队列ID", "渠道代码", "入口代码", "观测月序", "观测月份",
    "队列有效新客数", "当月活跃客户数", "同品类订单数", "跨品类升级订单数",
    "同品类净GMV(元)", "跨品类净GMV(元)", "同品类COGS(元)", "跨品类COGS(元)",
    "同品类佣金支付费(元)", "跨品类佣金支付费(元)", "同品类履约费(元)", "跨品类履约费(元)",
    "同品类补贴(元)", "跨品类补贴(元)", "同品类CM2(元)", "跨品类CM2(元)", "当月合计CM2(元)"
], M_ROWS, fmts={k: "#,##0" for k in range(6, 10)} | {k: "#,##0.00" for k in range(10, 23)},
    widths=[14, 9, 9, 9, 10, 12, 12, 11, 13, 14, 14, 13, 13, 15, 15, 13, 13, 12, 12, 13, 13, 14])

ws3 = wb.create_sheet("典型跨品类升级路径")
UPGRADE_PATH = [
    ["纸尿裤湿巾耗材(DIAPER)", "NB-DB01/FW-80试用装（首单补贴引流）", "BS-300二类洗护、CM-50护臀膏、BF-250奶瓶、FM-02辅食机、SW-01睡袋、CM-90护脊床垫",
     "高频耗材建立皮肤安全信任后，M2~M12自然延伸至高毛利洗护/喂养/睡眠家居，跨品类CM2占比超55%"],
    ["喂养洗护进阶(FEED)", "BF-150奶瓶/BS-300洗护套装/SC-250吸管杯", "NB-DB01/NB-Pull纸尿裤、PT-03恒温水壶、TK-100早教积木、SW-60感统球",
     "中客单刚需起盘，M2~M12向纸尿裤高频消耗及早教玩具升级，留存与复购频次均衡"],
    ["婴儿车安全座椅大件(GEAR)", "BB-1000婴儿车/CS-200安全座椅/MB-300提篮", "BB-Rain雨罩、SW-01睡袋、HT-01背带（偶发配件补购）",
     "耐用品单次决策周期2~3年，首单客单高但M2留存仅6%~14%，M2~M12跨品类迁移乏力"],
]
put_table(ws3, 1, ["首购入口", "M1首单引流篮子", "M2~M12典型跨品类升级SKU", "跨品类跃迁经营特征"],
          UPGRADE_PATH, widths=[22, 34, 44, 52])
wb.save(os.path.join(ATT, "附件03_分队列M1-M12留存与复购贡献明细.xlsx"))

# ============ 8. 附件04 2026Q1拉新预算与约束条件 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = wtitle(ws, 1, "附件04 · 棉朵BloomBaby 2026 Q1 ¥120万（¥1,200,000）拉新预算与约束条件")
r = wnote(ws, r + 1, "本表提供2026 Q1当前/惯性拉新预算分配方案（合计¥1,200,000）及约束优化边界（单渠道上下限、单单元流量承载上限与红灯限投约束）。")
r = wnote(ws, r, "依据DOM-07：在单单元流量承载上限内边际CAC与12M CLV视为线性稳定；红灯区（LTV:CAC<1.0）上限=¥0，[1.0,2.0)限投上限=¥30,000。")

ws2 = wb.create_sheet("渠道预算约束")
CH_CON_ROWS = []
for ch, ch_n, fee, inc_d, inc_u, mn, mx, note_txt in CHANNELS:
    b_ch = sum(COHORT_RES[f"{ch}-{cat[0]}"]["base_budget"] for cat in CATS)
    CH_CON_ROWS.append([ch, ch_n, b_ch, f"{b_ch/Q1_TOTAL_BUDGET*100:.1f}%", mn, mx, note_txt])
CH_CON_ROWS.append(["合计", "全渠道总预算约束", Q1_TOTAL_BUDGET, "100.0%", 530_000, 1_570_000, "2026 Q1总预算严格锁定¥1,200,000"])
put_table(ws2, 1, ["渠道代码", "渠道名称", "2026Q1惯性预算(元)", "惯性占比", "渠道预算下限(元)", "渠道预算上限(元)", "渠道约束说明"],
          CH_CON_ROWS, fmts={3: "#,##0", 5: "#,##0", 6: "#,##0"}, widths=[10, 24, 18, 10, 16, 16, 54], bold_last=True)

ws3 = wb.create_sheet("单元预算与流量上限")
U_CON_ROWS = []
for cid in cids_list:
    r = COHORT_RES[cid]
    d = RAW_SPECS[(r["ch"], r["cat"])]
    U_CON_ROWS.append([
        cid, r["ch"], r["cat"], r["base_budget"], 0, d["unit_cap"],
        "正常流量上限；须叠加DOM-07红灯门禁（先算12M LTV:CAC：<1.0强制上限¥0；[1.0,2.0)封顶¥30,000）"
    ])
U_CON_ROWS.append(["合计", "-", "-", Q1_TOTAL_BUDGET, 0, sum(RAW_SPECS[(COHORT_RES[c]["ch"], COHORT_RES[c]["cat"])]["unit_cap"] for c in cids_list), "总预算硬约束=¥1,200,000"])
put_table(ws3, 1, ["队列ID", "渠道代码", "入口代码", "2026Q1惯性预算(元)", "单元预算下限(元)", "常规流量承载上限(元)", "执行规则说明(DOM-07)"],
          U_CON_ROWS, fmts={4: "#,##0", 5: "#,##0", 6: "#,##0"}, widths=[15, 10, 10, 18, 16, 20, 56], bold_last=True)
wb.save(os.path.join(ATT, "附件04_2026Q1拉新预算与约束条件.xlsx"))

# ============ 9. 附件05 任务单与验收标准 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务单"
r = wtitle(ws, 1, "附件05 · 客户终身价值测算与2026Q1预算重配任务单与验收标准")
TASK_INFO = [
    ("任务背景", f"棉朵BloomBaby国内业务已完成2024-11入池新客队列连续12个月（M1~M12至2025-10）的留存与跨品类复购追踪，现于评估基准日{ASOF}复盘5大国内渠道×3大首购品类入口=15个细分队列的单位经济健康度，并完成2026 Q1 ¥1,200,000拉新预算重配方案。"),
    ("核心目标", "①按DOM-01/03/04完成去重与固定费用剔除，核对纯媒介CAC/标准CAC/含首单补贴广义CAC并校验防双扣；②按DOM-02构建15队列M1~M12留存复购模型并测算12M CLV与跨品类升级贡献；③按DOM-05/06/08评估LTV:CAC、回本周期（>12月标未回本）、红黄绿分级、5渠道排名及耗材M4~M6反超大件判例；④按DOM-07完成2026 Q1 ¥120万惯性vs最优配置对比。"),
    ("输入附件", "附件01_单位经济口径与业务规则.xlsx；附件02_分渠道投放与获客台账.xlsx；附件03_分队列M1-M12留存与复购贡献明细.xlsx；附件04_2026Q1拉新预算与约束条件.xlsx；附件05_任务单与验收标准.xlsx。"),
    ("交付物", "全渠道新客CLV与2026Q1预算重配测算表.xlsx（含6个sheet：核心经营摘要与关键判例 / 15队列UE与LTV评估 / M1-M12留存复购与反超轨迹 / 分渠道与分品类汇总对比 / 2026Q1预算重配对比测算 / 口径核对与固定费用剔除审计）。"),
    ("计算与格式要求", "所有金额统一CNY（保留2位小数）；LTV:CAC保留2位小数（后缀x）；回本周期精确至0.1月（>12月标明未回本）；全链路数字须可由附件01~04独立复算，不得修改口径或保留固定费用/老客噪音。"),
]
rr = 3
for k, v in TASK_INFO:
    ws.cell(row=rr, column=1, value=k).font = SECT_FONT
    ws.cell(row=rr, column=2, value=v).alignment = WRAP
    ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
    rr += 1
ws.column_dimensions["A"].width = 16
for col in "BCDEF":
    ws.column_dimensions[col].width = 24

ws2 = wb.create_sheet("验收标准")
ACC = [
    ["AC-01", "新客与费用口径去噪", "按DOM-01与DOM-03严格剔除附件02中的品牌老客误归因人数及固定费用/老客包花费，确保15队列与全盘有效新客、有效纯媒介投放费可由台账逐行加总复算。"],
    ["AC-02", "CAC四维核算与防双扣", "按DOM-03/04逐队列算出纯媒介CAC、渠道拉新变动激励、标准CAC（主口径）与含首单补贴广义CAC，显式校验「误把首单补贴双扣进CAC分母」的偏差幅度，严禁主口径双扣。"],
    ["AC-03", "15队列12M CLV与跨品类", "由附件03共180行M1~M12明细复算15队列的M1首单贡献、M2~M12延续贡献、12M CLV与跨品类升级贡献及占比，所有加总与附件03严格一致。"],
    ["AC-04", "LTV:CAC与线性回收期", "按DOM-05计算15队列12M LTV:CAC、毛利ROI与线性插值回本周期（保留0.1月）；凡12M累计CM2低于标准CAC者须如实标为「>12月（未回本）」，禁止外推。"],
    ["AC-05", "红黄绿三级健康判定", "按DOM-06阈值逐队列分级：>=3.0 绿灯·优（扩投）、[2.0,3.0) 黄灯·观望（控量提效）、<2.0 红灯·停投限投（<1.0强制关停）。"],
    ["AC-06", "关键反转判例验证", "通过M1~M12累计曲线对比，显式揭示大件入口M1高客单高毛利但低留存导致LTV:CAC劣势与慢回收/未回本，而纸尿裤耗材首单微薄微亏却在M4~M6反超大件。"],
    ["AC-07", "5渠道与3品类对比", "按DOM-08新客加权口径输出5渠道价值排序（#1~#5）及3首购入口加权UE对比，加权指标由分子分母总和重算不得简单算术平均。"],
    ["AC-08", "2026Q1¥120万预算重配", "按DOM-07与附件04约束（总预算¥1,200,000、渠道上下限、单元流量上限及红灯门禁），完成惯性方案vs最优方案的定量对比（新客产出、12M总CM2增量与组合LTV:CAC提升）。"],
]
put_table(ws2, 1, ["编号", "验收项", "验收标准与口径要求"], ACC, widths=[8, 22, 96])

ws3 = wb.create_sheet("指标口径与公式对照")
FORMULA_REF = [
    ["有效去重首购新客数", "账面下单总客数 - 品牌老客误归因人数", "DOM-01", "附件02"],
    ["有效纯媒介投放费", "账面推广总支出 - 应剔除固定及老客费用", "DOM-03", "附件02"],
    ["标准CAC(主口径)", "(有效纯媒介投放费 + 渠道拉新变动激励总额) / 有效去重首购新客数", "DOM-03/04", "附件02"],
    ["含首单补贴广义CAC", "标准CAC + 新客首单显性补贴成本 / 有效去重首购新客数", "DOM-03/04", "附件02"],
    ["单月CM2(元)", "净GMV - COGS - 平台佣金支付费 - 履约费 - 补贴（拆分为同品类+跨品类）", "DOM-02", "附件03"],
    ["12M CLV(元/人)", "Σ_{m=1}^{12} 当月合计CM2 / 有效去重首购新客数", "DOM-02", "附件03"],
    ["回本周期(月)", "若C_1>=CAC则CAC/C_1；若C_{m-1}<CAC<=C_m则(m-1)+(CAC-C_{m-1})/(C_m-C_{m-1})；C_{12}<CAC标>12月（未回本）", "DOM-05", "附件03/02"],
    ["健康度分级", ">=3.0 绿灯·优（扩投）；[2.0,3.0) 黄灯·观望；<2.0 红灯·停投限投（<1.0强制关停）", "DOM-06", "附件01"],
    ["2026Q1最优预算目标", "Max Σ(预算_i × 12M_CLV_i / 标准CAC_i)，s.t. Σ预算=1,200,000、渠道上下限、单元承载上限与红灯规则", "DOM-07", "附件04"],
]
put_table(ws3, 1, ["指标名称", "精确计算公式", "规则编号", "数据来源"], FORMULA_REF, widths=[20, 74, 12, 12])
wb.save(os.path.join(ATT, "附件05_任务单与验收标准.xlsx"))

# ============ 10. 交付物：全渠道新客CLV与2026Q1预算重配测算表.xlsx ============
wb = openpyxl.Workbook()

# Sheet 1: 核心经营摘要与关键判例
ws1 = wb.active
ws1.title = "核心经营摘要与关键判例"
r = wtitle(ws1, 1, f"棉朵BloomBaby · 国内全渠道新客12M CLV与2026 Q1预算重配测算报告（基准日 {ASOF}）")
r = wnote(ws1, r + 1, "币种：人民币CNY | 口径：剔除老客误归因及固定费用后的纯新客有效净成交贡献毛利CM2（DOM-01~DOM-08）")

SUMMARY_KPI = [
    ["账面下单总客数 / 剔除老客误归因 / 有效纯新客", f"{ALL_NRAW:,} 人 / {ALL_NRET:,} 人 / {ALL_N:,} 人", "DOM-01口径核对：剔除5.0%老客误归因"],
    ["账面推广支出 / 剔除固定及老客费用 / 有效纯媒介费", f"¥{ALL_RAW_SPEND:,.2f} / ¥{ALL_FIX_SPEND:,.2f} / ¥{ALL_MEDIA_SPEND:,.2f}", "DOM-03费用去噪：剔除固定租金/坑位/老客包"],
    ["渠道拉新变动激励 / 标准CAC总投入（纯媒介+激励）", f"¥{ALL_INC_SPEND:,.2f} / ¥{ALL_STD_ACQ:,.2f}", "主决策口径不含首单折扣补贴（防双扣）"],
    ["新客首单显性补贴成本（已冲减M1净GMV/CM2）", f"¥{ALL_SUB_TOTAL:,.2f}（单均¥{ALL_SUB_TOTAL/ALL_N:.2f}）", "若再计入CAC分母将造成LTV:CAC虚假双扣低估"],
    ["全盘加权标准CAC / 加权12M CLV / 组合LTV:CAC", f"¥{ALL_WCAC:.2f} / ¥{ALL_WCLV:.2f} / {ALL_WLTV_CAC:.2f}x", "全盘13,800名有效新客12M累计CM2=¥" + f"{ALL_CM2_TOTAL:,.2f}"],
    ["全盘12M跨品类升级贡献 / 占总CM2比例", f"¥{ALL_CROSS_TOTAL:,.2f}（单均¥{ALL_CROSS_TOTAL/ALL_N:.2f}） / {ALL_CROSS_TOTAL/ALL_CM2_TOTAL*100:.1f}%", "耗材引流后向高毛利洗护/喂养/家居跃迁是盈利核心"],
    ["15队列健康度分布（绿>=3.0 / 黄[2,3) / 红<2.0）", f"绿灯 {green_n} 个 / 黄灯 {yellow_n} 个 / 红灯 {red_n} 个（含 {unrec_n} 个12M未回本）", "3个未回本单元：JD-GEAR / TM-GEAR / DY-GEAR"],
    ["5渠道价值排名（#1~#5 加权LTV:CAC）", " > ".join(f"#{c['rank']} {c['ch_name']}({c['w_ltv_cac']:.2f}x)" for c in sorted(CH_AGG.values(), key=lambda z: z["rank"])), "小红书私域(#1)遥遥领先，抖音自播(#5)最低"],
    ["核心商业反转判例（耗材 vs 大件）", f"大件首单M1贡献最高(¥{CAT_AGG['GEAR']['w_m1_cm2']:.2f})但12M仅¥{CAT_AGG['GEAR']['w_clv']:.2f}(LTV:CAC {CAT_AGG['GEAR']['w_ltv_cac']:.2f}x)；耗材首单微亏(¥{CAT_AGG['DIAPER']['w_m1_cm2']:.2f})于M{agg_xm}反超大件，12M达¥{CAT_AGG['DIAPER']['w_clv']:.2f}({CAT_AGG['DIAPER']['w_ltv_cac']:.2f}x)", "全盘M5反超；分渠道分别在M5(XHS_MP/STORE/JD)与M6(TM/DY)反超"],
    ["2026 Q1 ¥120万惯性方案产出（新客 / 12M CM2 / LTV:CAC）", f"{base_buyers_tot:,} 人 / ¥{base_cm2_tot:,.2f} / {base_ratio:.2f}x（加权CAC ¥{base_wcac:.2f}）", f"惯性方案把{base_red_bud/Q1_TOTAL_BUDGET*100:.1f}%(¥{base_red_bud:,.0f})投向红灯区"],
    ["2026 Q1 ¥120万最优方案产出（新客 / 12M CM2 / LTV:CAC）", f"{opt_buyers_tot:,} 人 / ¥{opt_cm2_tot:,.2f} / {opt_ratio:.2f}x（加权CAC ¥{opt_wcac:.2f}）", f"绿灯占比92.5%(¥{opt_green_bud:,.0f})，红灯清零至¥{opt_red_bud:,.0f}"],
    ["预算重配净增量（新客 / 12M CM2增量 / 净贡献增量）", f"+{opt_buyers_tot-base_buyers_tot:,} 人(+{(opt_buyers_tot/base_buyers_tot-1)*100:.1f}%) / +¥{cm2_delta:,.2f}(+{(opt_cm2_tot/base_cm2_tot-1)*100:.1f}%) / 扣CAC净贡献增至¥{opt_net_profit:,.2f}(+{((opt_net_profit/base_net_profit)-1)*100:.1f}%)", "组合LTV:CAC净提升 +" + f"{opt_ratio-base_ratio:.2f}x"],
]
put_table(ws1, 4, ["核心经营维度", "测算结果（CNY）", "业务解释与规则依据"], SUMMARY_KPI, widths=[38, 62, 52])

# Sheet 2: 15队列UE与LTV评估
ws2 = wb.create_sheet("15队列UE与LTV评估")
r = wtitle(ws2, 1, "15细分队列（5渠道 × 3首购入口）12个月单位经济UE与CLV评估总表")
r = wnote(ws2, r + 1, "按12M LTV:CAC降序排列；绿灯>=3.0扩投，黄灯[2.0,3.0)观望，红灯<2.0停投限投（<1.0强制关停且>12月未回本）。")
HDR2 = [
    "排名", "队列ID", "渠道名称", "首购品类入口", "有效新客数",
    "纯媒介CAC(元)", "渠道激励(元)", "标准CAC(元)", "首单补贴/人(元)",
    "M1客单净额(元)", "M1单客CM2(元)", "M2-M12延续CM2(元)", "12M CLV(元)",
    "跨品类升级CM2(元)", "跨品类占比", "12M LTV:CAC", "12M毛利ROI",
    "M2留存", "M6留存", "M12留存", "回本周期", "健康分级", "建议动作"
]
ROWS2 = []
for x in ranked:
    ROWS2.append([
        x["rank"], x["cid"], x["ch_name"], x["cat_name"], x["N"],
        x["pure_media_cac"], x["inc_cac"], x["std_cac"], x["first_sub_u"],
        x["m1_aov"], x["m1_cm2_u"], x["m2_12_cm2_u"], x["clv_12m"],
        x["cross_cm2_u"], x["cross_share"], x["ltv_cac"], x["margin_roi"],
        x["m2_ret"], x["m6_ret"], x["m12_ret"], x["payback_str"], x["tier"], x["action"]
    ])
end_r2 = put_table(ws2, 4, HDR2, ROWS2, fmts={
    5: "#,##0", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00",
    10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00", 13: "#,##0.00",
    14: "#,##0.00", 15: "0.0%", 16: '0.00"x"', 17: "0.0%",
    18: "0.0%", 19: "0.0%", 20: "0.0%"
}, widths=[6, 14, 22, 18, 10, 12, 11, 11, 13, 13, 12, 14, 12, 14, 10, 12, 11, 8, 8, 9, 14, 22, 10])
for i, x in enumerate(ranked):
    fill = GREEN_FILL if x["ltv_cac"] >= 3.0 else (YELLOW_FILL if x["ltv_cac"] >= 2.0 else RED_FILL)
    ws2.cell(row=5 + i, column=22).fill = fill

# Sheet 3: M1-M12留存复购与反超轨迹
ws3 = wb.create_sheet("M1-M12留存复购与反超轨迹")
r = wtitle(ws3, 1, "M1~M12 累计单客CLV轨迹与「耗材M5-M6反超大件」交叉验证")
r = wnote(ws3, r + 1, "表A展示各渠道及全盘DIAPER vs GEAR累计CLV反超月序；表B展示15队列M1~M12逐月累计CLV曲线（元/人）；表C展示180行月度留存率与复购频次明细。")

CROSS_ROWS = []
for ch, ch_n, *_ in CHANNELS:
    dc = COHORT_RES[f"{ch}-DIAPER"]
    gc = COHORT_RES[f"{ch}-GEAR"]
    xm = CH_AGG[ch]["crossover_m"]
    CROSS_ROWS.append([
        ch_n, dc["m1_cm2_u"], gc["m1_cm2_u"],
        dc["cum_curve"][3], gc["cum_curve"][3],
        dc["cum_curve"][4], gc["cum_curve"][4],
        dc["cum_curve"][5], gc["cum_curve"][5],
        dc["clv_12m"], gc["clv_12m"],
        f"M{xm}反超（+{dc['cum_curve'][xm-1]-gc['cum_curve'][xm-1]:.2f}元）"
    ])
CROSS_ROWS.append([
    "全盘加权汇总",
    CAT_AGG["DIAPER"]["w_m1_cm2"], CAT_AGG["GEAR"]["w_m1_cm2"],
    CAT_AGG["DIAPER"]["cum_curve"][3], CAT_AGG["GEAR"]["cum_curve"][3],
    CAT_AGG["DIAPER"]["cum_curve"][4], CAT_AGG["GEAR"]["cum_curve"][4],
    CAT_AGG["DIAPER"]["cum_curve"][5], CAT_AGG["GEAR"]["cum_curve"][5],
    CAT_AGG["DIAPER"]["w_clv"], CAT_AGG["GEAR"]["w_clv"],
    f"M{agg_xm}反超（+{CAT_AGG['DIAPER']['cum_curve'][agg_xm-1]-CAT_AGG['GEAR']['cum_curve'][agg_xm-1]:.2f}元）"
])
end_r3a = put_table(ws3, 4, [
    "渠道/维度", "耗材M1", "大件M1", "耗材M4累计", "大件M4累计", "耗材M5累计", "大件M5累计",
    "耗材M6累计", "大件M6累计", "耗材12M CLV", "大件12M CLV", "反超月序与差额"
], CROSS_ROWS, fmts={k: "#,##0.00" for k in range(2, 12)},
    widths=[24, 10, 10, 11, 11, 11, 11, 11, 11, 12, 12, 22], bold_last=True, freeze=False)

r_b = end_r3a + 2
ws3.cell(row=r_b, column=1, value="表B · 15队列 + 3品类汇总 M1~M12 累计CLV曲线（元/人）").font = SECT_FONT
CURVE_HDR = ["队列/品类", "标准CAC"] + [f"M{i}" for i in range(1, 13)]
CURVE_ROWS = []
for cid in cids_list:
    x = COHORT_RES[cid]
    CURVE_ROWS.append([x["cid"], x["std_cac"]] + x["cum_curve"])
for cat in ["DIAPER", "FEED", "GEAR"]:
    ca = CAT_AGG[cat]
    CURVE_ROWS.append([f"[品类汇总]{ca['cat_name']}", ca["w_cac"]] + ca["cum_curve"])
end_r3b = put_table(ws3, r_b + 1, CURVE_HDR, CURVE_ROWS,
                    fmts={k: "#,##0.00" for k in range(2, 15)},
                    widths=[22, 10] + [9] * 12, freeze=False)

r_c = end_r3b + 2
ws3.cell(row=r_c, column=1, value="表C · 180行队列月度留存率、复购频次、当月单客CM2与跨品类贡献").font = SECT_FONT
M_DEL_ROWS = []
for m in MONTHLY_ROWS:
    M_DEL_ROWS.append([
        m["cid"], m["m_label"], m["ym"], m["N"], m["A"], m["ret_rate"],
        m["O_tot"], m["freq"], m["O_cross"], m["cm2_s"], m["cm2_c"], m["cm2_tot"],
        r2(m["cm2_tot"] / m["N"])
    ])
put_table(ws3, r_c + 1, [
    "队列ID", "月序", "观测月份", "入池新客", "活跃客户", "月度留存率",
    "当月总订单", "活跃复购频次", "跨品类订单", "同品类CM2(元)", "跨品类CM2(元)", "当月合计CM2(元)", "单客CM2贡献(元)"
], M_DEL_ROWS, fmts={
    4: "#,##0", 5: "#,##0", 6: "0.0%", 7: "#,##0", 8: "0.00", 9: "#,##0",
    10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00", 13: "#,##0.00"
}, widths=[14, 7, 10, 10, 10, 11, 11, 12, 11, 14, 14, 15, 14], freeze=False)

# Sheet 4: 分渠道与分品类汇总对比
ws4 = wb.create_sheet("分渠道与分品类汇总对比")
r = wtitle(ws4, 1, "分渠道价值对比（#1~#5）与分首购品类入口对比")
r = wnote(ws4, r + 1, "全部汇总指标采用新客人数加权口径（DOM-08）：加权CAC = Σ获客成本 / Σ新客数；加权CLV = Σ12M总CM2 / Σ新客数。")
CH_SORTED = sorted(CH_AGG.values(), key=lambda z: z["rank"])
CH_COMP_ROWS = []
for c in CH_SORTED:
    CH_COMP_ROWS.append([
        c["rank"], c["ch"], c["ch_name"], c["N"], c["std_acq_cost"], c["w_pure_cac"], c["w_cac"],
        c["w_m1_cm2"], c["w_m2_12_cm2"], c["w_clv"], c["w_cross_cm2"], c["w_cross_share"],
        c["cm2_tot"], c["w_ltv_cac"], f"M{c['crossover_m']}"
    ])
CH_COMP_ROWS.append([
    "-", "ALL", "全渠道汇总", ALL_N, ALL_STD_ACQ, r2(ALL_MEDIA_SPEND / ALL_N), r2(ALL_WCAC),
    r2(sum(x["m1_cm2_total"] for x in COHORT_RES.values()) / ALL_N),
    r2(sum(x["m2_12_cm2_total"] for x in COHORT_RES.values()) / ALL_N),
    r2(ALL_WCLV), r2(ALL_CROSS_TOTAL / ALL_N), ALL_CROSS_TOTAL / ALL_CM2_TOTAL,
    ALL_CM2_TOTAL, ALL_WLTV_CAC, f"M{agg_xm}"
])
end_r4a = put_table(ws4, 4, [
    "价值排名", "渠道代码", "渠道名称", "有效新客数", "标准获客总投入(元)", "加权纯媒介CAC", "加权标准CAC",
    "加权M1 CM2", "加权M2-M12 CM2", "加权12M CLV", "加权跨品类CM2", "跨品类占比",
    "12M总贡献毛利(元)", "加权LTV:CAC", "耗材反超月"
], CH_COMP_ROWS, fmts={
    4: "#,##0", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00",
    9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 12: "0.0%", 13: "#,##0.00", 14: '0.00"x"'
}, widths=[9, 10, 24, 11, 18, 13, 12, 12, 14, 12, 13, 10, 18, 12, 11], bold_last=True, freeze=False)

r_4b = end_r4a + 2
ws4.cell(row=r_4b, column=1, value="首购品类入口加权对比（纸尿裤耗材 vs 喂养洗护 vs 推车座椅大件）").font = SECT_FONT
CAT_COMP_ROWS = []
for cat, cat_n, *_ in CATS:
    ca = CAT_AGG[cat]
    CAT_COMP_ROWS.append([
        ca["cat"], ca["cat_name"], ca["N"], ca["std_acq_cost"], ca["w_cac"],
        ca["w_m1_cm2"], ca["w_m2_12_cm2"], ca["w_clv"], ca["w_cross_cm2"], ca["w_cross_share"],
        ca["cm2_tot"], ca["w_ltv_cac"]
    ])
put_table(ws4, r_4b + 1, [
    "入口代码", "首购品类入口", "有效新客数", "标准获客总投入(元)", "加权标准CAC",
    "加权M1 CM2", "加权M2-M12 CM2", "加权12M CLV", "加权跨品类CM2", "跨品类占比",
    "12M总贡献毛利(元)", "加权LTV:CAC"
], CAT_COMP_ROWS, fmts={
    3: "#,##0", 4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00",
    8: "#,##0.00", 9: "#,##0.00", 10: "0.0%", 11: "#,##0.00", 12: '0.00"x"'
}, widths=[10, 20, 11, 18, 12, 12, 14, 12, 13, 10, 18, 12], freeze=False)

# Sheet 5: 2026Q1预算重配对比测算
ws5 = wb.create_sheet("2026Q1预算重配对比测算")
r = wtitle(ws5, 1, "2026 Q1 ¥120万（¥1,200,000）拉新预算：惯性分配 vs 约束最优重配测算")
r = wnote(ws5, r + 1, "严格遵守附件04单渠道上下限、单单元流量承载上限及DOM-07红灯区约束（线性规划与降序阶跃贪心解完全一致）。")
BUD_ROWS = []
for r in BUDGET_ROWS:
    BUD_ROWS.append([
        r["cid"], r["ch_name"], r["cat_name"], r["std_cac"], r["clv_12m"], r["ltv_cac"], r["tier"],
        r["unit_cap"], r["base_budget"], r["base_buyers"], r["base_cm2"],
        r["opt_budget"], r["opt_budget"] - r["base_budget"], r["opt_buyers"], r["opt_cm2"],
        r2(r["opt_cm2"] - r["base_cm2"])
    ])
BUD_ROWS.append([
    "合计", "全渠道总计", "-", base_wcac, r2(base_cm2_tot / base_buyers_tot), base_ratio, "-",
    sum(r["unit_cap"] for r in BUDGET_ROWS), Q1_TOTAL_BUDGET, base_buyers_tot, base_cm2_tot,
    Q1_TOTAL_BUDGET, 0, opt_buyers_tot, opt_cm2_tot, cm2_delta
])
end_r5a = put_table(ws5, 4, [
    "队列ID", "渠道名称", "首购品类入口", "标准CAC", "12M CLV", "LTV:CAC", "健康分级",
    "单元上限(元)", "惯性预算(元)", "惯性新客(人)", "惯性12M CM2(元)",
    "最优预算(元)", "预算调整(元)", "最优新客(人)", "最优12M CM2(元)", "CM2增量(元)"
], BUD_ROWS, fmts={
    4: "#,##0.00", 5: "#,##0.00", 6: '0.00"x"', 8: "#,##0", 9: "#,##0", 10: "#,##0", 11: "#,##0.00",
    12: "#,##0", 13: "+#,##0;-#,##0;0", 14: "#,##0", 15: "#,##0.00", 16: "+#,##0.00;-#,##0.00;0.00"
}, widths=[14, 22, 18, 10, 10, 10, 20, 13, 13, 12, 16, 13, 13, 12, 16, 15], bold_last=True, freeze=False)

r_5b = end_r5a + 2
ws5.cell(row=r_5b, column=1, value="分渠道2026 Q1预算重配汇总对比（含渠道上下限校验）").font = SECT_FONT
CH_BUD_ROWS = []
for ch, ch_n, *_ in CHANNELS:
    sub = [r for r in BUDGET_ROWS if r["ch"] == ch]
    b_s = sum(r["base_budget"] for r in sub)
    o_s = sum(r["opt_budget"] for r in sub)
    b_u = sum(r["base_buyers"] for r in sub)
    o_u = sum(r["opt_buyers"] for r in sub)
    b_c = r2(sum(r["base_cm2"] for r in sub))
    o_c = r2(sum(r["opt_cm2"] for r in sub))
    mn, mx = CH_BOUNDS[ch]
    CH_BUD_ROWS.append([
        ch, ch_n, mn, mx, b_s, f"{b_s/Q1_TOTAL_BUDGET*100:.1f}%", o_s, f"{o_s/Q1_TOTAL_BUDGET*100:.1f}%",
        o_s - b_s, b_u, o_u, b_c, o_c, r2(o_c - b_c), b_c / b_s, o_c / o_s
    ])
CH_BUD_ROWS.append([
    "ALL", "全渠道合计", 530_000, 1_570_000, Q1_TOTAL_BUDGET, "100.0%", Q1_TOTAL_BUDGET, "100.0%",
    0, base_buyers_tot, opt_buyers_tot, base_cm2_tot, opt_cm2_tot, cm2_delta, base_ratio, opt_ratio
])
put_table(ws5, r_5b + 1, [
    "渠道代码", "渠道名称", "渠道下限", "渠道上限", "惯性预算", "惯性占比", "最优预算", "最优占比",
    "预算变化", "惯性新客", "最优新客", "惯性12M CM2", "最优12M CM2", "CM2增量", "惯性LTV:CAC", "最优LTV:CAC"
], CH_BUD_ROWS, fmts={
    3: "#,##0", 4: "#,##0", 5: "#,##0", 7: "#,##0", 9: "+#,##0;-#,##0;0",
    10: "#,##0", 11: "#,##0", 12: "#,##0.00", 13: "#,##0.00", 14: "+#,##0.00;-#,##0.00;0.00",
    15: '0.00"x"', 16: '0.00"x"'
}, widths=[10, 22, 11, 11, 12, 9, 12, 9, 12, 10, 10, 15, 15, 15, 12, 12], bold_last=True, freeze=False)

# Sheet 6: 口径核对与固定费用剔除审计
ws6 = wb.create_sheet("口径核对与固定费用剔除审计")
r = wtitle(ws6, 1, "DOM-01/03/04 单位经济指标口径核对、CAC四维拆解与防双扣偏差审计")
r = wnote(ws6, r + 1, "验证新客去重、固定费用剔除及「若误把已在M1净额扣减的首单补贴再次计入CAC分母」导致的LTV:CAC双扣虚低偏差。")
AUD_ROWS = []
for cid in cids_list:
    x = COHORT_RES[cid]
    AUD_ROWS.append([
        x["cid"], x["Nraw"], x["Nret"], x["N"],
        x["raw_spend"], x["fix_spend"], x["media_spend"], x["inc_spend"], x["first_sub_total"],
        x["pure_media_cac"], x["std_cac"], x["broad_cac"],
        x["clv_12m"], x["ltv_cac"], x["double_count_ratio"], x["double_count_distort"],
        x["unsub_clv"], x["unsub_ratio"]
    ])
AUD_ROWS.append([
    "全盘汇总", ALL_NRAW, ALL_NRET, ALL_N,
    ALL_RAW_SPEND, ALL_FIX_SPEND, ALL_MEDIA_SPEND, ALL_INC_SPEND, ALL_SUB_TOTAL,
    r2(ALL_MEDIA_SPEND / ALL_N), r2(ALL_WCAC), r2((ALL_STD_ACQ + ALL_SUB_TOTAL) / ALL_N),
    r2(ALL_WCLV), ALL_WLTV_CAC,
    ALL_CM2_TOTAL / (ALL_STD_ACQ + ALL_SUB_TOTAL),
    ALL_CM2_TOTAL / (ALL_STD_ACQ + ALL_SUB_TOTAL) - ALL_WLTV_CAC,
    r2((ALL_CM2_TOTAL + ALL_SUB_TOTAL) / ALL_N),
    (ALL_CM2_TOTAL + ALL_SUB_TOTAL) / (ALL_STD_ACQ + ALL_SUB_TOTAL)
])
put_table(ws6, 4, [
    "队列ID", "账面客数", "剔除老客", "有效新客",
    "账面总支出", "剔除固定/老客费", "有效纯媒介费", "渠道变动激励", "首单显性补贴",
    "纯媒介CAC", "标准CAC(主)", "含补贴广义CAC",
    "实付12M CLV", "主口径LTV:CAC", "双扣错算LTV:CAC", "双扣虚低偏差",
    "加回补贴CLV(校)", "加回同口径LTV:CAC"
], AUD_ROWS, fmts={
    2: "#,##0", 3: "#,##0", 4: "#,##0",
    5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00",
    10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00",
    13: "#,##0.00", 14: '0.00"x"', 15: '0.00"x"', 16: '+0.00"x";-0.00"x";0.00"x"',
    17: "#,##0.00", 18: '0.00"x"'
}, widths=[14, 10, 10, 10, 13, 14, 13, 12, 12, 11, 12, 13, 12, 13, 14, 12, 14, 15], bold_last=True)

DLV_NAME = "全渠道新客CLV与2026Q1预算重配测算表.xlsx"
wb.save(os.path.join(DEL, DLV_NAME))

# ============ 11. 落盘 stats.json ============
stats = dict(
    scenario=dict(
        brand="棉朵BloomBaby",
        scope="国内5渠道×3首购品类入口=15细分队列",
        cohort_month=COHORT_MONTH,
        obs_window="2024-11~2025-10（M1~M12）",
        asof=ASOF,
        plan_period="2026 Q1",
        q1_budget=Q1_TOTAL_BUDGET,
        currency="CNY",
    ),
    audit_totals=dict(
        raw_buyers=ALL_NRAW,
        excluded_returning=ALL_NRET,
        effective_buyers=ALL_N,
        raw_spend=ALL_RAW_SPEND,
        excluded_fixed=ALL_FIX_SPEND,
        effective_media_spend=ALL_MEDIA_SPEND,
        channel_incentive=ALL_INC_SPEND,
        std_acq_cost=ALL_STD_ACQ,
        first_order_subsidy=ALL_SUB_TOTAL,
        total_12m_cm2=ALL_CM2_TOTAL,
        total_cross_cm2=ALL_CROSS_TOTAL,
        cross_share_pct=round(ALL_CROSS_TOTAL / ALL_CM2_TOTAL * 100, 1),
        blended_pure_media_cac=r2(ALL_MEDIA_SPEND / ALL_N),
        blended_std_cac=r2(ALL_WCAC),
        blended_broad_cac=r2((ALL_STD_ACQ + ALL_SUB_TOTAL) / ALL_N),
        blended_12m_clv=r2(ALL_WCLV),
        blended_ltv_cac=r2(ALL_WLTV_CAC),
        double_count_ltv_cac=r2(ALL_CM2_TOTAL / (ALL_STD_ACQ + ALL_SUB_TOTAL)),
        double_count_distortion=r2(ALL_CM2_TOTAL / (ALL_STD_ACQ + ALL_SUB_TOTAL) - ALL_WLTV_CAC),
        unsub_same_denom_ltv_cac=r2((ALL_CM2_TOTAL + ALL_SUB_TOTAL) / (ALL_STD_ACQ + ALL_SUB_TOTAL)),
    ),
    health_counts=dict(
        green=green_n, yellow=yellow_n, red=red_n, unrecovered_over_12m=unrec_n,
        green_ids=[x["cid"] for x in ranked if x["ltv_cac"] >= 3.0],
        yellow_ids=[x["cid"] for x in ranked if 2.0 <= x["ltv_cac"] < 3.0],
        red_ids=[x["cid"] for x in ranked if x["ltv_cac"] < 2.0],
        unrecovered_ids=[x["cid"] for x in ranked if x["payback"] is None],
    ),
    crossover=dict(
        aggregate_month=agg_xm,
        agg_diaper_m1=CAT_AGG["DIAPER"]["w_m1_cm2"],
        agg_gear_m1=CAT_AGG["GEAR"]["w_m1_cm2"],
        agg_diaper_m5=CAT_AGG["DIAPER"]["cum_curve"][4],
        agg_gear_m5=CAT_AGG["GEAR"]["cum_curve"][4],
        agg_diaper_12m=CAT_AGG["DIAPER"]["w_clv"],
        agg_gear_12m=CAT_AGG["GEAR"]["w_clv"],
        by_channel={
            ch: dict(
                month=CH_AGG[ch]["crossover_m"],
                diaper_m=COHORT_RES[f"{ch}-DIAPER"]["cum_curve"][CH_AGG[ch]["crossover_m"] - 1],
                gear_m=COHORT_RES[f"{ch}-GEAR"]["cum_curve"][CH_AGG[ch]["crossover_m"] - 1],
            )
            for ch, *_ in CHANNELS
        },
    ),
    cohorts={
        cid: dict(
            rank=x["rank"], ch=x["ch"], ch_name=x["ch_name"], cat=x["cat"], cat_name=x["cat_name"],
            Nraw=x["Nraw"], Nret=x["Nret"], N=x["N"],
            raw_spend=x["raw_spend"], fix_spend=x["fix_spend"],
            media_spend=x["media_spend"], inc_spend=x["inc_spend"], first_sub_total=x["first_sub_total"],
            pure_media_cac=x["pure_media_cac"], inc_cac=x["inc_cac"], std_cac=x["std_cac"],
            first_sub_u=x["first_sub_u"], broad_cac=x["broad_cac"],
            m1_aov=x["m1_aov"], m1_cm2_u=x["m1_cm2_u"], m2_12_cm2_u=x["m2_12_cm2_u"],
            clv_12m=x["clv_12m"], cross_cm2_u=x["cross_cm2_u"], cross_share_pct=round(x["cross_share"] * 100, 1),
            ltv_cac=r2(x["ltv_cac"]), margin_roi_pct=round(x["margin_roi"] * 100, 1),
            double_count_ltv_cac=r2(x["double_count_ratio"]),
            double_count_distortion=r2(x["double_count_distort"]),
            payback_months=x["payback"], payback_str=x["payback_str"],
            tier=x["tier"], action=x["action"],
            m2_ret_pct=round(x["m2_ret"] * 100, 1),
            m6_ret_pct=round(x["m6_ret"] * 100, 1),
            m12_ret_pct=round(x["m12_ret"] * 100, 1),
            cum_curve=x["cum_curve"],
        )
        for cid, x in COHORT_RES.items()
    },
    channels={
        ch: dict(
            rank=v["rank"], ch_name=v["ch_name"], N=v["N"], Nraw=v["Nraw"], Nret=v["Nret"],
            raw_spend=v["raw_spend"], fix_spend=v["fix_spend"], media_spend=v["media_spend"],
            inc_spend=v["inc_spend"], std_acq_cost=v["std_acq_cost"],
            w_pure_cac=v["w_pure_cac"], w_cac=v["w_cac"],
            w_m1_cm2=v["w_m1_cm2"], w_m2_12_cm2=v["w_m2_12_cm2"],
            w_clv=v["w_clv"], w_cross_cm2=v["w_cross_cm2"],
            w_cross_share_pct=round(v["w_cross_share"] * 100, 1),
            cm2_tot=v["cm2_tot"], w_ltv_cac=r2(v["w_ltv_cac"]),
            crossover_m=v["crossover_m"],
        )
        for ch, v in CH_AGG.items()
    },
    categories={
        cat: dict(
            cat_name=v["cat_name"], N=v["N"], std_acq_cost=v["std_acq_cost"],
            w_cac=v["w_cac"], w_m1_cm2=v["w_m1_cm2"], w_m2_12_cm2=v["w_m2_12_cm2"],
            w_clv=v["w_clv"], w_cross_cm2=v["w_cross_cm2"],
            w_cross_share_pct=round(v["w_cross_share"] * 100, 1),
            cm2_tot=v["cm2_tot"], w_ltv_cac=r2(v["w_ltv_cac"]),
            payback_months=v["payback"], payback_str=v["payback_str"],
            cum_curve=v["cum_curve"],
        )
        for cat, v in CAT_AGG.items()
    },
    budget_2026q1=dict(
        total_budget=Q1_TOTAL_BUDGET,
        baseline=dict(
            buyers=base_buyers_tot, blended_cac=base_wcac, total_cm2=base_cm2_tot,
            net_profit=base_net_profit, blended_ltv_cac=r2(base_ratio),
            green_budget=base_green_bud, red_budget=base_red_bud, gear_budget=base_gear_bud,
            green_share_pct=round(base_green_bud / Q1_TOTAL_BUDGET * 100, 1),
            red_share_pct=round(base_red_bud / Q1_TOTAL_BUDGET * 100, 1),
        ),
        optimal=dict(
            buyers=opt_buyers_tot, blended_cac=opt_wcac, total_cm2=opt_cm2_tot,
            net_profit=opt_net_profit, blended_ltv_cac=r2(opt_ratio),
            green_budget=opt_green_bud, red_budget=opt_red_bud, gear_budget=opt_gear_bud,
            green_share_pct=round(opt_green_bud / Q1_TOTAL_BUDGET * 100, 1),
            red_share_pct=round(opt_red_bud / Q1_TOTAL_BUDGET * 100, 1),
        ),
        delta=dict(
            buyers=opt_buyers_tot - base_buyers_tot,
            buyers_pct=round((opt_buyers_tot / base_buyers_tot - 1) * 100, 1),
            blended_cac=r2(opt_wcac - base_wcac),
            blended_cac_pct=round((opt_wcac / base_wcac - 1) * 100, 1),
            cm2=cm2_delta,
            cm2_pct=round((opt_cm2_tot / base_cm2_tot - 1) * 100, 1),
            net_profit=r2(opt_net_profit - base_net_profit),
            net_profit_pct=round((opt_net_profit / base_net_profit - 1) * 100, 1),
            ltv_cac=r2(opt_ratio - base_ratio),
        ),
        by_unit={
            r["cid"]: dict(
                base_budget=r["base_budget"], opt_budget=r["opt_budget"],
                budget_delta=r["opt_budget"] - r["base_budget"],
                unit_cap=r["unit_cap"],
                base_buyers=r["base_buyers"], opt_buyers=r["opt_buyers"],
                base_cm2=r["base_cm2"], opt_cm2=r["opt_cm2"],
                cm2_delta=r2(r["opt_cm2"] - r["base_cm2"]),
            )
            for r in BUDGET_ROWS
        },
        by_channel={
            ch: dict(
                ch_name=CH_NAME[ch], min_bound=CH_BOUNDS[ch][0], max_bound=CH_BOUNDS[ch][1],
                base_budget=sum(r["base_budget"] for r in BUDGET_ROWS if r["ch"] == ch),
                opt_budget=sum(r["opt_budget"] for r in BUDGET_ROWS if r["ch"] == ch),
                base_buyers=sum(r["base_buyers"] for r in BUDGET_ROWS if r["ch"] == ch),
                opt_buyers=sum(r["opt_buyers"] for r in BUDGET_ROWS if r["ch"] == ch),
                base_cm2=r2(sum(r["base_cm2"] for r in BUDGET_ROWS if r["ch"] == ch)),
                opt_cm2=r2(sum(r["opt_cm2"] for r in BUDGET_ROWS if r["ch"] == ch)),
            )
            for ch, *_ in CHANNELS
        },
    ),
)

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("attachments:", sorted(os.listdir(ATT)))
print("deliverables:", sorted(os.listdir(DEL)))
print("stats.json written:", os.path.join(TMP, "stats.json"))
print("KEY SUMMARY:", json.dumps({
    "audit_totals": stats["audit_totals"],
    "health_counts": stats["health_counts"],
    "crossover": {k: v for k, v in stats["crossover"].items() if k != "by_channel"},
    "budget_delta": stats["budget_2026q1"]["delta"],
}, ensure_ascii=False, indent=1))
