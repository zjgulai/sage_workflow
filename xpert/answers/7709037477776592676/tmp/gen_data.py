#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037477776592676 效果广告投放工作流 > 划分广告目标人群（P2，meta_hit=false）
场景：棉朵BloomBaby 2026年618「夏季纸尿裤+婴童洗护」巨量引擎大促人群包分层治理。
      以2026-05-20为冻结锚点，搭建RFM/LTV会员分层、核心/兴趣/竞品/排除四象限、
      12个人群包量级与新鲜度管理，并按原子级重叠明细执行排除优先+正向优先级瀑布去重。
产出：attachments/ 5份xlsx + deliverables/ 1份7-Sheet含真实Excel公式与OOXML缓存值的xlsx + tmp/stats.json
说明：原始输入为RFM会员聚合、人群包候选清单、重叠原子明细与治理规则；所有结论数字均由本脚本实算。
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import date

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037477776592676"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
COMPANY = "棉朵（上海）母婴科技有限公司"
ANCHOR = date(2026, 5, 20)
ANCHOR_S = "2026-05-20"
CAMPAIGN = "2026年618夏季纸尿裤与婴童洗护大促"
CAMPAIGN_PERIOD = "2026-05-25~2026-06-20"
PLATFORM = "巨量引擎/抖音电商千川"
CURRENCY = "CNY"
TARGET_REACH = 1000000
TARGET_DEDUPE_RATE_MAX = 0.20

# ============================================================
# 一、RFM/LTV会员分层输入（附件02）
# ============================================================
# (分层ID, 平均最近购买天数, 年均订单, 年均消费CNY, 用户数, 毛利率, 品类特征)
RFM_ROWS = [
    ("RFM01", 12, 8.4, 3860.0, 3200, 0.36, "纸尿裤囤货+洗护高复购"),
    ("RFM02", 18, 4.8, 2680.0, 4600, 0.34, "纸尿裤周期复购"),
    ("RFM03", 24, 2.6, 1760.0, 6800, 0.33, "纸尿裤+洗护交叉购买"),
    ("RFM04", 45, 4.2, 1980.0, 5400, 0.33, "囤货型高复购"),
    ("RFM05", 55, 2.4, 1180.0, 8200, 0.32, "洗护补充复购"),
    ("RFM06", 75, 2.8, 1720.0, 6100, 0.33, "高客单间隔复购"),
    ("RFM07", 82, 1.8, 940.0, 9800, 0.31, "刚需补货临期"),
    ("RFM08", 132, 2.5, 1260.0, 7400, 0.32, "流失预警高客单"),
    ("RFM09", 155, 1.6, 620.0, 12100, 0.30, "低频低客单"),
    ("RFM10", 220, 1.9, 1080.0, 8600, 0.31, "沉睡高客单"),
    ("RFM11", 310, 1.0, 260.0, 11800, 0.28, "沉睡低频低客单"),
]
RETENTION_BY_R = {5: 1.20, 4: 1.05, 3: 0.90, 2: 0.65, 1: 0.35}


def r_score(days):
    if days <= 30:
        return 5
    if days <= 60:
        return 4
    if days <= 90:
        return 3
    if days <= 180:
        return 2
    return 1


def f_score(orders):
    if orders >= 6:
        return 5
    if orders >= 4:
        return 4
    if orders >= 2:
        return 3
    if orders >= 1.5:
        return 2
    return 1


def m_score(spend):
    if spend >= 2400:
        return 5
    if spend >= 1600:
        return 4
    if spend >= 900:
        return 3
    if spend >= 300:
        return 2
    return 1


def rfm_layer(score):
    if score >= 85:
        return "RFM-S"
    if score >= 70:
        return "RFM-A"
    if score >= 55:
        return "RFM-B"
    if score >= 40:
        return "RFM-C"
    return "RFM-D"


def ltv_tier(margin):
    if margin >= 800:
        return "LTV-S"
    if margin >= 500:
        return "LTV-A"
    if margin >= 250:
        return "LTV-B"
    return "LTV-C"


RFM_CALC = []
for sid, days, orders, spend, users, margin, feature in RFM_ROWS:
    rs, fs, ms = r_score(days), f_score(orders), m_score(spend)
    score = (0.40 * rs + 0.35 * fs + 0.25 * ms) * 20
    retention = RETENTION_BY_R[rs]
    ltv_margin = spend * margin * retention
    RFM_CALC.append(dict(
        id=sid, days=days, orders=orders, spend=spend, users=users,
        margin_rate=margin, feature=feature, r=rs, f=fs, m=ms,
        retention=retention, rfm_score=round(score, 1), rfm_layer=rfm_layer(score),
        ltv_margin=round(ltv_margin, 2), ltv_tier=ltv_tier(ltv_margin),
    ))

TOTAL_CRM_USERS = sum(r["users"] for r in RFM_CALC)
RFM_LAYER_ORDER = ["RFM-S", "RFM-A", "RFM-B", "RFM-C", "RFM-D"]
LTV_ORDER = ["LTV-S", "LTV-A", "LTV-B", "LTV-C"]
rfm_dist = {}
for layer in RFM_LAYER_ORDER:
    users = sum(r["users"] for r in RFM_CALC if r["rfm_layer"] == layer)
    rfm_dist[layer] = dict(users=users, share=round(users / TOTAL_CRM_USERS, 6))
ltv_dist = {}
for tier in LTV_ORDER:
    rows = [r for r in RFM_CALC if r["ltv_tier"] == tier]
    users = sum(r["users"] for r in rows)
    value = sum(r["users"] * r["ltv_margin"] for r in rows)
    ltv_dist[tier] = dict(users=users, share=round(users / TOTAL_CRM_USERS, 6),
                          margin_value=round(value, 2),
                          avg_margin=round(value / users, 2) if users else 0)
TOTAL_LTV_MARGIN = round(sum(r["users"] * r["ltv_margin"] for r in RFM_CALC), 2)
AVG_LTV_MARGIN = round(TOTAL_LTV_MARGIN / TOTAL_CRM_USERS, 2)

# ============================================================
# 二、12个人群包候选清单（附件01/03/05）
# ============================================================
POSITIVE_ORDER = ["C01", "C02", "C03", "X01", "I01", "I03", "X02", "I02", "O01"]
EXCLUSION_ORDER = ["E02", "E01", "E03"]  # 排除原因优先级：负反馈 > 近30天已购 > 内部测试
PACK_ORDER = POSITIVE_ORDER + ["E01", "E02", "E03"]
PACKS = {
    "C01": dict(name="高LTV活跃复购会员包", quadrant="核心人群", source="CRM会员+一方交易",
                definition="LTV-S/A且最近90天内有购买的会员，叠加纸尿裤/洗护复购标签",
                source_size=28000, cadence=1, last_update=date(2026, 5, 20), min_volume=20000,
                intent="一方高价值复购", owner_score=98, note="最高优先归属"),
    "C02": dict(name="临期复购唤醒会员包", quadrant="核心人群", source="CRM会员+一方交易",
                definition="LTV-A/B且最近31~180天未复购或补货周期临期会员",
                source_size=29300, cadence=1, last_update=date(2026, 5, 19), min_volume=20000,
                intent="复购唤醒", owner_score=93, note="临近补货窗口"),
    "C03": dict(name="高客单囤货偏好会员包", quadrant="核心人群", source="CRM会员+订单明细",
                definition="M4/M5或囤货篮高客单会员，用于618大规格组合推荐",
                source_size=32500, cadence=3, last_update=date(2026, 5, 17), min_volume=20000,
                intent="高客单囤货", owner_score=88, note="与C01/C02天然重叠"),
    "X01": dict(name="竞品纸尿裤高意向购买包", quadrant="竞品人群", source="平台电商行为",
                definition="近30天竞品纸尿裤搜索、加购、购买或比价行为人群",
                source_size=104000, cadence=2, last_update=date(2026, 5, 18), min_volume=80000,
                intent="竞品高意向转化", owner_score=72, note="拉新攻坚"),
    "I01": dict(name="纸尿裤洗护深度种草加购包", quadrant="兴趣人群", source="平台内容+店铺行为",
                definition="近30天深度浏览、收藏、加购棉朵纸尿裤/洗护商品人群",
                source_size=158000, cadence=1, last_update=date(2026, 5, 19), min_volume=100000,
                intent="深度种草加购", owner_score=78, note="兴趣层最高优先"),
    "I03": dict(name="618会场与直播间高意向包", quadrant="兴趣人群", source="平台会场+直播行为",
                definition="近14天618母婴会场访问、直播间停留/商品点击/领券人群",
                source_size=220000, cadence=2, last_update=date(2026, 5, 16), min_volume=100000,
                intent="大促会场高意向", owner_score=74, note="大促时效强"),
    "X02": dict(name="竞品内容互动与搜索包", quadrant="竞品人群", source="平台内容行为",
                definition="近30天竞品母婴内容互动、搜索或测评观看人群",
                source_size=190000, cadence=3, last_update=date(2026, 5, 13), min_volume=80000,
                intent="竞品弱意向拦截", owner_score=60, note="需控制频次"),
    "I02": dict(name="泛母婴内容高互动兴趣包", quadrant="兴趣人群", source="平台内容行为",
                definition="近30天母婴育儿内容高互动但商品信号较弱人群",
                source_size=355000, cadence=3, last_update=date(2026, 5, 15), min_volume=100000,
                intent="泛母婴兴趣", owner_score=55, note="规模型拉新"),
    "O01": dict(name="泛母婴低意向浏览包", quadrant="兴趣人群", source="平台信息流行为",
                definition="近30天泛母婴内容浏览、弱互动、无明确加购信号人群",
                source_size=505000, cadence=7, last_update=date(2026, 5, 10), min_volume=100000,
                intent="低意向拓量", owner_score=40, note="最低优先级"),
    "E01": dict(name="近30天已购排除包", quadrant="排除人群", source="一方订单+平台成交",
                definition="近30天已在棉朵BloomBaby成交的用户，避免重复拉新与无效曝光",
                source_size=21000, cadence=1, last_update=date(2026, 5, 20), min_volume=0,
                intent="已购排除", owner_score=100, note="排除原因优先级2"),
    "E02": dict(name="退款投诉负反馈排除包", quadrant="排除人群", source="客服工单+售后+广告负反馈",
                definition="近90天退款、投诉、广告负反馈或高退货风险用户",
                source_size=10000, cadence=2, last_update=date(2026, 5, 14), min_volume=0,
                intent="负反馈排除", owner_score=100, note="排除原因优先级1"),
    "E03": dict(name="员工测试设备排除包", quadrant="排除人群", source="内部设备台账+测试账号",
                definition="员工、代理商测试设备、内部测试账号与异常调试设备",
                source_size=3000, cadence=7, last_update=date(2026, 5, 18), min_volume=0,
                intent="内部排除", owner_score=100, note="排除原因优先级3"),
}

# ============================================================
# 三、重叠原子明细（附件04，平台匹配后设备/人群计数）
# ============================================================
ATOMS = []


def add_atom(pos, exc, users):
    ATOMS.append(dict(pos=frozenset(pos), exc=frozenset(exc), users=users))


# 无排除的正向独占与重叠原子。
for pos, users in [
    (("C01",), 14000), (("C02",), 16000), (("C03",), 9000), (("X01",), 46000),
    (("I01",), 70000), (("I03",), 115000), (("X02",), 92000), (("I02",), 205000),
    (("O01",), 360000),
    (("C01", "C02"), 2800), (("C01", "C03"), 3200), (("C02", "C03"), 2500),
    (("C01", "X01"), 600), (("C02", "X01"), 900), (("C03", "X01"), 3800),
    (("C01", "I01"), 500), (("C02", "I01"), 800), (("C03", "I01"), 1200),
    (("X01", "I01"), 7500), (("C01", "I03"), 400), (("C02", "I03"), 600),
    (("C03", "I03"), 1000), (("X01", "I03"), 6000), (("I01", "I03"), 12000),
    (("C03", "X02"), 1500), (("X01", "X02"), 9000), (("I01", "X02"), 6500),
    (("I03", "X02"), 10000), (("C01", "I02"), 300), (("C02", "I02"), 500),
    (("C03", "I02"), 800), (("X01", "I02"), 5000), (("I01", "I02"), 8000),
    (("I03", "I02"), 15000), (("X02", "I02"), 18000), (("C03", "O01"), 2000),
    (("X01", "O01"), 4000), (("I01", "O01"), 5000), (("I03", "O01"), 8000),
    (("X02", "O01"), 7000), (("I02", "O01"), 22000),
    (("C01", "C03", "I01"), 700), (("C02", "C03", "I03"), 600),
    (("X01", "I01", "I03"), 3500), (("X01", "I01", "X02"), 2000),
    (("I01", "I03", "I02"), 6000), (("I01", "X02", "I02"), 2500),
    (("I03", "X02", "I02"), 4500), (("X02", "I02", "O01"), 8000),
    (("I01", "I03", "O01"), 3000), (("I01", "I03", "I02", "O01"), 2500),
]:
    add_atom(pos, (), users)

# 含排除包的原子。排除包可以与正向包、其他排除包重叠。
for pos, exc, users in [
    (("C01",), ("E01",), 2200), (("C01", "C03"), ("E01",), 900),
    (("C01", "C02"), ("E01",), 500), (("C02",), ("E01",), 700),
    (("C03",), ("E01",), 1400), (("X01",), ("E01",), 300),
    (("X01", "I01"), ("E01",), 800), (("I01",), ("E01",), 1200),
    (("I01", "I03"), ("E01",), 1100), (("I03",), ("E01",), 1800),
    (("I02",), ("E01",), 1000), (("I02", "O01"), ("E01",), 1300),
    (("O01",), ("E01",), 600), ((), ("E01",), 5000),
    (("C01",), ("E02",), 300), (("C02",), ("E02",), 200),
    (("C03",), ("E02",), 500), (("X01",), ("E02",), 900),
    (("I01",), ("E02",), 700), (("I03",), ("E02",), 800),
    (("X02",), ("E02",), 600), (("I02",), ("E02",), 1200),
    (("O01",), ("E02",), 1400), ((), ("E02",), 2000),
    (("C03",), ("E01", "E02"), 200), (("I03",), ("E01", "E02"), 150),
    ((), ("E01", "E02"), 250),
    (("C01",), ("E03",), 100), (("X01",), ("E03",), 200),
    (("I01",), ("E03",), 150), (("I03",), ("E03",), 250),
    (("I02",), ("E03",), 400), (("O01",), ("E03",), 500),
    ((), ("E03",), 1200),
]:
    add_atom(pos, exc, users)


def positive_owner(pos_set):
    return min(pos_set, key=lambda p: POSITIVE_ORDER.index(p))


def exclusion_owner(exc_set):
    return min(exc_set, key=lambda e: EXCLUSION_ORDER.index(e))


# 实算：包原始规模、排除重叠、正向可投递规模、瀑布归属。
pack_calc = {p: dict(raw_size=0, targetable_size=0, assigned=0, excluded_overlap=0) for p in PACK_ORDER}
union_positive = 0
union_exclusion = 0
union_positive_exclusion = 0
targetable_union = 0
total_unique_ids = 0
exclusion_reason_count = defaultdict(int)
multiplicity_dist = defaultdict(int)
assignment_atoms = []

for atom in ATOMS:
    pos, exc, users = atom["pos"], atom["exc"], atom["users"]
    total_unique_ids += users
    for p in pos:
        pack_calc[p]["raw_size"] += users
    for e in exc:
        pack_calc[e]["raw_size"] += users
    if pos:
        union_positive += users
    if exc:
        union_exclusion += users
        exclusion_reason_count[exclusion_owner(exc)] += users
    if pos and exc:
        union_positive_exclusion += users
    if pos and not exc:
        targetable_union += users
        multiplicity_dist[len(pos)] += users
        owner = positive_owner(pos)
        pack_calc[owner]["assigned"] += users
        assignment_atoms.append((pos, users, owner))
        for p in pos:
            pack_calc[p]["targetable_size"] += users
    elif pos and exc:
        for p in pos:
            pack_calc[p]["excluded_overlap"] += users

for p in POSITIVE_ORDER:
    pack_calc[p]["overlap_removed"] = pack_calc[p]["targetable_size"] - pack_calc[p]["assigned"]
    pack_calc[p]["retention_rate"] = round(pack_calc[p]["assigned"] / pack_calc[p]["targetable_size"], 6)
for e in ["E01", "E02", "E03"]:
    pack_calc[e]["targetable_size"] = 0
    pack_calc[e]["assigned"] = 0
    pack_calc[e]["overlap_removed"] = 0
    pack_calc[e]["retention_rate"] = 0

# 双人包目标态重叠矩阵（不含排除包成员）。
pair_overlap = defaultdict(int)
for atom in ATOMS:
    if atom["exc"]:
        continue
    ps = sorted(atom["pos"], key=lambda p: POSITIVE_ORDER.index(p))
    for i in range(len(ps)):
        for j in range(i + 1, len(ps)):
            pair_overlap[(ps[i], ps[j])] += atom["users"]

# 新鲜度、匹配率、量级状态与动作。
for p, meta in PACKS.items():
    lag = (ANCHOR - meta["last_update"]).days
    overdue = max(0, lag - meta["cadence"])
    if overdue == 0:
        freshness = "新鲜"
    elif overdue <= 3:
        freshness = "预警"
    else:
        freshness = "过期"
    calc = pack_calc[p]
    match_rate = calc["raw_size"] / meta["source_size"]
    meta_calc = dict(meta)
    meta_calc.update(calc)
    meta_calc.update(dict(
        lag=lag, overdue=overdue, freshness=freshness,
        match_rate=match_rate,
    ))
    if p in POSITIVE_ORDER:
        shortfall = max(0, meta["min_volume"] - calc["assigned"])
        volume_status = "量级达标" if shortfall == 0 else "低于独立量级"
        if freshness == "过期":
            action = "冻结使用，完成全量刷新并重生 overlap snapshot 后再投放"
        elif shortfall > 0:
            action = "不作独立计划，合并进同象限高优计划，保留标签归属"
        elif freshness == "预警":
            action = "24小时内增量刷新后再放量"
        elif match_rate < 0.85:
            action = "匹配率低于85%，用平台原生兴趣标签补足后再放量"
        else:
            action = "可进入排期"
    else:
        shortfall = 0
        volume_status = "排除包不考核独立量级"
        if freshness == "过期":
            action = "阻断上线：排除包必须全量刷新后才能开启任何正向投放"
        elif freshness == "预警":
            action = "上线前完成增量刷新"
        else:
            action = "可作为投放排除条件"
    meta_calc.update(dict(shortfall=shortfall, volume_status=volume_status, action=action))
    pack_calc[p] = meta_calc

positive_memberships_targetable = sum(pack_calc[p]["targetable_size"] for p in POSITIVE_ORDER)
positive_memberships_raw = sum(pack_calc[p]["raw_size"] for p in POSITIVE_ORDER)
overlap_removed_total = sum(pack_calc[p]["overlap_removed"] for p in POSITIVE_ORDER)
dedupe_rate = overlap_removed_total / positive_memberships_targetable
exclusion_only = union_exclusion - union_positive_exclusion
assigned_by_quadrant = {
    "核心人群": sum(pack_calc[p]["assigned"] for p in ["C01", "C02", "C03"]),
    "竞品人群": sum(pack_calc[p]["assigned"] for p in ["X01", "X02"]),
    "兴趣人群": sum(pack_calc[p]["assigned"] for p in ["I01", "I03", "I02", "O01"]),
    "排除人群": union_exclusion,
}
raw_memberships_by_quadrant = {
    "核心人群": sum(pack_calc[p]["raw_size"] for p in ["C01", "C02", "C03"]),
    "竞品人群": sum(pack_calc[p]["raw_size"] for p in ["X01", "X02"]),
    "兴趣人群": sum(pack_calc[p]["raw_size"] for p in ["I01", "I03", "I02", "O01"]),
    "排除人群": sum(pack_calc[p]["raw_size"] for p in ["E01", "E02", "E03"]),
}
quadrant_pack_count = {"核心人群": 3, "兴趣人群": 4, "竞品人群": 2, "排除人群": 3}

# 同人归属判例（附件04提供成员关系，deliverable给出裁决）。
CASES = [
    ("U001", "C01+C03+I01", "", "C01", "排除为空；正向优先级C01(1)高于C03(3)、I01(5)", 700),
    ("U002", "C02+C03+I03", "", "C02", "排除为空；C02(2)高于C03(3)、I03(6)", 600),
    ("U003", "X01+I01+I03", "", "X01", "排除为空；X01(4)高于I01(5)、I03(6)", 3500),
    ("U004", "I01+I03+I02+O01", "", "I01", "排除为空；I01(5)高于I03(6)、I02(8)、O01(9)", 2500),
    ("U005", "X02+I02+O01", "", "X02", "排除为空；X02(7)高于I02(8)、O01(9)", 8000),
    ("U006", "I02+O01", "", "I02", "排除为空；I02(8)高于O01(9)", 22000),
    ("U007", "C01+C03", "E01", "排除：E01", "排除优先于一切正向归属；E01为近30天已购", 900),
    ("U008", "C03", "E01+E02", "排除：E02", "排除优先；多排除原因中E02负反馈优先于E01已购", 200),
    ("U009", "", "E01", "排除：E01", "仅在近30天已购排除包，不进入任何正向人群", 5000),
    ("U010", "I03", "E01+E02", "排除：E02", "排除优先；E02负反馈优先于E01已购，I03不得投放", 150),
]

# ============================================================
# 四、样式与公式缓存工具
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
        cell.value = val[0]
        FORMULA_CACHE[(ws.title, f"{get_column_letter(col)}{row}")] = val[1]
    else:
        cell.value = val
    cell.border = THIN
    if fmt:
        cell.number_format = fmt
    if bold:
        cell.font = HDR_FONT if fill else Font(bold=True)
    if fill:
        cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center",
                               horizontal="right" if fmt else "left")
    return cell


def table(ws, start_row, headers, rows, fmts=None, widths=None, title=None,
          notes=None, bold_last=False):
    r = start_row
    if title:
        ws.cell(row=r, column=1, value=title).font = TITLE_FONT
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(headers))
        r += 2
    for c, h in enumerate(headers, 1):
        put(ws, r, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[r].height = 30
    for ri, row in enumerate(rows, 1):
        rr = r + ri
        for c, v in enumerate(row, 1):
            fmt = fmts.get(c) if fmts else None
            put(ws, rr, c, v, fmt=fmt, bold=(bold_last and ri == len(rows)))
    if widths:
        autowidth(ws, widths)
    if notes:
        nr = r + len(rows) + 1
        for n in notes:
            ws.cell(row=nr, column=1, value=n).font = NOTE_FONT
            ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=len(headers))
            nr += 1
    wrap_all(ws)
    return r + len(rows)


def save_with_cache(wb, path):
    wb.save(path)
    if not FORMULA_CACHE:
        return
    NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", NS)
    with zipfile.ZipFile(path, "r") as zin:
        files = {n: zin.read(n) for n in zin.namelist()}
    wb_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib["Target"].lstrip("/")
        rid_to_target[rel.attrib["Id"]] = tgt if tgt.startswith("xl/") else "xl/" + tgt
    sheet_to_xml = {}
    for s_el in wb_root.iter(f"{{{NS}}}sheet"):
        sheet_to_xml[s_el.attrib["name"]] = rid_to_target[s_el.attrib[f"{{{R_NS}}}id"]]
    by_xml = defaultdict(dict)
    for (sname, coord), cval in FORMULA_CACHE.items():
        by_xml[sheet_to_xml[sname]][coord] = cval
    for xml_path, cmap in by_xml.items():
        root = ET.fromstring(files[xml_path])
        for c_el in root.iter(f"{{{NS}}}c"):
            ref = c_el.attrib.get("r")
            if ref in cmap:
                val = cmap[ref]
                if isinstance(val, str):
                    c_el.attrib["t"] = "str"
                else:
                    c_el.attrib.pop("t", None)
                v_el = c_el.find(f"{{{NS}}}v")
                if v_el is None:
                    v_el = ET.SubElement(c_el, f"{{{NS}}}v")
                v_el.text = str(val)
        files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for n, c in files.items():
            zout.writestr(n, c)
    FORMULA_CACHE.clear()


NUM = '#,##0'
NUM1 = '#,##0.0'
PCT1 = '0.0%'
PCT2 = '0.00%'
CNY = '#,##0'
DATEFMT = 'yyyy-mm-dd'

print("=== 核心实算 ===")
print("CRM users", TOTAL_CRM_USERS, "LTV margin", TOTAL_LTV_MARGIN, "avg", AVG_LTV_MARGIN)
print("unique universe", total_unique_ids, "positive union", union_positive,
      "targetable union", targetable_union, "overlap removed", overlap_removed_total,
      "dedupe rate", round(dedupe_rate * 100, 2))
print("quadrant assigned", assigned_by_quadrant)
for p in PACK_ORDER:
    c = pack_calc[p]
    print(p, c["raw_size"], c["targetable_size"], c["assigned"], c["overlap_removed"], c["freshness"])

# ============================================================
# 五、附件01 投放任务与人群包候选清单
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "投放任务背景"
table(ws, 1,
      ["项目", "内容"],
      [
       ["品牌主体", f"{ENTITY} / {COMPANY}"],
       ["项目", CAMPAIGN],
       ["治理冻结锚点", ANCHOR_S],
       ["投放周期", CAMPAIGN_PERIOD],
       ["投放平台", PLATFORM],
       ["币种", "全部金额为CNY；本题核心产出为人群治理，不进行预算编制"],
       ["业务目标", "在不重复曝光、不误投排除人群的前提下，完成618大促核心/兴趣/竞品/排除四象限人群包分层、量级与新鲜度治理、同人重叠去重归属"],
       ["目标可投递唯一触达", f">={TARGET_REACH:,}人"],
       ["重叠去重率警戒线", f"<={TARGET_DEDUPE_RATE_MAX*100:.0f}%（目标态正向包成员资格去重口径）"],
       ["核心约束", "排除人群优先于一切正向人群；同一用户多包命中时按SEG-05唯一归属；过期排除包阻断上线"],
       ["交付对象", "广告投放经理、投放运营专员、增长经理、广告数据分析师"],
      ],
      widths=[22, 110],
      title=f"{ENTITY} · 附件01 {CAMPAIGN}投放任务背景（锚点{ANCHOR_S}）",
      notes=["口径：人群包计数均为平台匹配后的去重身份数；重叠归属以附件04原子明细为唯一权威输入。"])
ws2 = wb.create_sheet("候选人群包清单")
pack_rows = []
for p in PACK_ORDER:
    m = PACKS[p]
    c = pack_calc[p]
    pack_rows.append([p, m["name"], m["quadrant"], m["source"], m["definition"],
                      m["source_size"], c["raw_size"], round(c["match_rate"], 4),
                      m["last_update"].isoformat(), m["cadence"], c["lag"], c["overdue"], c["freshness"]])
table(ws2, 1,
      ["包ID", "人群包名称", "四象限", "来源", "业务定义", "源系统人数", "平台匹配人数", "匹配率", "最近更新日", "要求更新周期(天)", "滞后天数", "超期天数", "新鲜度"],
      pack_rows,
      fmts={6: NUM, 7: NUM, 8: PCT1, 9: '@', 10: NUM, 11: NUM, 12: NUM},
      widths=[8, 26, 12, 22, 56, 13, 13, 10, 13, 14, 10, 10, 10],
      title=f"{ENTITY} · 附件01 候选人群包清单（12包：核心3/兴趣4/竞品2/排除3）",
      notes=["说明：平台匹配人数由附件04原子明细汇总复算；匹配率=平台匹配人数/源系统人数；新鲜度按SEG-06由锚点日期、最近更新日与要求更新周期实算。"])
ws3 = wb.create_sheet("数据源授权口径")
table(ws3, 1,
      ["数据源", "授权状态", "可用字段", "限制"],
      [
       ["CRM会员与订单", "已完成一方授权与隐私评审", "会员ID哈希、最近购买、订单频次、消费额、品类偏好", "仅用于棉朵BloomBaby自营投放，不出仓"],
       ["平台电商行为", "平台内可用", "搜索、加购、购买、比价、会场行为", "不可导出明文，仅在平台内圈选"],
       ["平台内容行为", "平台内可用", "内容互动、直播停留、商品点击、领券", "竞品词定向需遵守平台审核"],
       ["客服售后与负反馈", "已完成内部授权", "退款、投诉、广告负反馈、高退货风险", "必须作为强排除，不得降级"],
       ["员工与测试设备", "内部台账", "员工设备、测试账号、代理商调试设备", "全周期排除"],
      ],
      widths=[22, 26, 56, 48],
      title=f"{ENTITY} · 附件01 数据源授权与可用字段",
      notes=["合规口径：所有人群均使用哈希化身份或平台内标签，不处理明文手机号；排除包优先级高于商业转化目标。"])
wb.save(os.path.join(ATT, "附件01_618投放任务与人群包候选清单.xlsx"))
print("att01 done")

# ============================================================
# 六、附件02 RFM与LTV会员分层明细
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "RFM分层明细"
rfm_rows = []
for r in RFM_CALC:
    rfm_rows.append([r["id"], r["feature"], r["days"], r["orders"], r["spend"], r["users"],
                     r["margin_rate"], r["retention"], r["r"], r["f"], r["m"],
                     r["rfm_score"], r["rfm_layer"], r["ltv_margin"], r["ltv_tier"]])
table(ws, 1,
      ["分层ID", "品类特征", "平均最近购买天数", "年均订单", "年均消费CNY", "用户数", "毛利率", "留存系数", "R分", "F分", "M分", "RFM综合分", "RFM层", "预测12月LTV毛利CNY", "LTV层"],
      rfm_rows,
      fmts={3: NUM1, 4: NUM1, 5: CNY, 6: NUM, 7: PCT1, 8: '0.00', 12: NUM1, 14: CNY},
      widths=[10, 28, 14, 10, 13, 10, 10, 10, 7, 7, 7, 11, 10, 17, 10],
      title=f"{ENTITY} · 附件02 CRM会员RFM/LTV分层明细（12个月交易窗口）",
      notes=["口径：R/F/M单项分按SEG-03分箱；RFM综合分=(0.40R+0.35F+0.25M)×20；预测12月LTV毛利=年均消费×毛利率×留存系数；留存系数由R分映射。"])
ws2 = wb.create_sheet("分层汇总")
summary_rows = []
for layer in RFM_LAYER_ORDER:
    d = rfm_dist[layer]
    summary_rows.append(["RFM层", layer, d["users"], round(d["share"], 4), "—", "—"])
for tier in LTV_ORDER:
    d = ltv_dist[tier]
    summary_rows.append(["LTV层", tier, d["users"], round(d["share"], 4), round(d["margin_value"], 2), round(d["avg_margin"], 2)])
table(ws2, 1,
      ["分层体系", "层级", "用户数", "用户占比", "预测12月LTV毛利总额CNY", "人均预测LTV毛利CNY"],
      summary_rows,
      fmts={3: NUM, 4: PCT1, 5: CNY, 6: CNY},
      widths=[12, 10, 12, 10, 22, 20],
      title=f"{ENTITY} · 附件02 RFM与LTV分布汇总（CRM用户{TOTAL_CRM_USERS:,}人）",
      notes=[f"汇总：预测12月LTV毛利总额{TOTAL_LTV_MARGIN:,.2f}元，人均{AVG_LTV_MARGIN:,.2f}元；RFM层反映行为活性，LTV层反映未来毛利价值，两者不得互相替代。"])
ws3 = wb.create_sheet("口径参数")
table(ws3, 1,
      ["参数", "取值", "说明"],
      [
       ["R分箱", "R5≤30天；R4=31~60天；R3=61~90天；R2=91~180天；R1>180天", "最近购买越近分越高"],
       ["F分箱", "F5≥6单；F4=4~5.9单；F3=2~3.9单；F2=1.5~1.9单；F1<1.5单", "按12个月年均订单"],
       ["M分箱", "M5≥2400元；M4=1600~2399.99；M3=900~1599.99；M2=300~899.99；M1<300", "按12个月消费额"],
       ["RFM权重", "0.40R+0.35F+0.25M，乘20转为百分制", "大促复购场景最近性权重最高"],
       ["RFM层阈值", "RFM-S≥85；A≥70；B≥55；C≥40；D<40", "行为活性分层"],
       ["留存系数", "R5=1.20；R4=1.05；R3=0.90；R2=0.65；R1=0.35", "用于预测12月LTV毛利"],
       ["LTV层阈值", "LTV-S≥800元；A=500~799.99；B=250~499.99；C<250", "未来毛利价值分层"],
      ],
      widths=[16, 70, 52],
      title=f"{ENTITY} · 附件02 RFM/LTV口径参数",
      notes=["注意：本题RFM-S人数与LTV-S人数恰好均为7,800人，但两套阈值定义不同；不得因人数相同就把RFM层替代LTV价值判断。"])
wb.save(os.path.join(ATT, "附件02_RFM与LTV会员分层明细.xlsx"))
print("att02 done")

# ============================================================
# 七、附件03 行为信号与竞品兴趣数据
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "行为信号明细"
sig_rows = []
for p in POSITIVE_ORDER:
    m = PACKS[p]
    c = pack_calc[p]
    sig_rows.append([p, m["name"], m["quadrant"], m["intent"], m["source"],
                     m["definition"], m["owner_score"], c["raw_size"]])
table(ws, 1,
      ["包ID", "人群包", "象限", "信号类型", "来源", "行为定义", "数据主权分", "平台匹配人数"],
      sig_rows,
      fmts={7: NUM, 8: NUM},
      widths=[8, 26, 12, 20, 22, 62, 12, 14],
      title=f"{ENTITY} · 附件03 行为信号与候选人群明细",
      notes=["数据主权分用于解释优先级设计：一方CRM与交易信号高于平台行为信号；商业优先级仍必须严格按SEG-05固定顺序执行。"])
ws2 = wb.create_sheet("竞品信号与合规")
table(ws2, 1,
      ["竞品包", "可用信号", "窗口", "合规约束", "使用边界"],
      [
       ["X01 竞品纸尿裤高意向购买包", "竞品纸尿裤搜索、加购、购买、比价行为", "近30天", "仅使用平台内聚合标签，不接收竞品用户明文清单", "可用于竞品转化广告，不得出现诋毁竞品素材"],
       ["X02 竞品内容互动与搜索包", "竞品母婴内容互动、搜索、测评观看", "近30天", "内容行为为弱归因信号，需频控", "优先级低于X01和强商品行为I01/I03"],
       ["排除与竞品重叠", "已购/负反馈/内部设备优先排除", "实时~90天", "排除不因竞品转化价值而豁免", "任何情况下排除优先"],
      ],
      widths=[28, 48, 14, 52, 48],
      title=f"{ENTITY} · 附件03 竞品兴趣信号与合规边界",
      notes=["竞品人群只使用平台内合规标签；本题不出现竞品品牌实名，不使用第三方违规名单。"])
ws3 = wb.create_sheet("触达质量基准")
table(ws3, 1,
      ["指标", "阈值", "适用范围", "处置"],
      [
       ["平台匹配率", ">=85%", "全部上传/圈选包", "低于85%需用平台原生标签补足或检查源身份质量"],
       ["核心人群独立量级", ">=20,000人", "核心人群", "低于阈值不独立建计划，合并投放但保留标签归属"],
       ["竞品人群独立量级", ">=80,000人", "竞品人群", "低于阈值与相近竞品包合并"],
       ["兴趣人群独立量级", ">=100,000人", "兴趣人群", "低于阈值合并或暂停拓量"],
       ["CRM种子包", ">=2,000人", "CRM上传种子", "低于阈值不得做lookalike"],
       ["排除包新鲜度", "不得过期", "全部排除包", "任一关键排除包过期即阻断上线"],
      ],
      widths=[24, 18, 28, 66],
      title=f"{ENTITY} · 附件03 触达质量与独立量级基准",
      notes=["量级阈值使用去重后归属人数，不使用原始包规模；否则会被高优包挤占导致计划冷启动失败。"])
wb.save(os.path.join(ATT, "附件03_行为信号与竞品兴趣数据.xlsx"))
print("att03 done")

# ============================================================
# 八、附件04 人群包重叠矩阵与同人判例
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "重叠原子明细"
atom_rows = []
for i, atom in enumerate(ATOMS, 1):
    pos_s = "+".join(sorted(atom["pos"], key=lambda p: POSITIVE_ORDER.index(p))) if atom["pos"] else "—"
    exc_s = "+".join(sorted(atom["exc"], key=lambda e: EXCLUSION_ORDER.index(e))) if atom["exc"] else "—"
    atom_rows.append([f"A{i:03d}", pos_s, exc_s, len(atom["pos"]), atom["users"]])
table(ws, 1,
      ["原子ID", "正向包成员关系", "排除包成员关系", "正向包数量", "平台匹配人数"],
      atom_rows,
      fmts={4: NUM, 5: NUM},
      widths=[10, 34, 22, 12, 14],
      title=f"{ENTITY} · 附件04 人群包重叠原子明细（平台匹配后身份计数）",
      notes=["口径：每一行是一个互不重叠的身份原子；同一原子可命中多个正向包或多个排除包。SEG-08要求按原子执行排除优先+正向优先级瀑布去重，禁止仅用两两重叠矩阵近似。"])
ws2 = wb.create_sheet("双人包目标态重叠矩阵")
mat_rows = []
for a in POSITIVE_ORDER:
    row = [a]
    for b in POSITIVE_ORDER:
        row.append("—" if a == b else pair_overlap.get((min(a, b, key=lambda x: POSITIVE_ORDER.index(x)), max(a, b, key=lambda x: POSITIVE_ORDER.index(x))), 0))
    mat_rows.append(row)
table(ws2, 1,
      ["包ID"] + POSITIVE_ORDER,
      mat_rows,
      fmts={c: NUM for c in range(2, 11)},
      widths=[9] + [10] * 9,
      title=f"{ENTITY} · 附件04 双人包目标态重叠矩阵（不含排除包成员）",
      notes=["说明：矩阵用于识别高风险重叠，但不能单独完成精确去重；三重/四重命中会在多对双人重叠中重复计数，精确归属必须回到「重叠原子明细」。"])
ws3 = wb.create_sheet("同人归属判例")
case_rows = [[cid, pos or "—", exc or "—", atom_n, "待判定"] for cid, pos, exc, _owner, _reason, atom_n in CASES]
table(ws3, 1,
      ["用户案例", "正向包命中", "排除包命中", "同类原子人数", "归属判定"],
      case_rows,
      fmts={4: NUM},
      widths=[12, 32, 20, 14, 20],
      title=f"{ENTITY} · 附件04 同人多包归属判例输入",
      notes=["要求：按SEG-05先判排除，再按正向包优先级C01>C02>C03>X01>I01>I03>X02>I02>O01判定唯一归属；判例答案见交付物。"])
wb.save(os.path.join(ATT, "附件04_人群包重叠矩阵与同人判例.xlsx"))
print("att04 done")

# ============================================================
# 九、附件05 人群包治理规则与优先级口径
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "治理规则"
table(ws, 1,
      ["规则编号", "规则名称", "口径", "执行要求"],
      [
       ["SEG-01", "场景锚点", f"冻结锚点{ANCHOR_S}；投放周期{CAMPAIGN_PERIOD}；平台={PLATFORM}；币种CNY", "所有新鲜度与快照均以锚点日计算"],
       ["SEG-02", "四象限定义", "核心=一方会员/交易价值；兴趣=棉朵商品或大促行为兴趣；竞品=竞品购买/内容信号；排除=已购/负反馈/内部测试", "每包只能有一个主象限"],
       ["SEG-03", "RFM评分", "R/F/M按附件02分箱；综合分=(0.40R+0.35F+0.25M)×20；S≥85/A≥70/B≥55/C≥40/D<40", "行为活性分层，不替代价值分层"],
       ["SEG-04", "LTV分层", "预测12月LTV毛利=年均消费×毛利率×留存系数；S≥800/A≥500/B≥250/C<250元", "用于核心人群价值排序"],
       ["SEG-05", "归属优先级", "排除优先于一切正向；排除原因E02>E01>E03；正向C01>C02>C03>X01>I01>I03>X02>I02>O01", "同一用户只能归属一个最终包或一个主排除原因"],
       ["SEG-06", "新鲜度", "滞后=锚点日-最近更新日；超期=max(0,滞后-要求周期)；超期0=新鲜，1~3天=预警，>=4天=过期", "过期正向包冻结；过期排除包阻断上线"],
       ["SEG-07", "独立量级", "核心>=20,000；竞品>=80,000；兴趣>=100,000，均按去重后归属人数判定", "低于阈值不独立建计划"],
       ["SEG-08", "重叠去重", "以附件04原子明细为准：先移除任一排除包命中，再按SEG-05正向优先级瀑布归属", "禁止用两两重叠矩阵直接加减近似"],
       ["SEG-09", "匹配率", "平台匹配率=平台匹配人数/源系统人数；目标>=85%", "低于85%需补足原生标签或检查身份质量"],
       ["SEG-10", "上线门禁", "任一关键排除包过期或缺失即阻断上线；预警包须24小时内增量刷新后放量", "新鲜度门禁优先于量级达标"],
       ["SEG-11", "配比口径", "四象限唯一身份配比=最终归属人数/总唯一身份数；排除人群也计入分母", "同时列示正向可投递配比，避免混淆"],
       ["SEG-12", "合规", "只使用哈希化一方身份或平台内标签；不明文导出、不接收竞品用户明文清单", "合规违规一票否决"],
      ],
      widths=[10, 18, 82, 56],
      title=f"{ENTITY} · 附件05 人群包治理规则SEG-01~12（2026-05-20版）",
      notes=["本规则表是交付物所有判定的唯一口径来源；如业务经验与规则冲突，以规则为准并记录例外审批。"])
ws2 = wb.create_sheet("优先级矩阵")
prio_rows = [[0, "E02 退款投诉负反馈排除包", "排除人群", "排除原因1", "最高优先级，先排除"],
             [1, "E01 近30天已购排除包", "排除人群", "排除原因2", "防止重复拉新"],
             [2, "E03 员工测试设备排除包", "排除人群", "排除原因3", "内部流量不计量"]]
for i, p in enumerate(POSITIVE_ORDER, 1):
    prio_rows.append([i, f"{p} {PACKS[p]['name']}", PACKS[p]["quadrant"], f"正向优先级{i}", "排除为空时按此顺序唯一归属"])
table(ws2, 1,
      ["顺序", "对象", "象限", "优先级类型", "说明"],
      prio_rows,
      widths=[8, 42, 12, 18, 60],
      title=f"{ENTITY} · 附件05 排除与正向归属优先级矩阵",
      notes=["表中顺序不是投放预算排序，而是同人多包命中时的唯一归属顺序；投放顺序还需叠加新鲜度、量级和素材匹配。"])
ws3 = wb.create_sheet("量级与新鲜度阈值")
vf_rows = []
for p in PACK_ORDER:
    m = PACKS[p]
    vf_rows.append([p, m["name"], m["quadrant"], m["min_volume"] if p in POSITIVE_ORDER else "—",
                    m["cadence"], "过期阻断" if p.startswith("E") else "过期冻结", m["note"]])
table(ws3, 1,
      ["包ID", "人群包", "象限", "独立量级阈值", "要求更新周期(天)", "过期处置", "备注"],
      vf_rows,
      widths=[8, 30, 12, 15, 15, 16, 42],
      title=f"{ENTITY} · 附件05 量级阈值与新鲜度要求",
      notes=["排除包不考核独立量级，但考核更新时效；E02过期属于全局阻断项。"])
wb.save(os.path.join(ATT, "附件05_人群包治理规则与优先级口径.xlsx"))
print("att05 done")

# ============================================================
# 十、deliverable《618大促人群包分层治理与投放优先级表.xlsx》7 sheets
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()

# ---- Sheet1 分层结论总表 ----
ws = wb.active
ws.title = "分层结论总表"
summary_rows = [
    ["治理对象", f"{CAMPAIGN}；平台={PLATFORM}；锚点={ANCHOR_S}；周期={CAMPAIGN_PERIOD}", "SEG-01"],
    ["人群包总数", f"{len(PACK_ORDER)}个（核心{quadrant_pack_count['核心人群']}、兴趣{quadrant_pack_count['兴趣人群']}、竞品{quadrant_pack_count['竞品人群']}、排除{quadrant_pack_count['排除人群']}）", "附件01"],
    ["CRM会员样本", f"{TOTAL_CRM_USERS:,}人；预测12月LTV毛利总额{TOTAL_LTV_MARGIN:,.2f}元，人均{AVG_LTV_MARGIN:,.2f}元", "附件02"],
    ["LTV分层分布", "；".join(f"{t}{ltv_dist[t]['users']:,}人/{ltv_dist[t]['share']*100:.2f}%" for t in LTV_ORDER), "SEG-04"],
    ["RFM分层分布", "；".join(f"{l}{rfm_dist[l]['users']:,}人/{rfm_dist[l]['share']*100:.2f}%" for l in RFM_LAYER_ORDER), "SEG-03"],
    ["平台匹配后总唯一身份", f"{total_unique_ids:,}人", "附件04原子求和"],
    ["正向包唯一身份（含被排除）", f"{union_positive:,}人", "附件04原子求和"],
    ["排除包唯一身份", f"{union_exclusion:,}人；其中与正向重叠{union_positive_exclusion:,}人、仅排除{exclusion_only:,}人", "SEG-05"],
    ["最终可投递唯一触达", f"{targetable_union:,}人（目标>={TARGET_REACH:,}，达标）", "SEG-08"],
    ["重叠去重", f"目标态正向成员资格{positive_memberships_targetable:,}人次，最终唯一{targetable_union:,}人，去重{overlap_removed_total:,}人次，去重率{dedupe_rate*100:.2f}%", "SEG-08"],
    ["多重命中结构", f"单包{multiplicity_dist[1]:,}人/{multiplicity_dist[1]/targetable_union*100:.2f}%；双包{multiplicity_dist[2]:,}人/{multiplicity_dist[2]/targetable_union*100:.2f}%；三包{multiplicity_dist[3]:,}人/{multiplicity_dist[3]/targetable_union*100:.2f}%；四包{multiplicity_dist[4]:,}人/{multiplicity_dist[4]/targetable_union*100:.2f}%", "附件04"],
    ["四象限唯一身份配比", "；".join(f"{q}{assigned_by_quadrant[q]:,}人/{assigned_by_quadrant[q]/total_unique_ids*100:.2f}%" for q in ["核心人群", "竞品人群", "兴趣人群", "排除人群"]), "SEG-11"],
    ["新鲜度门禁", "E02过期4天为全局阻断项；X02过期4天冻结；I03/I02/O01预警需24小时内增量刷新", "SEG-06/10"],
    ["量级判例", f"C03去重后归属{pack_calc['C03']['assigned']:,}人，低于核心独立阈值20,000人，缺口{pack_calc['C03']['shortfall']:,}人；不独立建计划", "SEG-07"],
    ["上线结论", "人群架构与去重结果可用于排期，但必须先生效E02/X02全量刷新并完成I03/I02/O01增量刷新；未刷新前不得正式放量", "SEG-10"],
]
table(ws, 1,
      ["结论项", "结论", "依据"],
      summary_rows,
      widths=[24, 112, 26],
      title=f"{ENTITY} · {CAMPAIGN}人群包分层治理结论总表（锚点{ANCHOR_S}）",
      notes=["本表全部数字可由附件01~05按SEG规则独立复算；配比分母与去重口径见Sheet5。"])

# ---- Sheet2 RFM_LTV分层 ----
ws = wb.create_sheet("RFM_LTV分层")
headers = ["分层ID", "品类特征", "最近购买天数", "年均订单", "年均消费", "用户数", "毛利率", "留存系数", "R分", "F分", "M分", "RFM综合分", "RFM层", "预测12月LTV毛利", "LTV层"]
for c, h in enumerate(headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
start = 4
for i, r in enumerate(RFM_CALC):
    rr = start + i
    vals = [r["id"], r["feature"], r["days"], r["orders"], r["spend"], r["users"], r["margin_rate"], r["retention"]]
    for c, v in enumerate(vals, 1):
        put(ws, rr, c, v, fmt={3: NUM1, 4: NUM1, 5: CNY, 6: NUM, 7: PCT1, 8: '0.00'}.get(c))
    put(ws, rr, 9, (f"=IF(C{rr}<=30,5,IF(C{rr}<=60,4,IF(C{rr}<=90,3,IF(C{rr}<=180,2,1))))", r["r"]), fmt=NUM)
    put(ws, rr, 10, (f"=IF(D{rr}>=6,5,IF(D{rr}>=4,4,IF(D{rr}>=2,3,IF(D{rr}>=1.5,2,1))))", r["f"]), fmt=NUM)
    put(ws, rr, 11, (f"=IF(E{rr}>=2400,5,IF(E{rr}>=1600,4,IF(E{rr}>=900,3,IF(E{rr}>=300,2,1))))", r["m"]), fmt=NUM)
    put(ws, rr, 12, (f"=(0.4*I{rr}+0.35*J{rr}+0.25*K{rr})*20", r["rfm_score"]), fmt=NUM1)
    put(ws, rr, 13, (f"=IF(L{rr}>=85,\"RFM-S\",IF(L{rr}>=70,\"RFM-A\",IF(L{rr}>=55,\"RFM-B\",IF(L{rr}>=40,\"RFM-C\",\"RFM-D\"))))", r["rfm_layer"]))
    put(ws, rr, 14, (f"=E{rr}*G{rr}*H{rr}", round(r["ltv_margin"], 2)), fmt=CNY)
    put(ws, rr, 15, (f"=IF(N{rr}>=800,\"LTV-S\",IF(N{rr}>=500,\"LTV-A\",IF(N{rr}>=250,\"LTV-B\",\"LTV-C\")))", r["ltv_tier"]))
last_rfm = start + len(RFM_CALC) - 1
sum_start = last_rfm + 3
put(ws, sum_start - 1, 1, "LTV分布汇总（SUMIF实算）", bold=True)
for c, h in enumerate(["LTV层", "用户数", "用户占比", "预测毛利总额", "人均预测毛利"], 1):
    put(ws, sum_start, c, h, bold=True, fill=HDR_FILL)
for j, tier in enumerate(LTV_ORDER, 1):
    rr = sum_start + j
    d = ltv_dist[tier]
    put(ws, rr, 1, tier)
    put(ws, rr, 2, (f"=SUMIF(O{start}:O{last_rfm},A{rr},F{start}:F{last_rfm})", d["users"]), fmt=NUM)
    put(ws, rr, 3, (f"=B{rr}/{TOTAL_CRM_USERS}", round(d["share"], 6)), fmt=PCT2)
    # Excel无SUMPRODUCT必要，用用户占比外难以直接求金额；以SUMPRODUCT实算总额。
    put(ws, rr, 4, (f"=SUMPRODUCT((O{start}:O{last_rfm}=A{rr})*F{start}:F{last_rfm}*N{start}:N{last_rfm})", round(d["margin_value"], 2)), fmt=CNY)
    put(ws, rr, 5, (f"=D{rr}/B{rr}", round(d["avg_margin"], 2)), fmt=CNY)
rfm_sum_start = sum_start + len(LTV_ORDER) + 3
put(ws, rfm_sum_start - 1, 1, "RFM分布汇总（SUMIF实算）", bold=True)
for c, h in enumerate(["RFM层", "用户数", "用户占比"], 1):
    put(ws, rfm_sum_start, c, h, bold=True, fill=HDR_FILL)
for j, layer in enumerate(RFM_LAYER_ORDER, 1):
    rr = rfm_sum_start + j
    d = rfm_dist[layer]
    put(ws, rr, 1, layer)
    put(ws, rr, 2, (f"=SUMIF(M{start}:M{last_rfm},A{rr},F{start}:F{last_rfm})", d["users"]), fmt=NUM)
    put(ws, rr, 3, (f"=B{rr}/{TOTAL_CRM_USERS}", round(d["share"], 6)), fmt=PCT2)
ws.cell(row=rfm_sum_start + len(RFM_LAYER_ORDER) + 2, column=1,
        value=f"口径：CRM用户{TOTAL_CRM_USERS:,}人；预测12月LTV毛利总额{TOTAL_LTV_MARGIN:,.2f}元；公式单元格已写入OOXML缓存值。").font = NOTE_FONT
autowidth(ws, [10, 28, 13, 10, 12, 10, 10, 10, 7, 7, 7, 11, 10, 16, 10])
wrap_all(ws)

# ---- Sheet3 四象限人群包矩阵 ----
ws = wb.create_sheet("四象限人群包矩阵")
headers = ["包ID", "人群包名称", "象限", "源系统人数", "平台匹配人数", "匹配率", "目标态成员资格", "涉及排除的成员资格人次", "去重后归属人数", "被高优挤占", "挤占率", "归属优先级"]
for c, h in enumerate(headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
start = 4
for i, p in enumerate(PACK_ORDER):
    rr = start + i
    cdat = pack_calc[p]
    put(ws, rr, 1, p)
    put(ws, rr, 2, cdat["name"])
    put(ws, rr, 3, cdat["quadrant"])
    put(ws, rr, 4, cdat["source_size"], fmt=NUM)
    put(ws, rr, 5, cdat["raw_size"], fmt=NUM)
    put(ws, rr, 6, (f"=E{rr}/D{rr}", round(cdat["match_rate"], 6)), fmt=PCT1)
    if p in POSITIVE_ORDER:
        put(ws, rr, 7, cdat["targetable_size"], fmt=NUM)
        put(ws, rr, 8, cdat["excluded_overlap"], fmt=NUM)
        put(ws, rr, 9, cdat["assigned"], fmt=NUM)
        put(ws, rr, 10, (f"=G{rr}-I{rr}", cdat["overlap_removed"]), fmt=NUM)
        put(ws, rr, 11, (f"=IF(G{rr}=0,0,J{rr}/G{rr})", round(cdat["overlap_removed"] / cdat["targetable_size"], 6)), fmt=PCT1)
        put(ws, rr, 12, POSITIVE_ORDER.index(p) + 1, fmt=NUM)
    else:
        put(ws, rr, 7, "—")
        put(ws, rr, 8, "—")
        put(ws, rr, 9, "排除")
        put(ws, rr, 10, "—")
        put(ws, rr, 11, "—")
        put(ws, rr, 12, "排除优先")
last_pack = start + len(PACK_ORDER) - 1
tr = last_pack + 1
put(ws, tr, 1, "合计/正向", bold=True)
put(ws, tr, 4, (f"=SUM(D{start}:D{start+8})", sum(PACKS[p]["source_size"] for p in POSITIVE_ORDER)), fmt=NUM, bold=True)
put(ws, tr, 5, (f"=SUM(E{start}:E{start+8})", positive_memberships_raw), fmt=NUM, bold=True)
put(ws, tr, 7, (f"=SUM(G{start}:G{start+8})", positive_memberships_targetable), fmt=NUM, bold=True)
put(ws, tr, 8, (f"=SUM(H{start}:H{start+8})", sum(pack_calc[p]["excluded_overlap"] for p in POSITIVE_ORDER)), fmt=NUM, bold=True)
put(ws, tr, 9, (f"=SUM(I{start}:I{start+8})", targetable_union), fmt=NUM, bold=True)
put(ws, tr, 10, (f"=SUM(J{start}:J{start+8})", overlap_removed_total), fmt=NUM, bold=True)
put(ws, tr, 11, (f"=J{tr}/G{tr}", round(dedupe_rate, 6)), fmt=PCT2, bold=True)
# 四象限配比表
qr = tr + 3
put(ws, qr - 1, 1, "四象限唯一身份配比（分母=平台匹配后总唯一身份）", bold=True)
for c, h in enumerate(["象限", "包数", "原始成员资格人次", "最终归属人数", "占全部唯一身份", "占正向可投递"], 1):
    put(ws, qr, c, h, bold=True, fill=HDR_FILL)
for j, q in enumerate(["核心人群", "竞品人群", "兴趣人群", "排除人群"], 1):
    rr = qr + j
    final_n = assigned_by_quadrant[q]
    put(ws, rr, 1, q)
    put(ws, rr, 2, quadrant_pack_count[q], fmt=NUM)
    put(ws, rr, 3, raw_memberships_by_quadrant[q], fmt=NUM)
    put(ws, rr, 4, final_n, fmt=NUM)
    put(ws, rr, 5, (f"=D{rr}/{total_unique_ids}", round(final_n / total_unique_ids, 6)), fmt=PCT2)
    if q == "排除人群":
        put(ws, rr, 6, "—")
    else:
        put(ws, rr, 6, (f"=D{rr}/{targetable_union}", round(final_n / targetable_union, 6)), fmt=PCT2)
ws.cell(row=qr + 5, column=1,
        value="注：原始成员资格人次含跨包重复；最终归属人数已按SEG-05/08排除与去重，核心+竞品+兴趣+排除=平台匹配后总唯一身份。涉及排除的成员资格人次合计26,950，因同一身份可命中多个正向包而不等于22,350名正向×排除唯一重叠身份。").font = NOTE_FONT
autowidth(ws, [8, 28, 12, 13, 14, 10, 15, 14, 15, 13, 10, 12])
wrap_all(ws)

# ---- Sheet4 量级与新鲜度管理 ----
ws = wb.create_sheet("量级与新鲜度管理")
headers = ["包ID", "象限", "源系统人数", "平台匹配人数", "匹配率", "最近更新日", "要求周期", "滞后天数", "超期天数", "新鲜度", "独立量级阈值", "去重后归属", "量级缺口", "量级状态", "治理动作"]
for c, h in enumerate(headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
start = 4
for i, p in enumerate(PACK_ORDER):
    rr = start + i
    cdat = pack_calc[p]
    put(ws, rr, 1, p)
    put(ws, rr, 2, cdat["quadrant"])
    put(ws, rr, 3, cdat["source_size"], fmt=NUM)
    put(ws, rr, 4, cdat["raw_size"], fmt=NUM)
    put(ws, rr, 5, (f"=D{rr}/C{rr}", round(cdat["match_rate"], 6)), fmt=PCT1)
    put(ws, rr, 6, cdat["last_update"], fmt=DATEFMT)
    put(ws, rr, 7, cdat["cadence"], fmt=NUM)
    put(ws, rr, 8, (f"=DATE(2026,5,20)-F{rr}", cdat["lag"]), fmt=NUM)
    put(ws, rr, 9, (f"=MAX(0,H{rr}-G{rr})", cdat["overdue"]), fmt=NUM)
    put(ws, rr, 10, cdat["freshness"])
    if p in POSITIVE_ORDER:
        put(ws, rr, 11, cdat["min_volume"], fmt=NUM)
        put(ws, rr, 12, cdat["assigned"], fmt=NUM)
        put(ws, rr, 13, (f"=MAX(0,K{rr}-L{rr})", cdat["shortfall"]), fmt=NUM)
    else:
        put(ws, rr, 11, "—")
        put(ws, rr, 12, "排除")
        put(ws, rr, 13, "—")
    put(ws, rr, 14, cdat["volume_status"])
    put(ws, rr, 15, cdat["action"])
last_pack = start + len(PACK_ORDER) - 1
ws.cell(row=last_pack + 2, column=1,
        value="关键判例：C03去重后归属19,300人，低于核心独立量级20,000人，缺口700人；E02与X02均过期4天，E02构成全局阻断，X02冻结；I03/I02/O01为预警。").font = NOTE_FONT
autowidth(ws, [8, 12, 13, 14, 10, 13, 10, 10, 10, 10, 15, 13, 12, 18, 56])
wrap_all(ws)

# ---- Sheet5 重叠去重归属 ----
ws = wb.create_sheet("重叠去重归属")
headers = ["正向优先级", "包ID", "目标态成员资格", "去重后归属", "被高优挤占", "保留率", "累计唯一归属", "累计去重人次"]
for c, h in enumerate(headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
start = 4
cum_assigned = 0
cum_removed = 0
for i, p in enumerate(POSITIVE_ORDER, 1):
    rr = start + i - 1
    cdat = pack_calc[p]
    cum_assigned += cdat["assigned"]
    cum_removed += cdat["overlap_removed"]
    put(ws, rr, 1, i, fmt=NUM)
    put(ws, rr, 2, p)
    put(ws, rr, 3, cdat["targetable_size"], fmt=NUM)
    put(ws, rr, 4, cdat["assigned"], fmt=NUM)
    put(ws, rr, 5, (f"=C{rr}-D{rr}", cdat["overlap_removed"]), fmt=NUM)
    put(ws, rr, 6, (f"=IF(C{rr}=0,0,D{rr}/C{rr})", round(cdat["assigned"] / cdat["targetable_size"], 6)), fmt=PCT1)
    put(ws, rr, 7, (f"=SUM(D$4:D{rr})", cum_assigned), fmt=NUM)
    put(ws, rr, 8, (f"=SUM(E$4:E{rr})", cum_removed), fmt=NUM)
last = start + len(POSITIVE_ORDER) - 1
tr = last + 1
put(ws, tr, 2, "合计", bold=True)
put(ws, tr, 3, (f"=SUM(C{start}:C{last})", positive_memberships_targetable), fmt=NUM, bold=True)
put(ws, tr, 4, (f"=SUM(D{start}:D{last})", targetable_union), fmt=NUM, bold=True)
put(ws, tr, 5, (f"=SUM(E{start}:E{last})", overlap_removed_total), fmt=NUM, bold=True)
put(ws, tr, 6, (f"=D{tr}/C{tr}", round(targetable_union / positive_memberships_targetable, 6)), fmt=PCT1, bold=True)
put(ws, tr, 8, (f"=C{tr}-D{tr}", overlap_removed_total), fmt=NUM, bold=True)
# 多重命中结构
r0 = tr + 3
put(ws, r0 - 1, 1, "多重命中结构（唯一身份口径）", bold=True)
for c, h in enumerate(["正向命中包数", "人数", "占可投递唯一身份", "成员资格人次"], 1):
    put(ws, r0, c, h, bold=True, fill=HDR_FILL)
for k in [1, 2, 3, 4]:
    rr = r0 + k
    users = multiplicity_dist[k]
    memberships = users * k
    put(ws, rr, 1, k, fmt=NUM)
    put(ws, rr, 2, users, fmt=NUM)
    put(ws, rr, 3, (f"=B{rr}/{targetable_union}", round(users / targetable_union, 6)), fmt=PCT2)
    put(ws, rr, 4, (f"=A{rr}*B{rr}", memberships), fmt=NUM)
# Top overlap pairs
r1 = r0 + 7
put(ws, r1 - 1, 1, "Top 10 双人包目标态重叠（不含排除包成员）", bold=True)
for c, h in enumerate(["排名", "包组合", "重叠人数", "占较小包目标态成员资格", "归属解释"], 1):
    put(ws, r1, c, h, bold=True, fill=HDR_FILL)
top_pairs = sorted(pair_overlap.items(), key=lambda kv: (-kv[1], kv[0]))[:10]
for j, ((a, b), n) in enumerate(top_pairs, 1):
    rr = r1 + j
    smaller = min(pack_calc[a]["targetable_size"], pack_calc[b]["targetable_size"])
    winner = a if POSITIVE_ORDER.index(a) < POSITIVE_ORDER.index(b) else b
    put(ws, rr, 1, j, fmt=NUM)
    put(ws, rr, 2, f"{a}+{b}")
    put(ws, rr, 3, n, fmt=NUM)
    put(ws, rr, 4, n / smaller, fmt=PCT1)
    put(ws, rr, 5, f"无排除时优先归属{winner}；双人重叠不能处理三重/四重命中，需回原子明细")
ws.cell(row=r1 + len(top_pairs) + 2, column=1,
        value=f"口径核对：目标态成员资格{positive_memberships_targetable:,}人次 - 最终唯一{targetable_union:,}人 = 去重{overlap_removed_total:,}人次（{dedupe_rate*100:.2f}%）；双人包重叠合计{sum(pair_overlap.values()):,}对次高于去重人次，是因为三重/四重命中被多对双人关系重复计数。").font = NOTE_FONT
autowidth(ws, [12, 10, 15, 14, 14, 10, 15, 15])
wrap_all(ws)

# ---- Sheet6 同人判例裁决 ----
ws = wb.create_sheet("同人判例裁决")
case_rows = []
for cid, pos, exc, owner, reason, atom_n in CASES:
    case_rows.append([cid, pos or "—", exc or "—", atom_n, owner, reason])
table(ws, 1,
      ["用户案例", "正向包命中", "排除包命中", "同类原子人数", "最终归属裁决", "判定理由"],
      case_rows,
      fmts={4: NUM},
      widths=[12, 32, 20, 14, 18, 76],
      title=f"{ENTITY} · 同人多包归属判例裁决（SEG-05/08）",
      notes=["判例要点：C01虽然与多包重叠，但作为正向优先级1，其被高优挤占人数为0；排除包命中时不再归属任何正向包；多排除原因按E02>E01>E03确定主排除原因。"])

# ---- Sheet7 执行SOP与复核 ----
ws = wb.create_sheet("执行SOP与复核")
sop_rows = [
    ["G0", "全局阻断", f"E02退款投诉负反馈排除包过期{pack_calc['E02']['overdue']}天", "立即全量刷新E02；未生效前任何正向计划不得开启", "投放运营专员", "阻断中"],
    ["G1", "竞品包刷新", f"X02过期{pack_calc['X02']['overdue']}天", "全量刷新X02并重生overlap snapshot；刷新前冻结X02", "广告数据分析师", "待刷新"],
    ["G2", "预警包增量刷新", "I03/I02/O01分别超期2/2/3天", "24小时内完成增量刷新；刷新后复核滞后天数归0", "投放运营专员", "24小时内"],
    ["G3", "低量级合并", f"C03归属{pack_calc['C03']['assigned']:,}人，缺口{pack_calc['C03']['shortfall']:,}人", "C03不独立建计划，合并进核心人群计划，保留C03标签用于报表", "广告投放经理", "已判定"],
    ["G4", "低匹配率补足", f"O01匹配率{pack_calc['O01']['match_rate']*100:.1f}%低于85%", "用平台原生泛母婴兴趣标签补足，进入最低优先级拓量层", "广告数据分析师", "待补足"],
    ["G5", "重叠快照固化", f"去重{overlap_removed_total:,}人次，去重率{dedupe_rate*100:.2f}%", "将原子快照、优先级矩阵与归属结果写入投放排期附件", "增长经理", "可固化"],
    ["G6", "上线复核", f"最终可投递唯一触达{targetable_union:,}人，超过目标{TARGET_REACH:,}人", "E02/X02刷新、预警包归0、C03合并配置完成后方可放量", "广告投放经理", "条件通过"],
    ["G7", "日报监控", "消耗期每日复核排除包同步、包规模波动、频控与重复曝光", "任一排除包延迟>24小时即暂停新增计划；包规模波动>15%触发重跑", "投放运营专员", "执行中"],
]
table(ws, 1,
      ["门禁", "事项", "触发证据", "执行动作", "责任人", "状态"],
      sop_rows,
      widths=[8, 20, 46, 64, 18, 14],
      title=f"{ENTITY} · {CAMPAIGN}人群包执行SOP与上线复核",
      notes=["结论：架构设计完成，但上线为条件通过；E02过期是全局阻断项，不得因大促排期压力豁免。"])

deliv_name = "618大促人群包分层治理与投放优先级表.xlsx"
save_with_cache(wb, os.path.join(DEL, deliv_name))
print("deliverable done")

# ============================================================
# 十一、stats.json（全部关键数字自洽证据）
# ============================================================
stats = dict(
    tid=TID,
    entity=ENTITY,
    company=COMPANY,
    anchor_date=ANCHOR_S,
    campaign=CAMPAIGN,
    campaign_period=CAMPAIGN_PERIOD,
    platform=PLATFORM,
    currency=CURRENCY,
    target_reach=TARGET_REACH,
    target_dedupe_rate_max=TARGET_DEDUPE_RATE_MAX,
    rfm=dict(
        total_users=TOTAL_CRM_USERS,
        rows=[dict(id=r["id"], days=r["days"], orders=r["orders"], spend=r["spend"],
                   users=r["users"], margin_rate=r["margin_rate"], retention=r["retention"],
                   r=r["r"], f=r["f"], m=r["m"], rfm_score=r["rfm_score"],
                   rfm_layer=r["rfm_layer"], ltv_margin=r["ltv_margin"], ltv_tier=r["ltv_tier"])
              for r in RFM_CALC],
        rfm_distribution=rfm_dist,
        ltv_distribution=ltv_dist,
        total_ltv_margin=TOTAL_LTV_MARGIN,
        avg_ltv_margin=AVG_LTV_MARGIN,
    ),
    packs={p: dict(name=pack_calc[p]["name"], quadrant=pack_calc[p]["quadrant"],
                   source=pack_calc[p]["source"], definition=pack_calc[p]["definition"],
                   source_size=pack_calc[p]["source_size"], matched_size=pack_calc[p]["raw_size"],
                   match_rate=round(pack_calc[p]["match_rate"], 6),
                   last_update=pack_calc[p]["last_update"].isoformat(),
                   cadence_days=pack_calc[p]["cadence"], lag_days=pack_calc[p]["lag"],
                   overdue_days=pack_calc[p]["overdue"], freshness=pack_calc[p]["freshness"],
                   targetable_size=pack_calc[p]["targetable_size"], assigned=pack_calc[p]["assigned"],
                   excluded_overlap=pack_calc[p]["excluded_overlap"],
                   overlap_removed=pack_calc[p]["overlap_removed"],
                   retention_rate=round(pack_calc[p]["retention_rate"], 6),
                   min_volume=pack_calc[p]["min_volume"], shortfall=pack_calc[p]["shortfall"],
                   volume_status=pack_calc[p]["volume_status"], action=pack_calc[p]["action"])
           for p in PACK_ORDER},
    universe=dict(
        total_unique_ids=total_unique_ids,
        union_positive=union_positive,
        union_exclusion=union_exclusion,
        union_positive_exclusion=union_positive_exclusion,
        exclusion_only=exclusion_only,
        targetable_union=targetable_union,
        positive_memberships_raw=positive_memberships_raw,
        positive_memberships_targetable=positive_memberships_targetable,
        overlap_removed_total=overlap_removed_total,
        dedupe_rate=round(dedupe_rate, 6),
        dedupe_rate_pct=round(dedupe_rate * 100, 2),
        target_reach_pass=targetable_union >= TARGET_REACH,
        target_dedupe_pass=dedupe_rate <= TARGET_DEDUPE_RATE_MAX,
    ),
    quadrants=dict(
        pack_count=quadrant_pack_count,
        raw_memberships=raw_memberships_by_quadrant,
        final_assigned=assigned_by_quadrant,
        share_of_total_unique={q: round(assigned_by_quadrant[q] / total_unique_ids, 6)
                               for q in assigned_by_quadrant},
        share_of_targetable={q: round(assigned_by_quadrant[q] / targetable_union, 6)
                             for q in ["核心人群", "竞品人群", "兴趣人群"]},
    ),
    overlap=dict(
        atom_count=len(ATOMS),
        pair_targetable={f"{a}+{b}": n for (a, b), n in sorted(pair_overlap.items())},
        pair_targetable_sum=sum(pair_overlap.values()),
        top_pairs=[dict(pair=f"{a}+{b}", users=n,
                         smaller_share=round(n / min(pack_calc[a]["targetable_size"], pack_calc[b]["targetable_size"]), 6))
                   for (a, b), n in top_pairs],
        multiplicity_dist={str(k): dict(users=multiplicity_dist[k], memberships=multiplicity_dist[k] * k,
                                        share=round(multiplicity_dist[k] / targetable_union, 6))
                           for k in [1, 2, 3, 4]},
        exclusion_reason_count={e: exclusion_reason_count[e] for e in EXCLUSION_ORDER},
    ),
    cases=[dict(case=cid, positive=pos, exclusion=exc, owner=owner, reason=reason, atom_users=atom_n)
           for cid, pos, exc, owner, reason, atom_n in CASES],
    freshness_summary={
        "fresh": [p for p in PACK_ORDER if pack_calc[p]["freshness"] == "新鲜"],
        "warning": [p for p in PACK_ORDER if pack_calc[p]["freshness"] == "预警"],
        "expired": [p for p in PACK_ORDER if pack_calc[p]["freshness"] == "过期"],
    },
    volume_summary={
        "below_threshold": [p for p in POSITIVE_ORDER if pack_calc[p]["shortfall"] > 0],
        "match_below_85": [p for p in PACK_ORDER if pack_calc[p]["match_rate"] < 0.85],
    },
    launch_gate=dict(
        status="条件通过（E02/X02刷新前不得正式放量）",
        global_blockers=["E02过期4天"],
        frozen_positive=["X02过期4天"],
        warning_refresh=["I03", "I02", "O01"],
    ),
)
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print("stats.json written")
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
