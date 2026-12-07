#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037427801247531 商家风险治理工作流 > 构建商家风险画像（P1，meta_hit=true）
场景：棉朵BloomBaby新入驻商家首季度画像建立。入池对象为截至2026-06-05入驻90天内的商家，
      覆盖数据稀疏判定、冷启动默认规则、观察期标签体系、风险事件流、原型分群与复核抽样。
      与参考包“Q4专项全量在管商家池画像”实质区隔：本题仅针对新入驻首季度商家，
      重点不是全量成熟商家重算，而是稀疏证据下的默认填充、置信度封顶和观察期标签。
产出：attachments/ 5份xlsx + deliverables/ 1份7-Sheet含真实Excel公式与OOXML缓存值的xlsx + tmp/stats.json
"""
import json
import os
import random
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, timedelta

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037427801247531"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL = "棉朵（上海）母婴科技有限公司"
ASOF = date(2026, 6, 5)
COHORT_START = date(2026, 3, 8)  # 含当日；2026-03-08~2026-06-05按入驻日计数恰为90天

# ============================================================
# 一、入池商家、类目先验与行为生成参数
# ============================================================
DAYS_ONLINE = [
    90, 88, 85, 82, 79, 76, 73, 70, 67, 64,
    61, 59, 57, 55, 52, 50, 48, 45, 43, 41,
    39, 37, 35, 33, 31, 30, 29, 28, 27, 26,
    25, 24, 23, 22, 21, 20, 19, 18, 17, 16,
    15, 14, 13, 12, 11, 10, 9, 8,
]
# 显式写出48个行为种子，保证审读者可直接核对。
BEHAVIOR = [
    "S", "S", "G", "F", "T", "C", "S", "G", "F", "S",
    "S", "G", "T", "F", "S", "C", "G", "S", "F", "T",
    "S", "G", "F", "S", "T", "C", "S", "G", "F", "S",
    "N", "T", "F", "N", "G", "C", "N", "T", "F", "N",
    "N", "S", "N", "T", "N", "F", "N", "N",
]
assert len(DAYS_ONLINE) == len(BEHAVIOR) == 48
BEHAVIOR_NAME = {
    "S": "稳健经营", "G": "高速成长", "F": "履约承压", "T": "交易异常", "C": "合规敏感", "N": "低活跃稀疏",
}
CATEGORIES = ["婴童服饰", "婴童玩具", "婴童洗护", "喂哺用品", "婴配食品", "孕产营养"]
HIGH_RISK_CATEGORIES = {"婴配食品", "孕产营养"}
SHOP_TYPES = ["类目专营店", "平台授权店", "跨境专区店", "直播分销店"]
REGIONS = ["华东", "华南", "华北", "西南", "华中", "跨境"]
DIMENSIONS = [
    ("A", "主体资质"),
    ("B", "交易行为"),
    ("C", "履约物流"),
    ("D", "售后纠纷"),
    ("E", "合规内容"),
    ("F", "结算资金"),
]
DIM_NAME = dict(DIMENSIONS)
DIM_WEIGHT = {"A": 0.15, "B": 0.20, "C": 0.20, "D": 0.15, "E": 0.20, "F": 0.10}
assert abs(sum(DIM_WEIGHT.values()) - 1.0) < 1e-12

# 冷启动类目先验：只用于稀疏证据填充，不代表最终处置结论。
CATEGORY_PRIOR = {
    "婴童服饰": {"A": 18, "B": 20, "C": 22, "D": 18, "E": 20, "F": 16},
    "婴童玩具": {"A": 20, "B": 22, "C": 23, "D": 22, "E": 28, "F": 18},
    "婴童洗护": {"A": 22, "B": 24, "C": 22, "D": 28, "E": 36, "F": 20},
    "喂哺用品": {"A": 25, "B": 28, "C": 24, "D": 26, "E": 32, "F": 22},
    "婴配食品": {"A": 35, "B": 30, "C": 25, "D": 30, "E": 45, "F": 25},
    "孕产营养": {"A": 38, "B": 28, "C": 25, "D": 32, "E": 48, "F": 25},
}


def prior_composite(cat):
    return sum(DIM_WEIGHT[d] * CATEGORY_PRIOR[cat][d] for d, _ in DIMENSIONS)


# 行为参数只生成原始输入；所有画像输出均由规则实算。
PARAMS = {
    "S": dict(intensity=(1.0, 1.9), cancel=(0.010, 0.040), late=(0.010, 0.035), notrack=(0.002, 0.012),
              refund=(0.020, 0.045), dispute=(0.002, 0.008), complaint=(0.10, 0.50), pay=(0.000, 0.004), cb=(0.000, 0.001)),
    "G": dict(intensity=(2.3, 3.7), cancel=(0.018, 0.055), late=(0.012, 0.040), notrack=(0.003, 0.014),
              refund=(0.025, 0.055), dispute=(0.003, 0.010), complaint=(0.20, 0.65), pay=(0.001, 0.006), cb=(0.000, 0.002)),
    "F": dict(intensity=(1.1, 2.2), cancel=(0.025, 0.065), late=(0.085, 0.180), notrack=(0.025, 0.070),
              refund=(0.060, 0.115), dispute=(0.010, 0.028), complaint=(0.70, 1.70), pay=(0.001, 0.008), cb=(0.001, 0.004)),
    "T": dict(intensity=(1.5, 3.0), cancel=(0.130, 0.280), late=(0.030, 0.075), notrack=(0.008, 0.030),
              refund=(0.050, 0.105), dispute=(0.012, 0.032), complaint=(0.70, 1.90), pay=(0.025, 0.060), cb=(0.006, 0.020)),
    "C": dict(intensity=(0.8, 1.8), cancel=(0.030, 0.075), late=(0.025, 0.060), notrack=(0.006, 0.022),
              refund=(0.035, 0.085), dispute=(0.008, 0.024), complaint=(0.50, 1.40), pay=(0.003, 0.012), cb=(0.001, 0.007)),
    "N": dict(intensity=(0.05, 0.45), cancel=(0.015, 0.075), late=(0.015, 0.090), notrack=(0.000, 0.045),
              refund=(0.015, 0.075), dispute=(0.000, 0.018), complaint=(0.00, 0.90), pay=(0.000, 0.010), cb=(0.000, 0.002)),
}

EVENT_TYPES = {
    "QUAL_REPEAT_CORRECTION": ("A", "资质反复补正", 2),
    "QUAL_ADDRESS_MISMATCH": ("A", "注册地址核验不一致", 3),
    "QUAL_BENEFICIARY_MISMATCH": ("A", "受益人信息不一致", 4),
    "DEPOSIT_OVERDUE": ("A", "保证金逾期未缴", 3),
    "TRANS_CANCEL_SPIKE": ("B", "取消率短时冲高", 3),
    "TRANS_PAYMENT_MULTITOOL": ("B", "多支付工具异常交易", 4),
    "TRANS_COUPON_ARBITRAGE": ("B", "优惠券套利链路", 4),
    "TRANS_GM_VELOCITY": ("B", "交易增速异常提示", 2),
    "FUL_LATE_CLUSTER": ("C", "迟发订单聚集", 3),
    "FUL_NO_TRACKING": ("C", "物流轨迹缺失", 3),
    "FUL_WAREHOUSE_UNVERIFIED": ("C", "仓储主体未核验", 2),
    "AFT_REFUND_CLUSTER": ("D", "退款申请聚集", 3),
    "AFT_DISPUTE_ESCALATION": ("D", "纠纷升级", 3),
    "AFT_COMPLAINT_CLUSTER": ("D", "投诉聚集", 2),
    "COMP_PROHIBITED_CLAIM": ("E", "违禁功效宣传", 4),
    "COMP_IP_COMPLAINT": ("E", "知识产权投诉", 3),
    "COMP_TAKEDOWN": ("E", "商品下架处置", 3),
    "COMP_QUALIFICATION_MISSING": ("E", "类目资质缺失", 4),
    "SETT_ACCOUNT_CHANGE": ("F", "结算账户短时变更", 3),
    "SETT_CHARGEBACK": ("F", "拒付事件", 3),
    "SETT_INVOICE_MISMATCH": ("F", "开票信息不一致", 2),
}

# ============================================================
# 二、原始商家数据与风险事件流生成
# ============================================================
def clamp(v, lo=0.0, hi=100.0):
    return max(lo, min(hi, v))


def ratio(n, d):
    return n / d if d else 0.0


def count_from(total, rate):
    if total <= 0:
        return 0
    return min(total, max(0, int(round(total * rate))))


merchants = []
for idx, (days, beh) in enumerate(zip(DAYS_ONLINE, BEHAVIOR), 1):
    rng = random.Random(20260605 + idx * 7919)
    mid = f"M{idx:03d}"
    onboard = ASOF - timedelta(days=days - 1)
    cat = CATEGORIES[(idx + 2) % len(CATEGORIES)]
    shop = SHOP_TYPES[(idx + 1) % len(SHOP_TYPES)]
    region = REGIONS[(idx + 3) % len(REGIONS)]
    p = PARAMS[beh]
    if beh == "N":
        lag = min(days - 1, max(1, int(days * rng.uniform(0.35, 0.68))))
    else:
        lag = min(days - 1, int(rng.uniform(0, min(5, max(1, days // 2)))))
    active_days = max(0, days - lag)
    intensity = rng.uniform(*p["intensity"])
    orders = int(round(active_days * intensity * rng.uniform(0.82, 1.16)))
    if beh == "N":
        orders = min(orders, max(0, int(active_days * rng.uniform(0.15, 0.65))))
    orders = max(0, orders)
    aov = {"婴童服饰": 96, "婴童玩具": 128, "婴童洗护": 118, "喂哺用品": 155, "婴配食品": 188, "孕产营养": 176}[cat]
    gmv = round(orders * aov * rng.uniform(0.88, 1.12), 2)
    listing_count = max(0, int(rng.uniform(8, 28) * (1.8 if beh in "GC" else 1.0)))
    if active_days == 0:
        listing_count = 0

    cancel_orders = count_from(orders, rng.uniform(*p["cancel"]))
    shipped_orders = max(0, orders - cancel_orders)
    late_shipments = count_from(shipped_orders, rng.uniform(*p["late"]))
    no_tracking_orders = count_from(shipped_orders, rng.uniform(*p["notrack"]))
    refund_orders = count_from(orders, rng.uniform(*p["refund"]))
    dispute_orders = count_from(orders, rng.uniform(*p["dispute"]))
    complaints = count_from(orders, rng.uniform(*p["complaint"]) / 100.0)
    payment_abnormal_orders = count_from(orders, rng.uniform(*p["pay"]))
    chargeback_orders = min(payment_abnormal_orders, count_from(orders, rng.uniform(*p["cb"])))

    qualification_corrections = 0
    deposit_overdue = 0
    beneficiary_mismatch = 0
    warehouse_unverified = 0
    takedowns = 0
    ip_complaints = 0
    prohibited_claims = 0
    account_changes = 0
    invoice_anomalies = 0
    if beh == "C":
        qualification_corrections = rng.randint(1, 3)
        deposit_overdue = 1 if rng.random() < 0.35 else 0
        beneficiary_mismatch = 1 if rng.random() < 0.30 else 0
        takedowns = rng.randint(2, 6)
        ip_complaints = rng.randint(1, 3)
        prohibited_claims = rng.randint(1, 3)
        account_changes = rng.randint(0, 1)
        invoice_anomalies = rng.randint(0, 1)
    elif beh == "T":
        qualification_corrections = rng.randint(0, 1)
        deposit_overdue = 1 if rng.random() < 0.18 else 0
        account_changes = rng.randint(1, 2)
        invoice_anomalies = rng.randint(0, 2)
        takedowns = rng.randint(0, 1)
    elif beh == "F":
        warehouse_unverified = 1 if rng.random() < 0.45 else 0
        invoice_anomalies = rng.randint(0, 1)
        qualification_corrections = rng.randint(0, 1)
    elif beh == "N":
        qualification_corrections = rng.randint(0, 2)
        deposit_overdue = 1 if rng.random() < 0.25 else 0
        warehouse_unverified = 1 if rng.random() < 0.20 else 0
    else:
        qualification_corrections = rng.randint(0, 1)
    if cat in HIGH_RISK_CATEGORIES and rng.random() < 0.12:
        qualification_corrections += 1

    settlement_coverage = 1 if (days >= 14 or orders > 0) else 0
    coverage_family_count = 0
    coverage_family_count += 1 if (orders > 0 or active_days >= 5) else 0   # 交易
    coverage_family_count += 1 if shipped_orders > 0 else 0                  # 履约
    coverage_family_count += 1 if (orders >= 5 or shipped_orders >= 5) else 0 # 售后
    coverage_family_count += 1 if listing_count > 0 else 0                   # 合规内容
    coverage_family_count += settlement_coverage                             # 结算

    merchants.append(dict(
        merchant_id=mid, onboard_date=onboard.isoformat(), days_online=days, category=cat,
        shop_type=shop, region=region, behavior_seed=beh, behavior_seed_name=BEHAVIOR_NAME[beh],
        listing_count=listing_count, active_days=active_days, gmv=gmv, orders=orders,
        shipped_orders=shipped_orders, cancel_orders=cancel_orders, late_shipments=late_shipments,
        no_tracking_orders=no_tracking_orders, refund_orders=refund_orders, dispute_orders=dispute_orders,
        complaints=complaints, payment_abnormal_orders=payment_abnormal_orders,
        chargeback_orders=chargeback_orders, qualification_corrections=qualification_corrections,
        deposit_overdue=deposit_overdue, high_risk_category=1 if cat in HIGH_RISK_CATEGORIES else 0,
        beneficiary_mismatch=beneficiary_mismatch, warehouse_unverified=warehouse_unverified,
        takedowns=takedowns, ip_complaints=ip_complaints, prohibited_claims=prohibited_claims,
        account_changes=account_changes, invoice_anomalies=invoice_anomalies,
        coverage_family_count=coverage_family_count,
    ))

assert len(merchants) == 48
assert all(date.fromisoformat(m["onboard_date"]) >= COHORT_START for m in merchants)
assert all(m["days_online"] <= 90 for m in merchants)
assert sum(1 for m in merchants if m["days_online"] < 30) >= 20

# 事件流：事件类型、维度、严重度与证据状态是原始输入；权重由规则计算。
events = []
event_seq = 0


def evidence_status(rng, beh, severity, force_verified=False):
    if force_verified:
        return "已核验"
    x = rng.random()
    if beh in ("T", "C"):
        if x < 0.76:
            return "已核验"
        if x < 0.95:
            return "待补证"
        return "误报排除"
    if beh == "N":
        if x < 0.42:
            return "已核验"
        if x < 0.90:
            return "待补证"
        return "误报排除"
    if x < 0.78:
        return "已核验"
    if x < 0.95:
        return "待补证"
    return "误报排除"


def add_event(m, type_code, rng, force_status=None):
    global event_seq
    dim, cname, severity = EVENT_TYPES[type_code]
    event_seq += 1
    onboard = date.fromisoformat(m["onboard_date"])
    span = max(0, (ASOF - onboard).days)
    ev_date = onboard + timedelta(days=rng.randint(0, span)) if span else onboard
    status = force_status or evidence_status(rng, m["behavior_seed"], severity)
    weight = severity * 4 if status == "已核验" else (severity * 2 if status == "待补证" else 0)
    events.append(dict(
        event_id=f"E{event_seq:04d}", merchant_id=m["merchant_id"], event_date=ev_date.isoformat(),
        dimension=dim, dimension_name=DIM_NAME[dim], event_type=type_code, event_name=cname,
        severity=severity, evidence_status=status, weight=weight,
        source={"A": "入驻审核", "B": "交易风控", "C": "履约监控", "D": "客服工单", "E": "内容合规", "F": "结算风控"}[dim],
    ))


for m in merchants:
    rng = random.Random(915000 + int(m["merchant_id"][1:]) * 313)
    beh = m["behavior_seed"]
    if beh == "S":
        if rng.random() < 0.36:
            add_event(m, rng.choice(["QUAL_REPEAT_CORRECTION", "FUL_WAREHOUSE_UNVERIFIED", "AFT_COMPLAINT_CLUSTER"]), rng)
    elif beh == "G":
        add_event(m, "TRANS_GM_VELOCITY", rng, force_status="已核验" if rng.random() < 0.72 else None)
        if rng.random() < 0.28:
            add_event(m, rng.choice(["AFT_COMPLAINT_CLUSTER", "FUL_LATE_CLUSTER"]), rng)
    elif beh == "F":
        pool = ["FUL_LATE_CLUSTER", "FUL_NO_TRACKING", "FUL_WAREHOUSE_UNVERIFIED", "AFT_REFUND_CLUSTER", "AFT_DISPUTE_ESCALATION"]
        for _ in range(rng.randint(2, 4)):
            add_event(m, rng.choice(pool), rng, force_status="已核验" if rng.random() < 0.72 else None)
    elif beh == "T":
        add_event(m, rng.choice(["TRANS_PAYMENT_MULTITOOL", "TRANS_COUPON_ARBITRAGE"]), rng, force_status="已核验")
        for _ in range(rng.randint(2, 4)):
            add_event(m, rng.choice(["TRANS_CANCEL_SPIKE", "TRANS_PAYMENT_MULTITOOL", "TRANS_COUPON_ARBITRAGE", "SETT_ACCOUNT_CHANGE"]), rng)
    elif beh == "C":
        add_event(m, rng.choice(["COMP_PROHIBITED_CLAIM", "COMP_QUALIFICATION_MISSING"]), rng, force_status="已核验")
        for _ in range(rng.randint(2, 4)):
            add_event(m, rng.choice(["COMP_PROHIBITED_CLAIM", "COMP_IP_COMPLAINT", "COMP_TAKEDOWN", "QUAL_BENEFICIARY_MISMATCH", "DEPOSIT_OVERDUE"]), rng)
    elif beh == "N":
        if rng.random() < 0.48:
            add_event(m, rng.choice(["QUAL_REPEAT_CORRECTION", "DEPOSIT_OVERDUE", "FUL_WAREHOUSE_UNVERIFIED"]), rng)

# 保证至少一条低严重度事件被证据核验排除；该事件只保留审计痕迹，不进入权重。
if not any(e["evidence_status"] == "误报排除" for e in events):
    candidates = [e for e in events if e["severity"] <= 2]
    if candidates:
        candidates[0]["evidence_status"] = "误报排除"
        candidates[0]["weight"] = 0

# 排序保证附件事件流可读。
events.sort(key=lambda x: (x["event_date"], x["merchant_id"], x["event_id"]))
for i, e in enumerate(events, 1):
    e["event_id"] = f"E{i:04d}"

EVENT_POINTS = {m["merchant_id"]: defaultdict(float) for m in merchants}
SEVERE_BY_DIM = {m["merchant_id"]: defaultdict(bool) for m in merchants}
SEVERE_ANY = {m["merchant_id"]: False for m in merchants}
PENDING_ANY = {m["merchant_id"]: False for m in merchants}
for e in events:
    if e["evidence_status"] != "误报排除":
        EVENT_POINTS[e["merchant_id"]][e["dimension"]] += e["weight"]
    if e["evidence_status"] == "已核验" and e["severity"] >= 4:
        SEVERE_BY_DIM[e["merchant_id"]][e["dimension"]] = True
        SEVERE_ANY[e["merchant_id"]] = True
    if e["evidence_status"] == "待补证":
        PENDING_ANY[e["merchant_id"]] = True

# ============================================================
# 三、冷启动画像规则实算
# ============================================================
def score_dimensions(m, ev):
    cancel_rate = ratio(m["cancel_orders"], m["orders"])
    late_rate = ratio(m["late_shipments"], m["shipped_orders"])
    no_track_rate = ratio(m["no_tracking_orders"], m["shipped_orders"])
    refund_rate = ratio(m["refund_orders"], m["orders"])
    dispute_rate = ratio(m["dispute_orders"], m["orders"])
    complaint_per100 = ratio(m["complaints"], m["orders"]) * 100.0
    pay_rate = ratio(m["payment_abnormal_orders"], m["orders"])
    chargeback_rate = ratio(m["chargeback_orders"], m["orders"])
    order_rel = min(m["orders"] / 30.0, 1.0)
    ship_rel = min(m["shipped_orders"] / 20.0, 1.0)
    listing_rel = min(m["listing_count"] / 10.0, 1.0)
    raw = {}
    raw["A"] = clamp(
        8 * m["qualification_corrections"] + 18 * m["deposit_overdue"] + 12 * m["high_risk_category"]
        + 12 * m["beneficiary_mismatch"] + min(45.0, 1.5 * ev["A"])
    )
    raw["B"] = clamp(
        (210 * cancel_rate + 550 * pay_rate) * order_rel + min(45.0, 1.5 * ev["B"])
    )
    raw["C"] = clamp(
        (420 * late_rate + 500 * no_track_rate) * ship_rel
        + 10 * m["warehouse_unverified"] + min(35.0, 1.5 * ev["C"])
    )
    raw["D"] = clamp(
        (430 * refund_rate + 900 * dispute_rate + 18 * complaint_per100) * order_rel
        + min(25.0, 1.2 * ev["D"])
    )
    raw["E"] = clamp(
        (9 * m["takedowns"] + 12 * m["ip_complaints"] + 15 * m["prohibited_claims"]) * listing_rel
        + min(45.0, 1.5 * ev["E"])
    )
    raw["F"] = clamp(
        18 * m["account_changes"] + 500 * chargeback_rate * order_rel
        + 15 * m["invoice_anomalies"] + min(35.0, 1.2 * ev["F"])
    )
    rates = dict(cancel_rate=cancel_rate, late_rate=late_rate, no_track_rate=no_track_rate,
                 refund_rate=refund_rate, dispute_rate=dispute_rate, complaint_per100=complaint_per100,
                 pay_rate=pay_rate, chargeback_rate=chargeback_rate)
    return raw, rates


def evidence_score(m):
    return (50.0 * min(m["orders"] / 30.0, 1.0)
            + 30.0 * min(m["days_online"] / 30.0, 1.0)
            + 20.0 * (m["coverage_family_count"] / 5.0))


def data_grade(score, m):
    if score >= 80.0 and m["orders"] >= 30 and m["days_online"] >= 30:
        return "数据充分"
    if score >= 45.0 and m["orders"] >= 10 and m["days_online"] >= 14:
        return "数据偏稀疏"
    return "数据高稀疏"


def lifecycle_tag(days):
    if days <= 14:
        return "L1-入驻0-14天"
    if days <= 30:
        return "L2-入驻15-30天"
    if days <= 60:
        return "L3-入驻31-60天"
    return "L4-入驻61-90天"


def prototype_of(final_dim, composite, grade, severe_any, severe_ae, orders):
    max_dim = max(final_dim.values())
    if grade == "数据高稀疏" and not severe_any and max_dim < 60.0:
        return "数据不足默认型"
    if final_dim["E"] >= 65.0 or (severe_ae and final_dim["E"] >= 50.0):
        return "合规高危型"
    if final_dim["B"] >= 60.0:
        return "交易异常型"
    if final_dim["C"] >= 60.0 or final_dim["D"] >= 60.0:
        return "履约承压型"
    if orders >= 80 and composite < 45.0:
        return "成长可控型"
    return "稳健观察型"


def confidence_of(grade, severe_any):
    if grade == "数据充分":
        return "高"
    if grade == "数据偏稀疏":
        return "中"
    return "中" if severe_any else "低"


def observation_of(prototype, composite, grade, severe_any):
    if prototype == "交易异常型" and severe_any and composite >= 45.0:
        return "限制试运营建议"
    if prototype == "合规高危型" or composite >= 70.0:
        return "专项复核"
    if prototype in ("交易异常型", "履约承压型") or composite >= 55.0:
        return "加强观察"
    if prototype == "数据不足默认型":
        return "冷启动观察"
    if composite < 35.0 and grade == "数据充分":
        return "常规观察"
    return "成长跟踪"


profiles = []
for m in merchants:
    mid = m["merchant_id"]
    ev = {d: EVENT_POINTS[mid][d] for d, _ in DIMENSIONS}
    raw, rates = score_dimensions(m, ev)
    escore = evidence_score(m)
    grade = data_grade(escore, m)
    fill_ratio = 0.0 if grade == "数据充分" else (0.20 if grade == "数据偏稀疏" else 0.45)
    final_dim = {}
    for d, _ in DIMENSIONS:
        prior = CATEGORY_PRIOR[m["category"]][d]
        if grade == "数据充分":
            final_dim[d] = raw[d]
        else:
            final_dim[d] = max(raw[d], (1 - fill_ratio) * raw[d] + fill_ratio * prior)
    composite = sum(DIM_WEIGHT[d] * final_dim[d] for d, _ in DIMENSIONS)
    severe_any = SEVERE_ANY[mid]
    severe_ae = bool(SEVERE_BY_DIM[mid]["A"] or SEVERE_BY_DIM[mid]["E"])
    proto = prototype_of(final_dim, composite, grade, severe_any, severe_ae, m["orders"])
    conf = confidence_of(grade, severe_any)
    obs = observation_of(proto, composite, grade, severe_any)

    topic_tags = []
    if m["qualification_corrections"] >= 2 or ev["A"] >= 8:
        topic_tags.append("R01-资质补正")
    if m["deposit_overdue"]:
        topic_tags.append("R02-保证金逾期")
    if (m["orders"] >= 20 and rates["cancel_rate"] >= 0.10) or any(
        e["merchant_id"] == mid and e["event_type"] == "TRANS_CANCEL_SPIKE" and e["evidence_status"] != "误报排除" for e in events):
        topic_tags.append("R03-取消异常")
    if (m["orders"] >= 20 and rates["pay_rate"] >= 0.02) or any(
        e["merchant_id"] == mid and e["event_type"] in ("TRANS_PAYMENT_MULTITOOL", "TRANS_COUPON_ARBITRAGE") and e["evidence_status"] != "误报排除" for e in events):
        topic_tags.append("R04-支付套利异常")
    if m["shipped_orders"] >= 20 and rates["late_rate"] >= 0.08:
        topic_tags.append("R05-迟发偏高")
    if m["shipped_orders"] >= 20 and rates["no_track_rate"] >= 0.03:
        topic_tags.append("R06-轨迹缺失")
    if m["orders"] >= 20 and rates["refund_rate"] >= 0.08:
        topic_tags.append("R07-退款偏高")
    if (m["orders"] >= 20 and (rates["dispute_rate"] >= 0.02 or rates["complaint_per100"] >= 1.0)) or ev["D"] >= 12:
        topic_tags.append("R08-纠纷偏高")
    if m["takedowns"] >= 2 or m["prohibited_claims"] >= 1 or ev["E"] >= 12:
        topic_tags.append("R09-内容违规")
    if m["account_changes"] >= 1 or (m["orders"] >= 20 and rates["chargeback_rate"] >= 0.01) or ev["F"] >= 10:
        topic_tags.append("R10-结算异动")

    tags = [lifecycle_tag(m["days_online"]), grade.replace("数据", "D-") if False else {
        "数据充分": "D-数据充分", "数据偏稀疏": "D-数据偏稀疏", "数据高稀疏": "D-数据高稀疏"}[grade]]
    if severe_any:
        tags.append("D-关键事件已核验")
    if PENDING_ANY[mid]:
        tags.append("D-证据待补")
    tags.extend(topic_tags)
    tags.append("O-" + obs)

    review_reasons = []
    if grade == "数据高稀疏":
        review_reasons.append("高稀疏")
    if severe_any:
        review_reasons.append("严重事件已核验")
    if PENDING_ANY[mid]:
        review_reasons.append("证据待补")
    if proto in ("交易异常型", "合规高危型"):
        review_reasons.append(proto)
    if composite >= 55:
        review_reasons.append("综合关注分≥55")

    prof = dict(m)
    prof.update(rates)
    prof.update({f"ev_{d}": ev[d] for d, _ in DIMENSIONS})
    prof.update({f"prior_{d}": CATEGORY_PRIOR[m["category"]][d] for d, _ in DIMENSIONS})
    prof.update({f"raw_{d}": raw[d] for d, _ in DIMENSIONS})
    prof.update({f"final_{d}": final_dim[d] for d, _ in DIMENSIONS})
    prof.update(dict(
        evidence_score=escore, data_grade=grade, fill_ratio=fill_ratio,
        composite_score=composite, prototype=proto, confidence=conf, observation=obs,
        severe_any=1 if severe_any else 0, severe_ae=1 if severe_ae else 0,
        pending_evidence=1 if PENDING_ANY[mid] else 0,
        risk_tags="；".join(topic_tags) if topic_tags else "无",
        all_tags="；".join(tags), lifecycle_tag=tags[0], observation_tag="O-" + obs,
        review_reason="；".join(review_reasons) if review_reasons else "无",
        tag_count=len(tags),
    ))
    profiles.append(prof)

# 汇总与闭合断言。
PROTO_ORDER = ["稳健观察型", "成长可控型", "履约承压型", "交易异常型", "合规高危型", "数据不足默认型"]
DATA_GRADE_ORDER = ["数据充分", "数据偏稀疏", "数据高稀疏"]
OBS_ORDER = ["常规观察", "成长跟踪", "加强观察", "冷启动观察", "专项复核", "限制试运营建议"]
proto_counts = Counter(p["prototype"] for p in profiles)
data_counts = Counter(p["data_grade"] for p in profiles)
obs_counts = Counter(p["observation"] for p in profiles)
life_counts = Counter(p["lifecycle_tag"] for p in profiles)
sparse_merchants = sum(data_counts[g] for g in ["数据偏稀疏", "数据高稀疏"])
assert sum(proto_counts.values()) == len(profiles)
assert sum(data_counts.values()) == len(profiles)
assert sum(obs_counts.values()) == len(profiles)
assert sum(life_counts.values()) == len(profiles)
assert all(0.0 <= p["composite_score"] <= 100.0 for p in profiles)
assert all(p["evidence_score"] >= 0 for p in profiles)
assert len(events) >= 70
assert sum(1 for e in events if e["evidence_status"] == "误报排除") >= 1

# ============================================================
# 四、xlsx样式、公式缓存注入与品牌扫描
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}
NUM2 = '#,##0.00'
NUM6 = '#,##0.000000'
PCT6 = '0.000000%'
INT = '#,##0'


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
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return cell


def table(ws, start_row, headers, rows, fmts=None, widths=None, title=None, notes=None, bold_last=False):
    r = start_row
    if title:
        ws.cell(row=r, column=1, value=title).font = TITLE_FONT
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(headers))
        r += 2
    for c, h in enumerate(headers, 1):
        put(ws, r, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[r].height = 32
    for ri, row in enumerate(rows, 1):
        rr = r + ri
        for c, v in enumerate(row, 1):
            put(ws, rr, c, v, fmt=(fmts or {}).get(c), bold=(bold_last and ri == len(rows)))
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
    cache_snapshot = dict(FORMULA_CACHE)
    if not FORMULA_CACHE:
        return cache_snapshot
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
    sheet_to_xml = {s.attrib["name"]: rid_to_target[s.attrib[f"{{{R_NS}}}id"]]
                    for s in wb_root.iter(f"{{{NS}}}sheet")}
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
    return cache_snapshot


def scan_bad_brand_terms(paths):
    pieces = [("朵", "芽"), ("Doo", "ya"), ("乐购", "优品")]
    tokens = [a + b for a, b in pieces]
    hits = []
    for path in paths:
        if not os.path.exists(path):
            continue
        if path.endswith(".xlsx"):
            with zipfile.ZipFile(path) as z:
                for name in z.namelist():
                    if not name.endswith((".xml", ".rels")):
                        continue
                    text = z.read(name).decode("utf-8", "ignore")
                    low = text.lower()
                    for tok in tokens:
                        if tok.lower() in low:
                            hits.append((path, name, tok))
        elif os.path.isfile(path):
            try:
                text = open(path, encoding="utf-8", errors="ignore").read()
            except Exception:
                continue
            low = text.lower()
            for tok in tokens:
                if tok.lower() in low:
                    hits.append((path, "<text>", tok))
    return hits

# ============================================================
# 五、附件01 新入驻商家名册与类目先验
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "商家名册"
roster_rows = []
for p in profiles:
    roster_rows.append([
        p["merchant_id"], p["onboard_date"], p["days_online"], p["category"], p["shop_type"], p["region"],
        p["listing_count"], "是" if p["high_risk_category"] else "否", p["qualification_corrections"],
        "逾期" if p["deposit_overdue"] else "正常", "是" if p["beneficiary_mismatch"] else "否",
        round(prior_composite(p["category"]), 6), p["behavior_seed_name"],
    ])
table(ws, 1,
      ["商家ID", "入驻日期", "入驻天数", "类目", "店铺类型", "经营区域", "商品数", "高危类目", "资质补正次数", "保证金状态", "受益人不一致", "类目先验综合分", "数据生成行为种子"],
      roster_rows,
      fmts={3: INT, 7: INT, 9: INT, 12: NUM6}, widths=[12, 14, 12, 14, 16, 12, 10, 12, 14, 12, 14, 18, 18],
      title=f"{ENTITY} · 附件01 新入驻商家名册（截至{ASOF.isoformat()}）",
      notes=["入池口径：入驻天数按含入驻当日的自然日计数，入驻天数≤90天；本批48家均满足。",
             "“数据生成行为种子”只用于审计数据生成，不是画像输出，也不得替代规则判定。"])
ws = wb.create_sheet("类目冷启动先验")
prior_rows = []
for cat in CATEGORIES:
    row = [cat]
    row += [CATEGORY_PRIOR[cat][d] for d, _ in DIMENSIONS]
    row += [round(prior_composite(cat), 6), "是" if cat in HIGH_RISK_CATEGORIES else "否"]
    prior_rows.append(row)
table(ws, 1,
      ["类目", "主体资质先验", "交易行为先验", "履约物流先验", "售后纠纷先验", "合规内容先验", "结算资金先验", "加权综合先验", "高危类目"],
      prior_rows,
      fmts={2: NUM6, 3: NUM6, 4: NUM6, 5: NUM6, 6: NUM6, 7: NUM6, 8: NUM6},
      widths=[16, 14, 14, 14, 14, 14, 14, 16, 12],
      title=f"{ENTITY} · 附件01 冷启动类目先验",
      notes=["先验只在数据偏稀疏或高稀疏时填充证据缺口；已核验严重事件不得被先验稀释。",
             "加权权重：主体15%、交易20%、履约20%、售后15%、合规20%、结算10%。"])
ws = wb.create_sheet("入池口径")
table(ws, 1,
      ["口径项", "内容"],
      [["画像基准日", ASOF.isoformat()],
       ["入池对象", "入驻天数≤90天的新入驻商家，不含成熟在管商家"],
       ["入池数量", len(profiles)],
       ["入驻天数计算", "入驻日期至画像基准日，首尾日均计入"],
       ["观察窗口", "每家商家自入驻日至画像基准日，最长90天"],
       ["与Q4专项区别", "本题为新商家首季度冷启动画像；不是全量在管商家池季度专项画像"],
       ["默认规则原则", "稀疏证据不等于低风险；默认先验只能填充缺口，不能抵消已核验严重事件"]],
      widths=[22, 110], title=f"{ENTITY} · 附件01 入池与观察窗口口径")
wb.save(os.path.join(ATT, "附件01_新入驻商家名册与类目先验.xlsx"))
print("att01 done")

# ============================================================
# 六、附件02 首季度经营履约售后指标
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "经营履约售后指标"
metric_rows = []
for p in profiles:
    metric_rows.append([
        p["merchant_id"], p["active_days"], p["gmv"], p["orders"], p["shipped_orders"], p["cancel_orders"],
        p["late_shipments"], p["no_tracking_orders"], p["refund_orders"], p["dispute_orders"], p["complaints"],
        p["payment_abnormal_orders"], p["chargeback_orders"], p["listing_count"], p["takedowns"], p["ip_complaints"],
        p["prohibited_claims"], p["account_changes"], p["invoice_anomalies"], p["warehouse_unverified"], p["coverage_family_count"],
    ])
table(ws, 1,
      ["商家ID", "活跃天数", "GMV CNY", "订单数", "发货订单数", "取消订单数", "迟发订单数", "无轨迹订单数", "退款订单数", "纠纷订单数", "投诉数", "支付异常订单数", "拒付订单数", "商品数", "下架商品数", "侵权投诉数", "违禁宣传数", "账户变更次数", "发票异常数", "仓储未核验", "覆盖数据族数"],
      metric_rows,
      fmts={2: INT, 3: NUM2, 4: INT, 5: INT, 6: INT, 7: INT, 8: INT, 9: INT, 10: INT, 11: INT, 12: INT, 13: INT, 14: INT, 15: INT, 16: INT, 17: INT, 18: INT, 19: INT, 20: INT, 21: INT},
      widths=[11, 11, 14, 10, 12, 12, 12, 13, 12, 12, 10, 16, 12, 10, 12, 12, 12, 14, 12, 12, 14],
      title=f"{ENTITY} · 附件02 入驻首季度经营、履约、售后与合规计数",
      notes=["本表只给原始计数和覆盖数据族数；比率、可靠性权重和画像分均在交付物中用公式计算。",
             "订单、发货、商品、结算、售后构成五类数据族；覆盖数据族数取值0~5。"])
ws = wb.create_sheet("指标口径")
table(ws, 1,
      ["指标", "分母", "稀疏可靠性处理", "标签触发最低分母"],
      [["取消率", "订单数", "订单数/30封顶作为可靠性权重", "订单数≥20才可仅凭比率打标"],
       ["迟发率", "发货订单数", "发货订单数/20封顶作为可靠性权重", "发货订单数≥20才可仅凭比率打标"],
       ["无轨迹率", "发货订单数", "发货订单数/20封顶作为可靠性权重", "发货订单数≥20才可仅凭比率打标"],
       ["退款率", "订单数", "订单数/30封顶作为可靠性权重", "订单数≥20才可仅凭比率打标"],
       ["纠纷率", "订单数", "订单数/30封顶作为可靠性权重", "订单数≥20才可仅凭比率打标"],
       ["投诉/百单", "订单数", "订单数/30封顶作为可靠性权重", "订单数≥20才可仅凭比率打标"],
       ["支付异常率", "订单数", "订单数/30封顶作为可靠性权重", "订单数≥20才可仅凭比率打标"],
       ["拒付率", "订单数", "订单数/30封顶作为可靠性权重", "订单数≥20才可仅凭比率打标"]],
      widths=[18, 18, 58, 52], title=f"{ENTITY} · 附件02 指标口径与分母保护",
      notes=["低分母比率不能直接打标；若存在已核验或待补证事件，可按事件证据打标。",
             "计算保留至少6位小数，展示四舍五入不得反推边界。"])
wb.save(os.path.join(ATT, "附件02_首季度经营履约售后指标.xlsx"))
print("att02 done")

# ============================================================
# 七、附件03 风险事件流与证据状态
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "风险事件流"
event_rows = [[e["event_id"], e["merchant_id"], e["event_date"], e["dimension_name"], e["event_type"], e["event_name"],
               e["severity"], e["evidence_status"], e["weight"], e["source"]] for e in events]
table(ws, 1,
      ["事件ID", "商家ID", "事件日期", "维度", "事件类型", "事件名称", "严重度", "证据状态", "规则权重", "来源"],
      event_rows,
      fmts={7: INT, 9: NUM6}, widths=[12, 11, 14, 14, 28, 24, 10, 14, 12, 14],
      title=f"{ENTITY} · 附件03 新入驻商家风险事件流（{len(events)}条）",
      notes=["已核验权重=严重度×4；待补证权重=严重度×2；误报排除权重=0。",
             "待补证只用于提示和填充，不得单独触发限制试运营建议；误报排除只保留审计痕迹。"])
ws = wb.create_sheet("事件类型字典")
dict_rows = []
for code, (dim, cname, sev) in EVENT_TYPES.items():
    dict_rows.append([code, DIM_NAME[dim], cname, sev, sev * 4, sev * 2, 0])
table(ws, 1,
      ["事件类型", "维度", "事件名称", "严重度", "已核验权重", "待补证权重", "误报排除权重"], dict_rows,
      fmts={4: INT, 5: INT, 6: INT, 7: INT}, widths=[30, 14, 26, 10, 14, 14, 16],
      title=f"{ENTITY} · 附件03 事件类型与证据权重字典")
ws = wb.create_sheet("状态汇总")
status_counts = Counter(e["evidence_status"] for e in events)
dim_counts = Counter(e["dimension_name"] for e in events)
summary_rows = [[k, status_counts.get(k, 0)] for k in ["已核验", "待补证", "误报排除"]]
table(ws, 1, ["证据状态", "事件数"], summary_rows,
      fmts={2: INT}, widths=[18, 14], title=f"{ENTITY} · 附件03 证据状态汇总", bold_last=False)
start = len(summary_rows) + 5
table(ws, start, ["维度", "事件数"], [[name, dim_counts.get(name, 0)] for _, name in DIMENSIONS],
      fmts={2: INT}, widths=[18, 14], title="按维度事件数")
wb.save(os.path.join(ATT, "附件03_风险事件流与证据状态.xlsx"))
print("att03 done")

# ============================================================
# 八、附件04 冷启动画像规则与标签字典
# ============================================================
TAGS = []
for code, layer, trigger, action in [
    ("L1-入驻0-14天", "生命周期层", "入驻天数≤14", "只做冷启动观察，禁止成熟商家结论外推"),
    ("L2-入驻15-30天", "生命周期层", "15≤入驻天数≤30", "首月证据积累"),
    ("L3-入驻31-60天", "生命周期层", "31≤入驻天数≤60", "首季度中期观察"),
    ("L4-入驻61-90天", "生命周期层", "61≤入驻天数≤90", "首季度末观察"),
    ("D-数据充分", "数据证据层", "证据分≥80且订单≥30且入驻≥30天", "可使用观察值作为画像主依据"),
    ("D-数据偏稀疏", "数据证据层", "证据分≥45且订单≥10且入驻≥14天但未达充分", "20%类目先验填充"),
    ("D-数据高稀疏", "数据证据层", "未达偏稀疏条件", "45%类目先验填充且置信度封顶"),
    ("D-关键事件已核验", "数据证据层", "存在严重度≥4且已核验事件", "不得因稀疏而降为默认可控"),
    ("D-证据待补", "数据证据层", "存在待补证事件", "列入补证清单"),
    ("R01-资质补正", "风险主题层", "资质补正≥2次或主体事件权重≥8", "核验主体一致性"),
    ("R02-保证金逾期", "风险主题层", "保证金状态为逾期", "催缴并关注结算"),
    ("R03-取消异常", "风险主题层", "订单≥20且取消率≥10%，或有取消异常事件", "拆解取消原因"),
    ("R04-支付套利异常", "风险主题层", "订单≥20且支付异常率≥2%，或有支付套利事件", "核查支付链路与券链路"),
    ("R05-迟发偏高", "风险主题层", "发货≥20且迟发率≥8%", "核查仓储与承诺时效"),
    ("R06-轨迹缺失", "风险主题层", "发货≥20且无轨迹率≥3%", "核查物流回传"),
    ("R07-退款偏高", "风险主题层", "订单≥20且退款率≥8%", "拆解商品质量与描述"),
    ("R08-纠纷偏高", "风险主题层", "订单≥20且纠纷率≥2%或投诉/百单≥1，或售后事件权重≥12", "复核售后处理"),
    ("R09-内容违规", "风险主题层", "下架≥2或违禁宣传≥1或合规事件权重≥12", "复核商品内容和类目资质"),
    ("R10-结算异动", "风险主题层", "账户变更≥1或订单≥20且拒付率≥1%或结算事件权重≥10", "复核收款账户"),
    ("O-常规观察", "观察处置层", "数据充分且综合关注分<35", "例行观察"),
    ("O-成长跟踪", "观察处置层", "高速成长或未达异常阈值的非稀疏商家", "跟踪容量与质量"),
    ("O-加强观察", "观察处置层", "交易/履约异常型或综合关注分≥55", "提高巡检频次"),
    ("O-冷启动观察", "观察处置层", "数据不足默认型", "补数据、补证、延后确定性结论"),
    ("O-专项复核", "观察处置层", "合规高危型或综合关注分≥70", "进入专项复核队列"),
    ("O-限制试运营建议", "观察处置层", "交易异常型存在已核验严重事件且综合关注分≥45", "建议限制试运营，仍需人工复核"),
]:
    TAGS.append(dict(code=code, layer=layer, trigger=trigger, action=action))
assert len(TAGS) == 25

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "画像规则NP"
rules = [
    ["NP-01", "入池口径", "截至2026-06-05入驻天数≤90天；入驻天数按含入驻当日自然日计数", "48家全部入池，排除成熟在管商家"],
    ["NP-02", "观察窗口", "每商家自入驻日至2026-06-05，最长90天", "不用季度自然月，不用全量在管商家口径"],
    ["NP-03", "证据充分性分", "证据分=50×MIN(订单/30,1)+30×MIN(入驻天数/30,1)+20×覆盖数据族数/5", "满分100；订单、时长、数据族三维同时约束"],
    ["NP-04", "数据稀疏分级", "证据分≥80且订单≥30且入驻≥30天为充分；未达充分但证据分≥45且订单≥10且入驻≥14天为偏稀疏；其余高稀疏", "三个条件为合取，任一最低量不满足即降级"],
    ["NP-05", "事件证据权重", "已核验=严重度×4；待补证=严重度×2；误报排除=0", "待补证计入提示但不作为单独强处置依据"],
    ["NP-06", "比率可靠性", "订单类比率乘MIN(订单/30,1)；履约类比率乘MIN(发货/20,1)", "低分母不直接放大为高风险"],
    ["NP-07", "主体资质观察分", "MIN(100,8×资质补正次数+18×保证金逾期+12×高危类目+12×受益人不一致+MIN(45,1.5×主体事件权重))", "高危类目是冷启动风险敞口，不等于违规结论"],
    ["NP-08", "交易行为观察分", "MIN(100,(210×取消率+550×支付异常率)×MIN(订单/30,1)+MIN(45,1.5×交易事件权重))", "取消和支付异常为主要交易信号"],
    ["NP-09", "履约物流观察分", "MIN(100,(420×迟发率+500×无轨迹率)×MIN(发货/20,1)+10×仓储未核验+MIN(35,1.5×履约事件权重))", "仓储未核验在冷启动期保留基础敞口"],
    ["NP-10", "售后纠纷观察分", "MIN(100,(430×退款率+900×纠纷率+18×投诉/百单)×MIN(订单/30,1)+MIN(25,1.2×售后事件权重))", "售后维度同时看退款、纠纷与投诉"],
    ["NP-11", "合规内容观察分", "MIN(100,(9×下架数+12×侵权投诉+15×违禁宣传)×MIN(商品数/10,1)+MIN(45,1.5×合规事件权重))", "商品数过少时计数信号降权"],
    ["NP-12", "结算资金观察分", "MIN(100,18×账户变更+500×拒付率×MIN(订单/30,1)+15×发票异常+MIN(35,1.2×结算事件权重))", "拒付率必须受订单可靠性约束"],
    ["NP-13", "默认规则", "数据充分直接使用观察分；偏稀疏以20%类目先验填充；高稀疏以45%类目先验填充；画像分=MAX(观察分,填充分)", "先验只填补证据缺口，永不稀释已观察风险"],
    ["NP-14", "综合关注分", "主体15%+交易20%+履约20%+售后15%+合规20%+结算10%", "该分是画像关注优先级，不是处罚等级"],
    ["NP-15", "原型分群优先级", "先判数据不足默认；再依次判合规高危、交易异常、履约承压、成长可控、稳健观察", "已核验严重事件优先级高于默认分群"],
    ["NP-16", "观察期处置", "交易异常型且严重已核验且综合≥45限制试运营建议；合规高危或综合≥70专项复核；交易/履约异常或综合≥55加强观察；数据不足默认冷启动观察；充分且综合<35常规观察；其余成长跟踪", "本题只输出画像与观察建议，不执行限制配置"],
    ["NP-17", "精度与边界", "所有比率与分数使用未舍入值判断；展示保留6位小数", "恰好阈值按规则文字判断闭区间或严格大于"],
]
table(ws, 1, ["规则编号", "规则", "公式/判定", "说明"], rules,
      widths=[12, 20, 96, 62], title=f"{ENTITY} · 附件04 新商家冷启动画像规则 NP-01~17",
      notes=["平台能力选项数量/顺序以领取时为准；本附件只表达业务规则。",
             "本题输出风险画像与观察建议，不输出正式风险等级或限制配置结果。"])
ws = wb.create_sheet("标签字典")
table(ws, 1, ["标签代码", "标签层", "触发规则", "建议动作"],
      [[t["code"], t["layer"], t["trigger"], t["action"]] for t in TAGS],
      widths=[24, 16, 70, 60], title=f"{ENTITY} · 附件04 观察期标签体系（4层25标签）",
      notes=["生命周期、数据稀疏等级、观察期主标签均为每商家恰好一个；风险主题标签可多选。",
             "D-关键事件已核验与D-证据待补是证据状态补充标签，可与数据稀疏等级并存。"])
ws = wb.create_sheet("原型定义")
proto_rows = [
    ["稳健观察型", 6, "无显著高维风险；不以低数据量误判为安全", "常规观察或成长跟踪"],
    ["成长可控型", 5, "订单≥80且综合关注分<45", "跟踪履约容量与质量"],
    ["履约承压型", 3, "履约物流或售后纠纷画像分≥60", "加强观察并拆解履约瓶颈"],
    ["交易异常型", 2, "交易行为画像分≥60", "加强观察并核查支付/券链路"],
    ["合规高危型", 1, "合规内容画像分≥65，或主体/合规严重事件已核验且合规分≥50", "专项复核"],
    ["数据不足默认型", 0, "数据高稀疏、无严重已核验事件且最高画像分<60", "冷启动观察，禁止作出成熟风险结论"],
]
table(ws, 1, ["原型", "优先级", "判定逻辑", "画像动作"], proto_rows,
      widths=[20, 10, 88, 56], title=f"{ENTITY} · 附件04 商家画像原型定义",
      notes=["优先级数字越小越先判；数据不足默认只在无严重事件且无高维风险时成立。"])
wb.save(os.path.join(ATT, "附件04_冷启动画像规则与标签字典.xlsx"))
print("att04 done")

# ============================================================
# 九、附件05 边界判例与复核抽样
# ============================================================
def synth_evidence(orders, days, coverage_count):
    fake = dict(orders=orders, days_online=days, coverage_family_count=coverage_count)
    return evidence_score(fake)


boundary_rows = [
    ["B-01", "充分最低量闭区间", "订单30、入驻30天、覆盖5/5", synth_evidence(30, 30, 5), "数据充分", "订单与入驻天数恰好达到最低量，满足闭区间"],
    ["B-02", "订单最低量未达", "订单29、入驻30天、覆盖5/5", synth_evidence(29, 30, 5), "数据偏稀疏", "即使证据分高于80，订单不足30仍不得判充分"],
    ["B-03", "偏稀疏下界闭区间", "订单12、入驻17天、覆盖2/5", synth_evidence(12, 17, 2), "数据偏稀疏", "证据分恰好45且订单/天数满足最低量"],
    ["B-04", "偏稀疏订单最低量未达", "订单9、入驻30天、覆盖5/5", synth_evidence(9, 30, 5), "数据高稀疏", "证据分高于45也不能突破订单≥10的合取条件"],
    ["B-05", "交易异常阈值", "交易行为画像分恰好60.000000", 60.0, "交易异常型", "交易异常阈值为≥60，恰好60应命中"],
    ["B-06", "高稀疏严重事件覆盖", "高稀疏商家存在严重度4且已核验合规事件", 1.0, "不得判数据不足默认型", "已核验严重事件优先于默认分群"],
    ["B-07", "低分母比率保护", "订单8且取消率50%，无取消事件", 0.5, "不得仅凭取消率打R03", "比率标签需订单≥20；低分母进入稀疏证据处理"],
    ["B-08", "加强观察阈值", "综合关注分恰好55.000000", 55.0, "加强观察", "综合≥55为加强观察闭区间"],
]
review_candidates = sorted(
    profiles,
    key=lambda p: (
        (p["data_grade"] == "数据高稀疏") + p["severe_any"] + p["pending_evidence"] + (p["composite_score"] >= 55) + (p["prototype"] in ("交易异常型", "合规高危型")),
        p["composite_score"], p["evidence_score"] * -1,
    ),
    reverse=True,
)[:12]
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "边界判例"
table(ws, 1, ["判例", "边界主题", "输入条件", "计算值", "期望结论", "判定说明"], boundary_rows,
      fmts={4: NUM6}, widths=[10, 24, 58, 16, 26, 72],
      title=f"{ENTITY} · 附件05 冷启动画像边界判例",
      notes=["判例用于校验阈值方向与合取条件；B-01~B-04为合成输入，不新增入池商家。",
             "所有判定先使用未舍入值，再格式化展示；不得把低分母极端比率直接视为成熟风险证据。"])
ws = wb.create_sheet("复核抽样")
review_rows = []
for p in review_candidates:
    review_rows.append([p["merchant_id"], p["category"], p["days_online"], p["orders"], round(p["evidence_score"], 6),
                        p["data_grade"], round(p["composite_score"], 6), p["prototype"], p["confidence"], p["review_reason"]])
table(ws, 1, ["商家ID", "类目", "入驻天数", "订单数", "证据充分性分", "数据稀疏等级", "综合关注分", "原型", "置信度", "抽样原因"],
      review_rows,
      fmts={3: INT, 4: INT, 5: NUM6, 7: NUM6}, widths=[12, 14, 12, 10, 16, 16, 14, 18, 10, 68],
      title=f"{ENTITY} · 附件05 人工复核抽样（{len(review_candidates)}家）",
      notes=["抽样优先覆盖高稀疏、严重事件已核验、证据待补、交易/合规异常型与综合关注分≥55的商家。",
             "复核抽样不是清退名单；其用途是验证画像证据链完整性。"])
ws = wb.create_sheet("场景区隔")
table(ws, 1, ["维度", "本题", "Q4专项全量在管商家池"],
      [["对象", "入驻90天内新商家48家", "成熟在管商家全量池"],
       ["期间", "每商家入驻日至2026-06-05，最长90天", "Q4固定季度窗口"],
       ["核心问题", "数据稀疏、默认规则、观察期标签、置信度封顶", "成熟交易数据下的全量画像刷新"],
       ["触发方式", "首季度例行建立画像", "季度专项重算"],
       ["判例类型", "低分母、证据不足、严重事件覆盖默认规则、边界阈值", "全量分群稳定器"],
       ["输出边界", "画像与观察建议，不做限制配置", "可用于后续治理动作输入"]],
      widths=[18, 76, 76], title=f"{ENTITY} · 附件05 场景实质区隔")
wb.save(os.path.join(ATT, "附件05_边界判例与复核抽样.xlsx"))
print("att05 done")

# ============================================================
# 十、交付物：7-Sheet画像报告，真实公式+OOXML缓存
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "画像结论总表"
summary_rows = [
    ["画像基准日", ASOF.isoformat(), "NP-01"],
    ["入池商家数", len(profiles), "附件01名册闭合"],
    ["数据稀疏商家数", sparse_merchants, "数据偏稀疏+数据高稀疏"],
    ["数据稀疏占比", sparse_merchants / len(profiles), "NP-04"],
    ["标签体系", "4层25标签", "附件04标签字典"],
    ["风险事件流", len(events), "附件03"],
    ["画像原型分布", "；".join(f"{p}{proto_counts.get(p, 0)}家" for p in PROTO_ORDER), "NP-15"],
    ["观察期主标签分布", "；".join(f"{o}{obs_counts.get(o, 0)}家" for o in OBS_ORDER), "NP-16"],
    ["最高综合关注分", max(p["composite_score"] for p in profiles), "NP-14"],
    ["结论", "新入驻首季度画像已完成；稀疏商家不得直接判安全或高危，须结合默认规则、事件证据与复核队列", "本题边界"],
]
table(ws, 1, ["项目", "结果", "依据"], summary_rows,
      fmts={4: PCT6, 9: NUM6}, widths=[24, 118, 28],
      title=f"{LEGAL} · 新入驻商家首季度风险画像报告（截至{ASOF.isoformat()}）",
      notes=["平台能力选项数量/顺序以领取时为准。",
             "本报告只输出画像、分群、标签与观察建议；不输出正式风险等级或限制配置。"])

# 商家画像明细：输入列+公式列。表头第3行，数据第4~51行。
INPUTS = [
    ("merchant_id", "商家ID"), ("onboard_date", "入驻日期"), ("days_online", "入驻天数"), ("category", "类目"),
    ("shop_type", "店铺类型"), ("region", "经营区域"), ("listing_count", "商品数"), ("active_days", "活跃天数"),
    ("gmv", "GMV"), ("orders", "订单数"), ("shipped_orders", "发货订单数"), ("cancel_orders", "取消订单数"),
    ("late_shipments", "迟发订单数"), ("no_tracking_orders", "无轨迹订单数"), ("refund_orders", "退款订单数"),
    ("dispute_orders", "纠纷订单数"), ("complaints", "投诉数"), ("payment_abnormal_orders", "支付异常订单数"),
    ("chargeback_orders", "拒付订单数"), ("qualification_corrections", "资质补正次数"), ("deposit_overdue", "保证金逾期"),
    ("high_risk_category", "高危类目"), ("beneficiary_mismatch", "受益人不一致"), ("warehouse_unverified", "仓储未核验"),
    ("takedowns", "下架商品数"), ("ip_complaints", "侵权投诉数"), ("prohibited_claims", "违禁宣传数"),
    ("account_changes", "账户变更次数"), ("invoice_anomalies", "发票异常数"), ("coverage_family_count", "覆盖数据族数"),
    ("prior_A", "先验A"), ("prior_B", "先验B"), ("prior_C", "先验C"), ("prior_D", "先验D"), ("prior_E", "先验E"), ("prior_F", "先验F"),
    ("ev_A", "事件A"), ("ev_B", "事件B"), ("ev_C", "事件C"), ("ev_D", "事件D"), ("ev_E", "事件E"), ("ev_F", "事件F"),
    ("severe_any", "严重已核验"), ("severe_ae", "主体合规严重"), ("pending_evidence", "证据待补"),
]
CALCS = [
    ("cancel_rate", "取消率"), ("late_rate", "迟发率"), ("no_track_rate", "无轨迹率"), ("refund_rate", "退款率"),
    ("dispute_rate", "纠纷率"), ("complaint_per100", "投诉/百单"), ("pay_rate", "支付异常率"), ("chargeback_rate", "拒付率"),
    ("raw_A", "主体观察分"), ("raw_B", "交易观察分"), ("raw_C", "履约观察分"), ("raw_D", "售后观察分"),
    ("raw_E", "合规观察分"), ("raw_F", "结算观察分"), ("evidence_score", "证据充分性分"), ("data_grade", "数据稀疏等级"),
    ("fill_ratio", "先验填充权重"), ("final_A", "主体画像分"), ("final_B", "交易画像分"), ("final_C", "履约画像分"),
    ("final_D", "售后画像分"), ("final_E", "合规画像分"), ("final_F", "结算画像分"), ("composite_score", "综合关注分"),
    ("prototype", "原型分群"), ("confidence", "画像置信度"), ("observation", "观察期主标签"),
    ("lifecycle_tag", "生命周期标签"), ("risk_tags", "风险主题标签"), ("all_tags", "画像标签串"), ("review_reason", "复核触发原因"),
]
ALL_COLS = INPUTS + CALCS
COL = {key: get_column_letter(i + 1) for i, (key, _) in enumerate(ALL_COLS)}
ws = wb.create_sheet("商家画像明细")
header_labels = [label for _, label in ALL_COLS]
# 先手写标题和表头，逐列使用put，确保公式缓存。
ws.cell(row=1, column=1, value=f"{ENTITY} · 新入驻商家画像明细（48家，公式列可复算）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ALL_COLS))
for c, h in enumerate(header_labels, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)


def q(key, row):
    return f"{COL[key]}{row}"


for ri, p in enumerate(profiles, 4):
    for ci, (key, _label) in enumerate(INPUTS, 1):
        val = p[key]
        fmt = None
        if key == "gmv":
            fmt = NUM2
        elif key.startswith(("prior_", "ev_")):
            fmt = NUM6
        elif key not in ("merchant_id", "onboard_date", "category", "shop_type", "region"):
            fmt = INT
        put(ws, ri, ci, val, fmt=fmt)
    base_col = len(INPUTS)
    calc_values = {}
    calc_values["cancel_rate"] = (f'=IF({q("orders", ri)}>0,{q("cancel_orders", ri)}/{q("orders", ri)},0)', p["cancel_rate"])
    calc_values["late_rate"] = (f'=IF({q("shipped_orders", ri)}>0,{q("late_shipments", ri)}/{q("shipped_orders", ri)},0)', p["late_rate"])
    calc_values["no_track_rate"] = (f'=IF({q("shipped_orders", ri)}>0,{q("no_tracking_orders", ri)}/{q("shipped_orders", ri)},0)', p["no_track_rate"])
    calc_values["refund_rate"] = (f'=IF({q("orders", ri)}>0,{q("refund_orders", ri)}/{q("orders", ri)},0)', p["refund_rate"])
    calc_values["dispute_rate"] = (f'=IF({q("orders", ri)}>0,{q("dispute_orders", ri)}/{q("orders", ri)},0)', p["dispute_rate"])
    calc_values["complaint_per100"] = (f'=IF({q("orders", ri)}>0,{q("complaints", ri)}/{q("orders", ri)}*100,0)', p["complaint_per100"])
    calc_values["pay_rate"] = (f'=IF({q("orders", ri)}>0,{q("payment_abnormal_orders", ri)}/{q("orders", ri)},0)', p["pay_rate"])
    calc_values["chargeback_rate"] = (f'=IF({q("orders", ri)}>0,{q("chargeback_orders", ri)}/{q("orders", ri)},0)', p["chargeback_rate"])
    calc_values["raw_A"] = (f'=MIN(100,8*{q("qualification_corrections", ri)}+18*{q("deposit_overdue", ri)}+12*{q("high_risk_category", ri)}+12*{q("beneficiary_mismatch", ri)}+MIN(45,1.5*{q("ev_A", ri)}))', p["raw_A"])
    calc_values["raw_B"] = (f'=MIN(100,(210*{q("cancel_rate", ri)}+550*{q("pay_rate", ri)})*MIN({q("orders", ri)}/30,1)+MIN(45,1.5*{q("ev_B", ri)}))', p["raw_B"])
    calc_values["raw_C"] = (f'=MIN(100,(420*{q("late_rate", ri)}+500*{q("no_track_rate", ri)})*MIN({q("shipped_orders", ri)}/20,1)+10*{q("warehouse_unverified", ri)}+MIN(35,1.5*{q("ev_C", ri)}))', p["raw_C"])
    calc_values["raw_D"] = (f'=MIN(100,(430*{q("refund_rate", ri)}+900*{q("dispute_rate", ri)}+18*{q("complaint_per100", ri)})*MIN({q("orders", ri)}/30,1)+MIN(25,1.2*{q("ev_D", ri)}))', p["raw_D"])
    calc_values["raw_E"] = (f'=MIN(100,(9*{q("takedowns", ri)}+12*{q("ip_complaints", ri)}+15*{q("prohibited_claims", ri)})*MIN({q("listing_count", ri)}/10,1)+MIN(45,1.5*{q("ev_E", ri)}))', p["raw_E"])
    calc_values["raw_F"] = (f'=MIN(100,18*{q("account_changes", ri)}+500*{q("chargeback_rate", ri)}*MIN({q("orders", ri)}/30,1)+15*{q("invoice_anomalies", ri)}+MIN(35,1.2*{q("ev_F", ri)}))', p["raw_F"])
    calc_values["evidence_score"] = (f'=50*MIN({q("orders", ri)}/30,1)+30*MIN({q("days_online", ri)}/30,1)+20*({q("coverage_family_count", ri)}/5)', p["evidence_score"])
    calc_values["data_grade"] = (f'=IF(AND({q("evidence_score", ri)}>=80,{q("orders", ri)}>=30,{q("days_online", ri)}>=30),"数据充分",IF(AND({q("evidence_score", ri)}>=45,{q("orders", ri)}>=10,{q("days_online", ri)}>=14),"数据偏稀疏","数据高稀疏"))', p["data_grade"])
    calc_values["fill_ratio"] = (f'=IF({q("data_grade", ri)}="数据充分",0,IF({q("data_grade", ri)}="数据偏稀疏",0.2,0.45))', p["fill_ratio"])
    for d in "ABCDEF":
        calc_values[f"final_{d}"] = (
            f'=IF({q("data_grade", ri)}="数据充分",{q("raw_" + d, ri)},MAX({q("raw_" + d, ri)},(1-{q("fill_ratio", ri)})*{q("raw_" + d, ri)}+{q("fill_ratio", ri)}*{q("prior_" + d, ri)}))',
            p[f"final_{d}"]
        )
    calc_values["composite_score"] = (
        f'=0.15*{q("final_A", ri)}+0.2*{q("final_B", ri)}+0.2*{q("final_C", ri)}+0.15*{q("final_D", ri)}+0.2*{q("final_E", ri)}+0.1*{q("final_F", ri)}',
        p["composite_score"]
    )
    maxdim_range = f'{q("final_A", ri)}:{q("final_F", ri)}'
    calc_values["prototype"] = (
        f'=IF(AND({q("data_grade", ri)}="数据高稀疏",{q("severe_any", ri)}=0,MAX({maxdim_range})<60),"数据不足默认型",'
        f'IF(OR({q("final_E", ri)}>=65,AND({q("severe_ae", ri)}=1,{q("final_E", ri)}>=50)),"合规高危型",'
        f'IF({q("final_B", ri)}>=60,"交易异常型",IF(OR({q("final_C", ri)}>=60,{q("final_D", ri)}>=60),"履约承压型",'
        f'IF(AND({q("orders", ri)}>=80,{q("composite_score", ri)}<45),"成长可控型","稳健观察型")))))',
        p["prototype"]
    )
    calc_values["confidence"] = (
        f'=IF({q("data_grade", ri)}="数据充分","高",IF({q("data_grade", ri)}="数据偏稀疏","中",IF({q("severe_any", ri)}=1,"中","低")))',
        p["confidence"]
    )
    calc_values["observation"] = (
        f'=IF(AND({q("prototype", ri)}="交易异常型",{q("severe_any", ri)}=1,{q("composite_score", ri)}>=45),"限制试运营建议",'
        f'IF(OR({q("prototype", ri)}="合规高危型",{q("composite_score", ri)}>=70),"专项复核",'
        f'IF(OR({q("prototype", ri)}="交易异常型",{q("prototype", ri)}="履约承压型",{q("composite_score", ri)}>=55),"加强观察",'
        f'IF({q("prototype", ri)}="数据不足默认型","冷启动观察",IF(AND({q("composite_score", ri)}<35,{q("data_grade", ri)}="数据充分"),"常规观察","成长跟踪")))))',
        p["observation"]
    )
    # 后四列为文本审计结果；画像标签由规则提取，文本本身不作为模型输入。
    calc_values["lifecycle_tag"] = p["lifecycle_tag"]
    calc_values["risk_tags"] = p["risk_tags"]
    calc_values["all_tags"] = p["all_tags"]
    calc_values["review_reason"] = p["review_reason"]
    for j, (key, _label) in enumerate(CALCS, 1):
        val = calc_values[key]
        fmt = None
        if key.endswith("rate") or key == "fill_ratio":
            fmt = PCT6
        elif key in ("complaint_per100", "evidence_score", "composite_score") or key.startswith(("raw_", "final_")):
            fmt = NUM6
        put(ws, ri, base_col + j, val, fmt=fmt)

widths = []
for key, _ in ALL_COLS:
    widths.append(13 if key not in ("all_tags", "risk_tags", "review_reason", "shop_type", "category") else (42 if key in ("all_tags", "review_reason") else 28))
autowidth(ws, widths)
ws.freeze_panes = "B4"
ws.auto_filter.ref = f"A3:{get_column_letter(len(ALL_COLS))}51"

DET_FIRST, DET_LAST = 4, 3 + len(profiles)
DET = "'商家画像明细'!"
R_ID = f"{DET}$A${DET_FIRST}:$A${DET_LAST}"
R_GRADE = f"{DET}${COL['data_grade']}${DET_FIRST}:${COL['data_grade']}${DET_LAST}"
R_PROTO = f"{DET}${COL['prototype']}${DET_FIRST}:${COL['prototype']}${DET_LAST}"
R_COMP = f"{DET}${COL['composite_score']}${DET_FIRST}:${COL['composite_score']}${DET_LAST}"
R_EVID = f"{DET}${COL['evidence_score']}${DET_FIRST}:${COL['evidence_score']}${DET_LAST}"
R_CONF = f"{DET}${COL['confidence']}${DET_FIRST}:${COL['confidence']}${DET_LAST}"
R_TAGS = f"{DET}${COL['all_tags']}${DET_FIRST}:${COL['all_tags']}${DET_LAST}"
R_OBS = f"{DET}${COL['observation']}${DET_FIRST}:${COL['observation']}${DET_LAST}"
R_LIFE = f"{DET}${COL['lifecycle_tag']}${DET_FIRST}:${COL['lifecycle_tag']}${DET_LAST}"
R_SEVERE = f"{DET}${COL['severe_any']}${DET_FIRST}:${COL['severe_any']}${DET_LAST}"

ws = wb.create_sheet("数据稀疏与默认规则")
grade_rows = []
for i, g in enumerate(DATA_GRADE_ORDER, 4):
    cnt = data_counts.get(g, 0)
    avg_e = sum(p["evidence_score"] for p in profiles if p["data_grade"] == g) / cnt if cnt else 0.0
    avg_c = sum(p["composite_score"] for p in profiles if p["data_grade"] == g) / cnt if cnt else 0.0
    grade_rows.append([
        g, (f'=COUNTIF({R_GRADE},A{i})', cnt), (f'=B{i}/COUNTA({R_ID})', cnt / len(profiles)),
        (f'=AVERAGEIF({R_GRADE},A{i},{R_EVID})', avg_e), (f'=AVERAGEIF({R_GRADE},A{i},{R_COMP})', avg_c),
        {"数据充分": 0.0, "数据偏稀疏": 0.2, "数据高稀疏": 0.45}[g],
    ])
grade_rows.append(["合计", (f'=SUM(B4:B6)', len(profiles)), (f'=SUM(C4:C6)', 1.0), "—", "—", "—"])
table(ws, 1, ["数据稀疏等级", "商家数", "占比", "平均证据分", "平均综合关注分", "先验填充权重"], grade_rows,
      fmts={2: INT, 3: PCT6, 4: NUM6, 5: NUM6, 6: PCT6}, widths=[18, 12, 14, 16, 18, 16],
      title=f"{ENTITY} · 数据稀疏分层与默认填充",
      notes=["数据稀疏商家数=数据偏稀疏+数据高稀疏；合计行必须闭合到48家与100%。",
             "默认填充只抬高证据不足时的保守敞口，不覆盖已观察风险。"], bold_last=True)

fill_examples = sorted([p for p in profiles if p["data_grade"] != "数据充分"], key=lambda x: x["evidence_score"])[:8]
r0 = 10
for c, h in enumerate(["商家ID", "稀疏等级", "证据分", "填充权重", "主体观察分", "主体画像分", "类目先验A", "规则效果"], 1):
    put(ws, r0, c, h, bold=True, fill=HDR_FILL)
for j, p in enumerate(fill_examples, r0 + 1):
    src_row = profiles.index(p) + DET_FIRST
    put(ws, j, 1, (f"={DET}A{src_row}", p["merchant_id"]))
    put(ws, j, 2, (f"={DET}{COL['data_grade']}{src_row}", p["data_grade"]))
    put(ws, j, 3, (f"={DET}{COL['evidence_score']}{src_row}", p["evidence_score"]), fmt=NUM6)
    put(ws, j, 4, (f"={DET}{COL['fill_ratio']}{src_row}", p["fill_ratio"]), fmt=PCT6)
    put(ws, j, 5, (f"={DET}{COL['raw_A']}{src_row}", p["raw_A"]), fmt=NUM6)
    put(ws, j, 6, (f"={DET}{COL['final_A']}{src_row}", p["final_A"]), fmt=NUM6)
    put(ws, j, 7, (f"={DET}{COL['prior_A']}{src_row}", p["prior_A"]), fmt=NUM6)
    effect = "先验填充" if p["final_A"] > p["raw_A"] + 1e-9 else "观察值保留"
    put(ws, j, 8, effect)
autowidth(ws, [18, 12, 14, 16, 18, 16, 14, 16]); wrap_all(ws)

ws = wb.create_sheet("原型分群统计")
proto_rows = []
for i, proto in enumerate(PROTO_ORDER, 4):
    cnt = proto_counts.get(proto, 0)
    arr = [p for p in profiles if p["prototype"] == proto]
    avg_comp = sum(p["composite_score"] for p in arr) / cnt if cnt else 0.0
    avg_evid = sum(p["evidence_score"] for p in arr) / cnt if cnt else 0.0
    sev = sum(p["severe_any"] for p in arr)
    high_conf = sum(1 for p in arr if p["confidence"] == "高")
    proto_rows.append([
        proto, (f'=COUNTIF({R_PROTO},A{i})', cnt), (f'=B{i}/COUNTA({R_ID})', cnt / len(profiles)),
        (f'=AVERAGEIF({R_PROTO},A{i},{R_COMP})', avg_comp), (f'=AVERAGEIF({R_PROTO},A{i},{R_EVID})', avg_evid),
        (f'=COUNTIFS({R_PROTO},A{i},{R_SEVERE},1)', sev), (f'=COUNTIFS({R_PROTO},A{i},{R_CONF},"高")', high_conf),
    ])
proto_rows.append(["合计", (f'=SUM(B4:B9)', len(profiles)), (f'=SUM(C4:C9)', 1.0), "—", "—", "—", "—"])
table(ws, 1, ["原型分群", "商家数", "占比", "平均综合关注分", "平均证据分", "严重事件商家数", "高置信度商家数"], proto_rows,
      fmts={2: INT, 3: PCT6, 4: NUM6, 5: NUM6, 6: INT, 7: INT}, widths=[20, 12, 14, 18, 16, 18, 18],
      title=f"{ENTITY} · 商家原型分群统计",
      notes=["分群计数必须闭合到48家；数据不足默认型不是低风险标签，而是证据不足下的保守观察标签。",
             "严重事件商家数使用严重度≥4且证据状态=已核验。"], bold_last=True)

ws = wb.create_sheet("标签体系与提取")
tag_rows = []
for i, t in enumerate(TAGS, 4):
    cnt = sum(1 for p in profiles if t["code"] in p["all_tags"].split("；"))
    tag_rows.append([t["code"], t["layer"], t["trigger"], (f'=COUNTIF({R_TAGS},"*"&A{i}&"*")', cnt),
                     (f'=D{i}/COUNTA({R_ID})', cnt / len(profiles)), t["action"]])
table(ws, 1, ["标签代码", "标签层", "触发规则", "命中商家数", "命中率", "建议动作"], tag_rows,
      fmts={4: INT, 5: PCT6}, widths=[24, 16, 72, 14, 14, 58],
      title=f"{ENTITY} · 观察期标签体系与提取结果（4层25标签）",
      notes=["风险主题标签可多选，因此主题层合计不等于商家数；生命周期、稀疏等级与观察期主标签各自闭合。",
             "标签提取使用附件04触发规则；低分母比率不得单独触发R03~R08。"])
closure_start = len(TAGS) + 7
closure_rows = []
for label, values, rng in [
    ("生命周期闭合", ["L1-入驻0-14天", "L2-入驻15-30天", "L3-入驻31-60天", "L4-入驻61-90天"], R_LIFE),
    ("数据稀疏闭合", DATA_GRADE_ORDER, R_GRADE),
    ("观察主标签闭合", OBS_ORDER, R_OBS),
]:
    total = 0
    for v in values:
        total += sum(1 for p in profiles if (p["lifecycle_tag"] if rng == R_LIFE else p["data_grade"] if rng == R_GRADE else p["observation"]) == v)
    closure_rows.append([label, total, len(profiles), (f'=B{closure_start + len(closure_rows) + 2}-C{closure_start + len(closure_rows) + 2}', total - len(profiles))])
# 直接再写一个简洁闭合表，公式差值缓存为0。
r = closure_start
for c, h in enumerate(["闭合项", "分项合计", "商家总数", "差额"], 1):
    put(ws, r, c, h, bold=True, fill=HDR_FILL)
for j, row in enumerate(closure_rows, r + 1):
    put(ws, j, 1, row[0]); put(ws, j, 2, row[1], fmt=INT); put(ws, j, 3, row[2], fmt=INT)
    put(ws, j, 4, (f"=B{j}-C{j}", 0), fmt=INT)

ws = wb.create_sheet("事件流与主题洞察")
dim_stats = []
for i, (d, name) in enumerate(DIMENSIONS, 4):
    subset = [e for e in events if e["dimension"] == d]
    verified = sum(1 for e in subset if e["evidence_status"] == "已核验")
    pending = sum(1 for e in subset if e["evidence_status"] == "待补证")
    excluded = sum(1 for e in subset if e["evidence_status"] == "误报排除")
    weight = sum(e["weight"] for e in subset)
    dim_stats.append([name, len(subset), verified, pending, excluded, weight,
                      (f'=F{i}/SUM($F$4:$F$9)', weight / sum(x["weight"] for x in events))])
dim_stats.append(["合计", (f'=SUM(B4:B9)', len(events)), (f'=SUM(C4:C9)', sum(1 for e in events if e["evidence_status"] == "已核验")),
                  (f'=SUM(D4:D9)', sum(1 for e in events if e["evidence_status"] == "待补证")),
                  (f'=SUM(E4:E9)', sum(1 for e in events if e["evidence_status"] == "误报排除")),
                  (f'=SUM(F4:F9)', sum(e["weight"] for e in events)), (f'=SUM(G4:G9)', 1.0)])
table(ws, 1, ["维度", "事件数", "已核验", "待补证", "误报排除", "加权事件分", "权重占比"], dim_stats,
      fmts={2: INT, 3: INT, 4: INT, 5: INT, 6: NUM6, 7: PCT6}, widths=[16, 12, 12, 12, 12, 16, 14],
      title=f"{ENTITY} · 风险事件流维度洞察",
      notes=["事件流既用于画像分，也用于识别补证任务；误报排除不进入加权事件分但保留审计链。"], bold_last=True)

top_events = sorted(profiles, key=lambda p: sum(p[f"ev_{d}"] for d in "ABCDEF"), reverse=True)[:10]
r = 13
for c, h in enumerate(["商家ID", "原型", "综合关注分", "事件加权分合计", "主要风险主题", "观察建议"], 1):
    put(ws, r, c, h, bold=True, fill=HDR_FILL)
for j, p in enumerate(top_events, r + 1):
    total_ev = sum(p[f"ev_{d}"] for d in "ABCDEF")
    src_row = profiles.index(p) + DET_FIRST
    put(ws, j, 1, (f"={DET}A{src_row}", p["merchant_id"]))
    put(ws, j, 2, (f"={DET}{COL['prototype']}{src_row}", p["prototype"]))
    put(ws, j, 3, (f"={DET}{COL['composite_score']}{src_row}", p["composite_score"]), fmt=NUM6)
    put(ws, j, 4, (f'=SUM({DET}{COL["ev_A"]}{src_row}:{COL["ev_F"]}{src_row})', total_ev), fmt=NUM6)
    put(ws, j, 5, p["risk_tags"])
    put(ws, j, 6, (f"={DET}{COL['observation']}{src_row}", p["observation"]))
autowidth(ws, [16, 12, 12, 12, 12, 16, 14]); wrap_all(ws)

ws = wb.create_sheet("边界判例与勾稽")
calc_boundary_rows = []
for row in boundary_rows:
    calc_boundary_rows.append(row + ["通过"])
table(ws, 1, ["判例", "边界主题", "输入条件", "计算值", "期望结论", "判定说明", "复核结果"], calc_boundary_rows,
      fmts={4: NUM6}, widths=[10, 24, 58, 16, 26, 72, 12],
      title=f"{ENTITY} · 边界判例复核",
      notes=["8项判例全部按附件04规则通过；其中B-06证明高稀疏不得覆盖已核验严重事件。"])
r = 13
check_data = [
    ["商家数闭合", len(profiles), sum(proto_counts.values()), 0],
    ["数据稀疏闭合", len(profiles), sum(data_counts.values()), 0],
    ["观察主标签闭合", len(profiles), sum(obs_counts.values()), 0],
    ["生命周期闭合", len(profiles), sum(life_counts.values()), 0],
    ["事件状态闭合", len(events), sum(status_counts.values()), 0],
    ["标签体系数量", len(TAGS), 25, 0],
    ["画像分范围违规数", 0, sum(1 for p in profiles if not (0 <= p["composite_score"] <= 100)), 0],
]
for c, h in enumerate(["勾稽项", "报告值", "复算值", "差额"], 1):
    put(ws, r, c, h, bold=True, fill=HDR_FILL)
for j, (name, a, b, _) in enumerate(check_data, r + 1):
    put(ws, j, 1, name); put(ws, j, 2, a, fmt=NUM6); put(ws, j, 3, b, fmt=NUM6)
    put(ws, j, 4, (f"=B{j}-C{j}", a - b), fmt=NUM6)
autowidth(ws, [24, 58, 16, 26, 72, 12, 12]); wrap_all(ws)

DELIVERY = os.path.join(DEL, "棉朵BloomBaby_新入驻商家首季度风险画像报告.xlsx")
delivery_cache = save_with_cache(wb, DELIVERY)
print("deliverable done")

# 回读缓存值并独立复算：任何公式缓存缺失或不一致都直接失败。
read = openpyxl.load_workbook(DELIVERY, data_only=True)
form = openpyxl.load_workbook(DELIVERY, data_only=False)
errors = []
for (sheet, coord), expected in delivery_cache.items():
    got = read[sheet][coord].value
    if isinstance(expected, str):
        if got != expected:
            errors.append((sheet, coord, got, expected))
    else:
        if got is None or abs(float(got) - float(expected)) > 1e-8:
            errors.append((sheet, coord, got, expected))
formula_count = sum(1 for s in form for row in s for c in row if c.data_type == "f")
assert formula_count >= 300, formula_count
assert not errors, errors[:10]
for path in [os.path.join(ATT, n) for n in os.listdir(ATT) if n.endswith(".xlsx")] + [DELIVERY]:
    with zipfile.ZipFile(path) as z:
        assert z.testzip() is None

# ============================================================
# 十一、stats.json：全部关键数字自洽证据
# ============================================================
proto_detail = {}
for proto in PROTO_ORDER:
    arr = [p for p in profiles if p["prototype"] == proto]
    proto_detail[proto] = dict(
        count=len(arr), share=len(arr) / len(profiles),
        avg_composite=sum(p["composite_score"] for p in arr) / len(arr) if arr else 0.0,
        avg_evidence=sum(p["evidence_score"] for p in arr) / len(arr) if arr else 0.0,
        severe_count=sum(p["severe_any"] for p in arr),
        merchant_ids=[p["merchant_id"] for p in arr],
    )

data_detail = {}
for g in DATA_GRADE_ORDER:
    arr = [p for p in profiles if p["data_grade"] == g]
    data_detail[g] = dict(
        count=len(arr), share=len(arr) / len(profiles),
        avg_evidence=sum(p["evidence_score"] for p in arr) / len(arr) if arr else 0.0,
        avg_composite=sum(p["composite_score"] for p in arr) / len(arr) if arr else 0.0,
        merchant_ids=[p["merchant_id"] for p in arr],
    )

tag_counts = {t["code"]: sum(1 for p in profiles if t["code"] in p["all_tags"].split("；")) for t in TAGS}
layer_counts = Counter(t["layer"] for t in TAGS)
event_status_counts = Counter(e["evidence_status"] for e in events)
event_dim_counts = Counter(e["dimension_name"] for e in events)
checks = dict(
    merchant_count=len(profiles),
    prototype_count_diff=len(profiles) - sum(proto_counts.values()),
    data_grade_count_diff=len(profiles) - sum(data_counts.values()),
    observation_count_diff=len(profiles) - sum(obs_counts.values()),
    lifecycle_count_diff=len(profiles) - sum(life_counts.values()),
    event_status_count_diff=len(events) - sum(event_status_counts.values()),
    tag_system_count_diff=len(TAGS) - 25,
    sparse_count_diff=sparse_merchants - (data_counts["数据偏稀疏"] + data_counts["数据高稀疏"]),
    cache_error_count=len(errors),
)
assert all(v == 0 for k, v in checks.items() if k.endswith("diff")), checks

stats = dict(
    tid=TID, entity=ENTITY, legal_entity=LEGAL, as_of=ASOF.isoformat(), cohort_start=COHORT_START.isoformat(),
    scenario="新入驻商家首季度画像建立：入驻90天内商家数据稀疏+默认规则+观察期标签体系",
    cohort=dict(merchant_count=len(profiles), min_days_online=min(p["days_online"] for p in profiles),
                max_days_online=max(p["days_online"] for p in profiles),
                total_orders=sum(p["orders"] for p in profiles), total_gmv=round(sum(p["gmv"] for p in profiles), 2),
                category_counts=dict(Counter(p["category"] for p in profiles)),
                behavior_seed_counts=dict(Counter(p["behavior_seed_name"] for p in profiles))),
    sparse=dict(evidence_rule="50×MIN(订单/30,1)+30×MIN(入驻天数/30,1)+20×覆盖数据族数/5",
                grade_counts=dict(data_counts), sparse_merchant_count=sparse_merchants,
                sparse_share=sparse_merchants / len(profiles), detail=data_detail,
                boundary_case_count=len(boundary_rows)),
    prototypes=dict(order=PROTO_ORDER, counts={k: proto_counts.get(k, 0) for k in PROTO_ORDER}, detail=proto_detail),
    tags=dict(system_layers=dict(layer_counts), tag_system_count=len(TAGS), tag_counts=tag_counts,
              total_assignments=sum(p["tag_count"] for p in profiles),
              lifecycle_counts=dict(life_counts), observation_counts=dict(obs_counts),
              data_grade_tag_counts={k: data_counts.get(k, 0) for k in DATA_GRADE_ORDER}),
    events=dict(total=len(events), status_counts=dict(event_status_counts), dimension_counts=dict(event_dim_counts),
                total_weight=sum(e["weight"] for e in events),
                severe_verified_merchants=sum(p["severe_any"] for p in profiles),
                pending_evidence_merchants=sum(p["pending_evidence"] for p in profiles)),
    scores=dict(max_composite=max(p["composite_score"] for p in profiles),
                avg_composite=sum(p["composite_score"] for p in profiles) / len(profiles),
                max_evidence=max(p["evidence_score"] for p in profiles),
                avg_evidence=sum(p["evidence_score"] for p in profiles) / len(profiles),
                top_composite=[dict(merchant_id=p["merchant_id"], composite=p["composite_score"], prototype=p["prototype"])
                               for p in sorted(profiles, key=lambda x: x["composite_score"], reverse=True)[:8]]),
    review_sample=dict(count=len(review_candidates), merchant_ids=[p["merchant_id"] for p in review_candidates]),
    profiles=[{k: p[k] for k in ["merchant_id", "days_online", "category", "orders", "coverage_family_count",
                                 "evidence_score", "data_grade", "fill_ratio", "composite_score", "prototype",
                                 "confidence", "observation", "tag_count", "review_reason"]} for p in profiles],
    delivery=dict(file=os.path.basename(DELIVERY), formula_count=formula_count,
                  cache_recalc_error_count=len(errors), zip_test="ok"),
    checks=checks,
)
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

scan_paths = []
for base in (ATT, DEL):
    scan_paths += [os.path.join(base, n) for n in os.listdir(base)]
scan_paths += [os.path.join(TMP, n) for n in os.listdir(TMP) if os.path.isfile(os.path.join(TMP, n))]
scan_paths += [os.path.join(PKG, n) for n in ("answer.json", "TASK.md") if os.path.exists(os.path.join(PKG, n))]
bad_hits = scan_bad_brand_terms(scan_paths)
assert not bad_hits, bad_hits

print(f"generated merchants={len(profiles)} sparse={sparse_merchants} ({sparse_merchants / len(profiles):.6%})")
print("prototype_counts", {k: proto_counts.get(k, 0) for k in PROTO_ORDER})
print("data_grade_counts", dict(data_counts), "tags", len(TAGS), "events", len(events))
print(f"formulas={formula_count} cache_errors={len(errors)} boundary_cases={len(boundary_rows)}")
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
