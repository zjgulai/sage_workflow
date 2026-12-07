#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037418725166889 客户分层与画像工作流 > 计算客户生命周期价值（P1，meta_hit=true）
场景：棉朵BloomBaby 存量会员 2026 财年（FY2026）年度 CLV 核算。
核心机制：历史净贡献=GMV-退货金额-权益成本-物流补贴（逐单口径）；
预测价值=月均净贡献×T，T=留存曲线贡献月数和×有效订单数频次系数；
年度 CLV=历史净贡献+预测价值；S/A/B/C 分层 + 注册渠道 CLV 交叉 + 边界判例。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。所有统计均由明细重算。
"""
import json
import os
import sys
import random
from collections import Counter, defaultdict
from datetime import date, timedelta

import openpyxl

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import autowidth, style_header, wrap_all, write_title  # noqa: E402

TID = "7709037418725166889"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

FY_START = date(2025, 12, 1)
FY_END = date(2026, 11, 30)
BASE_DATE = date(2026, 12, 1)
FY_LABEL = "FY2026（2025-12-01~2026-11-30）"
REPORT_NAME = "棉朵BloomBaby存量会员2026年度CLV核算报告"
SEED = 770903
rng = random.Random(SEED)

# ------------------------- 渠道口径（附件03源数据） -------------------------
CHANNELS = ["天猫", "京东", "抖音", "私域小程序", "线下门店"]
# 渠道 -> (权益成本率, 物流补贴率)；权益成本=优惠券+积分+赠品分摊，物流补贴=运费补贴，均按下单渠道口径逐单已入账
CH_RATE = {
    "天猫": (0.08, 0.03),
    "京东": (0.09, 0.03),
    "抖音": (0.12, 0.04),
    "私域小程序": (0.06, 0.04),
    "线下门店": (0.04, 0.01),
}
CH_NOTE = {
    "天猫": "平台旗舰店，券+积分分摊为权益成本主项，仓配物流补贴中等",
    "京东": "自营/POP混合，权益成本略高（价保+PLUS券），物流补贴中等",
    "抖音": "达人分佣并入权益成本口径，权益与物流补贴率为全渠道最高",
    "私域小程序": "社群券+赠品为主，权益成本率低，物流补贴率中等偏高",
    "线下门店": "到店自提为主物流补贴极低，权益成本以会员折扣为主",
}

# ------------------------- 活跃度×留存曲线×T值（附件04源数据） -------------------------
ACT_BANDS = ["高活跃", "中活跃", "沉默"]
# 月度留存贡献率（r_m，基准日后第1~12月），Σr 为预期贡献月数基准
RETENTION_CURVE = {
    "高活跃": [0.95, 0.90, 0.85, 0.80, 0.75, 0.70, 0.65, 0.60, 0.55, 0.50, 0.45, 0.30],
    "中活跃": [0.70, 0.60, 0.50, 0.45, 0.35, 0.30, 0.25, 0.25, 0.20, 0.15, 0.15, 0.10],
    "沉默": [0.45, 0.35, 0.25, 0.20, 0.15, 0.15, 0.10, 0.10, 0.10, 0.05, 0.05, 0.05],
}
CURVE_SUM = {k: round(sum(v), 2) for k, v in RETENTION_CURVE.items()}
assert CURVE_SUM == {"高活跃": 8.0, "中活跃": 4.0, "沉默": 2.0}, CURVE_SUM
FREQ_BANDS = ["1单", "2单", "3~5单", "≥6单"]
FREQ_FACTOR = {"1单": 0.5, "2单": 1.0, "3~5单": 1.5, "≥6单": 2.0}
T_TABLE = {a: {f: int(round(CURVE_SUM[a] * FREQ_FACTOR[f])) for f in FREQ_BANDS} for a in ACT_BANDS}
# T_TABLE = 高活跃{4,8,12,16} 中活跃{2,4,6,8} 沉默{1,2,3,4}

# ------------------------- 分层阈值（CLV-007） -------------------------
TIER_DEF = [("S级", 12000.0), ("A级", 5000.0), ("B级", 2000.0), ("C级", 0.0)]
TIER_LABEL = {"S级": "S级(≥12,000元)", "A级": "A级(5,000~12,000元)", "B级": "B级(2,000~5,000元)", "C级": "C级(<2,000元)"}


def tier_of(clv):
    for name, lo in TIER_DEF:
        if clv >= lo:
            return name
    return "C级"


# ------------------------- 会员画像表 -------------------------
# mm(cid, 渠道, 等级, 订单数, 最近下单距基准天数下限lo, 上限hi, 客单下限, 客单上限, tag)
def mm(cid, ch, lvl, n, lo, hi, tlo, thi, tag=""):
    return dict(cid=cid, ch=ch, lvl=lvl, n=n, lo=lo, hi=hi, tlo=tlo, thi=thi, tag=tag)


def fm(cid, ch, lvl, orders):
    """固定订单会员：orders = [(date,渠道,gmv,退货金额,状态)]"""
    return dict(cid=cid, ch=ch, lvl=lvl, fixed=orders, tag="fixed")


MEMBERS = [
    # ---- 天猫 20 ----
    mm("MB-001", "天猫", "黑金", 8, 5, 45, 600, 1400),
    mm("MB-002", "天猫", "金卡", 7, 10, 55, 500, 1100),
    fm("MB-003", "天猫", "普通", [(date(2026, 4, 16), "天猫", 268.00, 268.00, "已退款")]),
    mm("MB-004", "天猫", "金卡", 6, 8, 50, 550, 1000),
    mm("MB-005", "天猫", "银卡", 4, 3, 80, 300, 750, "has_partial"),
    mm("MB-006", "天猫", "银卡", 5, 20, 120, 350, 700),
    mm("MB-007", "天猫", "银卡", 3, 60, 140, 320, 680),
    fm("MB-008", "天猫", "金卡", [
        (date(2026, 6, 10), "天猫", 1123.60, 0.0, "已完成"),
        (date(2026, 8, 5), "天猫", 1123.60, 0.0, "已完成"),
        (date(2026, 9, 25), "天猫", 1123.60, 0.0, "已完成"),
        (date(2026, 11, 8), "天猫", 1123.60, 0.0, "已完成"),
    ]),  # 分层临界埋点：净贡献4,000.00、月数6、T=12 → CLV=12,000.04 恰越S线
    mm("MB-009", "天猫", "银卡", 4, 95, 160, 300, 700),
    mm("MB-010", "天猫", "银卡", 3, 110, 170, 320, 650),
    mm("MB-011", "天猫", "普通", 2, 5, 70, 180, 450),
    mm("MB-012", "天猫", "普通", 1, 30, 120, 200, 420),
    mm("MB-013", "天猫", "银卡", 2, 85, 150, 220, 480),
    mm("MB-014", "天猫", "普通", 2, 40, 110, 150, 400),
    mm("MB-015", "天猫", "银卡", 5, 25, 100, 280, 720, "has_refund"),
    mm("MB-016", "天猫", "普通", 1, 130, 210, 160, 380),
    mm("MB-017", "天猫", "普通", 2, 181, 240, 260, 580),
    mm("MB-018", "天猫", "普通", 3, 200, 290, 240, 560),
    mm("MB-019", "天猫", "普通", 2, 240, 330, 200, 500),
    mm("MB-020", "天猫", "银卡", 3, 185, 260, 280, 620),
    # ---- 京东 15 ----
    mm("MB-021", "京东", "黑金", 7, 5, 50, 650, 1400),
    mm("MB-022", "京东", "金卡", 6, 10, 60, 600, 1300),
    mm("MB-023", "京东", "银卡", 5, 5, 90, 350, 900),
    mm("MB-024", "京东", "银卡", 4, 20, 110, 350, 850),
    mm("MB-025", "京东", "银卡", 4, 90, 90, 360, 800, "fix_last"),   # 末单 2026-09-02，恰90天→高活跃
    mm("MB-026", "京东", "银卡", 4, 91, 91, 360, 800, "fix_last"),   # 末单 2026-09-01，恰91天→中活跃
    mm("MB-027", "京东", "银卡", 3, 70, 160, 380, 750),
    mm("MB-028", "京东", "银卡", 4, 100, 170, 360, 800),
    mm("MB-029", "京东", "普通", 2, 10, 90, 200, 480),
    mm("MB-030", "京东", "普通", 1, 40, 130, 220, 450),
    mm("MB-031", "京东", "银卡", 2, 95, 175, 250, 520),
    mm("MB-032", "京东", "普通", 1, 150, 210, 180, 400),
    mm("MB-033", "京东", "普通", 2, 30, 140, 200, 460),
    mm("MB-034", "京东", "银卡", 3, 190, 280, 300, 680),
    mm("MB-035", "京东", "普通", 2, 185, 320, 260, 600),
    # ---- 抖音 18 ----
    mm("MB-036", "抖音", "金卡", 7, 5, 50, 300, 700),
    mm("MB-037", "抖音", "银卡", 4, 10, 80, 180, 450),
    mm("MB-038", "抖音", "银卡", 3, 30, 120, 200, 480),
    mm("MB-039", "抖音", "银卡", 4, 60, 140, 160, 420),
    mm("MB-040", "抖音", "普通", 3, 80, 160, 180, 400),
    mm("MB-041", "抖音", "银卡", 4, 15, 95, 200, 460),
    mm("MB-042", "抖音", "普通", 2, 5, 60, 100, 320),
    mm("MB-043", "抖音", "普通", 1, 20, 100, 90, 300),
    mm("MB-044", "抖音", "普通", 2, 45, 130, 120, 350),
    mm("MB-045", "抖音", "普通", 1, 70, 150, 100, 330),
    mm("MB-046", "抖音", "银卡", 2, 120, 190, 140, 380),
    mm("MB-047", "抖音", "普通", 2, 180, 180, 200, 500, "fix_last"),  # 末单 2026-06-04，恰180天→中活跃
    mm("MB-048", "抖音", "普通", 2, 181, 181, 200, 500, "fix_last"),  # 末单 2026-06-03，恰181天→沉默
    mm("MB-049", "抖音", "普通", 2, 30, 150, 110, 340),
    mm("MB-050", "抖音", "普通", 1, 90, 200, 95, 300),
    mm("MB-051", "抖音", "普通", 2, 190, 300, 140, 400),
    mm("MB-052", "抖音", "普通", 1, 200, 330, 110, 360),
    mm("MB-053", "抖音", "普通", 2, 181, 340, 130, 380),
    # ---- 私域小程序 17 ----
    mm("MB-054", "私域小程序", "黑金", 9, 2, 40, 700, 1600),
    mm("MB-055", "私域小程序", "黑金", 8, 5, 45, 750, 1500),
    mm("MB-056", "私域小程序", "金卡", 8, 8, 50, 700, 1400),
    mm("MB-057", "私域小程序", "金卡", 7, 15, 60, 650, 1300),
    mm("MB-058", "私域小程序", "金卡", 7, 10, 55, 700, 1500, "xch"),  # 跨渠道复购
    mm("MB-059", "私域小程序", "银卡", 5, 10, 80, 420, 900),
    mm("MB-060", "私域小程序", "银卡", 4, 30, 110, 400, 850),
    mm("MB-061", "私域小程序", "银卡", 5, 50, 130, 380, 800),
    mm("MB-062", "私域小程序", "银卡", 4, 90, 160, 420, 780),
    mm("MB-063", "私域小程序", "银卡", 3, 110, 170, 350, 700),
    mm("MB-064", "私域小程序", "银卡", 4, 20, 100, 400, 820),
    mm("MB-065", "私域小程序", "普通", 2, 20, 90, 220, 500),
    mm("MB-066", "私域小程序", "普通", 1, 60, 140, 260, 480),
    mm("MB-067", "私域小程序", "普通", 2, 100, 180, 240, 520),
    mm("MB-068", "私域小程序", "普通", 1, 150, 200, 200, 420),
    mm("MB-069", "私域小程序", "银卡", 3, 190, 300, 320, 680),
    mm("MB-070", "私域小程序", "普通", 2, 181, 290, 280, 600),
    # ---- 线下门店 10 ----
    mm("MB-071", "线下门店", "黑金", 8, 3, 45, 800, 1700),
    fm("MB-072", "线下门店", "银卡", [
        (date(2026, 10, 28), "线下门店", 1180.00, 0.0, "已完成"),
        (date(2026, 11, 19), "线下门店", 960.00, 0.0, "已完成"),
    ]),  # 年内首单晚（2026-10），活跃月数=2，预测置信度低
    mm("MB-073", "线下门店", "金卡", 7, 5, 50, 750, 1600),
    mm("MB-074", "线下门店", "金卡", 6, 10, 60, 800, 1500),
    mm("MB-075", "线下门店", "银卡", 5, 20, 90, 500, 1100),
    mm("MB-076", "线下门店", "银卡", 4, 60, 140, 550, 1000),
    mm("MB-077", "线下门店", "银卡", 3, 100, 160, 520, 950),
    mm("MB-078", "线下门店", "普通", 2, 30, 120, 260, 600),
    mm("MB-079", "线下门店", "普通", 1, 80, 170, 300, 580),
    mm("MB-080", "线下门店", "普通", 2, 190, 280, 420, 820),
]
assert len(MEMBERS) == 80
assert Counter(m["ch"] for m in MEMBERS) == {"天猫": 20, "京东": 15, "抖音": 18, "私域小程序": 17, "线下门店": 10}

CITY_TIERS = ["一线", "新一线", "二线", "三线及以下"]
XCH_PLAN = ["私域小程序", "天猫", "线下门店", "私域小程序", "天猫", "私域小程序", "线下门店"]

# ------------------------- 注册日期与订单生成 -------------------------
member_info = {}   # cid -> dict(reg_date, city)
orders = []        # 订单 dict 列表


def add_order(cid, d, ch, gmv, refund, status):
    br, lr = CH_RATE[ch]
    orders.append({
        "cid": cid, "date": d, "ch": ch, "gmv": round(gmv, 2),
        "refund": round(refund, 2), "benefit": round(gmv * br, 2),
        "logi": round(gmv * lr, 2), "status": status,
    })


def rand_date(d_lo, d_hi):
    """[d_lo, d_hi] 区间内均匀取日期"""
    return d_lo + timedelta(days=rng.randint(0, (d_hi - d_lo).days))


for m in MEMBERS:
    cid = m["cid"]
    # 注册日期：忠实会员更早，统一 2023-01-01~2025-10-31，存量口径<2025-12-01
    if m["lvl"] in ("黑金", "金卡"):
        reg_lo, reg_hi = date(2023, 1, 1), date(2025, 6, 30)
    else:
        reg_lo, reg_hi = date(2024, 3, 1), date(2025, 10, 31)
    member_info[cid] = {"reg_date": rand_date(reg_lo, reg_hi),
                        "city": rng.choices(CITY_TIERS, weights=[22, 30, 28, 20])[0]}
    if "fixed" in m:
        for d, ch, gmv, refund, status in m["fixed"]:
            add_order(cid, d, ch, gmv, refund, status)
        continue
    n, lo, hi = m["n"], m["lo"], m["hi"]
    last = BASE_DATE - timedelta(days=rng.randint(lo, hi))
    first_span = (last - FY_START).days
    others = set()
    while len(others) < n - 1:
        others.add(FY_START + timedelta(days=rng.randint(0, max(first_span, 0))))
    dates = sorted(others) + [last]
    for i, d in enumerate(dates):
        if m["tag"] == "xch":
            ch = XCH_PLAN[i % len(XCH_PLAN)]
        else:
            ch = m["ch"] if rng.random() < 0.88 else rng.choice([c for c in CHANNELS if c != m["ch"]])
        gmv = round(rng.uniform(m["tlo"], m["thi"]), 2)
        roll = rng.random()
        if m["tag"] == "has_refund" and i == 1:
            status, refund = "已退款", gmv
        elif m["tag"] == "has_partial" and i == 1:
            status, refund = "部分退货", round(gmv * 0.3, 2)
        elif roll < 0.05:
            status, refund = "已退款", gmv
        elif roll < 0.13:
            status, refund = "部分退货", round(gmv * rng.uniform(0.1, 0.4), 2)
        else:
            status, refund = "已完成", 0.0
        add_order(cid, d, ch, gmv, refund, status)

orders.sort(key=lambda o: (o["date"], o["cid"]))
for i, o in enumerate(orders, 1):
    o["oid"] = f"DD-2026-{i:04d}"

# ------------------------- CLV 逐会员计算 -------------------------
def act_band(days):
    if days <= 90:
        return "高活跃"
    if days <= 180:
        return "中活跃"
    return "沉默"


def freq_band(n_valid):
    if n_valid <= 0:
        return "0单"
    if n_valid == 1:
        return "1单"
    if n_valid == 2:
        return "2单"
    if n_valid <= 5:
        return "3~5单"
    return "≥6单"


clv_rows = []
for m in MEMBERS:
    cid = m["cid"]
    oc = [o for o in orders if o["cid"] == cid]
    n_all = len(oc)
    n_valid = sum(1 for o in oc if o["status"] != "已退款")
    gmv_sum = round(sum(o["gmv"] for o in oc), 2)
    refund_sum = round(sum(o["refund"] for o in oc), 2)
    benefit_sum = round(sum(o["benefit"] for o in oc), 2)
    logi_sum = round(sum(o["logi"] for o in oc), 2)
    hist_nc = round(gmv_sum - refund_sum - benefit_sum - logi_sum, 2)
    first, last = oc[0]["date"], oc[-1]["date"]
    months = (last.year - first.year) * 12 + (last.month - first.month) + 1
    mu = round(hist_nc / months, 2)
    days = (BASE_DATE - last).days
    act = act_band(days)
    fb = freq_band(n_valid)
    T = T_TABLE[act][fb] if n_valid > 0 else 0
    pred = round(mu * T, 2) if hist_nc > 0 else 0.0   # CLV-008：历史净贡献≤0 不外推
    clv = round(hist_nc + pred, 2)
    notes = []
    if n_valid == 0:
        notes.append("年内仅已退款单：有效订单0，T=0，CLV为负（权益与物流成本沉没）")
    if hist_nc <= 0 and n_valid > 0:
        notes.append("历史净贡献≤0，预测价值按0计")
    if months <= 3:
        notes.append(f"活跃月数={months}，首单距基准日近，预测置信度低")
    if len(set(o["ch"] for o in oc)) > 1:
        notes.append("跨渠道下单：净贡献按订单下单渠道成本口径入账")
    clv_rows.append({
        "cid": cid, "reg_ch": m["ch"], "lvl": m["lvl"], "city": member_info[cid]["city"],
        "reg_date": member_info[cid]["reg_date"],
        "n_all": n_all, "n_valid": n_valid, "gmv": gmv_sum, "refund": refund_sum,
        "benefit": benefit_sum, "logi": logi_sum, "nc": hist_nc,
        "first": first, "last": last, "months": months, "mu": mu,
        "days": days, "act": act, "fb": fb, "T": T, "pred": pred, "clv": clv,
        "tier": None, "note": "；".join(notes),
    })
clv_rows.sort(key=lambda r: -r["clv"])
for i, r in enumerate(clv_rows, 1):
    r["rank"] = i
    r["tier"] = tier_of(r["clv"])

N = len(clv_rows)
tot_gmv = round(sum(r["gmv"] for r in clv_rows), 2)
tot_refund = round(sum(r["refund"] for r in clv_rows), 2)
tot_benefit = round(sum(r["benefit"] for r in clv_rows), 2)
tot_logi = round(sum(r["logi"] for r in clv_rows), 2)
tot_nc = round(sum(r["nc"] for r in clv_rows), 2)
tot_pred = round(sum(r["pred"] for r in clv_rows), 2)
tot_clv = round(sum(r["clv"] for r in clv_rows), 2)
avg_clv = round(tot_clv / N, 2)
n_orders_all = sum(r["n_all"] for r in clv_rows)
n_orders_valid = sum(r["n_valid"] for r in clv_rows)
n_refund_orders = sum(1 for o in orders if o["status"] == "已退款")
n_partial_orders = sum(1 for o in orders if o["status"] == "部分退货")

# 分层汇总
tier_stats = {}
for name, _ in TIER_DEF:
    grp = [r for r in clv_rows if r["tier"] == name]
    tier_stats[name] = dict(
        n=len(grp), pct=round(len(grp) / N * 100, 1),
        nc=round(sum(r["nc"] for r in grp), 2),
        pred=round(sum(r["pred"] for r in grp), 2),
        clv=round(sum(r["clv"] for r in grp), 2),
        avg=round(sum(r["clv"] for r in grp) / len(grp), 2) if grp else 0.0,
    )
sa_n = tier_stats["S级"]["n"] + tier_stats["A级"]["n"]
sa_clv = round(tier_stats["S级"]["clv"] + tier_stats["A级"]["clv"], 2)
sa_share = round(sa_clv / tot_clv * 100, 1)

# 渠道交叉（按注册渠道）
ch_stats = {}
for ch in CHANNELS:
    grp = [r for r in clv_rows if r["reg_ch"] == ch]
    ch_stats[ch] = dict(
        n=len(grp), pct=round(len(grp) / N * 100, 1),
        gmv=round(sum(r["gmv"] for r in grp), 2),
        nc=round(sum(r["nc"] for r in grp), 2),
        pred=round(sum(r["pred"] for r in grp), 2),
        clv=round(sum(r["clv"] for r in grp), 2),
        avg=round(sum(r["clv"] for r in grp) / len(grp), 2),
    )

# 下单渠道交叉（订单维度复核）
po_stats = {}
for ch in CHANNELS:
    oc = [o for o in orders if o["ch"] == ch]
    po_stats[ch] = dict(
        orders=len(oc), gmv=round(sum(o["gmv"] for o in oc), 2),
        refund=round(sum(o["refund"] for o in oc), 2),
        benefit=round(sum(o["benefit"] for o in oc), 2),
        logi=round(sum(o["logi"] for o in oc), 2),
        nc=round(sum(o["gmv"] - o["refund"] - o["benefit"] - o["logi"] for o in oc), 2),
    )

# 活跃度联动
act_stats = {}
for a in ACT_BANDS:
    grp = [r for r in clv_rows if r["act"] == a]
    act_stats[a] = dict(
        n=len(grp), pct=round(len(grp) / N * 100, 1),
        curve=CURVE_SUM[a],
        pred=round(sum(r["pred"] for r in grp), 2),
        clv=round(sum(r["clv"] for r in grp), 2),
        avg=round(sum(r["clv"] for r in grp) / len(grp), 2),
    )

# 边界判例（自动检测 + 手工埋点）
def bycid(cid):
    return next(r for r in clv_rows if r["cid"] == cid)


boundary_cases = []
b = bycid("MB-003")
boundary_cases.append(dict(kind="已退款单沉没成本", cid="MB-003",
    desc=f"年内仅1笔已退款单（GMV268.00全额退货）：有效订单0、T=0、历史净贡献{b['nc']}元为负，CLV={b['clv']}元，不放大外推"))
for r in clv_rows:
    if r["clv"] < 0 and r["cid"] != "MB-003":
        boundary_cases.append(dict(kind="负CLV口径", cid=r["cid"],
            desc=f"历史净贡献{r['nc']}元为负（退货+沉没成本超GMV）：预测价值按0计，CLV={r['clv']}元归入C级并标注"))
for cid, d_exp, band in [("MB-025", 90, "高活跃"), ("MB-026", 91, "中活跃"),
                         ("MB-047", 180, "中活跃"), ("MB-048", 181, "沉默")]:
    r = bycid(cid)
    boundary_cases.append(dict(kind="活跃度天数边界", cid=cid,
        desc=f"末单{r['last']}距基准{r['days']}天（判定日{d_exp}天档）：{band}；T={r['T']}、CLV={r['clv']}元"))
b = bycid("MB-072")
boundary_cases.append(dict(kind="年内新单/低置信度", cid="MB-072",
    desc=f"年内首单{b['first']}、活跃月数={b['months']}：月均净贡献被放大，预测置信度低标注；CLV={b['clv']}元"))
b = bycid("MB-058")
boundary_cases.append(dict(kind="跨渠道复购归集", cid="MB-058",
    desc=f"注册渠道私域小程序，年内{len(set(o['ch'] for o in orders if o['cid']=='MB-058'))}个下单渠道：净贡献按订单下单渠道成本口径入账，渠道归集仍按注册渠道"))
b = bycid("MB-015")
refund_o = [o for o in orders if o["cid"] == "MB-015" and o["status"] == "已退款"]
boundary_cases.append(dict(kind="混合退款单口径", cid="MB-015",
    desc=f"年内{b['n_all']}单中{b['n_all']-b['n_valid']}笔已退款（如{refund_o[0]['oid']} GMV{refund_o[0]['gmv']}元）：计入订单总数与活跃月数、不计有效订单数，沉没成本计入历史净贡献使月均摊薄"))
b = bycid("MB-005")
partial_o = [o for o in orders if o["cid"] == "MB-005" and o["status"] == "部分退货"]
boundary_cases.append(dict(kind="部分退货单口径", cid="MB-005",
    desc=f"订单{partial_o[0]['oid']} GMV{partial_o[0]['gmv']}元、退货{partial_o[0]['refund']}元：计有效订单，净贡献=GMV-退货-权益-物流={round(partial_o[0]['gmv']-partial_o[0]['refund']-partial_o[0]['benefit']-partial_o[0]['logi'],2)}元"))
# 分层临界：找每档阈值两侧最近会员
for name, lo in TIER_DEF[:3]:
    below = [r for r in clv_rows if r["clv"] < lo]
    above = [r for r in clv_rows if r["clv"] >= lo]
    if below and above:
        rb = max(below, key=lambda r: r["clv"])
        ra = min(above, key=lambda r: r["clv"])
        boundary_cases.append(dict(kind=f"分层临界{name}", cid=f"{rb['cid']}/{ra['cid']}",
            desc=f"{rb['cid']} CLV={rb['clv']}元<{lo:.0f} → {rb['tier']}；{ra['cid']} CLV={ra['clv']}元≥{lo:.0f} → {ra['tier']}；阈值含下限"))

# ------------------------- xlsx输出助手 -------------------------
def write_sheet(ws, title, headers, rows, widths, freeze="A3"):
    ncol = len(headers)
    write_title(ws, title, ncol)
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, ncol)
    for r_i, row in enumerate(rows, 3):
        for c_i, value in enumerate(row, 1):
            ws.cell(row=r_i, column=c_i, value=value)
    autowidth(ws, widths)
    wrap_all(ws, 2)
    ws.freeze_panes = freeze


def fmt(x):
    return f"{x:,.2f}"


# ------------------------- 附件01：存量会员主数据 -------------------------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "会员主数据"
rows = []
for r in sorted(clv_rows, key=lambda r: r["cid"]):
    rows.append([r["cid"], r["reg_ch"], str(r["reg_date"]), r["lvl"], r["city"], r["n_all"], "存量会员"])
write_sheet(ws, f"棉朵BloomBaby 存量会员主数据（{FY_LABEL}，基准日2026-12-01，共80名）",
            ["会员ID", "注册渠道", "注册日期", "会员等级", "城市层级", "FY2026订单数", "存量口径"],
            rows, [10, 14, 12, 10, 12, 13, 12])
ws = wb.create_sheet("字段口径")
write_sheet(ws, "附件01字段口径", ["字段", "口径"], [
    ["会员ID", "CRM会员主键，MB-001~MB-080"],
    ["注册渠道", "会员首次接触并完成注册的渠道：天猫/京东/抖音/私域小程序/线下门店；渠道CLV交叉分析按此归集"],
    ["注册日期", "会员注册日期，均早于2025-12-01（存量口径）"],
    ["会员等级", "基准日CRM会员等级：普通/银卡/金卡/黑金"],
    ["城市层级", "会员常用地城市层级"],
    ["FY2026订单数", "核算期内全部订单数（含已退款单），与附件02勾稽"],
], [18, 110])
ws = wb.create_sheet("存量口径说明")
write_sheet(ws, "存量会员口径说明", ["项目", "内容"], [
    ["存量会员定义", "2025-12-01前完成注册、且FY2026核算期（2025-12-01~2026-11-30）内产生≥1笔订单的会员，共80名"],
    ["排除范围", "FY2026内无订单的沉睡会员不进入本次年度核算；2025-12-01后注册的新会员不属存量口径（另行新客CLV口径）"],
    ["勾稽", "会员数80与附件02订单明细会员去重数一致；FY2026订单数合计等于附件02订单行数"],
], [20, 110])
wb.save(os.path.join(ATT, "附件01_存量会员主数据.xlsx"))

# ------------------------- 附件02：年度订单与成本明细 -------------------------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "订单明细"
rows = []
for o in orders:
    rows.append([o["oid"], o["cid"], str(o["date"]), o["ch"], o["gmv"], o["refund"], o["benefit"], o["logi"], o["status"]])
write_sheet(ws, f"棉朵BloomBaby 存量会员订单与成本明细（{FY_LABEL}，共{len(orders)}笔）",
            ["订单号", "会员ID", "下单日期", "下单渠道", "GMV(元)", "退货金额(元)", "权益成本(元)", "物流补贴(元)", "订单状态"],
            rows, [14, 10, 12, 13, 11, 12, 12, 12, 10])
ws = wb.create_sheet("字段口径")
write_sheet(ws, "附件02字段口径", ["字段", "口径"], [
    ["GMV", "订单成交金额，人民币口径，未扣退货"],
    ["退货金额", "截至基准日已入账退货金额；已退款单=GMV全额，部分退货单<GMV"],
    ["权益成本", "优惠券+积分+赠品分摊成本，按下单渠道权益成本率逐单入账（渠道率见附件03）"],
    ["物流补贴", "运费补贴，按下单渠道物流补贴率逐单入账（渠道率见附件03）；已履约订单成本不回收"],
    ["订单状态", "已完成/部分退货/已退款；已退款单不计有效订单数，但计入订单总数与活跃月数判定"],
    ["下单渠道", "订单实际成交渠道，可与会员注册渠道不同（跨渠道复购）"],
], [18, 110])
ws = wb.create_sheet("月度汇总")
mon_agg = defaultdict(lambda: [0, 0.0])
for o in orders:
    k = f"{o['date'].year}-{o['date'].month:02d}"
    mon_agg[k][0] += 1
    mon_agg[k][1] += o["gmv"]
rows = [[k, v[0], round(v[1], 2)] for k, v in sorted(mon_agg.items())]
write_sheet(ws, "订单月度分布（勾稽用）", ["月份", "订单数", "GMV合计(元)"], rows, [12, 10, 14])
ws = wb.create_sheet("状态汇总")
st_agg = defaultdict(lambda: [0, 0.0, 0.0])
for o in orders:
    st_agg[o["status"]][0] += 1
    st_agg[o["status"]][1] += o["gmv"]
    st_agg[o["status"]][2] += o["refund"]
rows = [[k, v[0], round(v[1], 2), round(v[2], 2)] for k, v in sorted(st_agg.items())]
write_sheet(ws, "订单状态汇总（勾稽用）", ["订单状态", "订单数", "GMV合计(元)", "退货合计(元)"], rows, [12, 10, 14, 14])
wb.save(os.path.join(ATT, "附件02_年度订单与成本明细.xlsx"))

# ------------------------- 附件03：渠道归集与成本口径 -------------------------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道成本口径"
rows = []
for ch in CHANNELS:
    br, lr = CH_RATE[ch]
    n = ch_stats[ch]["n"]
    rows.append([ch, br, lr, n, CH_NOTE[ch]])
write_sheet(ws, "渠道成本口径与归集（财务部2026-11口径）",
            ["渠道", "权益成本率(占GMV)", "物流补贴率(占GMV)", "存量会员数(注册渠道)", "口径说明"],
            rows, [14, 20, 20, 20, 60])
ws = wb.create_sheet("归集规则")
write_sheet(ws, "渠道归集规则", ["规则", "内容"], [
    ["客户归属", "渠道CLV交叉分析按会员注册渠道归集（附件01注册渠道列），不按下单渠道"],
    ["跨渠道复购", "会员可在多个渠道下单；单笔订单的权益成本/物流补贴按该订单下单渠道成本率入账"],
    ["成本口径", "权益成本=订单GMV×下单渠道权益成本率；物流补贴=订单GMV×下单渠道物流补贴率；退货订单成本已履约不回收"],
    ["复核路径", "下单渠道维度GMV/成本/净贡献合计见附件02明细逐单加总，与本表渠道口径可交叉复核"],
], [18, 110])
ws = wb.create_sheet("渠道结构基准")
rows = []
for ch in CHANNELS:
    s = ch_stats[ch]
    rows.append([ch, s["n"], f"{s['pct']}%", s["gmv"], round(s["gmv"] / s["n"], 2)])
write_sheet(ws, "渠道结构基准（由明细重算）",
            ["注册渠道", "存量会员数", "会员占比", "FY2026 GMV合计(元)", "人均GMV(元)"], rows,
            [14, 12, 10, 18, 14])
wb.save(os.path.join(ATT, "附件03_渠道归集与成本口径.xlsx"))

# ------------------------- 附件04：留存曲线与T值参数 -------------------------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "活跃度留存曲线"
rows = []
for a in ACT_BANDS:
    rows.append([a] + RETENTION_CURVE[a] + [CURVE_SUM[a]])
write_sheet(ws, "活跃度分档留存曲线（基准日后第1~12月预期贡献留存率r_m）",
            ["活跃度", "M+1", "M+2", "M+3", "M+4", "M+5", "M+6", "M+7", "M+8", "M+9", "M+10", "M+11", "M+12", "Σr(贡献月数基准)"],
            rows, [10] + [8] * 12 + [18])
ws = wb.create_sheet("T值查表")
rows = []
for a in ACT_BANDS:
    for f in FREQ_BANDS:
        rows.append([a, f, FREQ_FACTOR[f], T_TABLE[a][f]])
write_sheet(ws, "T值查表（预期剩余贡献月数=Σr×频次系数）",
            ["活跃度", "有效订单数档", "频次系数", "T(月)"], rows, [10, 12, 10, 10])
ws = wb.create_sheet("口径说明")
write_sheet(ws, "附件04口径说明", ["项目", "内容"], [
    ["活跃度分档", "最近下单距基准日≤90天=高活跃；91~180天=中活跃；181~365天=沉默（边界含当日）"],
    ["留存曲线", "r_m为历史同类会员在基准日后第m月的预期贡献留存率，Σr即12个月预期贡献月数基准"],
    ["T值公式", "T=Σr(活跃度)×频次系数(有效订单数档)；频次系数：1单0.5、2单1.0、3~5单1.5、≥6单2.0"],
    ["零有效订单", "有效订单数=0（年内仅已退款单）的会员T=0，预测价值为0"],
    ["保守口径", "历史净贡献≤0的会员预测价值按0计，亏损模式不外推"],
], [20, 110])
wb.save(os.path.join(ATT, "附件04_留存曲线与T值参数.xlsx"))

# ------------------------- 附件05：CLV核算规则与判定口径 -------------------------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "规则总表"
rules = [
    ["CLV-001", "核算范围", f"存量会员80名（2025-12-01前注册且FY2026内≥1笔订单）；核算期{FY_LABEL}；基准日2026-12-01；金额人民币口径"],
    ["CLV-002", "有效订单口径", "订单状态≠已退款为有效订单；已退款单不计有效订单数，但计入订单总数与活跃月数判定（行为真实发生）；部分退货单计有效订单"],
    ["CLV-003", "历史净贡献", "客户历史净贡献=Σ(订单GMV−退货金额−权益成本−物流补贴)，按全部订单（含已退款单）计算；已退款单净贡献为负（权益+物流成本沉没）"],
    ["CLV-004", "活跃月数", "活跃月数=首单自然月~最近下单自然月（含首尾）月数差+1，最小为1；按全部订单日期判定"],
    ["CLV-005", "活跃度分档", "最近下单距基准日≤90天=高活跃；91~180天=中活跃；181~365天=沉默（边界含当日：恰90天属高活跃、恰91天属中活跃、恰180天属中活跃、恰181天属沉默）"],
    ["CLV-006", "预测价值与T值", "月均净贡献=历史净贡献÷活跃月数；T=Σr(活跃度)×频次系数(有效订单数档)，查附件04 T值表；预测价值=月均净贡献×T"],
    ["CLV-007", "年度CLV与分层", "年度CLV=历史净贡献+预测价值；价值分层：S级≥12,000元、A级5,000~12,000元、B级2,000~5,000元、C级<2,000元（阈值含下限）"],
    ["CLV-008", "边界口径", "有效订单数=0的会员T=0；历史净贡献≤0预测价值按0计；年内首单晚、活跃月数≤3的会员预测置信度低须标注；跨渠道客户净贡献按订单下单渠道成本口径入账、渠道归集按注册渠道"],
    ["CLV-009", "输出要求", "输出会员CLV明细（降序）、分层汇总（占比分母=80）、渠道CLV交叉（注册渠道+下单渠道复核）、活跃度×留存联动、边界判例与口径说明，全部数值可复算"],
]
write_sheet(ws, "CLV核算规则 CLV-001~009（年度CLV口径v2.0，2026-12-01生效）",
            ["规则编号", "规则名称", "规则内容"], rules, [10, 20, 110])
ws = wb.create_sheet("分层阈值表")
write_sheet(ws, "价值分层阈值（CLV-007）", ["分层", "阈值(元)", "运营含义"], [
    ["S级", "≥12,000", "核心高价值会员：专属顾问+新品优先+年度权益包"],
    ["A级", "5,000~12,000", "高价值成长会员：品类进阶引导+积分加速"],
    ["B级", "2,000~5,000", "腰部会员：复购唤醒+券包激励"],
    ["C级", "<2,000", "长尾会员：低成本触达+自动化营销"],
], [10, 14, 80])
ws = wb.create_sheet("输出要求")
write_sheet(ws, "报告输出要求（CLV-009）", ["模块", "必须内容"], [
    ["会员CLV明细", "80行降序：订单数/有效订单数/GMV/退货/权益/物流/历史净贡献/活跃月数/月均净贡献/距基准天数/活跃度/T/预测价值/CLV/分层/标注"],
    ["分层汇总", "S/A/B/C客户数、占比(分母=80)、分层CLV合计与平均CLV，人数与CLV合计勾稽=总计行"],
    ["渠道CLV交叉", "注册渠道维度客户数/GMV/历史净贡献/预测价值/CLV合计/平均CLV；下单渠道维度订单数/GMV/成本/净贡献复核"],
    ["活跃度联动", "高活跃/中活跃/沉默人数、平均CLV、预测价值合计与T值联动解读"],
    ["边界判例", "退款单、活跃度天数边界、分层临界、低置信度新单、跨渠道、负CLV逐条口径说明"],
], [20, 110])
wb.save(os.path.join(ATT, "附件05_CLV核算规则与判定口径.xlsx"))

# ------------------------- 交付物 -------------------------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "结论摘要"
top3 = clv_rows[:3]
bot3 = clv_rows[-3:]
summary_rows = [
    ["核算范围", f"存量会员{N}名、FY2026订单{n_orders_all}笔（有效{n_orders_valid}笔、已退款{n_refund_orders}笔、部分退货{n_partial_orders}笔），基准日2026-12-01", "附件01/02"],
    ["历史净贡献", f"FY2026 GMV {fmt(tot_gmv)}元 − 退货{fmt(tot_refund)}元 − 权益成本{fmt(tot_benefit)}元 − 物流补贴{fmt(tot_logi)}元 = {fmt(tot_nc)}元", "会员CLV明细"],
    ["预测价值", f"按活跃度分档×留存曲线×频次系数查T，全量预测价值合计 {fmt(tot_pred)}元", "活跃度×留存联动"],
    ["年度CLV", f"全量CLV合计 {fmt(tot_clv)}元，平均 {fmt(avg_clv)}元/人", "价值分层汇总"],
    ["价值分层", f"S级{tier_stats['S级']['n']}人、A级{tier_stats['A级']['n']}人、B级{tier_stats['B级']['n']}人、C级{tier_stats['C级']['n']}人；S+A共{sa_n}人贡献CLV {fmt(sa_clv)}元（占{sa_share}%）", "价值分层汇总"],
    ["渠道观察", f"平均CLV最高：{max(ch_stats, key=lambda c: ch_stats[c]['avg'])} {fmt(max(s['avg'] for s in ch_stats.values()))}元；最低：{min(ch_stats, key=lambda c: ch_stats[c]['avg'])} {fmt(min(s['avg'] for s in ch_stats.values()))}元", "渠道CLV交叉"],
    ["Top3会员", "；".join(f"{r['cid']} {fmt(r['clv'])}元" for r in top3), "会员CLV明细"],
    ["Bottom3会员", "；".join(f"{r['cid']} {fmt(r['clv'])}元" for r in bot3), "会员CLV明细"],
    ["边界判例", f"共{len(boundary_cases)}类判例：退款单/活跃度天数边界/分层临界/低置信度/跨渠道/负CLV", "边界判例"],
]
write_sheet(ws, f"{REPORT_NAME}——结论摘要（基准日2026-12-01）", ["项目", "结果", "复算位置"], summary_rows, [18, 120, 22])

ws = wb.create_sheet("会员CLV明细")
rows = []
for r in clv_rows:
    rows.append([r["rank"], r["cid"], r["reg_ch"], r["lvl"], r["n_all"], r["n_valid"],
                 r["gmv"], r["refund"], r["benefit"], r["logi"], r["nc"],
                 str(r["first"]), str(r["last"]), r["months"], r["mu"], r["days"],
                 r["act"], r["fb"], r["T"], r["pred"], r["clv"], TIER_LABEL[r["tier"]], r["note"]])
write_sheet(ws, f"存量会员年度CLV明细（{N}行，按CLV降序）",
            ["排名", "会员ID", "注册渠道", "等级", "订单数", "有效订单数", "年度GMV(元)", "退货合计(元)", "权益成本(元)", "物流补贴(元)", "历史净贡献(元)",
             "首单日", "末单日", "活跃月数", "月均净贡献(元)", "距基准天数", "活跃度", "订单数档", "T(月)", "预测价值(元)", "年度CLV(元)", "分层", "标注"],
            rows, [6, 10, 13, 8, 8, 10, 13, 12, 12, 12, 13, 12, 12, 9, 13, 11, 9, 9, 8, 12, 12, 18, 46])

ws = wb.create_sheet("价值分层汇总")
rows = []
for name, lo in TIER_DEF:
    s = tier_stats[name]
    thr = {"S级": "≥12,000", "A级": "5,000~12,000", "B级": "2,000~5,000", "C级": "<2,000"}[name]
    rows.append([TIER_LABEL[name], thr, s["n"], f"{s['pct']}%", s["nc"], s["pred"], s["clv"], s["avg"]])
rows.append(["合计", "—", N, "100%", tot_nc, tot_pred, tot_clv, avg_clv])
write_sheet(ws, "CLV价值分层汇总（占比分母=80，勾稽：分层人数/CLV合计=总计行）",
            ["分层", "阈值(元)", "客户数", "占比", "历史净贡献合计(元)", "预测价值合计(元)", "分层CLV合计(元)", "平均CLV(元)"],
            rows, [22, 14, 9, 9, 18, 16, 16, 14])

ws = wb.create_sheet("渠道CLV交叉")
rows = []
for ch in sorted(ch_stats, key=lambda c: -ch_stats[c]["clv"]):
    s = ch_stats[ch]
    rows.append([ch, s["n"], f"{s['pct']}%", s["gmv"], s["nc"], s["pred"], s["clv"], s["avg"]])
rows.append(["合计", N, "100%", tot_gmv, tot_nc, tot_pred, tot_clv, avg_clv])
write_sheet(ws, "分注册渠道CLV交叉（归集口径：客户归属=注册渠道）",
            ["注册渠道", "客户数", "占比", "FY2026 GMV(元)", "历史净贡献(元)", "预测价值(元)", "CLV合计(元)", "平均CLV(元)"],
            rows, [14, 9, 9, 16, 15, 14, 14, 13])
ws = wb.create_sheet("下单渠道复核")
rows = []
for ch in CHANNELS:
    s = po_stats[ch]
    rows.append([ch, s["orders"], s["gmv"], s["refund"], s["benefit"], s["logi"], s["nc"]])
rows.append(["合计", n_orders_all, tot_gmv, tot_refund, tot_benefit, tot_logi, tot_nc])
write_sheet(ws, "分下单渠道成本与净贡献复核（订单维度逐单加总，与附件02/03勾稽）",
            ["下单渠道", "订单数", "GMV(元)", "退货(元)", "权益成本(元)", "物流补贴(元)", "净贡献(元)"],
            rows, [14, 9, 14, 12, 13, 13, 14])

ws = wb.create_sheet("活跃度×留存联动")
rows = []
for a in ACT_BANDS:
    s = act_stats[a]
    desc = {"高活跃": "T值4~16档，预测贡献最大", "中活跃": "T值2~8档折减，需唤醒动作", "沉默": "T值1~4档，仅计边际贡献"}[a]
    rows.append([a, s["n"], f"{s['pct']}%", s["curve"], s["pred"], s["clv"], s["avg"], desc])
write_sheet(ws, "活跃度分档与留存曲线/T值/CLV联动",
            ["活跃度", "客户数", "占比", "Σr(月)", "预测价值合计(元)", "CLV合计(元)", "平均CLV(元)", "联动说明"],
            rows, [10, 9, 9, 9, 16, 14, 13, 46])

ws = wb.create_sheet("边界判例")
rows = [[i + 1, b["kind"], b["cid"], b["desc"]] for i, b in enumerate(boundary_cases)]
write_sheet(ws, "边界判例与口径处理", ["序号", "判例类型", "对象", "口径处理说明"], rows, [7, 18, 14, 120])

ws = wb.create_sheet("口径说明")
write_sheet(ws, "口径说明与复算索引", ["项目", "说明"], [
    ["历史净贡献", "Σ(GMV−退货−权益成本−物流补贴)，全部订单口径；成本率按下单渠道（附件03）"],
    ["有效订单", "状态≠已退款；已退款单计订单数与活跃月数、不计有效订单数（CLV-002）"],
    ["活跃月数", "首单月~末单月（含首尾）月数差+1，min=1；按全部订单日期（CLV-004）"],
    ["活跃度", "末单距基准≤90高活跃/91~180中活跃/181~365沉默，边界含当日（CLV-005）"],
    ["T值", "Σr(活跃度)×频次系数(订单数档)，查附件04 T值表（CLV-006）"],
    ["年度CLV", "历史净贡献+月均净贡献×T；净贡献≤0不外推（CLV-007/008）"],
    ["渠道交叉", "客户归集=注册渠道；下单渠道为订单维度成本复核口径（CLV-008/009）"],
    ["边界", "CLV为已实现+外推的年度管理口径，非精算现值；适用于分层运营排序"],
], [20, 110])
wb.save(os.path.join(DEL, f"{REPORT_NAME}.xlsx"))

# ------------------------- stats.json -------------------------
stats = {
    "tid": TID,
    "scene": "棉朵BloomBaby 存量会员FY2026年度CLV核算：历史净贡献+留存曲线预测价值+T值分层+渠道交叉",
    "fy": FY_LABEL,
    "base_date": str(BASE_DATE),
    "members": N,
    "orders": {"total": n_orders_all, "valid": n_orders_valid, "refund": n_refund_orders, "partial": n_partial_orders},
    "totals": {
        "gmv": tot_gmv, "refund": tot_refund, "benefit": tot_benefit, "logi": tot_logi,
        "hist_nc": tot_nc, "pred": tot_pred, "clv": tot_clv, "avg_clv": avg_clv,
    },
    "t_table": {a: T_TABLE[a] for a in ACT_BANDS},
    "curve_sum": CURVE_SUM,
    "tier_stats": {k: tier_stats[k] for k, _ in TIER_DEF},
    "sa_count": sa_n, "sa_clv": sa_clv, "sa_share_pct": sa_share,
    "channel_stats": ch_stats,
    "order_channel_stats": po_stats,
    "act_stats": act_stats,
    "top3": [(r["cid"], r["clv"]) for r in clv_rows[:3]],
    "bottom3": [(r["cid"], r["clv"]) for r in clv_rows[-3:]],
    "boundary_cases": boundary_cases,
    "sample_members": {
        cid: {k: bycid(cid)[k] for k in ("n_all", "n_valid", "gmv", "refund", "benefit", "logi", "nc", "months", "mu", "days", "act", "fb", "T", "pred", "clv", "tier")}
        for cid in ("MB-003", "MB-005", "MB-008", "MB-015", "MB-025", "MB-026", "MB-047", "MB-048", "MB-058", "MB-072")
    },
    "seed": SEED,
    "generated_files": {
        "attachments": sorted(os.listdir(ATT)),
        "deliverables": sorted(os.listdir(DEL)),
    },
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1, default=str)

print(f"{TID}: members={N} orders={n_orders_all}(valid={n_orders_valid},refund={n_refund_orders},partial={n_partial_orders})")
print(f"  GMV={tot_gmv} refund={tot_refund} benefit={tot_benefit} logi={tot_logi} nc={tot_nc} pred={tot_pred} clv={tot_clv} avg={avg_clv}")
print(f"  tiers: " + " ".join(f"{k}={tier_stats[k]['n']}({tier_stats[k]['clv']})" for k, _ in TIER_DEF))
print(f"  act: " + " ".join(f"{k}={act_stats[k]['n']}" for k in ACT_BANDS))
print(f"  channels: " + " ".join(f"{c}:n{ch_stats[c]['n']}/avg{ch_stats[c]['avg']}" for c in CHANNELS))
print(f"  top3={stats['top3']} bottom3={stats['bottom3']}")
