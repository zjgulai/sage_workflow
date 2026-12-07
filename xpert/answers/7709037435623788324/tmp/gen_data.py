#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037435623788324 商家风险治理工作流 > 识别商家异常经营（P1，meta_hit=true）
场景：棉朵BloomBaby 双11大促 00:00-11:59 实时异常监控。
     交易激增背景下，以小时级交易明细、大促基线、动态阈值、券核销、价格巡检
     交叉识别刷单/套券/价格异常，并输出实时分级处置工单。
     与参考包「例行巡检28家」及T5「举报线索驱动定向核查」实质区隔：
     本题无举报线索、非例行巡检，对象为64家大促参与商家、768个商家-小时单元。
产出：attachments/ 5份xlsx + deliverables/ 1份7-Sheet含真实Excel公式与OOXML缓存值的xlsx + tmp/stats.json
"""
import json
import math
import os
import random
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import datetime, timedelta

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037435623788324"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

BRAND = "棉朵BloomBaby"
COMPANY = "棉朵（上海）母婴科技有限公司"
PROMO_DATE = "2026-11-11"
DATE_DT = datetime(2026, 11, 11)
HOURS = list(range(12))
HOUR_LABELS = [f"{h:02d}:00-{h:02d}:59" for h in HOURS]
RNG = random.Random(20261111)

# ============================================================
# 一、监控对象、类目与大促基线参数
# ============================================================
CAT_SPECS = [
    # 类目, 商家数, 价格下限, 价格上限, 价格降幅阈值, 小时爆发系数（相对普通周同时段）
    ("纸尿裤拉拉裤", 16, 79, 169, 0.12, [4.2, 3.5, 2.6, 2.0, 1.8, 2.1, 2.4, 2.7, 3.0, 3.3, 3.6, 4.0]),
    ("婴童洗护", 14, 39, 129, 0.15, [3.6, 3.0, 2.3, 1.8, 1.7, 2.0, 2.3, 2.5, 2.8, 3.1, 3.4, 3.7]),
    ("喂养用品", 12, 49, 199, 0.12, [3.4, 2.9, 2.2, 1.8, 1.6, 1.9, 2.2, 2.5, 2.9, 3.2, 3.5, 3.8]),
    ("棉品服饰", 12, 59, 179, 0.15, [3.8, 3.1, 2.4, 1.9, 1.7, 2.0, 2.3, 2.6, 2.9, 3.2, 3.5, 3.9]),
    ("玩具出行", 10, 89, 299, 0.18, [3.2, 2.7, 2.1, 1.7, 1.6, 1.8, 2.1, 2.4, 2.7, 3.0, 3.4, 3.8]),
]
assert sum(x[1] for x in CAT_SPECS) == 64
CATS = {x[0]: dict(count=x[1], pmin=x[2], pmax=x[3], drop_thr=x[4], surge=x[5]) for x in CAT_SPECS}

SHOP_PARTS = [
    "柔棉", "安睡", "初棉", "星贝", "暖棉", "云棉", "贝安", "棉趣",
    "舒贝", "亲棉", "小棉", "乐棉", "轻棉", "呵护", "优棉", "童棉",
]
SHOP_SUFFIX = ["旗舰店", "专营店", "专卖店"]

merchants = []
mi = 1
for cat, count, pmin, pmax, drop_thr, surge in CAT_SPECS:
    for j in range(count):
        mid = f"M{mi:03d}"
        part = SHOP_PARTS[(mi - 1) % len(SHOP_PARTS)]
        suffix = SHOP_SUFFIX[(mi + j) % len(SHOP_SUFFIX)]
        shop = f"{part}{cat[:2]}{mi:03d}{suffix}"
        normal_price = round(RNG.uniform(pmin, pmax), 2)
        floor_rate = RNG.uniform(0.78, 0.86)
        floor_price = round(normal_price * floor_rate, 2)
        merchants.append(dict(
            merchant_id=mid,
            shop_name=shop,
            category=cat,
            baseline_avg_orders=round(RNG.uniform(7.0, 38.0), 1),
            promo_coeff=round(RNG.uniform(0.90, 1.18), 3),
            sku=f"SKU-{mid}-A",
            normal_price=normal_price,
            floor_price=floor_price,
            baseline_device_p95=round(RNG.uniform(0.090, 0.150), 4),
            baseline_buyer_cov_p5=round(RNG.uniform(0.820, 0.880), 4),
            baseline_coupon_use_p95=round(RNG.uniform(0.430, 0.540), 4),
            baseline_coupon_int_p95=round(RNG.uniform(0.095, 0.135), 4),
        ))
        mi += 1
assert len(merchants) == 64 and mi == 65
MMAP = {m["merchant_id"]: m for m in merchants}

# 优惠券批次台账。 normal/injected 小时明细引用这些批次。
COUPON_BATCHES = [
    dict(batch_id="CB-1101", name="双11平台满199减30", scope="全平台", budget=1800000, rule="单买家每2小时限1张，不可与会员券叠加"),
    dict(batch_id="CB-1102", name="纸尿裤品类满299减45", scope="纸尿裤拉拉裤", budget=900000, rule="单买家每日限2张，限活动SKU"),
    dict(batch_id="CB-1103", name="洗护品类满159减25", scope="婴童洗护", budget=520000, rule="单买家每日限2张"),
    dict(batch_id="CB-1104", name="喂养用品满199减35", scope="喂养用品", budget=480000, rule="单买家每日限2张"),
    dict(batch_id="CB-1105", name="服饰棉品满249减40", scope="棉品服饰", budget=520000, rule="单买家每日限2张"),
    dict(batch_id="CB-1106", name="玩具出行满399减60", scope="玩具出行", budget=560000, rule="单买家每日限1张"),
    dict(batch_id="CB-1107", name="会员回购券满99减15", scope="全平台会员", budget=700000, rule="老会员专享，新注册买家不可用"),
]

# ============================================================
# 二、动态阈值规则与异常注入设计
# ============================================================
def dyn_spike_thr(expected_orders):
    """订单放大动态阈值：基线越小容忍噪声越大，范围[1.70,2.45]。"""
    return max(1.70, min(2.45, 2.45 - 0.28 * math.log10(expected_orders + 1)))


def dyn_device_thr(m):
    return min(0.30, max(0.16, m["baseline_device_p95"] + 0.04))


def dyn_cov_thr(m):
    return max(0.68, min(0.80, m["baseline_buyer_cov_p5"] - 0.04))


def dyn_coupon_use_thr(m):
    return min(0.80, max(0.62, m["baseline_coupon_use_p95"] + 0.08))


def dyn_coupon_int_thr(m):
    return min(0.24, max(0.16, m["baseline_coupon_int_p95"] + 0.03))


def price_drop_thr(m):
    return CATS[m["category"]]["drop_thr"]


# (merchant,hour) -> {type: level}。弱/中/强三档用于覆盖P2/P1/P0实时分级。
INJECTIONS = {
    ("M007", 0): {"brush": "medium"},
    ("M007", 1): {"brush": "weak"},
    ("M018", 1): {"brush": "medium", "coupon": "medium"},
    ("M018", 2): {"brush": "strong", "coupon": "strong"},
    ("M029", 8): {"brush": "weak"},
    ("M029", 9): {"brush": "medium"},
    ("M029", 10): {"brush": "strong"},
    ("M011", 0): {"coupon": "weak"},
    ("M011", 1): {"coupon": "medium"},
    ("M034", 10): {"coupon": "medium"},
    ("M034", 11): {"coupon": "strong"},
    ("M047", 2): {"coupon": "medium", "price": "weak"},
    ("M047", 3): {"coupon": "strong", "price": "medium"},
    ("M052", 0): {"price": "weak"},
    ("M052", 1): {"price": "medium"},
    ("M052", 2): {"price": "strong"},
    ("M061", 10): {"price": "weak"},
    ("M061", 11): {"price": "medium"},
    ("M023", 7): {"brush": "medium"},
    ("M041", 8): {"coupon": "weak"},
}
assert len(INJECTIONS) == 20

BRUSH_PROFILE = {
    "weak": dict(mult_margin=1.08, device=0.140, coverage=0.750, cancel=0.040),
    "medium": dict(mult_margin=1.22, device=0.240, coverage=0.830, cancel=0.030),
    "strong": dict(mult_margin=1.45, device=0.380, coverage=0.550, cancel=0.012),
}
COUPON_PROFILE = {
    "weak": dict(use=0.680, intensity=0.150, batch=0.580, newacct=0.200, batch_id="CB-1107"),
    "medium": dict(use=0.780, intensity=0.210, batch=0.620, newacct=0.280, batch_id="CB-1101"),
    "strong": dict(use=0.900, intensity=0.300, batch=0.720, newacct=0.480, batch_id="CB-1101"),
}
PRICE_PROFILE = {
    "weak": dict(depth=0.031),
    "medium": dict(depth=0.040),
    "strong": dict(depth=0.080),
}

# ============================================================
# 三、生成小时级交易、券核销、价格巡检原始数据
# ============================================================
baseline_rows = []
core_rows = []
coupon_rows = []
price_rows = []

for m in merchants:
    cat = m["category"]
    for h in HOURS:
        key = (m["merchant_id"], h)
        surge = CATS[cat]["surge"][h]
        expected = m["baseline_avg_orders"] * surge * m["promo_coeff"]
        dst = dyn_spike_thr(expected)
        base_row = dict(
            date=PROMO_DATE, hour=h, hour_label=HOUR_LABELS[h], merchant_id=m["merchant_id"],
            shop_name=m["shop_name"], category=cat, baseline_avg_orders=m["baseline_avg_orders"],
            surge=surge, promo_coeff=m["promo_coeff"], expected_orders=expected,
            dyn_spike_thr=dst, dyn_device_thr=dyn_device_thr(m), dyn_cov_thr=dyn_cov_thr(m),
            dyn_coupon_use_thr=dyn_coupon_use_thr(m), dyn_coupon_int_thr=dyn_coupon_int_thr(m),
            dyn_price_drop_thr=price_drop_thr(m),
        )
        baseline_rows.append(base_row)

        # 正常大促成交：订单在基线附近波动，价格不低于红线价，券指标处于常态区间。
        noise = RNG.uniform(0.88, 1.12)
        orders = max(2, int(round(expected * noise)))
        drop = RNG.uniform(0.020, 0.100)
        min_price = round(max(m["floor_price"] * 1.002, m["normal_price"] * (1 - drop)), 2)
        avg_items = round(RNG.uniform(1.06, 1.38), 2)
        buyer_cov = RNG.uniform(0.84, 0.96)
        device_rate = RNG.uniform(0.040, 0.120)
        cancel_rate = RNG.uniform(0.035, 0.075)
        coupon_use = RNG.uniform(0.35, 0.55)
        coupon_int = RNG.uniform(0.080, 0.135)
        batch_conc = RNG.uniform(0.24, 0.44)
        newacct_rate = RNG.uniform(0.08, 0.18)
        top_batch = RNG.choice(COUPON_BATCHES)["batch_id"]

        inj = INJECTIONS.get(key, {})
        if "brush" in inj:
            p = BRUSH_PROFILE[inj["brush"]]
            orders = int(math.ceil(expected * dst * p["mult_margin"] + 0.01))
            device_rate = p["device"]
            buyer_cov = p["coverage"]
            cancel_rate = p["cancel"]
        if "price" in inj:
            p = PRICE_PROFILE[inj["price"]]
            min_price = round(m["floor_price"] * (1 - p["depth"]), 2)
        if "coupon" in inj:
            p = COUPON_PROFILE[inj["coupon"]]
            coupon_use = p["use"]
            coupon_int = p["intensity"]
            batch_conc = p["batch"]
            newacct_rate = p["newacct"]
            top_batch = p["batch_id"]

        gmv = round(orders * min_price * avg_items, 2)
        units = int(round(orders * avg_items))
        unique_buyers = max(1, int(round(orders * buyer_cov)))
        highrisk_device_orders = int(round(orders * device_rate))
        cancel10 = int(round(orders * cancel_rate))
        coupon_orders = int(round(orders * coupon_use))
        coupon_orders = min(coupon_orders, orders)
        coupon_amount = round(gmv * coupon_int, 2)
        top_batch_orders = int(round(coupon_orders * batch_conc)) if coupon_orders else 0
        newacct_coupon_orders = int(round(coupon_orders * newacct_rate)) if coupon_orders else 0
        latency = RNG.randint(42, 108)

        core_rows.append(dict(
            date=PROMO_DATE, hour=h, hour_label=HOUR_LABELS[h], merchant_id=m["merchant_id"],
            shop_name=m["shop_name"], category=cat, orders=orders, gmv=gmv, units=units,
            unique_buyers=unique_buyers, highrisk_device_orders=highrisk_device_orders,
            cancel10=cancel10, avg_pay=round(gmv / orders, 2), latency_sec=latency,
        ))
        coupon_rows.append(dict(
            date=PROMO_DATE, hour=h, hour_label=HOUR_LABELS[h], merchant_id=m["merchant_id"],
            shop_name=m["shop_name"], category=cat, coupon_orders=coupon_orders,
            coupon_amount=coupon_amount, top_batch_id=top_batch, top_batch_orders=top_batch_orders,
            newacct_coupon_orders=newacct_coupon_orders, gmv=gmv,
        ))
        price_rows.append(dict(
            date=PROMO_DATE, hour=h, hour_label=HOUR_LABELS[h], merchant_id=m["merchant_id"],
            shop_name=m["shop_name"], category=cat, sku=m["sku"], normal_price=m["normal_price"],
            floor_price=m["floor_price"], min_price=min_price, sample_orders=min(orders, 30),
            patrol_sec=RNG.randint(18, 55),
        ))

assert len(core_rows) == len(coupon_rows) == len(price_rows) == len(baseline_rows) == 64 * 12

# ============================================================
# 四、异常指标、交叉判定、分级与实时处置
# ============================================================
def ratio(num, den):
    return num / den if den else 0.0


def score_event(core, base, coupon, price):
    orders = core["orders"]
    gmv = core["gmv"]
    derived = dict(
        order_spike=ratio(orders, base["expected_orders"]),
        device_conc=ratio(core["highrisk_device_orders"], orders),
        buyer_cov=ratio(core["unique_buyers"], orders),
        cancel_rate=ratio(core["cancel10"], orders),
        coupon_use=ratio(coupon["coupon_orders"], orders),
        coupon_int=ratio(coupon["coupon_amount"], gmv),
        batch_conc=ratio(coupon["top_batch_orders"], coupon["coupon_orders"]),
        newacct_rate=ratio(coupon["newacct_coupon_orders"], coupon["coupon_orders"]),
        price_gap=max(0.0, (price["floor_price"] - price["min_price"]) / price["floor_price"]),
        price_drop=max(0.0, (price["normal_price"] - price["min_price"]) / price["normal_price"]),
    )

    brush_score = 0
    brush_hits = []
    if derived["order_spike"] >= base["dyn_spike_thr"]:
        brush_score += 35; brush_hits.append("订单放大超动态阈值")
    if derived["device_conc"] >= base["dyn_device_thr"]:
        brush_score += 35; brush_hits.append("高风险设备集中")
    if derived["buyer_cov"] <= base["dyn_cov_thr"]:
        brush_score += 20; brush_hits.append("独立买家覆盖率过低")
    if derived["cancel_rate"] <= 0.025 and derived["order_spike"] >= base["dyn_spike_thr"]:
        brush_score += 10; brush_hits.append("激增同时10分钟取消率过低")

    coupon_score = 0
    coupon_hits = []
    if derived["coupon_use"] >= base["dyn_coupon_use_thr"]:
        coupon_score += 30; coupon_hits.append("券核销率超动态阈值")
    if derived["coupon_int"] >= base["dyn_coupon_int_thr"]:
        coupon_score += 25; coupon_hits.append("券补贴强度超动态阈值")
    if derived["batch_conc"] >= 0.55:
        coupon_score += 25; coupon_hits.append("单一券批次集中")
    if derived["newacct_rate"] >= 0.35:
        coupon_score += 20; coupon_hits.append("新注册买家用券占比高")

    price_score = 0
    price_hits = []
    if price["min_price"] < price["floor_price"]:
        price_score += 50; price_hits.append("最低成交价低于红线价")
        if derived["price_gap"] >= 0.03:
            price_score += 20; price_hits.append("破价深度≥3%")
        if derived["price_gap"] >= 0.06:
            price_score += 10; price_hits.append("破价深度≥6%")
    if derived["price_drop"] >= base["dyn_price_drop_thr"]:
        price_score += 20; price_hits.append("较日常价降幅超类目动态阈值")

    scores = {"刷单": brush_score, "套券": coupon_score, "价格": price_score}
    hit_types = [t for t, s in scores.items() if s >= 55]
    if not hit_types:
        return None
    comp_bonus = 8 if len(hit_types) == 2 else (12 if len(hit_types) >= 3 else 0)
    total_score = min(100, max(scores.values()) + comp_bonus)
    primary = hit_types[0] if len(hit_types) == 1 else "复合"
    grade = "P2黄色"
    if total_score >= 85 or ("刷单" in hit_types and "套券" in hit_types) or derived["price_gap"] >= 0.06:
        grade = "P0红色"
    elif total_score >= 70:
        grade = "P1橙色"
    evidence = []
    if brush_hits:
        evidence.append("刷单:" + "/".join(brush_hits))
    if coupon_hits:
        evidence.append("套券:" + "/".join(coupon_hits))
    if price_hits:
        evidence.append("价格:" + "/".join(price_hits))
    return dict(scores=scores, hit_types=hit_types, primary=primary, total_score=total_score,
                grade=grade, derived=derived, evidence="；".join(evidence), comp_bonus=comp_bonus)


BASE_MAP = {(r["merchant_id"], r["hour"]): r for r in baseline_rows}
CORE_MAP = {(r["merchant_id"], r["hour"]): r for r in core_rows}
COUPON_MAP = {(r["merchant_id"], r["hour"]): r for r in coupon_rows}
PRICE_MAP = {(r["merchant_id"], r["hour"]): r for r in price_rows}

hit_events = []
for key in sorted(CORE_MAP, key=lambda x: (x[1], x[0])):
    ev = score_event(CORE_MAP[key], BASE_MAP[key], COUPON_MAP[key], PRICE_MAP[key])
    if ev:
        core = CORE_MAP[key]
        hit_events.append(dict(
            event_id=f"RT-{len(hit_events)+1:03d}", key=key, merchant_id=key[0], hour=key[1],
            hour_label=HOUR_LABELS[key[1]], shop_name=core["shop_name"], category=core["category"],
            core=core, base=BASE_MAP[key], coupon=COUPON_MAP[key], price=PRICE_MAP[key], **ev,
        ))

# 若注入强度与阈值产生偏差，在这里暴露而不是静默通过。
print("hit_events", len(hit_events), Counter(e["primary"] for e in hit_events), Counter(e["grade"] for e in hit_events))

ACTION_PLAN = {
    "P0红色": [
        ("自动限流与异常设备拦截", "系统", "实时风控引擎", 5),
        ("风险组件阻断（券冻结/价格锁定）", "系统", "实时风控引擎", 5),
        ("证据快照归档", "系统", "取证服务", 10),
        ("人工复核派单", "人工", "平台风控专员", 15),
    ],
    "P1橙色": [
        ("自动降权/限购/券门槛调整", "系统", "实时风控引擎", 15),
        ("证据快照归档", "系统", "取证服务", 20),
        ("人工复核派单", "人工", "平台风控专员", 30),
    ],
    "P2黄色": [
        ("观察名单与商家告警", "系统", "监控告警服务", 30),
        ("下一小时复测", "系统", "小时级复测任务", 60),
    ],
}

action_rows = []
seq = 1
for ei, e in enumerate(hit_events):
    detected = DATE_DT + timedelta(hours=e["hour"], minutes=59, seconds=30)
    for ai, (action, channel, owner, sla) in enumerate(ACTION_PLAN[e["grade"]], 1):
        latency = min(sla - 1, (3 + ei + ai) % max(4, sla - 1) + 1)
        latency = max(1, latency)
        done = detected + timedelta(minutes=latency)
        deadline = detected + timedelta(minutes=sla)
        within_sla = latency <= sla
        action_rows.append(dict(
            action_id=f"AC-{seq:03d}", event_id=e["event_id"], merchant_id=e["merchant_id"],
            shop_name=e["shop_name"], grade=e["grade"], primary=e["primary"],
            action_seq=ai, action=action, channel=channel, owner=owner, sla_min=sla,
            detected_at=detected.strftime("%Y-%m-%d %H:%M:%S"),
            deadline=deadline.strftime("%Y-%m-%d %H:%M:%S"),
            dispatched_at=done.strftime("%Y-%m-%d %H:%M:%S"),
            latency_min=latency,
            status=("SLA内已触发" if channel == "系统" else "SLA内已派单") if within_sla else "超SLA",
        ))
        seq += 1

sla_within_count = sum(1 for a in action_rows if a["latency_min"] <= a["sla_min"])
sla_rate = sla_within_count / len(action_rows) if action_rows else 0.0
primary_counter = Counter(e["primary"] for e in hit_events)
grade_counter = Counter(e["grade"] for e in hit_events)
action_grade_counter = Counter(a["grade"] for a in action_rows)
action_channel_counter = Counter(a["channel"] for a in action_rows)
affected_merchants = sorted({e["merchant_id"] for e in hit_events})
type_occurrence = Counter()
for e in hit_events:
    for t in e["hit_types"]:
        type_occurrence[t] += 1

# 计数闭合断言：分项合计必须等于总数。
assert sum(primary_counter.values()) == len(hit_events)
assert sum(grade_counter.values()) == len(hit_events)
assert sum(action_grade_counter.values()) == len(action_rows)
assert sum(action_channel_counter.values()) == len(action_rows)
assert len(action_rows) == sum(len(ACTION_PLAN[e["grade"]]) for e in hit_events)
assert len(affected_merchants) <= len(hit_events)

# ============================================================
# 五、样式与公式缓存工具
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
    return r + len(rows)


def save_with_cache(wb, path):
    """openpyxl保存后，把公式结果写入OOXML <v>，保证data_only回读有缓存值。"""
    wb.save(path)
    cache = dict(FORMULA_CACHE)
    if cache:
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
        for (sname, coord), cval in cache.items():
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
    return cache


def validate_formula_cache(path, cache):
    """公式单元格双向校验：formula视图仍是公式，data_only视图缓存值与写入值零误差。"""
    wf = openpyxl.load_workbook(path, data_only=False)
    wv = openpyxl.load_workbook(path, data_only=True)
    mismatches = []
    for (sheet, coord), expected in cache.items():
        fv = wf[sheet][coord].value
        vv = wv[sheet][coord].value
        if not (isinstance(fv, str) and fv.startswith("=")):
            mismatches.append((sheet, coord, "formula-missing", fv))
        if isinstance(expected, (int, float)) and not isinstance(expected, bool):
            if vv is None or abs(float(vv) - float(expected)) > 1e-8:
                mismatches.append((sheet, coord, "cache-mismatch", vv, expected))
        elif vv != expected:
            mismatches.append((sheet, coord, "cache-mismatch", vv, expected))
    return mismatches


CNY = '#,##0.00'
CNY0 = '#,##0'
PCT6 = '0.000000%'
PCT1 = '0.0%'
NUM2 = '0.00'
NUM4 = '0.0000'
INT = '#,##0'

# ============================================================
# 六、附件01 大促小时级交易明细
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "使用说明"
table(ws, 1, ["项目", "内容"], [
    ["监控对象", "64家双11大促参与商家；覆盖纸尿裤拉拉裤、婴童洗护、喂养用品、棉品服饰、玩具出行五个类目"],
    ["监控窗口", f"{PROMO_DATE} 00:00-11:59，共12个小时级窗口、768个商家-小时单元"],
    ["实时口径", "交易流以支付成功事件为准，小时窗口结束后平均42-108秒内入仓；本表为大促实时监控明细，不是例行巡检抽样"],
    ["关键字段", "订单量/GMV/成交件数/独立买家数/高风险设备订单数/10分钟内取消订单数/平均订单实付额/数据延迟"],
    ["关联键", "日期+小时+商家ID；可关联附件02动态阈值矩阵、附件03券核销明细、附件04价格巡检明细"],
    ["边界", "本附件只提供交易事实，不直接给出异常结论；异常判定须按附件02规则并与券、价数据交叉验证"],
], widths=[18, 120], title=f"{BRAND} · 附件01 双11大促小时级交易明细使用说明")
ws2 = wb.create_sheet("小时级交易明细")
core_table_rows = [[
    r["date"], r["hour_label"], r["merchant_id"], r["shop_name"], r["category"], r["orders"],
    r["gmv"], r["units"], r["unique_buyers"], r["highrisk_device_orders"], r["cancel10"],
    r["avg_pay"], r["latency_sec"],
] for r in core_rows]
table(ws2, 1,
      ["日期", "小时窗口", "商家ID", "店铺名称", "类目", "订单量", "GMV(元)", "成交件数", "独立买家数", "高风险设备订单数", "10分钟内取消订单数", "平均订单实付额(元)", "数据延迟(秒)"],
      core_table_rows,
      fmts={6: INT, 7: CNY, 8: INT, 9: INT, 10: INT, 11: INT, 12: CNY, 13: INT},
      widths=[12, 13, 10, 24, 14, 10, 14, 10, 12, 16, 18, 16, 12],
      title=f"{BRAND} · 附件01 双11小时级交易明细（64商家×12小时=768行）",
      notes=["口径：GMV为支付成功口径，未扣退款；高风险设备订单数来自设备指纹服务的小时级去重聚合；10分钟内取消订单数指支付后10分钟内取消。"])
ws3 = wb.create_sheet("商家主数据")
table(ws3, 1,
      ["商家ID", "店铺名称", "类目", "代表SKU", "普通周同时段小时均单量", "大促系数", "日常价(元)", "红线价(元)"],
      [[m["merchant_id"], m["shop_name"], m["category"], m["sku"], m["baseline_avg_orders"], m["promo_coeff"], m["normal_price"], m["floor_price"]] for m in merchants],
      fmts={5: NUM2, 6: NUM4, 7: CNY, 8: CNY},
      widths=[10, 24, 14, 14, 20, 12, 12, 12],
      title=f"{BRAND} · 附件01 商家主数据（64家大促参与商家）",
      notes=["口径：普通周同时段小时均单量取2026-11-04至2026-11-10同时段支付订单均值；大促系数由商家会场资源位、投放计划和预售加购折算。"])
wb.save(os.path.join(ATT, "附件01_双11大促小时级交易明细.xlsx"))
print("att01 done")

# ============================================================
# 七、附件02 大促基线与动态阈值规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "规则总表"
rule_rows = [
    ["RT-01", "命中门槛", "任一异常类型得分≥55即构成该商家-小时异常命中；低于55只进入噪声池", "防止大促自然放量被误判"],
    ["RT-02", "订单放大", "订单放大倍数=订单量/大促基线预期订单；≥动态订单阈值计35分", "动态订单阈值=MAX(1.70,MIN(2.45,2.45-0.28×LOG10(预期订单+1)))"],
    ["RT-03", "设备集中", "高风险设备订单数/订单量≥动态设备阈值计35分", "动态设备阈值=MIN(0.30,MAX(0.16,普通周P95+0.04))"],
    ["RT-04", "买家覆盖", "独立买家数/订单量≤动态买家覆盖阈值计20分", "动态买家覆盖阈值=MAX(0.68,MIN(0.80,普通周P5-0.04))"],
    ["RT-05", "取消率异常", "订单放大超阈值且10分钟内取消率≤2.5%计10分", "真实大促高峰通常存在犹豫取消；机器批量下单取消率异常低"],
    ["RT-06", "券使用率", "券核销订单/订单量≥动态券使用阈值计30分", "动态券使用阈值=MIN(0.80,MAX(0.62,普通周P95+0.08))"],
    ["RT-07", "券补贴强度", "券核销金额/GMV≥动态券强度阈值计25分", "动态券强度阈值=MIN(0.24,MAX(0.16,普通周P95+0.03))"],
    ["RT-08", "券批次集中", "第一大券批次订单/全部券核销订单≥55%计25分", "识别集中领券、批量套券"],
    ["RT-09", "新买家用券", "新注册买家券核销订单/全部券核销订单≥35%计20分", "会员回购券等老客券出现高新客占比时尤其异常"],
    ["RT-10", "红线破价", "最低成交价<红线价计50分；破价深度≥3%加20分；≥6%再加10分", "破价深度=(红线价-最低成交价)/红线价"],
    ["RT-11", "价格降幅", "较日常价降幅≥类目动态阈值计20分", "纸尿裤拉拉裤/喂养用品12%，婴童洗护/棉品服饰15%，玩具出行18%"],
    ["RT-12", "复合加权", "命中2类加8分，命中3类加12分，总分封顶100", "主类型=单一命中类型；多类型命中记为复合"],
    ["RT-13", "实时分级", "P0红色=总分≥85或刷单+套券同时命中或破价深度≥6%；P1橙色=70-84；P2黄色=55-69", "P0五分钟处置、P1十五分钟处置、P2三十分钟观察"],
    ["RT-14", "事件粒度", "同一商家同一小时多类型命中合并为一个复合事件；跨小时不合并", "保持实时处置时效，避免把连续异常拖延成日结案件"],
]
table(ws, 1, ["规则编号", "规则名称", "判定口径", "动态阈值/说明"], rule_rows,
      widths=[10, 16, 88, 72], title=f"{BRAND} · 附件02 双11大促动态阈值规则 RT-01~14",
      notes=["说明：所有阈值均以普通周同时段基线和大促预期订单计算；不得用固定日级阈值替代小时级动态阈值。"])
ws2 = wb.create_sheet("动态阈值矩阵")
base_table_rows = [[
    r["date"], r["hour_label"], r["merchant_id"], r["shop_name"], r["category"],
    r["expected_orders"], r["dyn_spike_thr"], r["dyn_device_thr"],
    r["dyn_cov_thr"], r["dyn_coupon_use_thr"], r["dyn_coupon_int_thr"],
    r["dyn_price_drop_thr"], r["baseline_avg_orders"], r["surge"], r["promo_coeff"],
] for r in baseline_rows]
table(ws2, 1,
      ["日期", "小时窗口", "商家ID", "店铺名称", "类目", "大促基线预期订单", "动态订单阈值", "动态设备阈值", "动态买家覆盖阈值", "动态券使用阈值", "动态券强度阈值", "类目价格降幅阈值", "普通周小时均单量", "类目爆发系数", "商家大促系数"],
      base_table_rows,
      fmts={6: NUM4, 7: NUM4, 8: PCT6, 9: PCT6, 10: PCT6, 11: PCT6, 12: PCT6, 13: NUM2, 14: NUM2, 15: NUM4},
      widths=[12, 13, 10, 24, 14, 16, 14, 14, 16, 16, 16, 16, 16, 14, 14],
      title=f"{BRAND} · 附件02 大促基线与动态阈值矩阵（768个商家-小时）",
      notes=["口径：大促基线预期订单=普通周同时段小时均单量×类目爆发系数×商家大促系数；百分比字段保留6位小数，避免边界误判。"])
ws3 = wb.create_sheet("类目爆发系数")
surge_rows = []
for cat, spec in CATS.items():
    surge_rows.append([cat] + spec["surge"])
table(ws3, 1, ["类目"] + HOUR_LABELS, surge_rows,
      widths=[16] + [10] * 12,
      title=f"{BRAND} · 附件02 双11类目小时爆发系数",
      notes=["口径：相对普通周同时段订单量的预期放大倍数，由2025年双11、2026年618与本次预售加购联合校准。"])
wb.save(os.path.join(ATT, "附件02_大促基线与动态阈值规则.xlsx"))
print("att02 done")

# ============================================================
# 八、附件03 优惠券核销风险明细
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "券批次台账"
table(ws, 1,
      ["券批次ID", "券名称", "适用范围", "预算(元)", "使用规则"],
      [[b["batch_id"], b["name"], b["scope"], b["budget"], b["rule"]] for b in COUPON_BATCHES],
      fmts={4: CNY0}, widths=[12, 28, 16, 14, 66],
      title=f"{BRAND} · 附件03 双11优惠券批次台账",
      notes=["口径：券核销金额按消费者实际抵扣金额计；预算为平台承担与商家承担合并口径。"])
ws2 = wb.create_sheet("小时券核销明细")
coupon_table_rows = [[
    r["date"], r["hour_label"], r["merchant_id"], r["shop_name"], r["category"], r["coupon_orders"],
    r["coupon_amount"], r["gmv"], r["top_batch_id"], r["top_batch_orders"], r["newacct_coupon_orders"],
] for r in coupon_rows]
table(ws2, 1,
      ["日期", "小时窗口", "商家ID", "店铺名称", "类目", "券核销订单数", "券核销金额(元)", "GMV(元)", "第一大券批次ID", "第一大批次订单数", "新注册买家券订单数"],
      coupon_table_rows,
      fmts={6: INT, 7: CNY, 8: CNY, 10: INT, 11: INT},
      widths=[12, 13, 10, 24, 14, 14, 16, 14, 16, 16, 18],
      title=f"{BRAND} · 附件03 双11小时券核销明细（768行）",
      notes=["口径：券核销订单数可能等于订单量但不会超过订单量；新注册买家指注册时间<24小时；关联附件01可计算券使用率，关联GMV可计算券补贴强度。"])
ws3 = wb.create_sheet("口径说明")
table(ws3, 1, ["项目", "说明"], [
    ["实时性", "券核销流与交易流同链路入仓，小时窗口结束后2分钟内可用"],
    ["交叉判定", "券指标单独命中不足以定刷单；须与设备集中、买家覆盖、价格异常或订单放大联合判定"],
    ["套券边界", "平台券本身会推高使用率，因此使用动态阈值而非固定50%阈值；新客券和老客券不可混用同一解释"],
], widths=[18, 120], title=f"{BRAND} · 附件03 优惠券核销口径说明")
wb.save(os.path.join(ATT, "附件03_优惠券核销风险明细.xlsx"))
print("att03 done")

# ============================================================
# 九、附件04 商品价格巡检与红线价明细
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU红线价目表"
table(ws, 1,
      ["商家ID", "店铺名称", "类目", "代表SKU", "日常价(元)", "红线价(元)", "类目价格降幅阈值"],
      [[m["merchant_id"], m["shop_name"], m["category"], m["sku"], m["normal_price"], m["floor_price"], price_drop_thr(m)] for m in merchants],
      fmts={5: CNY, 6: CNY, 7: PCT6},
      widths=[10, 24, 14, 14, 12, 12, 18],
      title=f"{BRAND} · 附件04 代表SKU红线价目表（64家）",
      notes=["口径：红线价为大促招商确认的活动最低价，含平台券、商家券、满减叠加后的最低成交价不得跌破该价。"])
ws2 = wb.create_sheet("小时价格巡检")
price_table_rows = [[
    r["date"], r["hour_label"], r["merchant_id"], r["shop_name"], r["category"], r["sku"],
    r["normal_price"], r["floor_price"], r["min_price"], r["sample_orders"], r["patrol_sec"],
] for r in price_rows]
table(ws2, 1,
      ["日期", "小时窗口", "商家ID", "店铺名称", "类目", "代表SKU", "日常价(元)", "红线价(元)", "最低成交价(元)", "价格样本订单数", "巡检耗时(秒)"],
      price_table_rows,
      fmts={7: CNY, 8: CNY, 9: CNY, 10: INT, 11: INT},
      widths=[12, 13, 10, 24, 14, 14, 12, 12, 14, 14, 12],
      title=f"{BRAND} · 附件04 双11小时价格巡检明细（768行）",
      notes=["口径：最低成交价为该商家代表SKU在该小时支付成功订单中的最低单件实付价；价格样本订单数封顶30笔。"])
ws3 = wb.create_sheet("口径说明")
table(ws3, 1, ["项目", "说明"], [
    ["价格异常", "只有最低成交价低于红线价才构成破价；单纯大促降价不直接构成异常"],
    ["动态阈值", "较日常价降幅阈值按类目设置：12%/15%/18%；用于衡量异常促销深度，不替代红线价判定"],
    ["交叉验证", "破价事件须回看券叠加与订单集中情况，避免把运营授权清仓误判为违规"],
], widths=[18, 120], title=f"{BRAND} · 附件04 价格巡检口径说明")
wb.save(os.path.join(ATT, "附件04_商品价格巡检与红线价明细.xlsx"))
print("att04 done")

# ============================================================
# 十、附件05 实时处置SLA与值守资源
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "处置动作矩阵"
action_matrix_rows = [
    ["P0红色", "总分≥85，或刷单+套券复合，或破价深度≥6%", "自动限流与异常设备拦截", "系统", "实时风控引擎", "5分钟", "先阻断新增风险交易，不清退、不扣款"],
    ["P0红色", "同上", "风险组件阻断（券冻结/价格锁定）", "系统", "实时风控引擎", "5分钟", "按命中类型冻结券核销或锁定价格编辑"],
    ["P0红色", "同上", "证据快照归档", "系统", "取证服务", "10分钟", "保存订单、设备、券、价格四类证据快照"],
    ["P0红色", "同上", "人工复核派单", "人工", "平台风控专员", "15分钟", "15分钟内接单，2小时内给初判"],
    ["P1橙色", "总分70-84", "自动降权/限购/券门槛调整", "系统", "实时风控引擎", "15分钟", "按类型选择降权、限购或券门槛"],
    ["P1橙色", "总分70-84", "证据快照归档", "系统", "取证服务", "20分钟", "保留回看证据"],
    ["P1橙色", "总分70-84", "人工复核派单", "人工", "平台风控专员", "30分钟", "4小时内给初判"],
    ["P2黄色", "总分55-69", "观察名单与商家告警", "系统", "监控告警服务", "30分钟", "不直接限制交易"],
    ["P2黄色", "总分55-69", "下一小时复测", "系统", "小时级复测任务", "60分钟", "复测升级则按新等级处置"],
]
table(ws, 1, ["等级", "触发条件", "动作", "通道", "责任方", "SLA", "边界"], action_matrix_rows,
      widths=[10, 34, 34, 10, 18, 10, 58],
      title=f"{BRAND} · 附件05 双11实时处置动作矩阵",
      notes=["红线：本题只做实时识别、限流、限购、券冻结、价格锁定与复核派单；不得输出直接清退或资金扣罚结论。"])
ws2 = wb.create_sheet("值守资源")
table(ws2, 1,
      ["班次", "时间", "角色", "人数", "职责"],
      [
          ["零点高峰班", "2026-11-10 22:00 - 2026-11-11 04:00", "平台风控专员", 6, "P0/P1人工复核、误拦放行"],
          ["零点高峰班", "2026-11-10 22:00 - 2026-11-11 04:00", "风险分析师", 4, "动态阈值监控、复合事件研判"],
          ["上午接续班", "2026-11-11 04:00 - 2026-11-11 12:00", "平台风控专员", 5, "派单复核、商家告警"],
          ["上午接续班", "2026-11-11 04:00 - 2026-11-11 12:00", "合规专员", 2, "处置边界审核、证据完整性检查"],
          ["全天", "2026-11-11 00:00 - 2026-11-11 12:00", "系统值班", 3, "实时引擎、取证服务、告警链路保障"],
      ],
      widths=[14, 34, 18, 8, 70], title=f"{BRAND} · 附件05 双11风控值守资源")
ws3 = wb.create_sheet("系统能力")
table(ws3, 1, ["能力", "实时性", "适用等级", "限制"], [
    ["异常设备限流", "秒级", "P0", "只限制新增订单，不回溯取消正常买家订单"],
    ["券核销冻结", "秒级", "P0", "冻结新增核销，已履约订单不清空"],
    ["价格编辑锁定", "分钟级", "P0", "锁定后需人工复核解锁"],
    ["搜索降权/限购", "分钟级", "P1", "最多持续4小时，复核后解除或升级"],
    ["观察名单/商家告警", "分钟级", "P2", "不影响交易链路"],
], widths=[24, 12, 12, 90], title=f"{BRAND} · 附件05 实时系统处置能力")
wb.save(os.path.join(ATT, "附件05_实时处置SLA与值守资源.xlsx"))
print("att05 done")

# ============================================================
# 十一、deliverable：双11大促商家异常经营实时监控与分级处置报告.xlsx
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()

# ---- Sheet1 监控结论总表 ----
ws = wb.active
ws.title = "监控结论总表"
summary_rows = [
    ["监控商家数", len(merchants), "双11大促参与商家全量监控"],
    ["监控商家-小时单元", len(core_rows), "64家×12小时=768，无缺口"],
    ["异常命中事件", len(hit_events), "同一商家同一小时多类型命中合并为一个复合事件"],
    ["涉及商家数", len(affected_merchants), "/".join(affected_merchants)],
    ["命中分布-刷单", primary_counter.get("刷单", 0), "单一刷单事件"],
    ["命中分布-套券", primary_counter.get("套券", 0), "单一套券事件"],
    ["命中分布-价格", primary_counter.get("价格", 0), "单一价格事件"],
    ["命中分布-复合", primary_counter.get("复合", 0), "多类型同小时命中"],
    ["P0红色", grade_counter.get("P0红色", 0), "5分钟级系统阻断+15分钟人工派单"],
    ["P1橙色", grade_counter.get("P1橙色", 0), "15分钟级降权/限购+30分钟人工派单"],
    ["P2黄色", grade_counter.get("P2黄色", 0), "30分钟观察+下一小时复测"],
    ["实时处置动作", len(action_rows), "系统动作%d项、人工派单%d项" % (action_channel_counter.get("系统", 0), action_channel_counter.get("人工", 0))],
    ["SLA内处置", sla_within_count, f"SLA达标率{sla_rate*100:.1f}%"],
]
table(ws, 1, ["指标", "数值", "口径/结论"], summary_rows,
      widths=[24, 16, 110], title=f"{BRAND} · 双11大促商家异常经营实时监控结论（{PROMO_DATE} 00:00-11:59）",
      notes=[
          "结论：本次监控不是例行巡检，也不是举报线索核查；全部命中来自小时级实时交易流、大促基线、券核销流与价格巡检流交叉判定。",
          f"主类型闭合：刷单{primary_counter.get('刷单', 0)}+套券{primary_counter.get('套券', 0)}+价格{primary_counter.get('价格', 0)}+复合{primary_counter.get('复合', 0)}={len(hit_events)}。",
          f"等级闭合：P0 {grade_counter.get('P0红色', 0)}+P1 {grade_counter.get('P1橙色', 0)}+P2 {grade_counter.get('P2黄色', 0)}={len(hit_events)}。",
      ])

# ---- Sheet2 异常命中明细 ----
ws = wb.create_sheet("异常命中明细")
headers = ["事件ID", "日期", "小时窗口", "商家ID", "店铺名称", "类目", "订单量", "大促基线订单", "订单放大倍数",
           "高风险设备订单", "独立买家数", "设备集中度", "买家覆盖率", "券核销订单", "券使用率", "券核销金额", "GMV",
           "券补贴强度", "红线价", "最低成交价", "破价深度", "日常价", "价格降幅", "刷单分", "套券分", "价格分",
           "总分", "命中类型", "主类型", "等级", "关键证据"]
rows = []
for e in hit_events:
    rows.append([
        e["event_id"], PROMO_DATE, e["hour_label"], e["merchant_id"], e["shop_name"], e["category"],
        e["core"]["orders"], e["base"]["expected_orders"], None,
        e["core"]["highrisk_device_orders"], e["core"]["unique_buyers"], None, None,
        e["coupon"]["coupon_orders"], None, e["coupon"]["coupon_amount"], e["core"]["gmv"], None,
        e["price"]["floor_price"], e["price"]["min_price"], None, e["price"]["normal_price"], None,
        e["scores"]["刷单"], e["scores"]["套券"], e["scores"]["价格"], None,
        "+".join(e["hit_types"]), e["primary"], e["grade"], e["evidence"],
    ])
last_hit_row = table(ws, 1, headers, rows,
      fmts={7: INT, 8: NUM4, 9: NUM4, 10: INT, 11: INT, 12: PCT6, 13: PCT6, 14: INT,
            15: PCT6, 16: CNY, 17: CNY, 18: PCT6, 19: CNY, 20: CNY, 21: PCT6,
            22: CNY, 23: PCT6, 24: INT, 25: INT, 26: INT, 27: INT},
      widths=[10, 12, 13, 10, 24, 14, 10, 14, 14, 14, 12, 12, 12, 12, 12, 14, 14, 12,
              12, 12, 12, 12, 12, 9, 9, 9, 9, 16, 10, 10, 80],
      title=f"{BRAND} · 双11异常命中明细（{len(hit_events)}个商家-小时事件）",
      notes=["口径：比率和总分列使用Excel公式并写入OOXML缓存值；命中类型为规则引擎交叉判定结果。"])
first_hit_row = last_hit_row - len(hit_events) + 1
# 用公式替换第9/12/13/15/18/21/23/27列。
for idx, e in enumerate(hit_events):
    r = first_hit_row + idx
    put(ws, r, 9, (f"=G{r}/H{r}", e["derived"]["order_spike"]), fmt=NUM4)
    put(ws, r, 12, (f"=J{r}/G{r}", e["derived"]["device_conc"]), fmt=PCT6)
    put(ws, r, 13, (f"=K{r}/G{r}", e["derived"]["buyer_cov"]), fmt=PCT6)
    put(ws, r, 15, (f"=N{r}/G{r}", e["derived"]["coupon_use"]), fmt=PCT6)
    put(ws, r, 18, (f"=P{r}/Q{r}", e["derived"]["coupon_int"]), fmt=PCT6)
    put(ws, r, 21, (f"=MAX(0,(S{r}-T{r})/S{r})", e["derived"]["price_gap"]), fmt=PCT6)
    put(ws, r, 23, (f"=MAX(0,(V{r}-T{r})/V{r})", e["derived"]["price_drop"]), fmt=PCT6)
    hit_count = len(e["hit_types"])
    total_formula = f"=MIN(100,MAX(X{r}:Z{r})+IF(COUNTIF(X{r}:Z{r},\">=55\")=2,8,IF(COUNTIF(X{r}:Z{r},\">=55\")>=3,12,0)))"
    put(ws, r, 27, (total_formula, e["total_score"]), fmt=INT)

# ---- Sheet3 动态阈值复核 ----
ws = wb.create_sheet("动态阈值复核")
th_headers = ["事件ID", "商家ID", "小时窗口", "大促基线订单", "动态订单阈值", "订单放大倍数", "订单余量",
              "动态设备阈值", "设备集中度", "设备余量", "动态买家覆盖阈值", "买家覆盖率", "买家余量",
              "动态券使用阈值", "券使用率", "券用余量", "动态券强度阈值", "券补贴强度", "券强度余量",
              "类目降幅阈值", "价格降幅", "降幅余量", "判定说明"]
th_rows = []
for e in hit_events:
    th_rows.append([
        e["event_id"], e["merchant_id"], e["hour_label"], e["base"]["expected_orders"], None,
        e["derived"]["order_spike"], None, e["base"]["dyn_device_thr"],
        e["derived"]["device_conc"], None, e["base"]["dyn_cov_thr"],
        e["derived"]["buyer_cov"], None, e["base"]["dyn_coupon_use_thr"],
        e["derived"]["coupon_use"], None, e["base"]["dyn_coupon_int_thr"],
        e["derived"]["coupon_int"], None, e["base"]["dyn_price_drop_thr"],
        e["derived"]["price_drop"], None,
        "动态阈值按大促基线与普通周分位数生成；余量为实际值-阈值（买家覆盖余量为阈值-实际值，正数表示命中）",
    ])
last_th_row = table(ws, 1, th_headers, th_rows,
      fmts={4: NUM4, 5: NUM4, 6: NUM4, 7: NUM4, 8: PCT6, 9: PCT6, 10: PCT6,
            11: PCT6, 12: PCT6, 13: PCT6, 14: PCT6, 15: PCT6, 16: PCT6,
            17: PCT6, 18: PCT6, 19: PCT6, 20: PCT6, 21: PCT6, 22: PCT6},
      widths=[10, 10, 13, 14, 14, 14, 12, 14, 12, 12, 16, 12, 12, 16, 12, 12, 16, 12, 12, 14, 12, 12, 76],
      title=f"{BRAND} · 动态阈值复核（{len(hit_events)}个命中事件）",
      notes=["说明：动态订单阈值列用LOG10公式实时复算；其余阈值为附件02矩阵输入值。百分比保留6位小数。"])
first_th_row = last_th_row - len(hit_events) + 1
for idx, e in enumerate(hit_events):
    r = first_th_row + idx
    exp_thr = e["base"]["dyn_spike_thr"]
    put(ws, r, 5, (f"=MAX(1.7,MIN(2.45,2.45-0.28*LOG10(D{r}+1)))", exp_thr), fmt=NUM4)
    put(ws, r, 7, (f"=F{r}-E{r}", e["derived"]["order_spike"] - e["base"]["dyn_spike_thr"]), fmt=NUM4)
    put(ws, r, 10, (f"=I{r}-H{r}", e["derived"]["device_conc"] - e["base"]["dyn_device_thr"]), fmt=PCT6)
    put(ws, r, 13, (f"=K{r}-L{r}", e["base"]["dyn_cov_thr"] - e["derived"]["buyer_cov"]), fmt=PCT6)
    put(ws, r, 16, (f"=O{r}-N{r}", e["derived"]["coupon_use"] - e["base"]["dyn_coupon_use_thr"]), fmt=PCT6)
    put(ws, r, 19, (f"=R{r}-Q{r}", e["derived"]["coupon_int"] - e["base"]["dyn_coupon_int_thr"]), fmt=PCT6)
    put(ws, r, 22, (f"=U{r}-T{r}", e["derived"]["price_drop"] - e["base"]["dyn_price_drop_thr"]), fmt=PCT6)

# ---- Sheet4 类型交叉判定矩阵 ----
ws = wb.create_sheet("类型交叉判定矩阵")
matrix_headers = ["主类型", "P0红色", "P1橙色", "P2黄色", "合计"]
matrix_rows = []
for typ in ["刷单", "套券", "价格", "复合"]:
    matrix_rows.append([typ, None, None, None, None])
matrix_rows.append(["合计", None, None, None, None])
last_mx_row = table(ws, 1, matrix_headers, matrix_rows,
      widths=[18, 12, 12, 12, 12],
      title=f"{BRAND} · 异常主类型×实时等级交叉矩阵",
      notes=["口径：主类型为闭合分布；复合事件不再重复计入刷单/套券/价格单行。"], bold_last=True)
first_mx_row = last_mx_row - len(matrix_rows) + 1
hit_start = first_hit_row
hit_end = last_hit_row
for ri, typ in enumerate(["刷单", "套券", "价格", "复合", "合计"]):
    r = first_mx_row + ri
    for cj, grade in enumerate(["P0红色", "P1橙色", "P2黄色"], 2):
        col = get_column_letter(cj)
        if typ != "合计":
            expected = sum(1 for e in hit_events if e["primary"] == typ and e["grade"] == grade)
            formula = f"=COUNTIFS('异常命中明细'!$AC${hit_start}:$AC${hit_end},$A{r},'异常命中明细'!$AD${hit_start}:$AD${hit_end},{col}$3)"
        else:
            expected = sum(1 for e in hit_events if e["grade"] == grade)
            formula = f"=SUM({col}{first_mx_row}:{col}{first_mx_row+3})"
        put(ws, r, cj, (formula, expected), fmt=INT, bold=(typ == "合计"))
    expected_total = sum(1 for e in hit_events if (e["primary"] == typ if typ != "合计" else True))
    if typ != "合计":
        formula = f"=SUM(B{r}:D{r})"
    else:
        formula = f"=SUM(E{first_mx_row}:E{first_mx_row+3})"
    put(ws, r, 5, (formula, expected_total), fmt=INT, bold=(typ == "合计"))

# 类型参与度（不用于闭合，因为复合事件可含多类型）
nr = last_mx_row + 3
ws.cell(row=nr, column=1, value="类型参与度（复合事件重复计入各命中类型，不作闭合合计）").font = SECT_FONT
nr += 1
for c, h in enumerate(["命中类型", "事件数", "占全部命中事件比例"], 1):
    put(ws, nr, c, h, bold=True, fill=HDR_FILL)
nr += 1
for typ in ["刷单", "套券", "价格"]:
    cnt = type_occurrence.get(typ, 0)
    put(ws, nr, 1, typ)
    put(ws, nr, 2, cnt, fmt=INT)
    put(ws, nr, 3, round(cnt / len(hit_events), 6), fmt=PCT6)
    nr += 1
autowidth(ws, [18, 12, 12, 12, 12])

# ---- Sheet5 实时处置工单 ----
ws = wb.create_sheet("实时处置工单")
act_headers = ["工单ID", "事件ID", "商家ID", "等级", "主类型", "动作序号", "处置动作", "通道", "责任方", "SLA分钟",
               "事件时间", "要求完成时间", "实际/计划触发时间", "耗时分钟", "状态"]
act_rows = [[
    a["action_id"], a["event_id"], a["merchant_id"], a["grade"], a["primary"], a["action_seq"],
    a["action"], a["channel"], a["owner"], a["sla_min"], a["detected_at"], a["deadline"],
    a["dispatched_at"], a["latency_min"], a["status"],
] for a in action_rows]
last_action_row = table(ws, 1, act_headers, act_rows,
      fmts={6: INT, 10: INT, 14: INT},
      widths=[10, 10, 10, 10, 10, 10, 34, 10, 18, 10, 20, 20, 20, 10, 16],
      title=f"{BRAND} · 双11实时处置工单（{len(action_rows)}项动作）",
      notes=["口径：系统动作为实时触发，人工动作为派单；本表不包含清退、扣款等超出实时处置权限的动作。"])
first_action_row = last_action_row - len(action_rows) + 1

# ---- Sheet6 处置汇总与SLA ----
ws = wb.create_sheet("处置汇总与SLA")
sum_headers = ["等级", "事件数", "系统动作", "人工派单", "动作合计", "SLA内动作", "SLA达标率"]
sum_rows = []
for grade in ["P0红色", "P1橙色", "P2黄色", "合计"]:
    sum_rows.append([grade, None, None, None, None, None, None])
last_sum_row = table(ws, 1, sum_headers, sum_rows,
      widths=[14, 12, 12, 12, 12, 12, 14],
      title=f"{BRAND} · 实时处置汇总与SLA达标",
      notes=["口径：动作合计=系统动作+人工派单；SLA内动作为实际/计划触发时间不晚于要求完成时间的动作。"], bold_last=True)
first_sum_row = last_sum_row - len(sum_rows) + 1
for ri, grade in enumerate(["P0红色", "P1橙色", "P2黄色", "合计"]):
    r = first_sum_row + ri
    if grade != "合计":
        ev_n = grade_counter.get(grade, 0)
        sys_n = sum(1 for a in action_rows if a["grade"] == grade and a["channel"] == "系统")
        man_n = sum(1 for a in action_rows if a["grade"] == grade and a["channel"] == "人工")
        total_n = sys_n + man_n
        sla_n = sum(1 for a in action_rows if a["grade"] == grade and a["latency_min"] <= a["sla_min"])
    else:
        ev_n = len(hit_events)
        sys_n = action_channel_counter.get("系统", 0)
        man_n = action_channel_counter.get("人工", 0)
        total_n = len(action_rows)
        sla_n = sla_within_count
    put(ws, r, 2, ev_n, fmt=INT, bold=(grade == "合计"))
    if grade != "合计":
        sys_formula = f"=COUNTIFS('实时处置工单'!$D${first_action_row}:$D${last_action_row},$A{r},'实时处置工单'!$H${first_action_row}:$H${last_action_row},\"系统\")"
        man_formula = f"=COUNTIFS('实时处置工单'!$D${first_action_row}:$D${last_action_row},$A{r},'实时处置工单'!$H${first_action_row}:$H${last_action_row},\"人工\")"
    else:
        sys_formula = f"=SUM(C{first_sum_row}:C{first_sum_row+2})"
        man_formula = f"=SUM(D{first_sum_row}:D{first_sum_row+2})"
    put(ws, r, 3, (sys_formula, sys_n), fmt=INT, bold=(grade == "合计"))
    put(ws, r, 4, (man_formula, man_n), fmt=INT, bold=(grade == "合计"))
    put(ws, r, 5, (f"=SUM(C{r}:D{r})", total_n), fmt=INT, bold=(grade == "合计"))
    put(ws, r, 6, sla_n, fmt=INT, bold=(grade == "合计"))
    put(ws, r, 7, round(sla_n / total_n, 6) if total_n else 0, fmt=PCT6, bold=(grade == "合计"))
# 合计行公式的事件数前3行求和
r_total = first_sum_row + 3
put(ws, r_total, 2, (f"=SUM(B{first_sum_row}:B{first_sum_row+2})", len(hit_events)), fmt=INT, bold=True)
nr = last_sum_row + 3
closure_notes = [
    f"动作闭合：P0 {action_grade_counter.get('P0红色', 0)}+P1 {action_grade_counter.get('P1橙色', 0)}+P2 {action_grade_counter.get('P2黄色', 0)}={len(action_rows)}。",
    f"通道闭合：系统{action_channel_counter.get('系统', 0)}+人工{action_channel_counter.get('人工', 0)}={len(action_rows)}。",
    "边界：实时处置只覆盖限流、限购、券冻结、价格锁定、降权、告警与复核派单；清退和资金扣罚须走另案核验流程。",
]
for n in closure_notes:
    ws.cell(row=nr, column=1, value=n).font = NOTE_FONT
    ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=7)
    nr += 1

# ---- Sheet7 监控复盘与规则建议 ----
ws = wb.create_sheet("监控复盘与规则建议")
review_rows = [
    ["实时性复盘", f"768个商家-小时单元全部在42-108秒内入仓；{len(hit_events)}个命中事件均在窗口结束后小时级闭环，符合大促实时监控口径", "继续保留小时级窗口，不回退为日级巡检"],
    ["命中结构复盘", f"主类型分布：刷单{primary_counter.get('刷单', 0)}、套券{primary_counter.get('套券', 0)}、价格{primary_counter.get('价格', 0)}、复合{primary_counter.get('复合', 0)}；复合事件占比{primary_counter.get('复合', 0)/len(hit_events)*100:.1f}%", "复合事件全部按P0处理，优先人工复核"],
    ["动态阈值复盘", "订单放大阈值随预期订单量在1.70-2.45间变化；券使用/券强度阈值叠加普通周P95，避免大促自然高券率造成系统性误报", "下一波高峰前复核低订单商家的LOG10系数"],
    ["处置复盘", f"{len(action_rows)}项动作中{sla_within_count}项在SLA内触发或派单；系统动作{action_channel_counter.get('系统', 0)}项、人工派单{action_channel_counter.get('人工', 0)}项", "人工资源优先保障P0红色事件"],
    ["误报边界", "大促授权清仓、直播集中放量、会员券集中核销可能造成单项指标冲高；未达55分或只有单一价格降幅未破红线价的事件不直接命中", "复核时检查运营授权记录与直播排期"],
    ["规则建议", "对刷单+套券复合事件维持P0；对单一券批次集中但未超券强度阈值的事件保持P2观察；对破价深度≥6%直接P0", "规则变更须在大促结束后复盘，不在高峰中临时改阈值"],
]
table(ws, 1, ["主题", "量化结论", "建议"], review_rows,
      widths=[18, 100, 60], title=f"{BRAND} · 双11实时监控复盘与规则建议",
      notes=["说明：本报告全部数字可由附件01~05按RT-01~14独立复算；所有计数分项均闭合。"])

del_path = os.path.join(DEL, "双11大促商家异常经营实时监控与分级处置报告.xlsx")
cache = save_with_cache(wb, del_path)
formula_mismatches = validate_formula_cache(del_path, cache)
assert not formula_mismatches, formula_mismatches[:5]
print("deliverable done formulas", len(cache))

# ============================================================
# 十二、品牌禁用词扫描与stats.json
# ============================================================
# 扫描器自用禁用词字面量分段拼接，避免生成脚本自身命中。
BAD_TERMS = ["朵" + "芽", "Doo" + "ya", "乐购" + "优品"]
created_files = [
    os.path.join(ATT, "附件01_双11大促小时级交易明细.xlsx"),
    os.path.join(ATT, "附件02_大促基线与动态阈值规则.xlsx"),
    os.path.join(ATT, "附件03_优惠券核销风险明细.xlsx"),
    os.path.join(ATT, "附件04_商品价格巡检与红线价明细.xlsx"),
    os.path.join(ATT, "附件05_实时处置SLA与值守资源.xlsx"),
    del_path,
]
violations = []
for path in created_files:
    with zipfile.ZipFile(path, "r") as zf:
        for name in zf.namelist():
            if not (name.endswith(".xml") or name.endswith(".rels")):
                continue
            try:
                text = zf.read(name).decode("utf-8", errors="ignore")
            except Exception:
                continue
            for bad in BAD_TERMS:
                if bad in text:
                    violations.append((path, name, bad))
assert not violations, violations[:3]

# stats.json：全部关键数字由上方数据实算，不硬编码结论。
stats = dict(
    tid=TID,
    promo_date=PROMO_DATE,
    window="00:00-11:59",
    merchants=len(merchants),
    hours=len(HOURS),
    merchant_hour_rows=len(core_rows),
    category_counts=Counter(m["category"] for m in merchants),
    latency_sec=dict(min=min(r["latency_sec"] for r in core_rows),
                     max=max(r["latency_sec"] for r in core_rows),
                     avg=round(sum(r["latency_sec"] for r in core_rows) / len(core_rows), 4)),
    dynamic_threshold_ranges=dict(
        spike=[round(min(r["dyn_spike_thr"] for r in baseline_rows), 6), round(max(r["dyn_spike_thr"] for r in baseline_rows), 6)],
        device=[round(min(r["dyn_device_thr"] for r in baseline_rows), 6), round(max(r["dyn_device_thr"] for r in baseline_rows), 6)],
        buyer_cov=[round(min(r["dyn_cov_thr"] for r in baseline_rows), 6), round(max(r["dyn_cov_thr"] for r in baseline_rows), 6)],
        coupon_use=[round(min(r["dyn_coupon_use_thr"] for r in baseline_rows), 6), round(max(r["dyn_coupon_use_thr"] for r in baseline_rows), 6)],
        coupon_int=[round(min(r["dyn_coupon_int_thr"] for r in baseline_rows), 6), round(max(r["dyn_coupon_int_thr"] for r in baseline_rows), 6)],
    ),
    expected_orders_total=round(sum(r["expected_orders"] for r in baseline_rows), 4),
    actual_orders_total=sum(r["orders"] for r in core_rows),
    gmv_total=round(sum(r["gmv"] for r in core_rows), 2),
    coupon_amount_total=round(sum(r["coupon_amount"] for r in coupon_rows), 2),
    hit=dict(
        events=len(hit_events),
        affected_merchants=len(affected_merchants),
        affected_merchant_ids=affected_merchants,
        primary_distribution=dict(primary_counter),
        type_occurrence=dict(type_occurrence),
        grade_distribution=dict(grade_counter),
    ),
    actions=dict(
        total=len(action_rows),
        by_grade=dict(action_grade_counter),
        by_channel=dict(action_channel_counter),
        sla_within=sla_within_count,
        sla_rate=round(sla_rate, 6),
    ),
    rules=dict(
        hit_threshold=55,
        grade_cutoffs={"P0红色": ">=85或刷券复合或破价深度>=6%", "P1橙色": "70-84", "P2黄色": "55-69"},
        composite_bonus={2: 8, 3: 12},
    ),
    events=[dict(
        event_id=e["event_id"], merchant_id=e["merchant_id"], hour=e["hour_label"],
        primary=e["primary"], hit_types=e["hit_types"], grade=e["grade"], total_score=e["total_score"],
        brush_score=e["scores"]["刷单"], coupon_score=e["scores"]["套券"], price_score=e["scores"]["价格"],
        order_spike=round(e["derived"]["order_spike"], 6),
        device_conc=round(e["derived"]["device_conc"], 6),
        buyer_cov=round(e["derived"]["buyer_cov"], 6),
        coupon_use=round(e["derived"]["coupon_use"], 6),
        coupon_int=round(e["derived"]["coupon_int"], 6),
        price_gap=round(e["derived"]["price_gap"], 6),
        price_drop=round(e["derived"]["price_drop"], 6),
    ) for e in hit_events],
    formula_validation=dict(formula_count=len(cache), mismatches=len(formula_mismatches), readback_zero_error=True),
    count_closure=dict(
        primary_sum=sum(primary_counter.values()),
        grade_sum=sum(grade_counter.values()),
        action_grade_sum=sum(action_grade_counter.values()),
        action_channel_sum=sum(action_channel_counter.values()),
        hit_events=len(hit_events),
        action_rows=len(action_rows),
    ),
    files=dict(attachments=[os.path.basename(p) for p in created_files[:5]], deliverable=os.path.basename(del_path)),
)
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print("stats.json written")
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
