#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037456608448319 常规周度库存目标水位测算（24 SKU×3仓×5渠道）。"""
import json
import math
import os
import random
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037456608448319"
ENTITY = "棉朵BloomBaby"
COMPANY = "棉朵（上海）母婴科技有限公司"
REPORT_DATE = date(2026, 12, 15)
REVIEW_WEEKS = 1.0
WEEK_COUNT = 12
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
for _d in (ATT, DEL):
    os.makedirs(_d, exist_ok=True)

D = lambda x: Decimal(str(x))
def money(x):
    return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))
def ceil_to(value, significance=1):
    value, significance = float(value), float(significance)
    if value <= 0:
        return 0
    return math.ceil(value / significance - 1e-9) * significance
def floor_to(value, significance=1):
    value, significance = float(value), float(significance)
    if value <= 0:
        return 0
    return math.floor(value / significance + 1e-9) * significance
def pct6(value):
    return f"{float(value) * 100:.6f}%"
def f2(value):
    return float(money(value))
def qstr(text):
    return str(text).replace('"', '""')

WAREHOUSES = [
    ("WH01", "华东仓", 1.25),
    ("WH02", "华南仓", 1.00),
    ("WH03", "西南仓", 0.75),
]
WH_NAME = {c: n for c, n, _ in WAREHOUSES}
CHANNEL_ROWS = [
    ("天猫", 1.25, 0.95, 1.645),
    ("京东", 1.15, 0.97, 1.880),
    ("抖音", 1.00, 0.94, 1.555),
    ("私域", 0.45, 0.90, 1.282),
    ("跨境", 0.55, 0.98, 2.054),
]
CHANNELS = [r[0] for r in CHANNEL_ROWS]
CH_SERVICE = {r[0]: r[2] for r in CHANNEL_ROWS}
CH_Z = {r[0]: r[3] for r in CHANNEL_ROWS}

SUPPLIERS = {
    "SP01": {"name": "华东乳品供应中心", "lead": 2.2, "lead_std": 0.35},
    "SP02": {"name": "华中纸品制造中心", "lead": 1.8, "lead_std": 0.30},
    "SP03": {"name": "苏州湿巾工厂", "lead": 1.4, "lead_std": 0.25},
    "SP04": {"name": "上海洗护工厂", "lead": 1.2, "lead_std": 0.20},
    "SP05": {"name": "浙江喂哺器具工厂", "lead": 1.6, "lead_std": 0.28},
}
CAT_SUPPLIER = {"奶粉": "SP01", "纸尿裤": "SP02", "湿巾": "SP03", "洗护": "SP04", "喂养器具": "SP05"}

# sku, 商品主题, 品类, 单位成本, 箱规, MOQ, 单件库容, 毛利率, 需求波动系数, 基准周需求
SKU_ROWS = [
    ("BB-M01", "婴幼儿配方奶粉1段800g", "奶粉", 168.00, 12, 48, 1.80, 0.32, 1.05, 62),
    ("BB-M02", "婴幼儿配方奶粉2段800g", "奶粉", 162.00, 12, 48, 1.80, 0.32, 1.06, 70),
    ("BB-M03", "婴幼儿配方奶粉3段800g", "奶粉", 158.00, 12, 48, 1.80, 0.31, 1.07, 76),
    ("BB-M04", "儿童成长配方奶粉700g", "奶粉", 148.00, 12, 48, 1.75, 0.30, 1.04, 52),
    ("BB-D01", "纸尿裤NB码68片", "纸尿裤", 96.00, 12, 60, 2.40, 0.28, 1.12, 98),
    ("BB-D02", "纸尿裤S码62片", "纸尿裤", 98.00, 12, 60, 2.40, 0.28, 1.13, 112),
    ("BB-D03", "纸尿裤M码56片", "纸尿裤", 102.00, 12, 60, 2.45, 0.29, 1.14, 124),
    ("BB-D04", "纸尿裤L码50片", "纸尿裤", 106.00, 12, 60, 2.50, 0.29, 1.15, 118),
    ("BB-D05", "拉拉裤XL码44片", "纸尿裤", 108.00, 12, 60, 2.50, 0.30, 1.14, 104),
    ("BB-D06", "拉拉裤XXL码40片", "纸尿裤", 110.00, 12, 60, 2.55, 0.30, 1.12, 88),
    ("BB-W01", "婴儿手口湿巾80抽", "湿巾", 29.00, 24, 96, 1.20, 0.25, 1.18, 176),
    ("BB-W02", "婴儿湿巾20抽便携装", "湿巾", 16.00, 24, 96, 0.70, 0.24, 1.16, 210),
    ("BB-W03", "加厚棉柔湿巾80抽", "湿巾", 34.00, 24, 96, 1.30, 0.26, 1.20, 154),
    ("BB-W04", "婴儿湿厕巾80抽", "湿巾", 32.00, 24, 96, 1.25, 0.25, 1.17, 132),
    ("BB-C01", "婴儿洗发沐浴露300ml", "洗护", 42.00, 12, 48, 0.80, 0.30, 1.08, 58),
    ("BB-C02", "婴儿润肤乳200ml", "洗护", 48.00, 12, 48, 0.75, 0.31, 1.07, 62),
    ("BB-C03", "婴儿护臀膏50g", "洗护", 38.00, 12, 48, 0.45, 0.32, 1.09, 54),
    ("BB-C04", "婴儿洗衣液1L", "洗护", 36.00, 12, 48, 0.90, 0.29, 1.06, 66),
    ("BB-F01", "PPSU奶瓶160ml", "喂养器具", 58.00, 6, 30, 0.90, 0.35, 1.02, 34),
    ("BB-F02", "PPSU奶瓶240ml", "喂养器具", 62.00, 6, 30, 0.95, 0.35, 1.03, 38),
    ("BB-F03", "婴儿学饮杯240ml", "喂养器具", 54.00, 6, 30, 0.90, 0.34, 1.02, 32),
    ("BB-F04", "辅食碗勺套装", "喂养器具", 46.00, 6, 30, 1.10, 0.33, 1.01, 28),
    ("BB-F05", "硅胶软勺两支装", "喂养器具", 22.00, 6, 30, 0.35, 0.36, 1.00, 42),
    ("BB-F06", "便携奶粉分装盒", "喂养器具", 28.00, 6, 30, 0.55, 0.35, 1.02, 30),
]
SKUS = []
for sku, topic, cat, cost, carton, moq, storage, margin, factor, base in SKU_ROWS:
    sp = CAT_SUPPLIER[cat]
    SKUS.append({
        "sku": sku, "name": f"{ENTITY}{topic}", "topic": topic, "cat": cat, "supplier": sp,
        "supplier_name": SUPPLIERS[sp]["name"], "cost": money(cost), "carton": carton, "moq": moq,
        "storage": storage, "margin": margin, "factor": factor, "base": base,
        "lead": SUPPLIERS[sp]["lead"], "lead_std": SUPPLIERS[sp]["lead_std"],
    })
SKU_MAP = {s["sku"]: s for s in SKUS}
assert len(SKUS) == 24 and len(set(s["sku"] for s in SKUS)) == 24
assert all(s["moq"] % s["carton"] == 0 for s in SKUS)

# ---------- 12周销量与组合目标水位（先算目标，再生成库存快照） ----------
last_week_start = date(2026, 12, 7)
WEEK_STARTS = [last_week_start - timedelta(days=7 * (WEEK_COUNT - 1 - i)) for i in range(WEEK_COUNT)]
assert WEEK_STARTS[0].isoformat() == "2026-09-21" and WEEK_STARTS[-1].isoformat() == "2026-12-07"
rng = random.Random(20261215)
COMBOS = []
for si, sku in enumerate(SKUS):
    for wi, (wh, wh_name, wf) in enumerate(WAREHOUSES):
        for ci, (ch, cf, service, zval) in enumerate(CHANNEL_ROWS):
            vals = []
            for w in range(WEEK_COUNT):
                seasonal = 1.0 + 0.08 * math.sin((w + si % 5) / 2.1)
                if w in (7, 10) and ch == "抖音":
                    seasonal += 0.10
                if w == 10 and ch in ("天猫", "京东"):
                    seasonal += 0.06
                raw = sku["base"] * wf * cf * seasonal * rng.uniform(0.88, 1.12)
                vals.append(max(1, int(round(raw))))
            mean = sum(vals) / WEEK_COUNT
            stdev = (sum((x - mean) ** 2 for x in vals) / (WEEK_COUNT - 1)) ** 0.5
            adj_sigma = stdev * sku["factor"]
            protection = sku["lead"] + REVIEW_WEEKS
            demand_mean = mean * protection
            variance = protection * adj_sigma * adj_sigma + mean * mean * sku["lead_std"] * sku["lead_std"]
            safety = xl_round(zval * math.sqrt(variance), 2)
            target = int(ceil_to(demand_mean + safety, 1))
            key = f'{sku["sku"]}|{wh}|{ch}'
            COMBOS.append({
                "key": key, "sku": sku["sku"], "warehouse": wh, "warehouse_name": wh_name,
                "channel": ch, "service": service, "z": zval, "sales": vals,
                "mean": mean, "stdev": stdev, "adj_sigma": adj_sigma,
                "protection": protection, "demand_mean": demand_mean, "variance": variance,
                "safety": safety, "target": target, "current": 0, "inbound": 0,
            })
assert len(COMBOS) == 24 * 3 * 5 == 360
assert sum(len(c["sales"]) for c in COMBOS) == 4320

# ---------- 库存快照：18个仓品无缺口、54个仓品有缺口；含一个MOQ边界 ----------
pair_keys = [(s["sku"], wh) for s in SKUS for wh, _, _ in WAREHOUSES]
shuffled = list(range(len(pair_keys)))
random.Random(81).shuffle(shuffled)
PAIR_GROUP = {}
for pos, idx in enumerate(shuffled):
    PAIR_GROUP[pair_keys[idx]] = "无缺口" if pos < 18 else "常规缺口" if pos < 48 else "高缺口"
mod_pair_keys = [k for k in pair_keys if PAIR_GROUP[k] == "常规缺口"]
none_pair_keys = [k for k in pair_keys if PAIR_GROUP[k] == "无缺口"]
BOUNDARY_MOQ_PAIR = mod_pair_keys[0]
BOUNDARY_NONE_PAIR = none_pair_keys[0]

def allocate_total(total, weights):
    floors = [int(total * w) for w in weights]
    diff = int(total) - sum(floors)
    order = sorted(range(len(weights)), key=lambda i: (total * weights[i] - floors[i], weights[i]), reverse=True)
    for i in order[:diff]:
        floors[i] += 1
    assert sum(floors) == int(total)
    return floors

pair_targets = {}
for sku, wh in pair_keys:
    pair_targets[(sku, wh)] = sum(c["target"] for c in COMBOS if c["sku"] == sku and c["warehouse"] == wh)

combo_map = {c["key"]: c for c in COMBOS}
pair_available_plan = {}
for pi, (sku, wh) in enumerate(pair_keys):
    target_total = pair_targets[(sku, wh)]
    group = PAIR_GROUP[(sku, wh)]
    if group == "无缺口":
        ratio = 1.04 + (pi % 5) * 0.025
        available = int(target_total * ratio)
    elif group == "常规缺口":
        ratio = 0.80 + (pi % 7) * 0.018
        available = int(target_total * ratio)
    else:
        ratio = 0.48 + (pi % 9) * 0.022
        available = int(target_total * ratio)
    if (sku, wh) == BOUNDARY_NONE_PAIR:
        available = target_total + 3
    if (sku, wh) == BOUNDARY_MOQ_PAIR:
        available = target_total - 9
    assert available > 0
    pair_available_plan[(sku, wh)] = available
    members = [c for c in COMBOS if c["sku"] == sku and c["warehouse"] == wh]
    weights = [c["target"] / target_total for c in members]
    allocs = allocate_total(available, weights)
    for ci, (combo, alloc) in enumerate(zip(members, allocs)):
        inbound = min(alloc, int(alloc * (0.12 + ((pi + ci) % 4) * 0.05)))
        combo["current"] = alloc - inbound
        combo["inbound"] = inbound
        assert combo["current"] >= 0 and combo["inbound"] >= 0

for c in COMBOS:
    pair_total = sum(x["current"] + x["inbound"] for x in COMBOS if x["sku"] == c["sku"] and x["warehouse"] == c["warehouse"])
    if c["sku"] == BOUNDARY_MOQ_PAIR[0] and c["warehouse"] == BOUNDARY_MOQ_PAIR[1]:
        assert pair_total == pair_targets[BOUNDARY_MOQ_PAIR] - 9
        break

# ---------- 仓品汇总、优先级与基础建议量 ----------
PAIRS = []
for pi, (sku, wh) in enumerate(pair_keys):
    sku_row = SKU_MAP[sku]
    members = [c for c in COMBOS if c["sku"] == sku and c["warehouse"] == wh]
    target_total = sum(c["target"] for c in members)
    mean_total = sum(c["mean"] for c in members)
    current_total = sum(c["current"] for c in members)
    inbound_total = sum(c["inbound"] for c in members)
    available = current_total + inbound_total
    gap = max(0, target_total - available)
    coverage = available / max(mean_total, 1)
    protection = sku_row["lead"] + REVIEW_WEEKS
    shortage_rate = gap / max(target_total, 1)
    coverage_gap_rate = max(0.0, (protection - coverage) / max(protection, 1))
    score = xl_round(100 * shortage_rate + 30 * coverage_gap_rate + 20 * sku_row["margin"], 2)
    base_order = max(sku_row["moq"], int(ceil_to(gap, sku_row["carton"]))) if gap > 0 else 0
    PAIRS.append({
        "pair_key": f"{sku}|{wh}", "sku": sku, "warehouse": wh, "warehouse_name": WH_NAME[wh],
        "supplier": sku_row["supplier"], "supplier_name": sku_row["supplier_name"], "cat": sku_row["cat"],
        "target": target_total, "mean": mean_total, "current": current_total, "inbound": inbound_total,
        "available": available, "gap": gap, "coverage": coverage, "cost": sku_row["cost"],
        "carton": sku_row["carton"], "moq": sku_row["moq"], "margin": sku_row["margin"],
        "lead": sku_row["lead"], "protection": protection, "storage": sku_row["storage"],
        "shortage_rate": shortage_rate, "coverage_gap_rate": coverage_gap_rate,
        "priority_score": score, "base_order": base_order, "group": PAIR_GROUP[(sku, wh)],
        "occupancy": xl_round(available * sku_row["storage"], 2), "members": members,
    })
assert len(PAIRS) == 72
assert sum(1 for p in PAIRS if p["gap"] == 0) == 18
assert any(0 < p["gap"] < p["moq"] for p in PAIRS)
PAIRS_SORTED = sorted(PAIRS, key=lambda p: (-p["priority_score"], p["sku"], p["warehouse"]))
assert all(PAIRS_SORTED[i]["priority_score"] >= PAIRS_SORTED[i + 1]["priority_score"] for i in range(len(PAIRS_SORTED) - 1))

# ---------- 约束容量/预算标定与迭代分配 ----------
BASE_ORDER_ROWS = [p for p in PAIRS_SORTED if p["base_order"] > 0]
BASE_COST = sum((D(p["base_order"]) * p["cost"] for p in BASE_ORDER_ROWS), D("0.00"))
BASE_SUPPLIER_UNITS = defaultdict(int)
BASE_WH_STORAGE = defaultdict(float)
OCCUPIED_WH_STORAGE = defaultdict(float)
for p in PAIRS:
    if p["base_order"] > 0:
        BASE_SUPPLIER_UNITS[p["supplier"]] += p["base_order"]
        BASE_WH_STORAGE[p["warehouse"]] = xl_round(BASE_WH_STORAGE[p["warehouse"]] + p["base_order"] * p["storage"], 2)
    OCCUPIED_WH_STORAGE[p["warehouse"]] = xl_round(OCCUPIED_WH_STORAGE[p["warehouse"]] + p["occupancy"], 2)

def simulate_constraints(supplier_caps, warehouse_caps, budget):
    used_supplier = defaultdict(int)
    used_storage = defaultdict(float)
    used_budget = D("0.00")
    out = {}
    for rank, p in enumerate(PAIRS_SORTED, 1):
        supplier_remaining = max(0, supplier_caps[p["supplier"]] - used_supplier[p["supplier"]])
        warehouse_free = max(0.0, warehouse_caps[p["warehouse"]] - OCCUPIED_WH_STORAGE[p["warehouse"]] - used_storage[p["warehouse"]])
        budget_remaining = max(D("0.00"), budget - used_budget)
        qty_by_wh = int(floor_to(warehouse_free / p["storage"], p["carton"])) if warehouse_free > 0 else 0
        qty_by_budget = int(floor_to(float(budget_remaining / p["cost"]), p["carton"])) if budget_remaining > 0 else 0
        allowed = min(p["base_order"], supplier_remaining, qty_by_wh, qty_by_budget)
        candidate = int(floor_to(max(0, allowed), p["carton"]))
        final_qty = candidate if p["base_order"] > 0 and candidate >= p["moq"] else 0
        if p["base_order"] == 0:
            status, limiting = "无补货需求", "无"
        elif final_qty == p["base_order"]:
            status, limiting = "通过", "无约束"
        elif final_qty == 0:
            status = "阻断"
            if supplier_remaining <= min(qty_by_wh, qty_by_budget):
                limiting = "供应商产能"
            elif qty_by_wh <= qty_by_budget:
                limiting = "仓库库容"
            else:
                limiting = "采购预算"
        else:
            status = "需调整"
            if supplier_remaining <= min(qty_by_wh, qty_by_budget):
                limiting = "供应商产能"
            elif qty_by_wh <= qty_by_budget:
                limiting = "仓库库容"
            else:
                limiting = "采购预算"
        amount = money(D(final_qty) * p["cost"])
        storage_use = xl_round(final_qty * p["storage"], 2)
        order_serial = float(to_excel(REPORT_DATE)) + 1 if final_qty > 0 else "—"
        arrival_serial = (float(to_excel(REPORT_DATE)) + 1 + xl_round(p["lead"] * 7, 0)) if final_qty > 0 else "—"
        out[p["pair_key"]] = {
            "rank": rank, "supplier_prior": used_supplier[p["supplier"]],
            "supplier_remaining": supplier_remaining, "warehouse_prior_storage": used_storage[p["warehouse"]],
            "budget_prior": used_budget, "qty_by_wh": qty_by_wh, "qty_by_budget": qty_by_budget,
            "allowed": allowed, "candidate": candidate, "final_qty": final_qty, "amount": amount,
            "final_storage": storage_use, "status": status, "unmet": max(0, p["gap"] - final_qty),
            "order_serial": order_serial, "arrival_serial": arrival_serial, "limiting": limiting,
        }
        used_supplier[p["supplier"]] += final_qty
        used_storage[p["warehouse"]] = xl_round(used_storage[p["warehouse"]] + storage_use, 2)
        used_budget += amount
    return out, used_supplier, used_storage, used_budget

SUPPLIER_PROFILES = [
    {sp: 0.95 for sp in SUPPLIERS},
    {"SP01": 0.86, "SP02": 0.96, "SP03": 0.90, "SP04": 0.93, "SP05": 0.89},
    {"SP01": 0.94, "SP02": 0.89, "SP03": 0.95, "SP04": 0.91, "SP05": 0.93},
    {"SP01": 0.82, "SP02": 0.92, "SP03": 0.87, "SP04": 0.90, "SP05": 0.85},
    {"SP01": 0.87, "SP02": 0.90, "SP03": 1.03, "SP04": 0.92, "SP05": 0.99},
]
WAREHOUSE_PROFILES = [
    {wh: 0.95 for wh, _, _ in WAREHOUSES},
    {"WH01": 0.91, "WH02": 0.96, "WH03": 0.93},
    {"WH01": 0.96, "WH02": 0.90, "WH03": 0.94},
    {"WH01": 0.88, "WH02": 0.93, "WH03": 0.91},
    {"WH01": 1.04, "WH02": 0.89, "WH03": 1.00},
]

def build_caps(sp_profile, wh_profile, budget_ratio):
    supplier_caps = {
        sp: max(50, int((BASE_SUPPLIER_UNITS[sp] * ratio) // 50 * 50))
        for sp, ratio in sp_profile.items()
    }
    warehouse_caps = {
        wh: math.ceil((OCCUPIED_WH_STORAGE[wh] + BASE_WH_STORAGE[wh] * ratio) / 100) * 100
        for wh, ratio in wh_profile.items()
    }
    raw_budget = D(float(BASE_COST) * budget_ratio)
    budget = money((raw_budget / D(1000)).quantize(Decimal("1"), rounding=ROUND_HALF_UP) * D(1000))
    return supplier_caps, warehouse_caps, budget

def evaluate_solution(supplier_caps, warehouse_caps, budget):
    result, us, uw, ub = simulate_constraints(supplier_caps, warehouse_caps, budget)
    cnt = Counter(x["status"] for x in result.values())
    factors = Counter(x["limiting"] for x in result.values() if x["limiting"] in ("供应商产能", "仓库库容", "采购预算"))
    return result, us, uw, ub, cnt, factors

solutions = []
for sp_profile in SUPPLIER_PROFILES:
    for wh_profile in WAREHOUSE_PROFILES:
        for budget_ratio in (0.82, 0.86, 0.88, 0.89, 0.90, 0.92, 0.94, 0.98, 1.00):
            caps, whcaps, budget = build_caps(sp_profile, wh_profile, budget_ratio)
            result, us, uw, ub, cnt, factors = evaluate_solution(caps, whcaps, budget)
            if cnt["无补货需求"] != 18:
                continue
            if not (4 <= cnt["需调整"] <= 12 and 3 <= cnt["阻断"] <= 12):
                continue
            full_factor = all(factors[x] >= 1 for x in ("供应商产能", "仓库库容", "采购预算"))
            score = cnt["通过"] + cnt["需调整"] * 2 + cnt["阻断"] + (30 if full_factor else 0)
            solutions.append((score, full_factor, sp_profile, wh_profile, budget_ratio, caps, whcaps, budget, result, us, uw, ub, cnt, factors))
assert solutions, "约束参数搜索无可行解"
solutions.sort(key=lambda x: (x[0], x[1]), reverse=True)
CHOSEN = solutions[0]
(_, FULL_FACTOR, CHOSEN_SP_PROFILE, CHOSEN_WH_PROFILE, CHOSEN_BUDGET_RATIO,
 SUPPLIER_CAPS, WAREHOUSE_CAPS, BUDGET, CONSTRAINT_RESULT, USED_SUPPLIER,
 USED_WH_STORAGE, USED_BUDGET, STATUS_CNT, FACTOR_CNT) = CHOSEN
# 若首组未覆盖三类限制，不失败但必须显式记录；搜索目标优先全覆盖。
for p in PAIRS:
    p.update(CONSTRAINT_RESULT[p["pair_key"]])
PAIRS_SORTED = sorted(PAIRS, key=lambda p: (-p["priority_score"], p["sku"], p["warehouse"]))
FINAL_COST = sum((p["amount"] for p in PAIRS), D("0.00"))
BUDGET_REMAINING = money(BUDGET - FINAL_COST)
UNMET_TOTAL = sum(p["unmet"] for p in PAIRS)
FINAL_UNITS = sum(p["final_qty"] for p in PAIRS)
BASE_UNITS = sum(p["base_order"] for p in PAIRS)
TARGET_TOTAL = sum(c["target"] for c in COMBOS)
SAFETY_TOTAL = sum((D(str(c["safety"])) for c in COMBOS), D("0.00"))
CURRENT_TOTAL = sum(c["current"] for c in COMBOS)
INBOUND_TOTAL = sum(c["inbound"] for c in COMBOS)
GAP_PAIR_TOTAL = sum(p["gap"] for p in PAIRS)
BASE_COST_CHECK = sum((D(p["base_order"]) * p["cost"] for p in PAIRS), D("0.00"))
assert BASE_COST_CHECK == BASE_COST
assert sum(STATUS_CNT.values()) == 72
assert STATUS_CNT["无补货需求"] == 18
assert FINAL_COST + BUDGET_REMAINING == BUDGET
assert all(USED_SUPPLIER[sp] <= SUPPLIER_CAPS[sp] for sp in SUPPLIER_CAPS)
assert all(OCCUPIED_WH_STORAGE[w] + USED_WH_STORAGE[w] <= WAREHOUSE_CAPS[w] + 1e-6 for w, _, _ in WAREHOUSES)
assert all(p["final_qty"] == 0 or p["final_qty"] >= p["moq"] for p in PAIRS)
assert all(p["final_qty"] % p["carton"] == 0 for p in PAIRS)
print("pairs=72 combos=360 sales_cells=4320")
print("status:", dict(STATUS_CNT), "factors:", dict(FACTOR_CNT), "budget:", float(BUDGET), "spend:", float(FINAL_COST))

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, INTG, SCOREFMT = '0.00', '0.000000%', '#,##0', '0.000000', '0.00'

def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    c = ws.cell(row, col)
    if isinstance(val, tuple) and isinstance(val[0], str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title, f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt:
        c.number_format = fmt
    if bold:
        c.font = HF if fill else Font(bold=True)
    if fill:
        c.fill = fill
    c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return c

def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None):
    ws = wb.create_sheet(name)
    ws.cell(1, 1, title).font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1):
        put(ws, 3, j, h, bold=True, fill=HDR)
    ws.row_dimensions[3].height = 32
    for i, row in enumerate(rows, 4):
        for j, v in enumerate(row, 1):
            put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths:
        autowidth(ws, widths)
    if notes:
        for k, n in enumerate(notes, 5 + len(rows)):
            ws.cell(k, 1, n).font = NF
            ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=len(headers))
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb, path):
    wb.save(path)
    if not CACHE:
        return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns)
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    wr = ET.fromstring(files["xl/workbook.xml"])
    rel = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets = {}
    for e in rel:
        raw = e.attrib["Target"].lstrip("/")
        targets[e.attrib["Id"]] = raw if raw.startswith("xl/") else "xl/" + raw
    sm = {e.attrib["name"]: targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile = {}
    for (sheet, coord), value in CACHE.items():
        byfile.setdefault(sm[sheet], {})[coord] = value
    for fn, vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals:
                continue
            value = vals[c.attrib["r"]]
            if isinstance(value, str):
                c.attrib["t"] = "str"
            else:
                c.attrib.pop("t", None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None:
                ve = ET.SubElement(c, f"{{{ns}}}v")
            ve.text = str(value) if isinstance(value, str) else repr(float(value))
        files[fn] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, v in files.items():
            z.writestr(n, v)
    CACHE.clear()

# ---------- independent formula semantics validator ----------
class XRange:
    def __init__(self, rows):
        self.rows = rows
        self.flat = [v for row in rows for v in row]

def flatten(value):
    if isinstance(value, XRange):
        return list(value.flat)
    if isinstance(value, (list, tuple)):
        out = []
        for item in value:
            out.extend(flatten(item))
        return out
    return [value]

def xcountif(rng, criteria):
    return sum(1 for value in flatten(rng) if value == criteria)

def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]
    criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values, criterion in zip(ranges, criteria)))

def xsumif(rng, criteria, sumrng):
    values = flatten(rng)
    sums = flatten(sumrng)
    return sum((s for value, s in zip(values, sums) if value == criteria), 0)

def xsumifs(*args):
    sumrng = flatten(args[0])
    ranges = [flatten(x) for x in args[1::2]]
    criteria = args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(values[i] == criterion for values, criterion in zip(ranges, criteria))), 0)

def xvlookup(key, table, col_index, exact=False):
    for row in table.rows:
        if row and row[0] == key:
            return row[int(col_index) - 1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")

def excel_text(value):
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)) and float(value).is_integer():
        return str(int(value))
    return str(value)

def split_concat(expr):
    parts, depth, in_string, start, i = [], 0, False, 0, 0
    while i < len(expr):
        ch = expr[i]
        if ch == '"':
            if in_string and i + 1 < len(expr) and expr[i + 1] == '"':
                i += 2
                continue
            in_string = not in_string
        elif not in_string:
            if ch == '(':
                depth += 1
            elif ch == ')':
                depth -= 1
            elif ch == '&' and depth == 0:
                parts.append(expr[start:i])
                start = i + 1
        i += 1
    parts.append(expr[start:])
    return parts

def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr = formula[1:].strip()
    parts = split_concat(expr)
    if len(parts) > 1:
        return ''.join(excel_text(eval_excel_expr(part, wb, cache, stack, current_sheet)) for part in parts)
    return eval_excel_expr(expr, wb, cache, stack, current_sheet)

def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []
    def hold(match):
        literals.append(match.group(0))
        return f'__L{len(literals) - 1}__'
    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    expr = expr.replace('_xlfn.STDEV.S', 'STDEV_S')
    pattern = r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet = match.group(1)
        first = (match.group(2) or match.group(4)).replace('$', '')
        last = match.group(3) or match.group(5)
        if last:
            return f'CELL({sheet!r},{first!r},{last.replace("$", "")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr = re.sub(pattern, ref, expr)
    expr = expr.replace('<>', '!=')
    expr = re.sub(r'(?<![<>!])=(?!=)', '==', expr)
    expr = re.sub(r'\bFALSE\b', 'False', expr)
    expr = re.sub(r'\bTRUE\b', 'True', expr)
    for i, literal in enumerate(literals):
        expr = expr.replace(f'__L{i}__', literal)
    def cell_value(sheet, address):
        sheet = sheet or current_sheet or wb.active.title
        key = (sheet, address)
        if key in cache:
            return cache[key]
        raw = wb[sheet][address].value
        if isinstance(raw, str) and raw.startswith('='):
            if key in stack:
                raise ValueError('circular formula ' + repr(key))
            value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet)
            cache[key] = value
            return value
        if isinstance(raw, (date, datetime)):
            return float(to_excel(raw))
        return raw
    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet, address)
    def stdev_s(*args):
        values = [float(v) for v in flatten(args)]
        mean = sum(values) / len(values)
        return (sum((v - mean) ** 2 for v in values) / (len(values) - 1)) ** 0.5
    env = {
        'CELL': cell,
        'IF': lambda condition, yes, no: yes if condition else no,
        'IFERROR': lambda value, fallback: value,
        'AND': lambda *args: all(flatten(args)),
        'OR': lambda *args: any(flatten(args)),
        'ROUND': xl_round,
        'SUM': lambda *args: sum((float(v) for v in flatten(args)), 0.0),
        'COUNTIF': xcountif,
        'COUNTIFS': xcountifs,
        'SUMIF': xsumif,
        'SUMIFS': xsumifs,
        'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')),
        'AVERAGE': lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
        'MIN': lambda *args: min(flatten(args)),
        'MAX': lambda *args: max(flatten(args)),
        'STDEV_S': stdev_s,
        'ABS': abs,
        'VLOOKUP': xvlookup,
        'LEN': lambda value: len(excel_text(value)),
        'CEILING': ceil_to,
        'FLOOR': floor_to,
        'SQRT': lambda value: float(value) ** 0.5,
    }
    return eval(expr, {'__builtins__': {}}, env)

def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == 'f']
    expected_keys = {(s, coord) for (s, coord) in EXPECT}
    actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys - expected_keys)[:5], sorted(expected_keys - actual_keys)[:5])
    cache, errors, max_error = {}, [], 0.0
    for sheet, coord, formula in formulas:
        got = eval_excel_formula(formula, wb, cache, current_sheet=sheet)
        expected = EXPECT[(sheet, coord)]
        if isinstance(got, str) or isinstance(expected, str):
            if got != expected:
                errors.append((sheet, coord, expected, got, formula))
            continue
        diff = abs(float(got) - float(expected))
        max_error = max(max_error, diff)
        if diff > 1e-7:
            errors.append((sheet, coord, expected, got, formula))
    assert not errors, errors[:10]
    return max_error

# ---------- attachments ----------
ATT1 = "附件01_库存目标测算任务书与口径规则.xlsx"
ATT2 = "附件02_SKU主数据与供应参数.xlsx"
ATT3 = "附件03_仓渠网络与库存快照.xlsx"
ATT4 = "附件04_近12周销量明细.xlsx"
ATT5 = "附件05_约束阈值与预算仓容规则.xlsx"
ATTACHMENT_NAMES = [ATT1, ATT2, ATT3, ATT4, ATT5]
DELIVERABLE_NAME = "棉朵BloomBaby_周度库存目标水位测算报告.xlsx"

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "测算任务书", f"{ENTITY} · 常规周度库存目标水位测算任务书", ["项目", "内容"], [
    ["测算主体", f"{COMPANY}（品牌：{ENTITY}）"],
    ["测算性质", "常规周度库存目标水位测算；非大促专项、非采购订单审批"],
    ["测算对象", "24个核心SKU×3仓×5渠道，共360个SKU-仓-渠道组合"],
    ["输入窗口", f"近12周销量：{WEEK_STARTS[0].isoformat()}至{(WEEK_STARTS[-1] + timedelta(days=6)).isoformat()}；库存快照日{REPORT_DATE.isoformat()}"],
    ["输出", DELIVERABLE_NAME],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"],
], [30, 110])
sheet_table(wb, "计算口径", f"{ENTITY} · 库存目标水位计算口径", ["口径项", "规则", "说明"], [
    ["复核周期", "每周复核1次，复核周期R=1周", "常规周度补货场景"],
    ["保护期", "保护期P=平均供应商交期L+复核周期R", "单位为周"],
    ["需求均值", "μ=近12周销量算术平均", "按SKU×仓×渠道分别计算"],
    ["需求波动", "σ=近12周销量样本标准差×需求波动系数", "样本标准差使用STDEV.S"],
    ["安全库存", "SS=z×SQRT(P×σ²+μ²×σL²)", "σL为供应商交期波动；安全库存保留2位小数"],
    ["目标水位", "Target=CEILING(μ×P+SS,1)", "目标水位为整数件"],
    ["可供库存", "当前库存+在途库存", "在途视为可用供给，不扣减"],
    ["水位缺口", "MAX(0,仓品目标水位合计-仓品可供库存)", "补货决策在SKU×仓层聚合"],
    ["数量取整", "有缺口时基础建议量=MAX(MOQ,CEILING(缺口,箱规))", "MOQ均为箱规整数倍"],
    ["精度", "金额Decimal+ROUND_HALF_UP保留2位；百分比保留6位小数", "所有勾稽差必须为0"],
], [18, 58, 70])
sheet_table(wb, "服务水平与优先级", f"{ENTITY} · 渠道服务水平与优先级规则", ["项目", "规则", "说明"], [
    ["天猫", "服务水平95.000000%，z=1.645", "平台常规服务目标"],
    ["京东", "服务水平97.000000%，z=1.880", "平台高服务目标"],
    ["抖音", "服务水平94.000000%，z=1.555", "内容渠道波动较高"],
    ["私域", "服务水平90.000000%，z=1.282", "私域可控性较高"],
    ["跨境", "服务水平98.000000%，z=2.054", "跨境补货周期长、缺货代价高"],
    ["优先级得分", "100×缺口率+30×覆盖缺口率+20×毛利率", "缺口率=缺口/目标；覆盖缺口率=max(0,(保护期-覆盖周数)/保护期)"],
    ["排序", "按优先级得分降序分配供应商产能、仓容和预算", "同分按SKU与仓库代码稳定排序"],
], [18, 58, 76])
wb.save(os.path.join(ATT, ATT1))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "SKU主数据", f"{ENTITY} · 24个核心SKU主数据与供应参数",
    ["SKU", "商品名称", "品类", "供应商代码", "供应商名称", "单位成本", "箱规", "MOQ", "单件占用库容", "毛利率", "需求波动系数", "基准周需求", "平均交期周", "交期波动周"],
    [[s["sku"], s["name"], s["cat"], s["supplier"], s["supplier_name"], float(s["cost"]), s["carton"], s["moq"], s["storage"], s["margin"], s["factor"], s["base"], s["lead"], s["lead_std"]] for s in SKUS],
    [12, 34, 12, 12, 22, 12, 10, 10, 14, 10, 14, 12, 12, 12],
    {6: NUM2, 7: INT, 8: INT, 9: '0.00', 10: PCT6, 11: '0.00', 12: '0.0', 13: '0.0', 14: '0.00'},
    ["单位成本为元/件；单件占用库容为标准库容单位；MOQ均为箱规整数倍；本表不含目标水位或补货结果。"])
sheet_table(wb, "供应商参数", f"{ENTITY} · 供应商交期参数", ["供应商代码", "供应商名称", "覆盖品类", "平均交期周", "交期波动周", "周产能上限"], [
    [sp, meta["name"], cat, meta["lead"], meta["lead_std"], SUPPLIER_CAPS[sp]]
    for sp, meta in SUPPLIERS.items()
    for cat in [[k for k, v in CAT_SUPPLIER.items() if v == sp][0]]
], [12, 24, 14, 12, 12, 14], {4: '0.0', 5: '0.00', 6: INT},
    ["周产能上限为本测算周期可接受补货件数；不是建议采购量。"])
sheet_table(wb, "口径说明", f"{ENTITY} · SKU与供应参数口径", ["字段", "说明"], [
    ["需求波动系数", "用于放大或收窄历史样本标准差，反映计划员对促销、上新和渠道迁移的结构性判断"],
    ["平均交期周", "供应商确认订单到仓库可收货的平均时长"],
    ["交期波动周", "供应商交期样本标准差，进入安全库存方差项"],
    ["毛利率", "用于补货优先级，不改变目标水位公式"],
    ["成本精度", "单位成本保留2位小数；金额=最终建议量×单位成本并用ROUND_HALF_UP保留2位"],
], [20, 110])
wb.save(os.path.join(ATT, ATT2))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "仓库参数", f"{ENTITY} · 仓库网络参数", ["仓库代码", "仓库名称", "覆盖区域", "总库容", "库容单位"], [
    ["WH01", "华东仓", "上海/江苏/浙江/安徽", WAREHOUSE_CAPS["WH01"], "标准库容单位"],
    ["WH02", "华南仓", "广东/广西/福建/海南", WAREHOUSE_CAPS["WH02"], "标准库容单位"],
    ["WH03", "西南仓", "四川/重庆/云南/贵州", WAREHOUSE_CAPS["WH03"], "标准库容单位"],
], [12, 14, 34, 14, 16], {4: INT}, ["总库容为仓库物理约束输入；不包含本期补货建议量。"])
sheet_table(wb, "渠道服务参数", f"{ENTITY} · 渠道服务水平参数", ["渠道", "服务水平", "z值", "需求特征"], [
    [ch, service, zval, "常规周度销售；跨境按高服务目标管理"] for ch, _, service, zval in CHANNEL_ROWS
], [12, 14, 10, 60], {2: PCT6, 3: '0.000'})
sheet_table(wb, "组合库存快照", f"{ENTITY} · SKU×仓×渠道库存快照",
    ["组合键", "SKU", "仓库代码", "渠道", "当前库存", "在途库存", "库存快照日", "数据批次"],
    [[c["key"], c["sku"], c["warehouse"], c["channel"], c["current"], c["inbound"], REPORT_DATE, "WMS-20261215"] for c in COMBOS],
    [28, 12, 12, 10, 12, 12, 14, 18], {5: INT, 6: INT, 7: "yyyy-mm-dd"},
    ["当前库存与在途库存为输入快照；不得把本表任何字段当作目标水位、缺口或补货建议。"])
sheet_table(wb, "口径说明", f"{ENTITY} · 仓渠库存口径", ["字段", "说明"], [
    ["当前库存", "仓库可分配实物库存，按渠道可售池分摊列示"],
    ["在途库存", "已发货未到仓但预计可在保护期内入库的数量"],
    ["组合键", "SKU|仓库|渠道；交付物直接使用该键查找，不需要在公式中拼接"],
    ["库存快照日", "2026-12-15早间WMS快照"],
], [20, 110])
wb.save(os.path.join(ATT, ATT3))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sales_rows = []
for c in COMBOS:
    for wi, units in enumerate(c["sales"], 1):
        sales_rows.append([c["key"], c["sku"], c["warehouse"], c["channel"], wi, WEEK_STARTS[wi - 1], WEEK_STARTS[wi - 1] + timedelta(days=6), units])
sheet_table(wb, "销量明细", f"{ENTITY} · 近12周SKU×仓×渠道销量明细",
    ["组合键", "SKU", "仓库代码", "渠道", "周序号", "周起", "周止", "销量件数"],
    sales_rows, [28, 12, 12, 10, 10, 14, 14, 12], {5: INT, 6: "yyyy-mm-dd", 7: "yyyy-mm-dd", 8: INT},
    ["销量为已出库且未取消订单口径；退货回补已净额化；共360组合×12周=4320行。"])
sheet_table(wb, "周次日历", f"{ENTITY} · 近12周周次日历", ["周序号", "周起", "周止", "说明"], [
    [i + 1, WEEK_STARTS[i], WEEK_STARTS[i] + timedelta(days=6), "完整自然周"] for i in range(WEEK_COUNT)
], [10, 14, 14, 30], {1: INT, 2: "yyyy-mm-dd", 3: "yyyy-mm-dd"})
sheet_table(wb, "口径说明", f"{ENTITY} · 销量数据口径", ["字段", "说明"], [
    ["销量件数", "该SKU在对应仓库供给对应渠道的净销量，单位为件"],
    ["需求均值", "12周销量算术平均，保留完整浮点精度参与计算"],
    ["需求波动", "12周销量样本标准差×SKU需求波动系数"],
    ["数据闭合", "360个组合×12周=4320条明细；无缺失周、无负销量"],
], [20, 110])
wb.save(os.path.join(ATT, ATT4))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "约束规则", f"{ENTITY} · 补货约束核验规则", ["约束", "规则", "不满足时处理"], [
    ["MOQ", "最终建议量必须为0或≥SKU MOQ", "低于MOQ的候选量不得下单"],
    ["箱规", "最终建议量必须为箱规整数倍", "可用量向下取整至箱规"],
    ["供应商周产能", "同一供应商本期最终建议量合计≤周产能上限", "按优先级先到先得，后续行调减或阻断"],
    ["仓库库容", "期初占用+本期最终建议占用≤仓库总库容", "按优先级先到先得，后续行调减或阻断"],
    ["采购预算", "本期最终采购金额合计≤周度补货预算", "按优先级先到先得，后续行调减或阻断"],
    ["状态", "基础建议量=0为无补货需求；最终=基础为通过；0<最终<基础为需调整；有基础但最终=0为阻断", "四类状态互斥且合计=72"],
], [16, 70, 58])
sheet_table(wb, "供应商产能", f"{ENTITY} · 供应商周产能输入", ["供应商代码", "供应商名称", "周产能上限", "单位", "口径"], [
    [sp, SUPPLIERS[sp]["name"], SUPPLIER_CAPS[sp], "件", "本测算周可确认补货产能"] for sp in SUPPLIERS
], [12, 24, 14, 10, 50], {3: INT})
sheet_table(wb, "仓库容量", f"{ENTITY} · 仓库总库容输入", ["仓库代码", "仓库名称", "总库容", "单位", "说明"], [
    [wh, WH_NAME[wh], WAREHOUSE_CAPS[wh], "标准库容单位", "本期补货可占用库容需先扣除期初当前+在途占用"] for wh, _, _ in WAREHOUSES
], [12, 14, 14, 16, 70], {3: INT})
sheet_table(wb, "预算与统计口径", f"{ENTITY} · 周度预算与统计闭合口径", ["项目", "数值/规则", "闭合要求"], [
    ["周度补货预算", float(BUDGET), "最终采购金额+剩余预算=预算，勾稽差0.00"],
    ["组合覆盖", "24 SKU×3仓×5渠道", "目标水位表必须恰360行"],
    ["仓品覆盖", "24 SKU×3仓", "补货复算与建议清单必须恰72行"],
    ["销量明细", "360组合×12周", "销量快照必须恰4320个销量单元格"],
    ["金额精度", "Decimal+ROUND_HALF_UP保留2位", "金额勾稽差=0.00"],
    ["状态闭合", "无补货需求/通过/需调整/阻断互斥", "状态计数合计=72"],
    ["附件边界", "附件只含输入与规则", "不列示目标水位、缺口、优先级得分或最终建议量"],
], [20, 52, 64], {2: NUM2})
wb.save(os.path.join(ATT, ATT5))
print("attachments written:", len(ATTACHMENT_NAMES))

# ---------- deliverable workbook ----------
wb = openpyxl.Workbook()
ws_overview = wb.active
ws_overview.title = "结论总览"
ws_target = wb.create_sheet("目标水位表")
ws_pair = wb.create_sheet("仓品补货复算")
ws_rec = wb.create_sheet("补货建议清单")
ws_constraint = wb.create_sheet("约束核验汇总")
ws_sku = wb.create_sheet("SKU参数快照")
ws_combo = wb.create_sheet("组合库存快照")
ws_sales = wb.create_sheet("销量12周快照")
ws_check = wb.create_sheet("统计与口径")

# SKU参数快照（静态输入）
ws = ws_sku
sku_headers = ["SKU", "商品名称", "品类", "供应商代码", "供应商名称", "单位成本", "箱规", "MOQ", "单件占用库容", "毛利率", "需求波动系数", "基准周需求", "平均交期周", "交期波动周"]
ws.cell(1, 1, f"{ENTITY} · SKU参数快照").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sku_headers))
for j, h in enumerate(sku_headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for r, s in enumerate(SKUS, 4):
    vals = [s["sku"], s["name"], s["cat"], s["supplier"], s["supplier_name"], float(s["cost"]), s["carton"], s["moq"], s["storage"], s["margin"], s["factor"], s["base"], s["lead"], s["lead_std"]]
    fmts = {6: NUM2, 7: INT, 8: INT, 9: '0.00', 10: PCT6, 11: '0.00', 12: '0.0', 13: '0.0', 14: '0.00'}
    for j, v in enumerate(vals, 1):
        put(ws, r, j, v, fmt=fmts.get(j))
autowidth(ws, [12, 34, 12, 12, 22, 12, 10, 10, 14, 10, 14, 12, 12, 12])
wrap_all(ws, 1); ws.freeze_panes = "A4"

# 组合库存快照（静态输入）
ws = ws_combo
combo_headers = ["组合键", "SKU", "仓库代码", "渠道", "当前库存", "在途库存", "库存快照日", "数据批次"]
ws.cell(1, 1, f"{ENTITY} · SKU×仓×渠道库存快照").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(combo_headers))
for j, h in enumerate(combo_headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for r, c in enumerate(COMBOS, 4):
    vals = [c["key"], c["sku"], c["warehouse"], c["channel"], c["current"], c["inbound"], REPORT_DATE, "WMS-20261215"]
    for j, v in enumerate(vals, 1):
        put(ws, r, j, v, fmt=INT if j in (5, 6) else "yyyy-mm-dd" if j == 7 else None)
autowidth(ws, [28, 12, 12, 10, 12, 12, 14, 18])
wrap_all(ws, 1); ws.freeze_panes = "A4"

# 销量12周快照（宽表，行序与目标水位表一致）
ws = ws_sales
sales_headers = ["组合键", "SKU", "仓库代码", "渠道", "数据批次"] + [f"W{i + 1}" for i in range(WEEK_COUNT)]
ws.cell(1, 1, f"{ENTITY} · 近12周销量快照（宽表）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sales_headers))
for j, h in enumerate(sales_headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for j, d in enumerate(WEEK_STARTS, 6):
    ws.cell(2, j, d).number_format = "yyyy-mm-dd"
    ws.cell(2, j).font = NF
for r, c in enumerate(COMBOS, 4):
    vals = [c["key"], c["sku"], c["warehouse"], c["channel"], "OMS-12W"] + c["sales"]
    for j, v in enumerate(vals, 1):
        put(ws, r, j, v, fmt=INT if j >= 6 else None)
autowidth(ws, [28, 12, 12, 10, 14] + [9] * WEEK_COUNT)
wrap_all(ws, 1); ws.freeze_panes = "F4"

# 约束核验汇总（参数、容量、预算与状态闭合）
ws = ws_constraint
ws.cell(1, 1, f"{ENTITY} · 补货约束核验汇总").font = TF
ws.merge_cells("A1:H1")
for j, h in enumerate(["参数", "值", "说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
global_rows = [
    ("报告基准日", REPORT_DATE, "yyyy-mm-dd", "库存快照与建议下单基准"),
    ("复核周期周", REVIEW_WEEKS, '0.0', "常规周度复核"),
    ("周度补货预算", float(BUDGET), NUM2, "元；最终采购金额不得超过"),
]
for r, (label, value, fmt, note) in enumerate(global_rows, 4):
    put(ws, r, 1, label, bold=True); put(ws, r, 2, value, fmt=fmt); put(ws, r, 3, note)
ws.cell(8, 1, "供应商产能核验").font = TF; ws.merge_cells("A8:H8")
sp_headers = ["供应商代码", "供应商名称", "周产能上限", "最终已订量", "剩余产能", "产能利用率", "平均交期周", "交期波动周"]
for j, h in enumerate(sp_headers, 1):
    put(ws, 9, j, h, bold=True, fill=HDR)
for idx, (sp, meta) in enumerate(SUPPLIERS.items()):
    row = 10 + idx
    put(ws, row, 1, sp); put(ws, row, 2, meta["name"]); put(ws, row, 3, SUPPLIER_CAPS[sp], fmt=INT)
    put(ws, row, 4, (f'=SUMIF(\'补货建议清单\'!$D$4:$D$75,"{sp}",\'补货建议清单\'!$U$4:$U$75)', USED_SUPPLIER[sp]), fmt=INT)
    put(ws, row, 5, (f"=C{row}-D{row}", SUPPLIER_CAPS[sp] - USED_SUPPLIER[sp]), fmt=INT)
    put(ws, row, 6, (f"=D{row}/MAX(C{row},1)", USED_SUPPLIER[sp] / max(SUPPLIER_CAPS[sp], 1)), fmt=PCT6)
    put(ws, row, 7, meta["lead"], fmt='0.0'); put(ws, row, 8, meta["lead_std"], fmt='0.00')
ws.cell(16, 1, "仓库库容核验").font = TF; ws.merge_cells("A16:H16")
wh_headers = ["仓库代码", "仓库名称", "总库容", "期初占用", "可用于补货", "最终新增占用", "最终占用", "最终剩余", "库容利用率"]
for j, h in enumerate(wh_headers, 1):
    put(ws, 17, j, h, bold=True, fill=HDR)
for idx, (wh, wh_name, _) in enumerate(WAREHOUSES):
    row = 18 + idx
    occ = OCCUPIED_WH_STORAGE[wh]
    add_use = USED_WH_STORAGE[wh]
    put(ws, row, 1, wh); put(ws, row, 2, wh_name); put(ws, row, 3, WAREHOUSE_CAPS[wh], fmt=INT)
    put(ws, row, 4, (f'=ROUND(SUMIF(\'仓品补货复算\'!$C$4:$C$75,"{wh}",\'仓品补货复算\'!$X$4:$X$75),2)', occ), fmt=NUM2)
    put(ws, row, 5, (f"=ROUND(C{row}-D{row},2)", xl_round(WAREHOUSE_CAPS[wh] - occ, 2)), fmt=NUM2)
    put(ws, row, 6, (f'=ROUND(SUMIF(\'补货建议清单\'!$C$4:$C$75,"{wh}",\'补货建议清单\'!$W$4:$W$75),2)', add_use), fmt=NUM2)
    put(ws, row, 7, (f"=ROUND(D{row}+F{row},2)", xl_round(occ + add_use, 2)), fmt=NUM2)
    put(ws, row, 8, (f"=ROUND(E{row}-F{row},2)", xl_round(WAREHOUSE_CAPS[wh] - occ - add_use, 2)), fmt=NUM2)
    put(ws, row, 9, (f"=G{row}/MAX(C{row},1)", (occ + add_use) / max(WAREHOUSE_CAPS[wh], 1)), fmt=PCT6)
ws.cell(22, 1, "渠道服务水平参数").font = TF; ws.merge_cells("A22:D22")
for j, h in enumerate(["渠道", "服务水平", "z值", "说明"], 1):
    put(ws, 23, j, h, bold=True, fill=HDR)
for idx, (ch, _, service, zval) in enumerate(CHANNEL_ROWS):
    row = 24 + idx
    put(ws, row, 1, ch); put(ws, row, 2, service, fmt=PCT6); put(ws, row, 3, zval, fmt='0.000'); put(ws, row, 4, "输入参数")
ws.cell(30, 1, "预算与状态闭合").font = TF; ws.merge_cells("A30:H30")
for j, h in enumerate(["项目", "数值", "说明"], 1):
    put(ws, 31, j, h, bold=True, fill=HDR)
budget_rows = [
    ("周度补货预算", ("=B6", float(BUDGET)), NUM2, "预算输入"),
    ("最终采购金额", ("=ROUND(SUM('补货建议清单'!$V$4:$V$75),2)", float(FINAL_COST)), NUM2, "最终建议量×单位成本"),
    ("剩余预算", ("=ROUND(B32-B33,2)", float(BUDGET_REMAINING)), NUM2, "预算-采购金额"),
    ("预算利用率", ("=B33/MAX(B32,1)", float(FINAL_COST / BUDGET)), PCT6, "采购金额/预算"),
]
for row, (label, fv, fmt, note) in enumerate(budget_rows, 32):
    put(ws, row, 1, label); put(ws, row, 2, fv, fmt=fmt); put(ws, row, 3, note)
for j, h in enumerate(["约束状态", "行数", "说明"], 1):
    put(ws, 38, j, h, bold=True, fill=HDR)
status_order = ["无补货需求", "通过", "需调整", "阻断"]
for idx, status in enumerate(status_order):
    row = 39 + idx
    put(ws, row, 1, status)
    put(ws, row, 2, (f'=COUNTIF(\'补货建议清单\'!$X$4:$X$75,"{status}")', STATUS_CNT[status]), fmt=INT)
    put(ws, row, 3, "互斥状态")
put(ws, 43, 1, "状态合计", bold=True)
put(ws, 43, 2, ("=SUM(B39:B42)", 72), fmt=INT, bold=True)
put(ws, 43, 3, "必须等于72个SKU×仓组合")
autowidth(ws, [18, 24, 16, 16, 16, 14, 14, 14])
wrap_all(ws, 1)

# 目标水位表：360行，公式从销量/参数/库存快照复算
ws = ws_target
th = ["组合键", "SKU", "品类", "仓库", "渠道", "供应商", "服务水平", "z值", "复核周期周", "平均交期周", "交期波动周", "需求波动系数", "平均周销量", "销量样本标准差", "调整后需求波动", "保护期周数", "保护期需求均值", "需求方差", "安全库存", "目标水位", "当前库存", "在途库存", "可供库存", "水位缺口", "覆盖周数", "水位状态"]
ws.cell(1, 1, f"{ENTITY} · SKU×仓×渠道目标水位表（360行）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(th))
for j, h in enumerate(th, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 42
for idx, c in enumerate(COMBOS):
    row = 4 + idx
    available = c["current"] + c["inbound"]
    gap = max(0, c["target"] - available)
    vals = [
        c["key"], c["sku"],
        (f'=VLOOKUP(B{row},\'SKU参数快照\'!$A$4:$N$27,3,FALSE)', SKU_MAP[c["sku"]]["cat"]),
        c["warehouse"], c["channel"],
        (f'=VLOOKUP(B{row},\'SKU参数快照\'!$A$4:$N$27,4,FALSE)', SKU_MAP[c["sku"]]["supplier"]),
        (f'=VLOOKUP(E{row},\'约束核验汇总\'!$A$24:$C$28,2,FALSE)', c["service"]),
        (f'=VLOOKUP(E{row},\'约束核验汇总\'!$A$24:$C$28,3,FALSE)', c["z"]),
        (f"='约束核验汇总'!$B$5", REVIEW_WEEKS),
        (f'=VLOOKUP(B{row},\'SKU参数快照\'!$A$4:$N$27,13,FALSE)', SKU_MAP[c["sku"]]["lead"]),
        (f'=VLOOKUP(B{row},\'SKU参数快照\'!$A$4:$N$27,14,FALSE)', SKU_MAP[c["sku"]]["lead_std"]),
        (f'=VLOOKUP(B{row},\'SKU参数快照\'!$A$4:$N$27,11,FALSE)', SKU_MAP[c["sku"]]["factor"]),
        (f"=AVERAGE('销量12周快照'!F{row}:Q{row})", c["mean"]),
        (f"=_xlfn.STDEV.S('销量12周快照'!F{row}:Q{row})", c["stdev"]),
        (f"=N{row}*L{row}", c["adj_sigma"]),
        (f"=I{row}+J{row}", c["protection"]),
        (f"=M{row}*P{row}", c["demand_mean"]),
        (f"=P{row}*O{row}*O{row}+M{row}*M{row}*K{row}*K{row}", c["variance"]),
        (f"=ROUND(H{row}*SQRT(R{row}),2)", c["safety"]),
        (f"=CEILING(Q{row}+S{row},1)", c["target"]),
        (f'=VLOOKUP(A{row},\'组合库存快照\'!$A$4:$H$363,5,FALSE)', c["current"]),
        (f'=VLOOKUP(A{row},\'组合库存快照\'!$A$4:$H$363,6,FALSE)', c["inbound"]),
        (f"=U{row}+V{row}", available),
        (f"=MAX(0,T{row}-W{row})", gap),
        (f"=W{row}/MAX(M{row},1)", available / max(c["mean"], 1)),
        (f'=IF(X{row}>0,"低于目标","达到目标")', "低于目标" if gap > 0 else "达到目标"),
    ]
    fmts = {7: PCT6, 8: '0.000', 9: '0.0', 10: '0.0', 11: '0.00', 12: '0.00', 13: NUM2, 14: NUM2, 15: NUM2, 16: '0.0', 17: NUM2, 18: NUM2, 19: NUM2, 20: INT, 21: INT, 22: INT, 23: INT, 24: INT, 25: NUM2}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
autowidth(ws, [28, 12, 12, 10, 10, 12, 12, 9, 12, 12, 12, 14, 12, 14, 14, 12, 14, 14, 12, 12, 12, 12, 12, 12, 12, 12])
wrap_all(ws, 1); ws.freeze_panes = "F4"

# 仓品补货复算：72行，按优先级降序
ws = ws_pair
ph = ["仓品键", "SKU", "仓库", "供应商代码", "品类", "目标水位合计", "平均周销量合计", "当前库存合计", "在途库存合计", "可供库存", "水位缺口", "覆盖周数", "单位成本", "箱规", "MOQ", "毛利率", "平均交期周", "保护期周数", "缺口率", "覆盖缺口率", "优先级得分", "基础建议量", "单件库容", "期初占用库容"]
ws.cell(1, 1, f"{ENTITY} · SKU×仓目标水位汇总与基础补货量复算（72行）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ph))
for j, h in enumerate(ph, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 42
for idx, p in enumerate(PAIRS_SORTED):
    row = 4 + idx
    sku_lit, wh_lit = qstr(p["sku"]), qstr(p["warehouse"])
    vals = [
        p["pair_key"], p["sku"], p["warehouse"],
        (f'=VLOOKUP(B{row},\'SKU参数快照\'!$A$4:$N$27,4,FALSE)', p["supplier"]),
        (f'=VLOOKUP(B{row},\'SKU参数快照\'!$A$4:$N$27,3,FALSE)', p["cat"]),
        (f'=SUMIFS(\'目标水位表\'!$T$4:$T$363,\'目标水位表\'!$B$4:$B$363,"{sku_lit}",\'目标水位表\'!$D$4:$D$363,"{wh_lit}")', p["target"]),
        (f'=SUMIFS(\'目标水位表\'!$M$4:$M$363,\'目标水位表\'!$B$4:$B$363,"{sku_lit}",\'目标水位表\'!$D$4:$D$363,"{wh_lit}")', p["mean"]),
        (f'=SUMIFS(\'目标水位表\'!$U$4:$U$363,\'目标水位表\'!$B$4:$B$363,"{sku_lit}",\'目标水位表\'!$D$4:$D$363,"{wh_lit}")', p["current"]),
        (f'=SUMIFS(\'目标水位表\'!$V$4:$V$363,\'目标水位表\'!$B$4:$B$363,"{sku_lit}",\'目标水位表\'!$D$4:$D$363,"{wh_lit}")', p["inbound"]),
        (f"=H{row}+I{row}", p["available"]),
        (f"=MAX(0,F{row}-J{row})", p["gap"]),
        (f"=J{row}/MAX(G{row},1)", p["coverage"]),
        (f'=VLOOKUP(B{row},\'SKU参数快照\'!$A$4:$N$27,6,FALSE)', float(p["cost"])),
        (f'=VLOOKUP(B{row},\'SKU参数快照\'!$A$4:$N$27,7,FALSE)', p["carton"]),
        (f'=VLOOKUP(B{row},\'SKU参数快照\'!$A$4:$N$27,8,FALSE)', p["moq"]),
        (f'=VLOOKUP(B{row},\'SKU参数快照\'!$A$4:$N$27,10,FALSE)', p["margin"]),
        (f'=VLOOKUP(B{row},\'SKU参数快照\'!$A$4:$N$27,13,FALSE)', p["lead"]),
        (f"=Q{row}+'约束核验汇总'!$B$5", p["protection"]),
        (f"=K{row}/MAX(F{row},1)", p["shortage_rate"]),
        (f"=MAX(0,(R{row}-L{row})/MAX(R{row},1))", p["coverage_gap_rate"]),
        (f"=ROUND(100*S{row}+30*T{row}+20*P{row},2)", p["priority_score"]),
        (f"=IF(K{row}>0,MAX(O{row},CEILING(K{row},N{row})),0)", p["base_order"]),
        (f'=VLOOKUP(B{row},\'SKU参数快照\'!$A$4:$N$27,9,FALSE)', p["storage"]),
        (f"=ROUND(J{row}*W{row},2)", p["occupancy"]),
    ]
    fmts = {6: INT, 7: NUM2, 8: INT, 9: INT, 10: INT, 11: INT, 12: NUM2, 13: NUM2, 14: INT, 15: INT, 16: PCT6, 17: '0.0', 18: '0.0', 19: PCT6, 20: PCT6, 21: SCOREFMT, 22: INT, 23: '0.00', 24: NUM2}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
autowidth(ws, [24, 12, 10, 12, 12, 14, 14, 14, 14, 12, 12, 12, 12, 10, 10, 10, 12, 12, 12, 12, 12, 12, 12, 14])
wrap_all(ws, 1); ws.freeze_panes = "F4"

# 补货建议清单：72行，按优先级迭代消耗供应商产能、仓容与预算
ws = ws_rec
rh = ["仓品键", "SKU", "仓库", "供应商代码", "优先级排名", "优先级得分", "水位缺口", "基础建议量", "单位成本", "箱规", "MOQ", "单件库容", "供应商此前已订量", "仓容此前已订量", "预算此前已用额", "供应商剩余可订量", "仓容剩余可订量", "预算剩余可订量", "约束允许上限", "取整后候选量", "最终建议量", "建议采购金额", "最终占用库容", "约束状态", "未满足缺口", "建议下单日", "预计到货日", "主要限制因素", "执行建议"]
ws.cell(1, 1, f"{ENTITY} · 受约束周度补货建议清单（72行）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(rh))
for j, h in enumerate(rh, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 46
SUP_ROW = {sp: 10 + i for i, sp in enumerate(SUPPLIERS)}
WH_ROW = {wh: 18 + i for i, (wh, _, _) in enumerate(WAREHOUSES)}
ADVICE = {
    "无补货需求": "不下单；维持周度监控",
    "通过": "按最终建议量下单并跟踪到货",
    "需调整": "按约束后数量下单，缺口列入下周期优先复核",
    "阻断": "本期不下单，升级供应链与预算协调",
}
for idx, p in enumerate(PAIRS_SORTED):
    row = 4 + idx
    sp_row = SUP_ROW[p["supplier"]]
    wh_row = WH_ROW[p["warehouse"]]
    if row == 4:
        supplier_prior_f, wh_prior_f, budget_prior_f = "=0", "=0", "=0"
    else:
        supplier_prior_f = f'=SUMIF($D$4:D{row - 1},"{qstr(p["supplier"])}",$U$4:U{row - 1})'
        wh_prior_f = f'=ROUND(SUMIF($C$4:C{row - 1},"{qstr(p["warehouse"])}",$W$4:W{row - 1}),2)'
        budget_prior_f = f'=ROUND(SUM($V$4:V{row - 1}),2)'
    vals = [
        p["pair_key"], p["sku"], p["warehouse"],
        (f"='仓品补货复算'!D{row}", p["supplier"]),
        p["rank"],
        (f"='仓品补货复算'!U{row}", p["priority_score"]),
        (f"='仓品补货复算'!K{row}", p["gap"]),
        (f"='仓品补货复算'!V{row}", p["base_order"]),
        (f"='仓品补货复算'!M{row}", float(p["cost"])),
        (f"='仓品补货复算'!N{row}", p["carton"]),
        (f"='仓品补货复算'!O{row}", p["moq"]),
        (f"='仓品补货复算'!W{row}", p["storage"]),
        (supplier_prior_f, p["supplier_prior"]),
        (wh_prior_f, p["warehouse_prior_storage"]),
        (budget_prior_f, float(p["budget_prior"])),
        (f"=MAX(0,'约束核验汇总'!$C${sp_row}-M{row})", p["supplier_remaining"]),
        (f"=FLOOR(MAX(0,'约束核验汇总'!$E${wh_row}-N{row})/L{row},J{row})", p["qty_by_wh"]),
        (f"=FLOOR(MAX(0,'约束核验汇总'!$B$6-O{row})/I{row},J{row})", p["qty_by_budget"]),
        (f"=MIN(H{row},P{row},Q{row},R{row})", p["allowed"]),
        (f"=FLOOR(MAX(0,S{row}),J{row})", p["candidate"]),
        (f"=IF(H{row}=0,0,IF(T{row}>=K{row},T{row},0))", p["final_qty"]),
        (f"=ROUND(U{row}*I{row},2)", float(p["amount"])),
        (f"=ROUND(U{row}*L{row},2)", p["final_storage"]),
        (f'=IF(H{row}=0,"无补货需求",IF(U{row}=H{row},"通过",IF(U{row}=0,"阻断","需调整")))', p["status"]),
        (f"=MAX(0,G{row}-U{row})", p["unmet"]),
        (f"=IF(U{row}>0,'约束核验汇总'!$B$4+1,\"—\")", p["order_serial"]),
        (f"=IF(U{row}>0,'约束核验汇总'!$B$4+1+ROUND('仓品补货复算'!Q{row}*7,0),\"—\")", p["arrival_serial"]),
        (f'=IF(H{row}=0,"无",IF(U{row}=H{row},"无约束",IF(P{row}<=MIN(Q{row},R{row}),"供应商产能",IF(Q{row}<=R{row},"仓库库容","采购预算"))))', p["limiting"]),
        (f'=IF(X{row}="无补货需求","{ADVICE["无补货需求"]}",IF(X{row}="通过","{ADVICE["通过"]}",IF(X{row}="需调整","{ADVICE["需调整"]}","{ADVICE["阻断"]}")))', ADVICE[p["status"]]),
    ]
    fmts = {5: INT, 6: SCOREFMT, 7: INT, 8: INT, 9: NUM2, 10: INT, 11: INT, 12: '0.00', 13: INT, 14: NUM2, 15: NUM2, 16: INT, 17: INT, 18: INT, 19: INT, 20: INT, 21: INT, 22: NUM2, 23: NUM2, 25: INT, 26: "yyyy-mm-dd", 27: "yyyy-mm-dd"}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
autowidth(ws, [24, 12, 10, 12, 10, 10, 10, 12, 10, 8, 8, 10, 14, 14, 14, 14, 14, 14, 12, 12, 12, 14, 14, 12, 12, 14, 14, 14, 48])
wrap_all(ws, 1); ws.freeze_panes = "F4"

# 统计与口径：闭合核验表
ws = ws_check
ws.cell(1, 1, f"{ENTITY} · 统计闭合与口径核验").font = TF
ws.merge_cells("A1:F1")
for j, h in enumerate(["核验项", "左侧值", "右侧值", "差异", "结果", "说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
MIN_WH_REMAINING = min(xl_round(WAREHOUSE_CAPS[w] - OCCUPIED_WH_STORAGE[w] - USED_WH_STORAGE[w], 2) for w, _, _ in WAREHOUSES)
check_rows = [
    ("目标水位组合行数", "=COUNTA('目标水位表'!A4:A363)", 360, "=COUNTA('组合库存快照'!A4:A363)", 360, INT, "24×3×5=360"),
    ("仓品复算行数", "=COUNTA('仓品补货复算'!A4:A75)", 72, "=COUNTA('补货建议清单'!A4:A75)", 72, INT, "24×3=72"),
    ("销量单元格数", "=COUNTA('销量12周快照'!F4:Q363)", 4320, "=360*12", 4320, INT, "360组合×12周"),
    ("目标水位合计", "=SUM('目标水位表'!T4:T363)", TARGET_TOTAL, "=SUM('仓品补货复算'!F4:F75)", TARGET_TOTAL, INT, "渠道明细合计=仓品汇总"),
    ("当前库存合计", "=SUM('目标水位表'!U4:U363)", CURRENT_TOTAL, "=SUM('仓品补货复算'!H4:H75)", CURRENT_TOTAL, INT, "库存明细合计=仓品汇总"),
    ("在途库存合计", "=SUM('目标水位表'!V4:V363)", INBOUND_TOTAL, "=SUM('仓品补货复算'!I4:I75)", INBOUND_TOTAL, INT, "在途明细合计=仓品汇总"),
    ("基础建议量合计", "=SUM('仓品补货复算'!V4:V75)", BASE_UNITS, "=SUM('补货建议清单'!H4:H75)", BASE_UNITS, INT, "基础建议量跨表一致"),
    ("最终建议量合计", "=SUM('补货建议清单'!U4:U75)", FINAL_UNITS, f"={FINAL_UNITS}", FINAL_UNITS, INT, "受约束后最终下单件数"),
    ("未满足缺口合计", "=SUM('补货建议清单'!Y4:Y75)", UNMET_TOTAL, f"={UNMET_TOTAL}", UNMET_TOTAL, INT, "受约束后仍未满足缺口"),
    ("状态闭合", "='约束核验汇总'!B43", 72, "=72", 72, INT, "四类状态互斥合计"),
    ("金额勾稽差", "='约束核验汇总'!B33+'约束核验汇总'!B34-'约束核验汇总'!B32", 0.0, "=0", 0.0, NUM2, "采购金额+剩余预算-预算=0"),
    ("供应商最小剩余产能", "=MIN('约束核验汇总'!E10:E14)", min(SUPPLIER_CAPS[sp] - USED_SUPPLIER[sp] for sp in SUPPLIER_CAPS), f"={min(SUPPLIER_CAPS[sp] - USED_SUPPLIER[sp] for sp in SUPPLIER_CAPS)}", min(SUPPLIER_CAPS[sp] - USED_SUPPLIER[sp] for sp in SUPPLIER_CAPS), INT, "不得为负"),
    ("仓库最小剩余库容", "=MIN('约束核验汇总'!H18:H20)", MIN_WH_REMAINING, f"={MIN_WH_REMAINING}", MIN_WH_REMAINING, NUM2, "不得为负"),
]
for r, (name, lf, lv, rf, rv, fmt, note) in enumerate(check_rows, 4):
    put(ws, r, 1, name)
    put(ws, r, 2, (lf, lv), fmt=fmt)
    put(ws, r, 3, (rf, rv), fmt=fmt)
    put(ws, r, 4, (f"=ROUND(B{r}-C{r},6)", 0), fmt=INTG)
    put(ws, r, 5, (f'=IF(ABS(D{r})<0.000001,"通过","失败")', "通过"))
    put(ws, r, 6, note)
notes = [
    "目标水位在SKU×仓×渠道层计算；补货决策在SKU×仓层聚合，避免同仓同品跨渠道重复补货。",
    "渠道层水位缺口仅用于定位低于目标的渠道池；仓品缺口以聚合可供库存计算，不要求等于渠道缺口简单相加。",
    "供应商、仓库、预算按优先级得分降序迭代消耗；最终建议量为0或满足MOQ与箱规。",
    "所有金额使用Decimal+ROUND_HALF_UP保留2位；百分比在展示层保留6位小数。",
]
for k, note in enumerate(notes, 20):
    ws.cell(k, 1, note).font = NF
    ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=6)
autowidth(ws, [24, 18, 18, 14, 10, 64])
wrap_all(ws, 1); ws.freeze_panes = "A4"

# 结论总览
ws = ws_overview
ws.cell(1, 1, f"{ENTITY} · 常规周度库存目标水位测算报告").font = TF
ws.merge_cells("A1:E1")
for j, h in enumerate(["参数", "值", "说明", "", ""], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
overview_params = [
    ("报告基准日", REPORT_DATE, "yyyy-mm-dd", "库存快照日"),
    ("复核周期周", REVIEW_WEEKS, '0.0', "常规周度库存目标水位测算"),
    ("覆盖范围", "24 SKU×3仓×5渠道", None, "360个组合；72个仓品"),
    ("周度补货预算", float(BUDGET), NUM2, "预算约束输入"),
]
for r, (label, value, fmt, note) in enumerate(overview_params, 4):
    put(ws, r, 1, label, bold=True); put(ws, r, 2, value, fmt=fmt); put(ws, r, 3, note)
for j, h in enumerate(["指标", "公式结果", "说明"], 1):
    put(ws, 10, j, h, bold=True, fill=HDR)
status_counts = {s: STATUS_CNT[s] for s in status_order}
factor_counts = {f: FACTOR_CNT[f] for f in ("供应商产能", "仓库库容", "采购预算")}
overview_rows = [
    ("目标水位组合行数", ("=COUNTA('目标水位表'!A4:A363)", 360), INT, "24×3×5"),
    ("仓品补货行数", ("=COUNTA('补货建议清单'!A4:A75)", 72), INT, "24×3"),
    ("销量单元格数", ("=COUNTA('销量12周快照'!F4:Q363)", 4320), INT, "360×12"),
    ("目标水位合计", ("=SUM('目标水位表'!T4:T363)", TARGET_TOTAL), INT, "件"),
    ("安全库存合计", ("=SUM('目标水位表'!S4:S363)", float(SAFETY_TOTAL)), NUM2, "件，保留2位"),
    ("当前库存合计", ("=SUM('目标水位表'!U4:U363)", CURRENT_TOTAL), INT, "件"),
    ("在途库存合计", ("=SUM('目标水位表'!V4:V363)", INBOUND_TOTAL), INT, "件"),
    ("仓品水位缺口合计", ("=SUM('仓品补货复算'!K4:K75)", GAP_PAIR_TOTAL), INT, "件"),
    ("基础建议量合计", ("=SUM('仓品补货复算'!V4:V75)", BASE_UNITS), INT, "MOQ/箱规取整后"),
    ("最终建议量合计", ("=SUM('补货建议清单'!U4:U75)", FINAL_UNITS), INT, "受约束后"),
    ("未满足缺口合计", ("=SUM('补货建议清单'!Y4:Y75)", UNMET_TOTAL), INT, "受约束后"),
    ("最终采购金额", ("=SUM('补货建议清单'!V4:V75)", float(FINAL_COST)), NUM2, "元"),
    ("剩余预算", ("='约束核验汇总'!B34", float(BUDGET_REMAINING)), NUM2, "元"),
    ("预算利用率", ("='约束核验汇总'!B35", float(FINAL_COST / BUDGET)), PCT6, "采购金额/预算"),
    ("无补货需求", ('=COUNTIF(\'补货建议清单\'!$X$4:$X$75,"无补货需求")', status_counts["无补货需求"]), INT, "状态计数"),
    ("通过", ('=COUNTIF(\'补货建议清单\'!$X$4:$X$75,"通过")', status_counts["通过"]), INT, "状态计数"),
    ("需调整", ('=COUNTIF(\'补货建议清单\'!$X$4:$X$75,"需调整")', status_counts["需调整"]), INT, "状态计数"),
    ("阻断", ('=COUNTIF(\'补货建议清单\'!$X$4:$X$75,"阻断")', status_counts["阻断"]), INT, "状态计数"),
    ("供应商产能受限行", ('=COUNTIF(\'补货建议清单\'!$AB$4:$AB$75,"供应商产能")', factor_counts["供应商产能"]), INT, "主要限制因素"),
    ("仓库库容受限行", ('=COUNTIF(\'补货建议清单\'!$AB$4:$AB$75,"仓库库容")', factor_counts["仓库库容"]), INT, "主要限制因素"),
    ("采购预算受限行", ('=COUNTIF(\'补货建议清单\'!$AB$4:$AB$75,"采购预算")', factor_counts["采购预算"]), INT, "主要限制因素"),
]
for r, (label, fv, fmt, note) in enumerate(overview_rows, 11):
    put(ws, r, 1, label); put(ws, r, 2, fv, fmt=fmt); put(ws, r, 3, note)
summary_note_row = 34
ws.cell(summary_note_row, 1, "结论摘要").font = TF
ws.merge_cells(start_row=summary_note_row, start_column=1, end_row=summary_note_row, end_column=5)
top_unmet = sorted([p for p in PAIRS_SORTED if p["unmet"] > 0], key=lambda x: (-x["unmet"], x["rank"]))[:5]
summary_lines = [
    f"本期360个组合目标水位合计{TARGET_TOTAL}件，仓品层缺口{GAP_PAIR_TOTAL}件；基础建议量{BASE_UNITS}件，经约束核验后最终建议量{FINAL_UNITS}件。",
    f"状态闭合：无补货需求{STATUS_CNT['无补货需求']}行、通过{STATUS_CNT['通过']}行、需调整{STATUS_CNT['需调整']}行、阻断{STATUS_CNT['阻断']}行，合计72行。",
    f"最终采购金额{FINAL_COST:.2f}元，剩余预算{BUDGET_REMAINING:.2f}元，金额勾稽差0.00元。",
    "未满足缺口最高仓品：" + "；".join(f"{x['pair_key']}缺口{x['unmet']}件" for x in top_unmet),
]
for k, line in enumerate(summary_lines, summary_note_row + 1):
    ws.cell(k, 1, line).font = NF
    ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=5)
autowidth(ws, [24, 20, 48, 4, 4])
wrap_all(ws, 1)

# ---------- save and independent formula/cache validation ----------
formula_count = len(EXPECT)
formula_semantics_max_error = validate_formula_semantics(wb)
deliv_path = os.path.join(DEL, DELIVERABLE_NAME)
save_cached(wb, deliv_path)
wv = openpyxl.load_workbook(deliv_path, data_only=True)
wf = openpyxl.load_workbook(deliv_path, data_only=False)
actual_formulas = sum(1 for s in wf for row in s for c in row if c.data_type == "f")
assert actual_formulas == formula_count, (actual_formulas, formula_count)
readback_errors = []
for (sheet, coord), exp in EXPECT.items():
    got = wv[sheet][coord].value
    if isinstance(got, datetime):
        got = float(to_excel(got.date()))
    elif isinstance(got, date):
        got = float(to_excel(got))
    ok = (got == exp) if isinstance(exp, str) else (got is not None and abs(float(got) - float(exp)) < 1e-8)
    if not ok:
        readback_errors.append((sheet, coord, exp, got))
assert not readback_errors, readback_errors[:10]
assert abs(float(wv["约束核验汇总"]["B33"].value + wv["约束核验汇总"]["B34"].value - wv["约束核验汇总"]["B32"].value)) < 1e-8
ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
cached = 0
with zipfile.ZipFile(deliv_path) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root = ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{ns}}}c"):
                if c.find(f"{{{ns}}}f") is not None:
                    assert c.find(f"{{{ns}}}v") is not None, (fn, c.attrib)
                    cached += 1
assert cached == formula_count, (cached, formula_count)
print("deliverable saved; formulas=", formula_count, "cached=", cached, "semantic_err=", formula_semantics_max_error)

# ---------- stats core, spec, task/docs, forbidden-brand scan ----------
TODAY = date.today().isoformat()
status_order = ["无补货需求", "通过", "需调整", "阻断"]
factor_order = ["供应商产能", "仓库库容", "采购预算"]
status_summary = "、".join(f"{s}{STATUS_CNT[s]}行" for s in status_order)
factor_summary = "、".join(f"{f}{FACTOR_CNT[f]}行" for f in factor_order)
category_order = ["奶粉", "纸尿裤", "湿巾", "洗护", "喂养器具"]
CATEGORY_SUMMARY = {}
for cat in category_order:
    rows = [p for p in PAIRS if p["cat"] == cat]
    CATEGORY_SUMMARY[cat] = {
        "pair_rows": len(rows),
        "target": sum(p["target"] for p in rows),
        "gap": sum(p["gap"] for p in rows),
        "base_order": sum(p["base_order"] for p in rows),
        "final_qty": sum(p["final_qty"] for p in rows),
        "unmet": sum(p["unmet"] for p in rows),
        "amount": float(sum((p["amount"] for p in rows), D("0.00"))),
    }
category_text = "；".join(
    f"{cat}目标{CATEGORY_SUMMARY[cat]['target']}件、缺口{CATEGORY_SUMMARY[cat]['gap']}件、最终建议{CATEGORY_SUMMARY[cat]['final_qty']}件"
    for cat in category_order
)
CHANNEL_SUMMARY = {
    ch: {
        "target": sum(c["target"] for c in COMBOS if c["channel"] == ch),
        "safety": float(sum((D(str(c["safety"])) for c in COMBOS if c["channel"] == ch), D("0.00"))),
        "current": sum(c["current"] for c in COMBOS if c["channel"] == ch),
        "inbound": sum(c["inbound"] for c in COMBOS if c["channel"] == ch),
    }
    for ch in CHANNELS
}
channel_text = "、".join(f"{ch}目标{CHANNEL_SUMMARY[ch]['target']}件" for ch in CHANNELS)
SUPPLIER_SUMMARY = {}
for sp, meta in SUPPLIERS.items():
    rows = [p for p in PAIRS if p["supplier"] == sp]
    used = USED_SUPPLIER[sp]
    spend = sum((p["amount"] for p in rows), D("0.00"))
    SUPPLIER_SUMMARY[sp] = {
        "name": meta["name"], "capacity": SUPPLIER_CAPS[sp], "used": used,
        "remaining": SUPPLIER_CAPS[sp] - used, "utilization": used / max(SUPPLIER_CAPS[sp], 1),
        "base_order": sum(p["base_order"] for p in rows), "amount": float(spend),
    }
supplier_text = "；".join(
    f"{sp}{SUPPLIER_SUMMARY[sp]['used']}/{SUPPLIER_SUMMARY[sp]['capacity']}件"
    for sp in SUPPLIERS
)
WAREHOUSE_SUMMARY = {}
for wh, wh_name, _ in WAREHOUSES:
    occ = OCCUPIED_WH_STORAGE[wh]
    add_use = USED_WH_STORAGE[wh]
    WAREHOUSE_SUMMARY[wh] = {
        "name": wh_name, "capacity": WAREHOUSE_CAPS[wh], "occupied": occ,
        "added": add_use, "remaining": WAREHOUSE_CAPS[wh] - occ - add_use,
        "utilization": (occ + add_use) / max(WAREHOUSE_CAPS[wh], 1),
    }
warehouse_text = "；".join(
    f"{WH_NAME[wh]}最终剩余{WAREHOUSE_SUMMARY[wh]['remaining']:.2f}库容"
    for wh, _, _ in WAREHOUSES
)
BOUNDARY_PAIR = next(p for p in PAIRS if (p["sku"], p["warehouse"]) == BOUNDARY_MOQ_PAIR)
BOUNDARY_NONE = next(p for p in PAIRS if (p["sku"], p["warehouse"]) == BOUNDARY_NONE_PAIR)
assert BOUNDARY_PAIR["gap"] == 9 and BOUNDARY_PAIR["base_order"] == BOUNDARY_PAIR["moq"]
assert BOUNDARY_NONE["available"] - BOUNDARY_NONE["target"] == 3
TOP_UNMET = sorted([p for p in PAIRS if p["unmet"] > 0], key=lambda x: (-x["unmet"], x["rank"]))[:5]
top_unmet_text = "；".join(f"{p['pair_key']}未满足{p['unmet']}件（{p['limiting']}）" for p in TOP_UNMET)
MONEY_BRIDGE_DIFF = money(FINAL_COST + BUDGET_REMAINING - BUDGET)
assert MONEY_BRIDGE_DIFF == D("0.00")

skill_desc = "智能补货工作流是“需求计划、库存与补货”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“库存位置达到补货触发条件”启动，编排原子Skill并交付“形成并执行受约束补货建议”。"
roles = "商品计划师、首席供应链官、供应链总监、供应链运营、销售与运营计划经理、需求计划师、供应计划师、库存计划师、补货专员、产销协同经理、供应链网络规划师、供应链风险经理"
ability_options = "计算库存目标水位 ||| 计算商品安全库存 ||| 识别商品补货需求 ||| 生成商品补货建议 ||| 核验补货约束条件"

prompt = f"""你是{ENTITY}库存计划师。公司需要执行常规周度库存目标水位测算，输出《{DELIVERABLE_NAME}》，供需求计划、供应计划、补货专员和产销协同团队决定本周补货行动。

现提供：附件01库存目标测算任务书与口径规则；附件02SKU主数据与供应参数（成本、箱规、MOQ、库容、毛利率、需求波动系数、供应商交期）；附件03仓渠网络与库存快照（3仓、5渠道、当前库存、在途库存）；附件04近12周销量明细（24个SKU×3仓×5渠道×12周）；附件05约束阈值与预算仓容规则（供应商周产能、仓库总库容、周度补货预算、状态判定规则）。

请完成：①按SKU×仓×渠道复算近12周需求均值、样本波动、调整后需求波动、保护期、安全库存和目标水位，输出360行目标水位表；②按SKU×仓聚合5个渠道的目标水位、当前库存和在途库存，识别水位缺口；③按缺口率、覆盖缺口率和毛利率计算优先级，并用MOQ与箱规生成基础建议量；④按优先级迭代核验供应商周产能、仓库库容和采购预算，把候选行分为无补货需求、通过、需调整、阻断四类；⑤输出最终建议量、未满足缺口、建议下单日、预计到货日、主要限制因素和执行建议；⑥完成计数、目标、库存、状态和金额勾稽，金额勾稽差必须为0.00元。

注意：本题只做常规周度库存目标水位测算与受约束补货建议，不做大促专项备货，不提交采购订单审批，不调整供应商主数据。百分比保留6位小数；金额用Decimal与ROUND_HALF_UP保留2位；安全库存公式必须同时考虑需求波动和交期波动；附件中的库存与销量是输入快照，不得直接当作目标水位或补货结果。"""

golden = f"""《{DELIVERABLE_NAME.replace('.xlsx', '')}》目标结论
（{ENTITY} · 报告基准日{REPORT_DATE.isoformat()} · 常规周度测算）

一、范围与闭合
本次覆盖24个核心SKU、3仓、5渠道，共360个SKU×仓×渠道组合和72个SKU×仓补货组合；销量快照为360×12=4320个销量单元格。目标水位表360行、仓品复算72行、补货建议72行，计数闭合差均为0。

二、目标水位与安全库存
按“保护期=供应商平均交期+1周复核周期”，并同时使用近12周需求样本波动、SKU需求波动系数和供应商交期波动计算安全库存。360行目标水位合计{TARGET_TOTAL}件，其中安全库存合计{SAFETY_TOTAL:.2f}件；分渠道目标为{channel_text}。分品类看，{category_text}。

三、补货需求识别
仓品层当前库存合计{CURRENT_TOTAL}件、在途库存合计{INBOUND_TOTAL}件，可供库存合计{CURRENT_TOTAL + INBOUND_TOTAL}件；聚合后水位缺口{GAP_PAIR_TOTAL}件。基础建议量合计{BASE_UNITS}件，基础采购金额{BASE_COST:.2f}元。{BOUNDARY_PAIR['pair_key']}缺口{BOUNDARY_PAIR['gap']}件，低于MOQ {BOUNDARY_PAIR['moq']}件，基础建议量仍按MOQ取为{BOUNDARY_PAIR['base_order']}件；{BOUNDARY_NONE['pair_key']}可供库存高于目标3件，判定无补货需求。

四、约束核验与最终建议
按优先级得分降序分配供应商产能、仓库库容和采购预算后，最终建议量{FINAL_UNITS}件，最终采购金额{FINAL_COST:.2f}元，剩余预算{BUDGET_REMAINING:.2f}元，预算+支出勾稽差0.00元；未满足缺口{UNMET_TOTAL}件。状态分布为{status_summary}，合计72行。主要限制因素为{factor_summary}。供应商用量为{supplier_text}；{warehouse_text}。

五、重点风险与行动
未满足缺口最高的仓品为{top_unmet_text}。通过行按最终建议量下单并跟踪到货；需调整行先执行约束后数量并把剩余缺口列入下周期优先复核；阻断行本期不得下单，应由供应链运营牵头协调供应商产能、仓库库位和预算释放。

六、交付与可追溯性
交付物包含结论总览、目标水位表、仓品补货复算、补货建议清单、约束核验汇总、SKU参数快照、组合库存快照、销量12周快照、统计与口径共9张工作表。所有关键结果均由附件输入经Excel公式复算，公式含OOXML缓存；计数闭合、状态闭合、供应商/仓容/预算约束和金额勾稽均可逐行审计。"""

steps = [
    "锁定口径：读取附件01，确认保护期、需求波动、服务水平z值、目标水位取整、MOQ/箱规和金额精度规则。",
    "复算需求与目标水位：按360个SKU×仓×渠道组合计算12周均值、样本标准差、调整后波动、安全库存、覆盖周数和整数目标水位。",
    "聚合仓品缺口：把5个渠道目标、当前库存和在途库存聚合到72个SKU×仓，计算可供库存、水位缺口和覆盖缺口率。",
    "生成基础建议：按缺口率、覆盖缺口率和毛利率计算优先级得分并降序排列，用MOQ与箱规把正缺口转换为基础建议量。",
    "核验三类约束：按优先级迭代消耗供应商周产能、仓库可用库容和周度预算，逐项判定通过、需调整、阻断或无补货需求。",
    "输出与勾稽：生成下单/到货日期、未满足缺口和执行建议，复核360/72/4320计数闭合、状态合计72、金额勾稽差0.00和公式缓存。",
]

rubrics = [
    ["测算范围与输入闭合正确", f"必须覆盖24个SKU、3仓、5渠道，目标水位表恰360行，仓品复算和补货建议各恰72行，销量单元格恰4320个", "范围闭合是库存测算的前提，漏组合会使仓品聚合和预算分配失真", "附件01任务书、附件03/04输入快照、交付物统计与口径", "360=24×3×5；72=24×3；4320=360×12；计数容差±0", "允许调整工作表排版顺序，但不得删减任何SKU、仓、渠道或周次", "只按SKU或只按渠道汇总、漏跨境/私域渠道、销量行数不足——范围错误"],
    ["需求统计与安全库存公式正确", "每个组合必须复算12周均值、样本标准差、需求波动系数调整后波动、保护期、需求方差和安全库存；安全库存必须同时包含需求波动与交期波动", "安全库存是目标水位核心，不看交期波动会低估奶粉等长交期品类风险", "附件01计算口径、附件02供应参数、附件04销量明细、交付物目标水位表", f"安全库存合计{SAFETY_TOTAL:.2f}件；单格公式容差±0.01；STDEV.S必须使用样本标准差", "允许等价写成方差分解形式，但不得省略σL²μ²项或把样本标准差当总体标准差", "只用平均销量×固定天数、不使用z值、不看需求波动或交期波动——安全库存错误"],
    ["SKU×仓×渠道目标水位表正确", f"目标水位必须按CEILING(保护期需求均值+安全库存,1)输出整数件，360行合计{TARGET_TOTAL}件；渠道合计为{channel_text}", "目标水位是下游补货缺口和库存覆盖的统一基准，必须保留渠道粒度", "附件01口径、附件03渠道服务参数、交付物目标水位表", f"目标总量{TARGET_TOTAL}件；目标水位整数；百分比展示6位小数", "允许增加覆盖天数或周转说明，但不得把渠道目标先加总后再重算导致口径不一致", "只给仓级目标不留360行明细、目标出现非整数、漏服务水平差异——目标水位错误"],
    ["仓品聚合与补货需求识别正确", f"必须把5渠道目标、当前库存和在途库存聚合到72个SKU×仓；当前{CURRENT_TOTAL}件、在途{INBOUND_TOTAL}件、仓品缺口{GAP_PAIR_TOTAL}件", "同一仓内渠道库存可共享，直接在渠道层下单会重复补货", "附件03库存快照、交付目标水位表、仓品补货复算", f"当前+在途={CURRENT_TOTAL + INBOUND_TOTAL}件；缺口{GAP_PAIR_TOTAL}件；计数和库存勾稽差0", "允许补充渠道层缺口作定位，但补货需求必须以SKU×仓聚合缺口为准", "把渠道水位缺口简单相加、忽略在途库存、用当前库存而非可供库存——需求识别错误"],
    ["MOQ、箱规与优先级规则执行正确", f"基础建议量合计{BASE_UNITS}件；正缺口行必须先按箱规向上取整再满足MOQ；{BOUNDARY_PAIR['pair_key']}缺口{BOUNDARY_PAIR['gap']}件仍按MOQ取{BOUNDARY_PAIR['base_order']}件；优先级=100×缺口率+30×覆盖缺口率+20×毛利率并降序", "MOQ/箱规决定采购可执行性，优先级决定受限资源分配顺序", "附件01优先级规则、附件02SKU参数、交付物仓品补货复算", "基础建议量必须为0或箱规整数倍且≥MOQ；优先级得分容差±0.01", "允许增加业务解释列，但不得改变既定优先级公式或排序", "缺口未取整、低于MOQ仍下单、按金额或主观经验排序——基础建议错误"],
    ["供应商、仓容、预算三类约束核验正确", f"按优先级迭代核验后状态必须为{status_summary}；限制因素为{factor_summary}；供应商用量{supplier_text}", "受约束补货的关键是解释哪些需求能执行、哪些需调整、哪些被阻断", "附件05约束规则、交付物补货建议清单、约束核验汇总", "状态合计72；供应商/仓库/预算均不得超限；状态分类容差±0行", "允许用颜色或筛选增强展示，但必须保留逐行三类剩余量和主要限制因素", "只做MOQ检查不看产能/仓容/预算，或约束后仍超上限——约束核验失败"],
    ["最终补货建议与未满足缺口正确", f"最终建议量{FINAL_UNITS}件、未满足缺口{UNMET_TOTAL}件；最终量为0或满足MOQ与箱规；重点未满足为{top_unmet_text}", "最终建议必须可执行，同时明确受限缺口，不能只给理想采购量", "交付物补货建议清单、约束核验汇总", "最终建议量合计容差±0件；未满足缺口容差±0件；每行最终量%箱规=0", "允许补充替代供应商或调拨建议，但不得把阻断行写成已下单", "把基础建议量直接当最终量、不计算未满足缺口、阻断行仍给到货日期——建议错误"],
    ["采购金额、日期与勾稽正确", f"最终采购金额{FINAL_COST:.2f}元、剩余预算{BUDGET_REMAINING:.2f}元，采购金额+剩余预算-预算=0.00；有量行建议下单日=2026-12-16并按交期换算到货日", "金额和日期决定采购行动是否可执行，预算勾稽是审计红线", "附件02成本、附件05预算、交付物补货建议清单/约束核验汇总", "金额容差±0.01；总勾稽差必须0.00；日期必须转换为Excel serial缓存", "允许按风险分层设置下单日，但必须说明规则并保持公式可追溯", "金额用浮点随意舍入、漏预算剩余、日期写文本或勾稽差非零——金额/日期错误"],
    ["公式、缓存与统计可追溯性正确", f"交付物必须有9张工作表，关键结果由真实Excel公式计算；公式{formula_count}个且OOXML缓存{cached}个，缓存回读误差0，语义复算误差应小于0.000001", "库存测算必须可复算审计，静态粘贴数字不能证明计算链路", "交付物全部工作表、统计与口径、tmp/stats.json", "公式缓存覆盖100.000000%；计数/状态/金额闭合差0；语义误差容差<0.000001", "允许增加图表或管理层摘要，但不得删除输入快照、逐行公式或核验表", "只交静态值、公式无缓存、汇总数与明细不一致、附件和交付物口径冲突——不可追溯"],
    ["库存风险解释与协同行动建议（加分项）", f"至少提出1条引用实算数据的行动建议，例如围绕{top_unmet_text}、供应商用量{supplier_text}或品类缺口{category_text}制定协同动作", "加分项考察把计算结果转化为供应协调、仓容释放和预算决策的能力", "交付物结论总览、补货建议清单、约束核验汇总", "建议必须引用具体仓品、数量、金额、供应商或仓库，不得为空泛表述", "允许提出其他等价动作，如释放仓容、调整供应商配额、预算追加或下周期优先复核", "只复述表格结果、无数据支撑，或建议绕过MOQ/产能/预算约束直接下单——不构成加分"],
]
assert len(rubrics) == 10 and all(len(r) == 7 for r in rubrics)

spec = {
    "tid": TID, "s2": "智能补货工作流", "s3": "计算库存目标水位", "industry": "零售电商", "meta_hit": True,
    "skill_desc": skill_desc, "roles": roles, "ability_options": ability_options, "ability_pick": [0, 1, 2, 3, 4],
    "qualification": "9年母婴零售库存计划、需求计划与供应协同经验，主导过周度SKU×仓×渠道目标水位测算、安全库存模型落地、补货优先级设计和供应商产能/仓容/预算约束分配；熟悉样本需求波动、交期波动、服务水平z值、MOQ/箱规取整、在途库存抵扣、金额勾稽和库存审计证据链；能够把360个组合的销量与库存输入转化为可执行、可复核、可解释的受约束补货建议。",
    "prompt": prompt,
    "attach_list": "附件01_库存目标测算任务书与口径规则.xlsx；附件02_SKU主数据与供应参数.xlsx；附件03_仓渠网络与库存快照.xlsx；附件04_近12周销量明细.xlsx；附件05_约束阈值与预算仓容规则.xlsx（5份）",
    "long_attach1": "本题需要5份附件，因为常规周度库存目标水位测算不是单表库存扣减。附件01固化保护期、安全库存、目标取整、优先级和精度口径；附件02提供SKU成本、箱规、MOQ、库容、毛利率、需求波动系数和供应商交期；附件03提供3仓5渠道的当前库存与在途库存快照；附件04提供360组合×12周销量明细，是需求均值与波动的唯一来源；附件05提供供应商产能、仓库总库容、预算和状态判定规则。缺任一附件，目标水位、缺口、优先级、约束分配或金额勾稽均不能唯一复算。",
    "steps": steps,
    "golden": golden,
    "deliverable": f"{DELIVERABLE_NAME}（deliverables/，9个工作表：结论总览/目标水位表/仓品补货复算/补货建议清单/约束核验汇总/SKU参数快照/组合库存快照/销量12周快照/统计与口径，真实公式含OOXML缓存）",
    "long_attach2": "交付物含9张工作表：结论总览汇总范围、目标、缺口、状态和金额；目标水位表保留360个组合的均值、波动、安全库存和目标水位；仓品补货复算保留72行聚合、缺口、优先级和基础建议量；补货建议清单逐行展示三类约束剩余量、最终建议量、未满足缺口、日期和行动；约束核验汇总闭合供应商、仓库、预算和状态；三张快照保留SKU、库存和12周销量输入；统计与口径完成计数、库存、状态和金额勾稽。压缩会丢失渠道粒度、约束证据和审计链路。",
    "rubrics": rubrics,
    "online": False, "difficulty": "high", "position": "库存计划师",
}
json.dump(spec, open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("spec.json written")

ability_text = ability_options.replace("|||", "\\|\\|\\|") + " [5/5]"
attachment_list_text = "、".join(ATTACHMENT_NAMES)
sheet_list_text = "/".join(wb.sheetnames)
task_md = f'''---
title: 计算库存目标水位 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 计算库存目标水位 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 智能补货工作流 |
| 三级Skill | 计算库存目标水位 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 常规周度库存目标水位测算。覆盖24个核心SKU（奶粉/纸尿裤/湿巾/洗护/喂养器具）×3仓（华东/华南/西南）×5渠道（天猫/京东/抖音/私域/跨境）。链路为近12周需求复算→安全库存→360行渠道目标水位→72行仓品缺口→MOQ/箱规基础建议→供应商产能/仓库库容/采购预算核验→受约束补货建议。

## 边界判例

- MOQ边界：{BOUNDARY_PAIR['pair_key']}缺口{BOUNDARY_PAIR['gap']}件，低于MOQ {BOUNDARY_PAIR['moq']}件，基础建议量取{BOUNDARY_PAIR['base_order']}件。
- 无缺口边界：{BOUNDARY_NONE['pair_key']}可供库存高于目标3件，判定无补货需求。
- 约束边界：供应商、仓容、预算按优先级迭代消耗；最终量为0或满足MOQ与箱规。
- 金额边界：最终采购金额{FINAL_COST:.2f}元+剩余预算{BUDGET_REMAINING:.2f}元=预算{BUDGET:.2f}元，勾稽差0.00元。

## meta 说明

`skill_desc`、`roles` 逐字采用权威 brief 的组一契约；`ability_options` 写剥掉 `[5/6]` 后缀后的5项原文，`ability_pick=[0,1,2,3,4]`，构建器自动合成 `[5/5]`。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 范围：360个SKU×仓×渠道组合；72个SKU×仓组合；4320个销量单元格。
- 目标：目标水位合计{TARGET_TOTAL}件；安全库存合计{SAFETY_TOTAL:.2f}件。
- 库存：当前{CURRENT_TOTAL}件、在途{INBOUND_TOTAL}件、可供{CURRENT_TOTAL + INBOUND_TOTAL}件；仓品缺口{GAP_PAIR_TOTAL}件。
- 建议：基础建议量{BASE_UNITS}件；最终建议量{FINAL_UNITS}件；未满足缺口{UNMET_TOTAL}件。
- 状态：{status_summary}；限制因素：{factor_summary}。
- 约束：{supplier_text}；{warehouse_text}。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：{attachment_list_text}
- `deliverables/`（1）：{DELIVERABLE_NAME}（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 计算库存目标水位 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 计算库存目标水位

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 智能补货工作流 |
| 三级Skill | 计算库存目标水位 |
| 场景 | 棉朵BloomBaby 常规周度库存目标水位测算：24 SKU×3仓×5渠道，12周销量、库存、在途、交期、服务水平、MOQ/箱规/仓容/预算约束 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：计算库存目标水位、计算商品安全库存、识别商品补货需求、生成商品补货建议、核验补货约束条件。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 数据窗口：{WEEK_STARTS[0].isoformat()}至{(WEEK_STARTS[-1] + timedelta(days=6)).isoformat()}；库存快照日与报告基准日为{REPORT_DATE.isoformat()}。
- 目标水位公式：CEILING(平均周销量×(平均交期+复核周期)+z×SQRT(保护期×调整后需求波动²+平均周销量²×交期波动²),1)。
- 补货决策层：渠道层保留360行目标水位；实际补货聚合到72个SKU×仓，避免同仓同品跨渠道重复下单。
- 约束顺序：先按优先级得分降序，再迭代消耗供应商周产能、仓库库容和周度预算；最终量为0或满足MOQ与箱规。
- 本题只做常规周度测算与受约束补货建议，不做大促专项备货，不提交采购订单审批。

## 与同波题目的实质区隔

本题是组一“计算库存目标水位”，核心在目标水位、缺口识别和约束后建议量的端到端复算；不是单纯生成补货建议，不是候选单约束核验专项，也不是订单审批提交。MOQ边界、无缺口边界、三类资源迭代分配和金额勾稽是本题特有判例。

## 关键数字（stats.json实算）

- 范围：{len(COMBOS)}个组合、{len(PAIRS)}个仓品、{sum(len(c['sales']) for c in COMBOS)}个销量单元格。
- 目标：{TARGET_TOTAL}件；安全库存{SAFETY_TOTAL:.2f}件；渠道目标：{channel_text}。
- 库存：当前{CURRENT_TOTAL}件、在途{INBOUND_TOTAL}件、可供{CURRENT_TOTAL + INBOUND_TOTAL}件；缺口{GAP_PAIR_TOTAL}件。
- 建议：基础{BASE_UNITS}件/{BASE_COST:.2f}元；最终{FINAL_UNITS}件/{FINAL_COST:.2f}元；剩余预算{BUDGET_REMAINING:.2f}元；未满足{UNMET_TOTAL}件。
- 状态：{status_summary}；限制因素：{factor_summary}。
- 品类：{category_text}。
- 边界：{BOUNDARY_PAIR['pair_key']}缺口{BOUNDARY_PAIR['gap']}件按MOQ取{BOUNDARY_PAIR['base_order']}件；{BOUNDARY_NONE['pair_key']}高于目标3件无补货。
- 公式：{formula_count}个；OOXML缓存{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：{attachment_list_text}
- deliverables/：{DELIVERABLE_NAME}（{len(wb.sheetnames)}表：{sheet_list_text}）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(doc_dir, exist_ok=True)
doc_path = os.path.join(doc_dir, f"{TID}.md")
open(doc_path, "w", encoding="utf-8").write(doc_md)

BANNED = ['朵' + '芽', 'Do' + 'oya', 'do' + 'oya', '乐' + '购' + '优' + '品']
def scan_forbidden():
    hits, paths = [], []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != '__pycache__']
        for fn in files:
            paths.append(os.path.join(base, fn))
    if os.path.exists(doc_path):
        paths.append(doc_path)
    for path in dict.fromkeys(paths):
        if path.endswith('.xlsx'):
            with zipfile.ZipFile(path) as z:
                text = '\n'.join(z.read(n).decode('utf-8', 'ignore') for n in z.namelist() if n.endswith('.xml'))
        else:
            text = open(path, encoding='utf-8', errors='ignore').read()
        for word in BANNED:
            if word in text:
                hits.append((os.path.relpath(path, PKG), word))
    return hits
brand_hits = scan_forbidden()
assert not brand_hits, brand_hits

pair_stats = [
    {
        "pair_key": p["pair_key"], "sku": p["sku"], "warehouse": p["warehouse"], "supplier": p["supplier"],
        "cat": p["cat"], "target": p["target"], "current": p["current"], "inbound": p["inbound"],
        "gap": p["gap"], "coverage": p["coverage"], "priority_score": p["priority_score"],
        "base_order": p["base_order"], "final_qty": p["final_qty"], "unmet": p["unmet"],
        "amount": float(p["amount"]), "status": p["status"], "limiting": p["limiting"], "rank": p["rank"],
    }
    for p in PAIRS_SORTED
]
stats = {
    "tid": TID,
    "generated_date": TODAY,
    "entity": ENTITY,
    "company": COMPANY,
    "report_date": REPORT_DATE.isoformat(),
    "sales_window": {"start": WEEK_STARTS[0].isoformat(), "end": (WEEK_STARTS[-1] + timedelta(days=6)).isoformat(), "weeks": WEEK_COUNT},
    "scope": {"skus": len(SKUS), "warehouses": len(WAREHOUSES), "channels": len(CHANNELS), "combos": len(COMBOS), "pairs": len(PAIRS), "sales_cells": sum(len(c["sales"]) for c in COMBOS)},
    "totals": {
        "target": TARGET_TOTAL, "safety_stock": float(SAFETY_TOTAL), "current": CURRENT_TOTAL, "inbound": INBOUND_TOTAL,
        "available": CURRENT_TOTAL + INBOUND_TOTAL, "pair_gap": GAP_PAIR_TOTAL,
        "base_order_units": BASE_UNITS, "base_order_cost": float(BASE_COST), "final_units": FINAL_UNITS,
        "final_cost": float(FINAL_COST), "budget": float(BUDGET), "budget_remaining": float(BUDGET_REMAINING),
        "money_bridge_diff": float(MONEY_BRIDGE_DIFF), "unmet_units": UNMET_TOTAL,
    },
    "status_counts": {s: STATUS_CNT[s] for s in status_order},
    "constraint_factor_counts": {f: FACTOR_CNT[f] for f in factor_order},
    "constraint_factor_coverage_all_three": FULL_FACTOR,
    "category_summary": CATEGORY_SUMMARY,
    "channel_summary": CHANNEL_SUMMARY,
    "supplier_summary": SUPPLIER_SUMMARY,
    "warehouse_summary": WAREHOUSE_SUMMARY,
    "boundary_cases": {
        "moq_gap_pair": {"pair_key": BOUNDARY_PAIR["pair_key"], "gap": BOUNDARY_PAIR["gap"], "moq": BOUNDARY_PAIR["moq"], "base_order": BOUNDARY_PAIR["base_order"]},
        "no_gap_pair": {"pair_key": BOUNDARY_NONE["pair_key"], "excess_available": BOUNDARY_NONE["available"] - BOUNDARY_NONE["target"], "status": BOUNDARY_NONE["status"]},
    },
    "top_unmet": [{"pair_key": p["pair_key"], "unmet": p["unmet"], "limiting": p["limiting"], "status": p["status"], "rank": p["rank"]} for p in TOP_UNMET],
    "pairs": pair_stats,
    "rules": {
        "review_weeks": REVIEW_WEEKS,
        "service_z": {ch: {"service": CH_SERVICE[ch], "z": CH_Z[ch]} for ch in CHANNELS},
        "priority_formula": "100×缺口率+30×覆盖缺口率+20×毛利率",
        "rounding": "Decimal+ROUND_HALF_UP金额2位；百分比6位；目标水位整数",
    },
    "attachments": ATTACHMENT_NAMES,
    "deliverable": DELIVERABLE_NAME,
    "deliverable_sheet_count": len(wb.sheetnames),
    "deliverable_sheets": wb.sheetnames,
    "formula_count": formula_count,
    "formula_cached_count": cached,
    "formula_readback_errors": len(readback_errors),
    "formula_semantics_max_error": formula_semantics_max_error,
    "formula_semantics_tolerance": 1e-7,
    "brand_scan_hits": brand_hits,
    "assertions": {
        "combos_eq_360": len(COMBOS) == 360,
        "pairs_eq_72": len(PAIRS) == 72,
        "sales_cells_eq_4320": sum(len(c["sales"]) for c in COMBOS) == 4320,
        "target_detail_eq_pair": sum(p["target"] for p in PAIRS) == TARGET_TOTAL,
        "current_detail_eq_pair": sum(p["current"] for p in PAIRS) == CURRENT_TOTAL,
        "inbound_detail_eq_pair": sum(p["inbound"] for p in PAIRS) == INBOUND_TOTAL,
        "status_counts_close_72": sum(STATUS_CNT.values()) == 72,
        "money_bridge_zero": MONEY_BRIDGE_DIFF == D("0.00"),
        "all_final_moq_carton": all(p["final_qty"] == 0 or (p["final_qty"] >= p["moq"] and p["final_qty"] % p["carton"] == 0) for p in PAIRS),
        "supplier_capacity_not_exceeded": all(USED_SUPPLIER[sp] <= SUPPLIER_CAPS[sp] for sp in SUPPLIER_CAPS),
        "warehouse_capacity_not_exceeded": all(OCCUPIED_WH_STORAGE[w] + USED_WH_STORAGE[w] <= WAREHOUSE_CAPS[w] + 1e-6 for w, _, _ in WAREHOUSES),
        "budget_not_exceeded": FINAL_COST <= BUDGET,
        "constraint_factor_coverage_all_three": FULL_FACTOR,
        "formula_cache_complete": cached == formula_count,
        "formula_readback_zero": len(readback_errors) == 0,
        "formula_semantics_within_tolerance": formula_semantics_max_error < 1e-7,
        "banned_token_scan_clean": not brand_hits,
    },
}
assert all(stats["assertions"].values()), [k for k, v in stats["assertions"].items() if not v]
json.dump(stats, open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
print(json.dumps({
    "stats": "tmp/stats.json",
    "combos": len(COMBOS), "pairs": len(PAIRS), "sales_cells": stats["scope"]["sales_cells"],
    "target": TARGET_TOTAL, "gap": GAP_PAIR_TOTAL, "base_units": BASE_UNITS,
    "final_units": FINAL_UNITS, "final_cost": float(FINAL_COST), "unmet": UNMET_TOTAL,
    "status": stats["status_counts"], "factors": stats["constraint_factor_counts"],
    "formulas": formula_count, "cached": cached, "readback_errors": len(readback_errors),
    "semantic_error": formula_semantics_max_error, "brand_hits": len(brand_hits),
}, ensure_ascii=False))
print("ALL DONE")
