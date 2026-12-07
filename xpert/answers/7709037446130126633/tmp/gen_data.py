#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037446130126633 跨境订单空间分布与海外仓网络优化。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037446130126633"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
WINDOW_START, WINDOW_END = "2024-11", "2025-10"
AS_OF = date(2025, 11, 1)
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

D = lambda x: Decimal(str(x))
def q2(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def q4(x): return D(x).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
def q6(x): return D(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)
def money(x): return q2(x)
def round_int(x): return int(D(x).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
def pct6(x): return f"{float(x)*100:.6f}%"
def fm(x): return f"{float(x):,.2f}"
def fm0(x): return f"{float(x):,.0f}"

# USD per original-currency unit. CNY anchor: USD/CNY=7.10.
FX = {
    "USD": D("1.000000"), "CNY": D("0.140845"), "EUR": D("1.098592"), "GBP": D("1.274648"),
    "CAD": D("0.732394"), "SGD": D("0.739437"), "MYR": D("0.214085"), "THB": D("0.028169"),
    "IDR": D("0.000063"), "PHP": D("0.017465"), "VND": D("0.000041"), "NOK": D("0.094366"),
    "CHF": D("1.126761"), "AED": D("0.271831"), "SAR": D("0.266197"), "QAR": D("0.274648"),
    "KWD": D("3.267606"), "OMR": D("2.605634"),
}
CURRENCY_ORDER = ["USD", "EUR", "GBP", "CAD", "SGD", "MYR", "THB", "IDR", "PHP", "VND", "NOK", "CHF", "AED", "SAR", "QAR", "KWD", "OMR", "CNY"]
REGION_ORDER = ["东南亚", "欧美", "中东"]
ADV_THRESHOLD = D("0.03")
BOUNDARY_BAND = D("0.001")
WAREHOUSE_MIN_ORDERS = 1200
CAPACITY_WARNING = D("0.95")

# code,name,region,customs_zone,currency,annual_orders,aov_original,current_wh_share,primary_wh,
# operational_coverage,same_customs,direct_km,wh_km,direct_days,wh_days,direct_cost_usd,wh_cost_usd,fixed_avoidance_usd
COUNTRY_ROWS = [
 ("SG","新加坡","东南亚","SG-CU","SGD",4800,"86.00","0.92","SG-01",1,1,3760,15,7,2,"14.80","7.60","0"),
 ("MY","马来西亚","东南亚","MY-CU","MYR",5200,"168.00","0.62","SG-01",1,0,3600,320,8,3,"15.60","13.80","0"),
 ("TH","泰国","东南亚","TH-CU","THB",3900,"1180.00","0.44","SG-01",1,0,2850,1250,8,4,"18.00","17.46","0"),
 ("ID","印度尼西亚","东南亚","ID-CU","IDR",3300,"680000.00","0.28","SG-01",1,0,4200,900,10,4,"19.40","17.10","0"),
 ("PH","菲律宾","东南亚","PH-CU","PHP",2200,"2450.00","0.18","SG-01",1,0,3050,1750,9,5,"17.80","16.40","0"),
 ("VN","越南","东南亚","VN-CU","VND",1450,"980000.00","0.12","SG-01",1,0,2500,1450,8,5,"20.00","19.41","10000"),
 ("US","美国","欧美","US-CU","USD",11800,"58.00","0.91","US-W01",1,1,10800,2850,12,4,"25.50","14.60","0"),
 ("CA","加拿大","欧美","CA-CU","CAD",1050,"82.00","0.18","US-E01",1,0,11250,850,13,6,"24.80","24.00","15000"),
 ("DE","德国","欧美","EU-CU","EUR",5600,"49.00","0.86","DE-01",1,1,8800,350,11,3,"22.80","12.80","0"),
 ("FR","法国","欧美","EU-CU","EUR",3400,"52.00","0.73","DE-01",1,1,9000,650,11,3,"23.40","14.10","0"),
 ("GB","英国","欧美","UK-CU","GBP",4100,"46.00","0.84","UK-01",1,1,9200,180,11,2,"22.40","12.20","0"),
 ("IT","意大利","欧美","EU-CU","EUR",1700,"44.00","0.58","DE-01",1,1,9100,950,12,4,"24.10","16.00","0"),
 ("ES","西班牙","欧美","EU-CU","EUR",1550,"42.00","0.55","DE-01",1,1,9800,1150,12,4,"24.30","16.50","0"),
 ("NL","荷兰","欧美","EU-CU","EUR",1300,"50.00","0.68","DE-01",1,1,8850,300,11,3,"23.00","13.50","0"),
 ("NO","挪威","欧美","NO-CU","NOK",720,"620.00","0.12","DE-01",0,0,8300,1050,12,5,"23.60","22.60","12000"),
 ("CH","瑞士","欧美","CH-CU","CHF",680,"68.00","0.10","DE-01",0,0,9000,450,12,4,"23.80","22.20","12000"),
 ("AE","阿联酋","中东","AE-CU","AED",3000,"210.00","0.87","AE-01",1,1,6300,40,9,2,"17.60","9.40","0"),
 ("SA","沙特阿拉伯","中东","SA-CU","SAR",2400,"190.00","0.52","AE-01",1,0,6800,1150,10,4,"18.80","17.60","0"),
 ("QA","卡塔尔","中东","QA-CU","QAR",600,"205.00","0.15","AE-01",1,0,6500,1050,10,4,"18.20","17.10","9000"),
 ("KW","科威特","中东","KW-CU","KWD",540,"18.00","0.08","AE-01",1,0,6600,1250,11,5,"19.10","20.30","8000"),
 ("OM","阿曼","中东","OM-CU","OMR",420,"24.00","0.05","AE-01",1,0,6000,950,10,4,"18.40","19.60","8000"),
]
WAREHOUSES = {
 "SG-01": dict(name="新加坡海外仓", currency="SGD", radius=3200, capacity=14000, fixed=168000, note="东南亚区域枢纽"),
 "US-W01": dict(name="美西海外仓", currency="USD", radius=4500, capacity=12000, fixed=146000, note="美国本土西向主仓"),
 "US-E01": dict(name="美东海外仓", currency="USD", radius=4200, capacity=2000, fixed=62000, note="美东补位仓，兼作加拿大试投节点"),
 "DE-01": dict(name="法兰克福海外仓", currency="EUR", radius=1800, capacity=13000, fixed=152000, note="欧盟关税区枢纽"),
 "UK-01": dict(name="伦敦海外仓", currency="GBP", radius=900, capacity=5000, fixed=76000, note="英国独立关税区仓"),
 "AE-01": dict(name="迪拜海外仓", currency="AED", radius=2200, capacity=6000, fixed=98000, note="中东区域枢纽"),
}

COUNTRIES = []
for row in COUNTRY_ROWS:
    (code,name,region,customs,currency,annual,aov,share,wh,op,same,dkm,wkm,dday,wday,dcost,wcost,fixed) = row
    COUNTRIES.append(dict(code=code,name=name,region=region,customs=customs,currency=currency,annual_orders=annual,
        aov=D(aov),current_share=D(share),warehouse=wh,operational=op,same_customs=same,direct_km=dkm,wh_km=wkm,
        direct_days=dday,wh_days=wday,direct_cost=D(dcost),wh_cost=D(wcost),fixed_avoidance=D(fixed),
        fx=FX[currency]))
COUNTRY_BY_CODE = {c["code"]: c for c in COUNTRIES}
ORDER_CURRENCY_TOTAL = len({c["currency"] for c in COUNTRIES})

# ---------- rolling-12-month order rows ----------
MONTHS = [202411, 202412, 202501, 202502, 202503, 202504, 202505, 202506, 202507, 202508, 202509, 202510]
BASE_WEIGHTS = [D("1.10"), D("1.18"), D("0.92"), D("0.82"), D("0.95"), D("0.90"), D("0.96"), D("1.00"), D("1.03"), D("1.05"), D("1.04"), D("1.12")]
ZERO_MONTH_INDEX = {"QA": {3, 5}, "KW": {3, 5, 8}, "OM": {3, 5, 8, 10}}
AOV_FACTORS = [D("0.9985"), D("0.9995"), D("1.0005"), D("1.0015")]

def distribute_integer(total, weights):
    sw = sum(weights, Decimal("0"))
    raw = [D(total) * w / sw for w in weights]
    floors = [int(x.to_integral_value(rounding="ROUND_FLOOR")) for x in raw]
    rem = total - sum(floors)
    order = sorted(range(len(weights)), key=lambda i: (raw[i] - floors[i], -i), reverse=True)
    out = list(floors)
    for i in order[:rem]:
        out[i] += 1
    assert sum(out) == total
    return out

def allocate_wh_orders(monthly_orders, share, annual_wh):
    raw = [D(o) * share for o in monthly_orders]
    base = [min(o, int(x.to_integral_value(rounding="ROUND_FLOOR"))) for o, x in zip(monthly_orders, raw)]
    rem = annual_wh - sum(base)
    out = list(base)
    while rem > 0:
        candidates = sorted(range(len(out)), key=lambda i: (raw[i] - out[i], monthly_orders[i] - out[i], -i), reverse=True)
        moved = False
        for i in candidates:
            if rem <= 0: break
            if out[i] < monthly_orders[i]:
                out[i] += 1; rem -= 1; moved = True
        if not moved:
            raise AssertionError("warehouse allocation cannot close")
    assert sum(out) == annual_wh and all(0 <= x <= o for x, o in zip(out, monthly_orders))
    return out

ORDER_ROWS = []
for ci, c in enumerate(COUNTRIES):
    weights = [D("0") if mi in ZERO_MONTH_INDEX.get(c["code"], set()) else w for mi, w in enumerate(BASE_WEIGHTS)]
    monthly = distribute_integer(c["annual_orders"], weights)
    annual_wh = round_int(D(c["annual_orders"]) * c["current_share"])
    monthly_wh = allocate_wh_orders(monthly, c["current_share"], annual_wh)
    for mi, (month, orders, wh_orders) in enumerate(zip(MONTHS, monthly, monthly_wh)):
        direct_orders = orders - wh_orders
        items_per_order = D("1.15") + D(ci % 5) * D("0.10")
        units = round_int(D(orders) * items_per_order)
        factor = AOV_FACTORS[mi % 4]
        gmv_original = q2(D(orders) * c["aov"] * factor)
        gmv_usd = q2(gmv_original * c["fx"])
        ORDER_ROWS.append(dict(month=month, code=c["code"], name=c["name"], region=c["region"], customs=c["customs"],
            currency=c["currency"], orders=orders, wh_orders=wh_orders, direct_orders=direct_orders, units=units,
            gmv_original=gmv_original, fx=c["fx"], gmv_usd=gmv_usd,
            weight=D("1.80") + D(ci % 6) * D("0.25"), active=1 if orders > 0 else 0))
assert len(ORDER_ROWS) == len(COUNTRIES) * 12

# ---------- lane cost components in mixed currencies ----------
def round_original_amount(currency, amount):
    amount = D(amount)
    if FX[currency] < D("0.001"):
        return amount.quantize(Decimal("1"), rounding=ROUND_HALF_UP)
    return amount.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

def component(lane, code, mode, name, original, currency, usd):
    original = D(original); usd = q4(usd)
    calc = q4(original * FX[currency])
    assert calc == usd, (lane, name, original, currency, calc, usd)
    return dict(lane=lane, code=code, mode=mode, component=name, original=original, currency=currency,
                fx=FX[currency], usd=usd)

LANE_COMPONENTS = []
for c in COUNTRIES:
    code = c["code"]
    # Direct line: CNY export handling + USD clearance + destination-currency last mile + USD residual trunk.
    pickup_cny = q2(c["direct_cost"] * D("7.10") * D("0.10"))
    pickup_usd = q4(pickup_cny * FX["CNY"])
    clearance_direct = q4(D("1.05") + D(c["direct_km"]) / D("10000") * D("0.55"))
    direct_tail_orig = round_original_amount(c["currency"], c["direct_cost"] * D("0.21") / c["fx"])
    direct_tail_usd = q4(direct_tail_orig * c["fx"])
    trunk_direct = q4(c["direct_cost"] - pickup_usd - clearance_direct - direct_tail_usd)
    assert trunk_direct > 0, (code, trunk_direct)
    lane = f"D-{code}"
    LANE_COMPONENTS += [
        component(lane, code, "跨境直发", "国内揽收出口", pickup_cny, "CNY", pickup_usd),
        component(lane, code, "跨境直发", "国际干线运输", trunk_direct, "USD", trunk_direct),
        component(lane, code, "跨境直发", "目的国进口清关", clearance_direct, "USD", clearance_direct),
        component(lane, code, "跨境直发", "目的国尾程派送", direct_tail_orig, c["currency"], direct_tail_usd),
    ]
    assert sum((x["usd"] for x in LANE_COMPONENTS[-4:]), Decimal("0")) == q4(c["direct_cost"])
    # Warehouse line: inbound amortization residual + warehouse-currency handling + transfer customs + local last mile.
    wh = WAREHOUSES[c["warehouse"]]
    handling_orig = round_original_amount(wh["currency"], c["wh_cost"] * D("0.20") / FX[wh["currency"]])
    handling_usd = q4(handling_orig * FX[wh["currency"]])
    transfer_clearance = q4(D("0.35") if c["same_customs"] else (D("1.25") if c["operational"] else D("1.45")))
    wh_tail_orig = round_original_amount(c["currency"], c["wh_cost"] * D("0.30") / c["fx"])
    wh_tail_usd = q4(wh_tail_orig * c["fx"])
    inbound_residual = q4(c["wh_cost"] - handling_usd - transfer_clearance - wh_tail_usd)
    assert inbound_residual > 0, (code, inbound_residual)
    lane = f"W-{code}"
    LANE_COMPONENTS += [
        component(lane, code, "海外仓发", "头程补货摊销", inbound_residual, "USD", inbound_residual),
        component(lane, code, "海外仓发", "仓内存储拣配", handling_orig, wh["currency"], handling_usd),
        component(lane, code, "海外仓发", "转仓进口清关", transfer_clearance, "USD", transfer_clearance),
        component(lane, code, "海外仓发", "本地尾程派送", wh_tail_orig, c["currency"], wh_tail_usd),
    ]
    assert sum((x["usd"] for x in LANE_COMPONENTS[-4:]), Decimal("0")) == q4(c["wh_cost"])
assert len(LANE_COMPONENTS) == len(COUNTRIES) * 8

# ---------- derived country, region, mode and warehouse statistics ----------
def grade_of(orders, active_months):
    if orders >= 3000 and active_months >= 11: return "A核心"
    if orders >= 1200 and active_months >= 10: return "B成长"
    if orders >= 600 and active_months >= 10: return "C培育"
    return "D长尾"

CSTATS = {}
for c in COUNTRIES:
    rows = [r for r in ORDER_ROWS if r["code"] == c["code"]]
    orders = sum(r["orders"] for r in rows)
    wh_orders = sum(r["wh_orders"] for r in rows)
    direct_orders = sum(r["direct_orders"] for r in rows)
    units = sum(r["units"] for r in rows)
    active_months = sum(r["active"] for r in rows)
    gmv_original = sum((r["gmv_original"] for r in rows), Decimal("0"))
    gmv_usd = sum((r["gmv_usd"] for r in rows), Decimal("0"))
    assert orders == c["annual_orders"] and orders == wh_orders + direct_orders
    advantage = (c["direct_cost"] - c["wh_cost"]) / c["direct_cost"]
    boundary = abs(advantage - ADV_THRESHOLD) <= BOUNDARY_BAND
    cost_pass = advantage >= ADV_THRESHOLD
    volume_ok = orders >= WAREHOUSE_MIN_ORDERS
    statistical_long_tail = orders < 600 or active_months < 10
    recommended = bool(c["operational"] and volume_ok and cost_pass)
    if not recommended:
        target_share = Decimal("0")
    elif c["same_customs"]:
        target_share = Decimal("0.95")
    elif boundary:
        target_share = Decimal("0.50")
    else:
        target_share = Decimal("0.70")
    target_wh = round_int(D(orders) * target_share)
    target_direct = orders - target_wh
    expansion = max(target_wh - wh_orders, 0)
    contraction = max(wh_orders - target_wh, 0)
    actual_cost = money(D(wh_orders) * c["wh_cost"] + D(direct_orders) * c["direct_cost"])
    baseline_cost = money(D(orders) * c["direct_cost"])
    optimized_cost = money(D(target_wh) * c["wh_cost"] + D(target_direct) * c["direct_cost"])
    variable_delta = money(actual_cost - optimized_cost)
    fixed_avoidance = money(c["fixed_avoidance"]) if contraction > 0 else Decimal("0.00")
    net_benefit = money(variable_delta + fixed_avoidance)
    actual_dist_work = wh_orders * c["wh_km"] + direct_orders * c["direct_km"]
    baseline_dist_work = orders * c["direct_km"]
    target_dist_work = target_wh * c["wh_km"] + target_direct * c["direct_km"]
    grade = grade_of(orders, active_months)
    if not c["operational"]:
        coverage_type = "关税区合规评估"
    elif contraction > 0:
        coverage_type = "长尾直发归并" if orders < 600 else "低量/成本不适配退仓"
    elif expansion > 0:
        coverage_type = "压线小步扩仓" if boundary else "扩大仓发"
    elif recommended:
        coverage_type = "维持现有结构"
    else:
        coverage_type = "保持跨境直发"
    CSTATS[c["code"]] = dict(c, orders=orders, wh_orders=wh_orders, direct_orders=direct_orders, units=units,
        active_months=active_months,gmv_original=gmv_original,gmv_usd=gmv_usd,order_share=D(orders) / D(sum(x["annual_orders"] for x in COUNTRIES)),
        wh_share=D(wh_orders) / D(orders),advantage=advantage,boundary=boundary,cost_pass=cost_pass,volume_ok=volume_ok,
        statistical_long_tail=statistical_long_tail,recommended=recommended,target_share=target_share,target_wh=target_wh,target_direct=target_direct,
        expansion=expansion,contraction=contraction,actual_cost=actual_cost,baseline_cost=baseline_cost,optimized_cost=optimized_cost,
        variable_delta=variable_delta,fixed_avoidance=fixed_avoidance,net_benefit=net_benefit,
        actual_dist_work=actual_dist_work,baseline_dist_work=baseline_dist_work,target_dist_work=target_dist_work,
        grade=grade,coverage_type=coverage_type)

SORTED_CODES = [c["code"] for c in sorted(COUNTRIES, key=lambda x: (-x["annual_orders"], x["code"]))]
S = {code: CSTATS[code] for code in SORTED_CODES}
TOTAL_ORDERS = sum(x["orders"] for x in CSTATS.values())
TOTAL_UNITS = sum(x["units"] for x in CSTATS.values())
TOTAL_GMV_USD = money(sum((x["gmv_usd"] for x in CSTATS.values()), Decimal("0")))
TOTAL_GMV_CNY = money(TOTAL_GMV_USD * D("7.10"))
TOTAL_CUR_WH = sum(x["wh_orders"] for x in CSTATS.values())
TOTAL_CUR_DIRECT = sum(x["direct_orders"] for x in CSTATS.values())
TOTAL_TARGET_WH = sum(x["target_wh"] for x in CSTATS.values())
TOTAL_TARGET_DIRECT = TOTAL_ORDERS - TOTAL_TARGET_WH
ACTUAL_COST = money(sum((x["actual_cost"] for x in CSTATS.values()), Decimal("0")))
BASELINE_COST = money(sum((x["baseline_cost"] for x in CSTATS.values()), Decimal("0")))
OPTIMIZED_COST = money(sum((x["optimized_cost"] for x in CSTATS.values()), Decimal("0")))
VARIABLE_NET = money(ACTUAL_COST - OPTIMIZED_COST)
FIXED_AVOIDANCE_TOTAL = money(sum((x["fixed_avoidance"] for x in CSTATS.values()), Decimal("0")))
ECONOMIC_NET = money(VARIABLE_NET + FIXED_AVOIDANCE_TOTAL)
EXPANSION_ORDERS = sum(x["expansion"] for x in CSTATS.values())
CONTRACTION_ORDERS = sum(x["contraction"] for x in CSTATS.values())
EXPANSION_VARIABLE_SAVINGS = money(sum((x["variable_delta"] for x in CSTATS.values() if x["expansion"] > 0 and x["variable_delta"] > 0), Decimal("0")))
CONTRACTION_VARIABLE_DELTA = money(sum((x["variable_delta"] for x in CSTATS.values() if x["contraction"] > 0), Decimal("0")))
ACTUAL_DIST_WORK = sum(x["actual_dist_work"] for x in CSTATS.values())
BASELINE_DIST_WORK = sum(x["baseline_dist_work"] for x in CSTATS.values())
TARGET_DIST_WORK = sum(x["target_dist_work"] for x in CSTATS.values())
AVG_COST_ACTUAL = ACTUAL_COST / D(TOTAL_ORDERS)
AVG_COST_BASELINE = BASELINE_COST / D(TOTAL_ORDERS)
AVG_COST_OPTIMIZED = OPTIMIZED_COST / D(TOTAL_ORDERS)
AVG_KM_ACTUAL = D(ACTUAL_DIST_WORK) / D(TOTAL_ORDERS)
AVG_KM_BASELINE = D(BASELINE_DIST_WORK) / D(TOTAL_ORDERS)
AVG_KM_TARGET = D(TARGET_DIST_WORK) / D(TOTAL_ORDERS)
HHI = sum((x["order_share"] * x["order_share"] for x in CSTATS.values()), Decimal("0"))
CR1 = sum((CSTATS[c]["orders"] for c in SORTED_CODES[:1]), 0) / D(TOTAL_ORDERS)
CR3 = sum((CSTATS[c]["orders"] for c in SORTED_CODES[:3]), 0) / D(TOTAL_ORDERS)
CR5 = sum((CSTATS[c]["orders"] for c in SORTED_CODES[:5]), 0) / D(TOTAL_ORDERS)
GRADE_CNT = Counter(x["grade"] for x in CSTATS.values())
TYPE_CNT = Counter(x["coverage_type"] for x in CSTATS.values())
REGION_STATS = {}
for region in REGION_ORDER:
    xs = [x for x in CSTATS.values() if x["region"] == region]
    REGION_STATS[region] = dict(orders=sum(x["orders"] for x in xs),gmv_usd=money(sum((x["gmv_usd"] for x in xs), Decimal("0"))),
        actual_cost=money(sum((x["actual_cost"] for x in xs), Decimal("0"))),baseline_cost=money(sum((x["baseline_cost"] for x in xs), Decimal("0"))),
        dist_work=sum(x["actual_dist_work"] for x in xs),countries=len(xs))
    REGION_STATS[region]["share"] = D(REGION_STATS[region]["orders"]) / D(TOTAL_ORDERS)
    REGION_STATS[region]["saving"] = money(REGION_STATS[region]["baseline_cost"] - REGION_STATS[region]["actual_cost"])
    REGION_STATS[region]["avg_cost"] = REGION_STATS[region]["actual_cost"] / D(REGION_STATS[region]["orders"])
    REGION_STATS[region]["avg_km"] = D(REGION_STATS[region]["dist_work"]) / D(REGION_STATS[region]["orders"])
MODE_STATS = {
    "海外仓发": dict(orders=TOTAL_CUR_WH,cost=money(sum((D(x["wh_orders"]) * x["wh_cost"] for x in CSTATS.values()), Decimal("0"))),dist=sum(x["wh_orders"] * x["wh_km"] for x in CSTATS.values())),
    "跨境直发": dict(orders=TOTAL_CUR_DIRECT,cost=money(sum((D(x["direct_orders"]) * x["direct_cost"] for x in CSTATS.values()), Decimal("0"))),dist=sum(x["direct_orders"] * x["direct_km"] for x in CSTATS.values())),
}
for v in MODE_STATS.values():
    v["avg_cost"] = v["cost"] / D(v["orders"])
    v["avg_km"] = D(v["dist"]) / D(v["orders"])
WAREHOUSE_STATS = {}
for wid, wh in WAREHOUSES.items():
    xs = [x for x in CSTATS.values() if x["warehouse"] == wid]
    cur = sum(x["wh_orders"] for x in xs)
    target = sum(x["target_wh"] for x in xs)
    WAREHOUSE_STATS[wid] = dict(current=cur,target=target,capacity=wh["capacity"],current_util=D(cur)/D(wh["capacity"]),target_util=D(target)/D(wh["capacity"]),
        status="扩容预警" if D(target)/D(wh["capacity"]) >= CAPACITY_WARNING else "关注" if D(target)/D(wh["capacity"]) >= D("0.85") else "充足")
CAPACITY_WARNING_COUNT = sum(1 for x in WAREHOUSE_STATS.values() if x["status"] == "扩容预警")

# Structural closure; no result is hard-coded.
assert sum(x["orders"] for x in CSTATS.values()) == TOTAL_ORDERS
assert TOTAL_CUR_WH + TOTAL_CUR_DIRECT == TOTAL_ORDERS
assert TOTAL_TARGET_WH + TOTAL_TARGET_DIRECT == TOTAL_ORDERS
assert sum(GRADE_CNT.values()) == len(COUNTRIES)
assert all(x["orders"] == x["wh_orders"] + x["direct_orders"] for x in CSTATS.values())
assert all(x["orders"] == x["target_wh"] + x["target_direct"] for x in CSTATS.values())
assert money(ACTUAL_COST) == money(sum((x["actual_cost"] for x in CSTATS.values()), Decimal("0")))
assert money(MODE_STATS["海外仓发"]["cost"] + MODE_STATS["跨境直发"]["cost"]) == ACTUAL_COST
assert MODE_STATS["海外仓发"]["dist"] + MODE_STATS["跨境直发"]["dist"] == ACTUAL_DIST_WORK

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, NUM4, PCT6, INT = '0.00', '0.0000', '0.000000%', '#,##0'

def put(ws,row,col,val,fmt=None,bold=False,fill=None):
    c = ws.cell(row,col)
    if isinstance(val,tuple) and isinstance(val[0],str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title,f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = float(val) if isinstance(val, Decimal) else val
    if fmt: c.number_format = fmt
    if bold: c.font = HF if fill else Font(bold=True)
    if fill: c.fill = fill
    c.alignment = Alignment(wrap_text=True,vertical="center",horizontal="right" if fmt else "left")
    return c

def sheet_table(wb,name,title,headers,rows,widths=None,fmts=None,notes=None):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1,1,title).font = TF
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
    for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
    ws.row_dimensions[3].height = 32
    for i,row in enumerate(rows,4):
        for j,v in enumerate(row,1): put(ws,i,j,v,fmt=(fmts or {}).get(j))
    if widths: autowidth(ws,widths)
    if notes:
        for k,n in enumerate(notes,5+len(rows)):
            ws.cell(k,1,n).font = NF
            ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=len(headers))
    wrap_all(ws,1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb,path):
    wb.save(path)
    if not CACHE: return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("",ns)
    with zipfile.ZipFile(path) as z:
        files = {n:z.read(n) for n in z.namelist()}
    wr = ET.fromstring(files["xl/workbook.xml"])
    rel = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets = {}
    for e in rel:
        raw = e.attrib["Target"].lstrip("/")
        targets[e.attrib["Id"]] = raw if raw.startswith("xl/") else "xl/"+raw
    sm = {e.attrib["name"]:targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile = {}
    for (s,coord),v in CACHE.items(): byfile.setdefault(sm[s],{})[coord] = v
    for fn,vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals: continue
            v = vals[c.attrib["r"]]
            if isinstance(v,str): c.attrib["t"] = "str"
            else: c.attrib.pop("t",None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None: ve = ET.SubElement(c,f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v,str) else repr(float(v))
        files[fn] = ET.tostring(root,encoding="utf-8",xml_declaration=True)
    with zipfile.ZipFile(path,"w",zipfile.ZIP_DEFLATED) as z:
        for n,v in files.items(): z.writestr(n,v)
    CACHE.clear()

# ---------- independent formula semantics validator ----------
class XRange:
    def __init__(self,rows): self.rows=rows; self.flat=[v for row in rows for v in row]
def flatten(value):
    if isinstance(value,XRange): return list(value.flat)
    if isinstance(value,(list,tuple)):
        out=[]
        for item in value: out.extend(flatten(item))
        return out
    return [value]
def xl_round(value,ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum,rounding=ROUND_HALF_UP))
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if value == criteria)
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if value == criteria),0)
def xsumifs(*args):
    sumrng=flatten(args[0]); ranges=[flatten(x) for x in args[1::2]]; criteria=args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(values[i] == criterion for values,criterion in zip(ranges,criteria))),0)
def xvlookup(key,table,col_index,exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index)-1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def excel_text(value):
    if value is None: return ""
    if isinstance(value,bool): return "TRUE" if value else "FALSE"
    if isinstance(value,(int,float)) and float(value).is_integer(): return str(int(value))
    return str(value)
def split_concat(expr):
    parts=[]; depth=0; in_string=False; start=0; i=0
    while i < len(expr):
        ch=expr[i]
        if ch == '"':
            if in_string and i+1 < len(expr) and expr[i+1] == '"': i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(': depth += 1
            elif ch == ')': depth -= 1
            elif ch == '&' and depth == 0: parts.append(expr[start:i]); start=i+1
        i += 1
    parts.append(expr[start:])
    return parts
def eval_excel_formula(formula,wb,cache,stack=(),current_sheet=None):
    expr=formula[1:].strip(); parts=split_concat(expr)
    if len(parts)>1: return ''.join(excel_text(eval_excel_expr(part,wb,cache,stack,current_sheet)) for part in parts)
    return eval_excel_expr(expr,wb,cache,stack,current_sheet)
def eval_excel_expr(expr,wb,cache,stack=(),current_sheet=None):
    literals=[]
    def hold(match): literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr=re.sub(r'"(?:[^"]|"")*"',hold,expr)
    pattern=r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet=match.group(1); first=(match.group(2) or match.group(4)).replace('$',''); last=match.group(3) or match.group(5)
        if last: return f'CELL({sheet!r},{first!r},{last.replace("$","")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr=re.sub(pattern,ref,expr)
    expr=expr.replace('<>','!=')
    expr=re.sub(r'(?<![<>!])=(?!=)','==',expr)
    expr=re.sub(r'\bFALSE\b','False',expr); expr=re.sub(r'\bTRUE\b','True',expr)
    for i,literal in enumerate(literals): expr=expr.replace(f'__L{i}__',literal)
    def cell_value(sheet,address):
        sheet=sheet or current_sheet or wb.active.title; key=(sheet,address)
        if key in cache: return cache[key]
        raw=wb[sheet][address].value
        if isinstance(raw,str) and raw.startswith('='):
            if key in stack: raise ValueError('circular formula '+repr(key))
            value=eval_excel_formula(raw,wb,cache,stack+(key,),sheet); cache[key]=value; return value
        if isinstance(raw,(date,datetime)):
            epoch = date(1899,12,30); dd = raw.date() if isinstance(raw,datetime) else raw
            return float((dd-epoch).days)
        return raw
    def cell(sheet,address,end=None):
        sheet=sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet,c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet,address)
    env={'CELL':cell,'IF':lambda condition,yes,no: yes if condition else no,'IFERROR':lambda value,fallback:value,
         'AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'ROUND':xl_round,
         'SUM':lambda *args: sum((float(v) for v in flatten(args)),0.0),'COUNTIF':xcountif,'COUNTIFS':xcountifs,
         'SUMIF':xsumif,'SUMIFS':xsumifs,'COUNTA':lambda *args: sum(1 for v in flatten(args) if v not in (None,'')),
         'AVERAGE':lambda *args: sum(float(v) for v in flatten(args))/len(flatten(args)),
         'MIN':lambda *args: min(flatten(args)),'MAX':lambda *args: max(flatten(args)),
         'ABS':abs,'VLOOKUP':xvlookup,'LEN':lambda value: len(excel_text(value))}
    return eval(expr,{'__builtins__':{}},env)
def validate_formula_semantics(wb):
    formulas=[(ws.title,c.coordinate,c.value) for ws in wb for row in ws for c in row if c.data_type=='f']
    expected_keys={(s,coord) for (s,coord) in EXPECT}; actual_keys={(s,coord) for s,coord,_ in formulas}
    assert actual_keys == expected_keys,(sorted(actual_keys-expected_keys)[:5],sorted(expected_keys-actual_keys)[:5])
    cache={}; errors=[]; max_error=0.0
    for sheet,coord,formula in formulas:
        got=eval_excel_formula(formula,wb,cache,current_sheet=sheet); expected=EXPECT[(sheet,coord)]
        if isinstance(got,str) or isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-7: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error

# ---------- attachments ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"分析任务书",f"{ENTITY} · 跨境订单空间分布分析任务书",["项目","内容"],[
 ["分析主体",f"{COMPANY}（品牌：{ENTITY}）"],["分析窗口",f"{WINDOW_START}至{WINDOW_END}，滚动12个月"],["基准日",AS_OF.isoformat()],
 ["业务范围","东南亚、欧美、中东跨境订单；不含国内全渠道订单"],["履约视角","海外仓发与跨境直发双模式；仓发再区分同关税区本地仓发与跨关税区区域仓发"],
 ["主报告币种","USD；原币金额按附件04固定汇率折算，CNY仅作管理口径对照"],["交付物","跨境订单空间分布与海外仓网络优化报告.xlsx"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112])
sheet_table(wb,"指标口径",f"{ENTITY} · 指标与公式口径",["指标","权威口径","审计要求"],[
 ["订单空间分布","按目的国、区域、关税区、币种、月度和履约模式还原；取消与补发订单不纳入","国家计数、订单量、件数、GMV与原币/USD换算必须闭合"],
 ["活跃月数","滚动12个月内月订单量大于0的月份数；月份行保留但订单为0不计活跃","用于区域分级和长尾判定"],
 ["订单集中度","CR1/CR3/CR5=订单量最高1/3/5国订单量÷总订单量；HHI=Σ国家订单份额²","百分比保留6位小数"],
 ["仓发占比","海外仓发订单量÷总订单量；直发占比=1-仓发占比","仓发+直发=总订单，差异为0"],
 ["成本优势率","(跨境直发成本USD/单-海外仓发成本USD/单)÷跨境直发成本USD/单","达到3.000000%为经济门槛；2.900000%~3.100000%为压线复核带"],
 ["加权距离","Σ(订单量×对应模式线路距离)÷订单量","仓发与直发分开加权，再合并计算"],
 ["目标仓发份额","推荐仓发且同关税区为95%；跨关税区为70%；压线复核国家先按50%试投；不推荐仓发为0%","目标份额是运营上限，不等同立即100%切换"],
 ["容量预警","目标仓发订单量÷仓年capacity≥95%为扩容预警，85%~94.999999%为关注","容量口径为有效履约订单/年"],
],[22,82,58])
sheet_table(wb,"分级与判定规则",f"{ENTITY} · 国家分级、长尾与仓发适用规则",["规则","阈值","判定"],[
 ["A核心","年订单量≥3000且活跃月数≥11","核心市场"],["B成长","1200≤年订单量<3000且活跃月数≥10","成长市场"],
 ["C培育","600≤年订单量<1200且活跃月数≥10","培育市场"],["D长尾","年订单量<600或活跃月数<10","长尾市场"],
 ["统计长尾边界","年订单量恰为600不属于“少于600”；活跃月数恰为10不属于“少于10”","阈值不含本数，须逐项复核"],
 ["仓发单量门槛","年订单量≥1200才允许进入海外仓发经济评估","低于门槛即使变量成本有优势也不得直接扩仓"],
 ["仓发经济门槛","成本优势率≥3.000000%且海外仓可操作覆盖=1","压线复核带内必须保留敏感性说明"],
 ["关税区归类","UK-CU、NO-CU、CH-CU、CA-CU不得因地理区域被并入EU-CU或US-CU","跨关税区仓发必须计入转仓进口清关成本"],
],[22,74,64])
wb.save(os.path.join(ATT,"附件01_跨境订单空间分布口径与规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
order_headers=["月份","国家代码","国家","区域","关税区","币种","订单量","仓发订单","直发订单","件数","GMV原币","USD汇率","GMVUSD","换算校验差","平均重量kg","活跃标记","订单模式勾稽差"]
order_rows=[]
for r in ORDER_ROWS:
    order_rows.append([r["month"],r["code"],r["name"],r["region"],r["customs"],r["currency"],r["orders"],r["wh_orders"],r["direct_orders"],r["units"],r["gmv_original"],r["fx"],r["gmv_usd"],0,r["weight"],r["active"],0])
sheet_table(wb,"订单月度明细",f"{ENTITY} · 滚动12个月跨境订单国家月度明细",order_headers,order_rows,
 [10,10,14,12,12,9,10,10,10,10,16,12,14,12,12,10,14],{1:INT,7:INT,8:INT,9:INT,10:INT,11:NUM2,12:'0.000000',13:NUM2,14:NUM4,15:NUM2,16:INT,17:INT},
 ["本表为目的国月度聚合底表；GMVUSD按行级ROUND(原币×汇率,2)入账，换算校验差逐行应为0。"])
country_rows=[[c["code"],c["name"],c["region"],c["customs"],c["currency"],c["warehouse"],c["operational"],c["same_customs"],c["direct_km"],c["wh_km"],c["direct_days"],c["wh_days"]] for c in COUNTRIES]
sheet_table(wb,"国家主数据",f"{ENTITY} · 目的国、关税区与履约线路主数据",["国家代码","国家","区域","关税区","币种","首选海外仓","可操作覆盖","同关税区仓发","直发距离km","仓发距离km","直发时效天","仓发时效天"],country_rows,
 [10,14,12,12,9,14,12,14,12,12,12,12],{7:INT,8:INT,9:INT,10:INT,11:INT,12:INT},
 ["可操作覆盖=1仅表示现有仓网服务矩阵允许履约，不代表同关税区本地履约；关税区以本表为准。"])
sheet_table(wb,"字段字典",f"{ENTITY} · 订单底表字段字典",["字段","含义","权威口径"],[
 ["订单量","已支付且未取消的跨境零售订单","按目的国入账月归集"],["仓发订单","从海外仓库存出库履约的订单","含同关税区本地仓发与跨关税区区域仓发"],["直发订单","从中国跨境直发给终端消费者的订单","不含国内仓调拨"],
 ["GMV原币","目的国站点消费者支付原币金额","不扣平台佣金"],["GMVUSD","行级原币×固定汇率后保留2位","多币种管理口径"],["活跃标记","订单量>0为1，否则为0","用于活跃月数求和"]],[22,58,62])
wb.save(os.path.join(ATT,"附件02_跨境订单国家月度明细.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
wh_rows=[[wid,w["name"],w["currency"],w["radius"],w["capacity"],w["fixed"],w["note"]] for wid,w in WAREHOUSES.items()]
sheet_table(wb,"海外仓主数据",f"{ENTITY} · 现有海外仓能力与覆盖参数",["仓库ID","仓库名称","结算币种","覆盖半径km","年有效 capacity","年固定运营成本USD","定位"],wh_rows,
 [12,20,10,14,16,18,42],{4:INT,5:INT,6:NUM2},["capacity按有效履约订单/年计；固定运营成本用于网络评估，不摊入线路变量成本。"])
coverage_rows=[]
for c in COUNTRIES:
    coverage_rows.append([c["code"],c["name"],c["warehouse"],WAREHOUSES[c["warehouse"]]["name"],c["operational"],c["same_customs"],c["wh_km"],WAREHOUSES[c["warehouse"]]["radius"],1 if c["wh_km"]<=WAREHOUSES[c["warehouse"]]["radius"] else 0,"物理半径内" if c["wh_km"]<=WAREHOUSES[c["warehouse"]]["radius"] else "超出半径"])
sheet_table(wb,"覆盖矩阵",f"{ENTITY} · 目的国海外仓覆盖矩阵",["国家代码","国家","首选仓","仓库名称","可操作覆盖","同关税区","仓发距离km","仓覆盖半径km","物理覆盖","说明"],coverage_rows,
 [10,14,12,18,12,10,12,14,10,26],{5:INT,6:INT,7:INT,8:INT,9:INT},
 ["物理覆盖、可操作覆盖、关税区一致是三个独立判定；不得用地理距离替代关税区归类。","NO/CH已有个别仓发订单属于待合规清退的试投遗留单，不构成可操作覆盖证据。"])
sheet_table(wb,"扩仓候选",f"{ENTITY} · 海外仓扩容与候选节点输入",["候选ID","类型","节点","新增capacity订单/年","年化固定投入USD","启用前置条件","评估要求"],[
 ["EX-SG-01","现有仓扩容","新加坡海外仓",1500,"28000.00","目标利用率≥95%且东南亚扩仓节省覆盖边际投入","与KUL卫星仓比较"],
 ["EX-DE-01","现有仓扩容","法兰克福海外仓",1500,"42000.00","目标利用率≥95%且欧盟订单继续增长","先确认旺季库容"],
 ["CAND-KUL","候选新仓","吉隆坡卫星仓",2500,"86000.00","MY/TH/ID跨关税区成本优势稳定超过3%","需单独立项测算"],
 ["CAND-RUH","候选新仓","利雅得卫星仓",1800,"92000.00","SA年订单量≥2400且清关合作落地","需单独立项测算"]],
 [12,14,18,18,18,52,42],{4:INT,5:NUM2},["候选节点仅提供评估输入，本题输出网络优化机会，不作资本开支最终审批。"])
sheet_table(wb,"低量市场固定费",f"{ENTITY} · 低量市场仓发固定运营费输入",["国家代码","若维持仓发的年固定运营费USD","适用说明"],[
 [c["code"],c["fixed_avoidance"],"低量或成本不适配市场的仓发服务商最低收费/专属运营费；转直发可避免"] for c in COUNTRIES if c["fixed_avoidance"]>0],
 [12,24,86],{2:NUM2},["该项只在退出低量仓发时计入年化收益；对已形成规模的主市场，边际扩仓不重复计固定费。"])
wb.save(os.path.join(ATT,"附件03_海外仓覆盖与capacity参数.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
comp_rows=[]
for x in LANE_COMPONENTS:
    comp_rows.append([x["lane"],x["code"],x["mode"],x["component"],x["original"],x["currency"],x["fx"],x["usd"],0])
sheet_table(wb,"线路成本组件",f"{ENTITY} · 跨境直发与海外仓发线路成本组件",["线路ID","国家代码","履约模式","成本组件","原币金额","币种","USD汇率","USD金额","换算校验差"],comp_rows,
 [10,10,12,18,16,9,12,12,12],{5:NUM4,7:'0.000000',8:NUM4,9:NUM4},
 ["每条国家×模式线路固定4个组件；USD金额=ROUND(原币金额×USD汇率,4)，逐组件校验差为0。"])
lane_rows=[[c["code"],c["name"],c["warehouse"],c["direct_km"],c["wh_km"],c["direct_days"],c["wh_days"],4,"直发=CNY/USD/目的国币种；仓发=USD/仓币种/目的国币种"] for c in COUNTRIES]
sheet_table(wb,"线路距离时效",f"{ENTITY} · 线路距离、时效与成本组件校验表",["国家代码","国家","首选仓","直发距离km","仓发距离km","直发时效天","仓发时效天","成本组件数","组件币种说明"],lane_rows,
 [10,14,12,14,14,12,12,12,54],{4:INT,5:INT,6:INT,7:INT,8:INT},
 ["本表不提供线路成本合计；线路成本必须从组件表逐组件复算，避免附件泄漏结果数字。"])
fx_rows=[[cur,FX[cur],q6(FX[cur]*D("7.10")),"固定分析汇率；USD/CNY=7.10锚定"] for cur in CURRENCY_ORDER]
sheet_table(wb,"汇率表",f"{ENTITY} · 多币种折算汇率表",["币种","USD/原币","CNY/原币","说明"],fx_rows,[10,14,14,58],{2:'0.000000',3:'0.000000'},
 ["原币先按固定汇率折USD；管理口径CNY=USD×7.10。不得使用实时汇率或月末个人汇率替代。"])
wb.save(os.path.join(ATT,"附件04_跨境线路成本距离与汇率.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
edge_rows=[
 ["EDGE-01","TH","直发/仓发分界压线","成本优势率阈值3.000000%；达到阈值可入仓发评估，但落在复核带内须压线复核","用6位百分比判定，禁止先四舍五入到整数百分比"],
 ["EDGE-02","VN","直发/仓发分界压线","低于3.000000%即使在一位小数展示为约3.0%也不得通过","判定值与展示值分离"],
 ["EDGE-03","QA","长尾国家单量不足","年订单量恰为600不属于少于600的统计长尾，但低于1200仓发单量门槛","统计长尾与仓发经济性是两个阈值"],
 ["EDGE-04","KW/OM","长尾国家单量不足","年订单量少于600即D长尾；不得以单条线路变量成本优势直接扩仓","低量市场转直发并归并服务商"],
 ["EDGE-05","GB","关税区归类","英国属于欧美区域但关税区为UK-CU，不得并入EU-CU","本地仓发必须由UK-01承接"],
 ["EDGE-06","NO/CH","关税区归类","挪威和瑞士在地理欧洲，但关税区分别为NO-CU/CH-CU，不是EU-CU","未完成归类前不得按欧盟本地仓发处理"],
 ["EDGE-07","CA","关税区归类","加拿大属于北美市场但关税区为CA-CU，美国仓发货仍属跨关税区区域仓发","不得写成美国国内本地履约"],
 ["EDGE-08","SG/MY","关税区归类","新加坡仓到马来西亚距离短，但SG-CU与MY-CU不同，仍须计入转仓进口清关","短距离不自动等于本地仓发"],
]
sheet_table(wb,"边界判例登记",f"{ENTITY} · 边界判例与正确判定规则",["判例ID","国家/对象","边界主题","权威判定规则","审计要求"],edge_rows,[12,12,22,86,58],None,
 ["本登记只给规则与判例对象，不给空间分布汇总结果；最终判定须在交付物中复算。"])
customs_rows=[[c["code"],c["name"],c["region"],c["customs"],"同关税区本地仓发" if c["same_customs"] else "跨关税区区域仓发/直发评估",c["warehouse"]] for c in COUNTRIES]
sheet_table(wb,"关税区映射",f"{ENTITY} · 目的国关税区映射表",["国家代码","国家","地理/业务区域","关税区","仓发归类","首选仓"],customs_rows,[10,14,16,12,30,12],None,
 ["区域用于市场分析，关税区用于清关与仓发归类；两个维度不得混用。"])
sheet_table(wb,"长尾复核流程",f"{ENTITY} · 长尾国家单量不足复核流程",["步骤","动作","通过条件","输出"],[
 [1,"复算年订单量与活跃月数","年订单量、活跃月数均可由月度明细求和","统计长尾标记"],[2,"区分统计长尾与仓发单量门槛","600/1200两个阈值不得混用","门槛命中说明"],
 [3,"复核变量成本优势率","低于3%不得扩仓；压线带保留敏感性","仓发经济判定"],[4,"检查固定运营费","退出低量仓发时计入可避免的固定费","年化净收益"],
 [5,"归并直发履约","长尾订单统一跨境直发并保留时效监控","直发归并清单"]],[10,48,52,42])
sheet_table(wb,"闭合验收",f"{ENTITY} · 审计闭合与验收要求",["验收项","闭合要求"],[
 ["订单计数","月度订单=仓发+直发；国家合计=总订单；区域合计=总订单"],["多币种","GMV与线路成本均按行/组件级换算，换算校验差合计=0"],
 ["集中度","CR1/CR3/CR5分母一致，HHI为国家份额平方和"],["成本距离","仓发成本+直发成本=实际履约成本；仓发距离量+直发距离量=总加权距离量"],
 ["边界判例","8条判例全部复核通过"],["精度","金额USD保留2位、组件USD保留4位、百分比保留6位"]],[24,110])
wb.save(os.path.join(ATT,"附件05_边界判例与关税区归类台账.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="分析总览"
ws.cell(1,1,f"{ENTITY} · 跨境订单空间分布与海外仓网络优化报告").font=TF; ws.merge_cells("A1:F1")
for row,label,val in [(3,"分析窗口",f"{WINDOW_START}至{WINDOW_END}"),(4,"基准日",AS_OF),(5,"主币种","USD"),(6,"仓发经济门槛","成本优势率≥3.000000%"),(7,"仓发单量门槛","年订单量≥1200"),(8,"压线复核带","2.900000%~3.100000%")]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt="yyyy-mm-dd" if row==4 else None)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,11,j,h,bold=True,fill=HDR)
overview=[
 ("覆盖国家",("=COUNTA('空间分布还原'!A4:A24)",len(COUNTRIES)),"21个目的国，东南亚/欧美/中东"),
 ("滚动12个月订单",("=SUM('空间分布还原'!D4:D24)",TOTAL_ORDERS),"月度明细求和"),
 ("履约件数",("=SUM('空间分布还原'!G4:G24)",TOTAL_UNITS),"件数闭合"),
 ("GMV USD",("=SUM('空间分布还原'!L4:L24)",float(TOTAL_GMV_USD)),"行级原币折算后求和"),
 ("GMV CNY管理口径",("=ROUND(B15*7.1,2)",float(TOTAL_GMV_CNY)),"USD×7.10"),
 ("CR1",("='国家分级集中度'!B29",float(CR1)),"订单量最高国家占比"),
 ("CR3",("='国家分级集中度'!B30",float(CR3)),"前3国家占比"),
 ("CR5",("='国家分级集中度'!B31",float(CR5)),"前5国家占比"),
 ("HHI",("='国家分级集中度'!B32",float(HHI)),"国家订单份额平方和"),
 ("当前仓发订单",("='仓发直发覆盖'!C26",TOTAL_CUR_WH),"海外仓出库"),
 ("当前仓发占比",("='仓发直发覆盖'!E26",float(D(TOTAL_CUR_WH)/D(TOTAL_ORDERS))),"仓发/总订单"),
 ("实际履约成本USD",("='线路成本距离'!P26",float(ACTUAL_COST)),"当前模式加权"),
 ("实际单均履约成本",("='线路成本距离'!P26/'分析总览'!B13",float(AVG_COST_ACTUAL)),"实际成本/订单"),
 ("全直发基准成本USD",("='线路成本距离'!Q26",float(BASELINE_COST)),"同一订单全部直发"),
 ("目标变量履约成本USD",("='仓发直发覆盖'!S26",float(OPTIMIZED_COST)),"目标份额下变量成本"),
 ("净年化收益USD",("='仓发直发覆盖'!V26",float(ECONOMIC_NET)),"变量净差+低量固定费避免"),
 ("当前加权平均距离km",("='线路成本距离'!R26/'分析总览'!B13",float(AVG_KM_ACTUAL)),"订单加权"),
 ("全直发平均距离km",("='线路成本距离'!W26/'分析总览'!B13",float(AVG_KM_BASELINE)),"订单加权"),
 ("目标平均距离km",("='仓发直发覆盖'!Z26/'分析总览'!B13",float(AVG_KM_TARGET)),"订单加权"),
 ("扩容预警仓数",("=COUNTIF('仓发直发覆盖'!G29:G34,\"扩容预警\")",CAPACITY_WARNING_COUNT),"目标利用率≥95%"),
 ("边界判例通过数",("='边界判例复核'!B14",8),"8条判例"),
 ("多币种闭合差",("='多币种勾稽'!I23",0.0),"GMV+成本换算校验差"),
]
for i,(label,formula,note) in enumerate(overview,12):
    put(ws,i,1,label); fmt=PCT6 if label in ("CR1","CR3","CR5","HHI","当前仓发占比") else NUM2 if "成本" in label or "收益" in label or "GMV" in label or "闭合差" in label else INT if label in ("滚动12个月订单","履约件数","覆盖国家","当前仓发订单","扩容预警仓数","边界判例通过数") else NUM4
    put(ws,i,2,formula,fmt=fmt); put(ws,i,3,note)
autowidth(ws,[28,30,62]); wrap_all(ws,1)

# Spatial distribution sheet
ws=wb.create_sheet("空间分布还原")
headers=["国家代码","国家","区域","年订单量","当前仓发订单","当前直发订单","件数","活跃月数","GMV原币","币种","USD汇率","GMVUSD","订单份额","仓发占比","订单勾稽差","币种换算差","份额平方","关税区"]
ws.cell(1,1,f"{ENTITY} · 订单空间分布还原").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
ORNG=lambda col:f"'口径与源数据'!${col}$5:${col}$256"
for row,code in enumerate(SORTED_CODES,4):
    x=CSTATS[code]
    vals=[code,x["name"],x["region"],
      (f'=SUMIFS({ORNG("G")},{ORNG("B")},A{row})',x["orders"]),
      (f'=SUMIFS({ORNG("H")},{ORNG("B")},A{row})',x["wh_orders"]),
      (f'=SUMIFS({ORNG("I")},{ORNG("B")},A{row})',x["direct_orders"]),
      (f'=SUMIFS({ORNG("J")},{ORNG("B")},A{row})',x["units"]),
      (f'=SUMIFS({ORNG("P")},{ORNG("B")},A{row})',x["active_months"]),
      (f'=SUMIFS({ORNG("K")},{ORNG("B")},A{row})',float(x["gmv_original"])),
      x["currency"],
      (f'=VLOOKUP(J{row},\'口径与源数据\'!$M$295:$P$312,2,FALSE)',float(x["fx"])),
      (f'=SUMIFS({ORNG("M")},{ORNG("B")},A{row})',float(x["gmv_usd"])),
      (f'=D{row}/$D$26',float(x["order_share"])),
      (f'=E{row}/D{row}',float(x["wh_share"])),
      (f'=SUMIFS({ORNG("Q")},{ORNG("B")},A{row})',0),
      (f'=SUMIFS({ORNG("N")},{ORNG("B")},A{row})',0.0),
      (f'=M{row}*M{row}',float(x["order_share"]*x["order_share"])),
      x["customs"]]
    fmts={4:INT,5:INT,6:INT,7:INT,8:INT,9:NUM2,11:'0.000000',12:NUM2,13:PCT6,14:PCT6,15:INT,16:NUM4,17:'0.000000'}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,26,1,"合计",bold=True)
for col,val,fmtx in [(4,TOTAL_ORDERS,INT),(5,TOTAL_CUR_WH,INT),(6,TOTAL_CUR_DIRECT,INT),(7,TOTAL_UNITS,INT),(12,float(TOTAL_GMV_USD),NUM2),(13,1.0,PCT6),(15,0,INT),(16,0.0,NUM4),(17,float(HHI),'0.000000')]:
    L=get_column_letter(col); put(ws,26,col,(f"=SUM({L}4:{L}24)",val),fmt=fmtx,bold=True)
autowidth(ws,[10,14,12,12,14,14,10,10,16,9,12,14,12,12,12,12,12,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# Concentration and grading sheet
ws=wb.create_sheet("国家分级集中度")
headers=["国家代码","年订单量","活跃月数","订单份额","国家分级","长尾判定","订单排名","累计订单","累计占比","份额平方","分级规则"]
ws.cell(1,1,f"{ENTITY} · 国家分级与订单集中度").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
running=0
for idx,(row,code) in enumerate(zip(range(4,25),SORTED_CODES),1):
    x=CSTATS[code]; running += x["orders"]
    grade_rule="A:订单≥3000且活跃≥11；B:订单≥1200且活跃≥10；C:订单≥600且活跃≥10；D:其余"
    vals=[code,(f"='空间分布还原'!D{row}",x["orders"]),(f"='空间分布还原'!H{row}",x["active_months"]),(f"='空间分布还原'!M{row}",float(x["order_share"])),
      (f'=IF(AND(B{row}>=3000,C{row}>=11),"A核心",IF(AND(B{row}>=1200,C{row}>=10),"B成长",IF(AND(B{row}>=600,C{row}>=10),"C培育","D长尾")))',x["grade"]),
      (f'=IF(OR(B{row}<600,C{row}<10),"不足","达标")',"不足" if x["statistical_long_tail"] else "达标"),idx,
      (f'=SUM(B$4:B{row})',running),(f'=H{row}/$B$26',float(D(running)/D(TOTAL_ORDERS))),(f'=D{row}*D{row}',float(x["order_share"]*x["order_share"])),grade_rule]
    fmts={2:INT,3:INT,4:PCT6,7:INT,8:INT,9:PCT6,10:'0.000000'}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,26,1,"合计",bold=True); put(ws,26,2,("=SUM(B4:B24)",TOTAL_ORDERS),fmt=INT,bold=True); put(ws,26,4,("=SUM(D4:D24)",1.0),fmt=PCT6,bold=True); put(ws,26,10,("=SUM(J4:J24)",float(HHI)),fmt='0.000000',bold=True)
for j,h in enumerate(["集中度/计数","数值","口径"],1): put(ws,28,j,h,bold=True,fill=HDR)
conc=[
 ("CR1",('=B4/B26',float(CR1)),"第1国家订单/总订单"),("CR3",('=SUM(B4:B6)/B26',float(CR3)),"前3国家/总订单"),("CR5",('=SUM(B4:B8)/B26',float(CR5)),"前5国家/总订单"),("HHI",('=SUM(J4:J24)',float(HHI)),"Σ国家份额²"),
 ("A核心国家数",('=COUNTIF(E4:E24,"A核心")',GRADE_CNT["A核心"]),"分级计数"),("B成长国家数",('=COUNTIF(E4:E24,"B成长")',GRADE_CNT["B成长"]),"分级计数"),("C培育国家数",('=COUNTIF(E4:E24,"C培育")',GRADE_CNT["C培育"]),"分级计数"),("D长尾国家数",('=COUNTIF(E4:E24,"D长尾")',GRADE_CNT["D长尾"]),"分级计数"),("统计长尾不足数",('=COUNTIF(F4:F24,"不足")',sum(1 for x in CSTATS.values() if x["statistical_long_tail"])),"订单<600或活跃月<10"),
]
for row,(a,b,c) in enumerate(conc,29):
    put(ws,row,1,a); put(ws,row,2,b,fmt=PCT6 if row<=32 else INT); put(ws,row,3,c)
put(ws,39,1,"国家数闭合",bold=True); put(ws,39,2,("=SUM(B33:B36)",len(COUNTRIES)),fmt=INT,bold=True); put(ws,39,3,(f'=IF(B39={len(COUNTRIES)},"通过","失败")',"通过"))
autowidth(ws,[10,12,12,12,12,12,10,12,12,12,72]); wrap_all(ws,1)

# Cost and distance sheet
ws=wb.create_sheet("线路成本距离")
headers=["国家代码","区域","直发成本USD/单","仓发成本USD/单","节约USD/单","成本优势率","成本门槛","直发距离km","仓发距离km","直发时效天","仓发时效天","距离降幅","订单量","当前仓发","当前直发","实际履约成本","全直发基准","实际距离量","仓发成本","直发成本","仓发距离量","直发距离量","全直发距离量"]
ws.cell(1,1,f"{ENTITY} · 跨境线路履约成本与距离结构").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
CRNG=lambda col:f"'口径与源数据'!${col}$260:${col}$427"
LANE_RANGE="'口径与源数据'!$M$260:$Z$280"
for row,code in enumerate(SORTED_CODES,4):
    x=CSTATS[code]
    vals=[code,x["region"],
      (f'=ROUND(SUMIFS({CRNG("H")},{CRNG("B")},A{row},{CRNG("C")},"跨境直发"),2)',float(x["direct_cost"])),
      (f'=ROUND(SUMIFS({CRNG("H")},{CRNG("B")},A{row},{CRNG("C")},"海外仓发"),2)',float(x["wh_cost"])),
      (f'=ROUND(C{row}-D{row},2)',float(x["direct_cost"]-x["wh_cost"])),
      (f'=(C{row}-D{row})/C{row}',float(x["advantage"])),
      (f'=IF(ROUND(F{row},6)>=0.03,"通过","未通过")',"通过" if x["cost_pass"] else "未通过"),
      (f'=VLOOKUP(A{row},{LANE_RANGE},3,FALSE)',x["direct_km"]),(f'=VLOOKUP(A{row},{LANE_RANGE},4,FALSE)',x["wh_km"]),
      (f'=VLOOKUP(A{row},{LANE_RANGE},5,FALSE)',x["direct_days"]),(f'=VLOOKUP(A{row},{LANE_RANGE},6,FALSE)',x["wh_days"]),
      (f'=(H{row}-I{row})/H{row}',float((D(x["direct_km"])-D(x["wh_km"]))/D(x["direct_km"]))),
      (f"='空间分布还原'!D{row}",x["orders"]),(f"='空间分布还原'!E{row}",x["wh_orders"]),(f"='空间分布还原'!F{row}",x["direct_orders"]),
      (f'=N{row}*D{row}+O{row}*C{row}',float(x["actual_cost"])),(f'=M{row}*C{row}',float(x["baseline_cost"])),(f'=N{row}*I{row}+O{row}*H{row}',x["actual_dist_work"]),
      (f'=N{row}*D{row}',float(money(D(x["wh_orders"])*x["wh_cost"]))),(f'=O{row}*C{row}',float(money(D(x["direct_orders"])*x["direct_cost"]))),
      (f'=N{row}*I{row}',x["wh_orders"]*x["wh_km"]),(f'=O{row}*H{row}',x["direct_orders"]*x["direct_km"]),(f'=M{row}*H{row}',x["baseline_dist_work"])]
    fmts={3:NUM2,4:NUM2,5:NUM2,6:PCT6,8:INT,9:INT,10:INT,11:INT,12:PCT6,13:INT,14:INT,15:INT,16:NUM2,17:NUM2,18:INT,19:NUM2,20:NUM2,21:INT,22:INT,23:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,26,1,"合计",bold=True)
for col,val,fmtx in [(13,TOTAL_ORDERS,INT),(14,TOTAL_CUR_WH,INT),(15,TOTAL_CUR_DIRECT,INT),(16,float(ACTUAL_COST),NUM2),(17,float(BASELINE_COST),NUM2),(18,ACTUAL_DIST_WORK,INT),(19,float(MODE_STATS["海外仓发"]["cost"]),NUM2),(20,float(MODE_STATS["跨境直发"]["cost"]),NUM2),(21,MODE_STATS["海外仓发"]["dist"],INT),(22,MODE_STATS["跨境直发"]["dist"],INT),(23,BASELINE_DIST_WORK,INT)]:
    L=get_column_letter(col); put(ws,26,col,(f"=SUM({L}4:{L}24)",val),fmt=fmtx,bold=True)
for j,h in enumerate(["区域","订单量","实际成本","全直发基准","已兑现节省","实际距离量","单均成本","平均距离km","成本份额"],1): put(ws,29,j,h,bold=True,fill=HDR)
for row,region in enumerate(REGION_ORDER,30):
    rs=REGION_STATS[region]
    vals=[region,(f'=SUMIF($B$4:$B$24,A{row},$M$4:$M$24)',rs["orders"]),(f'=SUMIF($B$4:$B$24,A{row},$P$4:$P$24)',float(rs["actual_cost"])),(f'=SUMIF($B$4:$B$24,A{row},$Q$4:$Q$24)',float(rs["baseline_cost"])),(f'=D{row}-C{row}',float(rs["saving"])),(f'=SUMIF($B$4:$B$24,A{row},$R$4:$R$24)',rs["dist_work"]),(f'=C{row}/B{row}',float(rs["avg_cost"])),(f'=F{row}/B{row}',float(rs["avg_km"])),(f'=C{row}/$P$26',float(rs["actual_cost"]/ACTUAL_COST))]
    fmts={2:INT,3:NUM2,4:NUM2,5:NUM2,6:INT,7:NUM2,8:NUM2,9:PCT6}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
for j,h in enumerate(["履约模式","订单量","成本USD","距离量","单均成本","平均距离km"],1): put(ws,35,j,h,bold=True,fill=HDR)
for row,(mode,colorder,colcost,coldist) in enumerate([("海外仓发","N","S","U"),("跨境直发","O","T","V")],36):
    ms=MODE_STATS[mode]
    vals=[mode,(f'=SUM({colorder}4:{colorder}24)',ms["orders"]),(f'=SUM({colcost}4:{colcost}24)',float(ms["cost"])),(f'=SUM({coldist}4:{coldist}24)',ms["dist"]),(f'=C{row}/B{row}',float(ms["avg_cost"])),(f'=D{row}/B{row}',float(ms["avg_km"]))]
    fmts={2:INT,3:NUM2,4:INT,5:NUM2,6:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
autowidth(ws,[10,10,16,16,14,14,10,12,12,12,12,12,10,12,12,16,16,14,14,14,14,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# Warehouse/direct coverage and target allocation sheet
ws=wb.create_sheet("仓发直发覆盖")
headers=["国家代码","年订单量","当前仓发","当前直发","当前仓发占比","可操作覆盖","同关税区","成本优势率","单量判定","成本门槛","推荐模式","压线复核","目标仓发份额","目标仓发订单","目标直发订单","扩仓订单","退仓订单","实际变量成本","目标变量成本","变量净差","固定费避免","净年化收益","机会类型","低量固定费","首选仓","目标距离量"]
ws.cell(1,1,f"{ENTITY} · 海外仓覆盖、直发仓发分界与目标分配").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,code in enumerate(SORTED_CODES,4):
    x=CSTATS[code]
    vals=[code,(f"='空间分布还原'!D{row}",x["orders"]),(f"='空间分布还原'!E{row}",x["wh_orders"]),(f"='空间分布还原'!F{row}",x["direct_orders"]),(f'=C{row}/B{row}',float(x["wh_share"])),
      (f'=VLOOKUP(A{row},{LANE_RANGE},7,FALSE)',x["operational"]),(f'=VLOOKUP(A{row},{LANE_RANGE},8,FALSE)',x["same_customs"]),(f"='线路成本距离'!F{row}",float(x["advantage"])),
      (f'=IF(B{row}>={WAREHOUSE_MIN_ORDERS},"达标","不足")',"达标" if x["volume_ok"] else "不足"),(f"='线路成本距离'!G{row}","通过" if x["cost_pass"] else "未通过"),
      (f'=IF(F{row}=0,"跨境直发",IF(I{row}="不足","跨境直发",IF(J{row}="通过","海外仓发","跨境直发")))',"海外仓发" if x["recommended"] else "跨境直发"),
      (f'=IF(ABS(ROUND(H{row},6)-0.03)<=0.001,"压线复核","常规")',"压线复核" if x["boundary"] else "常规"),
      (f'=IF(K{row}="跨境直发",0,IF(G{row}=1,0.95,IF(L{row}="压线复核",0.5,0.7)))',float(x["target_share"])),
      (f'=ROUND(B{row}*M{row},0)',x["target_wh"]),(f'=B{row}-N{row}',x["target_direct"]),(f'=MAX(N{row}-C{row},0)',x["expansion"]),(f'=MAX(C{row}-N{row},0)',x["contraction"]),
      (f"='线路成本距离'!P{row}",float(x["actual_cost"])),(f'=N{row}*\'线路成本距离\'!D{row}+O{row}*\'线路成本距离\'!C{row}',float(x["optimized_cost"])),
      (f'=R{row}-S{row}',float(x["variable_delta"])),(f'=IF(Q{row}>0,VLOOKUP(A{row},{LANE_RANGE},11,FALSE),0)',float(x["fixed_avoidance"])),(f'=T{row}+U{row}',float(x["net_benefit"])),
      (f'=IF(F{row}=0,"关税区合规评估",IF(Q{row}>0,IF(B{row}<600,"长尾直发归并","低量/成本不适配退仓"),IF(P{row}>0,IF(L{row}="压线复核","压线小步扩仓","扩大仓发"),IF(K{row}="海外仓发","维持现有结构","保持跨境直发"))))',x["coverage_type"]),
      (f'=VLOOKUP(A{row},{LANE_RANGE},11,FALSE)',float(x["fixed_avoidance"])),(f'=VLOOKUP(A{row},{LANE_RANGE},2,FALSE)',x["warehouse"]),(f'=N{row}*\'线路成本距离\'!I{row}+O{row}*\'线路成本距离\'!H{row}',x["target_dist_work"])]
    fmts={2:INT,3:INT,4:INT,5:PCT6,6:INT,7:INT,8:PCT6,13:PCT6,14:INT,15:INT,16:INT,17:INT,18:NUM2,19:NUM2,20:NUM2,21:NUM2,22:NUM2,24:NUM2,26:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,26,1,"合计",bold=True)
for col,val,fmtx in [(2,TOTAL_ORDERS,INT),(3,TOTAL_CUR_WH,INT),(4,TOTAL_CUR_DIRECT,INT),(14,TOTAL_TARGET_WH,INT),(15,TOTAL_TARGET_DIRECT,INT),(16,EXPANSION_ORDERS,INT),(17,CONTRACTION_ORDERS,INT),(18,float(ACTUAL_COST),NUM2),(19,float(OPTIMIZED_COST),NUM2),(20,float(VARIABLE_NET),NUM2),(21,float(FIXED_AVOIDANCE_TOTAL),NUM2),(22,float(ECONOMIC_NET),NUM2),(24,float(FIXED_AVOIDANCE_TOTAL),NUM2),(26,TARGET_DIST_WORK,INT)]:
    L=get_column_letter(col); put(ws,26,col,(f"=SUM({L}4:{L}24)",val),fmt=fmtx,bold=True)
put(ws,26,5,("=C26/B26",float(D(TOTAL_CUR_WH)/D(TOTAL_ORDERS))),fmt=PCT6,bold=True)
for j,h in enumerate(["仓库ID","当前仓发订单","目标仓发订单","年capacity","目标利用率","当前利用率","容量状态","说明"],1): put(ws,28,j,h,bold=True,fill=HDR)
for row,(wid,w) in enumerate(WAREHOUSES.items(),29):
    st=WAREHOUSE_STATS[wid]
    vals=[wid,(f'=SUMIF($Y$4:$Y$24,A{row},$C$4:$C$24)',st["current"]),(f'=SUMIF($Y$4:$Y$24,A{row},$N$4:$N$24)',st["target"]),(f'=VLOOKUP(A{row},\'口径与源数据\'!$M$285:$S$290,5,FALSE)',st["capacity"]),(f'=C{row}/D{row}',float(st["target_util"])),(f'=B{row}/D{row}',float(st["current_util"])),(f'=IF(E{row}>=0.95,"扩容预警",IF(E{row}>=0.85,"关注","充足"))',st["status"]),w["note"]]
    fmts={2:INT,3:INT,4:INT,5:PCT6,6:PCT6}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,35,1,"合计",bold=True); put(ws,35,2,("=SUM(B29:B34)",TOTAL_CUR_WH),fmt=INT,bold=True); put(ws,35,3,("=SUM(C29:C34)",TOTAL_TARGET_WH),fmt=INT,bold=True); put(ws,35,4,("=SUM(D29:D34)",sum(w["capacity"] for w in WAREHOUSES.values())),fmt=INT,bold=True)
autowidth(ws,[10,12,12,12,14,12,10,14,10,10,12,12,14,14,14,12,12,16,16,14,14,14,24,14,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# Optimization opportunities sheet
ws=wb.create_sheet("优化机会清单")
headers=["国家代码","机会类型","扩仓订单","退仓订单","变量净差USD","固定费避免USD","净年化收益USD","节约USD/单","成本优势率","推荐模式","行动建议","优先级"]
ws.cell(1,1,f"{ENTITY} · 海外仓网络优化机会清单").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,code in enumerate(SORTED_CODES,4):
    x=CSTATS[code]
    action=("按目标份额补库并锁定仓容" if x["coverage_type"]=="扩大仓发" else "先50%试投并做成本敏感性复核" if x["coverage_type"]=="压线小步扩仓" else "停止低量仓发并归并跨境直发" if x["coverage_type"]=="长尾直发归并" else "完成关税区与清关资质评估后再决策" if x["coverage_type"]=="关税区合规评估" else "退出低效仓发并保留直发兜底")
    priority="P1" if x["net_benefit"]>=D("3000") else "P2" if x["net_benefit"]>=D("1000") else "P3" if x["net_benefit"]>0 else "P4"
    vals=[code,(f"='仓发直发覆盖'!W{row}",x["coverage_type"]),(f"='仓发直发覆盖'!P{row}",x["expansion"]),(f"='仓发直发覆盖'!Q{row}",x["contraction"]),(f"='仓发直发覆盖'!T{row}",float(x["variable_delta"])),(f"='仓发直发覆盖'!U{row}",float(x["fixed_avoidance"])),(f"='仓发直发覆盖'!V{row}",float(x["net_benefit"])),(f"='线路成本距离'!E{row}",float(x["direct_cost"]-x["wh_cost"])),(f"='线路成本距离'!F{row}",float(x["advantage"])),(f"='仓发直发覆盖'!K{row}","海外仓发" if x["recommended"] else "跨境直发"),action,(f'=IF(G{row}>=3000,"P1",IF(G{row}>=1000,"P2",IF(G{row}>0,"P3","P4")))',priority)]
    fmts={3:INT,4:INT,5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:PCT6}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,26,1,"合计",bold=True)
for col,val,fmtx in [(3,EXPANSION_ORDERS,INT),(4,CONTRACTION_ORDERS,INT),(5,float(VARIABLE_NET),NUM2),(6,float(FIXED_AVOIDANCE_TOTAL),NUM2),(7,float(ECONOMIC_NET),NUM2)]:
    L=get_column_letter(col); put(ws,26,col,(f"=SUM({L}4:{L}24)",val),fmt=fmtx,bold=True)
for j,h in enumerate(["机会类型","国家数","扩仓订单","退仓订单","变量净差","固定费避免","净年化收益"],1): put(ws,28,j,h,bold=True,fill=HDR)
types=["扩大仓发","压线小步扩仓","长尾直发归并","低量/成本不适配退仓","关税区合规评估","维持现有结构","保持跨境直发"]
for row,typ in enumerate(types,29):
    xs=[x for x in CSTATS.values() if x["coverage_type"]==typ]
    vals=[typ,(f'=COUNTIF($B$4:$B$24,A{row})',len(xs)),(f'=SUMIF($B$4:$B$24,A{row},$C$4:$C$24)',sum(x["expansion"] for x in xs)),(f'=SUMIF($B$4:$B$24,A{row},$D$4:$D$24)',sum(x["contraction"] for x in xs)),(f'=SUMIF($B$4:$B$24,A{row},$E$4:$E$24)',float(money(sum((x["variable_delta"] for x in xs), Decimal("0"))))),(f'=SUMIF($B$4:$B$24,A{row},$F$4:$F$24)',float(money(sum((x["fixed_avoidance"] for x in xs), Decimal("0"))))),(f'=SUMIF($B$4:$B$24,A{row},$G$4:$G$24)',float(money(sum((x["net_benefit"] for x in xs), Decimal("0")))))]
    fmts={2:INT,3:INT,4:INT,5:NUM2,6:NUM2,7:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
for j,h in enumerate(["网络议题","涉及国家","量化结果","决策建议"],1): put(ws,38,j,h,bold=True,fill=HDR)
def sum_net(codes): return money(sum((CSTATS[c]["net_benefit"] for c in codes), Decimal("0")))
def sum_exp(codes): return sum(CSTATS[c]["expansion"] for c in codes)
def sum_con(codes): return sum(CSTATS[c]["contraction"] for c in codes)
def sumif_net_formula(codes,col="G"):
    return "=SUM("+",".join([f'SUMIF($A$4:$A$24,"{c}",${col}$4:${col}$24)' for c in codes])+")"
initiatives=[
 ("东南亚枢纽扩仓",["SG","MY","TH","ID","PH"],f"净收益{fm(sum_net(['SG','MY','TH','ID','PH']))}USD，扩仓{sum_exp(['SG','MY','TH','ID','PH'])}单","优先锁定SG-01 capacity；TH只做50%试投"),
 ("欧洲本地仓加密",["DE","FR","GB","IT","ES","NL"],f"净收益{fm(sum_net(['DE','FR','GB','IT','ES','NL']))}USD，扩仓{sum_exp(['DE','FR','GB','IT','ES','NL'])}单","DE-01与UK-01分别承接，不把GB并入EU-CU"),
 ("北美本地仓加深",["US"],f"净收益{fm(sum_net(['US']))}USD，扩仓{sum_exp(['US'])}单","US-W01提升安全库存与出库频次"),
 ("中东区域仓加深",["AE","SA"],f"净收益{fm(sum_net(['AE','SA']))}USD，扩仓{sum_exp(['AE','SA'])}单","AE-01承接UAE本地和SA区域仓发"),
 ("低量市场退仓归并",["VN","CA","QA","KW","OM"],f"退仓{sum_con(['VN','CA','QA','KW','OM'])}单，净收益{fm(sum_net(['VN','CA','QA','KW','OM']))}USD","转跨境直发，避免低量固定运营费"),
 ("关税区合规评估",["NO","CH"],f"退仓{sum_con(['NO','CH'])}单，净收益{fm(sum_net(['NO','CH']))}USD","先完成NO-CU/CH-CU归类与清关资质评估"),
]
for row,(topic,codes,result_txt,advice) in enumerate(initiatives,39):
    put(ws,row,1,topic); put(ws,row,2,"/".join(codes)); put(ws,row,3,(sumif_net_formula(codes),float(sum_net(codes))),fmt=NUM2); put(ws,row,4,advice)
autowidth(ws,[10,24,12,12,14,16,16,14,14,12,52,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# Boundary-case audit sheet
ws=wb.create_sheet("边界判例复核")
headers=["判例ID","国家/对象","边界主题","复算指标值","阈值/规则","实际判定","期望判定","结果","说明"]
ws.cell(1,1,f"{ENTITY} · 直发/仓发分界、关税区与长尾判例复核").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
edge_calc=[
 ("EDGE-01","TH","直发/仓发分界压线",(f'=VLOOKUP(B4,\'线路成本距离\'!$A$4:$F$24,6,FALSE)',float(CSTATS["TH"]["advantage"])),"优势率≥3.000000%且在±0.100000pp带内",(f'=IF(AND(ROUND(D4,6)>=0.03,ABS(ROUND(D4,6)-0.03)<=0.001),"压线通过","非压线")',"压线通过"),"压线通过","TH达到阈值但必须敏感性复核"),
 ("EDGE-02","VN","直发/仓发分界压线",(f'=VLOOKUP(B5,\'线路成本距离\'!$A$4:$F$24,6,FALSE)',float(CSTATS["VN"]["advantage"])),"低于3.000000%不得通过",(f'=IF(AND(ROUND(D5,6)<0.03,ABS(ROUND(D5,6)-0.03)<=0.001),"压线未通过","非压线")',"压线未通过"),"压线未通过","VN展示接近3%，但6位精度未达标"),
 ("EDGE-03","QA","长尾国家单量不足",(f'=VLOOKUP(B6,\'空间分布还原\'!$A$4:$H$24,4,FALSE)',CSTATS["QA"]["orders"]),"600不是统计长尾；1200是仓发门槛",(f'=IF(AND(D6=600,D6<1200),"非统计长尾但仓发量不足","判定异常")',"非统计长尾但仓发量不足"),"非统计长尾但仓发量不足","QA是双阈值边界判例"),
 ("EDGE-04","KW","长尾国家单量不足",(f'=VLOOKUP(B7,\'空间分布还原\'!$A$4:$H$24,4,FALSE)',CSTATS["KW"]["orders"]),"订单<600或活跃月<10为统计长尾",(f'=IF(OR(D7<600,VLOOKUP(B7,\'空间分布还原\'!$A$4:$H$24,8,FALSE)<10),"长尾不足","非长尾")',"长尾不足"),"长尾不足","KW年订单量低于600"),
 ("EDGE-05","GB","关税区归类",(f'=VLOOKUP(B8,{LANE_RANGE},13,FALSE)',"UK-CU"),"GB=UK-CU且不得并入EU-CU",(f'=IF(D8="UK-CU","独立英国关税区","归类异常")',"独立英国关税区"),"独立英国关税区","英国仓发由UK-01承接"),
 ("EDGE-06","NO","关税区归类",(f'=VLOOKUP(B9,{LANE_RANGE},13,FALSE)',"NO-CU"),"NO不是EU-CU",(f'=IF(D9="NO-CU","非欧盟关税区","归类异常")',"非欧盟关税区"),"非欧盟关税区","挪威地理在欧洲但不是EU-CU"),
 ("EDGE-07","CA","关税区归类",(f'=VLOOKUP(B10,{LANE_RANGE},8,FALSE)',0),"美国仓→CA为跨关税区",(f'=IF(D10=0,"跨关税区区域仓发","归类异常")',"跨关税区区域仓发"),"跨关税区区域仓发","CA-CU不同于US-CU"),
 ("EDGE-08","MY","关税区归类",(f'=VLOOKUP(B11,{LANE_RANGE},4,FALSE)',CSTATS["MY"]["wh_km"]),"短距离不等于同关税区",(f'=IF(AND(D11<=500,VLOOKUP(B11,{LANE_RANGE},8,FALSE)=0),"短半径仍需跨境清关","归类异常")',"短半径仍需跨境清关"),"短半径仍需跨境清关","SG仓→MY仍跨SG/MY关税区"),
]
for row,vals in enumerate(edge_calc,4):
    edge_id,obj,theme,metric,rule,actual,expected,note = vals
    metric_fmt = PCT6 if edge_id in ("EDGE-01","EDGE-02") else INT if edge_id in ("EDGE-03","EDGE-04","EDGE-08") else None
    put(ws,row,1,edge_id); put(ws,row,2,obj); put(ws,row,3,theme)
    put(ws,row,4,metric,fmt=metric_fmt); put(ws,row,5,rule)
    put(ws,row,6,actual); put(ws,row,7,expected)
    put(ws,row,8,(f'=IF(F{row}=G{row},"通过","失败")',"通过"))
    put(ws,row,9,note)
put(ws,14,1,"通过判例数",bold=True); put(ws,14,2,('=COUNTIF(H4:H11,"通过")',8),fmt=INT,bold=True); put(ws,14,3,(f'=IF(B14=8,"全部通过","存在失败")',"全部通过"))
autowidth(ws,[12,12,22,16,42,30,30,10,58]); wrap_all(ws,1)

# Multi-currency reconciliation sheet
ws=wb.create_sheet("多币种勾稽")
headers=["币种","USD汇率","GMV原币合计","GMVUSD台账","GMV换算差","成本原币合计","成本USD台账","成本换算差","总勾稽差","状态"]
ws.cell(1,1,f"{ENTITY} · 多币种GMV与履约成本勾稽").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,cur in enumerate(CURRENCY_ORDER,4):
    gmv_orig=sum((r["gmv_original"] for r in ORDER_ROWS if r["currency"]==cur), Decimal("0"))
    gmv_usd=sum((r["gmv_usd"] for r in ORDER_ROWS if r["currency"]==cur), Decimal("0"))
    cost_orig=sum((x["original"] for x in LANE_COMPONENTS if x["currency"]==cur), Decimal("0"))
    cost_usd=sum((x["usd"] for x in LANE_COMPONENTS if x["currency"]==cur), Decimal("0"))
    vals=[cur,(f'=VLOOKUP(A{row},\'口径与源数据\'!$M$295:$P$312,2,FALSE)',float(FX[cur])),
      (f'=SUMIFS({ORNG("K")},{ORNG("F")},A{row})',float(gmv_orig)),(f'=SUMIFS({ORNG("M")},{ORNG("F")},A{row})',float(gmv_usd)),(f'=SUMIFS({ORNG("N")},{ORNG("F")},A{row})',0.0),
      (f'=SUMIFS({CRNG("E")},{CRNG("F")},A{row})',float(cost_orig)),(f'=SUMIFS({CRNG("H")},{CRNG("F")},A{row})',float(cost_usd)),(f'=SUMIFS({CRNG("I")},{CRNG("F")},A{row})',0.0),
      (f'=E{row}+H{row}',0.0),(f'=IF(ABS(I{row})<0.005,"闭合","失败")',"闭合")]
    fmts={2:'0.000000',3:NUM2,4:NUM2,5:NUM4,6:NUM4,7:NUM4,8:NUM4,9:NUM4}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
total_row=4+len(CURRENCY_ORDER)+1
put(ws,total_row,1,"合计",bold=True)
for col in range(3,10):
    L=get_column_letter(col)
    expected=float(TOTAL_GMV_USD) if col==4 else float(sum((x["usd"] for x in LANE_COMPONENTS), Decimal("0"))) if col==7 else 0.0 if col in (5,8,9) else float(sum((r["gmv_original"] for r in ORDER_ROWS), Decimal("0"))) if col==3 else float(sum((x["original"] for x in LANE_COMPONENTS), Decimal("0")))
    put(ws,total_row,col,(f"=SUM({L}4:{L}{3+len(CURRENCY_ORDER)})",expected),fmt=NUM4 if col in (5,6,7,8,9) else NUM2,bold=True)
put(ws,total_row,10,(f'=IF(ABS(I{total_row})<0.005,"闭合","失败")',"闭合"),bold=True)
autowidth(ws,[10,12,18,16,14,18,16,14,12,10]); wrap_all(ws,1)

# Source-data and audit snapshot sheet. Positions are contractual for formulas above.
ws=wb.create_sheet("口径与源数据")
ws.cell(1,1,f"{ENTITY} · 口径说明与源数据快照").font=TF; ws.merge_cells("A1:Z1")
put(ws,3,1,"订单月度明细快照（附件02只读镜像）",bold=True)
for j,h in enumerate(order_headers,1): put(ws,4,j,h,bold=True,fill=HDR)
for row,r in enumerate(ORDER_ROWS,5):
    vals=[r["month"],r["code"],r["name"],r["region"],r["customs"],r["currency"],r["orders"],r["wh_orders"],r["direct_orders"],r["units"],float(r["gmv_original"]),float(r["fx"]),float(r["gmv_usd"]),(f'=ROUND(K{row}*L{row},2)-M{row}',0.0),float(r["weight"]),r["active"],(f'=G{row}-H{row}-I{row}',0)]
    fmts={1:INT,7:INT,8:INT,9:INT,10:INT,11:NUM2,12:'0.000000',13:NUM2,14:NUM4,15:NUM2,16:INT,17:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,258,1,"线路成本组件快照（附件04只读镜像）",bold=True)
comp_headers=["线路ID","国家代码","履约模式","成本组件","原币金额","币种","USD汇率","USD金额","换算校验差"]
for j,h in enumerate(comp_headers,1): put(ws,259,j,h,bold=True,fill=HDR)
for row,x in enumerate(LANE_COMPONENTS,260):
    vals=[x["lane"],x["code"],x["mode"],x["component"],float(x["original"]),x["currency"],float(x["fx"]),float(x["usd"]),(f'=ROUND(E{row}*G{row},4)-H{row}',0.0)]
    fmts={5:NUM4,7:'0.000000',8:NUM4,9:NUM4}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,258,13,"国家线路参数快照（附件02/03/04合并）",bold=True)
param_headers=["国家代码","首选仓","直发距离km","仓发距离km","直发时效天","仓发时效天","可操作覆盖","同关税区","覆盖半径km","仓capacity","低量固定费USD","仓结算币种","关税区","覆盖说明"]
for j,h in enumerate(param_headers,13): put(ws,259,j,h,bold=True,fill=HDR)
for row,c in enumerate(COUNTRIES,260):
    wh=WAREHOUSES[c["warehouse"]]
    vals=[c["code"],c["warehouse"],c["direct_km"],c["wh_km"],c["direct_days"],c["wh_days"],c["operational"],c["same_customs"],wh["radius"],wh["capacity"],float(c["fixed_avoidance"]),wh["currency"],c["customs"],"物理半径内" if c["wh_km"]<=wh["radius"] else "超出半径"]
    fmts={15:INT,16:INT,17:INT,18:INT,19:INT,20:INT,21:INT,22:INT,23:INT,24:NUM2}
    for j,v in enumerate(vals,13): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,283,13,"海外仓主数据快照",bold=True)
wh_headers=["仓库ID","仓库名称","结算币种","覆盖半径km","年capacity","年固定成本USD","定位"]
for j,h in enumerate(wh_headers,13): put(ws,284,j,h,bold=True,fill=HDR)
for row,(wid,w) in enumerate(WAREHOUSES.items(),285):
    vals=[wid,w["name"],w["currency"],w["radius"],w["capacity"],w["fixed"],w["note"]]
    for j,v in enumerate(vals,13): put(ws,row,j,v,fmt=INT if j in (16,17) else NUM2 if j==18 else None)
put(ws,293,13,"汇率快照",bold=True)
for j,h in enumerate(["币种","USD/原币","CNY/原币","说明"],13): put(ws,294,j,h,bold=True,fill=HDR)
for row,cur in enumerate(CURRENCY_ORDER,295):
    vals=[cur,float(FX[cur]),float(q6(FX[cur]*D("7.10"))),"固定分析汇率；USD/CNY=7.10锚定"]
    for j,v in enumerate(vals,13): put(ws,row,j,v,fmt='0.000000' if j in (14,15) else None)
autowidth(ws,[10,10,14,12,12,9,10,10,10,10,14,12,14,12,12,10,12,14,16,16,14,12,12,14,40,16]); wrap_all(ws,1)

# Save and independent readback validation.
name="跨境订单空间分布与海外仓网络优化报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
formula_semantics_max_error=validate_formula_semantics(wb)
save_cached(wb,path)
wv=openpyxl.load_workbook(path,data_only=True); wf=openpyxl.load_workbook(path,data_only=False)
actual_formulas=sum(1 for s in wf for row in s for c in row if c.data_type=="f")
assert actual_formulas == formula_count,(actual_formulas,formula_count)
errors=[]
for (s,coord),exp in EXPECT.items():
    got=wv[s][coord].value
    ok=(got == exp) if isinstance(exp,str) else (got is not None and abs(float(got)-float(exp)) < 1e-8)
    if not ok: errors.append((s,coord,exp,got))
assert not errors,errors[:10]
# XML cache presence.
ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"; cached=0
with zipfile.ZipFile(path) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root=ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{ns}}}c"):
                if c.find(f"{{{ns}}}f") is not None:
                    assert c.find(f"{{{ns}}}v") is not None,(fn,c.attrib)
                    cached += 1
assert cached == formula_count,(cached,formula_count)
# Independent read-back decision checks.
cov=wv["仓发直发覆盖"]
for row,code in enumerate(SORTED_CODES,4):
    x=CSTATS[code]
    assert cov.cell(row,11).value == ("海外仓发" if x["recommended"] else "跨境直发")
    assert cov.cell(row,14).value == x["target_wh"]
    assert cov.cell(row,23).value == x["coverage_type"]
assert wv["多币种勾稽"].cell(total_row,9).value == 0
assert wv["边界判例复核"].cell(14,2).value == 8

# ---------- stats, spec, docs and forbidden-brand scan ----------
TODAY=date.today().isoformat()
GRADE_PCT={g:pct6(D(GRADE_CNT[g])/D(len(COUNTRIES))) for g in ["A核心","B成长","C培育","D长尾"]}
RESULT_PCT={
 "current_wh_share":pct6(D(TOTAL_CUR_WH)/D(TOTAL_ORDERS)),"target_wh_share":pct6(D(TOTAL_TARGET_WH)/D(TOTAL_ORDERS)),
 "actual_distance_reduction_vs_direct":pct6((D(BASELINE_DIST_WORK)-D(ACTUAL_DIST_WORK))/D(BASELINE_DIST_WORK)),
 "target_distance_reduction_vs_direct":pct6((D(BASELINE_DIST_WORK)-D(TARGET_DIST_WORK))/D(BASELINE_DIST_WORK)),
 "actual_cost_saving_vs_direct":pct6((BASELINE_COST-ACTUAL_COST)/BASELINE_COST),
 "optimized_variable_saving_vs_actual":pct6(VARIABLE_NET/ACTUAL_COST),
}
def country_export(x):
    return dict(orders=x["orders"],wh_orders=x["wh_orders"],direct_orders=x["direct_orders"],active_months=x["active_months"],gmv_usd=float(x["gmv_usd"]),order_share=float(x["order_share"]),grade=x["grade"],advantage=float(x["advantage"]),boundary=x["boundary"],cost_pass=x["cost_pass"],volume_ok=x["volume_ok"],recommended=x["recommended"],target_share=float(x["target_share"]),target_wh=x["target_wh"],expansion=x["expansion"],contraction=x["contraction"],actual_cost=float(x["actual_cost"]),optimized_cost=float(x["optimized_cost"]),variable_delta=float(x["variable_delta"]),fixed_avoidance=float(x["fixed_avoidance"]),net_benefit=float(x["net_benefit"]),coverage_type=x["coverage_type"])
GMV_CONVERSION_DIFF=sum((q2(r["gmv_original"]*r["fx"])-r["gmv_usd"] for r in ORDER_ROWS),Decimal("0"))
COST_CONVERSION_DIFF=sum((q4(x["original"]*x["fx"])-x["usd"] for x in LANE_COMPONENTS),Decimal("0"))
CLOSURE_DIFFS={
 "order_mode":TOTAL_CUR_WH+TOTAL_CUR_DIRECT-TOTAL_ORDERS,
 "target_mode":TOTAL_TARGET_WH+TOTAL_TARGET_DIRECT-TOTAL_ORDERS,
 "region_count":sum(REGION_STATS[r]["orders"] for r in REGION_ORDER)-TOTAL_ORDERS,
 "grade_count":sum(GRADE_CNT.values())-len(COUNTRIES),
 "cost_mode":float(money(MODE_STATS["海外仓发"]["cost"]+MODE_STATS["跨境直发"]["cost"])-ACTUAL_COST),
 "distance_mode":MODE_STATS["海外仓发"]["dist"]+MODE_STATS["跨境直发"]["dist"]-ACTUAL_DIST_WORK,
 "gmv_currency":GMV_CONVERSION_DIFF,"cost_currency":COST_CONVERSION_DIFF,
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

skill_desc="履约网络规划工作流是「供应链与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖订单空间分布、集中度、区域分级、履约成本与网络优化建议的全链路分析。"
roles="供应链分析师、履约网络规划经理、仓储运营经理、数据分析专员、渠道运营经理、物流成本分析师"
ability_options="还原订单空间分布口径 ||| 计算集中度与区域分级 ||| 分析履约成本与距离结构 ||| 识别网络优化机会 ||| 输出可审计分析报告 [5/5]"

top5="、".join(f"{CSTATS[c]['name']}{CSTATS[c]['orders']}单" for c in SORTED_CODES[:5])
region_txt="；".join(f"{r}{REGION_STATS[r]['orders']}单（{pct6(REGION_STATS[r]['share'])}）" for r in REGION_ORDER)
grade_txt="、".join(f"{g}{GRADE_CNT[g]}国" for g in ["A核心","B成长","C培育","D长尾"])
wh_warn="、".join(f"{wid} {WAREHOUSE_STATS[wid]['target_util']*100:.2f}%" for wid in WAREHOUSES if WAREHOUSE_STATS[wid]["status"]=="扩容预警")

prompt=f"""你是{ENTITY}供应链分析师。公司以{COMPANY}为主体经营跨境母婴用品，需基于{WINDOW_START}至{WINDOW_END}滚动12个月订单，还原东南亚、欧美、中东跨境订单空间分布，评估海外仓覆盖下的本地仓发/区域仓发与跨境直发结构，输出《跨境订单空间分布与海外仓网络优化报告.xlsx》，供海外仓网络规划、线路降本和长尾市场履约策略评审使用。

现提供：附件01跨境订单空间分布口径与规则；附件02跨境订单国家月度明细（21个目的国×12个月，含订单、仓发/直发、件数、GMV原币、汇率、活跃标记）；附件03海外仓覆盖与capacity参数；附件04跨境线路成本距离与汇率（线路成本组件级多币种底表）；附件05边界判例与关税区归类台账。

请完成：①按目的国、区域、关税区、币种和履约模式还原订单空间分布，逐行验证订单=仓发+直发；②计算国家订单份额、CR1/CR3/CR5、HHI和A核心/B成长/C培育/D长尾分级，正确处理年订单量600/1200与活跃月数10/11边界；③拆分海外仓发与跨境直发，识别同关税区本地仓发、跨关税区区域仓发和未覆盖市场；④从组件级成本底表复算每条线路直发成本、仓发成本、节约额、成本优势率、时效和距离，按订单加权分析成本与距离结构；⑤按规则判定仓发适用：海外仓可操作覆盖=1、年订单量≥1200、成本优势率≥3.000000%；优势率落在2.900000%~3.100000%必须压线复核；⑥识别海外仓网络优化机会，量化扩仓/退仓订单、变量净差、低量市场固定费避免、净年化收益和仓库capacity预警；⑦复核TH/VN直发仓发分界、QA/KW/OM长尾单量、GB/NO/CH/CA/SG-MY关税区归类等边界判例；⑧输出可审计报告，所有金额、计数、百分比、汇率和勾稽差均可回溯附件。

注意：本题是跨境订单空间分布与海外仓覆盖分析，不是国内全渠道年度分布题。成本主口径为USD，GMV保留原币与USD双口径，CNY只作管理对照；金额用Decimal与ROUND_HALF_UP，USD汇总保留2位、组件保留4位，百分比保留6位小数；不得联网补汇率或改平台能力选项。"""

golden=f"""《跨境订单空间分布与海外仓网络优化报告》目标结论
（{ENTITY} · {WINDOW_START}至{WINDOW_END}滚动12个月 · 基准日{AS_OF.isoformat()} · USD主口径）

一、空间分布还原
本期覆盖{len(COUNTRIES)}个目的国、{ORDER_CURRENCY_TOTAL}个目的国币种和{len(REGION_ORDER)}个业务区域，并含CNY成本组件（勾稽表{len(CURRENCY_ORDER)}币种）；跨境订单{TOTAL_ORDERS:,}单、履约{TOTAL_UNITS:,}件，GMV为${fm(TOTAL_GMV_USD)}（管理口径¥{fm(TOTAL_GMV_CNY)}）。区域订单为{region_txt}。订单量前5国家为{top5}，CR1/CR3/CR5分别为{pct6(CR1)}/{pct6(CR3)}/{pct6(CR5)}，HHI为{pct6(HHI)}，呈现“美国单极+欧洲多国+东南亚分散”的跨境空间结构。

二、集中度与区域分级
国家分级为{grade_txt}。A核心包括美国、德国、马来西亚、新加坡、英国、泰国、法国、印度尼西亚、阿联酋；B成长包括沙特阿拉伯、菲律宾、意大利、西班牙、越南、荷兰；C培育包括加拿大、挪威、瑞士、卡塔尔；D长尾为科威特、阿曼。卡塔尔年订单量恰为{CSTATS['QA']['orders']}单且活跃{CSTATS['QA']['active_months']}个月，不属于“少于600”的统计长尾，但低于{WAREHOUSE_MIN_ORDERS}单仓发门槛；科威特{CSTATS['KW']['orders']}单、阿曼{CSTATS['OM']['orders']}单判定为D长尾。

三、仓发/直发覆盖结构
当前海外仓发{TOTAL_CUR_WH:,}单、跨境直发{TOTAL_CUR_DIRECT:,}单，仓发占比{pct6(D(TOTAL_CUR_WH)/D(TOTAL_ORDERS))}。目标结构下仓发{TOTAL_TARGET_WH:,}单、直发{TOTAL_TARGET_DIRECT:,}单，仓发占比升至{pct6(D(TOTAL_TARGET_WH)/D(TOTAL_ORDERS))}；扩仓{EXPANSION_ORDERS:,}单、退出低量或不适配仓发{CONTRACTION_ORDERS:,}单。英国必须归入UK-CU并由UK-01承接；挪威/瑞士不是EU-CU，加拿大不是US-CU，新加坡仓发马来西亚虽距离{CSTATS['MY']['wh_km']}km仍属跨关税区区域仓发。

四、线路成本与距离结构
当前实际履约成本${fm(ACTUAL_COST)}，单均${AVG_COST_ACTUAL:.2f}；若同一订单全走跨境直发，基准成本${fm(BASELINE_COST)}，单均${AVG_COST_BASELINE:.2f}。现有仓网已兑现变量成本节省${fm(BASELINE_COST-ACTUAL_COST)}（{pct6((BASELINE_COST-ACTUAL_COST)/BASELINE_COST)}）。当前订单加权平均距离{float(AVG_KM_ACTUAL):,.2f}km，较全直发{float(AVG_KM_BASELINE):,.2f}km下降{pct6((D(BASELINE_DIST_WORK)-D(ACTUAL_DIST_WORK))/D(BASELINE_DIST_WORK))}；目标结构平均距离{float(AVG_KM_TARGET):,.2f}km，较全直发下降{pct6((D(BASELINE_DIST_WORK)-D(TARGET_DIST_WORK))/D(BASELINE_DIST_WORK))}。仓发单均成本${MODE_STATS['海外仓发']['avg_cost']:.2f}、平均距离{float(MODE_STATS['海外仓发']['avg_km']):,.2f}km；直发单均成本${MODE_STATS['跨境直发']['avg_cost']:.2f}、平均距离{float(MODE_STATS['跨境直发']['avg_km']):,.2f}km。

五、直发/仓发分界压线
泰国直发成本${CSTATS['TH']['direct_cost']:.2f}/单、仓发成本${CSTATS['TH']['wh_cost']:.2f}/单，成本优势率恰为{pct6(CSTATS['TH']['advantage'])}，达到3%门槛但处于压线复核带，目标仓发份额只按50%试投。越南优势率为{pct6(CSTATS['VN']['advantage'])}，低于3.000000%，即使一位小数展示接近3.0%也不得通过，维持跨境直发并退出低效仓发。加拿大、卡塔尔、挪威、瑞士虽存在局部变量成本优势，但未达仓发单量或覆盖前提，不得直接扩仓。

六、网络优化机会
目标变量履约成本为${fm(OPTIMIZED_COST)}，较当前变量成本净改善${fm(VARIABLE_NET)}；低量市场退出仓发可避免固定运营费${fm(FIXED_AVOIDANCE_TOTAL)}，合计净年化收益${fm(ECONOMIC_NET)}。优先事项：①东南亚枢纽扩仓（SG/MY/TH/ID/PH）净收益${fm(sum_net(['SG','MY','TH','ID','PH']))}，但TH仅压线试投；②欧洲本地仓加密（DE/FR/GB/IT/ES/NL）净收益${fm(sum_net(['DE','FR','GB','IT','ES','NL']))}；③美国仓加深净收益${fm(sum_net(['US']))}；④中东AE/SA扩仓净收益${fm(sum_net(['AE','SA']))}；⑤VN/CA/QA/KW/OM低量退仓归并净收益${fm(sum_net(['VN','CA','QA','KW','OM']))}；⑥NO/CH先完成关税区合规评估。仓库capacity预警为{wh_warn}，需先锁定旺季库容再执行扩仓。

七、审计闭合
订单模式勾稽差0，区域合计差0，国家分级计数闭合；GMV与成本组件的多币种换算勾稽差均为0.0000。交付物含{len(wb.sheetnames)}张工作表、{formula_count}个真实Excel公式和{cached}个OOXML缓存，缓存回读零误差，8条边界判例全部通过。"""

steps=[
 "锁定空间与币种口径：以滚动12个月为目的国订单窗口，区分区域、关税区、币种、海外仓发和跨境直发；USD为主口径，固定汇率表为唯一折算依据。",
 "还原订单分布：逐月汇总21国订单、仓发、直发、件数、GMV原币和GMVUSD，验证订单=仓发+直发、区域合计=总订单、行级换算差=0。",
 "计算集中度与分级：按国家订单份额计算CR1/CR3/CR5与HHI；用订单量和活跃月数执行A/B/C/D分级，单独复核600/1200单与10/11活跃月边界。",
 "复算履约覆盖：以海外仓服务矩阵、覆盖半径、同关税区标记和现有仓发订单还原本地仓发、跨关税区区域仓发与跨境直发结构。",
 "复算线路经济性：从组件级多币种底表汇总直发/仓发成本USD/单、节约额、成本优势率、时效、距离和单位成本结构，执行3%门槛与压线复核带。",
 "判定目标结构与优化机会：按覆盖、单量、成本门槛生成推荐模式和目标仓发份额，量化扩仓/退仓订单、变量净差、固定费避免、净年化收益与capacity预警。",
 "复核边界与输出报告：逐条核验TH/VN压线、QA/KW/OM长尾、GB/NO/CH/CA/SG-MY关税区归类，形成可审计工作簿并完成计数、成本、距离、多币种勾稽。",
]

rubrics=[
 ["订单空间分布还原完整","覆盖21个目的国、12个月、3个区域、海外仓发/跨境直发双模式；总订单、仓发、直发、件数、GMV原币和GMVUSD均可从附件02逐行复算","空间分布是后续仓网判断的底表，缺月任一月、国家或模式都会破坏分布口径","附件02订单月度明细、交付物空间分布还原/口径与源数据",f"总订单{TOTAL_ORDERS}单、仓发{TOTAL_CUR_WH}单、直发{TOTAL_CUR_DIRECT}单、件数{TOTAL_UNITS}件，计数容差±0","允许调整国家排序和列顺序，但国家、月份、币种、关税区、模式字段必须齐全","只按区域给三块汇总数、不还原国家×月度×模式——空间分布不完整"],
 ["集中度指标计算正确","CR1/CR3/CR5和HHI必须使用同一总订单分母，订单量排名正确，百分比保留6位小数","集中度反映单极依赖与市场分散程度，分母或排序错误会误导网络投资优先级","附件01指标口径、交付物国家分级集中度",f"CR1={pct6(CR1)}、CR3={pct6(CR3)}、CR5={pct6(CR5)}、HHI={pct6(HHI)}，容差±0.000001个百分点","允许补充CR10或熵指数，但不得替代CR1/CR3/CR5/HHI","用GMV代替订单量、混用分母、只给排名不给集中度——指标口径错误"],
 ["区域分级与长尾判定正确","A/B/C/D四级同时看年订单量与活跃月数；600/1200单、10/11活跃月边界必须按规则处理","分级决定培育、扩仓和退仓策略，长尾阈值与仓发单量门槛不能混用","附件01分级与判定规则、附件05长尾复核流程、交付物国家分级集中度",f"分级为A核心{GRADE_CNT['A核心']}国、B成长{GRADE_CNT['B成长']}国、C培育{GRADE_CNT['C培育']}国、D长尾{GRADE_CNT['D长尾']}国；QA恰600单仍属C培育，容差±0国","允许用等价等级名称，但必须保留阈值语义和QA/KW/OM判例","把600单误判为长尾、把1200仓发门槛当统计长尾、漏看活跃月数——分级错误"],
 ["海外仓覆盖与仓发/直发结构还原正确","区分同关税区本地仓发、跨关税区区域仓发和跨境直发；当前仓发占比、目标仓发占比和模式计数必须闭合","海外仓覆盖不是简单有无仓，关税区和可操作覆盖决定履约性质","附件02国家主数据、附件03覆盖矩阵、交付物仓发直发覆盖",f"当前仓发{TOTAL_CUR_WH}单（{pct6(D(TOTAL_CUR_WH)/D(TOTAL_ORDERS))}）、目标仓发{TOTAL_TARGET_WH}单（{pct6(D(TOTAL_TARGET_WH)/D(TOTAL_ORDERS))}），容差±0单","允许将区域仓发细分展示，但仓发+直发必须等于总订单","把地理距离近就当作本地仓发、漏掉跨关税区属性或模式计数不闭合——覆盖结构错误"],
 ["跨境线路成本复算正确","每条国家×模式线路须从4个成本组件汇总USD/单；原币金额按固定汇率折USD，组件级换算差为0","成本优势率只能由组件级成本复算，直接引用汇总价会掩盖报价币种和清关成本","附件04线路成本组件/汇率表、交付物线路成本距离/多币种勾稽",f"实际履约成本${fm(ACTUAL_COST)}、全直发基准${fm(BASELINE_COST)}、目标变量成本${fm(OPTIMIZED_COST)}，金额容差±0.01；组件换算差0.0000","允许增加成本组件维度，但不得改变4组件闭合与固定汇率","用单一人民币成本、漏计转仓清关、直接把附件目标成本当结果——成本复算错误"],
 ["距离与时效结构分析正确","按订单量加权计算当前、全直发和目标平均距离，并拆分仓发/直发单均成本与平均距离","履约网络优化的核心是成本—距离—时效联合结构，单看成本会误判远距离直发价值","附件04线路距离时效、交付物线路成本距离",f"当前{float(AVG_KM_ACTUAL):,.2f}km、全直发{float(AVG_KM_BASELINE):,.2f}km、目标{float(AVG_KM_TARGET):,.2f}km；仓发单均${MODE_STATS['海外仓发']['avg_cost']:.2f}/{float(MODE_STATS['海外仓发']['avg_km']):,.2f}km、直发${MODE_STATS['跨境直发']['avg_cost']:.2f}/{float(MODE_STATS['跨境直发']['avg_km']):,.2f}km，容差±0.01","允许补充时效提升天数，但距离加权分母必须为订单量","简单平均国家距离、用仓库间距离替代订单距离或不区分模式——距离结构错误"],
 ["直发/仓发分界与压线判例正确","仓发适用必须同时看可操作覆盖、年订单量≥1200、成本优势率≥3.000000%；2.900000%~3.100000%为压线复核带","边界判例决定规则是否被机械套用，四舍五入展示不能替代6位精度判定","附件01规则、附件05EDGE-01/02、交付物边界判例复核",f"TH优势率{pct6(CSTATS['TH']['advantage'])}为压线通过、VN为{pct6(CSTATS['VN']['advantage'])}压线未通过；8条判例全通过，容差±0","允许增加燃油/汇率敏感性，但阈值方向和压线语义不得改变","把VN四舍五入后判通过、把TH压线当普通扩仓或忽略覆盖前提——边界判定错误"],
 ["关税区归类正确","GB=UK-CU、NO/CH分别为NO-CU/CH-CU、CA≠US-CU、SG→MY仍跨关税区；区域分类不得替代关税区","关税区决定清关成本、仓发性质和覆盖合规，是跨境题与国内分布题的核心差异","附件05关税区映射、交付物边界判例复核/仓发直发覆盖","EDGE-05~08全部通过；NO/CH类型为关税区合规评估，容差±0","允许补充更多国家映射，但不得将GB、NO、CH、CA归入错误关税区","按地理欧洲/北美粗归类、把新加坡到马来西亚当国内配送——关税区错误"],
 ["网络优化机会与capacity判断正确","量化扩仓/退仓订单、变量净差、低量固定费避免、净年化收益和仓库容量预警；建议必须落到国家/仓库","网络优化要从空间分布转化为可执行仓网动作，空泛建议无法指导履约规划","附件03海外仓capacity、交付物优化机会清单/仓发直发覆盖",f"扩仓{EXPANSION_ORDERS}单、退仓{CONTRACTION_ORDERS}单、变量净差${fm(VARIABLE_NET)}、固定费避免${fm(FIXED_AVOIDANCE_TOTAL)}、净年化收益${fm(ECONOMIC_NET)}、预警仓{CAPACITY_WARNING_COUNT}个，容差±0/±0.01","允许采用分批实施排序，但量化口径和容量预警必须保留","只写“增加海外仓”不给国家、订单、收益或capacity——优化机会不足"],
 ["可审计报告、勾稽与跨境洞察（加分项）","报告需含真实公式、源数据快照、边界复核、多币种勾稽和闭合校验；洞察应引用具体国家、订单、成本或距离数字","加分项考察是否能产出审计级底稿，并把跨境空间结构转化为网络治理洞察","交付物全簿、附件05闭合验收、tmp/stats.json",f"公式{formula_count}个、OOXML缓存{cached}个、回读误差0、多币种勾稽差0.0000；金额USD2位、组件4位、百分比6位","允许增加敏感性场景或地图可视化，但必须保持数字可追溯","只贴静态结果、无公式/源数据快照、勾稽差非零或建议脱离实算数字——不构成加分"],
]

spec={
 "tid":TID,"s2":"履约网络规划工作流","s3":"分析订单空间分布","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"9年跨境供应链分析、履约网络规划与海外仓运营经验，主导过东南亚、欧美、中东多站点订单空间分布、仓发/直发结构、跨境线路成本、关税区归类、多币种折算和海外仓capacity评估；熟悉CRn/HHI集中度、区域分级、长尾单量判定、3%仓发经济门槛与压线复核，能够把国家×月度×模式底表转化为可审计的海外仓网络优化报告。",
 "prompt":prompt,
 "attach_list":"附件01_跨境订单空间分布口径与规则.xlsx；附件02_跨境订单国家月度明细.xlsx；附件03_海外仓覆盖与capacity参数.xlsx；附件04_跨境线路成本距离与汇率.xlsx；附件05_边界判例与关税区归类台账.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为跨境订单空间分布不是单一订单汇总。附件01固化空间分布、集中度、区域分级、长尾、仓发门槛、压线复核和capacity口径；附件02提供21国×12个月订单、仓发/直发、件数、GMV原币、汇率和活跃标记；附件03提供海外仓覆盖半径、服务矩阵、capacity、扩仓候选与低量市场固定费；附件04提供组件级多币种线路成本、距离、时效和固定汇率；附件05提供直发/仓发压线、长尾单量和关税区归类判例。缺任一附件，空间分布、成本距离、网络优化或边界判定均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":f"跨境订单空间分布与海外仓网络优化报告.xlsx（deliverables/，{len(wb.sheetnames)}个工作表：分析总览/空间分布还原/国家分级集中度/线路成本距离/仓发直发覆盖/优化机会清单/边界判例复核/多币种勾稽/口径与源数据，真实公式含OOXML缓存）",
 "long_attach2":"交付物含9张工作表：总览汇总订单、GMV、集中度、仓发占比、成本距离、净收益和闭合状态；空间分布表还原21国订单、仓发/直发、GMV与份额；分级表计算CR1/CR3/CR5、HHI和A/B/C/D分级；成本距离表从组件级成本复算线路经济性并按区域/模式加权；覆盖表判定推荐模式、目标份额、扩仓/退仓与capacity；机会表量化网络优化收益；边界表复核8条压线/长尾/关税区判例；币种表闭合18币种GMV与成本换算；源数据表保留订单、组件、线路、仓库和汇率快照。该底稿是海外仓网络评审、低量市场归并和线路降本的执行依据，压缩会丢失审计链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"供应链分析师"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text=ability_options.replace("|||","\\|\\|\\|")
task_md=f'''---
title: 分析订单空间分布 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 分析订单空间分布 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 履约网络规划工作流 |
| 三级Skill | 分析订单空间分布 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby跨境业务订单空间分布。窗口为{WINDOW_START}至{WINDOW_END}滚动12个月，覆盖东南亚、欧美、中东21个目的国。任务链路为订单空间分布还原→集中度与区域分级→海外仓发/跨境直发覆盖→组件级多币种线路成本与距离结构→海外仓网络优化机会→边界判例与审计闭合。

## 与 T3 区隔

- T3（7709037445800038198）是国内全渠道订单年度空间分布，核心是本土仓网与国内区域。
- 本题是**跨境订单+海外仓覆盖视角**，覆盖东南亚/欧美/中东，包含本地仓发、跨关税区区域仓发与跨境直发。
- 本题使用原币+USD主口径+CNY管理对照的多币种成本口径，包含关税区归类；T3不涉及这些跨境要素。
- 本题边界判例为TH/VN直发仓发成本压线、QA/KW/OM长尾单量不足、GB/NO/CH/CA/SG-MY关税区归类。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用 wave62 brief 的 P1 组一契约；`ability_pick=[0,1,2,3,4]`。能力串保持原文后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 订单：{TOTAL_ORDERS:,}单；件数：{TOTAL_UNITS:,}件；GMV：${fm(TOTAL_GMV_USD)} / ¥{fm(TOTAL_GMV_CNY)}。
- 区域：{region_txt}。
- 集中度：CR1/CR3/CR5={pct6(CR1)}/{pct6(CR3)}/{pct6(CR5)}；HHI={pct6(HHI)}。
- 分级：{grade_txt}。
- 覆盖：当前仓发{TOTAL_CUR_WH:,}单（{pct6(D(TOTAL_CUR_WH)/D(TOTAL_ORDERS))}），目标仓发{TOTAL_TARGET_WH:,}单（{pct6(D(TOTAL_TARGET_WH)/D(TOTAL_ORDERS))}）。
- 成本：实际${fm(ACTUAL_COST)}，全直发基准${fm(BASELINE_COST)}，目标变量成本${fm(OPTIMIZED_COST)}，净年化收益${fm(ECONOMIC_NET)}。
- 距离：当前{float(AVG_KM_ACTUAL):,.2f}km，全直发{float(AVG_KM_BASELINE):,.2f}km，目标{float(AVG_KM_TARGET):,.2f}km。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差。

## 产物清单

- `attachments/`（5）：附件01_跨境订单空间分布口径与规则.xlsx、附件02_跨境订单国家月度明细.xlsx、附件03_海外仓覆盖与capacity参数.xlsx、附件04_跨境线路成本距离与汇率.xlsx、附件05_边界判例与关税区归类台账.xlsx
- `deliverables/`（1）：跨境订单空间分布与海外仓网络优化报告.xlsx（真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 分析订单空间分布 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 分析订单空间分布

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 履约网络规划工作流 |
| 三级Skill | 分析订单空间分布 |
| 场景 | 跨境订单空间分布：东南亚/欧美/中东、海外仓覆盖、直发/仓发分界、多币种成本距离结构 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：还原订单空间分布口径、计算集中度与区域分级、分析履约成本与距离结构、识别网络优化机会、输出可审计分析报告。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 分析窗口：{WINDOW_START}至{WINDOW_END}滚动12个月；基准日{AS_OF.isoformat()}。
- 目的国：21国；区域：东南亚/欧美/中东；币种：{len(CURRENCY_ORDER)}币种（含成本组件CNY）。
- 履约视角：海外仓发与跨境直发；仓发再区分同关税区本地仓发和跨关税区区域仓发。
- 仓发门槛：可操作覆盖=1、年订单量≥1200、成本优势率≥3.000000%；2.900000%~3.100000%压线复核。
- 长尾边界：年订单量恰600不是统计长尾，但低于1200仓发门槛；少于600或活跃月少于10为D长尾。

## 与 T3 的实质区隔

T3（7709037445800038198）是国内全渠道订单年度空间分布，关注国内省份/城市/渠道与本土仓网。本题是跨境业务订单空间分布，关注目的国、关税区、币种、海外仓覆盖、仓发/直发模式、跨境线路履约成本与距离结构。本题必须使用多币种组件级成本口径并处理GB/NO/CH/CA/SG-MY关税区归类，T3不涉及这些要素。两题虽然同 meta、同三级Skill，但数据对象、成本币种、网络节点、边界判例和优化动作均实质不同。

## 关键数字（stats.json实算）

- 订单：{TOTAL_ORDERS:,}单；仓发{TOTAL_CUR_WH:,}单、直发{TOTAL_CUR_DIRECT:,}单；目标仓发{TOTAL_TARGET_WH:,}单。
- GMV：${fm(TOTAL_GMV_USD)}；管理口径¥{fm(TOTAL_GMV_CNY)}。
- 集中度：CR1/CR3/CR5={pct6(CR1)}/{pct6(CR3)}/{pct6(CR5)}；HHI={pct6(HHI)}。
- 分级：{grade_txt}。
- 成本：实际${fm(ACTUAL_COST)}，全直发基准${fm(BASELINE_COST)}，目标变量成本${fm(OPTIMIZED_COST)}，变量净差${fm(VARIABLE_NET)}，固定费避免${fm(FIXED_AVOIDANCE_TOTAL)}，净年化收益${fm(ECONOMIC_NET)}。
- 距离：当前{float(AVG_KM_ACTUAL):,.2f}km，全直发{float(AVG_KM_BASELINE):,.2f}km，目标{float(AVG_KM_TARGET):,.2f}km。
- 边界：TH优势率{pct6(CSTATS['TH']['advantage'])}压线通过；VN优势率{pct6(CSTATS['VN']['advantage'])}压线未通过；QA恰{CSTATS['QA']['orders']}单但低于仓发门槛。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_跨境订单空间分布口径与规则.xlsx、附件02_跨境订单国家月度明细.xlsx、附件03_海外仓覆盖与capacity参数.xlsx、附件04_跨境线路成本距离与汇率.xlsx、附件05_边界判例与关税区归类台账.xlsx
- deliverables/：跨境订单空间分布与海外仓网络优化报告.xlsx（{len(wb.sheetnames)}表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir=os.path.join(ROOT,"docs","tasks"); os.makedirs(doc_dir,exist_ok=True)
doc_path=os.path.join(doc_dir,f"{TID}.md")
open(doc_path,"w",encoding="utf-8").write(doc_md)

BANNED=['朵'+'芽','Do'+'oya','do'+'oya','乐'+'购'+'优'+'品']
def scan_forbidden():
    hits=[]; paths=[]
    for base,dirs,files in os.walk(PKG):
        dirs[:]=[d for d in dirs if d!='__pycache__']
        for fn in files: paths.append(os.path.join(base,fn))
    if os.path.exists(doc_path): paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith('.xlsx'):
            with zipfile.ZipFile(p) as z:
                text='\n'.join(z.read(n).decode('utf-8','ignore') for n in z.namelist() if n.endswith('.xml'))
        else:
            text=open(p,encoding='utf-8',errors='ignore').read()
        for word in BANNED:
            if word in text: hits.append((os.path.relpath(p,PKG),word))
    return hits
brand_hits=scan_forbidden()
assert not brand_hits,brand_hits

stats={
 "tid":TID,"generated_date":TODAY,"window_start":WINDOW_START,"window_end":WINDOW_END,"as_of":AS_OF.isoformat(),
 "country_total":len(COUNTRIES),"month_count":12,"order_currency_total":ORDER_CURRENCY_TOTAL,"currency_total":len(CURRENCY_ORDER),"order_row_count":len(ORDER_ROWS),"lane_component_count":len(LANE_COMPONENTS),
 "total_orders":TOTAL_ORDERS,"total_units":TOTAL_UNITS,"total_gmv_usd":float(TOTAL_GMV_USD),"total_gmv_cny":float(TOTAL_GMV_CNY),
 "region_stats":{r:dict(orders=REGION_STATS[r]["orders"],share=float(REGION_STATS[r]["share"]),share_pct6=pct6(REGION_STATS[r]["share"]),gmv_usd=float(REGION_STATS[r]["gmv_usd"]),actual_cost=float(REGION_STATS[r]["actual_cost"]),baseline_cost=float(REGION_STATS[r]["baseline_cost"]),saving=float(REGION_STATS[r]["saving"]),avg_cost=float(REGION_STATS[r]["avg_cost"]),avg_km=float(REGION_STATS[r]["avg_km"])) for r in REGION_ORDER},
 "top5_countries":[dict(code=c,name=CSTATS[c]["name"],orders=CSTATS[c]["orders"],share=float(CSTATS[c]["order_share"])) for c in SORTED_CODES[:5]],
 "concentration":dict(cr1=float(CR1),cr3=float(CR3),cr5=float(CR5),hhi=float(HHI),cr1_pct6=pct6(CR1),cr3_pct6=pct6(CR3),cr5_pct6=pct6(CR5),hhi_pct6=pct6(HHI)),
 "grade_counts":dict(GRADE_CNT),"grade_pct6":GRADE_PCT,
 "current_wh_orders":TOTAL_CUR_WH,"current_direct_orders":TOTAL_CUR_DIRECT,"target_wh_orders":TOTAL_TARGET_WH,"target_direct_orders":TOTAL_TARGET_DIRECT,
 "current_wh_share":float(D(TOTAL_CUR_WH)/D(TOTAL_ORDERS)),"target_wh_share":float(D(TOTAL_TARGET_WH)/D(TOTAL_ORDERS)),"shares_pct6":RESULT_PCT,
 "actual_cost_usd":float(ACTUAL_COST),"baseline_cost_usd":float(BASELINE_COST),"optimized_variable_cost_usd":float(OPTIMIZED_COST),
 "variable_net_usd":float(VARIABLE_NET),"fixed_avoidance_usd":float(FIXED_AVOIDANCE_TOTAL),"economic_net_usd":float(ECONOMIC_NET),
 "expansion_orders":EXPANSION_ORDERS,"contraction_orders":CONTRACTION_ORDERS,"expansion_variable_savings_usd":float(EXPANSION_VARIABLE_SAVINGS),"contraction_variable_delta_usd":float(CONTRACTION_VARIABLE_DELTA),
 "avg_cost_actual":float(AVG_COST_ACTUAL),"avg_cost_baseline":float(AVG_COST_BASELINE),"avg_cost_optimized":float(AVG_COST_OPTIMIZED),
 "avg_km_actual":float(AVG_KM_ACTUAL),"avg_km_baseline":float(AVG_KM_BASELINE),"avg_km_target":float(AVG_KM_TARGET),
 "mode_stats":{m:dict(orders=v["orders"],cost=float(v["cost"]),distance_work=v["dist"],avg_cost=float(v["avg_cost"]),avg_km=float(v["avg_km"])) for m,v in MODE_STATS.items()},
 "warehouse_stats":{wid:dict(current=WAREHOUSE_STATS[wid]["current"],target=WAREHOUSE_STATS[wid]["target"],capacity=WAREHOUSE_STATS[wid]["capacity"],current_util=float(WAREHOUSE_STATS[wid]["current_util"]),target_util=float(WAREHOUSE_STATS[wid]["target_util"]),status=WAREHOUSE_STATS[wid]["status"]) for wid in WAREHOUSE_STATS},
 "capacity_warning_count":CAPACITY_WARNING_COUNT,
 "country_summary":{code:country_export(CSTATS[code]) for code in SORTED_CODES},
 "boundary_cases":{"TH_advantage":float(CSTATS["TH"]["advantage"]),"VN_advantage":float(CSTATS["VN"]["advantage"]),"QA_orders":CSTATS["QA"]["orders"],"KW_orders":CSTATS["KW"]["orders"],"OM_orders":CSTATS["OM"]["orders"],"edge_pass_count":8},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, USD 2dp; components 4dp","brand_scan_hits":brand_hits}
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","orders":TOTAL_ORDERS,"gmv_usd":float(TOTAL_GMV_USD),"current_wh_orders":TOTAL_CUR_WH,"target_wh_orders":TOTAL_TARGET_WH,"economic_net_usd":float(ECONOMIC_NET)},ensure_ascii=False))
