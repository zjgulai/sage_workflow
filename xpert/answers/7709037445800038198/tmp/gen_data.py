#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037445800038198 国内全渠道订单年度空间分布还原与履约网络审计。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter, defaultdict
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

TID = "7709037445800038198"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
PERIOD_START = date(2025, 11, 1)
PERIOD_END = date(2026, 10, 31)
DATA_FREEZE = date(2026, 11, 15)
CHANNELS = ["天猫", "京东", "抖音", "拼多多", "私域"]
WAREHOUSES = ["华东仓", "华北仓", "华南仓", "西南仓"]
GRADES = ["核心区域", "重点区域", "培育区域", "长尾区域"]
DISTANCE_BANDS = ["≤500km", "501-1000km", "1001-1500km", ">1500km"]
REMOTE_LONGTAIL_PROVINCES = ["新疆", "甘肃", "宁夏", "青海", "西藏"]
OVERLAP_TOLERANCE = Decimal("0.30")
REMOTE_LANE_SAVING = Decimal("0.80")
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def q2(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def q6(x): return D(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)
def pct6(x): return f"{(D(x)*100).quantize(Decimal('0.000001'), rounding=ROUND_HALF_UP)}%"
def fnum(x): return float(x)

# 年度还原后的省级订单总量。数据为题目输入资产，后续所有统计均由其计算。
PROVINCE_TOTALS = {
    "广东":139000,"江苏":108200,"浙江":102300,"山东":82400,"上海":74500,"北京":69600,
    "四川":62600,"河南":60500,"湖北":55100,"福建":51200,"湖南":47800,"安徽":45820,
    "河北":42900,"重庆":35000,"陕西":37560,"广西":28500,"云南":26000,"辽宁":25000,
    "江西":24000,"贵州":20000,"山西":19000,"黑龙江":16000,"天津":15000,"内蒙古":13000,
    "吉林":12520,"新疆":10000,"甘肃":9000,"海南":8000,"宁夏":5000,"青海":4000,"西藏":2500,
}
MACRO_REGION = {
    "上海":"华东","江苏":"华东","浙江":"华东","安徽":"华东","福建":"华东","江西":"华东","山东":"华东",
    "广东":"华南","广西":"华南","海南":"华南",
    "北京":"华北","天津":"华北","河北":"华北","山西":"华北","内蒙古":"华北",
    "河南":"华中","湖北":"华中","湖南":"华中",
    "重庆":"西南","四川":"西南","贵州":"西南","云南":"西南","西藏":"西南",
    "陕西":"西北","甘肃":"西北","青海":"西北","宁夏":"西北","新疆":"西北",
    "辽宁":"东北","吉林":"东北","黑龙江":"东北",
}
# 各渠道在每千单中的结构权重；按省份取整后以天猫补差，确保省级合计闭合。
CHANNEL_WEIGHTS_PER_MILLE = {
    "华东":{"天猫":350,"京东":250,"抖音":180,"拼多多":140,"私域":80},
    "华南":{"天猫":300,"京东":220,"抖音":240,"拼多多":160,"私域":80},
    "华北":{"天猫":310,"京东":280,"抖音":170,"拼多多":150,"私域":90},
    "华中":{"天猫":320,"京东":230,"抖音":200,"拼多多":160,"私域":90},
    "西南":{"天猫":290,"京东":220,"抖音":220,"拼多多":170,"私域":100},
    "西北":{"天猫":270,"京东":240,"抖音":180,"拼多多":200,"私域":110},
    "东北":{"天猫":280,"京东":260,"抖音":170,"拼多多":180,"私域":110},
}
# 仓配距离矩阵，单位 km。列序与 WAREHOUSES 一致。
DISTANCE_KM = {
"上海":(20,1150,1450,1800),"江苏":(180,900,1400,1700),"浙江":(150,1100,1250,1750),"安徽":(380,950,1150,1500),
"福建":(650,1500,650,1900),"江西":(600,1400,550,1600),"山东":(750,350,1700,1650),
"北京":(1250,120,2100,1800),"天津":(1150,20,1900,1700),"河北":(1200,150,2000,1600),"山西":(1350,450,1900,1300),"内蒙古":(1550,550,2300,1500),
"河南":(900,650,1350,1100),"湖北":(850,1050,950,950),"湖南":(950,1350,550,1100),
"广东":(1450,1900,80,1350),"广西":(1650,2100,450,1100),"海南":(1900,2400,650,1700),
"重庆":(1650,1550,1150,300),"四川":(1800,1700,1350,150),"贵州":(1700,1900,900,500),"云南":(2200,2400,1350,800),"西藏":(3900,3500,3300,2000),
"陕西":(1350,950,1600,700),"甘肃":(1800,1350,2100,850),"青海":(2300,1900,2500,1200),"宁夏":(1900,1100,2200,1000),"新疆":(3900,3200,3900,2600),
"辽宁":(1700,650,2300,2200),"吉林":(1900,950,2600,2500),"黑龙江":(2200,1250,2900,2800),
}
WAREHOUSE_MASTER = {
    "华东仓":{"city":"上海","province":"上海","base":Decimal("3.20"),"rate":Decimal("0.0060"),"capacity":430000,"status":"启用"},
    "华北仓":{"city":"天津","province":"天津","base":Decimal("3.00"),"rate":Decimal("0.0062"),"capacity":380000,"status":"启用"},
    "华南仓":{"city":"广州","province":"广东","base":Decimal("3.10"),"rate":Decimal("0.0058"),"capacity":300000,"status":"启用"},
    "西南仓":{"city":"成都","province":"四川","base":Decimal("2.90"),"rate":Decimal("0.0064"),"capacity":260000,"status":"启用"},
}
CHANNEL_SURCHARGE = {"天猫":Decimal("0.30"),"京东":Decimal("0.50"),"抖音":Decimal("0.40"),"拼多多":Decimal("0.20"),"私域":Decimal("0.60")}
REMOTE_TIER = {p:("普通",Decimal("0.00")) for p in PROVINCE_TOTALS}
for p in ["甘肃","内蒙古","黑龙江","海南"]: REMOTE_TIER[p] = ("远端",Decimal("1.20"))
for p in ["新疆","青海","宁夏"]: REMOTE_TIER[p] = ("偏远",Decimal("3.50"))
REMOTE_TIER["西藏"] = ("高偏远",Decimal("6.00"))
MACRO_PRIMARY = {"华东":"华东仓","华北":"华北仓","东北":"华北仓","华南":"华南仓","华中":"华东仓","西南":"西南仓","西北":"西南仓"}
PRIMARY_WAREHOUSE = {p:MACRO_PRIMARY[MACRO_REGION[p]] for p in PROVINCE_TOTALS}
PRIMARY_WAREHOUSE.update({"山东":"华北仓","河南":"华北仓","湖北":"华东仓","湖南":"华南仓"})
CURRENT_WAREHOUSE = dict(PRIMARY_WAREHOUSE)
# 双仓覆盖重叠区。未列明省份为单一覆盖。
OVERLAP_ELIGIBLE = {
    "安徽":["华东仓","华北仓"],
    "福建":["华东仓","华南仓"],
    "江西":["华东仓","华南仓"],
    "湖北":["华东仓","华南仓"],
    "湖南":["华南仓","西南仓"],
    "河南":["华北仓","西南仓"],
    "陕西":["华北仓","西南仓"],
    "贵州":["华南仓","西南仓"],
}
# 地址修正：仓配/转运地址误归属，订单仍已在错误省份入账。
MISROUTE_CASES = [
    ("C-001","天猫","上海","江苏",800,"退货重入仓地址误作收货省"),
    ("C-002","天猫","天津","河北",650,"天津转运中心地址误归属"),
    ("C-003","京东","四川","重庆",520,"成都仓售后重发地址误归属"),
    ("C-004","抖音","上海","浙江",430,"集货仓映射到仓所在省"),
    ("C-005","拼多多","广东","广西",380,"广州分拨中心地址误归属"),
    ("C-006","私域","四川","云南",260,"客服代填仓库所在地"),
    ("C-007","天猫","天津","北京",300,"北京订单经天津仓中转误归属"),
]
# 未识别订单：原始省份为空，依据城市、邮编或经纬度证据补充分配。
UNMAPPED_CASES = [
    ("C-008","京东","湖北",240,"城市标准名+邮编补全"),
    ("C-009","抖音","湖南",210,"城市标准名+手机号归属地复核"),
    ("C-010","拼多多","河南",180,"县域别名映射补全"),
    ("C-011","私域","福建",90,"会员注册地址交叉核验"),
    ("C-012","天猫","新疆",120,"兵团地址标准化"),
    ("C-013","京东","西藏",80,"藏区拼音地名标准化"),
    ("C-014","拼多多","青海",60,"自治州地址补全"),
]

# ---------- 数据计算 ----------
PROVINCES = sorted(PROVINCE_TOTALS, key=lambda p: (-PROVINCE_TOTALS[p], p))
TOTAL_ORDERS = sum(PROVINCE_TOTALS.values())
assert len(PROVINCE_TOTALS) == 31 and len(PROVINCES) == 31

RESTORED_CHANNEL_ORDERS = {}
for p, total in PROVINCE_TOTALS.items():
    weights = CHANNEL_WEIGHTS_PER_MILLE[MACRO_REGION[p]]
    assert sum(weights.values()) == 1000
    vals = {c:int((D(total)*D(weights[c])/D(1000)).quantize(Decimal("1"), rounding=ROUND_HALF_UP)) for c in CHANNELS}
    vals["天猫"] += total - sum(vals.values())
    assert sum(vals.values()) == total and min(vals.values()) > 0
    RESTORED_CHANNEL_ORDERS[p] = vals

transfer_in = defaultdict(int)
transfer_out = defaultdict(int)
unmapped_alloc = defaultdict(int)
raw_orders = {p:{c:RESTORED_CHANNEL_ORDERS[p][c] for c in CHANNELS} for p in PROVINCE_TOTALS}
for case_id, channel, source, target, count, reason in MISROUTE_CASES:
    raw_orders[source][channel] += count
    raw_orders[target][channel] -= count
    transfer_out[(source,channel)] += count
    transfer_in[(target,channel)] += count
for case_id, channel, target, count, reason in UNMAPPED_CASES:
    raw_orders[target][channel] -= count
    unmapped_alloc[(target,channel)] += count

ORDER_ROWS = []
for p in PROVINCES:
    for c in CHANNELS:
        key = f"{p}|{c}"
        row = {
            "key":key,"province":p,"macro":MACRO_REGION[p],"channel":c,
            "raw":raw_orders[p][c],"in":transfer_in[(p,c)],"out":transfer_out[(p,c)],"unmapped":unmapped_alloc[(p,c)],
        }
        row["restored"] = row["raw"] + row["in"] - row["out"] + row["unmapped"]
        row["net_correction"] = row["in"] - row["out"] + row["unmapped"]
        assert row["restored"] == RESTORED_CHANNEL_ORDERS[p][c]
        assert row["raw"] >= 0
        ORDER_ROWS.append(row)
assert len(ORDER_ROWS) == 155
RAW_TOTAL = sum(r["raw"] for r in ORDER_ROWS)
TRANSFER_IN_TOTAL = sum(r["in"] for r in ORDER_ROWS)
TRANSFER_OUT_TOTAL = sum(r["out"] for r in ORDER_ROWS)
UNMAPPED_TOTAL = sum(r["unmapped"] for r in ORDER_ROWS)
RESTORED_TOTAL = sum(r["restored"] for r in ORDER_ROWS)
assert RESTORED_TOTAL == TOTAL_ORDERS
assert TRANSFER_IN_TOTAL == TRANSFER_OUT_TOTAL
assert RAW_TOTAL + TRANSFER_IN_TOTAL - TRANSFER_OUT_TOTAL + UNMAPPED_TOTAL == RESTORED_TOTAL
assert len(MISROUTE_CASES) + len(UNMAPPED_CASES) == 14

WAREHOUSE_INDEX = {w:i for i,w in enumerate(WAREHOUSES)}
def wh_distance(province, warehouse): return DISTANCE_KM[province][WAREHOUSE_INDEX[warehouse]]
def logistic_unit_cost(province, warehouse):
    master = WAREHOUSE_MASTER[warehouse]
    return master["base"] + D(wh_distance(province,warehouse)) * master["rate"] + REMOTE_TIER[province][1]
def eligibility(province):
    if province in OVERLAP_ELIGIBLE: return list(OVERLAP_ELIGIBLE[province])
    return [CURRENT_WAREHOUSE[province]]
def grade_of_share(share):
    if share >= Decimal("0.05"): return "核心区域"
    if share >= Decimal("0.03"): return "重点区域"
    if share >= Decimal("0.01"): return "培育区域"
    return "长尾区域"
def distance_band(distance):
    if distance <= 500: return "≤500km"
    if distance <= 1000: return "501-1000km"
    if distance <= 1500: return "1001-1500km"
    return ">1500km"

COST_ROWS = []
for r in ORDER_ROWS:
    p, c, n = r["province"], r["channel"], r["restored"]
    wh = CURRENT_WAREHOUSE[p]
    dist = wh_distance(p,wh)
    master = WAREHOUSE_MASTER[wh]
    remote_fee = REMOTE_TIER[p][1]
    channel_fee = CHANNEL_SURCHARGE[c]
    distance_unit = D(dist) * master["rate"]
    unit_total = master["base"] + distance_unit + remote_fee + channel_fee
    base_amt = q2(D(n) * master["base"])
    dist_amt = q2(D(n) * distance_unit)
    remote_amt = q2(D(n) * remote_fee)
    channel_amt = q2(D(n) * channel_fee)
    total_amt = base_amt + dist_amt + remote_amt + channel_amt
    COST_ROWS.append(dict(r, warehouse=wh, distance=dist, base_unit=master["base"], rate=master["rate"],
        distance_unit=distance_unit, remote_unit=remote_fee, channel_unit=channel_fee, unit_total=unit_total,
        base_amount=base_amt,distance_amount=dist_amt,remote_amount=remote_amt,channel_amount=channel_amt,
        total_amount=total_amt,order_km=n*dist,band=distance_band(dist),
        remote_longtail="远程长尾" if p in REMOTE_LONGTAIL_PROVINCES else "非远程长尾"))

TOTAL_COST = sum((r["total_amount"] for r in COST_ROWS), Decimal("0.00"))
TOTAL_BASE_COST = sum((r["base_amount"] for r in COST_ROWS), Decimal("0.00"))
TOTAL_DISTANCE_COST = sum((r["distance_amount"] for r in COST_ROWS), Decimal("0.00"))
TOTAL_REMOTE_COST = sum((r["remote_amount"] for r in COST_ROWS), Decimal("0.00"))
TOTAL_CHANNEL_COST = sum((r["channel_amount"] for r in COST_ROWS), Decimal("0.00"))
TOTAL_ORDER_KM = sum(r["order_km"] for r in COST_ROWS)
assert TOTAL_BASE_COST + TOTAL_DISTANCE_COST + TOTAL_REMOTE_COST + TOTAL_CHANNEL_COST == TOTAL_COST
AVG_COST_PER_ORDER = TOTAL_COST / D(RESTORED_TOTAL)
AVG_DISTANCE = D(TOTAL_ORDER_KM) / D(RESTORED_TOTAL)

province_cost = defaultdict(lambda: {"cost":Decimal("0.00"),"order_km":0})
for r in COST_ROWS:
    province_cost[r["province"]]["cost"] += r["total_amount"]
    province_cost[r["province"]]["order_km"] += r["order_km"]

PROVINCE_ROWS = []
cum = 0
for idx,p in enumerate(PROVINCES,1):
    orders = PROVINCE_TOTALS[p]
    share = D(orders)/D(TOTAL_ORDERS)
    cum += orders
    grade = grade_of_share(share)
    boundary = "压线" if share in (Decimal("0.05"),Decimal("0.03"),Decimal("0.01")) else "无压线"
    cost = province_cost[p]["cost"]
    order_km = province_cost[p]["order_km"]
    PROVINCE_ROWS.append({
        "rank":idx,"province":p,"macro":MACRO_REGION[p],"orders":orders,"share":share,"cum_orders":cum,
        "cum_share":D(cum)/D(TOTAL_ORDERS),"grade":grade,"boundary":boundary,
        "current_wh":CURRENT_WAREHOUSE[p],"primary_wh":PRIMARY_WAREHOUSE[p],
        "cost":cost,"order_km":order_km,"avg_distance":D(order_km)/D(orders),
        "avg_cost":cost/D(orders),"remote_tier":REMOTE_TIER[p][0],"share_sq":share*share,
    })

shares_sorted = [r["share"] for r in PROVINCE_ROWS]
CR1 = shares_sorted[0]
CR3 = sum(shares_sorted[:3], Decimal("0"))
CR5 = sum(shares_sorted[:5], Decimal("0"))
CR10 = sum(shares_sorted[:10], Decimal("0"))
HHI = sum((r["share_sq"] for r in PROVINCE_ROWS), Decimal("0"))
HHI10000 = HHI * D(10000)
GRADE_STATS = {}
for g in GRADES:
    rows = [r for r in PROVINCE_ROWS if r["grade"] == g]
    GRADE_STATS[g] = {"count":len(rows),"orders":sum(r["orders"] for r in rows),"cost":sum((r["cost"] for r in rows),Decimal("0.00"))}
assert [GRADE_STATS[g]["count"] for g in GRADES] == [7,7,11,6]
assert [r for r in PROVINCE_ROWS if r["boundary"] == "压线"] and {r["province"] for r in PROVINCE_ROWS if r["boundary"] == "压线"} == {"四川","陕西","吉林"}

CHANNEL_STATS = {}
for c in CHANNELS:
    rows = [r for r in COST_ROWS if r["channel"] == c]
    orders = sum(r["restored"] for r in rows)
    cost = sum((r["total_amount"] for r in rows),Decimal("0.00"))
    km = sum(r["order_km"] for r in rows)
    CHANNEL_STATS[c] = {"orders":orders,"share":D(orders)/D(TOTAL_ORDERS),"cost":cost,"cost_share":cost/TOTAL_COST,
                        "avg_cost":cost/D(orders),"avg_distance":D(km)/D(orders),"order_km":km}
MACRO_REGIONS = ["华东","华南","华北","华中","西南","西北","东北"]
MACRO_STATS = {}
for rg in MACRO_REGIONS:
    rows = [r for r in PROVINCE_ROWS if r["macro"] == rg]
    orders = sum(r["orders"] for r in rows)
    cost = sum((r["cost"] for r in rows),Decimal("0.00"))
    km = sum(r["order_km"] for r in rows)
    MACRO_STATS[rg] = {"orders":orders,"share":D(orders)/D(TOTAL_ORDERS),"cost":cost,"cost_share":cost/TOTAL_COST,
                       "avg_cost":cost/D(orders),"avg_distance":D(km)/D(orders),"order_km":km}
BAND_STATS = {}
for band in DISTANCE_BANDS:
    rows = [r for r in COST_ROWS if r["band"] == band]
    orders = sum(r["restored"] for r in rows)
    cost = sum((r["total_amount"] for r in rows),Decimal("0.00"))
    BAND_STATS[band] = {"orders":orders,"share":D(orders)/D(TOTAL_ORDERS),"cost":cost,"cost_share":cost/TOTAL_COST,
                        "avg_cost":cost/D(orders) if orders else Decimal("0.00")}
REMOTE_ROWS = [r for r in COST_ROWS if r["remote_longtail"] == "远程长尾"]
REMOTE_ORDERS = sum(r["restored"] for r in REMOTE_ROWS)
REMOTE_COST = sum((r["total_amount"] for r in REMOTE_ROWS),Decimal("0.00"))
REMOTE_ORDER_KM = sum(r["order_km"] for r in REMOTE_ROWS)
REMOTE_ORDER_SHARE = D(REMOTE_ORDERS)/D(TOTAL_ORDERS)
REMOTE_COST_SHARE = REMOTE_COST/TOTAL_COST
REMOTE_INTENSITY = REMOTE_COST_SHARE / REMOTE_ORDER_SHARE
REMOTE_AVG_COST = REMOTE_COST / D(REMOTE_ORDERS)
REMOTE_AVG_DISTANCE = D(REMOTE_ORDER_KM)/D(REMOTE_ORDERS)

# 双仓覆盖归属复核。
OVERLAP_ROWS = []
for pr in PROVINCE_ROWS:
    p = pr["province"]
    elig = eligibility(p)
    costs = {w:logistic_unit_cost(p,w) for w in WAREHOUSES}
    eligible_costs = {w:costs[w] for w in elig}
    best_wh = min(WAREHOUSES, key=lambda w: (eligible_costs.get(w, Decimal("999")), WAREHOUSES.index(w)))
    if best_wh not in eligible_costs:
        best_wh = elig[0]
    best_cost = eligible_costs[best_wh]
    primary = PRIMARY_WAREHOUSE[p]
    primary_cost = costs[primary]
    saving_vs_primary = primary_cost - best_cost
    rule_wh = best_wh if saving_vs_primary > OVERLAP_TOLERANCE else primary
    current = CURRENT_WAREHOUSE[p]
    current_cost = costs[current]
    rule_cost = costs[rule_wh]
    unit_saving = current_cost - rule_cost
    deviation = "一致" if current == rule_wh else "偏差"
    annual_saving = q2(D(pr["orders"]) * unit_saving) if deviation == "偏差" and unit_saving > 0 else Decimal("0.00")
    OVERLAP_ROWS.append({**pr,"eligible":elig,"eligible_count":len(elig),"is_overlap":"是" if len(elig)>1 else "否",
        "costs":costs,"best_wh":best_wh,"best_cost":best_cost,"primary_cost":primary_cost,
        "saving_vs_primary":saving_vs_primary,"rule_wh":rule_wh,"current_cost":current_cost,"rule_cost":rule_cost,
        "unit_saving":unit_saving,"deviation":deviation,"annual_saving":annual_saving})
OVERLAP_PROVINCE_COUNT = sum(1 for r in OVERLAP_ROWS if r["is_overlap"] == "是")
OVERLAP_ORDERS = sum(r["orders"] for r in OVERLAP_ROWS if r["is_overlap"] == "是")
OVERLAP_DEVIATION_COUNT = sum(1 for r in OVERLAP_ROWS if r["deviation"] == "偏差")
RULE_ANNUAL_SAVING = sum((r["annual_saving"] for r in OVERLAP_ROWS), Decimal("0.00"))
assert OVERLAP_PROVINCE_COUNT == 8 and OVERLAP_DEVIATION_COUNT == 1
assert [r["province"] for r in OVERLAP_ROWS if r["deviation"] == "偏差"] == ["江西"]

# 仓库容量与网络优化机会。
WAREHOUSE_STATS = {}
for w in WAREHOUSES:
    rows = [r for r in COST_ROWS if r["warehouse"] == w]
    orders = sum(r["restored"] for r in rows)
    cost = sum((r["total_amount"] for r in rows),Decimal("0.00"))
    km = sum(r["order_km"] for r in rows)
    capacity = WAREHOUSE_MASTER[w]["capacity"]
    WAREHOUSE_STATS[w] = {"orders":orders,"capacity":capacity,"utilization":D(orders)/D(capacity),
        "excess":max(orders-capacity,0),"spare":max(capacity-orders,0),"cost":cost,
        "avg_cost":cost/D(orders),"order_km":km,"avg_distance":D(km)/D(orders)}
SH_EXCESS = WAREHOUSE_STATS["华东仓"]["excess"]
JIANGXI = next(r for r in OVERLAP_ROWS if r["province"] == "江西")
FUJIAN = next(r for r in OVERLAP_ROWS if r["province"] == "福建")
OP1_ORDERS = JIANGXI["orders"]
OP1_UNIT_SAVING = JIANGXI["unit_saving"]
OP1_SAVING = q2(D(OP1_ORDERS)*OP1_UNIT_SAVING)
OP2_ORDERS = min(max(SH_EXCESS-OP1_ORDERS,0), FUJIAN["orders"])
OP2_UNIT_SAVING = q2(FUJIAN["costs"]["华东仓"] - FUJIAN["costs"]["华南仓"])
OP2_SAVING = q2(D(OP2_ORDERS)*OP2_UNIT_SAVING)
OP3_ORDERS = REMOTE_ORDERS
OP3_UNIT_SAVING = REMOTE_LANE_SAVING
OP3_SAVING = q2(D(OP3_ORDERS)*OP3_UNIT_SAVING)
TOTAL_OP_SAVING = OP1_SAVING + OP2_SAVING + OP3_SAVING
assert SH_EXCESS == 31120 and OP1_ORDERS == 24000 and OP2_ORDERS == 7120
POST_WH = {}
for w in WAREHOUSES:
    delta = 0
    if w == "华东仓": delta = -OP1_ORDERS - OP2_ORDERS
    if w == "华南仓": delta = OP1_ORDERS + OP2_ORDERS
    after = WAREHOUSE_STATS[w]["orders"] + delta
    POST_WH[w] = {"delta":delta,"after":after,"capacity":WAREHOUSE_STATS[w]["capacity"],"utilization":D(after)/D(WAREHOUSE_STATS[w]["capacity"])}
assert POST_WH["华东仓"]["after"] == WAREHOUSE_STATS["华东仓"]["capacity"]
assert all(v["after"] <= v["capacity"] for v in POST_WH.values())

CLOSURE_DIFFS = {
    "order_restore_bridge":RAW_TOTAL + TRANSFER_IN_TOTAL - TRANSFER_OUT_TOTAL + UNMAPPED_TOTAL - RESTORED_TOTAL,
    "province_channel_rows":len(ORDER_ROWS) - 31*len(CHANNELS),
    "province_order_sum":sum(r["orders"] for r in PROVINCE_ROWS) - TOTAL_ORDERS,
    "grade_order_sum":sum(v["orders"] for v in GRADE_STATS.values()) - TOTAL_ORDERS,
    "channel_order_sum":sum(v["orders"] for v in CHANNEL_STATS.values()) - TOTAL_ORDERS,
    "macro_order_sum":sum(v["orders"] for v in MACRO_STATS.values()) - TOTAL_ORDERS,
    "band_order_sum":sum(v["orders"] for v in BAND_STATS.values()) - TOTAL_ORDERS,
    "warehouse_order_sum":sum(v["orders"] for v in WAREHOUSE_STATS.values()) - TOTAL_ORDERS,
    "cost_component_bridge":float(TOTAL_BASE_COST + TOTAL_DISTANCE_COST + TOTAL_REMOTE_COST + TOTAL_CHANNEL_COST - TOTAL_COST),
    "post_network_order_sum":sum(v["after"] for v in POST_WH.values()) - TOTAL_ORDERS,
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()), CLOSURE_DIFFS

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
        c.value = val
    if fmt: c.number_format = fmt
    if bold: c.font = HF if fill else Font(bold=True)
    if fill: c.fill = fill
    c.alignment = Alignment(wrap_text=True,vertical="center",horizontal="right" if fmt else "left")
    return c

def sheet_table(wb,name,title,headers,rows,widths=None,fmts=None,notes=None):
    ws = wb.create_sheet(name)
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
    raise ValueError(f"VLOOKUP missing key: {key!r}; table keys={[row[0] for row in table.rows[:8]]!r}")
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
        try:
            got=eval_excel_formula(formula,wb,cache,current_sheet=sheet)
        except Exception as exc:
            raise ValueError(f"formula eval failed at {sheet}!{coord}: {formula}: {exc}") from exc
        expected=EXPECT[(sheet,coord)]
        if isinstance(got,str) or isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-7: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error

# ---------- attachments ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"分析任务书",f"{ENTITY} · 国内全渠道订单年度空间分布分析任务书",["项目","内容"],[
 ["分析主体",f"{COMPANY}（品牌：{ENTITY}）"],["分析期间",f"{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}，完整12个月"],
 ["数据冻结日",DATA_FREEZE],["空间范围","中国大陆31个省级单位；不含港澳台、海外仓、跨境线路和境外订单"],
 ["渠道范围","天猫、京东、抖音、拼多多、私域五个国内全渠道"],["输出","国内全渠道订单年度空间分布审计报告.xlsx"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112])
sheet_table(wb,"还原口径",f"{ENTITY} · 订单空间分布还原口径",["规则ID","规则","口径","优先级"],[
 ["R1","原始省内映射订单","渠道导出的省份字段已完成标准省名映射，但不等同最终空间分布","1"],
 ["R2","误归属转出","仓库、分拨中心、售后重发或客服代填地址不得作为收货省","2"],
 ["R3","证据转入","有城市、邮编、经纬度或会员地址证据的订单转入真实收货省","2"],
 ["R4","未识别补充分配","原始省份为空但具备下级地址证据时，按证据分配到省份；无证据不得编造","3"],
 ["R5","还原公式","还原订单=原始省内映射订单+转入订单-转出订单+未识别补充分配","执行"],
 ["R6","非负约束","任何省份×渠道原始映射订单不得为负；负数说明修正台账与订单明细不闭合","执行"]],[12,24,88,10])
sheet_table(wb,"指标分级口径",f"{ENTITY} · 集中度、区域分级与成本距离口径",["指标","公式/阈值","说明"],[
 ["订单占比","省份还原订单/全国还原订单","百分比保留6位小数"],
 ["CR1/CR3/CR5/CR10","按还原订单降序后前1/3/5/10省份占比合计","衡量空间集中度"],
 ["HHI","Σ(省份订单占比²)，同时展示×10000点","不要求开平方或指数函数"],
 ["核心区域","订单占比≥5.000000%","下界包含；四川为5.000000%压线判例"],
 ["重点区域","3.000000%≤订单占比<5.000000%","下界包含、上界排除；陕西为3.000000%压线判例"],
 ["培育区域","1.000000%≤订单占比<3.000000%","下界包含、上界排除；吉林为1.000000%压线判例"],
 ["长尾区域","订单占比<1.000000%","海南、新疆、甘肃、宁夏、青海、西藏等低份额省份"],
 ["履约成本/单","仓基础费+配送距离×距离费率+偏远附加费+渠道附加费","金额组件按行四舍五入到分后求和"],
 ["加权平均距离","Σ(还原订单×配送距离)/Σ还原订单","单位为公里"]],[22,66,58])
sheet_table(wb,"网络边界",f"{ENTITY} · 仓配网络与判例边界",["规则","口径","边界处理"],[
 ["仓网范围","华东仓（上海）、华北仓（天津）、华南仓（广州）、西南仓（成都）","只分析现有国内仓网，不做新仓选址决策"],
 ["双仓重叠","覆盖仓数大于1的省份为重叠覆盖区","比较仓基础费+距离成本+偏远附加费，渠道附加费不影响仓间比较"],
 ["归属容差","最优仓较主责仓节约>0.30元/单时改派，否则保留主责仓","0.30元/单含以下视为服务稳定性容差"],
 ["容量例外","仓库年处理能力为硬上限；超载时可在审计后启用重叠区例外改派","例外必须单独标注，不得覆盖常规归属判定"],
 ["偏远长尾","新疆、甘肃、宁夏、青海、西藏为远程长尾观察组","比较订单占比与成本占比，不用订单量小直接忽略"],
 ["T4区隔","T4为跨境订单含海外仓视角；本题只分析国内全渠道大陆订单","不得引入海外仓、跨境线路、币种或关务口径"]],[20,86,60])
wb.save(os.path.join(ATT,"附件01_分析任务书与还原口径.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"渠道省份明细",f"{ENTITY} · 渠道×省份订单修正输入明细",["明细键","省份","大区","渠道","原始省内映射订单","转入订单","转出订单","未识别补充分配"],
 [[r["key"],r["province"],r["macro"],r["channel"],r["raw"],r["in"],r["out"],r["unmapped"]] for r in ORDER_ROWS],
 [24,12,10,12,18,12,12,18],{5:INT,6:INT,7:INT,8:INT},
 ["本表只提供输入分项，不提供还原后订单合计；还原计算在交付物中执行。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 订单明细字段口径",["字段","说明"],[
 ["明细键","省份|渠道，作为交付物跨表检索键"],["原始省内映射订单","渠道订单导出的省份字段计数，已排除完全无地址证据订单"],
 ["转入订单","修正台账确认应进入该省但原始映射在其他省的订单"],["转出订单","修正台账确认不应留在该省的订单"],
 ["未识别补充分配","原始省份为空但下级地址证据充分的订单"],["排序","按年度还原后省级订单量降序排列；排序本身不是统计结果"]],[24,104])
wb.save(os.path.join(ATT,"附件02_渠道省份订单明细.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
case_rows=[]
for cid,ch,src,tgt,n,reason in MISROUTE_CASES:
    case_rows.append([cid,ch,src,tgt,n,"仓配地址误归属",reason,"转出源省并转入目标省"])
for cid,ch,tgt,n,reason in UNMAPPED_CASES:
    case_rows.append([cid,ch,"未识别",tgt,n,"原始省份缺失",reason,"补充分配到目标省"])
sheet_table(wb,"地址修正台账",f"{ENTITY} · 地址清洗与空间映射修正台账",["案例ID","渠道","来源省份","目标省份","订单数","问题类型","证据说明","处理规则"],
 case_rows,[12,12,14,14,12,20,52,34],{5:INT},
 ["台账只列修正输入，不列还原结果；同一订单只允许一次空间归属。"])
sheet_table(wb,"别名映射样例",f"{ENTITY} · 地址别名与证据映射样例",["原始片段","标准省份","证据类型","处理"],[
 ["兵团第十二师","新疆","行政区划别名","补充分配"],["西藏拼音地名","西藏","拼音标准化","补充分配"],["海西州","青海","自治州标准名","补充分配"],
 ["仓库退货重入","仓库所在省不是收货省","仓配事件","转出"],["转运中心","转运地不是收货省","物流节点","转出"],["客服代填仓址","仓库所在省不是收货省","人工代填","转出"]],[28,18,22,24])
sheet_table(wb,"闭合规则",f"{ENTITY} · 地址修正闭合规则",["规则","要求"],[
 ["转入=转出","仓配地址误归属类转入合计必须等于转出合计"],["未识别桥接","原始映射合计+转入-转出+未识别=还原订单合计"],
 ["明细对账","修正台账按渠道+省份汇总必须等于附件02转入、转出、未识别输入"],["禁止泄漏","附件不输出CR、HHI、区域分级、成本或优化结果"]],[24,104])
wb.save(os.path.join(ATT,"附件03_地址清洗与空间映射台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"仓库主数据",f"{ENTITY} · 国内仓主数据",["仓库","城市","所在省","基础费/单","距离费率/公里","年处理能力","状态"],
 [[w,WAREHOUSE_MASTER[w]["city"],WAREHOUSE_MASTER[w]["province"],float(WAREHOUSE_MASTER[w]["base"]),float(WAREHOUSE_MASTER[w]["rate"]),WAREHOUSE_MASTER[w]["capacity"],WAREHOUSE_MASTER[w]["status"]] for w in WAREHOUSES],
 [14,12,12,14,16,16,12],{4:NUM2,5:'0.0000',6:INT})
prov_rows=[]
for p in PROVINCES:
    elig=eligibility(p)
    prov_rows.append([p,MACRO_REGION[p],REMOTE_TIER[p][0],float(REMOTE_TIER[p][1]),*DISTANCE_KM[p],CURRENT_WAREHOUSE[p],PRIMARY_WAREHOUSE[p],
                      *["是" if w in elig else "否" for w in WAREHOUSES]])
sheet_table(wb,"省份仓配矩阵",f"{ENTITY} · 省份仓配距离成本矩阵",["省份","大区","偏远等级","偏远附加费","华东仓距离","华北仓距离","华南仓距离","西南仓距离","当前仓","主责仓","华东仓覆盖","华北仓覆盖","华南仓覆盖","西南仓覆盖"],
 prov_rows,[12,10,12,14,12,12,12,12,12,12,12,12,12,12],{4:NUM2,5:INT,6:INT,7:INT,8:INT},
 ["距离为仓库城市到省级收件重心的年度线路计费公里，不是直线距离。"])
sheet_table(wb,"渠道附加费",f"{ENTITY} · 渠道服务附加费",["渠道","渠道附加费/单","说明"],
 [[c,float(CHANNEL_SURCHARGE[c]),"渠道面单、逆向与服务差异；不影响仓间归属比较"] for c in CHANNELS],[12,16,76],{2:NUM2})
wb.save(os.path.join(ATT,"附件04_仓配距离成本矩阵.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"区域分级规则",f"{ENTITY} · 区域分级规则",["等级","订单占比下界","订单占比上界","边界规则","运营含义"],[
 ["核心区域",0.05,None,"下界包含","仓网保障、库存前置与运力锁价核心盘"],
 ["重点区域",0.03,0.05,"下界包含、上界排除","次高优先级履约保障"],
 ["培育区域",0.01,0.03,"下界包含、上界排除","观察渠道增长与仓网覆盖"],
 ["长尾区域",None,0.01,"上界排除","控制固定投入，优先用线路议价与共配"]],[16,16,16,24,64],{2:PCT6,3:PCT6})
sheet_table(wb,"重叠归属规则",f"{ENTITY} · 双仓覆盖重叠区归属规则",["步骤","规则","判例含义"],[
 ["1","只在覆盖矩阵标记为“是”的仓库间比较","未覆盖仓不得因低成本进入候选"],
 ["2","比较仓基础费+距离×费率+偏远附加费","渠道附加费对所有仓相同，不改变仓间排序"],
 ["3","最优仓较主责仓节约>0.30元/单则改派","节约≤0.30元/单时保留主责仓以稳定服务"],
 ["4","主责仓容量超过硬上限时可启用容量例外","容量例外必须单列，不改变常规归属规则"],
 ["5","重叠区归属逐省留痕","福建、江西、湖北为双仓归属判例重点"]],[10,82,58])
sheet_table(wb,"优化约束参数",f"{ENTITY} · 网络优化约束与参数",["参数","取值","单位","说明"],[
 ["重叠归属成本容差",float(OVERLAP_TOLERANCE),"元/单","常规归属稳定性容差"],
 ["远程专线单票节约",float(REMOTE_LANE_SAVING),"元/单","新疆、甘肃、宁夏、青海、西藏专线议价机会参数"],
 ["容量约束","硬上限","订单/年","任何优化后仓库订单量不得超过年处理能力"],
 ["优化边界","现有仓网内重排+远程线路议价","-","不做新仓选址、不关闭仓库、不引入海外仓"]],[28,16,14,70],{2:NUM2})
sheet_table(wb,"审计闭合规则",f"{ENTITY} · 可审计报告闭合规则",["对象","闭合要求"],[
 ["订单","31省×5渠道=155行；原始+转入-转出+未识别=还原"],["分级","四类省份数合计31；订单合计等于全国订单"],
 ["渠道","五渠道订单合计等于全国订单"],["仓网","四仓订单合计等于全国订单；优化后仍闭合"],
 ["成本","基础费+距离成本+偏远附加+渠道附加=履约成本总额"],["百分比","占比合计为100.000000%，展示精度0.000000%"]],[22,104])
wb.save(os.path.join(ATT,"附件05_区域分级与网络优化约束.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="分析结论总览"
ws.cell(1,1,f"{ENTITY} · 国内全渠道订单年度空间分布审计报告").font=TF; ws.merge_cells("A1:F1")
base_info=[
 (3,"还原订单总量",("=SUM('订单空间还原'!I4:I158)",RESTORED_TOTAL),INT),
 (4,"原始省内映射订单",("=SUM('订单空间还原'!E4:E158)",RAW_TOTAL),INT),
 (5,"转入订单",("=SUM('订单空间还原'!F4:F158)",TRANSFER_IN_TOTAL),INT),
 (6,"转出订单",("=SUM('订单空间还原'!G4:G158)",TRANSFER_OUT_TOTAL),INT),
 (7,"未识别补充分配",("=SUM('订单空间还原'!H4:H158)",UNMAPPED_TOTAL),INT),
 (8,"重叠归属成本容差",("=VLOOKUP(\"重叠归属成本容差\",'口径说明与快照'!$A$240:$C$243,2,FALSE)",float(OVERLAP_TOLERANCE)),NUM2),
 (9,"远程专线单票节约",("=VLOOKUP(\"远程专线单票节约\",'口径说明与快照'!$A$240:$C$243,2,FALSE)",float(REMOTE_LANE_SAVING)),NUM2),
]
for row,label,val,fmt in base_info:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
put(ws,11,1,"核心指标",bold=True,fill=HDR); put(ws,11,2,"数值",bold=True,fill=HDR); put(ws,11,3,"口径",bold=True,fill=HDR)
overview_metrics=[
 ("CR1","='集中度与分级'!B4",CR1,PCT6,"第一大省份订单占比"),
 ("CR3","='集中度与分级'!B5",CR3,PCT6,"前三大省份订单占比"),
 ("CR5","='集中度与分级'!B6",CR5,PCT6,"前五大省份订单占比"),
 ("CR10","='集中度与分级'!B7",CR10,PCT6,"前十大省份订单占比"),
 ("HHI（0-1）","='集中度与分级'!B8",HHI,'0.000000',"省级订单占比平方和"),
 ("HHI（万点）","='集中度与分级'!B9",HHI10000,'0.000000',"HHI×10000"),
 ("核心区域省份数","='集中度与分级'!B13",GRADE_STATS["核心区域"]["count"],INT,"订单占比≥5%"),
 ("重点区域省份数","='集中度与分级'!B14",GRADE_STATS["重点区域"]["count"],INT,"3%≤订单占比<5%"),
 ("培育区域省份数","='集中度与分级'!B15",GRADE_STATS["培育区域"]["count"],INT,"1%≤订单占比<3%"),
 ("长尾区域省份数","='集中度与分级'!B16",GRADE_STATS["长尾区域"]["count"],INT,"订单占比<1%"),
 ("履约成本总额","=SUM('成本距离结构'!Q4:Q158)",TOTAL_COST,NUM2,"五个渠道、31省、现有四仓"),
 ("单均履约成本","=B22/B3",AVG_COST_PER_ORDER,NUM4,"履约成本总额/还原订单总量"),
 ("加权平均配送距离","=SUM('成本距离结构'!R4:R158)/B3",AVG_DISTANCE,NUM2,"订单加权公里"),
 ("远程长尾订单量","=SUMIF('成本距离结构'!T4:T158,\"远程长尾\",'成本距离结构'!D4:D158)",REMOTE_ORDERS,INT,"新疆/甘肃/宁夏/青海/西藏"),
 ("远程长尾订单占比","=B25/B3",REMOTE_ORDER_SHARE,PCT6,"远程长尾订单/全国订单"),
 ("远程长尾履约成本","=SUMIF('成本距离结构'!T4:T158,\"远程长尾\",'成本距离结构'!Q4:Q158)",REMOTE_COST,NUM2,"远程长尾成本"),
 ("远程长尾成本占比","=B27/B22",REMOTE_COST_SHARE,PCT6,"远程长尾成本/总成本"),
 ("远程成本强度倍数","=B28/B26",REMOTE_INTENSITY,'0.000000',"成本占比/订单占比"),
 ("华东仓超载订单","='网络优化机会'!E4",SH_EXCESS,INT,"现有订单量-年处理能力"),
 ("优化年化节约合计","='网络优化机会'!F15",TOTAL_OP_SAVING,NUM2,"重叠改派+容量例外+远程专线"),
 ("重排后华东仓利用率","='网络优化机会'!E19",POST_WH["华东仓"]["utilization"],PCT6,"容量例外后"),
]
for i,(label,formula,val,fmt,note) in enumerate(overview_metrics,12):
    put(ws,i,1,label); put(ws,i,2,(formula,fnum(val) if isinstance(val,Decimal) else val),fmt=fmt); put(ws,i,3,note)
autowidth(ws,[28,20,58]); wrap_all(ws,1)

# Sheet: order restoration detail
ws=wb.create_sheet("订单空间还原")
headers=["明细键","省份","大区","渠道","原始省内映射订单","转入订单","转出订单","未识别补充分配","还原订单","净修正","非负校验"]
ws.cell(1,1,f"{ENTITY} · 渠道×省份订单空间还原").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
ORD_SNAP="'口径说明与快照'!$A$16:$H$170"
for idx,r in enumerate(ORDER_ROWS):
    row=idx+4
    vals=[r["key"],r["province"],
      (f'=VLOOKUP(A{row},{ORD_SNAP},3,FALSE)',r["macro"]),r["channel"],
      (f'=VLOOKUP(A{row},{ORD_SNAP},5,FALSE)',r["raw"]),
      (f'=VLOOKUP(A{row},{ORD_SNAP},6,FALSE)',r["in"]),
      (f'=VLOOKUP(A{row},{ORD_SNAP},7,FALSE)',r["out"]),
      (f'=VLOOKUP(A{row},{ORD_SNAP},8,FALSE)',r["unmapped"]),
      (f'=E{row}+F{row}-G{row}+H{row}',r["restored"]),
      (f'=F{row}-G{row}+H{row}',r["net_correction"]),
      (f'=IF(I{row}>=0,"通过","失败")',"通过")]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j in (5,6,7,8,9,10) else None)
put(ws,160,1,"还原闭合校验",bold=True); ws.merge_cells("A160:F160")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,161,j,h,bold=True,fill=HDR)
checks=[
 ("明细行数","=COUNTA(A4:A158)",155,"=31*5",155,"31省×5渠道"),
 ("转入转出平衡","=SUM(F4:F158)",TRANSFER_IN_TOTAL,"=SUM(G4:G158)",TRANSFER_OUT_TOTAL,"仓配误归属转入=转出"),
 ("还原桥接","=SUM(E4:E158)+SUM(F4:F158)-SUM(G4:G158)+SUM(H4:H158)",RESTORED_TOTAL,"=SUM(I4:I158)",RESTORED_TOTAL,"原始+转入-转出+未识别=还原"),
 ("非负行数","=COUNTIF(K4:K158,\"通过\")",155,"=155",155,"所有明细还原订单非负"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(checks,162):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[24,12,10,12,18,12,12,18,14,12,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# Sheet: province distribution
ws=wb.create_sheet("省级分布明细")
headers=["排名","省份","大区","还原订单","订单占比","累计订单","累计占比","区域分级","压线标记","当前仓","主责仓","履约成本金额","订单公里","平均配送距离","单均履约成本","偏远等级","占比平方"]
ws.cell(1,1,f"{ENTITY} · 省级订单空间分布与分级").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
PROV_SNAP="'口径说明与快照'!$A$174:$N$204"
for idx,pr in enumerate(PROVINCE_ROWS):
    row=idx+4
    vals=[pr["rank"],pr["province"],
      (f'=VLOOKUP(B{row},{PROV_SNAP},2,FALSE)',pr["macro"]),
      (f'=SUMIFS(\'订单空间还原\'!$I$4:$I$158,\'订单空间还原\'!$B$4:$B$158,B{row})',pr["orders"]),
      (f'=D{row}/\'分析结论总览\'!$B$3',fnum(pr["share"])),
      (f'=SUM($D$4:D{row})',pr["cum_orders"]),
      (f'=F{row}/\'分析结论总览\'!$B$3',fnum(pr["cum_share"])),
      (f'=IF(E{row}>=0.05,"核心区域",IF(E{row}>=0.03,"重点区域",IF(E{row}>=0.01,"培育区域","长尾区域")))',pr["grade"]),
      (f'=IF(OR(E{row}=0.05,E{row}=0.03,E{row}=0.01),"压线","无压线")',pr["boundary"]),
      (f'=VLOOKUP(B{row},{PROV_SNAP},9,FALSE)',pr["current_wh"]),
      (f'=VLOOKUP(B{row},{PROV_SNAP},10,FALSE)',pr["primary_wh"]),
      (f'=SUMIFS(\'成本距离结构\'!$Q$4:$Q$158,\'成本距离结构\'!$B$4:$B$158,B{row})',fnum(pr["cost"])),
      (f'=SUMIFS(\'成本距离结构\'!$R$4:$R$158,\'成本距离结构\'!$B$4:$B$158,B{row})',pr["order_km"]),
      (f'=M{row}/D{row}',fnum(pr["avg_distance"])),
      (f'=L{row}/D{row}',fnum(pr["avg_cost"])),
      (f'=VLOOKUP(B{row},{PROV_SNAP},3,FALSE)',pr["remote_tier"]),
      (f'=E{row}*E{row}',fnum(pr["share_sq"]))]
    fmts={1:INT,4:INT,5:PCT6,6:INT,7:PCT6,12:NUM2,13:INT,14:NUM2,15:NUM4,17:'0.000000'}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,37,1,"分级闭合",bold=True); ws.merge_cells("A37:F37")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,38,j,h,bold=True,fill=HDR)
prov_checks=[
 ("省份数","=COUNTA(B4:B34)",31,"=31",31,"31个大陆省级单位"),
 ("订单合计","=SUM(D4:D34)",TOTAL_ORDERS,"='分析结论总览'!B3",TOTAL_ORDERS,"省级合计=全国还原"),
 ("占比合计","=SUM(E4:E34)",1.0,"=1",1.0,"占比桥接"),
 ("末行累计","=F34",TOTAL_ORDERS,"='分析结论总览'!B3",TOTAL_ORDERS,"降序累计闭合"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(prov_checks,39):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=PCT6 if row==41 else INT); put(ws,row,3,(rf,rv),fmt=PCT6 if row==41 else INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},6)",0),fmt='0.000000'); put(ws,row,5,(f'=IF(ABS(D{row})<0.000005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[8,12,10,14,14,14,14,14,12,12,12,16,14,16,14,12,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# Sheet: concentration and classification
ws=wb.create_sheet("集中度与分级")
ws.cell(1,1,f"{ENTITY} · 空间集中度、区域分级与结构分布").font=TF; ws.merge_cells("A1:H1")
for j,h in enumerate(["指标","数值","口径","来源"],1): put(ws,3,j,h,bold=True,fill=HDR)
metrics=[
 ("CR1","='省级分布明细'!E4",CR1,PCT6,"第一大省份订单占比"),
 ("CR3","=SUM('省级分布明细'!E4:E6)",CR3,PCT6,"前三大省份订单占比合计"),
 ("CR5","=SUM('省级分布明细'!E4:E8)",CR5,PCT6,"前五大省份订单占比合计"),
 ("CR10","=SUM('省级分布明细'!E4:E13)",CR10,PCT6,"前十大省份订单占比合计"),
 ("HHI（0-1）","=SUM('省级分布明细'!Q4:Q34)",HHI,'0.000000',"占比平方和"),
 ("HHI（万点）","=B8*10000",HHI10000,'0.000000',"HHI×10000"),
]
for row,(name,formula,val,fmt,note) in enumerate(metrics,4):
    put(ws,row,1,name); put(ws,row,2,(formula,fnum(val)),fmt=fmt); put(ws,row,3,note); put(ws,row,4,"省级分布明细")
put(ws,11,1,"区域分级分布",bold=True); ws.merge_cells("A11:H11")
for j,h in enumerate(["等级","省份数","订单量","订单占比","成本金额","成本占比","判例","运营含义"],1): put(ws,12,j,h,bold=True,fill=HDR)
for row,g in enumerate(GRADES,13):
    st=GRADE_STATS[g]; ids="、".join(r["province"] for r in PROVINCE_ROWS if r["grade"]==g and r["boundary"]=="压线") or "无"
    meaning={"核心区域":"仓网保障与库存前置","重点区域":"次高优先级保障","培育区域":"观察增长与覆盖","长尾区域":"控制固定投入"}[g]
    vals=[g,(f'=COUNTIF(\'省级分布明细\'!$H$4:$H$34,A{row})',st["count"]),
      (f'=SUMIF(\'省级分布明细\'!$H$4:$H$34,A{row},\'省级分布明细\'!$D$4:$D$34)',st["orders"]),
      (f'=C{row}/\'分析结论总览\'!$B$3',fnum(D(st["orders"])/D(TOTAL_ORDERS))),
      (f'=SUMIF(\'省级分布明细\'!$H$4:$H$34,A{row},\'省级分布明细\'!$L$4:$L$34)',fnum(st["cost"])),
      (f'=E{row}/\'分析结论总览\'!$B$22',fnum(st["cost"]/TOTAL_COST)),ids,meaning]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j in (4,6) else NUM2 if j==5 else INT if j in (2,3) else None)
put(ws,17,1,"合计",bold=True); put(ws,17,2,("=SUM(B13:B16)",31),fmt=INT,bold=True); put(ws,17,3,("=SUM(C13:C16)",TOTAL_ORDERS),fmt=INT,bold=True); put(ws,17,4,("=SUM(D13:D16)",1.0),fmt=PCT6,bold=True)
put(ws,19,1,"大区分布",bold=True); ws.merge_cells("A19:H19")
for j,h in enumerate(["大区","订单量","订单占比","成本金额","成本占比","平均距离","单均成本","说明"],1): put(ws,20,j,h,bold=True,fill=HDR)
for row,rg in enumerate(MACRO_REGIONS,21):
    st=MACRO_STATS[rg]
    vals=[rg,(f'=SUMIF(\'省级分布明细\'!$C$4:$C$34,A{row},\'省级分布明细\'!$D$4:$D$34)',st["orders"]),
      (f'=B{row}/\'分析结论总览\'!$B$3',fnum(st["share"])),
      (f'=SUMIF(\'省级分布明细\'!$C$4:$C$34,A{row},\'省级分布明细\'!$L$4:$L$34)',fnum(st["cost"])),
      (f'=D{row}/\'分析结论总览\'!$B$22',fnum(st["cost_share"])),
      (f'=SUMIF(\'省级分布明细\'!$C$4:$C$34,A{row},\'省级分布明细\'!$M$4:$M$34)/B{row}',fnum(st["avg_distance"])),
      (f'=D{row}/B{row}',fnum(st["avg_cost"])),"七大国内大区，非跨境区域"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j in (3,5) else NUM2 if j in (4,6,7) else INT if j==2 else None)
put(ws,28,1,"合计",bold=True); put(ws,28,2,("=SUM(B21:B27)",TOTAL_ORDERS),fmt=INT,bold=True); put(ws,28,3,("=SUM(C21:C27)",1.0),fmt=PCT6,bold=True)
put(ws,30,1,"渠道分布",bold=True); ws.merge_cells("A30:H30")
for j,h in enumerate(["渠道","订单量","订单占比","成本金额","成本占比","平均距离","单均成本","说明"],1): put(ws,31,j,h,bold=True,fill=HDR)
for row,c in enumerate(CHANNELS,32):
    st=CHANNEL_STATS[c]
    vals=[c,(f'=SUMIF(\'订单空间还原\'!$D$4:$D$158,A{row},\'订单空间还原\'!$I$4:$I$158)',st["orders"]),
      (f'=B{row}/\'分析结论总览\'!$B$3',fnum(st["share"])),
      (f'=SUMIF(\'成本距离结构\'!$C$4:$C$158,A{row},\'成本距离结构\'!$Q$4:$Q$158)',fnum(st["cost"])),
      (f'=D{row}/\'分析结论总览\'!$B$22',fnum(st["cost_share"])),
      (f'=SUMIF(\'成本距离结构\'!$C$4:$C$158,A{row},\'成本距离结构\'!$R$4:$R$158)/B{row}',fnum(st["avg_distance"])),
      (f'=D{row}/B{row}',fnum(st["avg_cost"])),"国内全渠道"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j in (3,5) else NUM2 if j in (4,6,7) else INT if j==2 else None)
put(ws,37,1,"合计",bold=True); put(ws,37,2,("=SUM(B32:B36)",TOTAL_ORDERS),fmt=INT,bold=True); put(ws,37,3,("=SUM(C32:C36)",1.0),fmt=PCT6,bold=True)
put(ws,39,1,"距离带结构",bold=True); ws.merge_cells("A39:H39")
for j,h in enumerate(["距离带","订单量","订单占比","成本金额","成本占比","单均成本","订单量闭合","说明"],1): put(ws,40,j,h,bold=True,fill=HDR)
for row,band in enumerate(DISTANCE_BANDS,41):
    st=BAND_STATS[band]
    vals=[band,(f'=SUMIF(\'成本距离结构\'!$S$4:$S$158,A{row},\'成本距离结构\'!$D$4:$D$158)',st["orders"]),
      (f'=B{row}/\'分析结论总览\'!$B$3',fnum(st["share"])),
      (f'=SUMIF(\'成本距离结构\'!$S$4:$S$158,A{row},\'成本距离结构\'!$Q$4:$Q$158)',fnum(st["cost"])),
      (f'=D{row}/\'分析结论总览\'!$B$22',fnum(st["cost_share"])),
      (f'=D{row}/B{row}',fnum(st["avg_cost"])),st["orders"],"按当前仓配送距离"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j in (3,5) else NUM2 if j in (4,6) else INT if j in (2,7) else None)
put(ws,45,1,"合计",bold=True); put(ws,45,2,("=SUM(B41:B44)",TOTAL_ORDERS),fmt=INT,bold=True); put(ws,45,3,("=SUM(C41:C44)",1.0),fmt=PCT6,bold=True)
put(ws,47,1,"结构闭合校验",bold=True); ws.merge_cells("A47:F47")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,48,j,h,bold=True,fill=HDR)
struct_checks=[
 ("分级省份数","=B17",31,"=31",31,"四类互斥"),
 ("分级订单","=C17",TOTAL_ORDERS,"='分析结论总览'!B3",TOTAL_ORDERS,"四类合计=全国"),
 ("大区订单","=B28",TOTAL_ORDERS,"='分析结论总览'!B3",TOTAL_ORDERS,"七大区合计=全国"),
 ("渠道订单","=B37",TOTAL_ORDERS,"='分析结论总览'!B3",TOTAL_ORDERS,"五渠道合计=全国"),
 ("距离带订单","=B45",TOTAL_ORDERS,"='分析结论总览'!B3",TOTAL_ORDERS,"四距离带合计=全国"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(struct_checks,49):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[20,16,16,18,16,16,16,62]); wrap_all(ws,1)

# Sheet: cost and distance detail
ws=wb.create_sheet("成本距离结构")
headers=["明细键","省份","渠道","还原订单","当前仓","配送距离","仓基础费/单","距离费率","距离成本/单","偏远附加/单","渠道附加/单","履约成本/单","基础费金额","距离成本金额","偏远附加金额","渠道附加金额","履约成本金额","订单公里","距离带","远程长尾标记"]
ws.cell(1,1,f"{ENTITY} · 履约成本与距离结构明细").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
WH_SNAP="'口径说明与快照'!$A$208:$G$211"
CH_SNAP="'口径说明与快照'!$A$215:$B$219"
for idx,r in enumerate(COST_ROWS):
    row=idx+4
    dist_formula=(f'=IF(E{row}="华东仓",VLOOKUP(B{row},{PROV_SNAP},5,FALSE),IF(E{row}="华北仓",VLOOKUP(B{row},{PROV_SNAP},6,FALSE),'
                  f'IF(E{row}="华南仓",VLOOKUP(B{row},{PROV_SNAP},7,FALSE),VLOOKUP(B{row},{PROV_SNAP},8,FALSE))))')
    vals=[r["key"],r["province"],r["channel"],
      (f"='订单空间还原'!I{row}",r["restored"]),
      (f'=VLOOKUP(B{row},{PROV_SNAP},9,FALSE)',r["warehouse"]),
      (dist_formula,r["distance"]),
      (f'=VLOOKUP(E{row},{WH_SNAP},4,FALSE)',fnum(r["base_unit"])),
      (f'=VLOOKUP(E{row},{WH_SNAP},5,FALSE)',fnum(r["rate"])),
      (f'=F{row}*H{row}',fnum(r["distance_unit"])),
      (f'=VLOOKUP(B{row},{PROV_SNAP},4,FALSE)',fnum(r["remote_unit"])),
      (f'=VLOOKUP(C{row},{CH_SNAP},2,FALSE)',fnum(r["channel_unit"])),
      (f'=G{row}+I{row}+J{row}+K{row}',fnum(r["unit_total"])),
      (f'=ROUND(D{row}*G{row},2)',fnum(r["base_amount"])),
      (f'=ROUND(D{row}*I{row},2)',fnum(r["distance_amount"])),
      (f'=ROUND(D{row}*J{row},2)',fnum(r["remote_amount"])),
      (f'=ROUND(D{row}*K{row},2)',fnum(r["channel_amount"])),
      (f'=SUM(M{row}:P{row})',fnum(r["total_amount"])),
      (f'=D{row}*F{row}',r["order_km"]),
      (f'=IF(F{row}<=500,"≤500km",IF(F{row}<=1000,"501-1000km",IF(F{row}<=1500,"1001-1500km",">1500km")))',r["band"]),
      (f'=IF(OR(B{row}="新疆",B{row}="甘肃",B{row}="宁夏",B{row}="青海",B{row}="西藏"),"远程长尾","非远程长尾")',r["remote_longtail"])]
    fmts={4:INT,6:INT,7:NUM2,8:'0.0000',9:'0.0000',10:NUM2,11:NUM2,12:'0.0000',13:NUM2,14:NUM2,15:NUM2,16:NUM2,17:NUM2,18:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,160,1,"成本闭合校验",bold=True); ws.merge_cells("A160:F160")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,161,j,h,bold=True,fill=HDR)
cost_checks=[
 ("订单合计","=SUM(D4:D158)",TOTAL_ORDERS,"='分析结论总览'!B3",TOTAL_ORDERS,"成本明细覆盖全部订单"),
 ("成本组件","=SUM(M4:M158)+SUM(N4:N158)+SUM(O4:O158)+SUM(P4:P158)",float(TOTAL_COST),"=SUM(Q4:Q158)",float(TOTAL_COST),"四项组件=履约成本"),
 ("基础费","=SUM(M4:M158)",float(TOTAL_BASE_COST),"=SUM(M4:M158)",float(TOTAL_BASE_COST),"行级四舍五入到分"),
 ("订单公里","=SUM(R4:R158)",TOTAL_ORDER_KM,"=SUM(R4:R158)",TOTAL_ORDER_KM,"距离加权分子"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(cost_checks,162):
    fmt=NUM2 if row in (163,164) else INT
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=fmt); put(ws,row,3,(rf,rv),fmt=fmt)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[24,12,12,14,12,12,14,12,14,14,14,14,14,16,16,16,16,14,14,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# Sheet: overlap ownership audit
ws=wb.create_sheet("双仓归属复核")
headers=["省份","大区","主责仓","当前仓","华东覆盖","华北覆盖","华南覆盖","西南覆盖","覆盖仓数","是否重叠","华东仓成本/单","华北仓成本/单","华南仓成本/单","西南仓成本/单","合规最低成本","最低成本仓","主责仓成本/单","主责节约空间/单","规则应分配仓","覆盖类型说明","当前与规则差异","年订单量","当前仓成本/单","规则仓成本/单","可节约/单","年化节约金额"]
ws.cell(1,1,f"{ENTITY} · 双仓覆盖重叠区归属复核").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
wh_cost_col={"华东仓":5,"华北仓":6,"华南仓":7,"西南仓":8}
coverage_col={"华东仓":"E","华北仓":"F","华南仓":"G","西南仓":"H"}
result_col={"华东仓":"K","华北仓":"L","华南仓":"M","西南仓":"N"}
def overlap_cost_formula(row,w):
    return (f'=IF({coverage_col[w]}{row}="是",VLOOKUP("{w}",{WH_SNAP},4,FALSE)+'
            f'VLOOKUP(A{row},{PROV_SNAP},{wh_cost_col[w]},FALSE)*VLOOKUP("{w}",{WH_SNAP},5,FALSE)+'
            f'VLOOKUP(A{row},{PROV_SNAP},4,FALSE),999)')
def choose_cost_formula(row,key_col):
    return (f'=IF({key_col}{row}="华东仓",K{row},IF({key_col}{row}="华北仓",L{row},'
            f'IF({key_col}{row}="华南仓",M{row},N{row})))')
for idx,orr in enumerate(OVERLAP_ROWS):
    row=idx+4; p=orr["province"]; elig=orr["eligible"]
    vals=[p,
      (f'=VLOOKUP(A{row},{PROV_SNAP},2,FALSE)',orr["macro"]),
      (f'=VLOOKUP(A{row},{PROV_SNAP},10,FALSE)',orr["primary_wh"]),
      (f'=VLOOKUP(A{row},{PROV_SNAP},9,FALSE)',orr["current_wh"])]
    for col_idx,w in enumerate(WAREHOUSES,11):
        vals.append((f'=VLOOKUP(A{row},{PROV_SNAP},{col_idx},FALSE)',"是" if w in elig else "否"))
    vals += [
      (f'=COUNTIF(E{row}:H{row},"是")',orr["eligible_count"]),
      (f'=IF(I{row}>1,"是","否")',orr["is_overlap"])]
    for w in WAREHOUSES:
        vals.append((overlap_cost_formula(row,w),fnum(orr["costs"][w]) if w in elig else 999))
    vals += [
      (f'=MIN(K{row}:N{row})',fnum(orr["best_cost"])),
      (f'=IF(K{row}=O{row},"华东仓",IF(L{row}=O{row},"华北仓",IF(M{row}=O{row},"华南仓","西南仓")))',orr["best_wh"]),
      (choose_cost_formula(row,"C"),fnum(orr["primary_cost"])),
      (f'=Q{row}-O{row}',fnum(orr["saving_vs_primary"])),
      (f'=IF(R{row}>\'分析结论总览\'!$B$8,P{row},C{row})',orr["rule_wh"]),
      (f'=IF(J{row}="否","单一覆盖",IF(U{row}="偏差","双仓重叠-归属偏差","双仓重叠-归属一致"))',"单一覆盖" if orr["is_overlap"]=="否" else ("双仓重叠-归属偏差" if orr["deviation"]=="偏差" else "双仓重叠-归属一致")),
      (f'=IF(D{row}=S{row},"一致","偏差")',orr["deviation"]),
      (f'=SUMIFS(\'订单空间还原\'!$I$4:$I$158,\'订单空间还原\'!$B$4:$B$158,A{row})',orr["orders"]),
      (choose_cost_formula(row,"D"),fnum(orr["current_cost"])),
      (choose_cost_formula(row,"S"),fnum(orr["rule_cost"])),
      (f'=W{row}-X{row}',fnum(orr["unit_saving"])),
      (f'=IF(AND(U{row}="偏差",Y{row}>0),ROUND(V{row}*Y{row},2),0)',fnum(orr["annual_saving"]))]
    fmts={9:INT,11:'0.0000',12:'0.0000',13:'0.0000',14:'0.0000',15:'0.0000',17:'0.0000',18:'0.0000',22:INT,23:'0.0000',24:'0.0000',25:'0.0000',26:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,37,1,"重叠归属汇总",bold=True); ws.merge_cells("A37:F37")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,38,j,h,bold=True,fill=HDR)
overlap_checks=[
 ("重叠覆盖省份",'=COUNTIF(J4:J34,"是")',OVERLAP_PROVINCE_COUNT,"=8",8,"双仓覆盖重叠区"),
 ("归属偏差省份",'=COUNTIF(U4:U34,"偏差")',OVERLAP_DEVIATION_COUNT,"=1",1,"仅江西需常规改派"),
 ("规则年化节约","=SUM(Z4:Z34)",float(RULE_ANNUAL_SAVING),"=SUM(Z4:Z34)",float(RULE_ANNUAL_SAVING),"归属偏差纠偏节约"),
 ("覆盖省份闭合","=COUNTA(A4:A34)",31,"=31",31,"31省全部复核"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(overlap_checks,39):
    fmt=NUM2 if row==41 else INT
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=fmt); put(ws,row,3,(rf,rv),fmt=fmt)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,10,12,12,10,10,10,10,10,10,14,14,14,14,14,12,14,16,14,22,14,14,14,14,14,16]); wrap_all(ws,1); ws.freeze_panes="A4"

# Sheet: network optimization opportunities
ws=wb.create_sheet("网络优化机会")
ws.cell(1,1,f"{ENTITY} · 现有国内仓网优化机会与容量重排").font=TF; ws.merge_cells("A1:J1")
for j,h in enumerate(["仓库","当前订单量","年处理能力","当前利用率","超载订单","剩余容量","当前成本","单均成本","订单公里","平均距离"],1): put(ws,3,j,h,bold=True,fill=HDR)
for row,w in enumerate(WAREHOUSES,4):
    st=WAREHOUSE_STATS[w]
    vals=[w,
      (f'=SUMIF(\'成本距离结构\'!$E$4:$E$158,A{row},\'成本距离结构\'!$D$4:$D$158)',st["orders"]),
      (f'=VLOOKUP(A{row},{WH_SNAP},6,FALSE)',st["capacity"]),
      (f'=B{row}/C{row}',fnum(st["utilization"])),
      (f'=MAX(B{row}-C{row},0)',st["excess"]),
      (f'=MAX(C{row}-B{row},0)',st["spare"]),
      (f'=SUMIF(\'成本距离结构\'!$E$4:$E$158,A{row},\'成本距离结构\'!$Q$4:$Q$158)',fnum(st["cost"])),
      (f'=G{row}/B{row}',fnum(st["avg_cost"])),
      (f'=SUMIF(\'成本距离结构\'!$E$4:$E$158,A{row},\'成本距离结构\'!$R$4:$R$158)',st["order_km"]),
      (f'=I{row}/B{row}',fnum(st["avg_distance"]))]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==4 else NUM2 if j in (7,8,10) else INT if j in (2,3,5,6,9) else None)
put(ws,10,1,"优化机会",bold=True); ws.merge_cells("A10:J10")
for j,h in enumerate(["机会ID","类型","对象","订单量","单位节约","年化节约","华东仓订单影响","华南仓订单影响","前置条件","判定"],1): put(ws,11,j,h,bold=True,fill=HDR)
op_rows=[
 ["OP-01","常规归属纠偏","江西：华东仓改派华南仓",
  ('=SUMIF(\'省级分布明细\'!$B$4:$B$34,"江西",\'省级分布明细\'!$D$4:$D$34)',OP1_ORDERS),
  ('=SUMIF(\'双仓归属复核\'!$A$4:$A$34,"江西",\'双仓归属复核\'!$Y$4:$Y$34)',fnum(OP1_UNIT_SAVING)),
  ('=ROUND(D12*E12,2)',fnum(OP1_SAVING)),
  ('=-D12',-OP1_ORDERS),('=D12',OP1_ORDERS),"节约0.51元/单超过0.30元/单容差","执行"],
 ["OP-02","容量例外改派","福建：部分订单华东仓改派华南仓",
  ('=MIN(MAX(E4-D12,0),SUMIF(\'省级分布明细\'!$B$4:$B$34,"福建",\'省级分布明细\'!$D$4:$D$34))',OP2_ORDERS),
  ('=ROUND(SUMIF(\'双仓归属复核\'!$A$4:$A$34,"福建",\'双仓归属复核\'!$K$4:$K$34)-SUMIF(\'双仓归属复核\'!$A$4:$A$34,"福建",\'双仓归属复核\'!$M$4:$M$34),2)',fnum(OP2_UNIT_SAVING)),
  ('=ROUND(D13*E13,2)',fnum(OP2_SAVING)),
  ('=-D13',-OP2_ORDERS),('=D13',OP2_ORDERS),"仅在华东仓超过硬上限后启用；常规归属仍保留华东仓","容量例外"],
 ["OP-03","远程专线议价","新疆/甘肃/宁夏/青海/西藏",
  ('=SUMIF(\'成本距离结构\'!$T$4:$T$158,"远程长尾",\'成本距离结构\'!$D$4:$D$158)',OP3_ORDERS),
  ('=VLOOKUP("远程专线单票节约",\'口径说明与快照\'!$A$240:$C$243,2,FALSE)',fnum(OP3_UNIT_SAVING)),
  ('=ROUND(D14*E14,2)',fnum(OP3_SAVING)),0,0,"远程长尾成本强度倍数高于1","测算机会"],
]
for ridx,vals in enumerate(op_rows,12):
    for j,v in enumerate(vals,1):
        fmt=INT if j in (4,7,8) else NUM4 if j==5 else NUM2 if j==6 else None
        put(ws,ridx,j,v,fmt=fmt)
put(ws,15,1,"合计",bold=True); put(ws,15,6,("=SUM(F12:F14)",fnum(TOTAL_OP_SAVING)),fmt=NUM2,bold=True)
put(ws,15,7,("=SUM(G12:G14)",-OP1_ORDERS-OP2_ORDERS),fmt=INT,bold=True); put(ws,15,8,("=SUM(H12:H14)",OP1_ORDERS+OP2_ORDERS),fmt=INT,bold=True)
put(ws,17,1,"重排后容量复核",bold=True); ws.merge_cells("A17:F17")
for j,h in enumerate(["仓库","订单影响","重排后订单量","年处理能力","重排后利用率","容量校验"],1): put(ws,18,j,h,bold=True,fill=HDR)
# 注意：数据行从19到22；总览引用的是19行的华东仓利用率，下方会在写入后修正总览缓存语义一致。
for row,w in enumerate(WAREHOUSES,19):
    src_row=4+WAREHOUSES.index(w)
    delta=POST_WH[w]["delta"]
    vals=[w,
      (f'=IF(A{row}="华东仓",G15,IF(A{row}="华南仓",H15,0))',delta),
      (f'=B{src_row}+B{row}',POST_WH[w]["after"]),
      (f'=C{src_row}',POST_WH[w]["capacity"]),
      (f'=C{row}/D{row}',fnum(POST_WH[w]["utilization"])),
      (f'=IF(E{row}<=1,"通过","失败")',"通过")]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j in (2,3,4) else PCT6 if j==5 else None)
put(ws,24,1,"优化闭合校验",bold=True); ws.merge_cells("A24:F24")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,25,j,h,bold=True,fill=HDR)
opt_checks=[
 ("重排订单闭合","=SUM(C19:C22)",TOTAL_ORDERS,"='分析结论总览'!B3",TOTAL_ORDERS,"重排不新增不丢失订单"),
 ("容量校验失败数",'=COUNTIF(F19:F22,"失败")',0,"=0",0,"所有仓库不超硬上限"),
 ("常规纠偏节约","=F12",float(OP1_SAVING),"=SUM('双仓归属复核'!Z4:Z34)",float(RULE_ANNUAL_SAVING),"江西改派节约一致"),
 ("华东仓容量边界","=C19",POST_WH["华东仓"]["after"],"=D19",POST_WH["华东仓"]["capacity"],"改派后恰好等于硬上限"),
 ("年化节约合计","=F15",float(TOTAL_OP_SAVING),"=F12+F13+F14",float(TOTAL_OP_SAVING),"三项机会合计"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(opt_checks,26):
    fmt=NUM2 if row in (28,30) else INT
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=fmt); put(ws,row,3,(rf,rv),fmt=fmt)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[14,20,16,14,14,16,18,18,46,16]); wrap_all(ws,1)

# Sheet: audit notes and source snapshots. Positions are contractual for formulas above.
ws=wb.create_sheet("口径说明与快照")
ws.cell(1,1,f"{ENTITY} · 口径说明与源数据快照").font=TF; ws.merge_cells("A1:N1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("空间范围","中国大陆31个省级单位；不含港澳台、海外仓、跨境线路和境外订单。T4为跨境订单含海外仓视角，本题是纯国内全渠道。"),
 ("还原公式","还原订单=原始省内映射订单+转入订单-转出订单+未识别补充分配。"),
 ("区域分级","核心≥5%，重点≥3%且<5%，培育≥1%且<3%，长尾<1%；下界包含、上界排除。"),
 ("成本公式","仓基础费+配送距离×距离费率+偏远附加费+渠道附加费；金额组件按行ROUND_HALF_UP到分后求和。"),
 ("双仓归属","最优仓较主责仓节约>0.30元/单时改派，否则保留主责仓；容量例外单独标注。"),
 ("平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对。"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(14,1,"渠道×省份订单输入快照（附件02只读镜像）").font=TF; ws.merge_cells("A14:H14")
for j,h in enumerate(["明细键","省份","大区","渠道","原始省内映射订单","转入订单","转出订单","未识别补充分配"],1): put(ws,15,j,h,bold=True,fill=HDR)
for row,r in enumerate(ORDER_ROWS,16):
    vals=[r["key"],r["province"],r["macro"],r["channel"],r["raw"],r["in"],r["out"],r["unmapped"]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j>=5 else None)
ws.cell(172,1,"省份仓配矩阵快照（附件04只读镜像）").font=TF; ws.merge_cells("A172:N172")
prov_headers=["省份","大区","偏远等级","偏远附加费","华东仓距离","华北仓距离","华南仓距离","西南仓距离","当前仓","主责仓","华东仓覆盖","华北仓覆盖","华南仓覆盖","西南仓覆盖"]
for j,h in enumerate(prov_headers,1): put(ws,173,j,h,bold=True,fill=HDR)
for row,p in enumerate(PROVINCES,174):
    elig=eligibility(p)
    vals=[p,MACRO_REGION[p],REMOTE_TIER[p][0],float(REMOTE_TIER[p][1]),*DISTANCE_KM[p],CURRENT_WAREHOUSE[p],PRIMARY_WAREHOUSE[p],*["是" if w in elig else "否" for w in WAREHOUSES]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=NUM2 if j==4 else INT if j in (5,6,7,8) else None)
ws.cell(206,1,"仓库主数据快照（附件04只读镜像）").font=TF; ws.merge_cells("A206:G206")
for j,h in enumerate(["仓库","城市","所在省","基础费/单","距离费率/公里","年处理能力","状态"],1): put(ws,207,j,h,bold=True,fill=HDR)
for row,w in enumerate(WAREHOUSES,208):
    m=WAREHOUSE_MASTER[w]
    vals=[w,m["city"],m["province"],float(m["base"]),float(m["rate"]),m["capacity"],m["status"]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=NUM2 if j==4 else '0.0000' if j==5 else INT if j==6 else None)
ws.cell(213,1,"渠道附加费快照（附件04只读镜像）").font=TF; ws.merge_cells("A213:C213")
for j,h in enumerate(["渠道","渠道附加费/单","说明"],1): put(ws,214,j,h,bold=True,fill=HDR)
for row,c in enumerate(CHANNELS,215):
    put(ws,row,1,c); put(ws,row,2,float(CHANNEL_SURCHARGE[c]),fmt=NUM2); put(ws,row,3,"渠道服务差异，不影响仓间归属比较")
ws.cell(221,1,"地址修正台账快照（附件03只读镜像）").font=TF; ws.merge_cells("A221:G221")
for j,h in enumerate(["案例ID","渠道","来源省份","目标省份","订单数","问题类型","证据说明"],1): put(ws,222,j,h,bold=True,fill=HDR)
for row,case in enumerate(case_rows,223):
    vals=case[:7]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j==5 else None)
ws.cell(238,1,"优化参数快照（附件05只读镜像）").font=TF; ws.merge_cells("A238:C238")
for j,h in enumerate(["参数","取值","说明"],1): put(ws,239,j,h,bold=True,fill=HDR)
param_rows=[
 ("重叠归属成本容差",float(OVERLAP_TOLERANCE),"常规归属稳定性容差，单位元/单"),
 ("远程专线单票节约",float(REMOTE_LANE_SAVING),"远程五省长尾线路议价机会参数，单位元/单"),
 ("容量约束","硬上限","优化后任何仓库不得超过年处理能力"),
 ("优化边界","现有仓网内重排+远程线路议价","不做新仓选址、不关闭仓库、不引入海外仓"),
]
for row,(a,b,cnote) in enumerate(param_rows,240):
    put(ws,row,1,a); put(ws,row,2,b,fmt=NUM2 if isinstance(b,float) else None); put(ws,row,3,cnote)
autowidth(ws,[24,14,14,14,16,14,14,16,14,14,14,14,14,14]); wrap_all(ws,1)

# Save and independent readback validation.
deliverable_name="国内全渠道订单年度空间分布审计报告.xlsx"
path=os.path.join(DEL,deliverable_name)
formula_count=len(EXPECT)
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
assert wv["订单空间还原"]["E164"].value == "通过"
assert wv["省级分布明细"]["E42"].value == "通过"
assert wv["双仓归属复核"]["U22"].value in ("一致","偏差")
assert wv["网络优化机会"]["E19"].value is not None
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

# ---------- stats, spec, docs and forbidden-brand scan ----------
TODAY=date.today().isoformat()
def money_text(x): return f"{q2(x):,.2f}"
def dec_text(x,places=2):
    q=Decimal(1).scaleb(-places)
    return f"{D(x).quantize(q,rounding=ROUND_HALF_UP):,.{places}f}"
def int_text(x): return f"{int(x):,}"
def pct_text(x): return pct6(x)

skill_desc="履约网络规划工作流是「供应链与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖订单空间分布、集中度、区域分级、履约成本与网络优化建议的全链路分析。"
roles="供应链分析师、履约网络规划经理、仓储运营经理、数据分析专员、渠道运营经理、物流成本分析师"
ability_options="还原订单空间分布口径 ||| 计算集中度与区域分级 ||| 分析履约成本与距离结构 ||| 识别网络优化机会 ||| 输出可审计分析报告 [5/5]"

cr_texts=[pct_text(CR1),pct_text(CR3),pct_text(CR5),pct_text(CR10)]
grade_order_text="、".join(f"{g}{GRADE_STATS[g]['count']}省/{int_text(GRADE_STATS[g]['orders'])}单" for g in GRADES)
boundary_text="、".join(f"{r['province']}{pct_text(r['share'])}{r['grade']}" for r in PROVINCE_ROWS if r["boundary"]=="压线")
channel_text="、".join(f"{c}{int_text(CHANNEL_STATS[c]['orders'])}单({pct_text(CHANNEL_STATS[c]['share'])})" for c in CHANNELS)
wh_text="、".join(f"{w}{int_text(WAREHOUSE_STATS[w]['orders'])}单/利用率{pct_text(WAREHOUSE_STATS[w]['utilization'])}" for w in WAREHOUSES)
band_text="、".join(f"{b}{int_text(BAND_STATS[b]['orders'])}单({pct_text(BAND_STATS[b]['share'])})" for b in DISTANCE_BANDS)

prompt=f"""你是{ENTITY}供应链分析师。数据冻结日为{DATA_FREEZE.isoformat()}，请基于{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}完整12个月国内订单，还原棉朵BloomBaby年度国内全渠道订单空间分布，输出《国内全渠道订单年度空间分布审计报告.xlsx》，供履约网络规划、仓库容量排程、远程线路议价和区域运营复盘使用。

现提供：附件01分析任务书与还原口径；附件02渠道×省份订单修正输入明细（天猫/京东/抖音/拼多多/私域×大陆31省，共155行，含原始省内映射订单、转入、转出、未识别补充分配）；附件03地址清洗与空间映射台账；附件04仓配距离成本矩阵（华东仓/华北仓/华南仓/西南仓、容量、覆盖、距离、费率）；附件05区域分级与网络优化约束。

请完成：①按“还原订单=原始省内映射订单+转入订单-转出订单+未识别补充分配”还原空间分布，核对转入=转出、未识别桥接和155行非负；②按省份计算订单占比、降序累计、CR1/CR3/CR5/CR10和HHI；③按核心≥5%、重点3%~5%、培育1%~3%、长尾<1%分级，正确处理四川5.000000%、陕西3.000000%、吉林1.000000%下界压线；④计算渠道、大区、距离带、仓库维度的订单、成本、单均成本、加权距离结构；⑤识别新疆/甘肃/宁夏/青海/西藏远程长尾的订单占比、成本占比和成本强度倍数；⑥复核双仓覆盖重叠区归属，最优仓较主责仓节约>0.30元/单才改派，福建、江西、湖北等判例必须留痕；⑦在现有国内仓网内识别网络优化机会，处理华东仓容量超载、江西归属偏差、福建容量例外和远程专线议价，不做新仓选址；⑧输出可审计报告，所有计数、成本组件、仓库重排和百分比闭合，勾稽差为0。

注意：本题只分析国内全渠道大陆订单，不含港澳台、海外仓、跨境线路、境外订单或外币口径；T4才是跨境订单含海外仓视角。金额用Decimal+ROUND_HALF_UP保留2位，百分比保留6位小数；附件只提供输入，不直接给最终集中度、分级、成本或优化结果。"""

golden=f"""《国内全渠道订单年度空间分布审计报告》目标结论
（{ENTITY} · {PERIOD_START.isoformat()}至{PERIOD_END.isoformat()} · 数据冻结日{DATA_FREEZE.isoformat()}）

一、空间分布还原
全国还原订单{int_text(RESTORED_TOTAL)}单，覆盖大陆31省和天猫/京东/抖音/拼多多/私域五渠道。原始省内映射订单{int_text(RAW_TOTAL)}单，仓配误归属转入{int_text(TRANSFER_IN_TOTAL)}单、转出{int_text(TRANSFER_OUT_TOTAL)}单，未识别补充分配{int_text(UNMAPPED_TOTAL)}单；桥接公式{int_text(RAW_TOTAL)}+{int_text(TRANSFER_IN_TOTAL)}-{int_text(TRANSFER_OUT_TOTAL)}+{int_text(UNMAPPED_TOTAL)}={int_text(RESTORED_TOTAL)}，差异0。155行省份×渠道明细全部非负。渠道结构为{channel_text}。

二、集中度与区域分级
订单量前三省为广东{int_text(PROVINCE_TOTALS['广东'])}单、江苏{int_text(PROVINCE_TOTALS['江苏'])}单、浙江{int_text(PROVINCE_TOTALS['浙江'])}单。CR1/CR3/CR5/CR10分别为{cr_texts[0]}/{cr_texts[1]}/{cr_texts[2]}/{cr_texts[3]}，HHI为{dec_text(HHI,6)}（{dec_text(HHI10000,3)}万点制）。区域分级为{grade_order_text}。压线判例为{boundary_text}，均按下界包含规则处理；长尾省份为新疆、甘肃、海南、宁夏、青海、西藏。

三、履约成本与距离结构
现有四仓履约成本总额{money_text(TOTAL_COST)}元，单均{dec_text(AVG_COST_PER_ORDER,4)}元，加权平均配送距离{dec_text(AVG_DISTANCE,2)}km。成本组件为基础费{money_text(TOTAL_BASE_COST)}元、距离成本{money_text(TOTAL_DISTANCE_COST)}元、偏远附加{money_text(TOTAL_REMOTE_COST)}元、渠道附加{money_text(TOTAL_CHANNEL_COST)}元，组件合计与总额差0.00元。距离带结构为{band_text}。仓库负荷为{wh_text}；华东仓超过年处理能力{int_text(SH_EXCESS)}单。

四、远程长尾
远程长尾组（新疆/甘肃/宁夏/青海/西藏）订单{int_text(REMOTE_ORDERS)}单，占{pct_text(REMOTE_ORDER_SHARE)}；履约成本{money_text(REMOTE_COST)}元，占{pct_text(REMOTE_COST_SHARE)}；成本强度倍数为{dec_text(REMOTE_INTENSITY,3)}，单均成本{dec_text(REMOTE_AVG_COST,4)}元，加权距离{dec_text(REMOTE_AVG_DISTANCE,2)}km。远程长尾订单占比低但成本占比显著更高，不能用规模小直接忽略。

五、双仓覆盖重叠区归属
重叠覆盖省份{OVERLAP_PROVINCE_COUNT}个、订单{int_text(OVERLAP_ORDERS)}单。福建华东仓/华南仓成本差{dec_text(FUJIAN['saving_vs_primary'],2)}元/单，未超过0.30元/单容差，保留主责华东仓；湖北次优差异也未触发改派，保留华东仓；江西华东仓/华南仓成本差{dec_text(JIANGXI['saving_vs_primary'],2)}元/单，超过容差，常规规则应改派华南仓，当前归属偏差1省。江西全量{int_text(OP1_ORDERS)}单改派可节约{money_text(OP1_SAVING)}元/年。

六、网络优化机会
在现有国内仓网内，先执行江西{int_text(OP1_ORDERS)}单常规归属纠偏；华东仓仍超载{int_text(SH_EXCESS-OP1_ORDERS)}单，再启用福建容量例外改派{int_text(OP2_ORDERS)}单，节约{money_text(OP2_SAVING)}元/年，使华东仓重排后恰好等于{int_text(WAREHOUSE_STATS['华东仓']['capacity'])}单硬上限；远程专线议价按{dec_text(OP3_UNIT_SAVING,2)}元/单测算，覆盖{int_text(OP3_ORDERS)}单，节约{money_text(OP3_SAVING)}元/年。三项年化节约合计{money_text(TOTAL_OP_SAVING)}元。优化只做现有仓网重排与线路议价，不做新仓选址、不关闭仓库、不引入海外仓。

七、审计闭合
报告须保留155行渠道×省份还原、31省分级、CR/HHI、渠道/大区/距离带、四仓成本容量、双仓归属复核和三项优化机会。31省订单、五渠道订单、七大区订单、四距离带订单、四仓订单均等于{int_text(TOTAL_ORDERS)}单；成本组件勾稽差0.00元；重排后订单守恒且四仓均不超过容量。"""

steps=[
 "锁定范围与口径：以2025-11-01至2026-10-31完整12个月为年度窗口，只覆盖大陆31省和五个国内渠道；排除港澳台、海外仓、跨境线路和境外订单。",
 "还原空间分布：用附件02原始省内映射、转入、转出和未识别补充分配逐行还原155行订单，并用附件03台账核对转入=转出、未识别桥接和非负约束。",
 "计算集中度与分级：按省份汇总还原订单，降序计算占比、累计占比、CR1/CR3/CR5/CR10和HHI；按下界包含、上界排除规则判定核心/重点/培育/长尾，并单列四川、陕西、吉林压线。",
 "分析成本与距离：按仓库距离、基础费、距离费率、偏远附加和渠道附加计算行级成本，汇总渠道、大区、距离带和仓库结构，复核成本组件与订单公里。",
 "复核双仓归属：只在覆盖矩阵为“是”的仓库间比较仓基础费+距离成本+偏远附加费；节约>0.30元/单才改派，否则保留主责仓，逐省标注一致或偏差。",
 "识别网络优化机会：先纠偏江西，再按华东仓硬容量启用福建例外改派，最后测算远程五省专线议价；重排后验证订单守恒和容量不超限。",
 "编制可审计报告：保留源数据快照、公式、判例、闭合校验和优化假设；所有计数、金额、占比和重排桥接勾稽差为0。",
]

rubrics=[
 ["订单空间分布还原口径完整","必须使用“原始省内映射订单+转入订单-转出订单+未识别补充分配”还原155行；全国订单为%s单，桥接差为0","空间分布还原是后续集中度、成本和优化分析的底座，口径错会污染全部结果","附件01还原口径、附件02明细、交付物订单空间还原","原始%s+转入%s-转出%s+未识别%s=还原%s；31×5=155行，容差±0","允许调整列顺序，但四类输入分项、桥接公式和逐行非负校验必须保留","直接用渠道导出省份字段作为最终分布，或只做全国汇总不能逐行还原——还原口径失败"],
 ["地址清洗与未识别证据复算正确","7条仓配误归属案例转入=转出各%s单，7条未识别补充分配合计%s单；台账、明细、交付物三处必须一致","仓库地址、转运中心和客服代填不代表收货省；未识别订单必须有下级地址证据才能分配","附件03地址修正台账、交付物订单空间还原/口径说明与快照","转入%s单、转出%s单、未识别%s单；修正案例14条，容差±0","允许增加证据类型说明，但不得改变转入、转出、未识别的方向和省份","把上海/天津/广东/四川仓库所在地当收货省，或把无证据订单随意摊派——空间映射错误"],
 ["集中度CR与HHI计算正确","CR1/CR3/CR5/CR10必须为%s/%s/%s/%s，HHI为%s、万点制%s","CR反映头部省份集中，HHI反映全部分布集中，二者不能互相替代","交付物省级分布明细、集中度与分级","广东/江苏/浙江为前三；CR容差±0.000001个百分点，HHI容差±0.000001","允许同时展示0-1和万点制HHI，但必须说明口径并保持数值一致","只用CR5替代HHI、按原始订单而非还原订单计算、或未降序累计——集中度错误"],
 ["区域分级与压线边界正确","核心/重点/培育/长尾省份数为7/7/11/6；四川5.000000%%入核心、陕西3.000000%%入重点、吉林1.000000%%入培育","区域分级直接影响仓网保障层级，边界包含规则是本题关键判例","附件05区域分级规则、交付物省级分布明细/集中度与分级","四类订单量为%s/%s/%s/%s单，占比合计100.000000%%，容差±0","允许增加经营解释，但阈值、下界包含、上界排除和31省互斥闭合不得改变","把5.000000%%压线排除出核心、按四舍五入后百分比分级、或省份落入多类——分级错误"],
 ["履约成本与距离结构计算正确","成本总额%s元、单均%s元、加权平均距离%skm；基础/距离/偏远/渠道四组件合计必须等于总额","成本结构解释仓网服务质量，距离结构解释网络覆盖效率，二者必须同时分析","附件04仓配距离成本矩阵、交付物成本距离结构","基础费%s元、距离成本%s元、偏远附加%s元、渠道附加%s元；金额容差±0.01","允许增加线路或承运商维度，但不得改变四项成本组件和行级到分舍入","只用总成本不拆组件、忽略渠道附加、或订单公里与成本无法闭合——成本结构错误"],
 ["渠道、大区与距离带结构闭合","五渠道、七大区、四距离带订单合计均等于%s单；渠道结构须为%s","多维结构交叉可以防止单一视角误判，所有维度都必须回到同一订单总量","交付物集中度与分级","渠道/大区/距离带订单闭合差均为0；百分比保留6位小数","允许改变表格顺序，但五渠道、七大区和四距离带口径不能少","只看渠道不看空间、把大区和行政区域混用、或各维度合计不一致——结构闭合失败"],
 ["偏远省份长尾识别正确","远程长尾组新疆/甘肃/宁夏/青海/西藏订单%s单、订单占比%s、成本占比%s、强度倍数%s","偏远长尾的核心是订单占比低但成本高，识别后可指导专线议价和共配策略","交付物分析结论总览/成本距离结构","远程成本%s元、单均%s元、加权距离%skm；容差金额±0.01、比例±0.000001","允许把海南作为地理长尾讨论，但远程长尾成本组必须保持新疆/甘肃/宁夏/青海/西藏五省","因订单量小删除偏远省份、用订单占比代替成本占比、或未计算强度倍数——长尾识别失败"],
 ["双仓覆盖重叠区归属判定正确","重叠覆盖省份8个；福建保留华东仓、湖北保留华东仓、江西应改派华南仓；归属偏差省份仅江西1个","重叠区归属需要同时考虑覆盖资格、成本差和服务稳定容差，不能简单选最近仓","附件04覆盖矩阵、附件05重叠归属规则、交付物双仓归属复核","容差0.30元/单；江西差%s元/单应改派，福建差%s元/单未超容差；容差±0.01","允许增加服务水平约束，但必须保留成本容差和主责仓稳定性规则","直接按最短距离改派、忽略覆盖资格、或未区分福建与江西判例——归属判定错误"],
 ["网络优化机会与容量重排正确","华东仓超载%s单；江西改派%s单、福建容量例外%s单、远程专线覆盖%s单；年化节约合计%s元","优化机会必须在现有国内仓网内落地，且容量硬上限不能被分析结论忽略","附件04仓库容量、附件05优化约束、交付物网络优化机会","重排后华东仓%s单，恰好等于容量；四仓订单合计%s单，容量校验失败0个","允许增加敏感性分析，但不得把新仓选址、海外仓或关仓方案混入本题","只做定性建议、不处理华东仓超载、重排后订单不守恒或容量仍超限——优化失败"],
 ["可审计报告与勾稽质量（加分项）","报告应保留源数据快照、真实公式、OOXML缓存、计数/金额/比例/重排闭合校验；所有勾稽差为0且公式回读零误差","加分项考察结果能否被供应链、仓储、财务和数据分析角色独立复核","交付物全部8张工作表、stats.json","至少覆盖155行还原、31省分级、8个重叠省份、4仓容量、3项优化机会；公式缓存回读误差0","允许增加图表或管理层摘要，但不得牺牲源数据快照、判例留痕和闭合校验","只给静态数字、无公式缓存、无边界判例或勾稽差非零——不构成可审计交付"],
]
# 填充 rubrics 中的动态占位，避免在答案文本里遗漏实算数字。
rubrics[0][1]=rubrics[0][1] % int_text(RESTORED_TOTAL)
rubrics[0][4]=rubrics[0][4] % (int_text(RAW_TOTAL),int_text(TRANSFER_IN_TOTAL),int_text(TRANSFER_OUT_TOTAL),int_text(UNMAPPED_TOTAL),int_text(RESTORED_TOTAL))
rubrics[1][1]=rubrics[1][1] % (int_text(TRANSFER_IN_TOTAL),int_text(UNMAPPED_TOTAL))
rubrics[1][4]=rubrics[1][4] % (int_text(TRANSFER_IN_TOTAL),int_text(TRANSFER_OUT_TOTAL),int_text(UNMAPPED_TOTAL))
rubrics[2][1]=rubrics[2][1] % (pct_text(CR1),pct_text(CR3),pct_text(CR5),pct_text(CR10),dec_text(HHI,6),dec_text(HHI10000,3))
rubrics[3][4]=rubrics[3][4] % (int_text(GRADE_STATS['核心区域']['orders']),int_text(GRADE_STATS['重点区域']['orders']),int_text(GRADE_STATS['培育区域']['orders']),int_text(GRADE_STATS['长尾区域']['orders']))
rubrics[4][1]=rubrics[4][1] % (money_text(TOTAL_COST),dec_text(AVG_COST_PER_ORDER,4),dec_text(AVG_DISTANCE,2))
rubrics[4][4]=rubrics[4][4] % (money_text(TOTAL_BASE_COST),money_text(TOTAL_DISTANCE_COST),money_text(TOTAL_REMOTE_COST),money_text(TOTAL_CHANNEL_COST))
rubrics[5][1]=rubrics[5][1] % (int_text(TOTAL_ORDERS),channel_text)
rubrics[6][1]=rubrics[6][1] % (int_text(REMOTE_ORDERS),pct_text(REMOTE_ORDER_SHARE),pct_text(REMOTE_COST_SHARE),dec_text(REMOTE_INTENSITY,3))
rubrics[6][4]=rubrics[6][4] % (money_text(REMOTE_COST),dec_text(REMOTE_AVG_COST,4),dec_text(REMOTE_AVG_DISTANCE,2))
rubrics[7][4]=rubrics[7][4] % (dec_text(JIANGXI['saving_vs_primary'],2),dec_text(FUJIAN['saving_vs_primary'],2))
rubrics[8][1]=rubrics[8][1] % (int_text(SH_EXCESS),int_text(OP1_ORDERS),int_text(OP2_ORDERS),int_text(OP3_ORDERS),money_text(TOTAL_OP_SAVING))
rubrics[8][4]=rubrics[8][4] % (int_text(POST_WH['华东仓']['after']),int_text(TOTAL_ORDERS))
for _r in rubrics:
    for _i,_v in enumerate(_r):
        if isinstance(_v,str): _r[_i]=_v.replace("%%","%")

spec={
 "tid":TID,"s2":"履约网络规划工作流","s3":"分析订单空间分布","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"8年供应链分析、履约网络规划与物流成本审计经验，主导过国内全渠道订单空间分布还原、省级集中度/HHI分析、区域分级、仓配成本距离结构拆解、双仓覆盖归属复核和现有仓网容量重排；熟悉地址清洗、未识别订单证据分配、偏远长尾成本强度分析、Decimal金额舍入和可审计Excel底稿编制。",
 "prompt":prompt,
 "attach_list":"附件01_分析任务书与还原口径.xlsx；附件02_渠道省份订单明细.xlsx；附件03_地址清洗与空间映射台账.xlsx；附件04_仓配距离成本矩阵.xlsx；附件05_区域分级与网络优化约束.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为订单空间分布审计不是单表汇总。附件01锁定国内范围、还原公式、集中度/分级/成本口径和T4区隔；附件02提供31省×5渠道的原始映射、转入、转出、未识别四类输入；附件03提供地址修正证据和别名映射；附件04提供四仓距离、费率、容量、偏远附加和覆盖矩阵；附件05提供区域分级阈值、双仓归属容差、容量例外和远程专线议价参数。缺任一附件，空间还原、成本距离、双仓判例或网络优化均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":f"{deliverable_name}（deliverables/，8个工作表：分析结论总览/订单空间还原/省级分布明细/集中度与分级/成本距离结构/双仓归属复核/网络优化机会/口径说明与快照，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出核心指标和远程长尾；空间还原保留155行输入到还原桥接；省级明细保留31省占比、累计、分级和压线；集中度表交叉展示区域、大区、渠道和距离带；成本距离表保留四项成本组件和订单公里；双仓归属表逐省复核覆盖资格、成本差和容差；优化表处理江西改派、福建容量例外、远程专线议价及重排后容量；说明表保存源数据快照。压缩会丢失证据链和审计轨迹。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"供应链分析师"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="还原订单空间分布口径 \\|\\|\\| 计算集中度与区域分级 \\|\\|\\| 分析履约成本与距离结构 \\|\\|\\| 识别网络优化机会 \\|\\|\\| 输出可审计分析报告 [5/5]"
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

棉朵BloomBaby {PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}完整12个月国内全渠道订单空间分布。对象覆盖天猫、京东、抖音、拼多多、私域五个渠道和中国大陆31个省级单位。任务链路为地址清洗与空间还原→集中度CR/HHI→区域分级→履约成本与距离结构→双仓覆盖归属复核→现有仓网优化机会→可审计报告。

## 与 T4 区隔

- 本题是**纯国内全渠道**订单，空间范围只含大陆31省。
- 本题不含港澳台、海外仓、跨境线路、境外订单、外币或关务口径。
- T4为跨境订单空间分布，含海外仓覆盖视角和跨境线路成本距离结构。
- 本题的网络优化只限现有国内四仓重排和远程线路议价，不做新仓选址。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一契约；`ability_pick=[0,1,2,3,4]`。能力串保持原文 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 订单：还原{int_text(RESTORED_TOTAL)}单；原始{int_text(RAW_TOTAL)}单，转入{int_text(TRANSFER_IN_TOTAL)}、转出{int_text(TRANSFER_OUT_TOTAL)}、未识别{int_text(UNMAPPED_TOTAL)}，桥接差0。
- 集中度：CR1/CR3/CR5/CR10={cr_texts[0]}/{cr_texts[1]}/{cr_texts[2]}/{cr_texts[3]}；HHI={dec_text(HHI,6)}。
- 分级：核心{GRADE_STATS['核心区域']['count']}、重点{GRADE_STATS['重点区域']['count']}、培育{GRADE_STATS['培育区域']['count']}、长尾{GRADE_STATS['长尾区域']['count']}；压线=四川5.000000%、陕西3.000000%、吉林1.000000%。
- 成本：总额{money_text(TOTAL_COST)}元，单均{dec_text(AVG_COST_PER_ORDER,4)}元，加权距离{dec_text(AVG_DISTANCE,2)}km。
- 远程长尾：订单{int_text(REMOTE_ORDERS)}单，订单占比{pct_text(REMOTE_ORDER_SHARE)}，成本占比{pct_text(REMOTE_COST_SHARE)}，强度{dec_text(REMOTE_INTENSITY,3)}倍。
- 归属与优化：重叠覆盖{OVERLAP_PROVINCE_COUNT}省；江西偏差1省；华东仓超载{int_text(SH_EXCESS)}单；三项年化节约{money_text(TOTAL_OP_SAVING)}元。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_分析任务书与还原口径.xlsx、附件02_渠道省份订单明细.xlsx、附件03_地址清洗与空间映射台账.xlsx、附件04_仓配距离成本矩阵.xlsx、附件05_区域分级与网络优化约束.xlsx
- `deliverables/`（1）：国内全渠道订单年度空间分布审计报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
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
| 场景 | 国内全渠道订单年度空间分布：集中度、区域分级、成本距离结构、双仓归属与网络优化 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：还原订单空间分布口径、计算集中度与区域分级、分析履约成本与距离结构、识别网络优化机会、输出可审计分析报告。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 年度窗口：{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}；数据冻结日{DATA_FREEZE.isoformat()}。
- 范围：大陆31省×5国内渠道=155行，不含港澳台、海外仓、跨境线路和境外订单。
- 还原：原始省内映射订单+转入订单-转出订单+未识别补充分配。
- 分级：核心≥5%、重点3%~5%、培育1%~3%、长尾<1%；下界包含、上界排除。
- 成本：仓基础费+距离×费率+偏远附加+渠道附加；金额组件行级Decimal+ROUND_HALF_UP到分。
- 双仓归属：最优仓较主责仓节约>0.30元/单才改派；容量例外必须单列。

## 与 T4 的实质区隔

T4是跨境订单空间分布，含海外仓覆盖视角、跨境线路、境外目的地、币种与关务边界。本题是纯国内全渠道年度分布，只看大陆31省和天猫/京东/抖音/拼多多/私域，不引入海外仓或跨境线路。本题的优化识别也限制在现有国内仓网重排与远程线路议价，不进入新仓选址。

## 边界判例

- 区域分级压线：四川恰好5.000000%入核心区域，陕西恰好3.000000%入重点区域，吉林恰好1.000000%入培育区域。
- 偏远省份长尾：新疆/甘肃/宁夏/青海/西藏订单{int_text(REMOTE_ORDERS)}单，订单占比{pct_text(REMOTE_ORDER_SHARE)}，成本占比{pct_text(REMOTE_COST_SHARE)}，强度{dec_text(REMOTE_INTENSITY,3)}倍。
- 双仓覆盖重叠区：福建成本差{dec_text(FUJIAN['saving_vs_primary'],2)}元/单未超容差，保留华东仓；江西成本差{dec_text(JIANGXI['saving_vs_primary'],2)}元/单超过容差，应改派华南仓；容量例外只允许福建部分订单在华东仓超载后改派。

## 关键数字（stats.json实算）

- 还原桥接：{int_text(RAW_TOTAL)}+{int_text(TRANSFER_IN_TOTAL)}-{int_text(TRANSFER_OUT_TOTAL)}+{int_text(UNMAPPED_TOTAL)}={int_text(RESTORED_TOTAL)}，差{CLOSURE_DIFFS['order_restore_bridge']}。
- 集中度：CR1/CR3/CR5/CR10={cr_texts[0]}/{cr_texts[1]}/{cr_texts[2]}/{cr_texts[3]}；HHI={dec_text(HHI,6)}，万点制{dec_text(HHI10000,3)}。
- 分级：{grade_order_text}；闭合差{CLOSURE_DIFFS['grade_order_sum']}。
- 成本：总额{money_text(TOTAL_COST)}元；组件={money_text(TOTAL_BASE_COST)}+{money_text(TOTAL_DISTANCE_COST)}+{money_text(TOTAL_REMOTE_COST)}+{money_text(TOTAL_CHANNEL_COST)}；勾稽差0.00。
- 仓库：{wh_text}；华东仓超载{int_text(SH_EXCESS)}单。
- 优化：江西{int_text(OP1_ORDERS)}单、福建例外{int_text(OP2_ORDERS)}单、远程{int_text(OP3_ORDERS)}单；年化节约{money_text(TOTAL_OP_SAVING)}元。
- 公式：{formula_count}个；OOXML缓存{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_分析任务书与还原口径.xlsx、附件02_渠道省份订单明细.xlsx、附件03_地址清洗与空间映射台账.xlsx、附件04_仓配距离成本矩阵.xlsx、附件05_区域分级与网络优化约束.xlsx
- deliverables/：国内全渠道订单年度空间分布审计报告.xlsx（{len(wb.sheetnames)}表）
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

def jsonable(v):
    if isinstance(v,Decimal): return float(v)
    if isinstance(v,(date,datetime)): return v.isoformat()
    if isinstance(v,dict): return {k:jsonable(x) for k,x in v.items()}
    if isinstance(v,(list,tuple)): return [jsonable(x) for x in v]
    return v

stats={
 "tid":TID,"generated_date":TODAY,"period_start":PERIOD_START.isoformat(),"period_end":PERIOD_END.isoformat(),"data_freeze":DATA_FREEZE.isoformat(),
 "scope":"中国大陆31省；天猫/京东/抖音/拼多多/私域；纯国内订单，不含海外仓和跨境线路",
 "province_count":31,"channel_count":len(CHANNELS),"detail_row_count":len(ORDER_ROWS),"restored_order_total":RESTORED_TOTAL,
 "raw_mapped_order_total":RAW_TOTAL,"transfer_in_total":TRANSFER_IN_TOTAL,"transfer_out_total":TRANSFER_OUT_TOTAL,"unmapped_allocated_total":UNMAPPED_TOTAL,
 "misroute_case_count":len(MISROUTE_CASES),"unmapped_case_count":len(UNMAPPED_CASES),
 "channel_stats":CHANNEL_STATS,"province_rows":PROVINCE_ROWS,
 "concentration":{"cr1":CR1,"cr3":CR3,"cr5":CR5,"cr10":CR10,"hhi":HHI,"hhi10000":HHI10000,
   "cr1_pct6":pct_text(CR1),"cr3_pct6":pct_text(CR3),"cr5_pct6":pct_text(CR5),"cr10_pct6":pct_text(CR10)},
 "grade_stats":GRADE_STATS,"grade_boundary_cases":[{"province":r["province"],"share":r["share"],"share_pct6":pct_text(r["share"]),"grade":r["grade"]} for r in PROVINCE_ROWS if r["boundary"]=="压线"],
 "macro_stats":MACRO_STATS,"distance_band_stats":BAND_STATS,
 "cost":{"total":TOTAL_COST,"base_component":TOTAL_BASE_COST,"distance_component":TOTAL_DISTANCE_COST,"remote_component":TOTAL_REMOTE_COST,"channel_component":TOTAL_CHANNEL_COST,
   "avg_cost_per_order":AVG_COST_PER_ORDER,"total_order_km":TOTAL_ORDER_KM,"avg_distance":AVG_DISTANCE},
 "remote_longtail":{"provinces":REMOTE_LONGTAIL_PROVINCES,"orders":REMOTE_ORDERS,"order_share":REMOTE_ORDER_SHARE,"cost":REMOTE_COST,"cost_share":REMOTE_COST_SHARE,
   "intensity":REMOTE_INTENSITY,"avg_cost":REMOTE_AVG_COST,"avg_distance":REMOTE_AVG_DISTANCE,"order_share_pct6":pct_text(REMOTE_ORDER_SHARE),"cost_share_pct6":pct_text(REMOTE_COST_SHARE)},
 "warehouse_stats":WAREHOUSE_STATS,"overlap":{"province_count":OVERLAP_PROVINCE_COUNT,"orders":OVERLAP_ORDERS,"deviation_count":OVERLAP_DEVIATION_COUNT,
   "deviation_provinces":[r["province"] for r in OVERLAP_ROWS if r["deviation"]=="偏差"],"rule_annual_saving":RULE_ANNUAL_SAVING,
   "jiangxi_unit_saving":JIANGXI["unit_saving"],"fujian_unit_saving":FUJIAN["saving_vs_primary"],"tolerance":OVERLAP_TOLERANCE},
 "optimization":{"op1_orders":OP1_ORDERS,"op1_unit_saving":OP1_UNIT_SAVING,"op1_saving":OP1_SAVING,
   "op2_orders":OP2_ORDERS,"op2_unit_saving":OP2_UNIT_SAVING,"op2_saving":OP2_SAVING,
   "op3_orders":OP3_ORDERS,"op3_unit_saving":OP3_UNIT_SAVING,"op3_saving":OP3_SAVING,"total_saving":TOTAL_OP_SAVING,
   "post_warehouse":POST_WH,"east_excess_before":SH_EXCESS},
 "closure_differences":CLOSURE_DIFFS,
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits,
}
json.dump(jsonable(stats),open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"orders":RESTORED_TOTAL,"cr5":float(CR5),"hhi":float(HHI),"cost_total":float(TOTAL_COST),"remote_orders":REMOTE_ORDERS,"optimization_saving":float(TOTAL_OP_SAVING),"stats":"tmp/stats.json"},ensure_ascii=False))
