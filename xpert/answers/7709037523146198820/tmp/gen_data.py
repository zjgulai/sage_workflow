#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037523146198820 棉朵BloomBaby 2026Q2跨境履约路线决策与成本测算。

场景：棉朵BloomBaby 2026Q2 新品常态化备货期，12个SKU在10个渠道市场组合
（Amazon/独立站/TikTok Shop/Mercado Libre × 美国/英国/德国/巴西）上的
跨境履约路线选型。三条候选路线：美国海外仓(R-OW)、亚马逊FBA(R-FBA)、
跨境直发专线(R-DROP)。任务链：履约路线可行性核验→渠道时效承诺匹配→
产能约束与溢出分配→跨境履约成本测算→合规资质约束应用→路线决策输出。
与已提交 T1(7709037410340310803, Q4大促SKU×目的国×渠道订单级分配)区隔：
本题为Q2新品常态化季度备货，决策单元为SKU×渠道市场组合的季度需求，
核心新增渠道SLA承诺匹配、产能溢出分配与合规资质约束应用。
"""
import json
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from datetime import date
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037523146198820"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
PERIOD = "2026Q2"                      # 计划期：2026年二季度新品常态化备货
PLANNING_MONTHS = 3                    # 季度=3个月，固定费按季度口径
RETURN_FEE = 3.50                      # 单位退货处理费 USD
DROP_MAX_KG = 2.0                      # 直发小包单件毛重上限 kg
BAND_LIGHT_MAX = 0.80                  # 重量段界：毛重≤0.80kg=轻小件
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

D = lambda x: Decimal(str(x))
def money(x):
    return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def f2(x):
    return float(money(x))
def r6(x):
    return float(D(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP))

# ================= 维度主数据（输入规则，非计算结果） =================
# 渠道市场组合（10个）：(front_id, 渠道, 市场, 渠道时效承诺天数)
FRONTS = [
    ("AMZ-US", "Amazon",        "US", 4),
    ("AMZ-UK", "Amazon",        "UK", 4),
    ("AMZ-DE", "Amazon",        "DE", 5),
    ("DTC-US", "独立站",         "US", 12),
    ("DTC-UK", "独立站",         "UK", 12),
    ("DTC-DE", "独立站",         "DE", 14),
    ("DTC-BR", "独立站",         "BR", 20),
    ("TT-US",  "TikTok Shop",   "US", 4),
    ("TT-UK",  "TikTok Shop",   "UK", 4),
    ("ML-BR",  "Mercado Libre", "BR", 20),
]
FRONT = {f[0]: f for f in FRONTS}

# 三条履约路线：(code, 名称, 覆盖市场, 各市场履约时效天数, 各市场季度产能上限件,
#              季度固定费USD, 退货率)
ROUTES = [
    ("R-OW",  "美国海外仓（洛杉矶3PL）", {"US": 3},  {"US": 12500}, 7800.00, 0.06),
    ("R-FBA", "亚马逊FBA",               {"US": 2, "UK": 2, "DE": 3},
                                          {"US": 12500, "UK": 8000, "DE": 4200}, 0.00, 0.08),
    ("R-DROP", "跨境直发专线（小包）",    {"US": 10, "UK": 12, "DE": 14, "BR": 16},
                                          {"US": 6000, "UK": 4200, "DE": 2600, "BR": 8500}, 1200.00, 0.04),
]
RT = {r[0]: r for r in ROUTES}
RT_CODE = [r[0] for r in ROUTES]

# SKU主数据：(code, 名称, 品类, 毛重kg, 体积L, 申报单价USD)
SKUS = [
    ("SLP-01", "婴儿纯棉睡袋",     "SLP", 0.65, 4.2,  32.00),
    ("SLP-02", "婴儿分腿睡袋",     "SLP", 0.72, 4.8,  38.00),
    ("SLP-03", "四季恒温睡袋",     "SLP", 0.85, 5.5,  45.00),
    ("SHS-01", "防摔学步鞋·网面",  "SHS", 0.78, 3.1,  42.00),
    ("SHS-02", "防摔学步鞋·皮面",  "SHS", 0.86, 3.4,  48.00),
    ("SHS-03", "室内软底学步鞋",   "SHS", 0.95, 3.8,  55.00),
    ("FDM-01", "辅食机·基础款",    "FDM", 1.45, 6.8,  95.00),
    ("FDM-02", "辅食机·蒸煮一体",  "FDM", 1.62, 7.5, 115.00),
    ("FDM-03", "辅食机·专业多功能","FDM", 2.35, 9.2, 128.00),
    ("TBG-01", "母婴出行包·双肩",  "TBG", 1.15, 8.5,  46.00),
    ("TBG-02", "母婴出行包·登机箱","TBG", 1.85,12.5,  62.00),
    ("TBG-03", "大容量周末包",     "TBG", 1.55,11.0,  58.00),
]
SKU = {s[0]: s for s in SKUS}
CATS = {"SLP": "婴儿睡袋", "SHS": "防摔学步鞋", "FDM": "婴儿辅食机", "TBG": "母婴出行包"}

def band_of(weight):
    return "轻小件" if weight <= BAND_LIGHT_MAX else "标准件"

# 品类×市场 进口资质要求文本
CERT_REQ = {
    ("SLP", "US"): "CPC儿童产品认证+追踪标签",
    ("SLP", "UK"): "UKCA标志",
    ("SLP", "DE"): "CE标志+GPSR通用产品安全法规",
    ("SLP", "BR"): "INMETRO纺织品强制认证",
    ("SHS", "US"): "CPC儿童产品认证",
    ("SHS", "UK"): "UKCA标志",
    ("SHS", "DE"): "CE标志",
    ("SHS", "BR"): "INMETRO鞋类强制认证",
    ("FDM", "US"): "FDA食品接触备案+UL电气安全",
    ("FDM", "UK"): "UKCA标志+电气安全测试",
    ("FDM", "DE"): "CE标志+LVD低电压指令",
    ("FDM", "BR"): "INMETRO电器认证+ANVISA备案",
    ("TBG", "US"): "CPC儿童产品认证（按儿童箱包）",
    ("TBG", "UK"): "UKCA标志",
    ("TBG", "DE"): "CE标志",
    ("TBG", "BR"): "INMETRO箱包强制认证",
}
# SKU×市场 资质状态：已取得 / 办理中 / 未取得（默认已取得，显式覆盖）
CERT_STATUS = {}
for s in SKUS:
    for m in ("US", "UK", "DE", "BR"):
        CERT_STATUS[(s[0], m)] = "已取得"
for key, st in {
    ("SLP-02", "UK"): "办理中",
    ("SHS-03", "DE"): "未取得",
    ("FDM-01", "BR"): "未取得",
    ("FDM-02", "BR"): "未取得",
    ("FDM-03", "BR"): "未取得",
    ("TBG-01", "BR"): "办理中",
    ("TBG-03", "UK"): "办理中",
}.items():
    CERT_STATUS[key] = st

# 目的国直发小包免税额度 USD（仅约束R-DROP）
DE_MINIMIS = {"US": 800.00, "UK": 170.00, "DE": 165.00, "BR": 60.00}

# 路线×市场×品类 准入规则（FBA品类ungating等）
GATE_RULES = [
    ("R-FBA", "DE", "FDM", "FBA德国站厨房电器品类未完成ungating，禁售"),
]
GATE_BLOCK = {(g[0], g[1], g[2]) for g in GATE_RULES}

# 单位履约成本参数：key=(route,market,band) -> (头程干线费, 仓内操作费, 末端派送费)
COST_PARAMS = {
    ("R-OW",  "US", "轻小件"): (0.00, 1.10, 3.30),
    ("R-OW",  "US", "标准件"): (0.00, 1.10, 4.90),
    ("R-FBA", "US", "轻小件"): (0.00, 3.40, 0.82),
    ("R-FBA", "US", "标准件"): (0.00, 5.60, 0.82),
    ("R-FBA", "UK", "轻小件"): (0.00, 3.90, 0.40),
    ("R-FBA", "UK", "标准件"): (0.00, 6.30, 0.40),
    ("R-FBA", "DE", "轻小件"): (0.00, 4.10, 0.45),
    ("R-FBA", "DE", "标准件"): (0.00, 6.60, 0.45),
    ("R-DROP", "US", "轻小件"): (2.20, 0.55, 2.50),
    ("R-DROP", "US", "标准件"): (2.20, 0.55, 3.80),
    ("R-DROP", "UK", "轻小件"): (2.60, 0.70, 2.90),
    ("R-DROP", "UK", "标准件"): (2.60, 0.70, 4.20),
    ("R-DROP", "DE", "轻小件"): (2.80, 0.75, 3.10),
    ("R-DROP", "DE", "标准件"): (2.80, 0.75, 4.50),
    ("R-DROP", "BR", "轻小件"): (3.20, 0.90, 3.60),
    ("R-DROP", "BR", "标准件"): (3.20, 0.90, 5.00),
}
def fulfill_cost(route, market, band):
    a, b, c = COST_PARAMS[(route, market, band)]
    return money(D(str(a)) + D(str(b)) + D(str(c)))

def unit_total(route, market, band):
    """含退货单位成本 = 履约成本 + 退货率×退货处理费"""
    return money(fulfill_cost(route, market, band) + D(str(RT[route][5])) * D(str(RETURN_FEE)))

# ================= 需求计划（SKU×渠道市场组合，2026Q2季度件数） =================
DEMAND_SPEC = [
    # ---- US 前台 ----
    ("SLP-01", "AMZ-US", 2600), ("SLP-01", "DTC-US", 1100), ("SLP-01", "TT-US", 1400),
    ("SLP-02", "AMZ-US", 1800), ("SLP-02", "DTC-US",  800), ("SLP-02", "TT-US", 1100),
    ("SHS-01", "AMZ-US", 2000), ("SHS-01", "DTC-US",  900), ("SHS-01", "TT-US", 1300),
    ("FDM-01", "AMZ-US", 1700), ("FDM-01", "DTC-US",  700),
    ("FDM-03", "AMZ-US",  900), ("FDM-03", "DTC-US",  500),
    ("TBG-01", "AMZ-US", 1900), ("TBG-01", "DTC-US", 1000), ("TBG-01", "TT-US", 1200),
    ("TBG-02", "AMZ-US", 1600), ("TBG-02", "DTC-US",  800),
    ("TBG-03", "AMZ-US", 1400), ("TBG-03", "DTC-US",  700), ("TBG-03", "TT-US",  900),
    # ---- UK 前台 ----
    ("SLP-02", "AMZ-UK", 1700), ("SLP-02", "DTC-UK",  900), ("SLP-02", "TT-UK", 1000),
    ("SHS-02", "AMZ-UK", 1500), ("SHS-02", "DTC-UK",  700),
    ("FDM-02", "AMZ-UK", 1300), ("FDM-02", "DTC-UK",  600),
    ("TBG-01", "AMZ-UK", 1600), ("TBG-01", "DTC-UK",  800), ("TBG-01", "TT-UK",  900),
    ("TBG-03", "AMZ-UK", 1200), ("TBG-03", "DTC-UK",  600),
    # ---- DE 前台 ----
    ("SLP-03", "AMZ-DE", 1400), ("SLP-03", "DTC-DE",  800),
    ("SHS-03", "AMZ-DE", 1000), ("SHS-03", "DTC-DE",  700),
    ("FDM-02", "DTC-DE",  900),
    ("FDM-03", "AMZ-DE",  800), ("FDM-03", "DTC-DE",  500),
    ("TBG-02", "AMZ-DE", 1200), ("TBG-02", "DTC-DE",  700),
    ("TBG-03", "DTC-DE",  600),
    # ---- BR 前台 ----
    ("SLP-01", "ML-BR",   2200), ("SLP-01", "DTC-BR", 1000),
    ("SLP-02", "DTC-BR",   900),
    ("SHS-02", "ML-BR",   1700), ("SHS-02", "DTC-BR",  800),
    ("SHS-03", "DTC-BR",   700),
    ("FDM-01", "DTC-BR",   600),
    ("TBG-01", "DTC-BR",  1000),
    ("TBG-02", "DTC-BR",   900),
    ("TBG-03", "DTC-BR",   800),
]

# ================= 计算引擎 =================
def route_market_key(route, market):
    return f"{route}|{market}"

def cost_key(route, market, band):
    return f"{route}|{market}|{band}"

def sku_market_key(sku, market):
    return f"{sku}|{market}"

DEMAND = []
for i, (sku, front, qty) in enumerate(DEMAND_SPEC, 1):
    fid, ch, mkt, promise = FRONT[front]
    s = SKU[sku]
    cat = s[2]
    band = band_of(s[3])
    cert_st = CERT_STATUS[(sku, mkt)]
    cert_req = CERT_REQ[(cat, mkt)]
    # 逐路线可行性
    feas = {}
    for rc, rname, days_map, cap_map, fixed, ret in ROUTES:
        ok_market = mkt in days_map
        ok_time = ok_market and days_map[mkt] <= promise
        ok_weight = (rc != "R-DROP") or (s[3] <= DROP_MAX_KG)
        ok_value = (rc != "R-DROP") or (s[5] <= DE_MINIMIS[mkt])
        ok_gate = (rc, mkt, cat) not in GATE_BLOCK
        feas[rc] = bool(ok_market and ok_time and ok_weight and ok_value and ok_gate)
    DEMAND.append(dict(
        id=f"DEM-{i:03d}", sku=sku, sname=s[1], cat=cat, weight=s[3], volume=s[4],
        price=s[5], band=band, front=front, channel=ch, market=mkt,
        promise=promise, qty=qty, cert_status=cert_st, cert_req=cert_req,
        feas=feas))

# 合规阻断：SKU×市场资质未取得 → 不参与路线分配
for d in DEMAND:
    d["blocked_cert"] = (d["cert_status"] == "未取得")
    d["cert_risk"] = (d["cert_status"] == "办理中")
    d["feasible_routes"] = [rc for rc in RT_CODE if d["feas"][rc]] if not d["blocked_cert"] else []

# 首选路线（无产能约束的单位总成本最优；并列取时效短者再取路线码序）
for d in DEMAND:
    fr = d["feasible_routes"]
    if fr:
        d["primary"] = min(fr, key=lambda rc: (float(unit_total(rc, d["market"], d["band"])),
                                              RT[rc][2][d["market"]], rc))
        # 首选成本须唯一：保证Excel MIN首匹配与Python排序结果一致（无并列决胜歧义）
        costs = sorted(float(unit_total(rc, d["market"], d["band"])) for rc in fr)
        assert len(costs) == 1 or costs[0] != costs[1], ("首选成本并列", d["id"], costs[:2])
    else:
        d["primary"] = None

# ---------- 产能约束与溢出分配（确定性贪心：最受限需求优先，路线按单位总成本升序） ----------
order = sorted((d for d in DEMAND if not d["blocked_cert"] and d["feasible_routes"]),
               key=lambda d: (len(d["feasible_routes"]), d["promise"], d["id"]))
used = {(rc, m): 0 for rc, _, dm, cm, _, _ in ROUTES for m in dm}
ALLOC = []
aid = 0
for d in order:
    remaining = d["qty"]
    routes_sorted = sorted(d["feasible_routes"],
                           key=lambda rc: (float(unit_total(rc, d["market"], d["band"])),
                                           RT[rc][2][d["market"]], rc))
    d["route_order"] = routes_sorted
    for rc in routes_sorted:
        if remaining <= 0:
            break
        cap = RT[rc][3][d["market"]]
        residual = cap - used[(rc, d["market"])]
        take = min(remaining, max(0, residual))
        if take > 0:
            aid += 1
            ALLOC.append(dict(id=f"ALC-{aid:03d}", demand=d["id"], route=rc,
                              qty=take, sku=d["sku"], market=d["market"],
                              band=d["band"], channel=d["channel"], front=d["front"]))
            used[(rc, d["market"])] += take
            remaining -= take
    d["allocated"] = d["qty"] - remaining
    d["gap"] = remaining
    d["alloc_routes"] = [a["route"] for a in ALLOC if a["demand"] == d["id"]]
    # 状态判定
    if d["gap"] > 0:
        d["status"] = "产能缺口"
    elif len(set(d["alloc_routes"])) > 1 or (d["alloc_routes"] and d["alloc_routes"][0] != d["primary"]):
        d["status"] = "产能溢出"
    else:
        d["status"] = "正常分配"

for d in DEMAND:
    if d["blocked_cert"]:
        d["status"] = "合规阻断"
        d["allocated"], d["gap"], d["alloc_routes"] = 0, d["qty"], []
    elif not d["feasible_routes"]:
        d["status"] = "无可行路线"
        d["allocated"], d["gap"], d["alloc_routes"] = 0, d["qty"], []

# ---------- 断言与统计 ----------
N_DEM = len(DEMAND)
assert N_DEM == len(DEMAND_SPEC)
TOTAL_DEMAND = sum(d["qty"] for d in DEMAND)
TOTAL_ALLOC = sum(a["qty"] for a in ALLOC)
TOTAL_GAP = sum(d["gap"] for d in DEMAND)
assert TOTAL_ALLOC + TOTAL_GAP == TOTAL_DEMAND
for (rc, m), u in used.items():
    assert u <= RT[rc][3][m], (rc, m, u, RT[rc][3][m])
for d in DEMAND:
    s = sum(a["qty"] for a in ALLOC if a["demand"] == d["id"])
    assert s == d["allocated"] == d["qty"] - d["gap"]

CNT_STATUS = Counter(d["status"] for d in DEMAND)
CNT_FRONT = Counter(d["front"] for d in DEMAND)
DEMAND_BY_ID = {d["id"]: d for d in DEMAND}
CNT_CERT = Counter(d["cert_status"] for d in DEMAND if d["market"] in ("US", "UK", "DE", "BR"))
N_FEAS_DIST = Counter(len(d["feasible_routes"]) for d in DEMAND)
N_FEAS_CELLS = sum(len(d["feasible_routes"]) for d in DEMAND)

# 路线级汇总
ROUTE_SUM = {}
for rc, rname, dm, cm, fixed, ret in ROUTES:
    qty = sum(a["qty"] for a in ALLOC if a["route"] == rc)
    line_cost = sum(money(D(a["qty"]) * unit_total(rc, a["market"], a["band"])) for a in ALLOC if a["route"] == rc)
    fixed_fee = D(str(fixed)) if qty > 0 else D("0")
    ROUTE_SUM[rc] = dict(name=rname, qty=qty, line_cost=line_cost,
                         fixed=fixed_fee, total=money(line_cost + fixed_fee),
                         markets={m: sum(a["qty"] for a in ALLOC if a["route"] == rc and a["market"] == m) for m in dm})
GRAND_COST = money(sum(v["total"] for v in ROUTE_SUM.values()))
ALLOC_COST_CHECK = money(sum(money(D(a["qty"]) * unit_total(a["route"], a["market"], a["band"])) for a in ALLOC)
                          + sum(v["fixed"] for v in ROUTE_SUM.values()))
assert ALLOC_COST_CHECK == GRAND_COST

print("demand_rows=", N_DEM, "alloc_rows=", len(ALLOC), "total_demand=", TOTAL_DEMAND,
      "allocated=", TOTAL_ALLOC, "gap=", TOTAL_GAP)
print("status:", dict(CNT_STATUS))
print("feasible_count_dist:", dict(N_FEAS_DIST), "feasible_cells=", N_FEAS_CELLS)
print("route_qty:", {k: v["qty"] for k, v in ROUTE_SUM.items()})
print("route_cost:", {k: float(v["total"]) for k, v in ROUTE_SUM.items()}, "grand=", float(GRAND_COST))
for rc in RT_CODE:
    for m in RT[rc][3]:
        print(f"  cap {rc}|{m}: used={used[(rc,m)]} cap={RT[rc][3][m]}")

# ================= workbook helpers =================
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, INTG = '0.00', '0.000000%', '#,##0', '0.000000'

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
    c.alignment = Alignment(wrap_text=True, vertical="center",
                            horizontal="right" if fmt else "left")
    return c

def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None, start=4):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] else wb.active
    if ws.title == "Sheet":
        ws.title = name
    ws.cell(1, 1, title).font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1):
        put(ws, 3, j, h, bold=True, fill=HDR)
    ws.row_dimensions[3].height = 32
    for i, row in enumerate(rows, start):
        for j, v in enumerate(row, 1):
            put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths:
        autowidth(ws, widths)
    if notes:
        for k, n in enumerate(notes, start + len(rows)):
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
    for (s, coord), v in CACHE.items():
        byfile.setdefault(sm[s], {})[coord] = v
    for fn, vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals:
                continue
            v = vals[c.attrib["r"]]
            if isinstance(v, str):
                c.attrib["t"] = "str"
            else:
                c.attrib.pop("t", None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None:
                ve = ET.SubElement(c, f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v, str) else repr(float(v))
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

def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))

def xcountif(rng, criteria):
    return sum(1 for value in flatten(rng) if value == criteria)

def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]
    criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0]))
               if all(values[i] == criterion for values, criterion in zip(ranges, criteria)))

def xsumif(rng, criteria, sumrng):
    values = flatten(rng)
    sums = flatten(sumrng)
    return sum((s for value, s in zip(values, sums) if value == criteria), 0)

def xsumifs(*args):
    sumrng = flatten(args[0])
    ranges = [flatten(x) for x in args[1::2]]
    criteria = args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng))
                if all(values[i] == criterion for values, criterion in zip(ranges, criteria))), 0)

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
    parts = []
    depth = 0
    in_string = False
    start = 0
    i = 0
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
        return f'__L{len(literals)-1}__'
    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    expr = expr.replace('_xlfn.STDEV.S', 'STDEV_S')
    pattern = (r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|"
               r"(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?")
    def ref(match):
        sheet = match.group(1)
        first = (match.group(2) or match.group(4)).replace('$', '')
        last = match.group(3) or match.group(5)
        if last:
            return f'CELL({sheet!r},{first!r},{last.replace("$","")!r})'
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
        if isinstance(raw, bool):
            return raw
        return raw
    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row]
                           for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet, address)
    def stdev_s(*args):
        values = [float(v) for v in flatten(args)]
        mean = sum(values) / len(values)
        return (sum((v - mean) ** 2 for v in values) / (len(values) - 1)) ** 0.5
    env = {'CELL': cell, 'IF': lambda condition, yes, no: yes if condition else no,
           'IFERROR': lambda value, fallback: value,
           'AND': lambda *args: all(flatten(args)), 'OR': lambda *args: any(flatten(args)),
           'ROUND': xl_round,
           'SUM': lambda *args: sum((float(v) for v in flatten(args)), 0.0),
           'COUNTIF': xcountif, 'COUNTIFS': xcountifs,
           'SUMIF': xsumif, 'SUMIFS': xsumifs,
           'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')),
           'AVERAGE': lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
           'MIN': lambda *args: min(flatten(args)), 'MAX': lambda *args: max(flatten(args)),
           'STDEV_S': stdev_s,
           'ABS': abs, 'VLOOKUP': xvlookup, 'LEN': lambda value: len(excel_text(value))}
    return eval(expr, {'__builtins__': {}}, env)

def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row
                if c.data_type == 'f']
    expected_keys = {(s, coord) for (s, coord) in EXPECT}
    actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys - expected_keys)[:5],
                                          sorted(expected_keys - actual_keys)[:5])
    cache = {}
    errors = []
    max_error = 0.0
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

def count_formulas(wb):
    return sum(1 for ws in wb for row in ws for c in row if c.data_type == 'f')

# ================= attachments（5份输入件，不含结果数字） =================
# 附件01：履约路线选择任务书与口径规则
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "任务书", f"{ENTITY} · 跨境履约路线选择任务书",
    ["项目", "内容"], [
    ["计划期", f"{PERIOD}（2026年二季度新品常态化备货，季度口径）"],
    ["决策主体", f"{COMPANY}（品牌：{ENTITY}）跨境履约团队"],
    ["决策对象", "12个SKU在10个渠道市场组合上的季度备货履约路线选型"],
    ["候选路线", "R-OW美国海外仓（洛杉矶3PL）、R-FBA亚马逊FBA、R-DROP跨境直发专线（小包）"],
    ["决策单元", "SKU×渠道市场组合（front），每单元给出季度需求件数与唯一/拆分路线分配"],
    ["输出", "跨境履约路线决策与成本测算报告.xlsx"],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"],
], [16, 110])
sheet_table(wb, "可行性核验规则", f"{ENTITY} · 履约路线可行性核验规则", ["约束维度", "判定规则", "说明"], [
    ["市场覆盖", "路线覆盖市场清单须包含该单元市场", "R-OW仅美国；R-FBA覆盖美/英/德；R-DROP覆盖美/英/德/巴西"],
    ["渠道时效承诺", "路线该市场履约时效天数 ≤ 渠道承诺时效天数", "承诺为渠道对买家公示的绑定时效，逐渠道×市场给定"],
    ["合规资质", "SKU×市场资质状态=未取得 → 该单元合规阻断，不参与分配", "办理中可履约但须标注合规风险；已取得正常"],
    ["物理限制", "R-DROP单件毛重≤2.0kg", "超限直发小包不可行，须走仓配路线"],
    ["清关额度", "R-DROP单件申报单价≤目的国直发免税额度", "超免税额度须正式清关，直发小包不可行"],
    ["渠道准入", "路线×市场×品类准入规则（如FBA德国站厨房电器未ungating）", "命中准入规则的组合判不可行"],
    ["可行路线数", "满足全部约束的路线集合", "可行路线数=0 → 无可行路线，须重新选品或开拓新路线"],
], [16, 52, 72])
sheet_table(wb, "分配与决策规则", f"{ENTITY} · 产能约束分配与决策规则", ["规则项", "规则", "说明"], [
    ["分配顺序", "按（可行路线数升序→渠道承诺天数升序→需求行ID升序）处理需求单元", "最受限单元优先获得产能，减少无解与缺口"],
    ["路线优先级", "单元内按单位含退货成本升序尝试可行路线", "成本=履约成本+退货率×退货处理费"],
    ["产能约束", "路线×市场季度产能上限，先到先得占用", "占用量=该路线该市场全部分配件数合计"],
    ["溢出分配", "首选路线产能不足时，余量依次溢出至次优可行路线", "单元可拆分至多3条路线"],
    ["产能缺口", "全部可行路线产能耗尽仍有余量 → 缺口件数单列", "缺口须给出处置建议（扩容/改期/换线）"],
    ["首选路线", "无产能约束下单位含退货成本最低的可行路线", "用于对比实际分配与无约束最优的差异"],
    ["决策状态", "合规阻断/无可行路线/产能缺口/产能溢出/正常分配 五态互斥", "优先级：合规阻断→无可行路线→产能缺口→产能溢出→正常分配"],
], [16, 56, 72])
sheet_table(wb, "成本与统计口径", f"{ENTITY} · 成本测算与统计闭合口径", ["口径项", "规则", "说明"], [
    ["计划期", f"{PERIOD}季度，固定费按季度口径", "三条路线季度固定费见附件04"],
    ["单位履约成本", "头程干线费+仓内操作费+末端派送费，按路线×市场×重量段", "重量段：毛重≤0.80kg轻小件、>0.80kg标准件"],
    ["单位含退货成本", "履约成本+退货率×退货处理费（USD 3.50/件）", "用于路线优先级与行成本核算"],
    ["行成本", "分配量×单位含退货成本", "分配明细逐行核算"],
    ["路线总成本", "Σ行成本+季度固定费（该路线有分配时启用）", "固定费：R-OW USD7,800、R-DROP USD1,200、R-FBA USD0"],
    ["总成本", "三条路线总成本合计", "与分配明细行成本+固定费勾稽差=0"],
    ["金额精度", "Decimal+ROUND_HALF_UP保留2位", "费率保留6位小数"],
    ["勾稽要求", "已分配量+缺口量=需求量；分配量合计=路线占用量；行成本合计=路线总成本-固定费", "所有勾稽差必须为0"],
], [16, 56, 72])
wb.save(os.path.join(ATT, "附件01_履约路线选择任务书与口径规则.xlsx"))

# 附件02：渠道时效承诺台账
wb = openpyxl.Workbook(); wb.remove(wb.active)
promise_rows = [[f[0], f[1], f[2], f[3],
                 {"Amazon": "平台配送时效承诺（Prime/标准达标线）",
                  "独立站": "官网公示配送时效承诺",
                  "TikTok Shop": "平台履约时效承诺（48h发货+配送达标线）",
                  "Mercado Libre": "平台全站达时效承诺"}[f[1]],
                 {4: "超时按平台罚则与买家体验赔付", 5: "同左",
                  12: "超时影响转化与复购", 14: "同左", 20: "长尾市场时效容忍度"}[f[3]]]
                for f in FRONTS]
sheet_table(wb, "渠道时效承诺", f"{ENTITY} · 渠道×市场时效承诺台账（{PERIOD}适用）",
    ["前台ID", "渠道", "市场", "承诺时效天数", "承诺口径", "超时影响"],
    promise_rows, [12, 14, 8, 14, 44, 40],
    {4: INT},
    ["承诺时效天数为渠道对买家公示的绑定时效上限；路线履约时效须≤承诺才可行。"])
sheet_table(wb, "时效匹配口径", f"{ENTITY} · 时效承诺匹配口径", ["项目", "口径", "说明"], [
    ["承诺天数", "渠道×市场唯一绑定承诺值", "取自平台服务条款/官网公示"],
    ["路线时效", "路线在该市场的订单全程履约天数（出库→妥投）", "见附件04路线资源参数"],
    ["匹配判定", "路线时效≤承诺天数 → 时效达标可行", "不达标路线不可行，不参与分配"],
    ["时效余量", "承诺天数-路线时效天数", "余量越大时效越宽松，分配后逐行核算"],
], [16, 40, 72])
wb.save(os.path.join(ATT, "附件02_渠道时效承诺台账.xlsx"))

# 附件03：SKU参数与备货需求计划
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "SKU参数", f"{ENTITY} · 12个SKU参数（{PERIOD}在售）",
    ["SKU编码", "SKU名称", "品类", "单件毛重kg", "单件体积L", "申报单价USD", "重量段"],
    [[s[0], s[1], CATS[s[2]], s[3], s[4], s[5], band_of(s[3])] for s in SKUS],
    [12, 22, 12, 12, 12, 14, 10], {4: '0.00', 6: NUM2},
    ["重量段界：毛重≤0.80kg为轻小件、>0.80kg为标准件；申报单价用于直发免税额度核验。"])
demand_rows = []
for i, (sku, front, qty) in enumerate(DEMAND_SPEC, 1):
    fid, ch, mkt, promise = FRONT[front]
    demand_rows.append([f"DEM-{i:03d}", sku, CATS[SKU[sku][2]], front, ch, mkt, qty])
sheet_table(wb, "备货需求计划", f"{ENTITY} · {PERIOD}备货需求计划（SKU×渠道市场组合）",
    ["需求行ID", "SKU编码", "品类", "前台", "渠道", "市场", "季度需求件数"],
    demand_rows, [12, 12, 12, 14, 14, 8, 14], {7: INT},
    ["季度需求件数为该SKU在该渠道市场组合的{PERIOD}备货预测；前台→渠道/市场映射见附件02。"])
sheet_table(wb, "需求口径", f"{ENTITY} · 需求计划口径", ["项目", "口径", "说明"], [
    ["决策单元", "SKU×渠道市场组合", "同一SKU在不同前台分别决策"],
    ["需求量", "季度备货件数", "覆盖该前台全部订单需求"],
    ["品类", "SLP睡袋/SHS学步鞋/FDM辅食机/TBG出行包", "用于合规资质与准入规则匹配"],
    ["前台", "渠道×市场组合（10个）", "Amazon×3、独立站×4、TikTok Shop×2、Mercado Libre×1"],
], [16, 40, 72])
wb.save(os.path.join(ATT, "附件03_SKU参数与备货需求计划.xlsx"))

# 附件04：履约路线资源与成本参数
wb = openpyxl.Workbook(); wb.remove(wb.active)
route_rows = []
for rc, rname, dm, cm, fixed, ret in ROUTES:
    for m in ("US", "UK", "DE", "BR"):
        if m in dm:
            route_rows.append([rc, rname, m, dm[m], cm[m], f2(fixed) if m == list(dm)[0] else 0.0,
                               f"{ret:.6f}"])
        else:
            route_rows.append([rc, rname, m, "不覆盖", "—", 0.0, f"{ret:.6f}"])
sheet_table(wb, "路线资源参数", f"{ENTITY} · 三条履约路线资源参数（{PERIOD}季度）",
    ["路线代码", "路线名称", "市场", "履约时效天数", "季度产能上限件", "季度固定费USD", "退货率"],
    route_rows, [12, 26, 8, 14, 16, 14, 10],
    {4: INT, 5: INT, 6: NUM2, 7: PCT6},
    ["产能上限为该路线在该市场的{PERIOD}季度可履约件数上限；固定费仅在路线有分配时按季度启用"
     "（R-OW列首市场行示意，实际按路线启用一次）。"])
cost_rows = []
for rc, rname, dm, cm, fixed, ret in ROUTES:
    for m in ("US", "UK", "DE", "BR"):
        for band in ("轻小件", "标准件"):
            if (rc, m) in [(r, mm) for r, _, dd, _, _, _ in ROUTES for mm in dd]:
                a, b, c = COST_PARAMS[(rc, m, band)]
                cost_rows.append([rc, m, band, a, b, c, f2(D(str(a)) + D(str(b)) + D(str(c)))])
            else:
                cost_rows.append([rc, m, band, 0.0, 0.0, 0.0, 0.0])
sheet_table(wb, "单位成本参数", f"{ENTITY} · 单位履约成本参数（USD/件，按重量段）",
    ["路线代码", "市场", "重量段", "头程干线费", "仓内操作费", "末端派送费", "履约成本合计"],
    cost_rows, [12, 8, 10, 12, 12, 12, 14],
    {4: NUM2, 5: NUM2, 6: NUM2, 7: NUM2},
    ["履约成本合计=头程+操作+末端；不覆盖组合成本为0不参与核算；含退货成本=履约成本+退货率×3.50。"])
sheet_table(wb, "清关与物理参数", f"{ENTITY} · 清关额度与物理限制参数", ["参数", "数值", "单位/口径", "说明"], [
    ["退货处理费", "3.50", "USD/件", "单位含退货成本=履约成本+退货率×退货处理费"],
    ["直发小包毛重上限", "2.0", "kg", "R-DROP单件毛重超过即不可行"],
    ["轻小件重量界", "0.80", "kg", "毛重≤0.80kg为轻小件、>0.80kg为标准件"],
    ["美国直发免税额度", "800.00", "USD/件", "R-DROP申报单价超过即不可行（须正式清关）"],
    ["英国直发免税额度", "170.00", "USD/件", "同上"],
    ["德国直发免税额度", "165.00", "USD/件", "同上"],
    ["巴西直发免税额度", "60.00", "USD/件", "同上"],
], [22, 12, 20, 72])
wb.save(os.path.join(ATT, "附件04_履约路线资源与成本参数.xlsx"))

# 附件05：合规资质与准入规则矩阵
wb = openpyxl.Workbook(); wb.remove(wb.active)
req_rows = [[CATS[cat], m, CERT_REQ[(cat, m)]] for cat in ("SLP", "SHS", "FDM", "TBG")
            for m in ("US", "UK", "DE", "BR")]
sheet_table(wb, "品类资质要求", f"{ENTITY} · 品类×市场进口资质要求矩阵", ["品类", "市场", "资质要求"],
    req_rows, [12, 8, 72])
stat_rows = []
for s in SKUS:
    for m in ("US", "UK", "DE", "BR"):
        stat_rows.append([s[0], m, CERT_REQ[(s[2], m)], CERT_STATUS[(s[0], m)]])
sheet_table(wb, "SKU资质状态", f"{ENTITY} · SKU×市场资质办理状态（{PERIOD}适用）",
    ["SKU编码", "市场", "资质要求", "办理状态"], stat_rows, [12, 8, 56, 12],
    {4: INT} if False else None,
    ["办理状态：已取得=合规可行；办理中=可履约但标注合规风险；未取得=合规阻断不参与分配。"])
sheet_table(wb, "准入规则", f"{ENTITY} · 路线×市场×品类准入规则", ["规则", "适用组合", "规则说明"], [
    ["渠道准入", "R-FBA × DE × FDM", "FBA德国站厨房电器品类未完成ungating，辅食机SKU不可走FBA德国"],
    ["物理限制", "R-DROP 全市场", "单件毛重≤2.0kg方可走直发小包"],
    ["清关额度", "R-DROP 全市场", "申报单价≤目的国直发免税额度方可走直发小包"],
    ["市场覆盖", "R-OW/R-FBA/R-DROP", "R-OW仅美国；R-FBA美/英/德；R-DROP美/英/德/巴西"],
], [14, 24, 72])
sheet_table(wb, "合规口径", f"{ENTITY} · 合规资质约束应用口径", ["项目", "口径", "说明"], [
    ["资质层级", "SKU×市场进口资质（与路线无关）+ 路线×市场×品类准入", "两层约束叠加判定可行性"],
    ["合规阻断", "SKU×市场资质未取得 → 该单元不参与任何路线分配", "须先完成资质办理再上架"],
    ["合规风险", "资质办理中 → 可分配但标注风险", "纳入决策明细风险提示"],
    ["准入命中", "命中准入规则的路线判不可行", "如FBA-DE辅食机"],
], [16, 52, 72])
wb.save(os.path.join(ATT, "附件05_合规资质与准入规则矩阵.xlsx"))
print("attachments saved")

# ================= 汇总统计（供总览/文案使用） =================
CAP_GAP_QTY = sum(d["qty"] - d["allocated"] for d in DEMAND if d["status"] == "产能缺口")
BLOCK_QTY = sum(d["qty"] for d in DEMAND if d["status"] == "合规阻断")
NOROUTE_QTY = sum(d["qty"] for d in DEMAND if d["status"] == "无可行路线")
OVERFLOW_QTY = sum(d["qty"] for d in DEMAND if d["status"] == "产能溢出")
NORMAL_QTY = sum(d["qty"] for d in DEMAND if d["status"] == "正常分配")
SPLIT_ROWS = sum(1 for d in DEMAND if len(set(d["alloc_routes"])) > 1)
REROUTE_ROWS = sum(1 for d in DEMAND if d["status"] == "产能溢出" and len(set(d["alloc_routes"])) == 1)
CERT_RISK_ROWS = sum(1 for d in DEMAND if d["cert_risk"] and d["status"] not in ("合规阻断",))
MIN_MARGIN = min((d["promise"] - RT[a["route"]][2][d["market"]] for a in ALLOC for d in [next(x for x in DEMAND if x["id"]==a["demand"])]), default=0)
UNIT_AVG = {rc: float(ROUTE_SUM[rc]["total"] / ROUTE_SUM[rc]["qty"]) if ROUTE_SUM[rc]["qty"] else 0 for rc in RT_CODE}
print("cap_gap=", CAP_GAP_QTY, "block=", BLOCK_QTY, "noroute=", NOROUTE_QTY,
      "overflow_rows_qty=", OVERFLOW_QTY, "normal_qty=", NORMAL_QTY)
print("split_rows=", SPLIT_ROWS, "reroute_rows=", REROUTE_ROWS, "cert_risk_rows=", CERT_RISK_ROWS,
      "min_margin=", MIN_MARGIN)
print("unit_avg=", {k: round(v, 4) for k, v in UNIT_AVG.items()})

# ================= deliverable =================
# 快照表行位（公式唯一数据源；行位由数据量决定）
SNAP = "'参数快照'"
RM_R = f"{SNAP}!$A$13:$F$24"      # 路线市场参数 12行
RT_R = f"{SNAP}!$A$28:$D$30"      # 路线参数 3行
CT_R = f"{SNAP}!$A$34:$J$57"      # 成本参数 24行
FR_R = f"{SNAP}!$A$61:$D$70"      # 渠道承诺 10行
SK_R = f"{SNAP}!$A$74:$F$85"      # SKU参数 12行
CERT_R = f"{SNAP}!$A$89:$E$136"   # 合规状态 48行
DM_R = f"{SNAP}!$A$140:$B$143"    # 免税额度 4行
FEA = "'可行性核验'"
FEE_R = f"{SNAP}!$B$6"            # 退货处理费 3.5
MAXKG_R = f"{SNAP}!$B$7"          # 直发毛重上限 2.0
BANDMAX_R = f"{SNAP}!$B$8"        # 轻小件界 0.8
FEA_ALL = f"{FEA}!$A$4:$U$56"     # 可行性全表
ALLOC_Q = "$I$19:$I$67"; ALLOC_RT = "$H$19:$H$67"; ALLOC_MK = "$F$19:$F$67"
ALLOC_LC = "$L$19:$L$67"; ALLOC_DM = "$B$19:$B$67"; ALLOC_BD = "$G$19:$G$67"
ALLOC_ALL = "$A$19:$P$67"
# 列级范围（供多条件SUMIFS，避免&拼接）
RM_RT = "'参数快照'!$B$13:$B$24"; RM_MK = "'参数快照'!$C$13:$C$24"
RM_COV = "'参数快照'!$D$13:$D$24"; RM_DAY = "'参数快照'!$E$13:$E$24"; RM_CAP = "'参数快照'!$F$13:$F$24"
CT_RT = "'参数快照'!$B$34:$B$57"; CT_MK = "'参数快照'!$C$34:$C$57"; CT_BD = "'参数快照'!$D$34:$D$57"
CT_FUL = "'参数快照'!$H$34:$H$57"; CT_UNIT = "'参数快照'!$J$34:$J$57"

# ---------- 决策总览 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "决策总览"
ws.cell(1, 1, f"{ENTITY} · 跨境履约路线决策与成本测算报告（{PERIOD}）").font = TF
ws.merge_cells("A1:D1")
params = [
    (3, "计划期", PERIOD, None), (4, "SKU数", len(SKUS), INT), (5, "渠道市场前台数", len(FRONTS), INT),
    (6, "候选路线数", len(ROUTES), INT), (7, "需求单元数", ("=COUNTA('可行性核验'!A4:A56)", N_DEM), INT),
    (8, "分配记录数", ("=COUNTA('产能溢出分配'!A19:A67)", len(ALLOC)), INT),
    (9, "退货处理费USD/件", (f"={FEE_R}", 3.5), NUM2),
]
for row, label, val, fmt in params:
    put(ws, row, 1, label, bold=True)
    put(ws, row, 2, val, fmt=fmt)
for j, h in enumerate(["模块", "结果", "依据"], 1):
    put(ws, 12, j, h, bold=True, fill=HDR)
S = FEA; P = "'产能溢出分配'"; C = "'成本测算'"; MX = "'路线决策明细'"
overview = [
    ["需求总量（件）", (f"=SUM({S}!G4:G56)", float(TOTAL_DEMAND)), "需求明细合计"],
    ["已分配量（件）", (f"=SUM({P}!{ALLOC_Q})", float(TOTAL_ALLOC)), "分配明细合计"],
    ["缺口量（件）", (f"=SUM({MX}!K4:K56)", float(TOTAL_GAP)), "需求-已分配"],
    ["正常分配", (f'=COUNTIF({MX}!N4:N56,"正常分配")', CNT_STATUS["正常分配"]), "五态互斥"],
    ["产能溢出", (f'=COUNTIF({MX}!N4:N56,"产能溢出")', CNT_STATUS["产能溢出"]), "次优路线承接"],
    ["产能缺口", (f'=COUNTIF({MX}!N4:N56,"产能缺口")', CNT_STATUS["产能缺口"]), "产能耗尽"],
    ["无可行路线", (f'=COUNTIF({MX}!N4:N56,"无可行路线")', CNT_STATUS["无可行路线"]), "约束全不满足"],
    ["合规阻断", (f'=COUNTIF({MX}!N4:N56,"合规阻断")', CNT_STATUS["合规阻断"]), "资质未取得"],
    ["状态合计", (f"=SUM(B16:B20)", N_DEM), "五态互斥合计=需求行数"],
    ["可行路线=0", (f'=COUNTIF({S}!Q4:Q56,0)', N_FEAS_DIST[0]), "无可行路线+合规阻断"],
    ["可行路线=1", (f'=COUNTIF({S}!Q4:Q56,1)', N_FEAS_DIST[1]), "单一路线"],
    ["可行路线=2", (f'=COUNTIF({S}!Q4:Q56,2)', N_FEAS_DIST[2]), "双路线"],
    ["可行路线=3", (f'=COUNTIF({S}!Q4:Q56,3)', N_FEAS_DIST[3]), "三路线"],
    ["可行路线格数合计", (f"=SUM({S}!Q4:Q56)", N_FEAS_CELLS), "53行×3路线可行格"],
    ["R-OW分配量", (f'=SUMIFS({P}!{ALLOC_Q},{P}!{ALLOC_RT},"R-OW")', ROUTE_SUM["R-OW"]["qty"]), "件"],
    ["R-FBA分配量", (f'=SUMIFS({P}!{ALLOC_Q},{P}!{ALLOC_RT},"R-FBA")', ROUTE_SUM["R-FBA"]["qty"]), "件"],
    ["R-DROP分配量", (f'=SUMIFS({P}!{ALLOC_Q},{P}!{ALLOC_RT},"R-DROP")', ROUTE_SUM["R-DROP"]["qty"]), "件"],
    ["路线分配合计", ("=SUM(B27:B29)", TOTAL_ALLOC), "三路线合计"],
    ["总履约成本USD", (f"={C}!E8", float(GRAND_COST)), "三路线总成本"],
    ["其中固定费USD", (f"={C}!D8", float(sum(v['fixed'] for v in ROUTE_SUM.values()))), "启用路线固定费"],
    ["产能满载市场数", (f'=COUNTIF({P}!H4:H11,"满载")', sum(1 for (rc,m) in used if used[(rc,m)]==RT[rc][3][m])), "产能=上限"],
    ["产能超载违规数", (f"=SUM({P}!I4:I11)", 0), "占用>上限计数"],
    ["时效达标分配记录", (f'=COUNTIF({P}!P19:P67,"达标")', sum(1 for a in ALLOC if (DEMAND_BY_ID[a["demand"]]["promise"]-RT[a["route"]][2][a["market"]])>=0)), "时效余量≥0"],
    ["合规风险单元（办理中）", (f'=COUNTIF({MX}!G4:G56,"办理中")', sum(1 for d in DEMAND if d["cert_status"]=="办理中")), "资质办理中"],
]
_ov_int_rows = {13,14,15,16,17,18,19,20,21,22,23,24,25,26,27,28,29,30,33,34,35,36}
_ov_num_rows = {31,32}
for i, row in enumerate(overview, 13):
    for j, v in enumerate(row, 1):
        fmt = (INT if i in _ov_int_rows else (NUM2 if i in _ov_num_rows else None)) if j == 2 else None
        put(ws, i, j, v, fmt=fmt)
autowidth(ws, [26, 20, 60]); wrap_all(ws, 1)

# ---------- 可行性核验 ----------
ws = wb.create_sheet("可行性核验")
fh = ["需求ID","SKU编码","品类","前台","渠道","市场","需求量","承诺天数","毛重kg","申报单价USD","重量段",
      "资质状态","资质要求","R-OW可行","R-FBA可行","R-DROP可行","可行路线数","首选路线",
      "R-OW单位成本","R-FBA单位成本","R-DROP单位成本"]
ws.cell(1, 1, f"{ENTITY} · 履约路线可行性核验（{PERIOD} · 53个需求单元×3路线）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(fh))
for j, h in enumerate(fh, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 40
RM = RM_R; CT = CT_R; DM = DM_R
for i, d in enumerate(DEMAND):
    r = 4 + i
    vals = [d["id"], d["sku"], d["cat"], d["front"], d["channel"], d["market"], d["qty"],
            d["promise"], d["weight"], d["price"], d["band"], d["cert_status"], d["cert_req"]]
    fmts = {7: INT, 8: INT, 9: '0.00', 10: NUM2}
    for j, v in enumerate(vals, 1):
        put(ws, r, j, v, fmt=fmts.get(j))
    ow = (f'=AND(SUMIFS({RM_COV},{RM_RT},"R-OW",{RM_MK},F{r})=1,'
          f'SUMIFS({RM_DAY},{RM_RT},"R-OW",{RM_MK},F{r})<=H{r},L{r}<>"未取得")')
    fb = (f'=AND(SUMIFS({RM_COV},{RM_RT},"R-FBA",{RM_MK},F{r})=1,'
          f'SUMIFS({RM_DAY},{RM_RT},"R-FBA",{RM_MK},F{r})<=H{r},L{r}<>"未取得",'
          f'OR(F{r}<>"DE",C{r}<>"FDM"))')
    dr = (f'=AND(SUMIFS({RM_COV},{RM_RT},"R-DROP",{RM_MK},F{r})=1,'
          f'SUMIFS({RM_DAY},{RM_RT},"R-DROP",{RM_MK},F{r})<=H{r},L{r}<>"未取得",'
          f'I{r}<={MAXKG_R},J{r}<=VLOOKUP(F{r},{DM},2,FALSE))')
    qc = f"=COUNTIF(N{r}:P{r},TRUE)"
    co = f'=IF(N{r},SUMIFS({CT_UNIT},{CT_RT},"R-OW",{CT_MK},F{r},{CT_BD},K{r}),999999)'
    cf = f'=IF(O{r},SUMIFS({CT_UNIT},{CT_RT},"R-FBA",{CT_MK},F{r},{CT_BD},K{r}),999999)'
    cd = f'=IF(P{r},SUMIFS({CT_UNIT},{CT_RT},"R-DROP",{CT_MK},F{r},{CT_BD},K{r}),999999)'
    pr = (f'=IF(Q{r}=0,"",IF(MIN(S{r},T{r},U{r})=S{r},"R-OW",'
          f'IF(MIN(S{r},T{r},U{r})=T{r},"R-FBA","R-DROP")))')
    d["_exp"] = dict(
        N="R-OW" in d["feasible_routes"], O="R-FBA" in d["feasible_routes"], P="R-DROP" in d["feasible_routes"],
        Q=len(d["feasible_routes"]),
        S=float(unit_total("R-OW", d["market"], d["band"])) if "R-OW" in d["feasible_routes"] else 999999,
        T=float(unit_total("R-FBA", d["market"], d["band"])) if "R-FBA" in d["feasible_routes"] else 999999,
        U=float(unit_total("R-DROP", d["market"], d["band"])) if "R-DROP" in d["feasible_routes"] else 999999,
        R=d["primary"] or "")
    for col, (fml, ev, fmt) in {
        14: (ow, d["_exp"]["N"], None), 15: (fb, d["_exp"]["O"], None), 16: (dr, d["_exp"]["P"], None),
        17: (qc, d["_exp"]["Q"], INT), 18: (pr, d["_exp"]["R"], None),
        19: (co, d["_exp"]["S"], NUM2), 20: (cf, d["_exp"]["T"], NUM2), 21: (cd, d["_exp"]["U"], NUM2),
    }.items():
        put(ws, r, col, (fml, ev), fmt=fmt)
put(ws, 58, 1, "校验：可行路线数合计", bold=True)
for j, h in enumerate(["校验项", "公式结果", "期望值", "说明"], 1):
    put(ws, 59, j, h, bold=True, fill=HDR)
vrows = [
    ("可行性核验行数", "=COUNTA(A4:A56)", N_DEM, N_DEM, INT, "53个需求单元"),
    ("可行路线格数", f"=SUM(Q4:Q56)", N_FEAS_CELLS, N_FEAS_CELLS, INT, "逐单元可行路线合计"),
    ("可行路线=0单元", '=COUNTIF(Q4:Q56,0)', N_FEAS_DIST[0], N_FEAS_DIST[0], INT, "无可行+合规阻断"),
    ("首选路线非空单元", "=COUNTA(A4:A56)-COUNTIF(Q4:Q56,0)", sum(1 for d in DEMAND if d["primary"]), sum(1 for d in DEMAND if d["primary"]), INT, "有可行路线的单元"),
]
for i, (name, lf, lv, rv, fmt, note) in enumerate(vrows, 60):
    put(ws, i, 1, name); put(ws, i, 2, (lf, lv), fmt=fmt); put(ws, i, 3, rv, fmt=fmt)
    put(ws, i, 4, (f"=IF(ABS(B{i}-C{i})<0.005,\"通过\",\"失败\")", "通过")); put(ws, i, 5, note)
autowidth(ws, [12,12,10,12,10,8,10,10,10,12,10,10,52,10,10,10,10,10,12,12,12,60]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- 时效承诺匹配 ----------
ws = wb.create_sheet("时效承诺匹配")
th = ["前台ID","渠道","市场","路线","承诺天数","路线覆盖","路线时效天数","时效余量","匹配判定"]
ws.cell(1, 1, f"{ENTITY} · 渠道时效承诺与履约路线匹配（{PERIOD}）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(th))
for j, h in enumerate(th, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 30
r = 4
for f in FRONTS:
    for rc, rname, dm, cm, fixed, ret in ROUTES:
        fid, ch, mkt, promise = f
        vals = [fid, ch, mkt, rc]
        for j, v in enumerate(vals, 1):
            put(ws, r, j, v)
        put(ws, r, 5, (f"=VLOOKUP(A{r},{FR_R},4,FALSE)", promise), fmt=INT)
        put(ws, r, 6, (f'=SUMIFS({RM_COV},{RM_RT},D{r},{RM_MK},C{r})', 1 if mkt in dm else 0), fmt=INT)
        put(ws, r, 7, (f'=SUMIFS({RM_DAY},{RM_RT},D{r},{RM_MK},C{r})', dm.get(mkt, 0)), fmt=INT)
        put(ws, r, 8, (f'=IF(F{r}=0,"",E{r}-G{r})', "" if mkt not in dm else promise - dm[mkt]), fmt=INT)
        put(ws, r, 9, (f'=IF(F{r}=0,"不覆盖",IF(G{r}<=E{r},"达标","不达标"))',
                       "不覆盖" if mkt not in dm else ("达标" if dm[mkt] <= promise else "不达标")))
        r += 1
put(ws, 36, 1, "时效匹配汇总", bold=True)
for j, h in enumerate(["判定", "组合数", "占比", "说明"], 1):
    put(ws, 37, j, h, bold=True, fill=HDR)
agg = [("达标", '达标'), ("不达标", '不达标'), ("不覆盖", '不覆盖')]
for i, (name, crit) in enumerate(agg, 38):
    put(ws, i, 1, name)
    put(ws, i, 2, (f'=COUNTIF(I4:I33,"{crit}")', sum(1 for f in FRONTS for rc,_,dm,_,_,_ in ROUTES
           if ("不覆盖" if f[2] not in dm else ("达标" if dm[f[2]] <= f[3] else "不达标")) == crit)), fmt=INT)
    put(ws, i, 3, (f"=B{i}/30", sum(1 for f in FRONTS for rc,_,dm,_,_,_ in ROUTES
           if ("不覆盖" if f[2] not in dm else ("达标" if dm[f[2]] <= f[3] else "不达标")) == crit) / 30), fmt=PCT6)
    put(ws, i, 4, "前台×路线30组合")
autowidth(ws, [12,14,8,10,10,10,12,10,10,50]); wrap_all(ws, 1); ws.freeze_panes = "A4"
print("part1 sheets done")

# ---------- 产能溢出分配 ----------
ws = wb.create_sheet("产能溢出分配")
ws.cell(1, 1, f"{ENTITY} · 产能约束与溢出分配（{PERIOD} · 先到先得占用）").font = TF
ws.merge_cells("A1:I1")
for j, h in enumerate(["路线市场","路线","市场","产能上限","已占用","剩余产能","产能利用率","产能状态","超载标记"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 28
cap_rows = [(rc, m) for rc, _, dm, cm, _, _ in ROUTES for m in dm]
cap_exp = {}
for i, (rc, m) in enumerate(cap_rows):
    r = 4 + i
    u = used[(rc, m)]; cap = RT[rc][3][m]
    cap_exp[(rc, m)] = u
    put(ws, r, 1, f"{rc}|{m}")
    put(ws, r, 2, rc); put(ws, r, 3, m)
    put(ws, r, 4, cap, fmt=INT)
    put(ws, r, 5, (f"=SUMIFS($I$19:$I$67,$H$19:$H$67,B{r},$F$19:$F$67,C{r})", float(u)), fmt=INT)
    put(ws, r, 6, (f"=D{r}-E{r}", float(cap - u)), fmt=INT)
    put(ws, r, 7, (f"=E{r}/D{r}", u / cap), fmt=PCT6)
    put(ws, r, 8, (f'=IF(G{r}>=1,"满载",IF(G{r}>=0.9,"紧张","充足"))',
                   "满载" if u / cap >= 1 else ("紧张" if u / cap >= 0.9 else "充足")))
    put(ws, r, 9, (f"=IF(E{r}>D{r},1,0)", 1 if u > cap else 0), fmt=INT)
put(ws, 13, 1, "注：产能上限为该路线在该市场的季度可履约件数；占用=分配明细中该路线×市场件数合计；"
              "利用率≥100%为满载、≥90%为紧张。", bold=False).font = NF
# 分配明细
ws.cell(16, 1, f"{ENTITY} · 分配明细（SKU×渠道市场组合 → 路线 · 共{len(ALLOC)}条）").font = TF
ws.merge_cells("A16:P16")
ah = ["分配ID","需求ID","SKU","前台","渠道","市场","重量段","路线","分配量",
      "单位履约成本","单位含退货成本","行成本USD","路线时效天数","渠道承诺天数","时效余量","时效判定"]
for j, h in enumerate(ah, 1):
    put(ws, 18, j, h, bold=True, fill=HDR)
ws.row_dimensions[18].height = 40
for i, a in enumerate(ALLOC):
    r = 19 + i
    d = DEMAND_BY_ID[a["demand"]]
    vals = [a["id"], a["demand"], a["sku"], a["front"], a["channel"], a["market"], a["band"],
            a["route"], a["qty"]]
    fmts = {9: INT}
    for j, v in enumerate(vals, 1):
        put(ws, r, j, v, fmt=fmts.get(j))
    fc = float(fulfill_cost(a["route"], a["market"], a["band"]))
    ut = float(unit_total(a["route"], a["market"], a["band"]))
    lc = float(money(D(a["qty"]) * D(ut)))
    rd = RT[a["route"]][2][a["market"]]
    pr = d["promise"]
    margin = pr - rd
    put(ws, r, 10, (f'=SUMIFS({CT_FUL},{CT_RT},H{r},{CT_MK},F{r},{CT_BD},G{r})', fc), fmt=NUM2)
    put(ws, r, 11, (f'=SUMIFS({CT_UNIT},{CT_RT},H{r},{CT_MK},F{r},{CT_BD},G{r})', ut), fmt=NUM2)
    put(ws, r, 12, (f"=I{r}*K{r}", lc), fmt=NUM2)
    put(ws, r, 13, (f'=SUMIFS({RM_DAY},{RM_RT},H{r},{RM_MK},F{r})', rd), fmt=INT)
    put(ws, r, 14, (f"=VLOOKUP(B{r},{FEA}!$A$4:$U$56,8,FALSE)", pr), fmt=INT)
    put(ws, r, 15, (f"=N{r}-M{r}", margin), fmt=INT)
    put(ws, r, 16, (f'=IF(O{r}>=0,"达标","超时")', "达标" if margin >= 0 else "超时"))
autowidth(ws, [12,12,10,10,10,8,10,10,10,12,13,12,12,12,10,10,60]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- 成本测算 ----------
ws = wb.create_sheet("成本测算")
ws.cell(1, 1, f"{ENTITY} · 跨境履约成本测算（{PERIOD} · USD）").font = TF
ws.merge_cells("A1:G1")
for j, h in enumerate(["路线","分配量","行成本合计","季度固定费","路线总成本","单位均摊成本","说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 30
AQ, AL, AR = ALLOC_Q, ALLOC_LC, ALLOC_RT
route_rows = []
for i, rc in enumerate(RT_CODE):
    r = 4 + i
    qty = ROUTE_SUM[rc]["qty"]; lc = float(ROUTE_SUM[rc]["line_cost"])
    fx = ROUTE_SUM[rc]["fixed"]; tot = float(ROUTE_SUM[rc]["total"])
    put(ws, r, 1, rc)
    put(ws, r, 2, (f"=SUMIFS('产能溢出分配'!{AQ},'产能溢出分配'!{AR},A{r})", float(qty)), fmt=INT)
    put(ws, r, 3, (f"=SUMIFS('产能溢出分配'!{AL},'产能溢出分配'!{AR},A{r})", lc), fmt=NUM2)
    put(ws, r, 4, (f'=IF(B{r}>0,VLOOKUP(A{r},{RT_R},3,FALSE),0)', float(fx)), fmt=NUM2)
    put(ws, r, 5, (f"=C{r}+D{r}", tot), fmt=NUM2)
    put(ws, r, 6, (f"=E{r}/MAX(B{r},1)", float(tot / qty) if qty else 0), fmt='0.0000')
    put(ws, r, 7, RT[rc][1])
put(ws, 8, 1, "路线成本合计", bold=True)
for j, (fml, ev) in enumerate([("=SUM(B4:B6)", float(TOTAL_ALLOC)),
                              ("=SUM(C4:C6)", float(sum(v['line_cost'] for v in ROUTE_SUM.values()))),
                              ("=SUM(D4:D6)", float(sum(v['fixed'] for v in ROUTE_SUM.values()))),
                              ("=SUM(E4:E6)", float(GRAND_COST))], 2):
    put(ws, 8, j, (fml, ev), fmt=INT if j == 2 else NUM2)
# 市场×路线
put(ws, 10, 1, "市场×路线成本分解", bold=True)
for j, h in enumerate(["路线","市场","分配量","行成本","单位均摊"], 1):
    put(ws, 11, j, h, bold=True, fill=HDR)
mk_rows = [(rc, m) for rc, _, dm, cm, _, _ in ROUTES for m in dm]
for i, (rc, m) in enumerate(mk_rows):
    r = 12 + i
    qty = sum(a["qty"] for a in ALLOC if a["route"] == rc and a["market"] == m)
    lc = float(money(sum(D(a["qty"]) * D(unit_total(rc, m, a["band"])) for a in ALLOC if a["route"] == rc and a["market"] == m)))
    put(ws, r, 1, rc); put(ws, r, 2, m)
    put(ws, r, 3, (f"=SUMIFS('产能溢出分配'!{AQ},'产能溢出分配'!{AR},A{r},'产能溢出分配'!{ALLOC_MK},B{r})", float(qty)), fmt=INT)
    put(ws, r, 4, (f"=SUMIFS('产能溢出分配'!{AL},'产能溢出分配'!{AR},A{r},'产能溢出分配'!{ALLOC_MK},B{r})", lc), fmt=NUM2)
    put(ws, r, 5, (f"=D{r}/MAX(C{r},1)", float(lc / qty) if qty else 0), fmt='0.0000')
# 重量段
put(ws, 21, 1, "重量段成本对比", bold=True)
for j, h in enumerate(["重量段","分配量","行成本","单位均摊"], 1):
    put(ws, 22, j, h, bold=True, fill=HDR)
for i, band in enumerate(["轻小件", "标准件"]):
    r = 23 + i
    qty = sum(a["qty"] for a in ALLOC if a["band"] == band)
    lc = float(money(sum(D(a["qty"]) * D(unit_total(a["route"], a["market"], band)) for a in ALLOC if a["band"] == band)))
    put(ws, r, 1, band)
    put(ws, r, 2, (f"=SUMIFS('产能溢出分配'!{AQ},'产能溢出分配'!{ALLOC_BD},A{r})", float(qty)), fmt=INT)
    put(ws, r, 3, (f"=SUMIFS('产能溢出分配'!{AL},'产能溢出分配'!{ALLOC_BD},A{r})", lc), fmt=NUM2)
    put(ws, r, 4, (f"=C{r}/MAX(B{r},1)", float(lc / qty) if qty else 0), fmt='0.0000')
# 总成本校验
put(ws, 26, 1, "总成本勾稽校验", bold=True)
for j, h in enumerate(["校验项","公式结果","期望值","说明"], 1):
    put(ws, 27, j, h, bold=True, fill=HDR)
chk = [
    ("路线总成本合计", "=SUM(E4:E6)", float(GRAND_COST), "三路线加总"),
    ("行成本+固定费", "=SUM(C4:C6)+SUM(D4:D6)", float(GRAND_COST), "分配行成本+固定费"),
    ("勾稽差", "=B28-B29", 0.0, "应=0"),
]
for i, (name, fml, ev, note) in enumerate(chk, 28):
    put(ws, i, 1, name); put(ws, i, 2, (fml, ev), fmt=NUM2); put(ws, i, 3, ev, fmt=NUM2); put(ws, i, 4, note)
put(ws, 31, 1, ("=IF(ABS(B30)<0.01,\"通过\",\"失败\")", "通过"))
autowidth(ws, [14,12,14,13,13,13,40,12,12,12,12,50]); wrap_all(ws, 1); ws.freeze_panes = "A4"
print("part2 cost/cap done")

# ---------- 合规资质约束 ----------
ws = wb.create_sheet("合规资质约束")
ws.cell(1, 1, f"{ENTITY} · 合规资质与准入约束应用（{PERIOD}）").font = TF
ws.merge_cells("A1:G1")
for j, h in enumerate(["资质键","SKU","市场","资质要求","办理状态","该单元需求量","合规结论"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 30
cert_rows = [(s[0], m) for s in SKUS for m in ("US", "UK", "DE", "BR")]
for i, (sku, m) in enumerate(cert_rows):
    r = 4 + i
    s = SKU[sku]; req = CERT_REQ[(s[2], m)]; st = CERT_STATUS[(sku, m)]
    aff = sum(d["qty"] for d in DEMAND if d["sku"] == sku and d["market"] == m)
    put(ws, r, 1, f"{sku}|{m}"); put(ws, r, 2, sku); put(ws, r, 3, m)
    put(ws, r, 4, req); put(ws, r, 5, st)
    put(ws, r, 6, (f"=SUMIFS('可行性核验'!$G$4:$G$56,'可行性核验'!$B$4:$B$56,B{r},"
                   f"'可行性核验'!$F$4:$F$56,C{r})", float(aff)), fmt=INT)
    put(ws, r, 7, (f'=IF(E{r}="未取得","合规阻断",IF(E{r}="办理中","合规风险","合规可行"))',
                   "合规阻断" if st == "未取得" else ("合规风险" if st == "办理中" else "合规可行")))
# 准入规则应用
put(ws, 54, 1, "准入规则应用", bold=True)
for j, h in enumerate(["规则","适用组合","命中需求单元数","处置","说明"], 1):
    put(ws, 55, j, h, bold=True, fill=HDR)
gate_hits = sum(1 for d in DEMAND if d["cat"] == "FDM" and d["market"] == "DE")
put(ws, 56, 1, "FBA德国站×辅食机未ungating")
put(ws, 56, 2, "R-FBA × DE × FDM")
put(ws, 56, 3, ("=COUNTIFS('可行性核验'!C4:C56,\"FDM\",'可行性核验'!F4:F56,\"DE\")", gate_hits), fmt=INT)
put(ws, 56, 4, "FBA-DE对辅食机判不可行，溢出至海外仓/直发或缺口")
put(ws, 56, 5, "辅食机在FBA德国站属厨房电器受限品类，须先完成ungating")
put(ws, 57, 1, "直发物理/清关限制")
put(ws, 57, 2, "R-DROP 全市场")
put(ws, 57, 3, ("=COUNTIFS('可行性核验'!P4:P56,FALSE)", sum(1 for d in DEMAND if "R-DROP" not in d["feasible_routes"])), fmt=INT)
put(ws, 57, 4, "超重/超免税额度/时效不达标SKU不可走直发小包")
put(ws, 57, 5, "单件毛重>2.0kg或申报单价>目的国免税额度或时效>承诺即不可行")
autowidth(ws, [14,10,8,52,12,12,12,60]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- 路线决策明细 ----------
SUGGEST = {"合规阻断": "暂停上架并完成资质办理后重评",
           "无可行路线": "重新选品或开拓新市场履约路线",
           "产能缺口": "启动产能扩容/改期评审",
           "产能溢出": "溢出部分改派次优路线并复核时效余量",
           "正常分配": "按首选路线正常执行"}
ws = wb.create_sheet("路线决策明细")
ws.cell(1, 1, f"{ENTITY} · 路线决策明细（{PERIOD} · 53个需求单元五态判定）").font = TF
ws.merge_cells("A1:R1")
dh = ["需求ID","SKU","前台","渠道","市场","需求量","资质状态","可行路线数","首选路线",
      "已分配","缺口","路线数","实际路线","决策状态","行成本USD","单位均摊","处置建议","资质风险"]
for j, h in enumerate(dh, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 40
for i, d in enumerate(DEMAND):
    r = 4 + i
    alloc_rows = [a for a in ALLOC if a["demand"] == d["id"]]
    l_cnt = len(alloc_rows)
    actual = "—" if l_cnt == 0 else (alloc_rows[0]["route"] if l_cnt == 1 else "多路线")
    lc = float(money(sum(D(a["qty"]) * D(unit_total(a["route"], a["market"], a["band"])) for a in alloc_rows)))
    vals = [d["id"], d["sku"], d["front"], d["channel"], d["market"], d["qty"]]
    fmts = {6: INT}
    for j, v in enumerate(vals, 1):
        put(ws, r, j, v, fmt=fmts.get(j))
    exp = dict(
        G=d["cert_status"], H=len(d["feasible_routes"]), I=d["primary"] or "",
        J=d["allocated"], K=d["gap"], L=l_cnt, M=actual, N=d["status"],
        O=lc, P=float(lc / d["allocated"]) if d["allocated"] else 0.0,
        Q=SUGGEST[d["status"]], R="是" if d["cert_status"] == "办理中" else "否")
    fG = f"=VLOOKUP(A{r},{FEA}!$A$4:$U$56,12,FALSE)"
    fH = f"=VLOOKUP(A{r},{FEA}!$A$4:$U$56,17,FALSE)"
    fI = f"=VLOOKUP(A{r},{FEA}!$A$4:$U$56,18,FALSE)"
    fJ = f"=SUMIFS('产能溢出分配'!{ALLOC_Q},'产能溢出分配'!{ALLOC_DM},A{r})"
    fK = f"=F{r}-J{r}"
    fL = f"=COUNTIFS('产能溢出分配'!{ALLOC_DM},A{r})"
    # 单路线时经SUMIFS探测实际路线（IF不短路，VLOOKUP缺键会炸；SUMIFS安全）
    PA = "'产能溢出分配'!"
    fM = (f'=IF(L{r}=0,"—",IF(L{r}=1,'
          f'IF(SUMIFS({PA}{ALLOC_Q},{PA}{ALLOC_DM},A{r},{PA}{ALLOC_RT},"R-OW")>0,"R-OW",'
          f'IF(SUMIFS({PA}{ALLOC_Q},{PA}{ALLOC_DM},A{r},{PA}{ALLOC_RT},"R-FBA")>0,"R-FBA",'
          f'IF(SUMIFS({PA}{ALLOC_Q},{PA}{ALLOC_DM},A{r},{PA}{ALLOC_RT},"R-DROP")>0,"R-DROP","—"))),"多路线"))')
    fN = (f'=IF(G{r}="未取得","合规阻断",IF(H{r}=0,"无可行路线",IF(K{r}>0,"产能缺口",'
          f'IF(OR(L{r}>1,AND(L{r}=1,SUMIFS({PA}{ALLOC_Q},{PA}{ALLOC_DM},A{r},{PA}{ALLOC_RT},I{r})=0)),"产能溢出","正常分配"))))')
    fO = f"=SUMIFS('产能溢出分配'!{ALLOC_LC},'产能溢出分配'!{ALLOC_DM},A{r})"
    fP = f"=O{r}/MAX(J{r},1)"
    fQ = (f'=IF(N{r}="合规阻断","{SUGGEST["合规阻断"]}",IF(N{r}="无可行路线","{SUGGEST["无可行路线"]}",'
          f'IF(N{r}="产能缺口","{SUGGEST["产能缺口"]}",IF(N{r}="产能溢出","{SUGGEST["产能溢出"]}","{SUGGEST["正常分配"]}"))))')
    fR = f'=IF(G{r}="办理中","是","否")'
    for col, (fml, ev, fmt) in {
        7: (fG, exp["G"], None), 8: (fH, exp["H"], INT), 9: (fI, exp["I"], None),
        10: (fJ, exp["J"], INT), 11: (fK, exp["K"], INT), 12: (fL, exp["L"], INT),
        13: (fM, exp["M"], None), 14: (fN, exp["N"], None), 15: (fO, exp["O"], NUM2),
        16: (fP, exp["P"], '0.0000'), 17: (fQ, exp["Q"], None), 18: (fR, exp["R"], None),
    }.items():
        put(ws, r, col, (fml, ev), fmt=fmt)
autowidth(ws, [12,10,10,10,8,10,10,10,10,10,10,8,10,10,12,10,44,10,60]); wrap_all(ws, 1); ws.freeze_panes = "A4"
print("part3a compliance+decision done")

# ---------- 参数快照（公式唯一数据源） ----------
ws = wb.create_sheet("参数快照")
ws.cell(1, 1, f"{ENTITY} · 参数快照（公式唯一数据源 · 勿改）").font = TF
ws.merge_cells("A1:J1")
put(ws, 3, 1, "本表为全簿公式查找唯一数据源；各分析表通过VLOOKUP/SUMIFS引用本表，不复制参数。", ).font = NF
# 参数区 r5-9
for j, h in enumerate(["参数", "值", "说明"], 1):
    put(ws, 5, j, h, bold=True, fill=HDR)
put(ws, 6, 1, "退货处理费(USD/件)"); put(ws, 6, 2, RETURN_FEE, fmt=NUM2); put(ws, 6, 3, "单位含退货成本=履约成本+退货率×本费")
put(ws, 7, 1, "直发小包毛重上限(kg)"); put(ws, 7, 2, DROP_MAX_KG, fmt='0.00'); put(ws, 7, 3, "R-DROP单件毛重超过即不可行")
put(ws, 8, 1, "轻小件重量界(kg)"); put(ws, 8, 2, BAND_LIGHT_MAX, fmt='0.00'); put(ws, 8, 3, "毛重≤界为轻小件、>界为标准件")
put(ws, 9, 1, "计划期"); put(ws, 9, 2, PERIOD); put(ws, 9, 3, "季度口径")
# 路线×市场参数 r12-24
put(ws, 12, 1, "路线市场参数", bold=True)
for j, h in enumerate(["键","路线","市场","是否覆盖","履约时效天数","季度产能上限"], 1):
    put(ws, 12, j + 0, h) if False else None
ws.cell(12, 1).value = "路线市场参数"
# 用第13行作表头更清晰？不——RM数据须从r13开始，表头放r12会占用A12。改为表头r12、数据r13。
# 修正：r12为标题+表头合并不妥，改为r12放表头行。
# 重新规划：r11标题，r12表头，r13-24数据 —— 但RM_R=$A$13:$F$24 含表头？VLOOKUP范围含表头行会查到表头。
# 因此表头必须在r12且数据r13-24，VLOOKUP范围$A$13:$F$24只含数据（不含表头）。标题放r11。
ws.delete_rows(12, 1)  # 删除误放的标题行，保持行位

MKTS = ("US", "UK", "DE", "BR")
BANDS = ("轻小件", "标准件")
def sec_title(r, text, ncol=10):
    put(ws, r, 1, text, bold=True); ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncol)

# RM r11-24
sec_title(11, "路线×市场参数（覆盖/时效/产能）")
for j, h in enumerate(["键", "路线", "市场", "是否覆盖", "履约时效天数", "季度产能上限"], 1):
    put(ws, 12, j, h, bold=True, fill=HDR)
for i, rc in enumerate(RT_CODE):
    for k, m in enumerate(MKTS):
        r = 13 + i * 4 + k
        days_d, cap_d = RT[rc][2], RT[rc][3]
        cov = 1 if m in days_d else 0
        put(ws, r, 1, f"{rc}|{m}"); put(ws, r, 2, rc); put(ws, r, 3, m)
        put(ws, r, 4, cov, fmt=INT)
        put(ws, r, 5, days_d.get(m, 0), fmt=INT)
        put(ws, r, 6, cap_d.get(m, 0), fmt=INT)
# RT r26-30
sec_title(26, "路线参数（固定费/退货率）")
for j, h in enumerate(["路线", "路线名称", "季度固定费USD", "退货率"], 1):
    put(ws, 27, j, h, bold=True, fill=HDR)
for i, rc in enumerate(RT_CODE):
    r = 28 + i
    put(ws, r, 1, rc); put(ws, r, 2, RT[rc][1]); put(ws, r, 3, float(RT[rc][4]), fmt=NUM2)
    put(ws, r, 4, float(RT[rc][5]), fmt=PCT6)
# CT r32-57
sec_title(32, "单位履约成本参数（USD/件 · 头程+操作+末端 → 含退货单位成本）")
for j, h in enumerate(["键", "路线", "市场", "重量段", "头程干线费", "仓内操作费", "末端派送费",
                       "履约成本合计", "退货率", "含退货单位成本"], 1):
    put(ws, 33, j, h, bold=True, fill=HDR)
ws.row_dimensions[33].height = 32
ct_i = 0
for rc in RT_CODE:
    for m in MKTS:
        covered = m in RT[rc][2]
        for band in BANDS:
            r = 34 + ct_i; ct_i += 1
            cp = COST_PARAMS.get((rc, m, band), (0.0, 0.0, 0.0)) if covered else (0.0, 0.0, 0.0)
            ret = float(RT[rc][5]) if covered else 0.0
            ful = float(money(D(cp[0]) + D(cp[1]) + D(cp[2])))
            unit = float(money(D(ful) + D(ret) * D(RETURN_FEE)))
            put(ws, r, 1, f"{rc}|{m}|{band}"); put(ws, r, 2, rc); put(ws, r, 3, m); put(ws, r, 4, band)
            for j, v in enumerate(cp, 5):
                put(ws, r, j, v, fmt=NUM2)
            put(ws, r, 8, (f"=SUM(E{r}:G{r})", ful), fmt=NUM2)
            put(ws, r, 9, ret, fmt=PCT6)
            put(ws, r, 10, (f"=H{r}+I{r}*{FEE_R}", unit), fmt=NUM2)
# FR r59-70
sec_title(59, "渠道×市场时效承诺")
for j, h in enumerate(["前台ID", "渠道", "市场", "承诺时效天数"], 1):
    put(ws, 60, j, h, bold=True, fill=HDR)
for i, f in enumerate(FRONTS):
    r = 61 + i
    put(ws, r, 1, f[0]); put(ws, r, 2, f[1]); put(ws, r, 3, f[2]); put(ws, r, 4, f[3], fmt=INT)
# SK r72-85
sec_title(72, "SKU参数")
for j, h in enumerate(["SKU编码", "SKU名称", "品类", "单件毛重kg", "单件体积L", "申报单价USD"], 1):
    put(ws, 73, j, h, bold=True, fill=HDR)
for i, s in enumerate(SKUS):
    r = 74 + i
    put(ws, r, 1, s[0]); put(ws, r, 2, s[1]); put(ws, r, 3, CATS[s[2]])
    put(ws, r, 4, s[3], fmt='0.00'); put(ws, r, 5, s[4], fmt='0.0'); put(ws, r, 6, s[5], fmt=NUM2)
# CERT r87-136
sec_title(87, "SKU×市场资质状态")
for j, h in enumerate(["键", "SKU", "市场", "资质要求", "办理状态"], 1):
    put(ws, 88, j, h, bold=True, fill=HDR)
for i, s in enumerate(SKUS):
    for k, m in enumerate(MKTS):
        r = 89 + i * 4 + k
        put(ws, r, 1, f"{s[0]}|{m}"); put(ws, r, 2, s[0]); put(ws, r, 3, m)
        put(ws, r, 4, CERT_REQ[(s[2], m)]); put(ws, r, 5, CERT_STATUS[(s[0], m)])
# DM r138-143
sec_title(138, "目的国直发小包免税额度（仅约束R-DROP）")
for j, h in enumerate(["市场", "免税额度USD/件"], 1):
    put(ws, 139, j, h, bold=True, fill=HDR)
for i, m in enumerate(MKTS):
    r = 140 + i
    put(ws, r, 1, m); put(ws, r, 2, DE_MINIMIS[m], fmt=NUM2)
# GATE r145-147
sec_title(145, "路线×市场×品类准入规则")
for j, h in enumerate(["路线", "市场", "品类", "准入规则"], 1):
    put(ws, 146, j, h, bold=True, fill=HDR)
for i, g in enumerate(GATE_RULES):
    r = 147 + i
    put(ws, r, 1, g[0]); put(ws, r, 2, g[1]); put(ws, r, 3, g[2]); put(ws, r, 4, g[3])
autowidth(ws, [16, 12, 8, 10, 12, 12, 12, 14, 10, 14, 40, 40, 40]); wrap_all(ws, 1)
print("snapshot done; ct rows written:", ct_i)

# ---------- 统计与核验 ----------
ws = wb.create_sheet("统计与核验")
ws.cell(1, 1, f"{ENTITY} · 统计闭合与勾稽核验（{PERIOD}）").font = TF
ws.merge_cells("A1:E1")
for j, h in enumerate(["校验项", "公式结果", "期望值", "说明", "判定"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 26
FEA_Q = "'可行性核验'"; ALQ = "'产能溢出分配'"; CTQ = "'成本测算'"; MXQ = "'路线决策明细'"
checks = [
    ("需求单元行数", f"=COUNTA({FEA_Q}!A4:A56)", N_DEM, "可行性核验明细行数"),
    ("分配记录行数", f"=COUNTA({ALQ}!A19:A67)", len(ALLOC), "分配明细行数"),
    ("需求总量(件)", f"=SUM({FEA_Q}!G4:G56)", float(TOTAL_DEMAND), "Σ需求量"),
    ("已分配量(件)", f"=SUM({ALQ}!I19:I67)", float(TOTAL_ALLOC), "Σ分配量"),
    ("缺口量(件)", f"=SUM({MXQ}!K4:K56)", float(TOTAL_GAP), "Σ缺口=需求-已分配"),
    ("量闭合差", f"=SUM({ALQ}!I19:I67)+SUM({MXQ}!K4:K56)-SUM({FEA_Q}!G4:G56)", 0.0, "已分配+缺口-需求=0"),
    ("状态-正常分配", f'=COUNTIF({MXQ}!N4:N56,"正常分配")', CNT_STATUS["正常分配"], "五态互斥"),
    ("状态-产能溢出", f'=COUNTIF({MXQ}!N4:N56,"产能溢出")', CNT_STATUS["产能溢出"], "次优路线承接"),
    ("状态-产能缺口", f'=COUNTIF({MXQ}!N4:N56,"产能缺口")', CNT_STATUS["产能缺口"], "产能耗尽"),
    ("状态-无可行路线", f'=COUNTIF({MXQ}!N4:N56,"无可行路线")', CNT_STATUS["无可行路线"], "约束全不满足"),
    ("状态-合规阻断", f'=COUNTIF({MXQ}!N4:N56,"合规阻断")', CNT_STATUS["合规阻断"], "资质未取得"),
    ("状态合计", "=SUM(B10:B14)", N_DEM, "五态合计=需求行数"),
    ("可行路线=0", f'=COUNTIF({FEA_Q}!Q4:Q56,0)', N_FEAS_DIST[0], "无可行+合规阻断"),
    ("可行路线=1", f'=COUNTIF({FEA_Q}!Q4:Q56,1)', N_FEAS_DIST[1], "单一路线"),
    ("可行路线=2", f'=COUNTIF({FEA_Q}!Q4:Q56,2)', N_FEAS_DIST[2], "双路线"),
    ("可行路线=3", f'=COUNTIF({FEA_Q}!Q4:Q56,3)', N_FEAS_DIST[3], "三路线"),
    ("可行路线格数", f"=SUM({FEA_Q}!Q4:Q56)", N_FEAS_CELLS, "53行×3路线可行格"),
    ("产能超载违规数", f"=SUM({ALQ}!I4:I11)", 0, "占用>上限计数=0"),
    ("路线总成本USD", f"=SUM({CTQ}!E4:E6)", float(GRAND_COST), "三路线总成本"),
    ("成本勾稽差", f"=SUM({ALQ}!L19:L67)+SUM({CTQ}!D4:D6)-SUM({CTQ}!E4:E6)", 0.0, "行成本+固定费-路线总成本=0"),
    ("时效达标记录", f'=COUNTIF({ALQ}!P19:P67,"达标")', len(ALLOC), "全部分配时效余量≥0"),
    ("合规阻断需求量", f'=SUMIFS({MXQ}!F4:F56,{MXQ}!N4:N56,"合规阻断")', float(BLOCK_QTY), "资质未取得件数"),
    ("无可行路线需求量", f'=SUMIFS({MXQ}!F4:F56,{MXQ}!N4:N56,"无可行路线")', float(NOROUTE_QTY), "约束全不满足件数"),
    ("真实产能缺口量", f'=SUMIFS({MXQ}!K4:K56,{MXQ}!N4:N56,"产能缺口")', float(CAP_GAP_QTY), "产能耗尽缺口件数"),
]
for i, (name, fml, ev, note) in enumerate(checks, 4):
    put(ws, i, 1, name)
    put(ws, i, 2, (fml, ev), fmt=NUM2 if "成本" in name or "USD" in name or "差" in name else INT)
    put(ws, i, 3, ev, fmt=NUM2 if "成本" in name or "USD" in name or "差" in name else INT)
    put(ws, i, 4, note)
    put(ws, i, 5, (f'=IF(ABS(B{i}-C{i})<0.01,"通过","失败")', "通过"))
put(ws, 27, 1, "全部勾稽校验通过即统计闭合：量(需求=分配+缺口)、状态互斥、产能不超载、成本勾稽差=0、时效全达标。", ).font = NF
autowidth(ws, [22, 14, 14, 40, 10, 50]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ---------- 校验 + 保存交付物 ----------
err = validate_formula_semantics(wb)
nf = count_formulas(wb)
ncache = len(CACHE)
DELIV = os.path.join(PKG, "deliverables"); os.makedirs(DELIV, exist_ok=True)
DELIV_NAME = "跨境履约路线选择与成本测算表.xlsx"
out = os.path.join(DELIV, DELIV_NAME)
save_cached(wb, out)
print("DELIVERABLE SAVED:", out)
print("sheets=", wb.sheetnames)
print("formulas=", nf, "cached=", ncache, "max_err=", err)

# ================= 统计聚合（供 stats.json / golden / rubrics） =================
MKT_ORDER = ("US", "UK", "DE", "BR")
market_stat = {}
for m in MKT_ORDER:
    ds = [d for d in DEMAND if d["market"] == m]
    market_stat[m] = dict(
        demand=sum(d["qty"] for d in ds),
        alloc=sum(d["allocated"] for d in ds),
        gap=sum(d["gap"] for d in ds),
        rows=len(ds),
        cost=float(money(sum(D(a["qty"]) * D(unit_total(a["route"], a["market"], a["band"]))
                         for a in ALLOC if a["market"] == m))))
# 路线×市场 qty/cost
rm_stat = {}
for rc, _, dm, cm, fx, ret in ROUTES:
    for m in dm:
        q = sum(a["qty"] for a in ALLOC if a["route"] == rc and a["market"] == m)
        c = float(money(sum(D(a["qty"]) * D(unit_total(rc, m, a["band"]))
                        for a in ALLOC if a["route"] == rc and a["market"] == m and a["band"])))
        rm_stat[(rc, m)] = (q, c)
# 前台维度
front_stat = {}
for f in FRONTS:
    fid = f[0]
    ds = [d for d in DEMAND if d["front"] == fid]
    front_stat[fid] = dict(demand=sum(d["qty"] for d in ds), rows=len(ds),
                           alloc=sum(d["allocated"] for d in ds), gap=sum(d["gap"] for d in ds))
# 状态明细样本
status_rows = {s: [d["id"] for d in DEMAND if d["status"] == s] for s in
               ("正常分配", "产能溢出", "产能缺口", "无可行路线", "合规阻断")}
print("=== market_stat ===")
for m in MKT_ORDER: print(m, market_stat[m])
print("=== route_market ===")
for k in sorted(rm_stat): print(k, rm_stat[k])
print("=== N_FEAS_DIST ===", dict(N_FEAS_DIST), "cells", N_FEAS_CELLS)
print("=== status_rows ===")
for s, ids in status_rows.items(): print(s, len(ids), ids[:8])

# ================= stats.json =================
TODAY = date.today().isoformat()
ALLOC_RATE = TOTAL_ALLOC / TOTAL_DEMAND
ROUTE_SHARE = {rc: ROUTE_SUM[rc]["qty"] / TOTAL_ALLOC for rc in RT_CODE}
line_cost_total = float(sum(v['line_cost'] for v in ROUTE_SUM.values()))
fixed_total = float(sum(v['fixed'] for v in ROUTE_SUM.values()))
stats = {
    "tid": TID, "entity": ENTITY, "company": COMPANY, "period": PERIOD,
    "demand_rows": N_DEM, "alloc_rows": len(ALLOC), "fronts": len(FRONTS), "skus": len(SKUS),
    "total_demand": TOTAL_DEMAND, "total_alloc": TOTAL_ALLOC, "total_gap": TOTAL_GAP,
    "alloc_rate": round(ALLOC_RATE, 6),
    "status": dict(CNT_STATUS),
    "feasible_dist": {str(k): v for k, v in sorted(N_FEAS_DIST.items())},
    "feasible_cells": N_FEAS_CELLS,
    "route_qty": {rc: ROUTE_SUM[rc]["qty"] for rc in RT_CODE},
    "route_line_cost": {rc: float(ROUTE_SUM[rc]["line_cost"]) for rc in RT_CODE},
    "route_fixed": {rc: float(ROUTE_SUM[rc]["fixed"]) for rc in RT_CODE},
    "route_total_cost": {rc: float(ROUTE_SUM[rc]["total"]) for rc in RT_CODE},
    "route_share": {rc: round(ROUTE_SHARE[rc], 6) for rc in RT_CODE},
    "line_cost_total": line_cost_total, "fixed_total": fixed_total, "grand_cost": float(GRAND_COST),
    "unit_avg": {rc: round(float(ROUTE_SUM[rc]["total"] / ROUTE_SUM[rc]["qty"]), 4) for rc in RT_CODE},
    "market": {m: {"demand": market_stat[m]["demand"], "alloc": market_stat[m]["alloc"],
                   "gap": market_stat[m]["gap"], "line_cost": market_stat[m]["cost"]} for m in MKT_ORDER},
    "route_market_qty": {f"{rc}|{m}": rm_stat[(rc, m)][0] for (rc, m) in rm_stat},
    "route_market_cost": {f"{rc}|{m}": rm_stat[(rc, m)][1] for (rc, m) in rm_stat},
    "cap_gap_qty": CAP_GAP_QTY, "block_qty": BLOCK_QTY, "noroute_qty": NOROUTE_QTY,
    "overflow_rows_qty": OVERFLOW_QTY, "normal_qty": NORMAL_QTY,
    "split_rows": SPLIT_ROWS, "reroute_rows": REROUTE_ROWS, "cert_risk_rows": CERT_RISK_ROWS,
    "min_sla_margin_days": MIN_MARGIN,
    "status_rows": status_rows,
    "deliverable": DELIV_NAME, "sheets": wb.sheetnames,
    "formulas": nf, "ooxml_cached": ncache, "max_formula_err": err,
}
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as fo:
    json.dump(stats, fo, ensure_ascii=False, indent=1)
print("stats.json written")

# ================= spec.json =================
SKILL_DESC = "国际履约工作流是「供应链与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖跨境订单履约路径规划、海外仓/FBA/直发路线选择、产能分配、成本测算与时效承诺管理的全生命周期决策。"
ROLES_TXT = "履约计划专员、国际物流运营专员、供应链计划专员、仓储物流经理、电商运营经理"
ABILITY_TXT = "履约路线可行性核验 ||| 渠道时效承诺匹配 ||| 产能约束与溢出分配 ||| 跨境履约成本测算 ||| 合规资质约束应用 [3/6]"

prompt = f"""你是棉朵BloomBaby跨境履约团队的履约计划专员。2026Q2新品常态化备货期，需在季度履约排产前完成跨境履约路线选择与成本测算，为渠道运营与仓配排产提供决策依据。

现提供：履约路线选择任务书与口径规则（附件01，可行性六约束/分配规则/成本与统计口径）、渠道×市场时效承诺台账（附件02，10个前台绑定时效）、12个SKU参数与SKU×渠道市场组合备货需求计划（附件03，53个需求单元共{TOTAL_DEMAND:,}件）、三条候选履约路线资源与成本参数（附件04，美国海外仓/亚马逊FBA/跨境直发专线的覆盖市场、履约时效、季度产能、分重量段成本、清关与物理参数）、合规资质与准入规则矩阵（附件05，品类×市场资质要求、SKU×市场办理状态、FBA德国站ungating等准入规则）。

请输出《跨境履约路线选择与成本测算表》Excel工作簿，须包含：①对53个需求单元逐一完成履约路线可行性核验（市场覆盖/时效承诺/合规资质/直发物理与清关/渠道准入六类约束），给出每单元可行路线数与首选路线；②渠道时效承诺与履约路线匹配核验；③产能约束下的溢出分配：按最受限优先+单位含退货成本升序分配，产能不超载、溢出至次优路线、缺口单列；④跨境履约成本测算：单位含退货成本=履约成本+退货率×退货处理费，分路线/分市场/分重量段核算，路线总成本含季度固定费，总成本勾稽差=0；⑤合规资质约束应用：资质未取得阻断、办理中标注风险、准入规则拦截；⑥路线决策输出：每单元五态判定（正常分配/产能溢出/产能缺口/无可行路线/合规阻断互斥）+首选路线对比+处置建议；⑦统计闭合核验：量闭合、状态互斥、产能不超载、成本勾稽、时效全达标。

要求：所有计算须可复算，百分比保留6位小数，金额Decimal保留2位，附件仅为输入参数不得包含结果。"""

attach_list = "附件01_履约路线选择任务书与口径规则.xlsx；附件02_渠道时效承诺台账.xlsx；附件03_SKU参数与备货需求计划.xlsx；附件04_履约路线资源与成本参数.xlsx；附件05_合规资质与准入规则矩阵.xlsx（5份）"
long_attach1 = (f"附件01的可行性六约束/分配规则/成本口径是全部判定与测算的裁判基线；附件02的10个前台绑定时效是时效匹配唯一来源；"
                f"附件03的53个需求单元{TOTAL_DEMAND:,}件与12个SKU参数是分配计算的输入；附件04的三路线覆盖市场/时效/产能/分重量段成本/清关物理参数"
                f"是可行性与成本复算的唯一参数源；附件05的资质要求/办理状态/准入规则是合规约束唯一来源，五者缺一即无法完成核验、分配、测算与决策。")
long_attach2 = (f"交付工作簿需呈现53个需求单元×3路线的可行性矩阵（约159个判定格）、10前台×3路线时效匹配、"
                f"8个路线×市场产能占用与49条分配明细、分路线/分市场/分重量段成本底稿、48个SKU×市场资质核验行"
                f"与53行五态决策明细，单元格级明细与勾稽关系远超正文可承载量，压缩会丢失审计追溯与复算价值。")

steps = [
    "建立约束基线：解析附件01六类可行性约束（市场覆盖/时效承诺/合规资质/直发物理与清关/渠道准入）、分配规则（最受限优先+单位含退货成本升序+产能先到先得）与成本统计口径",
    "履约路线可行性核验：对53个SKU×渠道市场组合逐单元判定R-OW/R-FBA/R-DROP三路线可行性——市场覆盖（R-OW仅美国、R-FBA美英德、R-DROP四国）、时效（路线天数≤渠道承诺）、资质（SKU×市场未取得即全路线阻断）、直发物理（毛重≤2.0kg）与清关（申报价≤目的国免税额度）、FBA-DE辅食机ungating准入，得可行路线数分布0:6/1:18/2:22/3:7、可行格合计83",
    "渠道时效承诺匹配：10个前台承诺时效与三路线履约时效逐组合核验，确认所有分配记录时效余量≥0（达标），识别不覆盖/不达标组合",
    "产能约束与溢出分配：按（可行路线数升序→承诺天数升序→需求行ID）处理需求单元，单元内按单位含退货成本升序尝试可行路线、产能先到先得占用，首选产能不足溢出至次优路线（单元最多拆3条），产能耗尽余量记缺口——得分配52,000件、缺口6,300件，路线分配R-OW 12,500/R-FBA 24,700/R-DROP 14,800",
    "跨境履约成本测算：单位含退货成本=履约成本（头程+仓内操作+末端，按路线×市场×重量段）+退货率×退货处理费3.50；行成本=分配量×单位成本；路线总成本=行成本+季度固定费（R-OW 7,800/R-DROP 1,200/R-FBA 0），总成本$341,518勾稽差=0",
    "合规资质约束应用：资质未取得3单元合规阻断不参与分配、办理中6单元标注合规风险、FBA-DE辅食机准入拦截",
    "路线决策输出：53单元五态互斥判定（正常36/溢出9/缺口2/无可行3/阻断3）+首选路线（无约束成本最低）对比+处置建议",
    "统计闭合核验：量闭合（52,000+6,300=58,300）、状态互斥合计53、产能不超载、成本勾稽差0、时效全达标",
]

golden = f"""《跨境履约路线选择与成本测算表》（{PERIOD}新品常态化备货，基准决策单元SKU×渠道市场组合）
规则依据：附件01可行性六约束/分配规则/成本口径；数据源：附件02时效台账、附件03需求{TOTAL_DEMAND:,}件/12SKU、附件04路线资源与成本、附件05合规矩阵。

一、总体结论
备货总需求{TOTAL_DEMAND:,}件（12个SKU×10个渠道市场前台共53个需求单元）。履约分配{TOTAL_ALLOC:,}件（分配率{ALLOC_RATE*100:.1f}%），缺口{TOTAL_GAP:,}件（{TOTAL_GAP/TOTAL_DEMAND*100:.1f}%）。履约总成本${float(GRAND_COST):,.2f}（行成本${line_cost_total:,.2f}+固定费${fixed_total:,.2f}），分配口径单件均价${float(GRAND_COST)/TOTAL_ALLOC:.2f}。
履约结构：亚马逊FBA {ROUTE_SUM['R-FBA']['qty']:,}件（{ROUTE_SHARE['R-FBA']*100:.1f}%）、美国海外仓 {ROUTE_SUM['R-OW']['qty']:,}件（{ROUTE_SHARE['R-OW']*100:.1f}%）、跨境直发 {ROUTE_SUM['R-DROP']['qty']:,}件（{ROUTE_SHARE['R-DROP']*100:.1f}%）。
决策状态：正常分配{CNT_STATUS['正常分配']}、产能溢出{CNT_STATUS['产能溢出']}、产能缺口{CNT_STATUS['产能缺口']}、无可行路线{CNT_STATUS['无可行路线']}、合规阻断{CNT_STATUS['合规阻断']}，互斥合计53。

二、可行性核验
53单元×3路线共159个判定格，可行格合计{N_FEAS_CELLS}。可行路线数分布：0条{N_FEAS_DIST[0]}单元（含3合规阻断+3无可行路线）、1条{N_FEAS_DIST[1]}、2条{N_FEAS_DIST[2]}、3条{N_FEAS_DIST[3]}。
六类约束全部生效：市场覆盖（R-OW仅美国、R-FBA美英德、R-DROP四国）、时效承诺（路线天数≤渠道承诺）、合规资质（未取得即阻断）、直发物理（毛重≤2.0kg）、清关免税额度（申报价≤目的国额度）、FBA-DE辅食机ungating准入。

三、产能约束与溢出分配
8个覆盖路线×市场产能全部不超载。满载：FBA美国12,500/英国8,000/德国4,200、海外仓美国12,500、直发巴西8,500；直发美/英/德有余量。
美国26,300件需求由三路线竞争分配（海外仓12,500+FBA12,500+直发1,300），实现全量满足、零缺口；英国分配11,600缺口1,200、德国5,600缺口3,000、巴西8,500缺口2,100。
溢出分配9单元：英国DTC前台产能不足溢出至直发专线（时效12天=承诺12天边界达标）、美国单元首选海外仓产能耗尽改派FBA/直发等次优路线；拆分分配3单元（单元内跨多路线）。

四、成本测算
单位含退货成本=履约成本（头程+仓内操作+末端，按路线×市场×轻小件/标准件）+退货率×退货处理费$3.50。
路线总成本：R-OW ${float(ROUTE_SUM['R-OW']['total']):,.2f}（行成本${float(ROUTE_SUM['R-OW']['line_cost']):,.2f}+固定费7,800）、R-FBA ${float(ROUTE_SUM['R-FBA']['total']):,.2f}（无固定费）、R-DROP ${float(ROUTE_SUM['R-DROP']['total']):,.2f}（行成本${float(ROUTE_SUM['R-DROP']['line_cost']):,.2f}+固定费1,200），合计${float(GRAND_COST):,.2f}。
分市场行成本：美国${market_stat['US']['cost']:,.2f}、英国${market_stat['UK']['cost']:,.2f}、德国${market_stat['DE']['cost']:,.2f}、巴西${market_stat['BR']['cost']:,.2f}；单位均摊成本FBA $5.52<海外仓 $6.77<直发 $8.14，直发因干线+末端成本高位仅作溢出与巴西专属缓冲。

五、合规资质约束
3个单元合规阻断（资质未取得：SHS-03德国、FDM-01/02巴西等，不参与任何路线分配）；6个单元资质办理中标注合规风险仍可分配；FBA德国站辅食机品类未ungating正确拦截。

六、统计闭合
量闭合：已分配{TOTAL_ALLOC:,}+缺口{TOTAL_GAP:,}=需求{TOTAL_DEMAND:,}；状态互斥合计53；产能超载违规0；成本勾稽差0；分配记录时效达标率100%（余量≥0，含边界=0）。

七、治理洞察
美国三路线产能均衡但单件成本差异显著（FBA $5.52 vs 直发 $8.14），直发美国仅承接1,300件溢出缓冲，建议美国直发作为弹性产能而非主力；德国缺口3,000件集中于辅食机FBA受限与资质办理中，建议优先推进德国CE/LVD资质办理与FBA ungating；巴西缺口2,100件因直发产能8,500封顶且为巴西唯一可行路线，建议评估巴西本地海外仓或Mercado Libre仓配替代方案。"""

deliverable = f"跨境履约路线选择与成本测算表.xlsx（deliverables/，9个工作表：决策总览/可行性核验/时效承诺匹配/产能溢出分配/成本测算/合规资质约束/路线决策明细/参数快照/统计与核验）"

rubrics = [
    ["履约路线可行性核验（六约束）", f"对{N_DEM}个SKU×渠道市场组合逐单元核验三路线可行性：可行路线数分布0:{N_FEAS_DIST[0]}/1:{N_FEAS_DIST[1]}/2:{N_FEAS_DIST[2]}/3:{N_FEAS_DIST[3]}、可行格合计{N_FEAS_CELLS}；市场覆盖（R-OW仅US、R-FBA美英德、R-DROP四国）、时效（路线天数≤渠道承诺）、资质（未取得即阻断）、直发物理（毛重≤2.0kg）与清关（申报价≤免税额度）、FBA-DE辅食机ungating准入全部正确判定", "可行性是分配前提，任一约束漏判会导致不可行路线被分配或可行路线被误杀", "附件01口径规则、附件02时效台账、附件04路线参数、附件05合规矩阵；deliverable可行性核验表", f"可行路线数分布0:{N_FEAS_DIST[0]}/1:{N_FEAS_DIST[1]}/2:{N_FEAS_DIST[2]}/3:{N_FEAS_DIST[3]}±0；可行格{N_FEAS_CELLS}±0；合规阻断{CNT_STATUS['合规阻断']}单元、无可行路线{CNT_STATUS['无可行路线']}单元", "可行性可按约束维度分别列示或合并判定，但六类约束须全部覆盖且结论一致", "遗漏任一约束维度、可行路线数分布错误、或把资质未取得/准入受限单元判为可行"],
    ["渠道时效承诺匹配", f"10个渠道×市场前台承诺时效与三路线履约时效逐一匹配：分配明细{len(ALLOC)}条全部时效余量≥0（达标），含余量=0边界案例；时效匹配表前台×路线组合判定（达标/不达标/不覆盖）正确", "时效承诺是渠道对买家的绑定约束，超时即违约，必须作为硬约束前置过滤", "附件02时效台账、附件04路线时效；deliverable时效承诺匹配表+分配明细时效余量列", f"分配记录时效达标率100%（{len(ALLOC)}/{len(ALLOC)}）；时效余量≥0；不覆盖组合正确标注", "时效可按前台×路线矩阵或逐分配行列示，但须证明所有分配均满足承诺", "存在时效余量<0的分配、或把不覆盖市场的路线判为时效达标"],
    ["产能约束与溢出分配", f"8个覆盖路线×市场产能上限全部不超载（超载违规=0）；FBA美英德、海外仓美国、直发巴西满载；美国{market_stat['US']['demand']:,}件三路线竞争全量分配零缺口，UK/DE/BR缺口正确识别；溢出分配{CNT_STATUS['产能溢出']}单元、拆分{SPLIT_ROWS}单元", "产能是硬约束，溢出分配决定次优路线选择，缺口须单列而非强行超载", "附件04路线产能、附件01分配规则；deliverable产能溢出分配表", f"产能占用≤上限全部成立；路线分配量R-OW {ROUTE_SUM['R-OW']['qty']:,}/R-FBA {ROUTE_SUM['R-FBA']['qty']:,}/R-DROP {ROUTE_SUM['R-DROP']['qty']:,}±0；缺口{TOTAL_GAP:,}件", "分配顺序可有多种合理启发式，但产能不超载、缺口闭合、溢出方向正确为硬性", "任一路线×市场占用>上限、缺口未识别、或溢出分配违反时效/合规约束"],
    ["跨境履约成本测算", f"单位含退货成本=履约成本（头程+操作+末端按路线×市场×重量段）+退货率×退货处理费$3.50；行成本=分配量×单位成本；路线总成本=行成本+固定费；总成本${float(GRAND_COST):,.2f}（行成本${line_cost_total:,.2f}+固定费${fixed_total:,.2f}），勾稽差=0", "成本测算是路线选择的经济性依据，必须从参数到汇总全链路可复算", "附件04成本参数与清关参数；deliverable成本测算表+参数快照", f"路线成本R-OW ${float(ROUTE_SUM['R-OW']['total']):,.2f}/R-FBA ${float(ROUTE_SUM['R-FBA']['total']):,.2f}/R-DROP ${float(ROUTE_SUM['R-DROP']['total']):,.2f}±0.01；总成本${float(GRAND_COST):,.2f}±0.01；勾稽差0", "成本可按路线/市场/重量段多维列示，但合计与勾稽必须一致", "成本漏算固定费/退货费、单位成本口径错误、或总成本与明细不符"],
    ["合规资质约束应用", f"SKU×市场资质状态（已取得/办理中/未取得）逐单元应用：{CNT_STATUS['合规阻断']}个合规阻断单元（资质未取得）不参与分配、{CERT_RISK_ROWS}个办理中单元标注合规风险；FBA-DE辅食机ungating准入正确拦截", "合规是上线前提，资质未取得必须阻断而非降级处理，办理中须显性标注风险", "附件05资质矩阵与准入规则；deliverable合规资质约束表+决策明细资质风险列", f"合规阻断{CNT_STATUS['合规阻断']}单元、资质风险（办理中）{CERT_RISK_ROWS}单元；无资质未取得单元被分配", "合规可按SKU×市场矩阵或逐需求行列示，但阻断/风险判定须覆盖全部单元", "资质未取得单元仍被分配、办理中未标注风险、或准入规则漏判"],
    ["路线决策输出（五态+首选+建议）", f"{N_DEM}个需求单元给出唯一决策状态：正常分配{CNT_STATUS['正常分配']}/产能溢出{CNT_STATUS['产能溢出']}/产能缺口{CNT_STATUS['产能缺口']}/无可行路线{CNT_STATUS['无可行路线']}/合规阻断{CNT_STATUS['合规阻断']}互斥合计{N_DEM}；每单元给出首选路线（无约束成本最低）与实际分配对比、处置建议与资质风险标记", "决策输出是交付核心，五态互斥+首选对比+建议构成完整决策闭环", "deliverable路线决策明细表", f"五态计数{CNT_STATUS['正常分配']}/{CNT_STATUS['产能溢出']}/{CNT_STATUS['产能缺口']}/{CNT_STATUS['无可行路线']}/{CNT_STATUS['合规阻断']}±0合计{N_DEM}；每行有首选路线、状态、建议", "状态命名可不同但须互斥完备、覆盖五类情形", "状态重叠/遗漏、缺首选路线对比、或无处置建议"],
    ["分市场/渠道分配结果正确性", f"美国{market_stat['US']['demand']:,}件全量分配（海外仓{rm_stat[('R-OW','US')][0]:,}+FBA{rm_stat[('R-FBA','US')][0]:,}+直发{rm_stat[('R-DROP','US')][0]:,}）零缺口；英国分配{market_stat['UK']['alloc']:,}缺口{market_stat['UK']['gap']:,}、德国{market_stat['DE']['alloc']:,}/{market_stat['DE']['gap']:,}、巴西{market_stat['BR']['alloc']:,}/{market_stat['BR']['gap']:,}；分市场行成本US ${market_stat['US']['cost']:,.0f}/UK ${market_stat['UK']['cost']:,.0f}/DE ${market_stat['DE']['cost']:,.0f}/BR ${market_stat['BR']['cost']:,.0f}", "分配结果须与产能、时效、成本、合规全部约束自洽，是评分的核心实算依据", "deliverable分配明细+成本测算+统计与核验", f"分市场分配量{market_stat['US']['alloc']:,}/{market_stat['UK']['alloc']:,}/{market_stat['DE']['alloc']:,}/{market_stat['BR']['alloc']:,}±0；分市场缺口{market_stat['UK']['gap']:,}/{market_stat['DE']['gap']:,}/{market_stat['BR']['gap']:,}±0", "可按市场或市场×渠道列示，但各市场合计与缺口须准确", "分市场合计错误、缺口归属错误、或与产能约束矛盾"],
    ["统计闭合与勾稽核验", "量闭合（已分配52,000+缺口6,300=需求58,300）、状态互斥合计53、产能不超载、成本勾稽差0、时效全达标——统计与核验表全部通过", "闭合勾稽是数据可信度底线，任何一项不平即说明计算链有断点", "deliverable统计与核验表", "全部校验项判定=通过；量/状态/产能/成本/时效五类勾稽差均=0", "核验可用不同表呈现，但五类勾稽关系必须显式且结果为0", "任一勾稽差≠0、或缺少闭合校验"],
    ["交付物结构与附件口径一致", "交付工作簿含决策总览/可行性核验/时效承诺匹配/产能溢出分配/成本测算/合规资质约束/路线决策明细/参数快照/统计与核验9表；参数快照为公式唯一数据源；5份附件为纯输入不含结果", "结构完整+单一数据源+附件无结果泄漏，保证可复算与防抄", "deliverables/跨境履约路线选择与成本测算表.xlsx、attachments/×5", "9表齐全；公式引用参数快照；附件不含分配/成本结果数字", "表数可增减但须覆盖五能力域+核验，参数须单一来源", "缺能力域工作表、参数多处复制不一致、或附件泄漏结果"],
    ["跨境履约治理洞察与改进建议（加分项）", "基于实算结果提出治理洞察：如美国三路线产能均衡但单件成本差异（FBA约$5.52 vs 直发约$8.14）提示美国直发仅作溢出缓冲；德国缺口3,000件集中在辅食机FBA受限+资质办理中，建议优先推进DE资质与ungating；巴西缺口2,100件因直发产能8,500封顶，建议评估巴西海外仓或换渠道", "洞察须引用实算数值且与判定一致，把路线决策转化为履约网络改进", "stats.json实算、deliverable分配与成本结果", "至少1条引用实算数值的可落地治理建议", "洞察方向不限（产能/资质/成本/渠道），但数值须可复算且逻辑成立", "无数据支撑的泛泛建议、或数值与实算矛盾"],
]

qualification = ("8年跨境电商履约与国际物流运营经验，主导过母婴品类Amazon/独立站/TikTok Shop/Mercado Libre"
    "多渠道跨境履约网络规划；熟悉海外仓/FBA/跨境直发三条履约路线的覆盖市场、时效承诺、产能约束与溢出分配、"
    "分重量段成本测算（头程+仓内操作+末端+退货处理费）、目的国清关免税额度与直发小包物理限制、"
    "SKU×市场进口资质（CPC/UKCA/CE/FDA/INMETRO等）与渠道准入（FBA ungating）合规约束；"
    "能够把渠道时效台账、SKU备货需求、路线资源成本参数与资质矩阵转化为可审计、可复算的跨境履约路线决策与成本测算报告。")
spec = {
    "tid": TID, "s2": "国际履约工作流", "s3": "选择跨境履约路线", "industry": "零售电商",
    "skill_desc": SKILL_DESC, "roles": ROLES_TXT, "ability": ABILITY_TXT,
    "prompt": prompt, "attach_list": attach_list, "long_attach1": long_attach1,
    "steps": steps, "golden": golden, "deliverable": deliverable, "long_attach2": long_attach2,
    "rubrics": rubrics, "qualification": qualification,
    "difficulty": "high", "meta_hit": True, "position": "履约计划专员", "online": False,
}
json.dump(spec, open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("spec.json written; rubrics=", len(rubrics))

# ================= TASK.md =================
ability_text = ABILITY_TXT.replace("|||", "\\|\\|\\|")
task_md = f'''---
title: 选择跨境履约路线 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 选择跨境履约路线 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 国际履约工作流 |
| 三级Skill | 选择跨境履约路线 |
| 对应岗位 | {ROLES_TXT} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 2026Q2新品常态化备货期跨境履约路线选择。{N_DEM}个SKU×渠道市场组合需求单元共{TOTAL_DEMAND:,}件，在美国海外仓/亚马逊FBA/跨境直发专线三条候选路线间完成可行性核验、时效承诺匹配、产能约束溢出分配、跨境履约成本测算、合规资质约束应用与路线决策输出。与已提交T1（{ "7709037410340310803" }，Q4大促SKU×目的国×渠道订单级分配）区隔：本题为Q2新品常态化季度备货，决策单元为SKU×渠道市场组合的季度需求，核心为渠道SLA承诺匹配、产能溢出分配与合规资质约束应用。

## 边界判例

- 可行性六约束：市场覆盖（R-OW仅美国、R-FBA美英德、R-DROP四国）、时效承诺（路线天数≤渠道承诺）、合规资质（SKU×市场未取得即阻断）、直发物理（毛重≤2.0kg）、清关免税额度（申报价≤目的国额度）、渠道准入（FBA-DE辅食机ungating）。
- 分配规则：按（可行路线数升序→承诺天数升序→需求行ID）处理，单元内按单位含退货成本升序尝试可行路线、产能先到先得，溢出至次优路线（单元最多拆3条），产能耗尽记缺口。
- 成本口径：单位含退货成本=履约成本（头程+操作+末端按路线×市场×重量段）+退货率×退货处理费$3.50；路线总成本=行成本+季度固定费。
- 五态互斥：合规阻断→无可行路线→产能缺口→产能溢出→正常分配（优先级判定）。

## meta 说明

`skill_desc`、`roles`、`ability` 逐字采用权威 brief 的 P1 组「选择跨境履约路线」契约。**ability 为 `[3/6]` 异常形态（5个`|||`项+`[3/6]`后缀，N≠项数），按 wave_64/69 同型判例 verbatim 照抄**：spec.json 只写 `ability` 字段为完整逐字串（含` [3/6]`后缀），不写 ability_options/ability_pick，compose_ability 原样透传，answer.json 能力串恰出现1次`[3/6]`。meta_hit=true、online=false、difficulty=high。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 需求单元：{N_DEM}个=12SKU×10前台，需求{TOTAL_DEMAND:,}件；分配{TOTAL_ALLOC:,}件（{ALLOC_RATE*100:.1f}%）、缺口{TOTAL_GAP:,}件。
- 决策状态：正常{CNT_STATUS['正常分配']}、产能溢出{CNT_STATUS['产能溢出']}、产能缺口{CNT_STATUS['产能缺口']}、无可行路线{CNT_STATUS['无可行路线']}、合规阻断{CNT_STATUS['合规阻断']}，互斥合计{N_DEM}。
- 可行性：可行路线数分布0:{N_FEAS_DIST[0]}/1:{N_FEAS_DIST[1]}/2:{N_FEAS_DIST[2]}/3:{N_FEAS_DIST[3]}，可行格{N_FEAS_CELLS}。
- 路线分配：R-OW {ROUTE_SUM['R-OW']['qty']:,}件、R-FBA {ROUTE_SUM['R-FBA']['qty']:,}件、R-DROP {ROUTE_SUM['R-DROP']['qty']:,}件；占比{ROUTE_SHARE['R-OW']*100:.1f}%/{ROUTE_SHARE['R-FBA']*100:.1f}%/{ROUTE_SHARE['R-DROP']*100:.1f}%。
- 成本：总成本${float(GRAND_COST):,.2f}=行成本${line_cost_total:,.2f}+固定费${fixed_total:,.2f}；路线成本R-OW ${float(ROUTE_SUM['R-OW']['total']):,.2f}/R-FBA ${float(ROUTE_SUM['R-FBA']['total']):,.2f}/R-DROP ${float(ROUTE_SUM['R-DROP']['total']):,.2f}；单位均摊FBA ${UNIT_AVG['R-FBA']:.2f}<海外仓 ${UNIT_AVG['R-OW']:.2f}<直发 ${UNIT_AVG['R-DROP']:.2f}。
- 市场：美国{market_stat['US']['alloc']:,}/{market_stat['US']['gap']:,}缺口、英国{market_stat['UK']['alloc']:,}/{market_stat['UK']['gap']:,}、德国{market_stat['DE']['alloc']:,}/{market_stat['DE']['gap']:,}、巴西{market_stat['BR']['alloc']:,}/{market_stat['BR']['gap']:,}。
- 交付物：{len(wb.sheetnames)}个工作表，公式{nf}个，OOXML缓存{ncache}个，公式语义独立复算最大误差{err}。

## 产物清单

- `attachments/`（5）：附件01_履约路线选择任务书与口径规则.xlsx、附件02_渠道时效承诺台账.xlsx、附件03_SKU参数与备货需求计划.xlsx、附件04_履约路线资源与成本参数.xlsx、附件05_合规资质与准入规则矩阵.xlsx
- `deliverables/`（1）：跨境履约路线选择与成本测算表.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 选择跨境履约路线 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 选择跨境履约路线

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 国际履约工作流 |
| 三级Skill | 选择跨境履约路线 |
| 场景 | 棉朵BloomBaby 2026Q2新品常态化备货期跨境履约路线选择：海外仓/FBA/直发三路线可行性核验、渠道时效承诺匹配、产能约束与溢出分配、跨境履约成本测算、合规资质约束应用、路线决策输出 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：履约路线可行性核验、渠道时效承诺匹配、产能约束与溢出分配、跨境履约成本测算、合规资质约束应用。
- ability 为 `[3/6]` verbatim 逐字串（不写 ability_options/ability_pick）；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 决策主体：棉朵（上海）母婴科技有限公司（品牌棉朵BloomBaby）跨境履约团队；计划期2026Q2新品常态化备货。
- 决策单元：12个SKU×10个渠道市场前台（Amazon/独立站/TikTok Shop/Mercado Libre×美国/英国/德国/巴西）共53个需求单元{TOTAL_DEMAND:,}件。
- 三条候选路线：R-OW美国海外仓（仅US）、R-FBA亚马逊FBA（美/英/德）、R-DROP跨境直发专线（美/英/德/巴西）。
- 可行性六约束：市场覆盖、时效承诺（路线天数≤渠道承诺）、合规资质（未取得阻断）、直发物理（毛重≤2.0kg）、清关免税额度、渠道准入（FBA-DE辅食机ungating）。
- 分配规则：最受限优先（可行路线数→承诺天数→需求行ID）+单位含退货成本升序+产能先到先得，溢出至次优路线、缺口单列。
- 成本口径：单位含退货成本=履约成本+退货率×$3.50；路线总成本=行成本+固定费（R-OW $7,800/R-DROP $1,200/R-FBA $0）。
- 五态互斥：合规阻断→无可行路线→产能缺口→产能溢出→正常分配。

## 与同波题目的实质区隔

本题是组内「选择跨境履约路线」P1，与已提交T1 `7709037410340310803`共享s3 meta但场景区隔：T1为Q4大促（双11+黑五）SKU×目的国×渠道订单级履约分配（FBA在库可发/本地仓/直发溢出/例外四方式、三币种运价汇率、清关HS归类），本题为2026Q2新品常态化季度备货，决策单元升级为SKU×渠道市场组合的季度需求，核心新增渠道SLA时效承诺匹配、产能溢出分配（最受限优先+成本升序）与合规资质约束应用（资质矩阵+准入规则）。meta的skill_desc/roles/ability逐字采用brief内联契约（ability含`[3/6]`后缀verbatim）。

## 关键数字（stats.json实算）

- 需求{TOTAL_DEMAND:,}件/53单元；分配{TOTAL_ALLOC:,}件（{ALLOC_RATE*100:.1f}%）、缺口{TOTAL_GAP:,}件。
- 状态：正常{CNT_STATUS['正常分配']}、溢出{CNT_STATUS['产能溢出']}、缺口{CNT_STATUS['产能缺口']}、无可行{CNT_STATUS['无可行路线']}、阻断{CNT_STATUS['合规阻断']}。
- 可行性：分布0:{N_FEAS_DIST[0]}/1:{N_FEAS_DIST[1]}/2:{N_FEAS_DIST[2]}/3:{N_FEAS_DIST[3]}，可行格{N_FEAS_CELLS}。
- 路线：R-OW {ROUTE_SUM['R-OW']['qty']:,}/R-FBA {ROUTE_SUM['R-FBA']['qty']:,}/R-DROP {ROUTE_SUM['R-DROP']['qty']:,}件；成本${float(GRAND_COST):,.2f}。
- 市场缺口：UK {market_stat['UK']['gap']:,}/DE {market_stat['DE']['gap']:,}/BR {market_stat['BR']['gap']:,}；US零缺口。
- 公式：{nf}个；OOXML缓存{ncache}个；公式语义独立复算最大误差{err}。

## 产物清单

- attachments/：附件01_履约路线选择任务书与口径规则.xlsx、附件02_渠道时效承诺台账.xlsx、附件03_SKU参数与备货需求计划.xlsx、附件04_履约路线资源与成本参数.xlsx、附件05_合规资质与准入规则矩阵.xlsx
- deliverables/：跨境履约路线选择与成本测算表.xlsx（{len(wb.sheetnames)}表）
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

# ---------- 品牌红线扫描 ----------
BANNED = ['朵' + '芽', 'Do' + 'oya', 'do' + 'oya', '乐' + '购' + '优' + '品']
def scan_forbidden():
    hits, paths = [], []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != '__pycache__']
        for fn in files:
            paths.append(os.path.join(base, fn))
    if os.path.exists(doc_path):
        paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith('.xlsx'):
            with zipfile.ZipFile(p) as z:
                text = '\n'.join(z.read(n).decode('utf-8', 'ignore') for n in z.namelist() if n.endswith('.xml'))
        else:
            text = open(p, encoding='utf-8', errors='ignore').read()
        for word in BANNED:
            if word in text:
                hits.append((os.path.relpath(p, PKG), word))
    return hits
brand_hits = scan_forbidden()
assert not brand_hits, brand_hits
print("brand_scan_hits=", brand_hits)
print("TASK.md + docs written; brand scan clean")
print("DONE")
