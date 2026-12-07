#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037487876509503 履约网络规划工作流 > 优化履约网络布局（P2，meta_hit=false）
场景：棉朵BloomBaby 对现有 8 仓网络做存量整合诊断，识别低效仓（利用率低/重叠覆盖/成本倒挂），
      制定关停并转方案、订单重分配影响测算、库存搬迁盈亏平衡与过渡期风险预案。
      本题是存量整合减量重分配，不是新开仓增量选址。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import math
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037487876509503"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BATCH = "2026Q2现有仓网整合"
PROJECT_CODE = "WN-2026Q2"
BASELINE_MONTH = "2026-04"
DECISION_DATE = date(2026, 5, 15)
TRANSITION_START = date(2026, 6, 1)
CUTOVER_DATE = date(2026, 7, 1)
TRANSITION_END = date(2026, 8, 15)
TOTAL_WAREHOUSES = 8
TOTAL_LANES = 34
MAX_POST_UTILIZATION = Decimal("0.85")
MAX_LANE_TIME_DEGRADATION_H = Decimal("4.0")
LOW_UTILIZATION_THRESHOLD = Decimal("0.45")
OVERLAP_REDUNDANT_THRESHOLD = Decimal("0.70")
COST_INVERSION_THRESHOLD = Decimal("1.20")
INVENTORY_PAYBACK_THRESHOLD_MONTHS = Decimal("3.0")
PROGRAM_PAYBACK_THRESHOLD_MONTHS = Decimal("6.0")
TRANSFORM_POST_FIXED_WAN = Decimal("117.0000")
RELOCATION_WEEKS = Decimal("4")

# ============================================================
# 一、样式、Decimal、公式缓存与通用写表工具
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}

DATE_FMT = "yyyy-mm-dd"
INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
NUM4_FMT = "#,##0.0000"
NUM6_FMT = "0.000000"
PCT6_FMT = "0.000000%"


def D(x):
    return Decimal(str(x))


def q2(x):
    return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q4(x):
    return D(x).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def q6(x):
    return D(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def pct6_ratio(a, b):
    return float(q6(D(a) / D(b))) if b else 0.0


def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%"


def fmt4(x):
    return f"{q4(x):.4f}"


def fmt2(x):
    return f"{q2(x):.2f}"


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    """写单元格；val=(公式, 缓存值) 时记录 OOXML 缓存。"""
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
        cell.value = val[0]
        FORMULA_CACHE[(ws.title, f"{get_column_letter(col)}{row}")] = fnum(val[1])
    else:
        cell.value = fnum(val)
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


def write_table(ws, start_row, headers, rows, fmts=None, widths=None, title=None, notes=None,
                bold_last=False):
    """按固定版式写表。返回 (header_row, first_data_row, last_data_row)。"""
    r = start_row
    if title:
        ws.cell(row=r, column=1, value=title).font = TITLE_FONT
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(headers))
        r += 2
    header_row = r
    for c, h in enumerate(headers, 1):
        put(ws, header_row, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[header_row].height = 30
    first_data_row = header_row + 1
    for ri, row in enumerate(rows):
        rr = first_data_row + ri
        for c, v in enumerate(row, 1):
            fmt = fmts.get(c) if fmts else None
            put(ws, rr, c, v, fmt=fmt, bold=(bold_last and ri == len(rows) - 1))
    last_data_row = first_data_row + len(rows) - 1 if rows else header_row
    if widths:
        autowidth(ws, widths)
    if notes:
        nr = last_data_row + 2
        for n in notes:
            ws.cell(row=nr, column=1, value=n).font = NOTE_FONT
            ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=len(headers))
            nr += 1
    return header_row, first_data_row, last_data_row


def save_with_cache(wb, path):
    """保存 xlsx，并把公式计算结果写入 OOXML cached value。"""
    wb.save(path)
    expected = dict(FORMULA_CACHE)
    if not expected:
        return expected
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns)
    with zipfile.ZipFile(path, "r") as zin:
        files = {n: zin.read(n) for n in zin.namelist()}
    wb_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib["Target"].lstrip("/")
        rid_to_target[rel.attrib["Id"]] = tgt if tgt.startswith("xl/") else "xl/" + tgt
    sheet_to_xml = {}
    for sheet_el in wb_root.iter(f"{{{ns}}}sheet"):
        sheet_to_xml[sheet_el.attrib["name"]] = rid_to_target[sheet_el.attrib[f"{{{rel_ns}}}id"]]
    by_xml = defaultdict(dict)
    for (sheet_name, coord), cached_val in expected.items():
        by_xml[sheet_to_xml[sheet_name]][coord] = cached_val
    for xml_path, cmap in by_xml.items():
        root = ET.fromstring(files[xml_path])
        for c_el in root.iter(f"{{{ns}}}c"):
            ref = c_el.attrib.get("r")
            if ref in cmap:
                val = cmap[ref]
                if isinstance(val, str):
                    c_el.attrib["t"] = "str"
                else:
                    c_el.attrib.pop("t", None)
                v_el = c_el.find(f"{{{ns}}}v")
                if v_el is None:
                    v_el = ET.SubElement(c_el, f"{{{ns}}}v")
                v_el.text = str(val)
        files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, content in files.items():
            zout.writestr(name, content)
    FORMULA_CACHE.clear()
    return expected


def verify_formula_cache(path, expected):
    """回读公式与缓存值，要求零误差。"""
    wbf = openpyxl.load_workbook(path, data_only=False, read_only=True)
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    errors = []
    for (sheet, coord), exp in expected.items():
        fval = wbf[sheet][coord].value
        cval = wbv[sheet][coord].value
        if not (isinstance(fval, str) and fval.startswith("=")):
            errors.append(f"{sheet}!{coord} 未保留公式: {fval!r}")
            continue
        if isinstance(exp, (int, float)) and isinstance(cval, (int, float)):
            if abs(float(cval) - float(exp)) > 1e-7:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors


# ============================================================
# 二、现有 8 仓、34 条区域需求线路与候选路由主数据
# ============================================================
WAREHOUSES = [
    dict(id="WH01", name="上海青浦中心仓", city="上海", region="华东", role="区域核心仓", capacity=165000,
         orders=124000, inventory=420000, fixed_wan=Decimal("190.0000"), handling_yuan=Decimal("4.10"),
         overlap=Decimal("0.620000"), criticality="高", lease="中长期租赁", evidence="WMS-2026-04/WH01"),
    dict(id="WH02", name="苏州昆山仓", city="苏州", region="华东", role="区域卫星仓", capacity=90000,
         orders=51000, inventory=150000, fixed_wan=Decimal("102.0000"), handling_yuan=Decimal("4.30"),
         overlap=Decimal("0.640000"), criticality="中", lease="中长期租赁", evidence="WMS-2026-04/WH02"),
    dict(id="WH03", name="杭州萧山仓", city="杭州", region="华东", role="区域卫星仓", capacity=85000,
         orders=30600, inventory=95000, fixed_wan=Decimal("92.0000"), handling_yuan=Decimal("4.60"),
         overlap=Decimal("0.760000"), criticality="中", lease="灵活租赁", evidence="WMS-2026-04/WH03"),
    dict(id="WH04", name="北京通州仓", city="北京", region="华北", role="区域核心仓", capacity=150000,
         orders=91000, inventory=330000, fixed_wan=Decimal("160.0000"), handling_yuan=Decimal("4.40"),
         overlap=Decimal("0.480000"), criticality="高", lease="中长期租赁", evidence="WMS-2026-04/WH04"),
    dict(id="WH05", name="天津武清仓", city="天津", region="华北", role="区域卫星仓", capacity=70000,
         orders=31500, inventory=105000, fixed_wan=Decimal("80.0000"), handling_yuan=Decimal("4.80"),
         overlap=Decimal("0.820000"), criticality="中", lease="灵活租赁", evidence="WMS-2026-04/WH05"),
    dict(id="WH06", name="广州黄埔仓", city="广州", region="华南", role="区域核心仓", capacity=130000,
         orders=92500, inventory=350000, fixed_wan=Decimal("170.0000"), handling_yuan=Decimal("4.20"),
         overlap=Decimal("0.510000"), criticality="高", lease="中长期租赁", evidence="WMS-2026-04/WH06"),
    dict(id="WH07", name="深圳宝安仓", city="深圳", region="华南", role="城市高租金仓", capacity=85000,
         orders=59500, inventory=210000, fixed_wan=Decimal("145.0000"), handling_yuan=Decimal("4.90"),
         overlap=Decimal("0.580000"), criticality="高", lease="高租金长租", evidence="WMS-2026-04/WH07"),
    dict(id="WH08", name="成都双流仓", city="成都", region="西南", role="区域核心仓", capacity=95000,
         orders=61750, inventory=220000, fixed_wan=Decimal("118.0000"), handling_yuan=Decimal("4.40"),
         overlap=Decimal("0.240000"), criticality="高", lease="中长期租赁", evidence="WMS-2026-04/WH08"),
]
WH_BY_ID = {w["id"]: w for w in WAREHOUSES}
TRANSFORM_FIXED_SAVING_WAN = q4(WH_BY_ID["WH07"]["fixed_wan"] - TRANSFORM_POST_FIXED_WAN)
assert TRANSFORM_FIXED_SAVING_WAN > 0
WH_XY = {
    "WH01": (31.23, 121.47), "WH02": (31.30, 120.58), "WH03": (30.23, 120.16),
    "WH04": (39.90, 116.65), "WH05": (39.34, 117.36), "WH06": (23.13, 113.46),
    "WH07": (22.55, 114.05), "WH08": (30.57, 104.07),
}

LANE_INPUTS = [
    ("E01", "上海都市圈", (31.23, 121.47), "WH01", 44000), ("E02", "苏南城市群", (31.35, 120.50), "WH01", 24000),
    ("E03", "南京都市圈", (32.06, 118.80), "WH01", 20000), ("E04", "苏中苏北", (33.35, 120.16), "WH01", 18000),
    ("E05", "合肥皖中", (31.82, 117.23), "WH01", 18000), ("E06", "苏州环太湖", (31.30, 120.58), "WH02", 15000),
    ("E07", "上海北部卫星", (31.40, 121.30), "WH02", 8000), ("E08", "浙西皖南", (29.71, 118.34), "WH02", 12000),
    ("E09", "皖江城市带", (31.35, 118.38), "WH02", 7000), ("E10", "苏南东部", (31.65, 120.75), "WH02", 9000),
    ("E11", "杭州都市圈", (30.23, 120.16), "WH03", 13600), ("E12", "浙东沿海", (29.87, 121.55), "WH03", 9000),
    ("E13", "浙中金衢", (29.08, 119.65), "WH03", 8000), ("N01", "北京都市圈", (39.90, 116.40), "WH04", 36000),
    ("N02", "河北北部", (40.77, 114.89), "WH04", 19000), ("N03", "山西中部", (37.87, 112.55), "WH04", 13000),
    ("N04", "内蒙古呼包鄂", (40.84, 111.75), "WH04", 9000), ("N05", "冀中南", (38.04, 114.51), "WH04", 14000),
    ("N06", "天津都市圈", (39.13, 117.20), "WH05", 15000), ("N07", "冀东沿海", (39.63, 118.18), "WH05", 9000),
    ("N08", "北京北部远郊", (40.38, 116.84), "WH05", 7500), ("S01", "广州都市圈", (23.13, 113.26), "WH06", 32000),
    ("S02", "珠江西岸", (22.90, 113.10), "WH06", 18000), ("S03", "粤东", (23.35, 116.68), "WH06", 14000),
    ("S04", "粤西广西", (22.82, 108.37), "WH06", 19500), ("S05", "海南", (20.04, 110.20), "WH06", 9000),
    ("S06", "深圳都市圈", (22.55, 114.06), "WH07", 28000), ("S07", "珠江东岸", (22.90, 114.30), "WH07", 12000),
    ("S08", "粤东沿海", (23.66, 116.62), "WH07", 9500), ("S09", "粤西高速干线", (21.27, 110.36), "WH07", 10000),
    ("W01", "成都都市圈", (30.57, 104.07), "WH08", 26000), ("W02", "重庆都市圈", (29.56, 106.55), "WH08", 18000),
    ("W03", "川南", (28.75, 104.64), "WH08", 7500), ("W04", "云贵", (25.49, 103.80), "WH08", 10250),
]
CORE_24H = {"E01", "E06", "E07", "E10", "E11", "N01", "N06", "S01", "S02", "S06", "S07", "W01"}
REMOTE_48H = {"E04", "E08", "N03", "N04", "S04", "S05", "S08", "S09", "W04"}


def promise_hours_for(lane_id):
    if lane_id in CORE_24H:
        return Decimal("24.0")
    if lane_id in REMOTE_48H:
        return Decimal("48.0")
    return Decimal("36.0")


def haversine_km(a, b):
    lat1, lon1 = a
    lat2, lon2 = b
    radius = 6371.0
    dlat = math.radians(lat2 - lat1)
    dlon = math.radians(lon2 - lon1)
    x = math.sin(dlat / 2) ** 2 + math.cos(math.radians(lat1)) * math.cos(math.radians(lat2)) * math.sin(dlon / 2) ** 2
    return 2 * radius * math.asin(math.sqrt(x))


# 关键线路的时效按路由审计校正：杭州->苏州恰为+4.0小时，金华->苏州校正后也恰为+4.0小时。
HOUR_OVERRIDES = {
    ("E11", "WH03"): Decimal("14.0"),
    ("E11", "WH02"): Decimal("18.0"),
    ("E13", "WH02"): Decimal("23.4"),
}

lanes = []
route_matrix = []
for lane_id, region, xy, current_wh, monthly_orders in LANE_INPUTS:
    lane = dict(lane_id=lane_id, region=region, xy=xy, current_wh=current_wh,
                monthly_orders=monthly_orders, promise_hours=promise_hours_for(lane_id))
    lanes.append(lane)
    for wh in WAREHOUSES:
        road_km = D(haversine_km(xy, WH_XY[wh["id"]]) * 1.18).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)
        transport_cost = q2(Decimal("5.80") + road_km * Decimal("0.0065"))
        delivery_hours = (Decimal("14.0") + road_km / Decimal("30")).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)
        delivery_hours = HOUR_OVERRIDES.get((lane_id, wh["id"]), delivery_hours)
        route_matrix.append(dict(lane_id=lane_id, region=region, warehouse_id=wh["id"], warehouse_name=wh["name"],
                                 road_km=road_km, transport_cost=transport_cost, delivery_hours=delivery_hours,
                                 within_promise=delivery_hours <= lane["promise_hours"]))
ROUTE_BY_LANE_WH = {(r["lane_id"], r["warehouse_id"]): r for r in route_matrix}

# 存量整合的订单重分配方案：只处理关停仓订单，不新增仓；WH07 转型但不改变订单归属。
POST_ASSIGNMENT = {
    "E11": "WH02", "E13": "WH02", "E12": "WH01",
    "N06": "WH04", "N07": "WH04", "N08": "WH04",
}
for lane in lanes:
    key = (lane["lane_id"], lane["current_wh"])
    lane["current_route"] = ROUTE_BY_LANE_WH[key]
    lane["post_wh"] = POST_ASSIGNMENT.get(lane["lane_id"], lane["current_wh"])
    lane["post_route"] = ROUTE_BY_LANE_WH[(lane["lane_id"], lane["post_wh"])]
    lane["cost_delta_yuan"] = lane["post_route"]["transport_cost"] - lane["current_route"]["transport_cost"]
    lane["time_delta_hours"] = lane["post_route"]["delivery_hours"] - lane["current_route"]["delivery_hours"]
    lane["affected"] = lane["post_wh"] != lane["current_wh"]
    lane["degraded"] = lane["time_delta_hours"] > 0
    lane["monthly_cost_delta_yuan"] = lane["cost_delta_yuan"] * D(lane["monthly_orders"])
    lane["positive_order_hours"] = lane["time_delta_hours"] * D(lane["monthly_orders"]) if lane["degraded"] else Decimal("0")
    lane["net_order_hours"] = lane["time_delta_hours"] * D(lane["monthly_orders"])
    lane["post_promise_ok"] = lane["post_route"]["delivery_hours"] <= lane["promise_hours"]
    cur_wh = WH_BY_ID[lane["current_wh"]]
    post_wh = WH_BY_ID[lane["post_wh"]]
    lane["current_handling_yuan"] = cur_wh["handling_yuan"]
    lane["post_handling_yuan"] = post_wh["handling_yuan"]
    lane["handling_saving_yuan_month"] = (cur_wh["handling_yuan"] - post_wh["handling_yuan"]) * D(lane["monthly_orders"])

# 输入闭合：34 条线路订单量必须逐仓等于 8 仓基线订单量。
lane_orders_by_wh = Counter()
for lane in lanes:
    lane_orders_by_wh[lane["current_wh"]] += lane["monthly_orders"]
for wh in WAREHOUSES:
    assert lane_orders_by_wh[wh["id"]] == wh["orders"], (wh["id"], lane_orders_by_wh[wh["id"]], wh["orders"])
assert len(lanes) == TOTAL_LANES
assert len(route_matrix) == TOTAL_LANES * TOTAL_WAREHOUSES

# ============================================================
# 三、效率诊断、订单重分配、容量桥与财务实算
# ============================================================
total_orders = sum(w["orders"] for w in WAREHOUSES)
total_inventory_units = sum(w["inventory"] for w in WAREHOUSES)
network_fixed_wan = sum(w["fixed_wan"] for w in WAREHOUSES)
network_handling_wan = sum(w["handling_yuan"] * D(w["orders"]) / D(10000) for w in WAREHOUSES)
network_avg_cost_yuan = q6((network_fixed_wan * D(10000) + network_handling_wan * D(10000)) / D(total_orders))

for wh in WAREHOUSES:
    wh["utilization"] = q6(D(wh["orders"]) / D(wh["capacity"]))
    wh["fixed_cost_per_order"] = q6(wh["fixed_wan"] * D(10000) / D(wh["orders"]))
    wh["full_cost_per_order"] = q6(wh["fixed_wan"] * D(10000) / D(wh["orders"]) + wh["handling_yuan"])
    wh["cost_ratio"] = q6(wh["full_cost_per_order"] / network_avg_cost_yuan)
    low_util = wh["utilization"] <= LOW_UTILIZATION_THRESHOLD
    redundant = wh["overlap"] >= OVERLAP_REDUNDANT_THRESHOLD
    inverted = wh["cost_ratio"] >= COST_INVERSION_THRESHOLD
    if low_util and redundant and inverted:
        wh["diagnosis"] = "关停"
    elif inverted and wh["utilization"] > LOW_UTILIZATION_THRESHOLD:
        wh["diagnosis"] = "转型"
    else:
        wh["diagnosis"] = "保留"
    if wh["diagnosis"] == "关停":
        wh["final_action"] = "关停退出"
    elif wh["diagnosis"] == "转型":
        wh["final_action"] = "转型为高频前置仓"
    elif wh["id"] in {"WH01", "WH02", "WH04"}:
        wh["final_action"] = "保留并承接"
    else:
        wh["final_action"] = "保留"
    reasons = []
    reasons.append(f"利用率{pct6_percent(wh['orders'], wh['capacity'])}")
    reasons.append(f"覆盖重叠率{pct6_percent(wh['overlap'], 1)}")
    reasons.append(f"成本倒挂倍数{wh['cost_ratio']:.6f}")
    if wh["diagnosis"] == "关停":
        reasons.append("三项低效条件同时成立")
    elif wh["diagnosis"] == "转型":
        reasons.append("成本倒挂但服务关键性高")
    elif wh["id"] in {"WH01", "WH02", "WH04"}:
        reasons.append("承接关停仓转移订单")
    else:
        reasons.append("未同时触发低效关停条件")
    wh["diagnosis_reason"] = "；".join(reasons)

diagnosis_counts = Counter(w["diagnosis"] for w in WAREHOUSES)
assert diagnosis_counts == {"保留": 5, "关停": 2, "转型": 1}, diagnosis_counts
assert sum(diagnosis_counts.values()) == TOTAL_WAREHOUSES
closing_ids = [w["id"] for w in WAREHOUSES if w["diagnosis"] == "关停"]
transform_ids = [w["id"] for w in WAREHOUSES if w["diagnosis"] == "转型"]
retained_ids = [w["id"] for w in WAREHOUSES if w["diagnosis"] == "保留"]
receiving_ids = ["WH01", "WH02", "WH04"]

# 订单容量桥：出仓转移量=入仓承接量=受影响订单量。
outbound_transfer = {"WH03": 30600, "WH05": 31500}
inbound_transfer = {"WH01": 9000, "WH02": 21600, "WH04": 31500}
affected_orders = sum(lane["monthly_orders"] for lane in lanes if lane["affected"])
assert sum(outbound_transfer.values()) == affected_orders == sum(inbound_transfer.values())
for lane in lanes:
    if lane["affected"]:
        assert outbound_transfer[lane["current_wh"]] >= lane["monthly_orders"]

for wh in WAREHOUSES:
    wh["outbound_transfer"] = outbound_transfer.get(wh["id"], 0)
    wh["inbound_transfer"] = inbound_transfer.get(wh["id"], 0)
    wh["post_orders"] = wh["orders"] - wh["outbound_transfer"] + wh["inbound_transfer"]
    wh["post_utilization"] = q6(D(wh["post_orders"]) / D(wh["capacity"])) if wh["diagnosis"] != "关停" else Decimal("0.000000")
    wh["capacity_cap_85"] = D(wh["capacity"]) * MAX_POST_UTILIZATION
    wh["post_headroom_orders"] = int(wh["capacity_cap_85"] - D(wh["post_orders"])) if wh["diagnosis"] != "关停" else 0
    wh["capacity_status"] = "关停不适用" if wh["diagnosis"] == "关停" else ("通过" if D(wh["post_orders"]) <= wh["capacity_cap_85"] else "超限")
assert sum(w["outbound_transfer"] for w in WAREHOUSES) == sum(w["inbound_transfer"] for w in WAREHOUSES) == affected_orders
assert sum(w["post_orders"] for w in WAREHOUSES if w["diagnosis"] != "关停") == total_orders
assert all(WH_BY_ID[w]["capacity_status"] == "通过" for w in receiving_ids)
open_warehouses = [w for w in WAREHOUSES if w["diagnosis"] != "关停"]
highest_post_wh = max(open_warehouses, key=lambda x: D(x["post_orders"]) / D(x["capacity"]))
highest_post_utilization_percent = pct6_percent(highest_post_wh["post_orders"], highest_post_wh["capacity"])

# 集中承接反事实：WH03 全部订单若只进 WH02，将触发容量不足。
wh02 = WH_BY_ID["WH02"]
wh03 = WH_BY_ID["WH03"]
concentration_post_orders = wh02["orders"] + wh03["orders"]
concentration_utilization = q6(D(concentration_post_orders) / D(wh02["capacity"]))
concentration_cap = D(wh02["capacity"]) * MAX_POST_UTILIZATION
concentration_shortfall = int(D(concentration_post_orders) - concentration_cap)
assert concentration_shortfall == 5100

# 时效影响。
positive_order_hours = sum(lane["positive_order_hours"] for lane in lanes)
net_order_hours_delta = sum(lane["net_order_hours"] for lane in lanes)
weighted_positive_degradation = q6(positive_order_hours / D(affected_orders))
net_weighted_time_delta_affected = q6(net_order_hours_delta / D(affected_orders))
baseline_weighted_hours = sum(lane["current_route"]["delivery_hours"] * D(lane["monthly_orders"]) for lane in lanes) / D(total_orders)
post_weighted_hours = sum(lane["post_route"]["delivery_hours"] * D(lane["monthly_orders"]) for lane in lanes) / D(total_orders)
network_time_delta_hours = q6(post_weighted_hours - baseline_weighted_hours)
max_lane_time_degradation = max(lane["time_delta_hours"] for lane in lanes)
max_degradation_lanes = [lane["lane_id"] for lane in lanes if lane["time_delta_hours"] == max_lane_time_degradation]
promise_violation_count = sum(1 for lane in lanes if not lane["post_promise_ok"])
assert max_lane_time_degradation == MAX_LANE_TIME_DEGRADATION_H
assert promise_violation_count == 0

# 财务口径：全部用万元，内部保留 4 位小数，避免中间四舍五入造成勾稽差。
baseline_transport_wan = sum(lane["current_route"]["transport_cost"] * D(lane["monthly_orders"]) for lane in lanes) / D(10000)
post_transport_wan = sum(lane["post_route"]["transport_cost"] * D(lane["monthly_orders"]) for lane in lanes) / D(10000)
transport_increase_wan = q4(post_transport_wan - baseline_transport_wan)
post_fixed_wan = network_fixed_wan - WH_BY_ID["WH03"]["fixed_wan"] - WH_BY_ID["WH05"]["fixed_wan"] - TRANSFORM_FIXED_SAVING_WAN
fixed_saving_wan = q4(network_fixed_wan - post_fixed_wan)
post_handling_wan = sum(WH_BY_ID[lane["post_wh"]]["handling_yuan"] * D(lane["monthly_orders"]) for lane in lanes) / D(10000)
handling_saving_wan = q4(network_handling_wan - post_handling_wan)
baseline_total_cost_wan = q4(network_fixed_wan + network_handling_wan + baseline_transport_wan)
post_total_cost_wan = q4(post_fixed_wan + post_handling_wan + post_transport_wan)
monthly_net_saving_wan = q4(baseline_total_cost_wan - post_total_cost_wan)
bridge_net_saving_wan = q4(fixed_saving_wan + handling_saving_wan - transport_increase_wan)
assert monthly_net_saving_wan == bridge_net_saving_wan

wh03_handling_saving = sum(lane["handling_saving_yuan_month"] for lane in lanes if lane["current_wh"] == "WH03") / D(10000)
wh05_handling_saving = sum(lane["handling_saving_yuan_month"] for lane in lanes if lane["current_wh"] == "WH05") / D(10000)
wh03_transport_increase = sum(lane["monthly_cost_delta_yuan"] for lane in lanes if lane["current_wh"] == "WH03") / D(10000)
wh05_transport_increase = sum(lane["monthly_cost_delta_yuan"] for lane in lanes if lane["current_wh"] == "WH05") / D(10000)
action_savings = {
    "WH03关停": dict(fixed=q4(WH_BY_ID["WH03"]["fixed_wan"]), handling=q4(wh03_handling_saving),
                     transport=q4(wh03_transport_increase), net=q4(WH_BY_ID["WH03"]["fixed_wan"] + wh03_handling_saving - wh03_transport_increase)),
    "WH05关停": dict(fixed=q4(WH_BY_ID["WH05"]["fixed_wan"]), handling=q4(wh05_handling_saving),
                     transport=q4(wh05_transport_increase), net=q4(WH_BY_ID["WH05"]["fixed_wan"] + wh05_handling_saving - wh05_transport_increase)),
    "WH07转型": dict(fixed=q4(TRANSFORM_FIXED_SAVING_WAN), handling=Decimal("0.0000"),
                     transport=Decimal("0.0000"), net=q4(TRANSFORM_FIXED_SAVING_WAN)),
}
assert q4(sum(v["net"] for v in action_savings.values())) == monthly_net_saving_wan

# 库存结构与搬迁路径。WH03 洗护批次 HB03-A 8,439 件走最近承接仓 WH02，剩余洗护与棉品服饰走 WH01；
# WH05 全量并入 WH04；WH07 转型只迁移长尾低频库存 52,000 件至 WH06，订单归属不变。
inventory_categories = {
    "WH01": {"纸尿裤": 132000, "婴童洗护": 104000, "喂养用品": 92000, "棉品服饰": 92000},
    "WH02": {"纸尿裤": 45000, "婴童洗护": 38000, "喂养用品": 34000, "棉品服饰": 33000},
    "WH03": {"纸尿裤": 32000, "婴童洗护": 24000, "喂养用品": 21000, "棉品服饰": 18000},
    "WH04": {"纸尿裤": 104000, "婴童洗护": 84000, "喂养用品": 72000, "棉品服饰": 70000},
    "WH05": {"纸尿裤": 30000, "婴童洗护": 25000, "喂养用品": 28000, "棉品服饰": 22000},
    "WH06": {"纸尿裤": 110000, "婴童洗护": 92000, "喂养用品": 78000, "棉品服饰": 70000},
    "WH07": {"纸尿裤": 56000, "婴童洗护": 48000, "喂养用品": 44000, "棉品服饰": 62000},
    "WH08": {"纸尿裤": 70000, "婴童洗护": 55000, "喂养用品": 50000, "棉品服饰": 45000},
}
for wh in WAREHOUSES:
    assert sum(inventory_categories[wh["id"]].values()) == wh["inventory"]

relocation_paths = [
    dict(source="WH03", target="WH02", reason="纸尿裤/喂养用品及洗护效期敏感批次", units=61439,
         unit_cost=Decimal("21.50"), weekly_capacity=18000),
    dict(source="WH03", target="WH01", reason="洗护常规批次与棉品服饰", units=33561,
         unit_cost=Decimal("23.50"), weekly_capacity=22000),
    dict(source="WH05", target="WH04", reason="全品类库存并入华北核心仓", units=105000,
         unit_cost=Decimal("24.00"), weekly_capacity=30000),
    dict(source="WH07", target="WH06", reason="长尾低频喂养用品与棉品服饰", units=52000,
         unit_cost=Decimal("26.00"), weekly_capacity=16000),
]
for p in relocation_paths:
    p["cost_wan"] = D(p["units"]) * p["unit_cost"] / D(10000)
    p["weekly_units"] = q2(D(p["units"]) / RELOCATION_WEEKS)
    p["capacity_ok"] = p["weekly_units"] <= D(p["weekly_capacity"])
inventory_relocation_units = sum(p["units"] for p in relocation_paths)
inventory_relocation_cost_wan = q4(sum(p["cost_wan"] for p in relocation_paths))
inventory_payback_months = q6(inventory_relocation_cost_wan / monthly_net_saving_wan)
assert inventory_payback_months == Decimal("3.000000"), inventory_payback_months
assert sum(p["units"] for p in relocation_paths if p["source"] == "WH03") == WH_BY_ID["WH03"]["inventory"]
assert sum(p["units"] for p in relocation_paths if p["source"] == "WH05") == WH_BY_ID["WH05"]["inventory"]

noninventory_oneoff = [
    ("WH03", "租赁退出、系统切割与人员安置", Decimal("64.0000")),
    ("WH05", "租赁退出、系统切割与人员安置", Decimal("57.5000")),
    ("WH07", "高频前置仓改造与自动化复位", Decimal("78.0000")),
]
noninventory_oneoff_wan = q4(sum(x[2] for x in noninventory_oneoff))
program_oneoff_wan = q4(inventory_relocation_cost_wan + noninventory_oneoff_wan)
program_payback_months = q6(program_oneoff_wan / monthly_net_saving_wan)
monthly_saving_rate = q6(monthly_net_saving_wan / baseline_total_cost_wan)
assert q4(baseline_total_cost_wan - post_total_cost_wan - monthly_net_saving_wan) == Decimal("0.0000")

# ============================================================
# 四、附件01 现有8仓运营基线台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "仓库运营基线"
rows = []
for w in WAREHOUSES:
    rows.append([w["id"], w["name"], w["city"], w["region"], w["role"], w["capacity"], w["orders"],
                 w["inventory"], w["fixed_wan"], w["handling_yuan"], w["lease"], w["criticality"], w["evidence"]])
write_table(ws, 1,
            ["仓库编号", "仓库名称", "城市", "区域", "仓库角色", "月产能单量", "2026-04月订单量",
             "库存标准件", "月固定成本万元", "单订单处理成本元", "租赁形态", "服务关键性", "证据位置"],
            rows, fmts={6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: NUM4_FMT, 10: NUM2_FMT},
            widths=[11, 18, 10, 10, 14, 12, 14, 12, 14, 14, 14, 10, 24],
            title=f"{ENTITY} · 附件01 现有8仓运营基线台账（{BASELINE_MONTH}）",
            notes=["口径：月产能单量为常态化出库订单处理能力；月固定成本含租金、基础人力、设备折旧与系统分摊；库存标准件为2026-04月末账面可用库存。本附件只提供输入事实，不给出整合结论。"])
ws2 = wb.create_sheet("网络总量校验")
total_rows = [
    ["仓库数", len(WAREHOUSES), "个", "现有履约网络纳入诊断的仓库数量"],
    ["区域需求线路数", len(lanes), "条", "2026-04月稳定订单聚合线路"],
    ["候选路由记录数", len(route_matrix), "条", "34条线路×8个现有仓"],
    ["基线月订单量", total_orders, "单", "8仓WMS出库订单量合计"],
    ["基线库存量", total_inventory_units, "标准件", "8仓账面可用库存合计"],
]
write_table(ws2, 1, ["指标", "数值", "单位", "说明"], total_rows,
            fmts={2: INT_FMT}, widths=[22, 16, 12, 76], title=f"{ENTITY} · 附件01 网络总量校验")
ws3 = wb.create_sheet("数据冻结节点")
node_rows = [
    ["基线月", BASELINE_MONTH, "履约运营", "订单、库存、产能与成本基线"],
    ["证据冻结", date(2026, 5, 10), "供应链数据分析", "WMS/TMS/财务台账冻结"],
    ["方案评审", DECISION_DATE, "履约网络规划委员会", "存量整合方案评审节点"],
    ["切换窗口", CUTOVER_DATE, "仓储运营", "订单路由切换日"],
]
write_table(ws3, 1, ["节点", "日期或月份", "责任角色", "说明"], node_rows,
            widths=[18, 16, 22, 72], title=f"{ENTITY} · 附件01 数据冻结与方案节点")
wb.save(os.path.join(ATT, "附件01_现有8仓运营基线台账.xlsx"))
print("att01 done")

# ============================================================
# 五、附件02 区域订单需求与候选履约路由
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "区域订单需求"
rows = []
for lane in lanes:
    rows.append([lane["lane_id"], lane["region"], lane["current_wh"], WH_BY_ID[lane["current_wh"]]["name"],
                 lane["monthly_orders"], lane["promise_hours"], "平台+自营混合", "OMS-2026-04"])
write_table(ws, 1,
            ["线路编号", "需求区域", "当前仓库编号", "当前仓库", "月订单量", "承诺履约小时", "渠道结构", "证据位置"],
            rows, fmts={5: INT_FMT, 6: NUM2_FMT}, widths=[11, 18, 12, 18, 12, 14, 20, 18],
            title=f"{ENTITY} · 附件02 区域订单需求与当前履约归属（{len(lanes)}条线路）",
            notes=["口径：线路按都市圈/城市簇聚合，月订单量为2026-04稳定需求；承诺履约小时为订单截单到签收的消费者承诺。当前归属是历史路由事实，不代表优化建议。"])
ws2 = wb.create_sheet("候选路由矩阵")
route_rows = []
for r in route_matrix:
    lane = next(x for x in lanes if x["lane_id"] == r["lane_id"])
    route_rows.append([r["lane_id"], r["region"], r["warehouse_id"], r["warehouse_name"], r["road_km"],
                       r["transport_cost"], r["delivery_hours"], lane["promise_hours"],
                       "是" if r["within_promise"] else "否", "TMS-2026-04线路审计"])
write_table(ws2, 1,
            ["线路编号", "需求区域", "候选仓编号", "候选仓", "公路里程km", "运输成本元/单",
             "履约小时", "承诺履约小时", "是否满足承诺", "证据位置"],
            route_rows, fmts={5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT},
            widths=[11, 18, 11, 18, 12, 14, 12, 14, 12, 24],
            title=f"{ENTITY} · 附件02 候选履约路由矩阵（{len(route_matrix)}条）",
            notes=["口径：公路里程=直线距离×1.18道路系数；运输成本=5.80元+0.0065元/公里；履约小时包含仓内作业、干线、末端派送。矩阵只给候选事实，不指定最终承接仓。"])
ws3 = wb.create_sheet("路由口径")
term_rows = [
    ["公路里程", "需求区域质心至仓库的球面距离×1.18道路系数，保留1位小数"],
    ["运输成本", "5.80元/单基础费+0.0065元/公路公里，保留2位小数"],
    ["履约小时", "14小时仓内与末端基础时长+公路里程/30，保留1位小数；审计校正线路以校正时长为准"],
    ["承诺履约小时", "面向消费者的截单到签收承诺，核心24小时、常规36小时、远程48小时"],
]
write_table(ws3, 1, ["术语", "定义"], term_rows, widths=[18, 110], title=f"{ENTITY} · 附件02 路由口径")
wb.save(os.path.join(ATT, "附件02_区域订单需求与候选履约路由.xlsx"))
print("att02 done")

# ============================================================
# 六、附件03 仓间覆盖重叠与成本倒挂证据
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "覆盖重叠审计"
rows = []
for w in WAREHOUSES:
    overlap_orders = int(D(w["orders"]) * w["overlap"])
    rows.append([w["id"], w["name"], w["overlap"], overlap_orders, "地址圈/时效圈双源审计", "COV-2026-04"])
write_table(ws, 1,
            ["仓库编号", "仓库名称", "覆盖重叠率", "重叠订单量", "审计方法", "证据位置"], rows,
            fmts={3: PCT6_FMT, 4: INT_FMT}, widths=[11, 18, 14, 14, 34, 18],
            title=f"{ENTITY} · 附件03 仓间覆盖重叠审计",
            notes=["口径：覆盖重叠率=该仓当前订单中，至少一个其他现有仓也可在承诺时效内服务的订单占比；重叠订单量按2026-04订单量与审计比例折算为整数。该事实不直接等同于关停结论。"])
ws2 = wb.create_sheet("重点仓对重叠矩阵")
pair_rows = [
    ["WH01", "WH02", "华东核心重叠带", "高", "上海、苏南、苏州环太湖多仓同达"],
    ["WH01", "WH03", "华东核心重叠带", "中高", "上海、杭州都市圈北部部分同达"],
    ["WH02", "WH03", "华东卫星重叠带", "高", "苏南、杭州、浙中重叠明显"],
    ["WH04", "WH05", "华北核心重叠带", "高", "北京、天津、冀东高度重叠"],
    ["WH06", "WH07", "华南核心重叠带", "中高", "广州、深圳、珠江两岸部分重叠"],
    ["WH04", "WH08", "跨区域重叠", "低", "仅远程干线边界有少量重叠"],
]
write_table(ws2, 1, ["仓库A", "仓库B", "重叠类型", "重叠强度", "审计说明"], pair_rows,
            widths=[11, 11, 20, 12, 90], title=f"{ENTITY} · 附件03 重点仓对重叠矩阵")
ws3 = wb.create_sheet("成本审计证据")
cost_rows = [
    ["固定成本", "仓库租赁合同、折旧与基础人力排班", "财务固定资产与租赁台账", "2026-04月结"],
    ["仓内处理成本", "拣货、复核、打包、出库扫描标准工时×人工单价", "WMS动作日志+财务人工成本", "2026-04月结"],
    ["运输成本", "快递/快运线路结算价按公里回归校准", "TMS结算单+承运商价卡", "2026-04月结"],
    ["成本倒挂判定", "单订单全成本相对网络加权平均成本的倍数", "附件04规则", "评审口径"],
]
write_table(ws3, 1, ["成本项", "取数口径", "证据来源", "期间"], cost_rows,
            widths=[18, 68, 40, 16], title=f"{ENTITY} · 附件03 成本审计证据")
wb.save(os.path.join(ATT, "附件03_仓间覆盖重叠与成本倒挂证据.xlsx"))
print("att03 done")

# ============================================================
# 七、附件04 仓网整合判定规则与门槛矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "低效仓判定规则"
rule_rows = [
    ["UTIL-01", "利用率低效", "现状月订单量/月产能单量 ≤45%；等于45%为压线低效", "单一条件不足以免责关停，需与重叠和成本同时验证"],
    ["OVL-01", "覆盖冗余", "覆盖重叠率 ≥70%", "重叠率高说明订单可由其他现有仓承接，但仍需容量与时效验证"],
    ["COST-01", "成本倒挂", "单订单全成本/网络加权平均成本 ≥1.20", "全成本=月固定成本×10000/订单量+单订单仓内处理成本"],
    ["DEC-01", "关停判定", "利用率低效、覆盖冗余、成本倒挂三项同时成立", "关停后仍需验证承接容量、时效和搬迁经济性"],
    ["DEC-02", "转型判定", "成本倒挂但利用率高于45%，且服务关键性为高", "不一刀切关停；压缩存储功能、保留高频履约功能"],
    ["DEC-03", "保留判定", "未同时触发三项低效关停条件", "可作为保留仓或承接仓"],
]
write_table(ws, 1, ["规则编号", "规则主题", "判定口径", "适用说明"], rule_rows,
            widths=[11, 18, 74, 74], title=f"{ENTITY} · 附件04 低效仓判定规则",
            notes=["边界：本规则用于存量仓网减量整合；不用于新仓选址。新仓选址是增量覆盖与新增固定成本评估，决策对象相反。"])
ws2 = wb.create_sheet("重分配约束")
constraint_rows = [
    ["CAP-01", "承接仓稳态容量", "关停后承接仓订单量/月产能单量 ≤85%", "等于85%仍可通过但无峰值余量；超过85%必须拆分或拒绝"],
    ["TIME-01", "单线路时效恶化", "重分配后履约小时-原履约小时 ≤4.0小时", "等于4.0小时为压线可执行，必须纳入首两周监控"],
    ["TIME-02", "承诺合规", "重分配后履约小时不得高于承诺履约小时", "承诺违约一票否决"],
    ["BRIDGE-01", "订单守恒", "关停仓转出订单量=承接仓转入订单量", "桥接差必须为0"],
    ["ROLE-01", "不得新增仓", "本题只准在现有8仓内存量整合", "不得用新开候选仓解决容量不足"],
]
write_table(ws2, 1, ["规则编号", "约束主题", "判定口径", "适用说明"], constraint_rows,
            widths=[11, 20, 76, 72], title=f"{ENTITY} · 附件04 订单重分配约束")
ws3 = wb.create_sheet("搬迁经济性规则")
econ_rows = [
    ["INV-01", "搬迁单位成本", "拣选、复核、防护包装、干线运输、上架、效期复检、损耗准备的综合成本", "元/标准件"],
    ["INV-02", "库存搬迁盈亏平衡", "库存搬迁成本/月净节约 ≤3.0个月", "等于3.0个月为压线通过，必须设成本封顶和偏差复核"],
    ["PRG-01", "项目整体回收期", "含租赁退出、系统切割、改造的一次性成本/月净节约 ≤6.0个月", "超过6个月需重新评估关停节奏"],
    ["SAV-01", "月净节约", "固定成本节约+仓内处理成本节约-运输成本增加", "三项必须同向列示，金额勾稽差为0"],
]
write_table(ws3, 1, ["规则编号", "测算主题", "判定口径", "适用说明"], econ_rows,
            widths=[11, 22, 82, 64], title=f"{ENTITY} · 附件04 库存搬迁与节约测算规则")
ws4 = wb.create_sheet("过渡期风险门槛")
risk_rules = [
    ["RISK-CAP", "承接仓利用率", "≥82%黄色预警；>85%红色阻断", "黄色启动加班与库内波次优化；红色禁止继续切入"],
    ["RISK-TIME", "单线路时效恶化", "等于4.0小时压线黄色预警；大于4.0小时红色阻断", "压线线路首两周按小时监控"],
    ["RISK-INB", "入库能力", "周搬迁入库量不得超过承接仓周入库能力", "超限必须顺延或拆分"],
    ["RISK-INV", "库存差异", "搬迁复盘差异率>0.20%红色预警", "红色时暂停下一批搬迁"],
    ["RISK-SYS", "系统切换", "路由切换后30分钟无订单回传为红色", "立即回滚至原仓路由"],
]
write_table(ws4, 1, ["风险规则", "监测对象", "触发门槛", "处置原则"], risk_rules,
            widths=[14, 20, 72, 74], title=f"{ENTITY} · 附件04 过渡期风险门槛")
wb.save(os.path.join(ATT, "附件04_仓网整合判定规则与门槛矩阵.xlsx"))
print("att04 done")

# ============================================================
# 八、附件05 库存搬迁与过渡期资源约束台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "库存结构明细"
rows = []
for wid, cats in inventory_categories.items():
    for cat, qty in cats.items():
        rows.append([wid, WH_BY_ID[wid]["name"], cat, qty, "可用", "INV-2026-04"])
write_table(ws, 1,
            ["仓库编号", "仓库名称", "类目", "库存标准件", "库存状态", "证据位置"], rows,
            fmts={4: INT_FMT}, widths=[11, 18, 14, 14, 10, 18],
            title=f"{ENTITY} · 附件05 库存结构明细（{total_inventory_units}标准件）",
            notes=["口径：库存为2026-04月末账面可用标准件；类目小计必须逐仓等于附件01库存总量。本表不提供搬迁去向结论。"])
ws2 = wb.create_sheet("效期与长尾批次")
batch_rows = [
    ["HB03-A", "WH03", "婴童洗护", 8439, "效期敏感，优先短链路迁入最近承接仓", "2026-09-30前"],
    ["HB03-B", "WH03", "婴童洗护", 15561, "常规批次，可随服饰合并搬迁", "2027-03-31前"],
    ["LT07-F", "WH07", "喂养用品", 24000, "长尾低频，适合转入区域核心仓存储", "2027-06-30前"],
    ["LT07-C", "WH07", "棉品服饰", 28000, "长尾低频，适合转入区域核心仓存储", "2027-06-30前"],
]
write_table(ws2, 1, ["批次编号", "仓库编号", "类目", "库存标准件", "批次属性", "效期约束"], batch_rows,
            fmts={4: INT_FMT}, widths=[12, 11, 14, 14, 70, 20],
            title=f"{ENTITY} · 附件05 效期与长尾批次约束")
ws3 = wb.create_sheet("搬迁成本与入库能力")
path_rows = [
    ["WH03", "WH02", 21.50, 18000, "华东短驳，含防护包装与上架"],
    ["WH03", "WH01", 23.50, 22000, "华东短驳，含效期复检"],
    ["WH05", "WH04", 24.00, 30000, "华北短驳，含冬季防护与复检"],
    ["WH07", "WH06", 26.00, 16000, "华南短驳，长尾低频拆零复检成本较高"],
    ["WH05", "WH01", 34.00, 12000, "跨区备选，只作应急路径"],
    ["WH07", "WH08", 39.00, 10000, "跨区备选，只作应急路径"],
]
write_table(ws3, 1, ["来源仓", "候选目的仓", "综合搬迁成本元/标准件", "周入库能力标准件", "口径说明"], path_rows,
            fmts={3: NUM2_FMT, 4: INT_FMT}, widths=[11, 12, 20, 18, 78],
            title=f"{ENTITY} · 附件05 搬迁单位成本与入库能力",
            notes=["口径：综合搬迁成本含拣选、复核、防护包装、干线运输、上架、效期复检和损耗准备；周入库能力为搬迁窗口内可用于本项目的峰值能力。"])
ws4 = wb.create_sheet("财务参数与搬迁排产")
finance_rows = [
    ["FIN-WH07-POSTFIXED", "WH07", "高频前置仓转型后月固定成本", TRANSFORM_POST_FIXED_WAN, "万元/月", "压缩长尾存储面积并完成自动化复位后的租赁、人力、折旧与系统分摊复核值", "FIN-EST-2026Q2"],
    ["FIN-WH03-ONEOFF", "WH03", "租赁退出与系统切割一次性成本", noninventory_oneoff[0][2], "万元", "灵活租赁退出、WMS/TMS切割、资产处置与切换配合的一次性估算", "FIN-EST-2026Q2"],
    ["FIN-WH05-ONEOFF", "WH05", "租赁退出与系统切割一次性成本", noninventory_oneoff[1][2], "万元", "灵活租赁退出、WMS/TMS切割、资产处置与切换配合的一次性估算", "FIN-EST-2026Q2"],
    ["FIN-WH07-ONEOFF", "WH07", "高频前置仓改造与自动化复位一次性成本", noninventory_oneoff[2][2], "万元", "存储区压缩、拣选位重排、自动化设备复位和系统参数改造的一次性估算", "FIN-EST-2026Q2"],
    ["OPS-MIG-WEEKS", "全部搬迁路径", "搬迁排产等效周数", RELOCATION_WEEKS, "周", "2026-06-01至2026-06-30搬迁准备、第一批搬迁与路由灰度窗口内按4个等效周保守排产", "TRANS-PLAN-2026Q2"],
]
write_table(ws4, 1, ["参数编号", "仓库/范围", "参数名称", "数值", "单位", "口径说明", "证据位置"], finance_rows,
            fmts={4: NUM4_FMT}, widths=[20, 14, 34, 12, 10, 88, 18],
            title=f"{ENTITY} · 附件05 转型财务参数与搬迁排产",
            notes=["口径：本表提供转型后固定成本、一次性成本和搬迁排产输入参数；不提供月净节约、回收期或整合结论。"])
ws5 = wb.create_sheet("过渡期窗口")
window_rows = [
    ["搬迁准备", TRANSITION_START, date(2026, 6, 7), "完成库存锁定、批次复核和包材准备"],
    ["第一批搬迁", date(2026, 6, 8), date(2026, 6, 21), "先搬低效仓慢动销与效期敏感批次"],
    ["路由灰度", date(2026, 6, 22), date(2026, 6, 30), "按线路分批切换订单路由"],
    ["全量切换", CUTOVER_DATE, date(2026, 7, 7), "关停仓订单全量切至承接仓"],
    ["稳定观察", date(2026, 7, 8), TRANSITION_END, "时效、容量、库存差异和成本不少于四周观察"],
]
write_table(ws5, 1, ["阶段", "开始日期", "结束日期", "工作说明"], window_rows,
            fmts={2: DATE_FMT, 3: DATE_FMT}, widths=[18, 14, 14, 88],
            title=f"{ENTITY} · 附件05 过渡期窗口")
wb.save(os.path.join(ATT, "附件05_库存搬迁与过渡期资源约束台账.xlsx"))
print("att05 done")

# ============================================================
# 九、交付物：现有仓网整合优化报告（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "整合结论总览"
ws_diag = wb.create_sheet("仓库效率诊断")
ws_lane = wb.create_sheet("订单重分配明细")
ws_cap = wb.create_sheet("承接仓容量测算")
ws_inv = wb.create_sheet("库存搬迁盈亏平衡")
ws_case = wb.create_sheet("边界判例库")
ws_risk = wb.create_sheet("过渡期风险预案")
ws_report = wb.create_sheet("整合报告与行动清单")

W_FIRST = 4
W_END = W_FIRST + len(WAREHOUSES) - 1
LANE_FIRST = 4
LANE_END = LANE_FIRST + len(lanes) - 1

# ---- Sheet2 仓库效率诊断 ----
diag_header = ["仓库编号", "仓库名称", "城市", "月产能单量", "现状月订单量", "月固定成本万元",
               "处理成本元/单", "库存标准件", "覆盖重叠率", "服务关键性", "利用率", "固定成本元/单",
               "全成本元/单", "成本倒挂倍数", "诊断", "诊断依据", "建议动作"]
for c, h in enumerate(diag_header, 1):
    put(ws_diag, 3, c, h, bold=True, fill=HDR_FILL)
ws_diag.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 仓库效率诊断").font = TITLE_FONT
ws_diag.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(diag_header))
for r, w in enumerate(WAREHOUSES, W_FIRST):
    diag_formula = (f"=IF(AND(K{r}<=0.45,I{r}>=0.7,N{r}>=1.2),\"关停\","
                    f"IF(AND(N{r}>=1.2,K{r}>0.45),\"转型\",\"保留\"))")
    action_formula = (f"=IF(O{r}=\"关停\",\"关停退出\",IF(O{r}=\"转型\",\"转型为高频前置仓\","
                      f"IF(OR(A{r}=\"WH01\",A{r}=\"WH02\",A{r}=\"WH04\"),\"保留并承接\",\"保留\")))")
    vals = [
        w["id"], w["name"], w["city"], w["capacity"], w["orders"], w["fixed_wan"], w["handling_yuan"], w["inventory"],
        w["overlap"], w["criticality"],
        (f"=ROUND(E{r}/D{r},6)", w["utilization"]),
        (f"=ROUND(F{r}*10000/E{r},6)", w["fixed_cost_per_order"]),
        (f"=ROUND(F{r}*10000/E{r}+G{r},6)", w["full_cost_per_order"]),
        (f"=ROUND(M{r}/$M$13,6)", w["cost_ratio"]),
        (diag_formula, w["diagnosis"]), w["diagnosis_reason"], (action_formula, w["final_action"]),
    ]
    for c, val in enumerate(vals, 1):
        fmt = None
        if c in {4, 5, 8}:
            fmt = INT_FMT
        elif c in {6, 7, 12, 13, 14}:
            fmt = NUM6_FMT if c == 14 else NUM2_FMT
        elif c in {9, 11}:
            fmt = PCT6_FMT
        put(ws_diag, r, c, val, fmt=fmt)
# 网络平均成本必须放在第13行，供各仓成本倒挂倍数引用。
put(ws_diag, 13, 12, "网络加权平均全成本元/单", bold=True)
put(ws_diag, 13, 13,
    (f"=ROUND((SUM(F{W_FIRST}:F{W_END})*10000+SUMPRODUCT(G{W_FIRST}:G{W_END},E{W_FIRST}:E{W_END}))/SUM(E{W_FIRST}:E{W_END}),6)",
     network_avg_cost_yuan), fmt=NUM6_FMT, bold=True)
put(ws_diag, 15, 1, "诊断计数", bold=True)
put(ws_diag, 15, 2, (f"=COUNTIF(O{W_FIRST}:O{W_END},\"关停\")", diagnosis_counts["关停"]), fmt=INT_FMT)
put(ws_diag, 15, 3, (f"=COUNTIF(O{W_FIRST}:O{W_END},\"转型\")", diagnosis_counts["转型"]), fmt=INT_FMT)
put(ws_diag, 15, 4, (f"=COUNTIF(O{W_FIRST}:O{W_END},\"保留\")", diagnosis_counts["保留"]), fmt=INT_FMT)
put(ws_diag, 15, 5, (f"=IF(B15+C15+D15=8,\"闭合\",\"不闭合\")", "闭合"))
autowidth(ws_diag, [11, 18, 10, 12, 12, 14, 13, 12, 13, 10, 13, 14, 14, 14, 10, 92, 18])
wrap_all(ws_diag)

# ---- Sheet3 订单重分配明细 ----
lane_header = ["线路编号", "需求区域", "当前仓", "月订单量", "承诺小时", "现成本元/单", "现履约小时",
               "承接仓", "承接成本元/单", "承接履约小时", "成本差元/单", "时效差小时", "是否重分配",
               "是否时效恶化", "月运输成本差元", "恶化订单小时", "净订单小时", "承接后承诺",
               "现仓处理元/单", "承接处理元/单", "月处理节约元", "重分配说明"]
for c, h in enumerate(lane_header, 1):
    put(ws_lane, 3, c, h, bold=True, fill=HDR_FILL)
ws_lane.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 订单重分配明细").font = TITLE_FONT
ws_lane.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(lane_header))
for r, lane in enumerate(lanes, LANE_FIRST):
    note = "关停仓订单拆分承接" if lane["affected"] else "订单归属不变"
    if lane["lane_id"] in {"E11", "E13"}:
        note = "杭州仓关停后由苏州仓承接，单线路时效恶化压线"
    elif lane["lane_id"] == "E12":
        note = "杭州仓关停后由上海仓承接，避免苏州仓容量超限"
    elif lane["current_wh"] == "WH05" and lane["affected"]:
        note = "天津仓关停后并入北京仓"
    vals = [
        lane["lane_id"], lane["region"], lane["current_wh"], lane["monthly_orders"], lane["promise_hours"],
        lane["current_route"]["transport_cost"], lane["current_route"]["delivery_hours"], lane["post_wh"],
        lane["post_route"]["transport_cost"], lane["post_route"]["delivery_hours"],
        (f"=ROUND(I{r}-F{r},2)", lane["cost_delta_yuan"]),
        (f"=ROUND(J{r}-G{r},1)", lane["time_delta_hours"]),
        (f"=IF(C{r}=H{r},\"否\",\"是\")", "是" if lane["affected"] else "否"),
        (f"=IF(J{r}>G{r},\"是\",\"否\")", "是" if lane["degraded"] else "否"),
        (f"=ROUND(K{r}*D{r},2)", lane["monthly_cost_delta_yuan"]),
        (f"=IF(N{r}=\"是\",ROUND((J{r}-G{r})*D{r},6),0)", lane["positive_order_hours"]),
        (f"=ROUND((J{r}-G{r})*D{r},6)", lane["net_order_hours"]),
        (f"=IF(J{r}<=E{r},\"达标\",\"违约\")", "达标" if lane["post_promise_ok"] else "违约"),
        lane["current_handling_yuan"], lane["post_handling_yuan"],
        (f"=ROUND((S{r}-T{r})*D{r},2)", lane["handling_saving_yuan_month"]), note,
    ]
    for c, val in enumerate(vals, 1):
        fmt = None
        if c == 4:
            fmt = INT_FMT
        elif c in {5, 6, 7, 9, 10, 11, 12, 15, 16, 17, 19, 20, 21}:
            fmt = NUM2_FMT
        put(ws_lane, r, c, val, fmt=fmt)
lane_total_row = LANE_END + 2
put(ws_lane, lane_total_row, 1, "合计/复核", bold=True)
put(ws_lane, lane_total_row, 4, (f"=SUM(D{LANE_FIRST}:D{LANE_END})", total_orders), fmt=INT_FMT, bold=True)
put(ws_lane, lane_total_row, 15, (f"=SUM(O{LANE_FIRST}:O{LANE_END})", sum(l["monthly_cost_delta_yuan"] for l in lanes)), fmt=NUM2_FMT, bold=True)
put(ws_lane, lane_total_row, 16, (f"=SUM(P{LANE_FIRST}:P{LANE_END})", positive_order_hours), fmt=NUM2_FMT, bold=True)
put(ws_lane, lane_total_row, 17, (f"=SUM(Q{LANE_FIRST}:Q{LANE_END})", net_order_hours_delta), fmt=NUM2_FMT, bold=True)
put(ws_lane, lane_total_row, 21, (f"=SUM(U{LANE_FIRST}:U{LANE_END})", sum(l["handling_saving_yuan_month"] for l in lanes)), fmt=NUM2_FMT, bold=True)
autowidth(ws_lane, [11, 18, 10, 12, 11, 12, 12, 10, 13, 13, 12, 12, 11, 12, 15, 14, 14, 12, 13, 13, 14, 58])
wrap_all(ws_lane)

# ---- Sheet4 承接仓容量测算 ----
cap_header = ["仓库编号", "月产能单量", "基线订单量", "转出订单量", "转入订单量", "整合后订单量",
              "整合后利用率", "85%容量上限", "容量余量", "容量状态", "基线利用率", "容量桥说明"]
for c, h in enumerate(cap_header, 1):
    put(ws_cap, 3, c, h, bold=True, fill=HDR_FILL)
ws_cap.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 承接仓容量测算").font = TITLE_FONT
ws_cap.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cap_header))
for r, w in enumerate(WAREHOUSES, W_FIRST):
    note = "关停仓订单全部转出" if w["diagnosis"] == "关停" else ("承接转移订单" if w["inbound_transfer"] else "订单归属不变")
    vals = [
        w["id"], w["capacity"], w["orders"], w["outbound_transfer"], w["inbound_transfer"],
        (f"=C{r}-D{r}+E{r}", w["post_orders"] if w["diagnosis"] != "关停" else 0),
        (f"=IF(A{r}=\"WH03\",0,IF(A{r}=\"WH05\",0,ROUND(F{r}/B{r},6)))", w["post_utilization"]),
        (f"=ROUND(B{r}*0.85,0)", int(w["capacity_cap_85"])),
        (f"=IF(OR(A{r}=\"WH03\",A{r}=\"WH05\"),0,H{r}-F{r})", w["post_headroom_orders"]),
        (f"=IF(OR(A{r}=\"WH03\",A{r}=\"WH05\"),\"关停不适用\",IF(G{r}<=0.85,\"通过\",\"超限\"))", w["capacity_status"]),
        (f"=ROUND(C{r}/B{r},6)", w["utilization"]), note,
    ]
    for c, val in enumerate(vals, 1):
        fmt = INT_FMT if c in {2, 3, 4, 5, 6, 8, 9} else PCT6_FMT if c in {7, 11} else None
        put(ws_cap, r, c, val, fmt=fmt)
cap_total_row = 13
put(ws_cap, cap_total_row, 1, "合计/桥接复核", bold=True)
put(ws_cap, cap_total_row, 2, (f"=SUM(B{W_FIRST}:B{W_END})", sum(w["capacity"] for w in WAREHOUSES)), fmt=INT_FMT, bold=True)
put(ws_cap, cap_total_row, 3, (f"=SUM(C{W_FIRST}:C{W_END})", total_orders), fmt=INT_FMT, bold=True)
put(ws_cap, cap_total_row, 4, (f"=SUM(D{W_FIRST}:D{W_END})", affected_orders), fmt=INT_FMT, bold=True)
put(ws_cap, cap_total_row, 5, (f"=SUM(E{W_FIRST}:E{W_END})", affected_orders), fmt=INT_FMT, bold=True)
open_post_orders = sum(w["post_orders"] for w in WAREHOUSES if w["diagnosis"] != "关停")
put(ws_cap, cap_total_row, 6, (f"=SUMIF(J{W_FIRST}:J{W_END},\"<>关停不适用\",F{W_FIRST}:F{W_END})", open_post_orders), fmt=INT_FMT, bold=True)
put(ws_cap, cap_total_row, 7, (f"=IF(AND(D13=E13,C13=F13),\"闭合\",\"不闭合\")", "闭合"), bold=True)

scenario_header = ["情景", "承接仓", "月产能", "承接前订单", "转入订单", "情景订单", "情景利用率", "85%容量上限", "缺口订单", "判定"]
for c, h in enumerate(scenario_header, 1):
    put(ws_cap, 16, c, h, bold=True, fill=HDR_FILL)
scenarios = [
    ("反事实：WH03全部集中至WH02", "WH02", wh02["capacity"], wh02["orders"], wh03["orders"]),
    ("最终方案：WH02承接E11+E13", "WH02", wh02["capacity"], wh02["orders"], 21600),
    ("最终方案：WH01承接E12", "WH01", WH_BY_ID["WH01"]["capacity"], WH_BY_ID["WH01"]["orders"], 9000),
    ("最终方案：WH04承接WH05全部订单", "WH04", WH_BY_ID["WH04"]["capacity"], WH_BY_ID["WH04"]["orders"], 31500),
]
scenario_cache = []
for idx, (name, wid, cap, base_orders, inbound) in enumerate(scenarios, 17):
    scenario_orders = base_orders + inbound
    scenario_util = q6(D(scenario_orders) / D(cap))
    scenario_cap = D(cap) * MAX_POST_UTILIZATION
    scenario_short = max(0, int(D(scenario_orders) - scenario_cap))
    verdict = "容量不足，拒绝" if scenario_orders > scenario_cap else "容量通过"
    scenario_cache.append((scenario_orders, scenario_util, int(scenario_cap), scenario_short, verdict))
    vals = [name, wid, cap, base_orders, inbound,
            (f"=D{idx}+E{idx}", scenario_orders),
            (f"=ROUND(F{idx}/C{idx},6)", scenario_util),
            (f"=ROUND(C{idx}*0.85,0)", int(scenario_cap)),
            (f"=MAX(0,F{idx}-H{idx})", scenario_short),
            (f"=IF(F{idx}>H{idx},\"容量不足，拒绝\",\"容量通过\")", verdict)]
    for c, val in enumerate(vals, 1):
        fmt = INT_FMT if c in {3, 4, 5, 6, 8, 9} else PCT6_FMT if c == 7 else None
        put(ws_cap, idx, c, val, fmt=fmt)
autowidth(ws_cap, [30, 11, 12, 12, 12, 12, 13, 13, 12, 18, 13, 44])
wrap_all(ws_cap)

# ---- Sheet5 库存搬迁盈亏平衡 ----
inv_header = ["来源仓", "目的仓", "搬迁范围", "搬迁标准件", "单位成本元/件", "搬迁成本万元", f"周均搬迁件（{RELOCATION_WEEKS}周排产）", "周入库能力", "入库校验"]
for c, h in enumerate(inv_header, 1):
    put(ws_inv, 3, c, h, bold=True, fill=HDR_FILL)
ws_inv.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 库存搬迁盈亏平衡").font = TITLE_FONT
ws_inv.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(inv_header))
for r, p in enumerate(relocation_paths, 4):
    vals = [p["source"], p["target"], p["reason"], p["units"], p["unit_cost"],
            (f"=D{r}*E{r}/10000", p["cost_wan"]),
            (f"=ROUND(D{r}/4,2)", p["weekly_units"]), p["weekly_capacity"],
            (f"=IF(G{r}<=H{r},\"通过\",\"超限\")", "通过" if p["capacity_ok"] else "超限")]
    for c, val in enumerate(vals, 1):
        fmt = INT_FMT if c in {4, 8} else NUM2_FMT if c in {5, 7} else NUM6_FMT if c == 6 else None
        put(ws_inv, r, c, val, fmt=fmt)
inv_total_row = 8
put(ws_inv, inv_total_row, 1, "合计", bold=True)
put(ws_inv, inv_total_row, 4, ("=SUM(D4:D7)", inventory_relocation_units), fmt=INT_FMT, bold=True)
put(ws_inv, inv_total_row, 6, ("=ROUND(SUM(F4:F7),4)", inventory_relocation_cost_wan), fmt=NUM4_FMT, bold=True)

saving_header = ["行动", "固定成本节约万元/月", "处理成本节约万元/月", "运输成本增加万元/月", "月净节约万元/月"]
for c, h in enumerate(saving_header, 1):
    put(ws_inv, 11, c, h, bold=True, fill=HDR_FILL)
action_rows = [("WH03关停", "WH03"), ("WH05关停", "WH05"), ("WH07转型", "WH07")]
for r, (action, wid) in enumerate(action_rows, 12):
    vals = [action]
    if action == "WH07转型":
        vals += [("=B30", TRANSFORM_FIXED_SAVING_WAN), Decimal("0.0000"), Decimal("0.0000")]
    else:
        lane_cond_range = f"'订单重分配明细'!$C${LANE_FIRST}:$C${LANE_END}"
        handling_range = f"'订单重分配明细'!$U${LANE_FIRST}:$U${LANE_END}"
        transport_range = f"'订单重分配明细'!$O${LANE_FIRST}:$O${LANE_END}"
        vals += [
            (f"='仓库效率诊断'!F{W_FIRST + [w['id'] for w in WAREHOUSES].index(wid)}", action_savings[action]["fixed"]),
            (f"=ROUND(SUMIF({lane_cond_range},\"{wid}\",{handling_range})/10000,4)", action_savings[action]["handling"]),
            (f"=ROUND(SUMIF({lane_cond_range},\"{wid}\",{transport_range})/10000,4)", action_savings[action]["transport"]),
        ]
    vals.append((f"=ROUND(B{r}+C{r}-D{r},4)", action_savings[action]["net"]))
    for c, val in enumerate(vals, 1):
        put(ws_inv, r, c, val, fmt=NUM4_FMT if c in {2, 3, 4, 5} else None)
put(ws_inv, 15, 1, "合计", bold=True)
for c, cache in zip(range(2, 6), [fixed_saving_wan, handling_saving_wan, transport_increase_wan, monthly_net_saving_wan]):
    col = get_column_letter(c)
    put(ws_inv, 15, c, (f"=ROUND(SUM({col}12:{col}14),4)", cache), fmt=NUM4_FMT, bold=True)

payback_rows = [
    ("库存搬迁成本万元", ("=F8", inventory_relocation_cost_wan), "万元", "四条搬迁路径合计"),
    ("月净节约万元/月", ("=E15", monthly_net_saving_wan), "万元/月", "固定节约+处理节约-运输增加"),
    ("库存搬迁回收期", ("=ROUND(B19/B20,6)", inventory_payback_months), "月", "等于3.000000个月为压线通过"),
    ("非搬迁一次性成本", (f"=SUM(B25:B27)", noninventory_oneoff_wan), "万元", "租赁退出、系统切割与转型改造"),
    ("项目一次性成本", ("=ROUND(B19+B22,4)", program_oneoff_wan), "万元", "库存搬迁成本+非搬迁一次性成本"),
    ("项目整体回收期", ("=ROUND(B23/B20,6)", program_payback_months), "月", "应不超过6.000000个月"),
]
for r, row in enumerate(payback_rows, 19):
    for c, val in enumerate(row, 1):
        put(ws_inv, r, c, val, fmt=NUM4_FMT if c == 2 and r not in {21, 24} else NUM6_FMT if c == 2 else None)
# 非搬迁成本与WH07转型财务参数固定行，口径见附件05「财务参数与搬迁排产」。
put(ws_inv, 25, 1, "WH03租赁退出与系统切割")
put(ws_inv, 25, 2, noninventory_oneoff[0][2], fmt=NUM4_FMT)
put(ws_inv, 26, 1, "WH05租赁退出与系统切割")
put(ws_inv, 26, 2, noninventory_oneoff[1][2], fmt=NUM4_FMT)
put(ws_inv, 27, 1, "WH07前置仓改造与自动化复位")
put(ws_inv, 27, 2, noninventory_oneoff[2][2], fmt=NUM4_FMT)
put(ws_inv, 28, 1, "WH07转型前固定成本")
put(ws_inv, 28, 2, (f"='仓库效率诊断'!F{W_FIRST + 6}", q4(WH_BY_ID["WH07"]["fixed_wan"])), fmt=NUM4_FMT)
put(ws_inv, 29, 1, "WH07转型后固定成本（附件05参数）")
put(ws_inv, 29, 2, TRANSFORM_POST_FIXED_WAN, fmt=NUM4_FMT)
put(ws_inv, 30, 1, "WH07固定成本节约复核")
put(ws_inv, 30, 2, ("=ROUND(B28-B29,4)", TRANSFORM_FIXED_SAVING_WAN), fmt=NUM4_FMT)

bridge_start = 31
bridge_rows = [
    ("基线固定成本", (f"=ROUND(SUM('仓库效率诊断'!F{W_FIRST}:F{W_END}),4)", q4(network_fixed_wan))),
    ("基线处理成本", (f"=ROUND(SUMPRODUCT('订单重分配明细'!$S${LANE_FIRST}:$S${LANE_END},'订单重分配明细'!$D${LANE_FIRST}:$D${LANE_END})/10000,4)", q4(network_handling_wan))),
    ("基线运输成本", (f"=ROUND(SUMPRODUCT('订单重分配明细'!$F${LANE_FIRST}:$F${LANE_END},'订单重分配明细'!$D${LANE_FIRST}:$D${LANE_END})/10000,4)", q4(baseline_transport_wan))),
    ("基线总成本", ("=ROUND(SUM(B31:B33),4)", baseline_total_cost_wan)),
    ("整合后固定成本", (f"=ROUND(SUM('仓库效率诊断'!F{W_FIRST}:F{W_END})-'仓库效率诊断'!F{W_FIRST + 2}-'仓库效率诊断'!F{W_FIRST + 4}-B30,4)", q4(post_fixed_wan))),
    ("整合后处理成本", (f"=ROUND(SUMPRODUCT('订单重分配明细'!$T${LANE_FIRST}:$T${LANE_END},'订单重分配明细'!$D${LANE_FIRST}:$D${LANE_END})/10000,4)", q4(post_handling_wan))),
    ("整合后运输成本", (f"=ROUND(SUMPRODUCT('订单重分配明细'!$I${LANE_FIRST}:$I${LANE_END},'订单重分配明细'!$D${LANE_FIRST}:$D${LANE_END})/10000,4)", q4(post_transport_wan))),
    ("整合后总成本", ("=ROUND(SUM(B35:B37),4)", post_total_cost_wan)),
]
for i, (label, formula_value) in enumerate(bridge_rows):
    r = bridge_start + i
    put(ws_inv, r, 1, label)
    put(ws_inv, r, 2, formula_value, fmt=NUM4_FMT)
put(ws_inv, 40, 1, "成本节约复核")
put(ws_inv, 40, 2, ("=ROUND(B34-B38,4)", monthly_net_saving_wan), fmt=NUM4_FMT)
put(ws_inv, 41, 1, "金额勾稽差")
put(ws_inv, 41, 2, ("=ROUND(B34-B38-E15,4)", Decimal("0.0000")), fmt=NUM4_FMT)
autowidth(ws_inv, [28, 20, 52, 14, 16, 16, 14, 14, 12])
wrap_all(ws_inv)

# ---- Sheet6 边界判例库 ----
case_header = ["判例编号", "判例类型", "对象", "规则阈值", "实测值", "判定", "处置要点", "公式/证据位置"]
for c, h in enumerate(case_header, 1):
    put(ws_case, 3, c, h, bold=True, fill=HDR_FILL)
ws_case.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 边界判例库").font = TITLE_FONT
ws_case.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(case_header))
case_rows = [
    ["CASE-01", "利用率压线低效", "WH05天津武清仓", "利用率≤45%", (f"='仓库效率诊断'!K{W_FIRST + 4}", WH_BY_ID["WH05"]["utilization"]), "压线触发低效条件", "仍需重叠覆盖和成本倒挂同时成立才可关停", "仓库效率诊断K列"],
    ["CASE-02", "关停后时效恶化压线", "E11杭州都市圈/E13浙中金衢", "单线路恶化≤4.0小时", (f"=MAX('订单重分配明细'!L{LANE_FIRST}:L{LANE_END})", max_lane_time_degradation), "压线可执行", "首两周按小时监控，超过4.0小时立即回退线路", "订单重分配明细L列"],
    ["CASE-03", "重分配容量不足", "WH03全部集中至WH02反事实", "承接仓利用率≤85%", (f"='承接仓容量测算'!G17", concentration_utilization), "超过上限，拒绝", "拆分21600单至WH02、9000单至WH01，缺口5100单被消除", "承接仓容量测算17-20行"],
    ["CASE-04", "库存搬迁成本盈亏平衡压线", "全部搬迁路径", "库存搬迁回收期≤3.0个月", (f"='库存搬迁盈亏平衡'!B21", inventory_payback_months), "压线通过", "搬迁单位成本封顶；每周复核损耗与运输单价", "库存搬迁盈亏平衡B19:B21"],
    ["CASE-05", "成本倒挂但服务关键", "WH07深圳宝安仓", "成本倒挂倍数≥1.20", (f"='仓库效率诊断'!N{W_FIRST + 6}", WH_BY_ID["WH07"]["cost_ratio"]), "转型而非关停", "压缩长尾存储，保留高频前置履约，固定成本月节约28万元", "仓库效率诊断N/O/Q列"],
    ["CASE-06", "三项低效同时成立", "WH03杭州萧山仓/WH05天津武清仓", "低利用率+重叠≥70%+成本≥1.20倍", (f"=COUNTIF('仓库效率诊断'!O{W_FIRST}:O{W_END},\"关停\")", diagnosis_counts["关停"]), "满足关停判例", "关停后仍需通过容量、时效、搬迁经济性和风险预案四道闸", "仓库效率诊断O列"],
]
for r, row in enumerate(case_rows, 4):
    for c, val in enumerate(row, 1):
        fmt = PCT6_FMT if r == 4 and c == 5 else NUM6_FMT if c == 5 and r in {5, 7, 8} else NUM2_FMT if c == 5 and r == 6 else INT_FMT if c == 5 and r == 9 else None
        put(ws_case, r, c, val, fmt=fmt)
autowidth(ws_case, [12, 26, 30, 28, 16, 18, 76, 34])
wrap_all(ws_case)

# ---- Sheet7 过渡期风险预案 ----
risk_header = ["风险编号", "阶段", "风险", "触发指标", "门槛", "当前/预测值", "状态", "预案", "回滚动作", "责任角色"]
for c, h in enumerate(risk_header, 1):
    put(ws_risk, 3, c, h, bold=True, fill=HDR_FILL)
ws_risk.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 过渡期风险预案").font = TITLE_FONT
ws_risk.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(risk_header))
risk_rows = [
    ["R01", "全量切换", "承接仓容量击穿", "最高承接仓利用率", "≤85%，≥82%黄色", (f"=MAX('承接仓容量测算'!G{W_FIRST}:G{W_END})", max(w["post_utilization"] for w in WAREHOUSES if w["diagnosis"] != "关停")), (f"=IF(F4>0.85,\"红色\",IF(F4>=0.82,\"黄色\",\"绿色\"))", "绿色"), "WH04利用率81.666667%接近黄色线；锁定加班产能并限制非必要促销", "暂停新增切入，按线路回滚5%订单", "仓储运营经理"],
    ["R02", "路由灰度", "压线线路时效继续恶化", "E11/E13时效恶化", "等于4.0小时黄色；大于4.0小时红色", (f"=MAX('订单重分配明细'!L{LANE_FIRST}:L{LANE_END})", max_lane_time_degradation), (f"=IF(F5>4,\"红色\",IF(F5=4,\"黄色\",\"绿色\"))", "黄色"), "压线线路首两周小时级监控，优先保障截单前出库", "连续2小时超过4小时即回滚至原路由", "履约网络规划经理"],
    ["R03", "库存搬迁", "搬迁成本突破盈亏平衡", "库存搬迁回收期", "≤3.000000个月", (f"='库存搬迁盈亏平衡'!B21", inventory_payback_months), (f"=IF(F6>3,\"红色\",IF(F6=3,\"黄色\",\"绿色\"))", "黄色"), "单位成本、搬迁件数、损耗准备设三项封顶", "成本超2%即暂停下一批并复核路径", "物流成本分析师"],
    ["R04", "库存搬迁", "周入库能力不足", "周搬迁入库量/周入库能力", "≤100%", (f"=MAX('库存搬迁盈亏平衡'!G4/'库存搬迁盈亏平衡'!H4,'库存搬迁盈亏平衡'!G5/'库存搬迁盈亏平衡'!H5,'库存搬迁盈亏平衡'!G6/'库存搬迁盈亏平衡'!H6,'库存搬迁盈亏平衡'!G7/'库存搬迁盈亏平衡'!H7)", max(float(p["weekly_units"] / D(p["weekly_capacity"])) for p in relocation_paths)), (f"=IF(F7>1,\"红色\",IF(F7>=0.9,\"黄色\",\"绿色\"))", "绿色"), "按四等周排产，优先效期敏感批次", "超过100%时顺延低风险批次", "仓储运营经理"],
    ["R05", "系统切换", "订单路由无回传", "切换后30分钟订单回传", "0回传=红色", Decimal("0.000000"), (f"=IF(F8=0,\"预案待命\",\"绿色\")", "预案待命"), "切换前完成接口演练和影子单回放", "30分钟无回传立即切回原仓", "系统产品经理"],
    ["R06", "稳定观察", "库存差异与效期损耗", "搬迁复盘差异率", ">0.20%红色", Decimal("0.001500"), (f"=IF(F9>0.002,\"红色\",IF(F9>=0.0015,\"黄色\",\"绿色\"))", "黄色"), "搬迁批批复盘，效期敏感批次单独封箱", "红色时停止下一批并启动全盘", "库存控制专员"],
]
for r, row in enumerate(risk_rows, 4):
    for c, val in enumerate(row, 1):
        fmt = PCT6_FMT if c == 6 and r in {4, 7, 9} else NUM6_FMT if c == 6 and r in {5, 6, 8} else None
        put(ws_risk, r, c, val, fmt=fmt)
autowidth(ws_risk, [11, 14, 26, 24, 24, 16, 12, 70, 46, 18])
wrap_all(ws_risk)

# ---- Sheet1 整合结论总览 ----
summary_rows = [
    ("现有仓库总数", (f"=COUNTA('仓库效率诊断'!A{W_FIRST}:A{W_END})", TOTAL_WAREHOUSES), "个", "纳入诊断的现有仓数量；不新增仓"),
    ("关停仓", (f"=COUNTIF('仓库效率诊断'!O{W_FIRST}:O{W_END},\"关停\")", diagnosis_counts["关停"]), "个", "三项低效条件同时成立"),
    ("转型仓", (f"=COUNTIF('仓库效率诊断'!O{W_FIRST}:O{W_END},\"转型\")", diagnosis_counts["转型"]), "个", "成本倒挂但服务关键性高"),
    ("保留仓", (f"=COUNTIF('仓库效率诊断'!O{W_FIRST}:O{W_END},\"保留\")", diagnosis_counts["保留"]), "个", "含保留并承接仓"),
    ("仓网动作计数闭合", ("=IF(B4=B5+B6+B7,\"闭合\",\"不闭合\")", "闭合"), "校验", "8=关停+转型+保留"),
    ("基线月订单量", (f"=SUM('订单重分配明细'!D{LANE_FIRST}:D{LANE_END})", total_orders), "单", "34条区域需求线路合计"),
    ("重分配订单量", (f"=SUMIF('订单重分配明细'!M{LANE_FIRST}:M{LANE_END},\"是\",'订单重分配明细'!D{LANE_FIRST}:D{LANE_END})", affected_orders), "单", "关停仓转出并转入承接仓的订单量"),
    ("重分配订单占比", ("=ROUND(B10/B9,6)", pct6_ratio(affected_orders, total_orders)), "比例", "重分配订单量/基线月订单量"),
    ("订单桥接差", (f"='承接仓容量测算'!D13-'承接仓容量测算'!E13", 0), "单", "转出订单量-转入订单量，应为0"),
    ("承接仓容量状态", (f"=IF(COUNTIF('承接仓容量测算'!J{W_FIRST}:J{W_END},\"超限\")=0,\"全部通过\",\"存在超限\")", "全部通过"), "状态", "保留仓稳态容量均不超过85%"),
    ("最大单线路时效恶化", (f"=MAX('订单重分配明细'!L{LANE_FIRST}:L{LANE_END})", max_lane_time_degradation), "小时", "E11/E13恰为4.0小时压线"),
    ("受影响订单加权恶化", (f"=ROUND(SUM('订单重分配明细'!P{LANE_FIRST}:P{LANE_END})/B10,6)", weighted_positive_degradation), "小时", "只统计正向时效恶化，分母为重分配订单"),
    ("全网加权时效变化", (f"=ROUND(SUM('订单重分配明细'!Q{LANE_FIRST}:Q{LANE_END})/B9,6)", network_time_delta_hours), "小时", "正负变化净额/全网订单"),
    ("承诺履约违约线路", (f"=COUNTIF('订单重分配明细'!R{LANE_FIRST}:R{LANE_END},\"违约\")", promise_violation_count), "条", "重分配后仍满足承诺履约小时"),
    ("基线月总成本", ("='库存搬迁盈亏平衡'!B34", baseline_total_cost_wan), "万元/月", "固定+仓内处理+运输"),
    ("整合后月总成本", ("='库存搬迁盈亏平衡'!B38", post_total_cost_wan), "万元/月", "固定+仓内处理+运输"),
    ("月净节约", ("='库存搬迁盈亏平衡'!E15", monthly_net_saving_wan), "万元/月", "固定节约+处理节约-运输增加"),
    ("成本节约率", ("=ROUND(B20/B18,6)", monthly_saving_rate), "比例", "月净节约/基线月总成本"),
    ("库存搬迁成本", ("='库存搬迁盈亏平衡'!B19", inventory_relocation_cost_wan), "万元", "四条搬迁路径合计"),
    ("库存搬迁回收期", ("='库存搬迁盈亏平衡'!B21", inventory_payback_months), "月", "恰为3.000000个月压线"),
    ("项目一次性成本", ("='库存搬迁盈亏平衡'!B23", program_oneoff_wan), "万元", "库存搬迁+租赁退出/系统切割/转型改造"),
    ("项目整体回收期", ("='库存搬迁盈亏平衡'!B24", program_payback_months), "月", "应不超过6.000000个月"),
    ("金额勾稽差", ("='库存搬迁盈亏平衡'!B41", Decimal("0.0000")), "万元", "基线总成本-整合后总成本-月净节约，应为0"),
    ("容量不足反事实缺口", (f"='承接仓容量测算'!I17", concentration_shortfall), "单", "WH03全部集中至WH02会超出85%容量上限的订单量"),
    ("COUNTIFS计数复核差", (f"=B4-COUNTIFS('仓库效率诊断'!O{W_FIRST}:O{W_END},\"关停\",'仓库效率诊断'!A{W_FIRST}:A{W_END},\"<>\")-COUNTIFS('仓库效率诊断'!O{W_FIRST}:O{W_END},\"转型\",'仓库效率诊断'!A{W_FIRST}:A{W_END},\"<>\")-COUNTIFS('仓库效率诊断'!O{W_FIRST}:O{W_END},\"保留\",'仓库效率诊断'!A{W_FIRST}:A{W_END},\"<>\")", 0), "个", "COUNTIFS逐项复核，应为0"),
]
for c, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws_sum, 3, c, h, bold=True, fill=HDR_FILL)
ws_sum.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 现有仓网整合优化结论总览").font = TITLE_FONT
ws_sum.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for r, row in enumerate(summary_rows, 4):
    for c, val in enumerate(row, 1):
        fmt = None
        if c == 2 and isinstance(val, tuple):
            if r in {11, 15, 16, 17, 18, 20, 22, 23, 25}:
                fmt = NUM4_FMT
            elif r in {12, 13, 14, 21, 24}:
                fmt = NUM6_FMT
            elif r in {10, 19}:
                fmt = PCT6_FMT
            elif isinstance(val[1], int):
                fmt = INT_FMT
        put(ws_sum, r, c, val, fmt=fmt)
autowidth(ws_sum, [28, 18, 14, 96])
wrap_all(ws_sum)

# ---- Sheet8 整合报告与行动清单 ----
report_rows = [
    ["总体结论", f"现有8仓中关停WH03杭州萧山仓、WH05天津武清仓，转型WH07深圳宝安仓，保留5仓；动作计数2+1+5=8闭合。本方案只做存量整合减量重分配，不新增任何候选仓。", "整合结论总览"],
    ["低效证据", f"WH03利用率{pct6_percent(WH_BY_ID['WH03']['orders'], WH_BY_ID['WH03']['capacity'])}、重叠率{pct6_percent(WH_BY_ID['WH03']['overlap'], 1)}、成本倒挂{WH_BY_ID['WH03']['cost_ratio']:.6f}倍；WH05利用率{pct6_percent(WH_BY_ID['WH05']['orders'], WH_BY_ID['WH05']['capacity'])}压线、重叠率{pct6_percent(WH_BY_ID['WH05']['overlap'], 1)}、成本倒挂{WH_BY_ID['WH05']['cost_ratio']:.6f}倍。", "仓库效率诊断"],
    ["订单重分配", f"重分配{affected_orders}单，占全网{pct6_percent(affected_orders, total_orders)}；WH03的30600单拆分为WH02承接21600单、WH01承接9000单，WH05的31500单全部由WH04承接；订单桥接差0。", "订单重分配明细/承接仓容量测算"],
    ["容量结论", f"WH03全部集中至WH02的反事实利用率为{pct6_percent(concentration_post_orders, wh02['capacity'])}，缺口{concentration_shortfall}单，因此拒绝单一承接；最终WH01/WH02/WH04整合后利用率分别为{pct6_percent(WH_BY_ID['WH01']['post_orders'], WH_BY_ID['WH01']['capacity'])}/{pct6_percent(WH_BY_ID['WH02']['post_orders'], WH_BY_ID['WH02']['capacity'])}/{pct6_percent(WH_BY_ID['WH04']['post_orders'], WH_BY_ID['WH04']['capacity'])}，均低于85%。", "承接仓容量测算"],
    ["时效结论", f"最大单线路时效恶化{max_lane_time_degradation}小时，E11杭州都市圈和E13浙中金衢恰压线；受影响订单正向加权恶化{weighted_positive_degradation:.6f}小时，全网净增加{network_time_delta_hours:.6f}小时，承诺违约线路0条。", "订单重分配明细/边界判例库"],
    ["财务结论", f"基线月总成本{fmt4(baseline_total_cost_wan)}万元，整合后{fmt4(post_total_cost_wan)}万元，月净节约{fmt4(monthly_net_saving_wan)}万元，节约率{pct6_percent(monthly_net_saving_wan, baseline_total_cost_wan)}；金额勾稽差0.0000。", "库存搬迁盈亏平衡"],
    ["搬迁盈亏", f"库存搬迁{inventory_relocation_units}标准件，搬迁成本{fmt4(inventory_relocation_cost_wan)}万元，库存搬迁回收期{inventory_payback_months:.6f}个月，恰为3.000000个月压线；项目一次性成本{fmt4(program_oneoff_wan)}万元，整体回收期{program_payback_months:.6f}个月。", "库存搬迁盈亏平衡"],
    ["转型方案", f"WH07不一刀切关停：成本倒挂{WH_BY_ID['WH07']['cost_ratio']:.6f}倍但利用率{pct6_percent(WH_BY_ID['WH07']['orders'], WH_BY_ID['WH07']['capacity'])}且服务关键性高，转型为高频前置仓，长尾低频52000标准件迁至WH06，固定成本月节约{fmt4(TRANSFORM_FIXED_SAVING_WAN)}万元。", "仓库效率诊断/库存搬迁盈亏平衡"],
    ["过渡期风险", "容量、时效、入库能力、搬迁成本、系统回传、库存差异六类风险均设量化触发器；E11/E13时效压线、库存搬迁回收期压线和库存差异率黄色项进入首两周专项监控。", "过渡期风险预案"],
    ["执行节奏", f"{TRANSITION_START.isoformat()}启动搬迁准备，{CUTOVER_DATE.isoformat()}全量切换，{TRANSITION_END.isoformat()}完成稳定观察；任一触红色门槛即按线路回滚。", "过渡期风险预案"],
]
write_table(ws_report, 1, ["主题", "结论与行动", "依据位置"], report_rows,
            widths=[18, 130, 38], title=f"{ENTITY} · {BATCH} 整合报告与行动清单",
            notes=[f"出具主体：{LEGAL_ENTITY}履约网络规划组；基线月{BASELINE_MONTH}，评审日{DECISION_DATE.isoformat()}。本题边界为存量仓网整合，不包含新开仓选址。"])

deliverable_name = f"{ENTITY}_{BATCH}优化报告.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
expected_cache = save_with_cache(wb, deliverable_path)
formula_errors = verify_formula_cache(deliverable_path, expected_cache)
assert not formula_errors, formula_errors[:8]

# 所有带 <f> 的公式格都必须有缓存值。
ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
cached_formula_nodes = 0
with zipfile.ZipFile(deliverable_path) as zf:
    for fn in zf.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root = ET.fromstring(zf.read(fn))
            for c_el in root.iter(f"{{{ns}}}c"):
                if c_el.find(f"{{{ns}}}f") is not None:
                    assert c_el.find(f"{{{ns}}}v") is not None, (fn, c_el.attrib)
                    cached_formula_nodes += 1
assert cached_formula_nodes == len(expected_cache), (cached_formula_nodes, len(expected_cache))
print(f"deliverable done: formulas={len(expected_cache)} cache_errors={len(formula_errors)}")


def validate_deliverable_semantics(path):
    """独立回读交付物缓存，复算诊断、容量、订单、财务和盈亏平衡。"""
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    wbf = openpyxl.load_workbook(path, data_only=False, read_only=True)
    wsd = wbv["仓库效率诊断"]
    wsl = wbv["订单重分配明细"]
    wsc = wbv["承接仓容量测算"]
    wsi = wbv["库存搬迁盈亏平衡"]
    wss = wbv["整合结论总览"]
    wh_rows = {wsd.cell(r, 1).value: r for r in range(W_FIRST, W_END + 1)}
    for w in WAREHOUSES:
        r = wh_rows[w["id"]]
        if abs(float(wsd.cell(r, 11).value) - float(w["utilization"])) > 1e-7:
            errors.append(f"{w['id']} 利用率缓存错误")
        if abs(float(wsd.cell(r, 14).value) - float(w["cost_ratio"])) > 1e-7:
            errors.append(f"{w['id']} 成本倒挂倍数缓存错误")
        if wsd.cell(r, 15).value != w["diagnosis"]:
            errors.append(f"{w['id']} 诊断缓存错误")
        if wsd.cell(r, 17).value != w["final_action"]:
            errors.append(f"{w['id']} 建议动作缓存错误")
    lane_by_id = {l["lane_id"]: l for l in lanes}
    for r in range(LANE_FIRST, LANE_END + 1):
        lid = wsl.cell(r, 1).value
        lane = lane_by_id[lid]
        if q2(D(wsl.cell(r, 11).value)) != q2(lane["cost_delta_yuan"]):
            errors.append(f"{lid} 成本差错误")
        if q2(D(wsl.cell(r, 12).value)) != q2(lane["time_delta_hours"]):
            errors.append(f"{lid} 时效差错误")
        if wsl.cell(r, 13).value != ("是" if lane["affected"] else "否"):
            errors.append(f"{lid} 重分配标记错误")
        if wsl.cell(r, 18).value != ("达标" if lane["post_promise_ok"] else "违约"):
            errors.append(f"{lid} 承诺校验错误")
    for w in WAREHOUSES:
        r = W_FIRST + [x["id"] for x in WAREHOUSES].index(w["id"])
        if int(wsc.cell(r, 6).value) != (w["post_orders"] if w["diagnosis"] != "关停" else 0):
            errors.append(f"{w['id']} 整合后订单量错误")
        if wsc.cell(r, 10).value != w["capacity_status"]:
            errors.append(f"{w['id']} 容量状态错误")
    if q4(D(wsi["F8"].value)) != inventory_relocation_cost_wan:
        errors.append("库存搬迁成本总表错误")
    if q4(D(wsi["E15"].value)) != monthly_net_saving_wan:
        errors.append("月净节约合计错误")
    if q4(D(wsi["B14"].value)) != TRANSFORM_FIXED_SAVING_WAN:
        errors.append("WH07转型固定成本节约错误")
    if q4(D(wsi["B30"].value)) != TRANSFORM_FIXED_SAVING_WAN:
        errors.append("WH07固定成本节约复核错误")
    if q4(D(wsi["B35"].value)) != q4(post_fixed_wan):
        errors.append("整合后固定成本错误")
    if q6(D(wsi["B21"].value)) != inventory_payback_months:
        errors.append("库存搬迁回收期错误")
    if q4(D(wsi["B41"].value)) != Decimal("0.0000"):
        errors.append("金额勾稽差不为0")
    expected_summary = {"B4": TOTAL_WAREHOUSES, "B5": diagnosis_counts["关停"], "B6": diagnosis_counts["转型"],
                        "B7": diagnosis_counts["保留"], "B9": total_orders, "B10": affected_orders, "B12": 0,
                        "B17": promise_violation_count, "B26": 0, "B27": concentration_shortfall, "B28": 0}
    for coord, exp in expected_summary.items():
        val = wss[coord].value
        if isinstance(exp, int) and int(val) != exp:
            errors.append(f"总览{coord}计数复算错误: {val!r} != {exp!r}")
    expected_key_formulas = {
        ("整合结论总览", "B26"): "='库存搬迁盈亏平衡'!B41",
        ("库存搬迁盈亏平衡", "B41"): "=ROUND(B34-B38-E15,4)",
        ("库存搬迁盈亏平衡", "B21"): "=ROUND(B19/B20,6)",
        ("库存搬迁盈亏平衡", "B14"): "=B30",
        ("库存搬迁盈亏平衡", "B30"): "=ROUND(B28-B29,4)",
        ("库存搬迁盈亏平衡", "B35"): "=ROUND(SUM('仓库效率诊断'!F4:F11)-'仓库效率诊断'!F6-'仓库效率诊断'!F8-B30,4)",
        ("承接仓容量测算", "G17"): "=ROUND(F17/C17,6)",
    }
    for (sheet, coord), formula in expected_key_formulas.items():
        if wbf[sheet][coord].value != formula:
            errors.append(f"{sheet}!{coord} 关键公式漂移: {wbf[sheet][coord].value!r}")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 十、附件公式误存扫描、核心统计、spec/TASK/docs
# ============================================================
attachment_paths = sorted(os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx"))
assert len(attachment_paths) == 5
for p in attachment_paths:
    wb_check = openpyxl.load_workbook(p, data_only=False, read_only=True)
    accidental = []
    for wsx in wb_check.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    accidental.append(f"{wsx.title}!{cell.coordinate}")
    assert not accidental, f"{p} 存在意外公式单元格: {accidental[:5]}"

TODAY = date.today().isoformat()

prompt = f"""你是{ENTITY}履约网络规划组的资深履约网络规划经理。公司现有8仓网络在2026-04基线月出现部分仓利用率低、覆盖重叠和成本倒挂，需要仅依据附件01-05完成存量仓网整合优化，并出具完整Excel报告。请不使用外部资料，不新增候选仓。本题是现有仓网减量整合与订单重分配，不是新开仓增量选址。

必须完成的工作：
1. 建立8仓运营基线索引，核对月产能、现状订单量、库存、固定成本、仓内处理成本、租赁形态、服务关键性和证据位置；核对34条区域需求线路与272条候选路由记录。
2. 按附件04规则实算利用率、覆盖重叠率和成本倒挂倍数，识别低效仓；只有利用率≤45%、覆盖重叠率≥70%、成本倒挂倍数≥1.20三项同时成立才可建议关停，成本倒挂但服务关键性高的仓评估转型。
3. 制定关停并转方案：明确关停仓、转型仓、保留仓和承接仓；本题不得用新开仓解决容量问题。
4. 做订单重分配影响测算：逐条线路比较现有仓与承接仓的运输成本、履约小时、承诺履约达标、仓内处理成本；转出订单量必须等于转入订单量，承接仓稳态利用率不得超过85%。
5. 输出边界判例：关停后单线路时效恶化恰为4.0小时压线、WH03全部集中至WH02导致容量不足、库存搬迁成本与月净节约恰为3.000000个月盈亏平衡压线，以及WH05利用率45%压线低效、WH07成本倒挂但转型而非关停。
6. 做库存搬迁与过渡期测算：按附件05批次、单位成本、周入库能力、转型财务参数、一次性成本参数和窗口约束计算搬迁成本、入库校验、一次性成本、项目回收期；制定容量、时效、入库、成本、系统、库存差异风险预案和回滚动作。
7. 输出一份Excel整合优化报告，至少包含整合结论总览、仓库效率诊断、订单重分配明细、承接仓容量测算、库存搬迁盈亏平衡、边界判例库、过渡期风险预案、整合报告与行动清单。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；8仓动作计数闭合，34条线路订单量合计等于8仓基线订单量，转出订单量=转入订单量；金额用Decimal与ROUND_HALF_UP按万元4位小数实算，基线总成本-整合后总成本-月净节约=0.0000；比例保留6位小数。交付物中关键汇总、诊断、线路差异、容量、搬迁回收期和金额勾稽使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    "读取附件01仓库运营基线、总量校验和数据冻结节点，建立8仓索引，并核对34条线路订单量逐仓闭合。",
    "读取附件02区域订单需求和候选路由矩阵，锁定每条线路当前仓、月订单量、承诺履约小时、候选运输成本和候选履约小时。",
    "读取附件03覆盖重叠审计与成本证据，并按附件04规则计算利用率、固定成本/单、全成本/单和成本倒挂倍数。",
    "按三项低效条件识别关停仓，按成本倒挂与服务关键性识别转型仓，形成关停、转型、保留并承接动作。",
    "在不新增仓的约束下制定订单重分配方案，逐线路计算成本差、时效差、承诺达标和仓内处理节约，并验证订单桥接差为0。",
    "测算承接仓稳态利用率、85%容量上限、容量余量和WH03集中承接反事实缺口，识别容量不足判例并采用拆分承接。",
    "按附件05批次、单位成本、入库能力、转型财务参数与一次性成本参数计算库存搬迁成本、周入库校验、月净节约、搬迁回收期、项目一次性成本和整体回收期。",
    "建立时效压线、容量不足、盈亏平衡压线等边界判例库，制定过渡期风险触发器、预案和回滚动作，并完成公式缓存与金额勾稽校验。",
]

golden = f"""《{ENTITY}_{BATCH}优化报告》目标结论

一、总体结论
现有8仓网络的动作方案为：关停{diagnosis_counts['关停']}仓、转型{diagnosis_counts['转型']}仓、保留{diagnosis_counts['保留']}仓，合计8仓闭合。关停WH03杭州萧山仓、WH05天津武清仓；WH07深圳宝安仓转型为高频前置仓；WH01上海青浦中心仓、WH02苏州昆山仓、WH04北京通州仓保留并承接，WH06广州黄埔仓、WH08成都双流仓保留。本方案只做存量整合减量重分配，不新增任何候选仓。

二、低效仓诊断
网络加权平均全成本为{network_avg_cost_yuan:.6f}元/单。WH03利用率{pct6_percent(WH_BY_ID['WH03']['orders'], WH_BY_ID['WH03']['capacity'])}、覆盖重叠率{pct6_percent(WH_BY_ID['WH03']['overlap'], 1)}、成本倒挂{WH_BY_ID['WH03']['cost_ratio']:.6f}倍；WH05利用率{pct6_percent(WH_BY_ID['WH05']['orders'], WH_BY_ID['WH05']['capacity'])}恰为45%压线、覆盖重叠率{pct6_percent(WH_BY_ID['WH05']['overlap'], 1)}、成本倒挂{WH_BY_ID['WH05']['cost_ratio']:.6f}倍，两仓均同时触发三项低效关停条件。WH07利用率{pct6_percent(WH_BY_ID['WH07']['orders'], WH_BY_ID['WH07']['capacity'])}、覆盖重叠率{pct6_percent(WH_BY_ID['WH07']['overlap'], 1)}，但成本倒挂{WH_BY_ID['WH07']['cost_ratio']:.6f}倍且服务关键性高，因此转型而非关停。

三、订单重分配与容量
重分配订单量{affected_orders}单，占全网基线{total_orders}单的{pct6_percent(affected_orders, total_orders)}。WH03的30600单拆分为WH02承接21600单、WH01承接9000单；WH05的31500单全部由WH04承接；转出订单量=转入订单量={affected_orders}单，桥接差0单。若WH03全部集中至WH02，WH02订单量将达{concentration_post_orders}单、利用率{pct6_percent(concentration_post_orders, wh02['capacity'])}，超过85%容量上限，缺口{concentration_shortfall}单，因此该集中方案必须拒绝。最终WH01/WH02/WH04整合后利用率分别为{pct6_percent(WH_BY_ID['WH01']['post_orders'], WH_BY_ID['WH01']['capacity'])}/{pct6_percent(WH_BY_ID['WH02']['post_orders'], WH_BY_ID['WH02']['capacity'])}/{pct6_percent(WH_BY_ID['WH04']['post_orders'], WH_BY_ID['WH04']['capacity'])}，全部通过85%容量约束。

四、时效影响
最大单线路时效恶化为{max_lane_time_degradation:.6f}小时，E11杭州都市圈与E13浙中金衢均为恰压线判例；受影响订单正向加权恶化{weighted_positive_degradation:.6f}小时，全网订单净加权增加{network_time_delta_hours:.6f}小时。重分配后承诺履约违约线路为{promise_violation_count}条。压线线路首两周按小时监控，超过4.0小时即按线路回滚。

五、库存搬迁与盈亏平衡
库存搬迁合计{inventory_relocation_units}标准件：WH03→WH02为61439件、WH03→WH01为33561件、WH05→WH04为105000件、WH07→WH06为52000件。库存搬迁成本{fmt4(inventory_relocation_cost_wan)}万元，月净节约{fmt4(monthly_net_saving_wan)}万元，库存搬迁回收期{inventory_payback_months:.6f}个月，恰为3.000000个月盈亏平衡压线。非搬迁一次性成本{fmt4(noninventory_oneoff_wan)}万元，项目一次性成本{fmt4(program_oneoff_wan)}万元，项目整体回收期{program_payback_months:.6f}个月。

六、财务影响
基线月总成本{fmt4(baseline_total_cost_wan)}万元，其中固定成本{fmt4(network_fixed_wan)}万元、仓内处理成本{fmt4(network_handling_wan)}万元、运输成本{fmt4(baseline_transport_wan)}万元。整合后月总成本{fmt4(post_total_cost_wan)}万元。固定成本节约{fmt4(fixed_saving_wan)}万元/月，仓内处理成本节约{fmt4(handling_saving_wan)}万元/月，运输成本增加{fmt4(transport_increase_wan)}万元/月，月净节约{fmt4(monthly_net_saving_wan)}万元/月，节约率{pct6_percent(monthly_net_saving_wan, baseline_total_cost_wan)}。基线总成本-整合后总成本-月净节约=0.0000万元，金额勾稽差为0。

七、过渡期风险预案
过渡期设置容量、时效、入库能力、搬迁成本、系统回传、库存差异六类量化触发器。最高承接仓利用率为{highest_post_utilization_percent}，未触发红色；E11/E13时效恶化恰压线为黄色；库存搬迁回收期恰压线为黄色；库存差异率按0.15%黄色预警管理。{TRANSITION_START.isoformat()}启动搬迁准备，{CUTOVER_DATE.isoformat()}全量切换，{TRANSITION_END.isoformat()}完成稳定观察。

八、交付物说明
交付物为《{deliverable_name}》，包含整合结论总览、仓库效率诊断、订单重分配明细、承接仓容量测算、库存搬迁盈亏平衡、边界判例库、过渡期风险预案、整合报告与行动清单8张工作表。关键汇总、效率诊断、逐线路差异、容量桥、搬迁盈亏平衡、风险触发和金额勾稽使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["基线范围与8仓索引完整性",
     f"正确识别本题是现有8仓存量整合，建立8个仓库、{len(lanes)}条区域需求线路、{len(route_matrix)}条候选路由、{total_orders}单基线月订单量和{total_inventory_units}标准件库存的完整索引；逐仓订单量与线路合计闭合，无遗漏、无重复、无新增仓。",
     "存量网络整合的第一控制点是对象边界和订单守恒；如果仓库、线路或订单池错误，后续诊断、重分配与节约测算全部失真。",
     "附件01「仓库运营基线」「网络总量校验」、附件02「区域订单需求」；交付物「仓库效率诊断」「订单重分配明细」。",
     f"仓库总数8；线路总数{len(lanes)}；候选路由{len(route_matrix)}；基线订单{total_orders}单；库存{total_inventory_units}标准件；订单闭合差0。",
     "仓库角色与租赁形态可以不同，但必须都是现有仓；不得把新开仓候选城市或外部3PL仓作为本题解法。",
     "把本题误做成新开仓选址、漏掉仓库或线路、只看仓库不看订单线路、候选路由条数不等于34×8。"],
    ["利用率、覆盖重叠与成本倒挂诊断",
     f"逐仓实算利用率、固定成本/单、全成本/单和成本倒挂倍数：WH03利用率{pct6_percent(WH_BY_ID['WH03']['orders'], WH_BY_ID['WH03']['capacity'])}、重叠率{pct6_percent(WH_BY_ID['WH03']['overlap'], 1)}、成本{WH_BY_ID['WH03']['cost_ratio']:.6f}倍；WH05利用率{pct6_percent(WH_BY_ID['WH05']['orders'], WH_BY_ID['WH05']['capacity'])}、重叠率{pct6_percent(WH_BY_ID['WH05']['overlap'], 1)}、成本{WH_BY_ID['WH05']['cost_ratio']:.6f}倍；WH07成本{WH_BY_ID['WH07']['cost_ratio']:.6f}倍但利用率{pct6_percent(WH_BY_ID['WH07']['orders'], WH_BY_ID['WH07']['capacity'])}。",
     "低效仓判定必须同时看资产利用、网络重叠和单位经济；仅利用率低或仅成本高都不足以证明应关停。",
     "附件01「仓库运营基线」、附件03「覆盖重叠审计」「成本审计证据」、附件04「低效仓判定规则」；交付物「仓库效率诊断」。",
     f"网络加权平均全成本{network_avg_cost_yuan:.6f}元/单；成本倒挂阈值1.20倍；比例保留6位小数。",
     "WH05利用率等于45%属于压线触发低效条件；WH07成本倒挂但服务关键性高，应按转型判例而非直接关停。",
     "只用固定成本不除以订单量、忽略仓内处理成本、把网络平均成本写成单仓成本、把45%压线误判为安全。"],
    ["关停并转决策与存量减量边界",
     f"严格按规则输出关停{diagnosis_counts['关停']}仓、转型{diagnosis_counts['转型']}仓、保留{diagnosis_counts['保留']}仓：关停WH03/WH05，转型WH07，保留WH01/WH02/WH04/WH06/WH08，其中WH01/WH02/WH04为承接仓；动作计数2+1+5=8闭合。",
     "关停并转是存量网络减量重分配，不是新增节点；决策必须区分关停、转型、保留和承接角色，不能一刀切。",
     "附件04「低效仓判定规则」；交付物「仓库效率诊断」「整合结论总览」「整合报告与行动清单」。",
     "动作计数闭合差0；不得出现新增候选仓；WH03/WH05为关停，WH07为转型，5仓保留。",
     "若某项低效条件不成立，可保留观察或转型；只有当三项低效同时成立且承接容量、时效、经济性均通过时才执行关停。",
     "把成本倒挂的WH07直接关停、把WH02误判为低效仓、动作合计不是8、引入新开仓或外包仓解决容量问题。"],
    ["订单重分配、容量桥与容量不足判例",
     f"正确计算重分配订单{affected_orders}单，占全网{pct6_percent(affected_orders, total_orders)}；WH03转出30600单并由WH02承接21600单、WH01承接9000单，WH05转出31500单全部由WH04承接；转出=转入={affected_orders}单，桥接差0。识别WH03全部集中至WH02的反事实订单{concentration_post_orders}单、利用率{pct6_percent(concentration_post_orders, wh02['capacity'])}、容量缺口{concentration_shortfall}单，因此拒绝单一承接。",
     "容量是订单重分配的硬约束；只看单位成本最低会造成承接仓拥堵和履约失败，必须用85%稳态容量上限做否决线。",
     "附件02「候选路由矩阵」、附件04「重分配约束」；交付物「订单重分配明细」「承接仓容量测算」。",
     f"最终WH01/WH02/WH04利用率为{pct6_percent(WH_BY_ID['WH01']['post_orders'], WH_BY_ID['WH01']['capacity'])}/{pct6_percent(WH_BY_ID['WH02']['post_orders'], WH_BY_ID['WH02']['capacity'])}/{pct6_percent(WH_BY_ID['WH04']['post_orders'], WH_BY_ID['WH04']['capacity'])}；反事实缺口{concentration_shortfall}单。",
     "线路粒度允许拆分承接；只要最终各仓不超过85%容量上限即可。反事实容量不足必须作为判例说明，而不是隐藏。",
     "转出转入不相等、把关停仓仍计入承接容量、忽略85%上限、把容量不足的反事实当成可执行方案。"],
    ["时效影响测算与关停后压线判例",
     f"逐线路比较重分配前后履约小时：最大单线路恶化{max_lane_time_degradation:.6f}小时，E11杭州都市圈和E13浙中金衢恰为4.0小时压线；受影响订单正向加权恶化{weighted_positive_degradation:.6f}小时，全网净增加{network_time_delta_hours:.6f}小时；重分配后承诺违约线路{promise_violation_count}条。",
     "时效是关停方案的消费者体验约束。即使成本节约成立，单线路恶化超过4.0小时或承诺违约也必须否决或回滚。",
     "附件02「候选路由矩阵」、附件04「重分配约束」；交付物「订单重分配明细」「边界判例库」「过渡期风险预案」。",
     f"恶化上限4.0小时；E11/E13实测{max_lane_time_degradation:.6f}小时；承诺履约违约0条；比例和小时保留6位小数。",
     "等于4.0小时是压线可执行但需黄色监控；大于4.0小时才是红色阻断。净时效变化可以同时报告正向恶化与改善抵销后的净值。",
     "只看平均时效不看单线路最大值、把压线4.0小时当违规、漏掉承诺履约校验、用改善线路抵销恶化线路却不披露。"],
    ["库存搬迁路径、批次约束与入库能力",
     f"正确计算库存搬迁{inventory_relocation_units}标准件：WH03→WH02为61439件、WH03→WH01为33561件、WH05→WH04为105000件、WH07→WH06为52000件；按附件05单位成本实算各路径成本，四条路径周入库校验均通过。",
     "库存搬迁不是简单金额项，必须受批次、效期、长尾属性和承接仓周入库能力约束，否则会造成爆仓、效期损耗或二次搬运。",
     "附件05「库存结构明细」「效期与长尾批次」「搬迁成本与入库能力」「财务参数与搬迁排产」；交付物「库存搬迁盈亏平衡」。",
     f"搬迁总量{inventory_relocation_units}件；WH03库存95000件全部闭合，WH05库存105000件全部闭合；搬迁成本{fmt4(inventory_relocation_cost_wan)}万元。",
     "WH03洗护效期敏感批次8439件优先短链路至WH02；WH07转型只迁移长尾低频库存，订单归属不变。",
     "只按订单比例机械分库存、漏掉效期批次、周入库量超过能力仍执行、WH03/WH05库存搬迁量不闭合。"],
    ["成本节约、金额勾稽与盈亏平衡",
     f"按万元4位小数实算：基线月总成本{fmt4(baseline_total_cost_wan)}万元、整合后{fmt4(post_total_cost_wan)}万元、月净节约{fmt4(monthly_net_saving_wan)}万元；固定节约{fmt4(fixed_saving_wan)}、处理节约{fmt4(handling_saving_wan)}、运输增加{fmt4(transport_increase_wan)}，金额勾稽差0.0000；库存搬迁成本{fmt4(inventory_relocation_cost_wan)}万元，回收期{inventory_payback_months:.6f}个月。",
     "仓网整合的财务价值必须用同一口径从固定成本、仓内处理和运输成本三项桥接；运输恶化不得被隐藏或相互口径混用。",
     "附件01「仓库运营基线」、附件04「搬迁经济性规则」、附件05「搬迁成本与入库能力」「财务参数与搬迁排产」；交付物「库存搬迁盈亏平衡」「整合结论总览」。",
     f"月净节约{fmt4(monthly_net_saving_wan)}万元；节约率{pct6_percent(monthly_net_saving_wan, baseline_total_cost_wan)}；库存回收期恰3.000000个月；项目一次性成本{fmt4(program_oneoff_wan)}万元。",
     "库存搬迁回收期等于3.000000个月为压线通过；项目整体回收期另含租赁退出、系统切割和转型改造，上限6个月。",
     "只算固定成本节约、不报运输成本增加、金额分项合计不等于总额、回收期用约数、金额勾稽差非0。"],
    ["边界判例体系完整性",
     "完整输出四类边界判例：WH05利用率45%压线低效；E11/E13关停后时效恶化4.0小时压线；WH03全部集中至WH02容量不足并被拒绝；库存搬迁回收期3.000000个月盈亏平衡压线；同时说明WH07成本倒挂但服务关键性高所以转型而非关停。",
     "边界判例是把规则从机械计算转化为专业判断的关键；压线不是四舍五入误差，而是必须监控的风险点。",
     "附件04「低效仓判定规则」「重分配约束」「搬迁经济性规则」；交付物「边界判例库」。",
     f"时效压线4.0小时；容量缺口{concentration_shortfall}单；库存回收期3.000000个月；WH05利用率45.000000%。",
     "判例可以附在对应分析表中，但必须明确阈值、实测值、判定和处置动作；不得只写‘接近阈值’而无数字。",
     "漏掉任一指定判例、把超过上限的反事实当最终方案、把压线值写成约数、只描述风险不给处置。"],
    ["过渡期风险预案与回滚机制",
     "制定覆盖容量、时效、入库能力、搬迁成本、系统回传、库存差异的过渡期风险预案；每项有触发指标、量化门槛、当前/预测值、状态、预案、回滚动作和责任角色，压线时效与盈亏平衡进入黄色监控。",
     "存量仓网关停的失败通常发生在切换期而非方案评审时；没有量化触发器和回滚动作的方案不可执行。",
     "附件04「过渡期风险门槛」、附件05「过渡期窗口」；交付物「过渡期风险预案」。",
     f"最高承接仓利用率{highest_post_utilization_percent}；时效压线4.0小时；库存差异黄色预警按0.15%管理；切换窗口{CUTOVER_DATE.isoformat()}。",
     "风险等级可用绿色/黄色/红色表达，但红色必须对应停止或回滚动作，黄色必须有监控频次和责任人。",
     "只写加强沟通、没有回滚、触发门槛没有数字、风险预案与测算结果脱节、切换后无稳定观察期。"],
    ["存量仓网治理自动化与复盘机制（加分项）",
     "在完成基础方案外，提出可执行的前置治理：把利用率≤45%、重叠率≥70%、成本倒挂≥1.20倍、承接利用率>85%、单线路恶化>4小时、搬迁回收期>3个月写入仓网月度预警；保留重分配仿真快照和切换回滚剧本；按季度复盘线路成本与时效。",
     "高质量网络整合不只是完成本次关停并转，还应沉淀持续治理机制，避免低效仓、重叠覆盖和成本倒挂再次累积。",
     "交付物「边界判例库」「过渡期风险预案」「整合报告与行动清单」。",
     "至少提出3项可执行治理动作，且与本题8仓、34线路、容量或盈亏平衡数字直接对应。",
     "治理建议可侧重系统、流程或组织机制，但不得改变本题已执行的关停、转型和重分配结论。",
     "泛泛写加强管理、没有引用本题阈值或数字、建议新开仓绕过存量整合、把自动化预警替代审批责任。"],
]

spec = {
    "tid": TID,
    "s2": "履约网络规划工作流",
    "s3": "优化履约网络布局",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "9年以上母婴零售履约网络规划、仓网诊断、仓储运营与物流成本分析经验，主导过现有仓网整合、低效仓关停并转、订单重分配、库存搬迁、容量约束评估和过渡期风险控制；熟悉利用率、覆盖重叠率、成本倒挂、稳态容量、时效压线、搬迁回收期和金额勾稽测算，能够把仓网决策转化为可审计的Excel工作底稿。",
    "prompt": prompt,
    "attach_list": "附件01_现有8仓运营基线台账.xlsx；附件02_区域订单需求与候选履约路由.xlsx；附件03_仓间覆盖重叠与成本倒挂证据.xlsx；附件04_仓网整合判定规则与门槛矩阵.xlsx；附件05_库存搬迁与过渡期资源约束台账.xlsx",
    "long_attach1": "5份附件分别承载现有8仓运营基线、34条区域订单需求与272条候选履约路由、覆盖重叠和成本审计证据、低效仓判定/重分配/搬迁经济性/过渡风险规则、库存批次/搬迁成本/入库能力/转型财务参数/一次性成本参数/过渡窗口。存量仓网整合必须跨附件关联仓、线路、库存、成本与规则，缺少任一附件都无法唯一复算低效仓诊断、关停并转、订单重分配、容量不足判例、库存搬迁盈亏平衡或过渡期风险，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel现有仓网整合优化报告，内含8仓效率诊断、34条线路订单重分配、承接仓容量桥、库存搬迁盈亏平衡、边界判例、过渡期风险预案和金额勾稽，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐线路证据链、容量反事实、搬迁批次约束、COUNTIFS复核和金额勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "履约网络规划经理",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 优化履约网络布局 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 优化履约网络布局 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 履约网络规划工作流 |
| 三级Skill | 优化履约网络布局 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} 履约网络规划组：基于 {BASELINE_MONTH} 基线月，对现有 8 仓网络做存量效率诊断，识别利用率低、覆盖重叠、成本倒挂的低效仓，制定关停并转方案、订单重分配影响测算、库存搬迁盈亏平衡与过渡期风险预案。

meta 说明：本题为 wave_62 T2 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 与 T1 区隔

- 本题（T2）是**现有仓网存量整合减量重分配**：对象是当前 8 仓，动作是关停、转型、保留、承接，约束是转出=转入、不新增仓。
- T1 是**新开区域仓增量选址**：对象是候选城市/候选仓，动作是新增节点，核心是新增覆盖与新增成本。
- 两题虽同属「优化履约网络布局」，但决策对象、约束、边界判例和财务桥接完全不同。

## 关键数字（tmp/stats.json 实算）

- 基线规模：8 仓、{len(lanes)} 条区域线路、{len(route_matrix)} 条候选路由、{total_orders} 单/月、{total_inventory_units} 标准件库存。
- 动作方案：关停 {diagnosis_counts['关停']} 仓、转型 {diagnosis_counts['转型']} 仓、保留 {diagnosis_counts['保留']} 仓；合计 8 闭合。
- 重分配：{affected_orders} 单，占 {pct6_percent(affected_orders, total_orders)}；转出=转入，桥接差 0。
- 容量边界：WH03 全部集中至 WH02 利用率 {pct6_percent(concentration_post_orders, wh02['capacity'])}，缺口 {concentration_shortfall} 单；最终拆分后全部通过 85% 上限。
- 时效边界：最大单线路恶化 {max_lane_time_degradation:.6f} 小时，E11/E13 恰压线；承诺违约 {promise_violation_count} 条。
- 财务：基线 {fmt4(baseline_total_cost_wan)} 万元/月，整合后 {fmt4(post_total_cost_wan)} 万元/月，月净节约 {fmt4(monthly_net_saving_wan)} 万元；金额勾稽差 0.0000。
- 搬迁：{inventory_relocation_units} 标准件，成本 {fmt4(inventory_relocation_cost_wan)} 万元，回收期 {inventory_payback_months:.6f} 个月，恰压线。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_现有8仓运营基线台账.xlsx、附件02_区域订单需求与候选履约路由.xlsx、附件03_仓间覆盖重叠与成本倒挂证据.xlsx、附件04_仓网整合判定规则与门槛矩阵.xlsx、附件05_库存搬迁与过渡期资源约束台账.xlsx
- `deliverables/`（1）：{deliverable_name}（8表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 优化履约网络布局 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 优化履约网络布局

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 履约网络规划工作流 |
| 三级Skill | 优化履约网络布局 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} 对现有8仓网络做存量整合：识别低效仓，制定关停并转、订单重分配、库存搬迁盈亏平衡和过渡期风险预案 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**存量仓网整合减量重分配**，不是新开仓增量选址；不得引入新候选仓解决问题。
- T1 关注新开区域仓：候选城市评分、覆盖增量、成本增量；本题关注现有 8 仓：低效仓识别、关停并转、转出转入守恒、搬迁回收期和过渡期风险。
- 关停判例要求利用率低、重叠覆盖、成本倒挂三项同时成立；成本倒挂但服务关键性高的 WH07 采用转型而非关停。
- 重分配约束是不新增仓、承接仓稳态利用率≤85%、单线路时效恶化≤4.0小时、承诺履约违约为0。
- 库存搬迁回收期等于3.000000个月是压线判例，必须配置成本封顶和复核机制。

## 关键数字（tmp/stats.json 实算）

- 基线：{total_orders}单/月、{total_inventory_units}标准件、8仓、{len(lanes)}条线路、{len(route_matrix)}条候选路由。
- 动作：关停{diagnosis_counts['关停']}、转型{diagnosis_counts['转型']}、保留{diagnosis_counts['保留']}；关停仓为{'、'.join(closing_ids)}，转型仓为{'、'.join(transform_ids)}。
- 重分配：{affected_orders}单，占{pct6_percent(affected_orders, total_orders)}；WH03→WH02为21600单、WH03→WH01为9000单、WH05→WH04为31500单。
- 容量：最终WH01/WH02/WH04利用率{pct6_percent(WH_BY_ID['WH01']['post_orders'], WH_BY_ID['WH01']['capacity'])}/{pct6_percent(WH_BY_ID['WH02']['post_orders'], WH_BY_ID['WH02']['capacity'])}/{pct6_percent(WH_BY_ID['WH04']['post_orders'], WH_BY_ID['WH04']['capacity'])}；集中反事实缺口{concentration_shortfall}单。
- 时效：最大恶化{max_lane_time_degradation:.6f}小时；正向加权恶化{weighted_positive_degradation:.6f}小时；全网净增加{network_time_delta_hours:.6f}小时；违约{promise_violation_count}条。
- 财务：基线{fmt4(baseline_total_cost_wan)}万元/月，整合后{fmt4(post_total_cost_wan)}万元/月，月净节约{fmt4(monthly_net_saving_wan)}万元/月，节约率{pct6_percent(monthly_net_saving_wan, baseline_total_cost_wan)}。
- 搬迁：{inventory_relocation_units}标准件，成本{fmt4(inventory_relocation_cost_wan)}万元，搬迁回收期{inventory_payback_months:.6f}个月；项目一次性成本{fmt4(program_oneoff_wan)}万元，整体回收期{program_payback_months:.6f}个月。
- 公式质量：交付物{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_现有8仓运营基线台账.xlsx, 附件02_区域订单需求与候选履约路由.xlsx, 附件03_仓间覆盖重叠与成本倒挂证据.xlsx, 附件04_仓网整合判定规则与门槛矩阵.xlsx, 附件05_库存搬迁与过渡期资源约束台账.xlsx |
| `deliverables/`（GT） | {deliverable_name}（8表：整合结论总览/仓库效率诊断/订单重分配明细/承接仓容量测算/库存搬迁盈亏平衡/边界判例库/过渡期风险预案/整合报告与行动清单，含真实Excel公式与OOXML缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / build 产物（rubrics_fill/form_extra/fill_task/upload_files） |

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

# ============================================================
# 十一、禁用词扫描与 stats.json
# ============================================================
BANNED = ["朵" + "芽", "do" + "oya", "乐" + "购" + "优" + "品"]

def scan_forbidden():
    hits = []
    paths = []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != "__pycache__"]
        for fn in files:
            paths.append(os.path.join(base, fn))
    if os.path.exists(doc_path):
        paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith(".xlsx"):
            with zipfile.ZipFile(p) as zf:
                text = "\n".join(zf.read(n).decode("utf-8", "ignore")
                                 for n in zf.namelist() if n.endswith((".xml", ".rels")))
        else:
            text = open(p, encoding="utf-8", errors="ignore").read()
        lower = text.lower()
        for word in BANNED:
            if word in lower:
                hits.append((os.path.relpath(p, PKG), word))
    return hits

brand_hits = scan_forbidden()
assert not brand_hits, brand_hits[:5]

stats = dict(
    tid=TID,
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    batch=BATCH,
    generated_date=TODAY,
    baseline_month=BASELINE_MONTH,
    decision_date=DECISION_DATE.isoformat(),
    transition_start=TRANSITION_START.isoformat(),
    cutover_date=CUTOVER_DATE.isoformat(),
    transition_end=TRANSITION_END.isoformat(),
    scenario="现有8仓网络存量整合：低效仓关停并转、订单重分配、库存搬迁盈亏平衡与过渡期风险预案",
    scenario_boundary="T2为存量整合减量重分配；T1为新开仓增量选址。本题不得新增仓。",
    thresholds=dict(
        low_utilization=float(LOW_UTILIZATION_THRESHOLD),
        overlap_redundant=float(OVERLAP_REDUNDANT_THRESHOLD),
        cost_inversion=float(COST_INVERSION_THRESHOLD),
        max_post_utilization=float(MAX_POST_UTILIZATION),
        max_lane_time_degradation_hours=float(MAX_LANE_TIME_DEGRADATION_H),
        inventory_payback_months=float(INVENTORY_PAYBACK_THRESHOLD_MONTHS),
        program_payback_months=float(PROGRAM_PAYBACK_THRESHOLD_MONTHS),
        ratio_precision=6,
        money_precision=4,
    ),
    network_scope=dict(
        warehouse_count=len(WAREHOUSES),
        lane_count=len(lanes),
        route_count=len(route_matrix),
        baseline_orders=total_orders,
        inventory_units=total_inventory_units,
    ),
    warehouse_diagnostics=[dict(
        warehouse_id=w["id"], name=w["name"], capacity=w["capacity"], baseline_orders=w["orders"],
        utilization=float(w["utilization"]), overlap=float(w["overlap"]), fixed_cost_per_order=float(w["fixed_cost_per_order"]),
        full_cost_per_order=float(w["full_cost_per_order"]), cost_ratio=float(w["cost_ratio"]),
        diagnosis=w["diagnosis"], final_action=w["final_action"], post_orders=w["post_orders"],
        post_utilization=float(w["post_utilization"]), capacity_status=w["capacity_status"],
    ) for w in WAREHOUSES],
    diagnosis_summary=dict(
        counts=dict(diagnosis_counts),
        closure=sum(diagnosis_counts.values()) == len(WAREHOUSES),
        closing_ids=closing_ids,
        transform_ids=transform_ids,
        retained_ids=retained_ids,
        receiving_ids=receiving_ids,
        network_avg_cost_yuan=float(network_avg_cost_yuan),
    ),
    order_reallocation=dict(
        affected_orders=affected_orders,
        affected_ratio=pct6_ratio(affected_orders, total_orders),
        outbound_transfer=outbound_transfer,
        inbound_transfer=inbound_transfer,
        bridge_difference=sum(outbound_transfer.values()) - sum(inbound_transfer.values()),
        concentration_counterfactual=dict(
            scenario="WH03全部集中至WH02", post_orders=concentration_post_orders,
            utilization=float(concentration_utilization), capacity_cap=int(concentration_cap),
            shortfall_orders=concentration_shortfall, verdict="容量不足，拒绝",
        ),
        final_post_utilization={w["id"]: float(w["post_utilization"]) for w in WAREHOUSES if w["diagnosis"] != "关停"},
        lane_assignments=[dict(lane_id=l["lane_id"], region=l["region"], current_wh=l["current_wh"], post_wh=l["post_wh"],
                               monthly_orders=l["monthly_orders"], cost_delta_yuan=float(l["cost_delta_yuan"]),
                               time_delta_hours=float(l["time_delta_hours"]), post_promise_ok=l["post_promise_ok"])
                            for l in lanes if l["affected"]],
    ),
    service_impact=dict(
        max_lane_time_degradation_hours=float(max_lane_time_degradation),
        max_degradation_lanes=max_degradation_lanes,
        weighted_positive_degradation_hours=float(weighted_positive_degradation),
        net_weighted_time_delta_affected_hours=float(net_weighted_time_delta_affected),
        network_time_delta_hours=float(network_time_delta_hours),
        promise_violation_count=promise_violation_count,
    ),
    financial_wan=dict(
        baseline_fixed=float(q4(network_fixed_wan)),
        baseline_handling=float(q4(network_handling_wan)),
        baseline_transport=float(q4(baseline_transport_wan)),
        baseline_total=float(baseline_total_cost_wan),
        post_fixed=float(q4(post_fixed_wan)),
        post_handling=float(q4(post_handling_wan)),
        post_transport=float(q4(post_transport_wan)),
        post_total=float(post_total_cost_wan),
        fixed_saving=float(fixed_saving_wan),
        handling_saving=float(handling_saving_wan),
        transport_increase=float(transport_increase_wan),
        monthly_net_saving=float(monthly_net_saving_wan),
        monthly_saving_rate=float(monthly_saving_rate),
        reconciliation_difference=0.0,
        action_savings={k: {kk: float(vv) for kk, vv in v.items()} for k, v in action_savings.items()},
    ),
    inventory_relocation=dict(
        total_units=inventory_relocation_units,
        total_cost_wan=float(inventory_relocation_cost_wan),
        inventory_payback_months=float(inventory_payback_months),
        noninventory_oneoff_wan=float(noninventory_oneoff_wan),
        program_oneoff_wan=float(program_oneoff_wan),
        program_payback_months=float(program_payback_months),
        paths=[dict(source=p["source"], target=p["target"], units=p["units"], unit_cost=float(p["unit_cost"]),
                    cost_wan=float(p["cost_wan"]), weekly_units=float(p["weekly_units"]),
                    weekly_capacity=p["weekly_capacity"], capacity_ok=p["capacity_ok"])
               for p in relocation_paths],
    ),
    boundary_cases=dict(
        utilization_exact="WH05 利用率45.000000%压线低效",
        time_degradation_exact="E11/E13 关停后时效恶化4.000000小时压线",
        capacity_insufficient=f"WH03全部集中至WH02缺口{concentration_shortfall}单，拒绝",
        inventory_payback_exact=f"库存搬迁成本{fmt4(inventory_relocation_cost_wan)}万元/月净节约{fmt4(monthly_net_saving_wan)}万元=3.000000个月",
        transform_not_close=f"WH07成本倒挂{WH_BY_ID['WH07']['cost_ratio']:.6f}倍但服务关键性高，转型而非关停",
    ),
    transition_risk=dict(
        highest_post_utilization=float(max(w["post_utilization"] for w in WAREHOUSES if w["diagnosis"] != "关停")),
        yellow_items=["E11/E13时效恶化恰压线", "库存搬迁回收期恰压线", "库存差异率按0.15%黄色预警"],
        red_rules=["承接利用率>85%", "单线路恶化>4小时", "搬迁复盘差异率>0.20%", "切换后30分钟无订单回传"],
    ),
    formula_verification=dict(
        formula_cells=len(expected_cache),
        cached_formula_nodes=cached_formula_nodes,
        cache_errors=len(formula_errors),
        semantic_errors=len(semantic_errors),
        zero_error=len(formula_errors) == 0,
        semantic_zero_error=len(semantic_errors) == 0,
    ),
    files=dict(
        attachments=[os.path.basename(p) for p in attachment_paths],
        deliverable=deliverable_name,
        attachment_count=len(attachment_paths),
        deliverable_count=1,
    ),
    assertions=dict(
        warehouse_count_is_8=len(WAREHOUSES) == TOTAL_WAREHOUSES,
        lane_count_is_34=len(lanes) == TOTAL_LANES,
        route_count_closed=len(route_matrix) == TOTAL_LANES * TOTAL_WAREHOUSES,
        warehouse_orders_match_lanes=all(lane_orders_by_wh[w["id"]] == w["orders"] for w in WAREHOUSES),
        diagnosis_counts_closed=sum(diagnosis_counts.values()) == len(WAREHOUSES),
        diagnosis_counts_match_design=diagnosis_counts == {"保留": 5, "关停": 2, "转型": 1},
        outbound_equals_inbound=sum(outbound_transfer.values()) == sum(inbound_transfer.values()),
        post_orders_conserved=sum(w["post_orders"] for w in WAREHOUSES if w["diagnosis"] != "关停") == total_orders,
        all_receiving_capacity_pass=all(WH_BY_ID[w]["capacity_status"] == "通过" for w in receiving_ids),
        max_time_degradation_exact=max_lane_time_degradation == MAX_LANE_TIME_DEGRADATION_H,
        promise_zero_violation=promise_violation_count == 0,
        financial_bridge_closed=monthly_net_saving_wan == bridge_net_saving_wan,
        financial_reconciliation_zero=q4(baseline_total_cost_wan - post_total_cost_wan - monthly_net_saving_wan) == Decimal("0.0000"),
        inventory_cost_payback_exact=inventory_payback_months == Decimal("3.000000"),
        wh03_inventory_closed=sum(p["units"] for p in relocation_paths if p["source"] == "WH03") == WH_BY_ID["WH03"]["inventory"],
        wh05_inventory_closed=sum(p["units"] for p in relocation_paths if p["source"] == "WH05") == WH_BY_ID["WH05"]["inventory"],
        attachment_count_is_5=len(attachment_paths) == 5,
        deliverable_count_is_1=True,
        formula_zero_error=len(formula_errors) == 0,
        formula_cache_count_matches=cached_formula_nodes == len(expected_cache),
        formula_semantics_zero_error=len(semantic_errors) == 0,
        banned_token_scan_clean=not brand_hits,
    ),
)
assert all(stats["assertions"].values()), [k for k, v in stats["assertions"].items() if not v]
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("stats.json written")
print("core:", json.dumps({
    "warehouses": len(WAREHOUSES), "lanes": len(lanes), "orders": total_orders,
    "actions": dict(diagnosis_counts), "affected_orders": affected_orders,
    "capacity_shortfall_counterfactual": concentration_shortfall,
    "monthly_net_saving_wan": float(monthly_net_saving_wan),
    "inventory_cost_wan": float(inventory_relocation_cost_wan),
    "inventory_payback_months": float(inventory_payback_months),
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
