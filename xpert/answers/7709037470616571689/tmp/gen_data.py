#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037470616571689 履约网络规划工作流 > 优化履约网络布局（P2，meta_hit=false）
场景：棉朵BloomBaby 2026Q2 西南/华中新增区域仓选址评估。对成都、重庆、昆明、武汉、长沙、郑州
      6个候选城市做多维评分，实算覆盖增量、覆盖重叠抵扣、成本增量、转化收益、启动投资回收期，
      输出同分决胜、回收期压线、覆盖重叠抵扣边界判例和选址建议。
产出：attachments/ 5份输入xlsx + deliverables/ 1份含真实Excel公式与OOXML缓存值的xlsx + tmp/stats.json
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date
from decimal import Decimal, ROUND_HALF_UP, ROUND_CEILING

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037470616571689"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BATCH = "2026Q2西南华中开仓评估"
SNAPSHOT_DATE = date(2026, 4, 30)
DECISION_DATE = date(2026, 5, 20)
PROMISE_HOURS = 48
PAYBACK_THRESHOLD = Decimal("30.00")
CANCEL_REDUCTION = Decimal("0.12")
AREA_BASE_SQM = Decimal("5200")
AREA_PER_MONTHLY_ORDER = Decimal("0.16")
DATE_FMT = "yyyy-mm-dd"
INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
NUM6_FMT = "0.000000"
PCT6_FMT = "0.000000%"

# ============================================================
# 一、样式、公式缓存与通用写表工具
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}


def D(x):
    return Decimal(str(x))


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q6(x):
    return Decimal(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def pct6_ratio(a, b):
    return float(q6(D(a) / D(b))) if b else 0.0


def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%"


def money_text(x):
    return f"{q2(x):.2f}"


def clip100(x):
    return max(Decimal("0"), min(Decimal("100"), D(x)))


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
# 二、输入数据：18个需求节点、3个现有仓、6个候选城市
# ============================================================
NODES = [
    dict(node_id="N01", city="成都", province="四川", region="西南", monthly_orders=8200,
         baseline_wh="广州黄埔仓", baseline_time=56, baseline_cost=D("23.80"), margin=D("86.00")),
    dict(node_id="N02", city="重庆主城", province="重庆", region="西南", monthly_orders=7600,
         baseline_wh="广州黄埔仓", baseline_time=58, baseline_cost=D("24.40"), margin=D("82.00")),
    dict(node_id="N03", city="绵阳", province="四川", region="西南", monthly_orders=2600,
         baseline_wh="广州黄埔仓", baseline_time=64, baseline_cost=D("25.80"), margin=D("78.00")),
    dict(node_id="N04", city="南充", province="四川", region="西南", monthly_orders=2300,
         baseline_wh="广州黄埔仓", baseline_time=66, baseline_cost=D("26.10"), margin=D("76.00")),
    dict(node_id="N05", city="泸州", province="四川", region="西南", monthly_orders=1800,
         baseline_wh="广州黄埔仓", baseline_time=68, baseline_cost=D("26.80"), margin=D("79.00")),
    dict(node_id="N06", city="贵阳", province="贵州", region="西南", monthly_orders=3900,
         baseline_wh="广州黄埔仓", baseline_time=47, baseline_cost=D("19.80"), margin=D("74.00")),
    dict(node_id="N07", city="昆明", province="云南", region="西南", monthly_orders=4200,
         baseline_wh="广州黄埔仓", baseline_time=52, baseline_cost=D("23.50"), margin=D("77.00")),
    dict(node_id="N08", city="遵义", province="贵州", region="西南", monthly_orders=1500,
         baseline_wh="广州黄埔仓", baseline_time=54, baseline_cost=D("24.80"), margin=D("73.00")),
    dict(node_id="N09", city="大理", province="云南", region="西南", monthly_orders=1100,
         baseline_wh="广州黄埔仓", baseline_time=72, baseline_cost=D("29.20"), margin=D("75.00")),
    dict(node_id="N10", city="武汉", province="湖北", region="华中", monthly_orders=6800,
         baseline_wh="上海青浦仓", baseline_time=46, baseline_cost=D("17.80"), margin=D("84.00")),
    dict(node_id="N11", city="宜昌", province="湖北", region="华中", monthly_orders=2100,
         baseline_wh="上海青浦仓", baseline_time=55, baseline_cost=D("23.40"), margin=D("76.00")),
    dict(node_id="N12", city="襄阳", province="湖北", region="华中", monthly_orders=1900,
         baseline_wh="上海青浦仓", baseline_time=58, baseline_cost=D("24.20"), margin=D("75.00")),
    dict(node_id="N13", city="长沙", province="湖南", region="华中", monthly_orders=5700,
         baseline_wh="广州黄埔仓", baseline_time=45, baseline_cost=D("16.90"), margin=D("81.00")),
    dict(node_id="N14", city="株洲", province="湖南", region="华中", monthly_orders=1600,
         baseline_wh="广州黄埔仓", baseline_time=50, baseline_cost=D("20.70"), margin=D("77.00")),
    dict(node_id="N15", city="郑州", province="河南", region="华中", monthly_orders=6100,
         baseline_wh="北京通州仓", baseline_time=43, baseline_cost=D("16.50"), margin=D("80.00")),
    dict(node_id="N16", city="洛阳", province="河南", region="华中", monthly_orders=2100,
         baseline_wh="北京通州仓", baseline_time=52, baseline_cost=D("21.60"), margin=D("74.00")),
    dict(node_id="N17", city="南阳", province="河南", region="华中", monthly_orders=1400,
         baseline_wh="北京通州仓", baseline_time=57, baseline_cost=D("23.90"), margin=D("72.00")),
    dict(node_id="N18", city="怀化", province="湖南", region="华中", monthly_orders=1100,
         baseline_wh="广州黄埔仓", baseline_time=53, baseline_cost=D("22.80"), margin=D("71.00")),
]
NODE_BY_ID = {n["node_id"]: n for n in NODES}

CANDIDATES = [
    dict(candidate_id="C01", city="成都", region="西南", capacity=12000, rent=D("33.20"), fixed_ops=D("125.99"),
         fitout=D("150.20"), automation=D("102.35"), system=D("39.00"), working=D("20.00"), resource_score=D("88.10"),
         suppliers=7, national_suppliers=4, peak_capacity=42000),
    dict(candidate_id="C02", city="重庆", region="西南", capacity=11500, rent=D("31.60"), fixed_ops=D("118.00"),
         fitout=D("136.00"), automation=D("86.00"), system=D("36.00"), working=D("22.00"), resource_score=D("86.00"),
         suppliers=6, national_suppliers=4, peak_capacity=39000),
    dict(candidate_id="C03", city="昆明", region="西南", capacity=9000, rent=D("27.40"), fixed_ops=D("96.00"),
         fitout=D("112.00"), automation=D("68.00"), system=D("32.00"), working=D("18.00"), resource_score=D("76.00"),
         suppliers=4, national_suppliers=2, peak_capacity=23000),
    dict(candidate_id="C04", city="武汉", region="华中", capacity=12500, rent=D("38.60"), fixed_ops=D("132.00"),
         fitout=D("150.00"), automation=D("98.00"), system=D("40.00"), working=D("26.00"), resource_score=D("92.00"),
         suppliers=8, national_suppliers=5, peak_capacity=46000),
    dict(candidate_id="C05", city="长沙", region="华中", capacity=10800, rent=D("32.20"), fixed_ops=D("116.00"),
         fitout=D("132.00"), automation=D("82.00"), system=D("35.00"), working=D("21.00"), resource_score=D("84.00"),
         suppliers=6, national_suppliers=3, peak_capacity=33000),
    dict(candidate_id="C06", city="郑州", region="华中", capacity=11800, rent=D("30.40"), fixed_ops=D("112.00"),
         fitout=D("128.00"), automation=D("78.00"), system=D("34.00"), working=D("20.00"), resource_score=D("82.00"),
         suppliers=5, national_suppliers=3, peak_capacity=31000),
]
CAND_BY_ID = {c["candidate_id"]: c for c in CANDIDATES}
CAND_BY_CITY = {c["city"]: c for c in CANDIDATES}

TIME_MATRIX = {
    "成都": {"N01": 24, "N02": 34, "N03": 28, "N04": 36, "N05": 35, "N06": 44, "N07": 46, "N08": 42, "N09": 47,
             "N10": 55, "N11": 52, "N12": 52, "N13": 54, "N14": 53, "N15": 68, "N16": 63, "N17": 56, "N18": 55},
    "重庆": {"N01": 36, "N02": 24, "N03": 38, "N04": 32, "N05": 30, "N06": 42, "N07": 52, "N08": 40, "N09": 65,
             "N10": 50, "N11": 44, "N12": 52, "N13": 49, "N14": 47, "N15": 68, "N16": 62, "N17": 55, "N18": 46},
    "昆明": {"N01": 52, "N02": 55, "N03": 62, "N04": 66, "N05": 55, "N06": 44, "N07": 24, "N08": 46, "N09": 34,
             "N10": 68, "N11": 64, "N12": 70, "N13": 54, "N14": 55, "N15": 72, "N16": 74, "N17": 72, "N18": 56},
    "武汉": {"N01": 54, "N02": 46, "N03": 52, "N04": 44, "N05": 53, "N06": 52, "N07": 68, "N08": 47, "N09": 72,
             "N10": 24, "N11": 32, "N12": 35, "N13": 38, "N14": 36, "N15": 42, "N16": 44, "N17": 41, "N18": 46},
    "长沙": {"N01": 65, "N02": 52, "N03": 68, "N04": 55, "N05": 56, "N06": 44, "N07": 52, "N08": 42, "N09": 70,
             "N10": 38, "N11": 42, "N12": 45, "N13": 24, "N14": 28, "N15": 52, "N16": 55, "N17": 46, "N18": 34},
    "郑州": {"N01": 70, "N02": 62, "N03": 66, "N04": 52, "N05": 68, "N06": 64, "N07": 76, "N08": 58, "N09": 80,
             "N10": 42, "N11": 46, "N12": 32, "N13": 51, "N14": 53, "N15": 24, "N16": 30, "N17": 36, "N18": 55},
}

# 候选仓端到端成本为统一报价模板下的线路报价：基础操作与末端成本11.30元/单 + 0.14元/小时，
# 再按节点装卸与波次复杂度做-0.16至+0.16元/单的确定性修正。资源能力差异在3PL评分维度反映。
COST_MATRIX = {}
for c in CANDIDATES:
    COST_MATRIX[c["city"]] = {}
    for idx, n in enumerate(NODES):
        noise = D(((idx * 7 + 2) % 5) - 2) * D("0.08")
        COST_MATRIX[c["city"]][n["node_id"]] = q2(D("11.30") + D("0.14") * D(TIME_MATRIX[c["city"]][n["node_id"]]) + noise)

TOTAL_ORDERS = sum(n["monthly_orders"] for n in NODES)
BASELINE_COVERED_ORDERS = sum(n["monthly_orders"] for n in NODES if n["baseline_time"] <= PROMISE_HOURS)
BASELINE_UNCOVERED_ORDERS = TOTAL_ORDERS - BASELINE_COVERED_ORDERS
assert TOTAL_ORDERS == sum(n["monthly_orders"] for n in NODES)
assert BASELINE_COVERED_ORDERS + BASELINE_UNCOVERED_ORDERS == TOTAL_ORDERS

matrix_rows = []
metrics = {}
for c in CANDIDATES:
    city = c["city"]
    agg = dict(raw_orders=0, overlap_orders=0, incremental_orders=0, incremental_nodes=0,
               weighted_hours=0, orders24=0, baseline_cost_month=D("0"), candidate_cost_month=D("0"),
               contribution_pool_month=D("0"))
    for n in NODES:
        cand_time = TIME_MATRIX[city][n["node_id"]]
        cand_cost = COST_MATRIX[city][n["node_id"]]
        raw_flag = 1 if cand_time <= PROMISE_HOURS else 0
        base_flag = 1 if n["baseline_time"] <= PROMISE_HOURS else 0
        inc_flag = 1 if cand_time <= PROMISE_HOURS and n["baseline_time"] > PROMISE_HOURS else 0
        overlap_flag = 1 if cand_time <= PROMISE_HOURS and n["baseline_time"] <= PROMISE_HOURS else 0
        orders = n["monthly_orders"]
        row = dict(
            candidate_id=c["candidate_id"], candidate_city=city, node_id=n["node_id"], node_city=n["city"],
            region=n["region"], monthly_orders=orders, baseline_time=n["baseline_time"], baseline_cost=n["baseline_cost"],
            margin=n["margin"], candidate_time=cand_time, candidate_cost=cand_cost,
            raw_flag=raw_flag, base_flag=base_flag, inc_flag=inc_flag, overlap_flag=overlap_flag,
            raw_orders=orders * raw_flag, inc_orders=orders * inc_flag, overlap_orders=orders * overlap_flag,
            baseline_cost_month=D(orders) * n["baseline_cost"] * D(inc_flag),
            candidate_cost_month=D(orders) * cand_cost * D(inc_flag),
            contribution_pool_month=D(orders) * n["margin"] * D(inc_flag),
            weighted_hours=orders * cand_time * inc_flag,
            orders24=orders if inc_flag and cand_time <= 24 else 0,
        )
        matrix_rows.append(row)
        agg["raw_orders"] += row["raw_orders"]
        agg["overlap_orders"] += row["overlap_orders"]
        agg["incremental_orders"] += row["inc_orders"]
        agg["incremental_nodes"] += inc_flag
        agg["weighted_hours"] += row["weighted_hours"]
        agg["orders24"] += row["orders24"]
        agg["baseline_cost_month"] += row["baseline_cost_month"]
        agg["candidate_cost_month"] += row["candidate_cost_month"]
        agg["contribution_pool_month"] += row["contribution_pool_month"]

    x = AREA_BASE_SQM + AREA_PER_MONTHLY_ORDER * D(agg["incremental_orders"])
    required_area = int((x / D(100)).to_integral_value(rounding=ROUND_CEILING) * 100)
    area_ok = 1 if required_area <= c["capacity"] else 0
    annual_rent = q2(D(required_area) * c["rent"] * D(12) / D(10000))
    annual_baseline_cost = q2(agg["baseline_cost_month"] * D(12) / D(10000))
    annual_candidate_cost = q2(agg["candidate_cost_month"] * D(12) / D(10000))
    variable_delta = q2(annual_candidate_cost - annual_baseline_cost)
    cost_increment = q2(annual_rent + c["fixed_ops"] + variable_delta)
    cost_closure_diff = q2(cost_increment - annual_rent - c["fixed_ops"] - variable_delta)
    conversion_benefit = q2(agg["contribution_pool_month"] * CANCEL_REDUCTION * D(12) / D(10000))
    net_benefit = q2(conversion_benefit - cost_increment)
    net_closure_diff = q2(conversion_benefit - cost_increment - net_benefit)
    capex_total = q2(c["fitout"] + c["automation"] + c["system"] + c["working"])
    payback = q2(capex_total / net_benefit * D(12)) if net_benefit > 0 else None
    if net_benefit <= 0:
        payback_status = "不可回收"
    elif payback == PAYBACK_THRESHOLD:
        payback_status = "压线达标"
    elif payback < PAYBACK_THRESHOLD:
        payback_status = "达标"
    else:
        payback_status = "超期"
    eligible = 1 if area_ok and net_benefit > 0 and payback is not None and payback <= PAYBACK_THRESHOLD else 0
    avg_time_raw = D(agg["weighted_hours"]) / D(agg["incremental_orders"]) if agg["incremental_orders"] else D("60")
    agg.update(dict(candidate_id=c["candidate_id"], city=city, region=c["region"], required_area=required_area,
                    area_ok=area_ok, annual_rent=annual_rent, fixed_ops=c["fixed_ops"],
                    annual_baseline_cost=annual_baseline_cost, annual_candidate_cost=annual_candidate_cost,
                    variable_delta=variable_delta, cost_increment=cost_increment, cost_closure_diff=cost_closure_diff,
                    conversion_benefit=conversion_benefit, net_benefit=net_benefit, net_closure_diff=net_closure_diff,
                    capex_total=capex_total, payback=payback, payback_status=payback_status, eligible=eligible,
                    avg_time_raw=avg_time_raw, avg_time=q2(avg_time_raw),
                    raw_rate=q6(D(agg["raw_orders"]) / D(TOTAL_ORDERS)),
                    inc_rate=q6(D(agg["incremental_orders"]) / D(TOTAL_ORDERS)),
                    overlap_rate=q6(D(agg["overlap_orders"]) / D(agg["raw_orders"])) if agg["raw_orders"] else Decimal("0.000000")))
    metrics[city] = agg

assert len(matrix_rows) == len(CANDIDATES) * len(NODES)
for m in metrics.values():
    assert m["raw_orders"] == m["incremental_orders"] + m["overlap_orders"]
    assert q2(m["cost_closure_diff"]) == Decimal("0.00")
    assert q2(m["net_closure_diff"]) == Decimal("0.00")

MAX_INCREMENTAL = max(m["incremental_orders"] for m in metrics.values())
for c in CANDIDATES:
    m = metrics[c["city"]]
    demand_score = q6(D(m["incremental_orders"]) / D(MAX_INCREMENTAL) * D(100))
    rent_score = q6(clip100((D("55") - c["rent"]) / (D("55") - D("25")) * D(100)))
    time_score = q6(clip100((D("60") - m["avg_time_raw"]) / D("36") * D(100)))
    composite_unrounded = (demand_score * D("0.40") + rent_score * D("0.25") +
                           time_score * D("0.20") + c["resource_score"] * D("0.15"))
    composite = q2(composite_unrounded)
    m.update(dict(demand_score=demand_score, rent_score=rent_score, time_score=time_score,
                  resource_score=c["resource_score"], composite_unrounded=composite_unrounded,
                  composite=composite))

score_counts = Counter(m["composite"] for m in metrics.values())
for c in CANDIDATES:
    metrics[c["city"]]["tie_count"] = score_counts[metrics[c["city"]]["composite"]]

eligible_sorted = sorted(
    [m for m in metrics.values() if m["eligible"] == 1],
    key=lambda m: (-m["composite"], -m["demand_score"], m["cost_increment"], -m["resource_score"], m["candidate_id"]),
)
for rank, m in enumerate(eligible_sorted, 1):
    m["decision_rank"] = rank
for m in metrics.values():
    if "decision_rank" not in m:
        m["decision_rank"] = 99
    m["decision_result"] = "推荐" if m["decision_rank"] == 1 else ("备选" if m["eligible"] and m["decision_rank"] <= 3 else "未入围")
    m["tiebreak_path"] = "投资准入未通过" if not m["eligible"] else ("同分决胜" if m["tie_count"] > 1 else "无同分")

recommended = metrics[eligible_sorted[0]["city"]]
backup = metrics[eligible_sorted[1]["city"]]
POST_OPEN_COVERED_ORDERS = BASELINE_COVERED_ORDERS + recommended["incremental_orders"]
POST_OPEN_UNCOVERED_ORDERS = TOTAL_ORDERS - POST_OPEN_COVERED_ORDERS
POST_OPEN_COVERAGE_RATE = q6(D(POST_OPEN_COVERED_ORDERS) / D(TOTAL_ORDERS))
assert POST_OPEN_COVERED_ORDERS + POST_OPEN_UNCOVERED_ORDERS == TOTAL_ORDERS
assert recommended["city"] == "成都"
assert backup["city"] == "重庆"
assert recommended["composite"] == backup["composite"]
assert recommended["tie_count"] == 2 and backup["tie_count"] == 2
assert recommended["demand_score"] > backup["demand_score"]
assert recommended["payback"] == PAYBACK_THRESHOLD
assert max(m["overlap_orders"] for m in metrics.values()) > 10000
assert all(m["raw_orders"] == m["incremental_orders"] + m["overlap_orders"] for m in metrics.values())

# ============================================================
# 三、附件01 区域需求与基线履约台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "需求节点台账"
rows = []
for n in NODES:
    rows.append([n["node_id"], n["city"], n["province"], n["region"], n["monthly_orders"], n["baseline_wh"],
                 n["baseline_time"], n["baseline_cost"], n["margin"], f"OMS/2026-04/{n['node_id']}",
                 "2026-04自然月已支付订单"])
write_table(ws, 1,
            ["节点编号", "需求城市", "省份", "区域", "月订单量", "当前履约仓", "当前端到端时效H",
             "当前端到端成本元/单", "订单贡献元/单", "证据位置", "订单口径"],
            rows, fmts={5: INT_FMT, 7: INT_FMT, 8: NUM2_FMT, 9: NUM2_FMT},
            widths=[10, 12, 10, 10, 12, 14, 14, 16, 14, 22, 24],
            title=f"{ENTITY} · 附件01 西南/华中18个需求节点基线履约台账",
            notes=["口径：月订单量为2026-04自然月已支付且未取消订单；当前端到端时效从消费者付款到签收；订单贡献为扣除商品成本、支付通道费和常规售后准备后的元/单。是否48h覆盖不得在附件中预填结论，需按附件04规则复算。"])
ws2 = wb.create_sheet("现有仓网台账")
wh_rows = [
    ["WH-SH", "上海青浦仓", "上海", "华东", 22000, "华中部分城市、华东全网", "自有仓", "2026-04运行正常"],
    ["WH-GZ", "广州黄埔仓", "广州", "华南", 18000, "西南大部分城市、华南全网", "自有仓", "2026-04运行正常"],
    ["WH-BJ", "北京通州仓", "北京", "华北", 16000, "河南部分城市、华北全网", "自有仓", "2026-04运行正常"],
]
write_table(ws2, 1, ["仓库编号", "仓库", "城市", "所属区域", "月处理能力单", "当前服务范围", "仓型", "运行状态"],
            wh_rows, fmts={5: INT_FMT}, widths=[10, 14, 10, 10, 14, 42, 12, 20],
            title=f"{ENTITY} · 附件01 现有仓网台账",
            notes=["口径：本题为新增区域仓选址，不评估现有仓关停并转；现有仓能力只用于界定基线履约与重叠抵扣。"])
ws3 = wb.create_sheet("快照与口径节点")
node_rows = [
    ["订单快照月", date(2026, 4, 30), "取2026-04自然月完整订单"],
    ["数据冻结日", SNAPSHOT_DATE, "订单、仓源、报价与尽调证据统一冻结"],
    ["投资评审日", DECISION_DATE, "选址报告提交供应链投资评审会"],
    ["服务承诺阈值", PROMISE_HOURS, "消费者付款到签收不超过48小时记为覆盖"],
]
write_table(ws3, 1, ["节点", "日期/数值", "说明"], node_rows, widths=[18, 16, 76],
            title=f"{ENTITY} · 附件01 数据快照与口径节点")
wb.save(os.path.join(ATT, "附件01_区域需求基线履约台账.xlsx"))
print("att01 done")

# ============================================================
# 四、附件02 候选城市仓源投资参数
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "候选仓源参数"
rows = []
for c in CANDIDATES:
    rows.append([c["candidate_id"], c["city"], c["region"], c["capacity"], c["rent"], c["fixed_ops"],
                 c["fitout"], c["automation"], c["system"], c["working"],
                 f"仓源尽调/{c['candidate_id']}", "3PL semi-custom"])
write_table(ws, 1,
            ["候选编号", "候选城市", "区域", "可租面积上限sqm", "租金元/sqm/月", "固定运营万元/年",
             "装修投入万元", "设备投入万元", "系统投入万元", "启动储备万元", "证据位置", "仓源类型"],
            rows, fmts={4: INT_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: NUM2_FMT},
            widths=[10, 12, 10, 16, 14, 14, 12, 12, 12, 12, 22, 16],
            title=f"{ENTITY} · 附件02 候选城市仓源与投资参数",
            notes=["口径：装修、设备、系统和启动储备为四个投入分项；启动投资合计、需求面积和回收期必须在交付物中按附件04规则复算，附件不预填结果。固定运营含仓管团队、物业、水电、保险和基础安保。"])
ws2 = wb.create_sheet("仓源约束说明")
constraint_rows = [
    ["面积需求口径", "5200sqm基础面积 + 增量覆盖月订单量 × 0.16sqm/单，向上取整到100sqm", "低于或等于可租面积上限才具备仓源可行性"],
    ["租金口径", "元/sqm/月，按需求面积乘以12个月折算万元/年", "不含免租期谈判收益，保持保守"],
    ["固定运营口径", "万元/年", "不含随单端到端履约成本"],
    ["启动投入口径", "装修投入+设备投入+系统投入+启动储备", "万元；资产轻量化的3PL semi-custom模式"],
    ["投资边界", "只评估新增区域仓；不评估现有仓关停、搬迁或订单强制重分配", "与存量仓网整合减量任务严格区隔"],
]
write_table(ws2, 1, ["参数", "口径", "约束说明"], constraint_rows,
            widths=[18, 82, 58], title=f"{ENTITY} · 附件02 仓源约束与投资口径")
ws3 = wb.create_sheet("候选城市基本面")
base_rows = []
for c in CANDIDATES:
    base_rows.append([c["candidate_id"], c["city"], c["region"], c["suppliers"], c["national_suppliers"],
                      c["peak_capacity"], "高标仓", "可扩租" if c["city"] in {"成都", "重庆", "武汉"} else "标准租约"])
write_table(ws3, 1, ["候选编号", "候选城市", "区域", "3PL报价商数", "全国型3PL数", "峰值月产能单", "仓型", "扩租条件"],
            base_rows, fmts={4: INT_FMT, 5: INT_FMT, 6: INT_FMT}, widths=[10, 12, 10, 12, 12, 14, 12, 18],
            title=f"{ENTITY} · 附件02 候选城市基本面")
wb.save(os.path.join(ATT, "附件02_候选城市仓源投资参数.xlsx"))
print("att02 done")

# ============================================================
# 五、附件03 候选城市节点时效成本矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "时效成本矩阵"
rows = []
for r in matrix_rows:
    rows.append([r["candidate_id"], r["candidate_city"], r["node_id"], r["node_city"], r["region"],
                 r["candidate_time"], r["candidate_cost"], "3PL模拟报价", "卡航+末端快递",
                 f"LANE/{r['candidate_id']}/{r['node_id']}", SNAPSHOT_DATE])
write_table(ws, 1,
            ["候选编号", "候选城市", "节点编号", "需求城市", "区域", "候选端到端时效H",
             "候选端到端成本元/单", "报价类型", "线路模式", "证据位置", "报价冻结日"],
            rows, fmts={6: INT_FMT, 7: NUM2_FMT, 11: DATE_FMT},
            widths=[10, 12, 10, 12, 10, 14, 16, 14, 18, 22, 12],
            title=f"{ENTITY} · 附件03 候选城市×需求节点时效成本矩阵（6×18=108行）",
            notes=["口径：候选端到端时效为候选仓收货、拣选、打包、干支线和末端签收的总时长；候选端到端成本不含租金与固定运营，需在成本测算中另计。附件只给逐线路报价证据，不预填覆盖或增量结论。"])
ws2 = wb.create_sheet("线路报价口径")
quote_rows = [
    ["时效口径", "消费者付款到签收的端到端小时数", "小于或等于48小时才计入原始覆盖"],
    ["成本口径", "候选仓拣选打包、干支线、末端配送和逆向基础成本", "不含租金、固定运营和启动投入"],
    ["报价有效性", "2026-04-30冻结，有效期90天", "投资评审前需由采购复核"],
    ["覆盖判定边界", "48小时整计入覆盖；49小时及以上不计入覆盖", "边界必须按小时整数判定"],
    ["重叠抵扣", "候选覆盖且基线也覆盖的订单不得计为增量覆盖", "重叠订单在基准方案中继续由现有仓履约"],
]
write_table(ws2, 1, ["口径项", "定义", "使用约束"], quote_rows,
            widths=[18, 72, 64], title=f"{ENTITY} · 附件03 线路报价口径")
ws3 = wb.create_sheet("证据索引")
ev_rows = []
for c in CANDIDATES:
    for n in NODES:
        if (int(n["node_id"][1:]) + int(c["candidate_id"][1:])) % 3 == 0:
            ev_rows.append([f"EV-{c['candidate_id']}-{n['node_id']}", c["city"], n["city"], "报价截图+线路时效承诺",
                            f"3PL询价包/{c['candidate_id']}/{n['node_id']}", SNAPSHOT_DATE])
write_table(ws3, 1, ["证据编号", "候选城市", "需求城市", "证据类型", "证据位置", "冻结日"], ev_rows,
            fmts={6: DATE_FMT}, widths=[16, 12, 12, 28, 34, 12],
            title=f"{ENTITY} · 附件03 线路证据抽样索引")
wb.save(os.path.join(ATT, "附件03_候选城市节点时效成本矩阵.xlsx"))
print("att03 done")

# ============================================================
# 六、附件04 选址评分与投资测算规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "权重与评分规则"
score_rules = [
    ["需求覆盖", Decimal("0.40"), "需求覆盖得分 = 候选增量覆盖订单 ÷ 最大候选增量覆盖订单 × 100", "必须使用扣除重叠后的增量覆盖订单"],
    ["租金", Decimal("0.25"), "租金得分 = (55 - 租金元/sqm/月) ÷ (55 - 25) × 100，截断到0-100", "租金越低得分越高"],
    ["时效", Decimal("0.20"), "时效得分 = (60 - 增量订单加权平均时效H) ÷ 36 × 100，截断到0-100", "加权平均时效使用未舍入值参与评分"],
    ["3PL资源", Decimal("0.15"), "附件05尽调评分直接输入，0-100", "反映报价商数、峰值产能、全国型3PL和审计结果"],
    ["综合得分", Decimal("1.00"), "需求覆盖×40% + 租金×25% + 时效×20% + 3PL资源×15%，ROUND_HALF_UP保留2位", "权重合计100%"],
]
write_table(ws, 1, ["评分维度", "权重", "计算口径", "判定说明"], score_rules,
            fmts={2: PCT6_FMT}, widths=[16, 12, 92, 62],
            title=f"{ENTITY} · 附件04 候选城市加权评分规则",
            notes=["综合得分以0.01分为比较粒度；若并列，依次比较需求覆盖得分、年成本增量低者、3PL资源得分，仍完全相同再按候选编号小者排前。"])
ws2 = wb.create_sheet("覆盖与重叠规则")
cover_rules = [
    ["原始覆盖订单", "候选端到端时效≤48h的需求节点订单合计", "48小时整计入"],
    ["基线覆盖订单", "现有仓端到端时效≤48h的需求节点订单合计", "以附件01当前时效判定"],
    ["增量覆盖订单", "候选端到端时效≤48h且基线端到端时效>48h的订单合计", "这是唯一可计入新增覆盖的需求"],
    ["重叠抵扣订单", "候选端到端时效≤48h且基线端到端时效≤48h的订单合计", "必须从原始覆盖中抵扣"],
    ["覆盖勾稽", "原始覆盖订单 = 增量覆盖订单 + 重叠抵扣订单", "每个候选城市分别勾稽，跨候选不得相加"],
]
write_table(ws2, 1, ["指标", "计算口径", "边界说明"], cover_rules,
            widths=[18, 88, 66], title=f"{ENTITY} · 附件04 覆盖增量与重叠抵扣规则")
ws3 = wb.create_sheet("成本回收规则")
cost_rules = [
    ["需求面积", "5200sqm + 增量覆盖月订单量 × 0.16sqm/单，向上取整到100sqm", "不得超过可租面积上限"],
    ["年租金", "需求面积 × 租金元/sqm/月 × 12 ÷ 10000", "万元，ROUND_HALF_UP保留2位"],
    ["端到端成本差额", "增量订单候选端到端成本年化 - 增量订单基线端到端成本年化", "万元/年，负数代表节约"],
    ["年成本增量", "年租金 + 固定运营 + 端到端成本差额", "万元/年；成本勾稽差必须为0.00"],
    ["转化收益", "增量订单贡献池 × 12%履约时效转化改善 × 12 ÷ 10000", "万元/年；12%为慢履约取消率与48h履约取消率差值"],
    ["年净收益", "转化收益 - 年成本增量", "万元/年；净收益勾稽差必须为0.00"],
    ["启动投资", "装修投入 + 设备投入 + 系统投入 + 启动储备", "万元"],
    ["投资回收期", "启动投资 ÷ 年净收益 × 12，ROUND_HALF_UP保留2位", "净收益≤0时输出不可回收"],
    ["投资准入", "面积可行、年净收益>0且回收期≤30.00个月", "30.00个月整为压线达标，不是超期"],
]
write_table(ws3, 1, ["测算项目", "计算口径", "边界说明"], cost_rules,
            widths=[18, 88, 66], title=f"{ENTITY} · 附件04 成本增量与投资回收规则")
ws4 = wb.create_sheet("边界判例规则")
boundary_rules = [
    ["同分决胜", "综合得分保留2位后相同", "依次看需求覆盖得分、年成本增量低者、3PL资源得分、候选编号小者"],
    ["回收期压线", "回收期ROUND_HALF_UP保留2位后等于30.00个月", "压线达标但投资评审必须做敏感性提示"],
    ["覆盖重叠抵扣", "候选覆盖订单已被现有仓48h覆盖", "不得把原始覆盖订单包装成增量覆盖"],
    ["48小时边界", "候选时效恰48h计入覆盖，49h及以上不计入", "不得四舍五入小时数"],
    ["互斥候选", "6个候选城市是互斥选址方案", "覆盖、成本和投资指标不得跨候选加总"],
]
write_table(ws4, 1, ["判例类型", "触发条件", "处理规则"], boundary_rules,
            widths=[18, 74, 86], title=f"{ENTITY} · 附件04 边界判例规则")
wb.save(os.path.join(ATT, "附件04_选址评分投资测算规则.xlsx"))
print("att04 done")

# ============================================================
# 七、附件05 3PL资源尽调与风险证据索引
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "3PL尽调评分"
rows = []
resource_notes = {
    "成都": "双流/青白江双侧仓源，母婴类B2C经验强，峰值扩仓窗口45天",
    "重庆": "两江新区仓源充足，川渝干支线成熟，峰值扩仓窗口50天",
    "昆明": "仓租低但全国型3PL少，跨省逆向物流弹性弱",
    "武汉": "九省通衢干线资源最强，仓租高且核心园区空置率低",
    "长沙": "长株潭本地资源较好，但西南方向线路厚度弱于武汉",
    "郑州": "河南本地分拨强，西南与湖南覆盖需要跨区域中转",
}
for c in CANDIDATES:
    rows.append([c["candidate_id"], c["city"], c["suppliers"], c["national_suppliers"], c["peak_capacity"],
                 c["resource_score"], resource_notes[c["city"]], f"3PL-DD/{c['candidate_id']}", SNAPSHOT_DATE])
write_table(ws, 1,
            ["候选编号", "候选城市", "3PL报价商数", "全国型3PL数", "峰值月产能单", "3PL资源尽调评分",
             "尽调摘要", "证据位置", "冻结日"],
            rows, fmts={3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: NUM2_FMT, 9: DATE_FMT},
            widths=[10, 12, 12, 12, 14, 14, 84, 22, 12],
            title=f"{ENTITY} · 附件05 候选城市3PL资源尽调评分",
            notes=["口径：3PL资源尽调评分是输入评分，不是综合选址结果；评分由供应链、采购和客服三方按报价商数、峰值产能、全国型3PL覆盖、母婴类目经验和审计整改完成情况加权形成。"])
ws2 = wb.create_sheet("供应商证据明细")
supplier_rows = []
supplier_names = ["京东物流", "顺丰供应链", "中通云仓", "菜鸟供应链", "韵达供应链", "区域仓配服务商"]
for c in CANDIDATES:
    for j in range(min(c["suppliers"], 4)):
        supplier = supplier_names[(j + int(c["candidate_id"][1:])) % len(supplier_names)]
        supplier_rows.append([f"SUP-{c['candidate_id']}-{j + 1:02d}", c["city"], supplier,
                              "全国型" if j < c["national_suppliers"] else "区域型",
                              9000 + j * 1800 + int(c["candidate_id"][1:]) * 500,
                              "通过" if j < 3 else "整改后通过", f"audit/{c['candidate_id']}/{j + 1:02d}"])
write_table(ws2, 1, ["证据编号", "候选城市", "供应商", "类型", "承诺峰值月产能单", "审计状态", "证据位置"],
            supplier_rows, fmts={5: INT_FMT}, widths=[16, 12, 18, 10, 16, 14, 30],
            title=f"{ENTITY} · 附件05 供应商证据明细")
ws3 = wb.create_sheet("风险观察")
risk_rows = [
    ["R-01", "成都", "双流核心园区二季度空置率下降，租金优惠需锁价", "采购在定标前锁定90天报价"],
    ["R-02", "重庆", "川东支线在暴雨季存在时效波动", "开行备份干线并设置极端天气SLA"],
    ["R-03", "昆明", "覆盖订单量小导致固定成本摊薄不足", "不作为一期推荐，但保留云南卫星仓观察"],
    ["R-04", "武汉", "现有仓已覆盖武汉/长沙/郑州部分需求，重叠抵扣大", "不得用原始覆盖订单申报收益"],
    ["R-05", "长沙", "华中本地资源好但西南覆盖弱", "仅在华中单仓策略变化时复评"],
    ["R-06", "郑州", "南方向冷链与母婴大件逆向成本高", "不作为西南/华中共同区域仓首选"],
]
write_table(ws3, 1, ["风险编号", "候选城市", "风险观察", "缓释动作"], risk_rows,
            widths=[10, 12, 78, 68], title=f"{ENTITY} · 附件05 3PL尽调风险观察")
wb.save(os.path.join(ATT, "附件05_3PL资源尽调证据索引.xlsx"))
print("att05 done")

# ============================================================
# 八、交付物：区域仓选址评估报告（真实公式+OOXML缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "选址结论总览"
ws_node = wb.create_sheet("需求节点基线")
ws_cand = wb.create_sheet("候选城市输入")
ws_matrix = wb.create_sheet("候选城市节点矩阵")
ws_cov = wb.create_sheet("覆盖增量测算")
ws_cost = wb.create_sheet("成本回收测算")
ws_score = wb.create_sheet("加权评分卡")
ws_case = wb.create_sheet("边界判例库")
ws_report = wb.create_sheet("选址报告与动作")

NODE_FIRST = 4
NODE_LAST = NODE_FIRST + len(NODES) - 1  # 21
CAND_FIRST = 4
CAND_LAST = CAND_FIRST + len(CANDIDATES) - 1  # 9
MATRIX_FIRST = 4
MATRIX_LAST = MATRIX_FIRST + len(matrix_rows) - 1  # 111

# ---- Sheet2 需求节点基线 ----
node_header = ["节点编号", "需求城市", "省份", "区域", "月订单量", "当前履约仓", "当前端到端时效H",
               "当前端到端成本元/单", "订单贡献元/单", "基线48h覆盖标记", "基线48h覆盖订单"]
for col, h in enumerate(node_header, 1):
    put(ws_node, 3, col, h, bold=True, fill=HDR_FILL)
ws_node.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 需求节点基线台账").font = TITLE_FONT
ws_node.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(node_header))
for r, n in enumerate(NODES, NODE_FIRST):
    base_flag = 1 if n["baseline_time"] <= PROMISE_HOURS else 0
    vals = [n["node_id"], n["city"], n["province"], n["region"], n["monthly_orders"], n["baseline_wh"],
            n["baseline_time"], n["baseline_cost"], n["margin"],
            (f"=IF(G{r}<=48,1,0)", base_flag),
            (f"=E{r}*J{r}", n["monthly_orders"] * base_flag)]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col in {5, 7, 10, 11} else NUM2_FMT if col in {8, 9} else None
        put(ws_node, r, col, val, fmt=fmt)
for col, val in enumerate(["合计", "", "", "", ("=SUM(E4:E21)", TOTAL_ORDERS), "", "", "", "",
                           "", ("=SUM(K4:K21)", BASELINE_COVERED_ORDERS)], 1):
    fmt = INT_FMT if col in {5, 11} else None
    put(ws_node, 22, col, val, fmt=fmt, bold=True)
autowidth(ws_node, [10, 12, 10, 10, 12, 14, 14, 16, 14, 14, 14])
wrap_all(ws_node)

# ---- Sheet3 候选城市输入 ----
cand_header = ["候选编号", "候选城市", "区域", "可租面积上限sqm", "租金元/sqm/月", "固定运营万元/年",
               "装修投入万元", "设备投入万元", "系统投入万元", "启动储备万元", "启动投资合计万元", "3PL资源尽调评分"]
for col, h in enumerate(cand_header, 1):
    put(ws_cand, 3, col, h, bold=True, fill=HDR_FILL)
ws_cand.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 候选城市输入台账").font = TITLE_FONT
ws_cand.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cand_header))
for r, c in enumerate(CANDIDATES, CAND_FIRST):
    capex = metrics[c["city"]]["capex_total"]
    vals = [c["candidate_id"], c["city"], c["region"], c["capacity"], c["rent"], c["fixed_ops"],
            c["fitout"], c["automation"], c["system"], c["working"],
            (f"=ROUND(SUM(G{r}:J{r}),2)", capex), c["resource_score"]]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col == 4 else NUM2_FMT if col in {5, 6, 7, 8, 9, 10, 11, 12} else None
        put(ws_cand, r, col, val, fmt=fmt)
autowidth(ws_cand, [10, 12, 10, 16, 14, 14, 12, 12, 12, 12, 14, 14])
wrap_all(ws_cand)

# ---- Sheet4 候选城市节点矩阵 ----
matrix_header = ["候选编号", "候选城市", "节点编号", "需求城市", "区域", "月订单量", "基线时效H", "基线成本元/单",
                 "订单贡献元/单", "候选时效H", "候选成本元/单", "原始覆盖标记", "基线覆盖标记", "增量覆盖标记",
                 "重叠抵扣标记", "原始覆盖订单", "增量覆盖订单", "重叠抵扣订单", "增量基线成本元/月",
                 "增量候选成本元/月", "增量贡献池元/月", "增量时效订单小时", "24h增量订单"]
for col, h in enumerate(matrix_header, 1):
    put(ws_matrix, 3, col, h, bold=True, fill=HDR_FILL)
ws_matrix.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 候选城市×需求节点矩阵").font = TITLE_FONT
ws_matrix.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(matrix_header))
for r, row in enumerate(matrix_rows, MATRIX_FIRST):
    vals = [
        row["candidate_id"], row["candidate_city"], row["node_id"], row["node_city"], row["region"], row["monthly_orders"],
        row["baseline_time"], row["baseline_cost"], row["margin"], row["candidate_time"], row["candidate_cost"],
        (f"=IF(J{r}<=48,1,0)", row["raw_flag"]),
        (f"=IF(G{r}<=48,1,0)", row["base_flag"]),
        (f"=IF(AND(J{r}<=48,G{r}>48),1,0)", row["inc_flag"]),
        (f"=IF(AND(J{r}<=48,G{r}<=48),1,0)", row["overlap_flag"]),
        (f"=F{r}*L{r}", row["raw_orders"]),
        (f"=F{r}*N{r}", row["inc_orders"]),
        (f"=F{r}*O{r}", row["overlap_orders"]),
        (f"=F{r}*H{r}*N{r}", row["baseline_cost_month"]),
        (f"=F{r}*K{r}*N{r}", row["candidate_cost_month"]),
        (f"=F{r}*I{r}*N{r}", row["contribution_pool_month"]),
        (f"=F{r}*J{r}*N{r}", row["weighted_hours"]),
        (f"=IF(AND(N{r}=1,J{r}<=24),F{r},0)", row["orders24"]),
    ]
    for col, val in enumerate(vals, 1):
        if col in {6, 7, 10, 12, 13, 14, 15, 16, 17, 18, 23}:
            fmt = INT_FMT
        elif col in {8, 9, 11, 19, 20, 21, 22}:
            fmt = NUM2_FMT
        else:
            fmt = None
        put(ws_matrix, r, col, val, fmt=fmt)
autowidth(ws_matrix, [10, 12, 10, 12, 10, 12, 10, 12, 12, 10, 12, 12, 12, 12, 12, 12, 12, 12, 16, 16, 16, 16, 12])
wrap_all(ws_matrix)

# ---- Sheet5 覆盖增量测算 ----
cov_header = ["候选编号", "候选城市", "矩阵行数", "原始覆盖订单", "重叠抵扣订单", "增量覆盖订单", "覆盖勾稽差",
              "原始覆盖率", "增量覆盖率", "重叠抵扣率", "增量覆盖节点数", "增量加权平均时效H", "24h增量订单",
              "24h增量占比", "增量覆盖排名"]
for col, h in enumerate(cov_header, 1):
    put(ws_cov, 3, col, h, bold=True, fill=HDR_FILL)
ws_cov.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 覆盖增量测算").font = TITLE_FONT
ws_cov.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cov_header))
for r, c in enumerate(CANDIDATES, CAND_FIRST):
    m = metrics[c["city"]]
    vals = [
        c["candidate_id"], c["city"],
        (f"=COUNTIF('候选城市节点矩阵'!$A${MATRIX_FIRST}:$A${MATRIX_LAST},A{r})", len(NODES)),
        (f"=SUMIFS('候选城市节点矩阵'!$P${MATRIX_FIRST}:$P${MATRIX_LAST},'候选城市节点矩阵'!$A${MATRIX_FIRST}:$A${MATRIX_LAST},A{r})", m["raw_orders"]),
        (f"=SUMIFS('候选城市节点矩阵'!$R${MATRIX_FIRST}:$R${MATRIX_LAST},'候选城市节点矩阵'!$A${MATRIX_FIRST}:$A${MATRIX_LAST},A{r})", m["overlap_orders"]),
        (f"=SUMIFS('候选城市节点矩阵'!$Q${MATRIX_FIRST}:$Q${MATRIX_LAST},'候选城市节点矩阵'!$A${MATRIX_FIRST}:$A${MATRIX_LAST},A{r})", m["incremental_orders"]),
        (f"=D{r}-E{r}-F{r}", 0),
        (f"=ROUND(D{r}/'需求节点基线'!$E$22,6)", m["raw_rate"]),
        (f"=ROUND(F{r}/'需求节点基线'!$E$22,6)", m["inc_rate"]),
        (f"=ROUND(E{r}/D{r},6)", m["overlap_rate"]),
        (f"=COUNTIFS('候选城市节点矩阵'!$A${MATRIX_FIRST}:$A${MATRIX_LAST},A{r},'候选城市节点矩阵'!$N${MATRIX_FIRST}:$N${MATRIX_LAST},1)", m["incremental_nodes"]),
        (f"=ROUND(SUMIFS('候选城市节点矩阵'!$V${MATRIX_FIRST}:$V${MATRIX_LAST},'候选城市节点矩阵'!$A${MATRIX_FIRST}:$A${MATRIX_LAST},A{r})/F{r},2)", m["avg_time"]),
        (f"=SUMIFS('候选城市节点矩阵'!$W${MATRIX_FIRST}:$W${MATRIX_LAST},'候选城市节点矩阵'!$A${MATRIX_FIRST}:$A${MATRIX_LAST},A{r})", m["orders24"]),
        (f"=ROUND(M{r}/F{r},6)", pct6_ratio(m["orders24"], m["incremental_orders"])),
        (f"=1+COUNTIF($F${CAND_FIRST}:$F${CAND_LAST},\">\"&F{r})", 1 + sum(1 for x in metrics.values() if x["incremental_orders"] > m["incremental_orders"])),
    ]
    for col, val in enumerate(vals, 1):
        if col in {3, 4, 5, 6, 7, 11, 13, 15}:
            fmt = INT_FMT
        elif col in {8, 9, 10, 14}:
            fmt = PCT6_FMT
        elif col == 12:
            fmt = NUM2_FMT
        else:
            fmt = None
        put(ws_cov, r, col, val, fmt=fmt)
autowidth(ws_cov, [10, 12, 10, 14, 14, 14, 12, 12, 12, 12, 14, 16, 12, 12, 12])
wrap_all(ws_cov)

# ---- Sheet6 成本回收测算 ----
cost_header = ["候选编号", "候选城市", "增量覆盖订单", "需求面积sqm", "可租面积上限sqm", "面积可行标记",
               "年租金万元", "固定运营万元/年", "增量基线成本万元/年", "增量候选成本万元/年", "端到端成本差额万元/年",
               "年成本增量万元", "成本勾稽差", "转化收益万元/年", "年净收益万元", "净收益勾稽差",
               "启动投资万元", "投资回收期月", "回收期状态", "投资准入标记"]
for col, h in enumerate(cost_header, 1):
    put(ws_cost, 3, col, h, bold=True, fill=HDR_FILL)
ws_cost.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 成本增量与投资回收测算").font = TITLE_FONT
ws_cost.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cost_header))
for r, c in enumerate(CANDIDATES, CAND_FIRST):
    m = metrics[c["city"]]
    vals = [
        c["candidate_id"], c["city"],
        (f"='覆盖增量测算'!F{r}", m["incremental_orders"]),
        (f"=ROUNDUP(5200+0.16*C{r},-2)", m["required_area"]),
        (f"='候选城市输入'!D{r}", c["capacity"]),
        (f"=IF(D{r}<=E{r},1,0)", m["area_ok"]),
        (f"=ROUND(D{r}*'候选城市输入'!E{r}*12/10000,2)", m["annual_rent"]),
        (f"='候选城市输入'!F{r}", c["fixed_ops"]),
        (f"=ROUND(SUMIFS('候选城市节点矩阵'!$S${MATRIX_FIRST}:$S${MATRIX_LAST},'候选城市节点矩阵'!$A${MATRIX_FIRST}:$A${MATRIX_LAST},A{r})*12/10000,2)", m["annual_baseline_cost"]),
        (f"=ROUND(SUMIFS('候选城市节点矩阵'!$T${MATRIX_FIRST}:$T${MATRIX_LAST},'候选城市节点矩阵'!$A${MATRIX_FIRST}:$A${MATRIX_LAST},A{r})*12/10000,2)", m["annual_candidate_cost"]),
        (f"=ROUND(J{r}-I{r},2)", m["variable_delta"]),
        (f"=ROUND(G{r}+H{r}+K{r},2)", m["cost_increment"]),
        (f"=ROUND(L{r}-G{r}-H{r}-K{r},2)", m["cost_closure_diff"]),
        (f"=ROUND(SUMIFS('候选城市节点矩阵'!$U${MATRIX_FIRST}:$U${MATRIX_LAST},'候选城市节点矩阵'!$A${MATRIX_FIRST}:$A${MATRIX_LAST},A{r})*0.12*12/10000,2)", m["conversion_benefit"]),
        (f"=ROUND(N{r}-L{r},2)", m["net_benefit"]),
        (f"=ROUND(N{r}-L{r}-O{r},2)", m["net_closure_diff"]),
        (f"='候选城市输入'!K{r}", m["capex_total"]),
        (f"=IF(OR(O{r}<=0,Q{r}<=0),\"不可回收\",ROUND(Q{r}/O{r}*12,2))", m["payback"] if m["payback"] is not None else "不可回收"),
        (f"=IF(O{r}<=0,\"不可回收\",IF(R{r}=30,\"压线达标\",IF(R{r}<30,\"达标\",\"超期\")))", m["payback_status"]),
        (f"=IF(AND(F{r}=1,O{r}>0,R{r}<=30),1,0)", m["eligible"]),
    ]
    for col, val in enumerate(vals, 1):
        if col in {3, 4, 5, 6, 20}:
            fmt = INT_FMT
        elif col in {7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18}:
            fmt = NUM2_FMT
        else:
            fmt = None
        put(ws_cost, r, col, val, fmt=fmt)
autowidth(ws_cost, [10, 12, 14, 12, 14, 12, 12, 14, 16, 16, 16, 14, 12, 14, 14, 12, 12, 12, 12, 12])
wrap_all(ws_cost)

# ---- Sheet7 加权评分卡 ----
score_header = ["候选编号", "候选城市", "增量覆盖率", "需求覆盖得分", "租金元/sqm/月", "租金得分",
                "增量加权时效H未舍入", "时效得分", "3PL资源得分", "综合得分", "综合得分并列数", "投资准入标记",
                "资格筛选", "决胜序位", "选址结果", "同分决胜触发", "决胜路径"]
for col, h in enumerate(score_header, 1):
    put(ws_score, 3, col, h, bold=True, fill=HDR_FILL)
ws_score.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 候选城市加权评分卡").font = TITLE_FONT
ws_score.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(score_header))

def rank_formula(r):
    return ("=IF(L{r}=0,99,1+"
            "COUNTIFS($L$4:$L$9,1,$J$4:$J$9,\">\"&J{r})+"
            "COUNTIFS($L$4:$L$9,1,$J$4:$J$9,J{r},$D$4:$D$9,\">\"&D{r})+"
            "COUNTIFS($L$4:$L$9,1,$J$4:$J$9,J{r},$D$4:$D$9,D{r},'成本回收测算'!$L$4:$L$9,\"<\"&'成本回收测算'!L{r})+"
            "COUNTIFS($L$4:$L$9,1,$J$4:$J$9,J{r},$D$4:$D$9,D{r},'成本回收测算'!$L$4:$L$9,'成本回收测算'!L{r},$I$4:$I$9,\">\"&I{r})+"
            "COUNTIFS($L$4:$L$9,1,$J$4:$J$9,J{r},$D$4:$D$9,D{r},'成本回收测算'!$L$4:$L$9,'成本回收测算'!L{r},$I$4:$I$9,I{r},$A$4:$A$9,\"<\"&A{r})"
            ")").format(r=r)

for r, c in enumerate(CANDIDATES, CAND_FIRST):
    m = metrics[c["city"]]
    vals = [
        c["candidate_id"], c["city"],
        (f"='覆盖增量测算'!I{r}", m["inc_rate"]),
        (f"=ROUND('覆盖增量测算'!F{r}/MAX('覆盖增量测算'!$F${CAND_FIRST}:$F${CAND_LAST})*100,6)", m["demand_score"]),
        (f"='候选城市输入'!E{r}", c["rent"]),
        (f"=ROUND(MAX(0,MIN(100,(55-E{r})/(55-25)*100)),6)", m["rent_score"]),
        (f"=SUMIFS('候选城市节点矩阵'!$V${MATRIX_FIRST}:$V${MATRIX_LAST},'候选城市节点矩阵'!$A${MATRIX_FIRST}:$A${MATRIX_LAST},A{r})/'覆盖增量测算'!F{r}", m["avg_time_raw"]),
        (f"=ROUND(MAX(0,MIN(100,(60-G{r})/36*100)),6)", m["time_score"]),
        (f"='候选城市输入'!L{r}", c["resource_score"]),
        (f"=ROUND(D{r}*0.4+F{r}*0.25+H{r}*0.2+I{r}*0.15,2)", m["composite"]),
        (f"=COUNTIF($J${CAND_FIRST}:$J${CAND_LAST},J{r})", m["tie_count"]),
        (f"='成本回收测算'!T{r}", m["eligible"]),
        (f"=IF(L{r}=1,\"入围\",\"未入围\")", "入围" if m["eligible"] else "未入围"),
        (rank_formula(r), m["decision_rank"]),
        (f"=IF(N{r}=1,\"推荐\",IF(AND(L{r}=1,N{r}<=3),\"备选\",\"未入围\"))", m["decision_result"]),
        (f"=IF(K{r}>1,\"是\",\"否\")", "是" if m["tie_count"] > 1 else "否"),
        (f"=IF(L{r}=0,\"投资准入未通过\",IF(K{r}>1,\"同分决胜\",\"无同分\"))", m["tiebreak_path"]),
    ]
    for col, val in enumerate(vals, 1):
        if col in {3}:
            fmt = PCT6_FMT
        elif col in {4, 6, 7, 8, 10}:
            fmt = NUM6_FMT if col in {4, 6, 7, 8} else NUM2_FMT
        elif col in {5, 9}:
            fmt = NUM2_FMT
        elif col in {11, 12, 14}:
            fmt = INT_FMT
        else:
            fmt = None
        put(ws_score, r, col, val, fmt=fmt)
autowidth(ws_score, [10, 12, 12, 14, 14, 12, 18, 12, 12, 12, 14, 12, 10, 10, 10, 12, 18])
wrap_all(ws_score)

# ---- Sheet8 边界判例库 ----
case_header = ["判例编号", "判例类型", "涉及对象", "输入事实", "规则处理", "量化结果", "选址含义"]
for col, h in enumerate(case_header, 1):
    put(ws_case, 3, col, h, bold=True, fill=HDR_FILL)
ws_case.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 边界判例库").font = TITLE_FONT
ws_case.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(case_header))
cd = metrics["成都"]
cq = metrics["重庆"]
wh = metrics["武汉"]
case_rows = [
    ["CASE-01", "评分同分决胜", "成都 vs 重庆",
     f"综合得分均为{cd['composite']:.2f}分；成都需求覆盖得分{cd['demand_score']:.6f}，重庆{cq['demand_score']:.6f}",
     "第一决胜规则为需求覆盖得分高者", f"成都{cd['demand_score']:.6f} > 重庆{cq['demand_score']:.6f}",
     "同分不得抽签或按城市偏好处理；成都列推荐，重庆列备选"],
    ["CASE-02", "回收期压线", "成都",
     f"启动投资{money_text(cd['capex_total'])}万元，年净收益{money_text(cd['net_benefit'])}万元",
     "回收期保留2位后等于30.00个月为压线达标", f"{money_text(cd['payback'])}个月，等于30.00个月上限",
     "准入通过但必须在投资评审中做敏感性提示"],
    ["CASE-03", "覆盖重叠抵扣", "武汉",
     f"原始覆盖{wh['raw_orders']:,}单，其中武汉/长沙/郑州等{wh['overlap_orders']:,}单已被基线48h覆盖",
     "重叠订单不得计为新增覆盖", f"增量覆盖仅{wh['incremental_orders']:,}单，重叠抵扣率{q6(D(wh['overlap_orders']) * D(100) / D(wh['raw_orders'])):.6f}%",
     "不得用原始覆盖订单包装武汉方案收益"],
    ["CASE-04", "覆盖重叠抵扣", "成都",
     f"原始覆盖{cd['raw_orders']:,}单，贵阳3,900单已被广州黄埔仓47h覆盖",
     "原始覆盖=增量覆盖+重叠抵扣", f"增量覆盖{cd['incremental_orders']:,}单，重叠抵扣{cd['overlap_orders']:,}单，勾稽差0",
     "推荐方案的覆盖增量仍可审计复核"],
    ["CASE-05", "48小时边界", "成都-大理 / 成都-宜昌",
     "成都-大理47h，成都-宜昌52h；48h整才计入，超过48h不计入",
     "按端到端小时整数判定，不四舍五入", "大理计入原始与增量覆盖；宜昌不计入成都覆盖",
     "边界城市必须逐线路判定，不能用城市圈经验替代"],
    ["CASE-06", "互斥候选", "6个候选城市",
     "候选城市是互斥选址方案", "覆盖、成本和投资指标按城市分别计算", "不得把6个城市指标横向相加",
     "总览只引用推荐/备选城市，输出不构成多仓组合建议"],
    ["CASE-07", "投资准入", "昆明/武汉/长沙/郑州",
     "年净收益均小于或等于0", "净收益≤0输出不可回收且投资准入为0", "4个城市未入围",
     "低租金或高资源不能替代投资准入"],
]
for r, row in enumerate(case_rows, 4):
    for col, val in enumerate(row, 1):
        put(ws_case, r, col, val)
autowidth(ws_case, [10, 16, 24, 72, 46, 56, 58])
wrap_all(ws_case)

# ---- Sheet9 选址报告与动作 ----
report_rows = [
    ["推荐结论", f"推荐成都作为西南/华中新增区域仓首选；重庆为备选。成都与重庆综合得分均为{cd['composite']:.2f}分，按需求覆盖得分决胜，成都{cd['demand_score']:.6f}高于重庆{cq['demand_score']:.6f}。", "加权评分卡/边界判例库"],
    ["覆盖结论", f"目标区域月订单{TOTAL_ORDERS:,}单，基线48h覆盖{BASELINE_COVERED_ORDERS:,}单，未覆盖{BASELINE_UNCOVERED_ORDERS:,}单。成都原始覆盖{cd['raw_orders']:,}单，扣除重叠{cd['overlap_orders']:,}单后增量覆盖{cd['incremental_orders']:,}单，增量覆盖率{q6(D(cd['incremental_orders']) * D(100) / D(TOTAL_ORDERS)):.6f}%；推荐后48h覆盖{POST_OPEN_COVERED_ORDERS:,}单，覆盖率{q6(D(POST_OPEN_COVERED_ORDERS) * D(100) / D(TOTAL_ORDERS)):.6f}%，仍未覆盖{POST_OPEN_UNCOVERED_ORDERS:,}单。", "覆盖增量测算"],
    ["成本结论", f"成都年租金{money_text(cd['annual_rent'])}万元、固定运营{money_text(cd['fixed_ops'])}万元、端到端成本差额{money_text(cd['variable_delta'])}万元，年成本增量{money_text(cd['cost_increment'])}万元，成本勾稽差0.00万元。", "成本回收测算"],
    ["回收结论", f"成都转化收益{money_text(cd['conversion_benefit'])}万元/年，年净收益{money_text(cd['net_benefit'])}万元/年，启动投资{money_text(cd['capex_total'])}万元，投资回收期{money_text(cd['payback'])}个月，恰为30.00个月压线达标。", "成本回收测算"],
    ["备选方案", f"重庆综合得分同为{cq['composite']:.2f}分，增量覆盖{cq['incremental_orders']:,}单，年成本增量{money_text(cq['cost_increment'])}万元，回收期{money_text(cq['payback'])}个月；若成都仓源锁价或消防审批失败，重庆为第一备选。", "加权评分卡/成本回收测算"],
    ["不入围原因", "昆明、武汉、长沙、郑州年净收益均小于或等于0，输出不可回收且投资准入未通过；武汉虽原始覆盖最高，但重叠抵扣最大，不能用原始覆盖申报新增收益。", "成本回收测算/边界判例库"],
    ["实施动作", "先锁成都高标仓90天报价和消防条件；完成3PL母婴类目操作审计；将成都-大理47h、成都-昆明46h等压48h线路纳入试运行监控；上线前复核48h覆盖口径。", "选址报告与动作"],
    ["敏感性治理", "成都回收期恰压线，投资评审必须要求租金、增量订单、转化改善三项敏感性；若转化改善低于12%或租金上调超过锁定报价，需重新测算并与重庆备选方案比较。", "边界判例库/成本回收测算"],
]
write_table(ws_report, 1, ["报告主题", "结论与动作", "依据位置"], report_rows,
            widths=[18, 128, 38], title=f"{ENTITY} · {BATCH} 区域仓选址报告与后续动作",
            notes=[f"出具主体：{LEGAL_ENTITY}供应链与履约网络规划组；数据冻结{SNAPSHOT_DATE.isoformat()}，评审日{DECISION_DATE.isoformat()}。"])

# ---- Sheet1 选址结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 区域仓选址结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
rank1_match = "MATCH(1,'加权评分卡'!$N$4:$N$9,0)"
rank2_match = "MATCH(2,'加权评分卡'!$N$4:$N$9,0)"
summary_rows = [
    ("目标区域月订单总量", ("='需求节点基线'!E22", TOTAL_ORDERS), "单/月", "西南/华中18个需求节点2026-04已支付订单"),
    ("基线48h覆盖订单", ("='需求节点基线'!K22", BASELINE_COVERED_ORDERS), "单/月", "现有仓网在48h内已经覆盖的订单"),
    ("基线未覆盖订单", ("=B4-B5", BASELINE_UNCOVERED_ORDERS), "单/月", "新增区域仓可争取的真实增量池"),
    ("基线覆盖率", ("=ROUND(B5/B4,6)", pct6_ratio(BASELINE_COVERED_ORDERS, TOTAL_ORDERS)), "比例", "基线48h覆盖订单/目标区域月订单总量"),
    ("候选城市数", ("=COUNTA('候选城市输入'!$B$4:$B$9)", len(CANDIDATES)), "个", "成都、重庆、昆明、武汉、长沙、郑州"),
    ("需求节点数", ("=COUNTA('需求节点基线'!$A$4:$A$21)", len(NODES)), "个", "西南9个、华中9个"),
    ("矩阵明细行数", ("=COUNTA('候选城市节点矩阵'!$A$4:$A$111)", len(matrix_rows)), "行", "候选城市×需求节点矩阵"),
    ("矩阵计数闭合", ("=IF(B10=B8*B9,\"闭合\",\"不闭合\")", "闭合"), "校验", "矩阵行数=候选城市数×需求节点数"),
    ("原始覆盖最高订单", ("=MAX('覆盖增量测算'!$D$4:$D$9)", max(m["raw_orders"] for m in metrics.values())), "单/月", "互斥候选中的最高原始覆盖，不得直接当增量"),
    ("增量覆盖最高订单", ("=MAX('覆盖增量测算'!$F$4:$F$9)", MAX_INCREMENTAL), "单/月", "互斥候选中的最高增量覆盖"),
    ("增量覆盖最高率", ("=MAX('覆盖增量测算'!$I$4:$I$9)", max(m["inc_rate"] for m in metrics.values())), "比例", "最高增量覆盖订单/目标区域月订单总量"),
    ("重叠抵扣最高订单", ("=MAX('覆盖增量测算'!$E$4:$E$9)", max(m["overlap_orders"] for m in metrics.values())), "单/月", "候选覆盖但基线已覆盖的最大重叠量"),
    ("重叠抵扣最高率", ("=MAX('覆盖增量测算'!$J$4:$J$9)", max(m["overlap_rate"] for m in metrics.values())), "比例", "重叠抵扣订单/原始覆盖订单"),
    ("推荐城市", (f"=INDEX('加权评分卡'!$B$4:$B$9,{rank1_match})", recommended["city"]), "城市", "投资准入后按综合得分与决胜规则排序第1"),
    ("推荐城市增量覆盖订单", (f"=INDEX('覆盖增量测算'!$F$4:$F$9,{rank1_match})", recommended["incremental_orders"]), "单/月", "推荐城市扣除重叠后的新增覆盖"),
    ("推荐城市重叠抵扣订单", (f"=INDEX('覆盖增量测算'!$E$4:$E$9,{rank1_match})", recommended["overlap_orders"]), "单/月", "推荐城市原始覆盖中已被基线覆盖的部分"),
    ("推荐城市增量覆盖率", (f"=INDEX('覆盖增量测算'!$I$4:$I$9,{rank1_match})", recommended["inc_rate"]), "比例", "推荐城市增量覆盖/目标区域订单"),
    ("推荐城市年成本增量", (f"=INDEX('成本回收测算'!$L$4:$L$9,{rank1_match})", recommended["cost_increment"]), "万元/年", "年租金+固定运营+端到端成本差额"),
    ("推荐城市转化收益", (f"=INDEX('成本回收测算'!$N$4:$N$9,{rank1_match})", recommended["conversion_benefit"]), "万元/年", "增量订单贡献池×12%转化改善年化"),
    ("推荐城市年净收益", (f"=INDEX('成本回收测算'!$O$4:$O$9,{rank1_match})", recommended["net_benefit"]), "万元/年", "转化收益-年成本增量"),
    ("推荐城市启动投资", (f"=INDEX('成本回收测算'!$Q$4:$Q$9,{rank1_match})", recommended["capex_total"]), "万元", "装修+设备+系统+启动储备"),
    ("推荐城市投资回收期", (f"=INDEX('成本回收测算'!$R$4:$R$9,{rank1_match})", recommended["payback"]), "月", "启动投资/年净收益×12，30.00个月压线达标"),
    ("回收期压线城市数", ("=COUNTIF('成本回收测算'!$R$4:$R$9,30)", sum(1 for m in metrics.values() if m["payback"] == PAYBACK_THRESHOLD)), "个", "回收期恰为30.00个月的候选城市"),
    ("推荐城市综合得分", (f"=INDEX('加权评分卡'!$J$4:$J$9,{rank1_match})", recommended["composite"]), "分", "需求覆盖40%+租金25%+时效20%+3PL资源15%"),
    ("同分城市数", ("=COUNTIF('加权评分卡'!$J$4:$J$9,B27)", recommended["tie_count"]), "个", "综合得分保留2位后与推荐城市相同的候选数"),
    ("同分决胜触发", ("=IF(B28>1,\"是\",\"否\")", "是"), "判定", "推荐城市综合得分存在并列"),
    ("推荐城市需求覆盖得分", (f"=INDEX('加权评分卡'!$D$4:$D$9,{rank1_match})", recommended["demand_score"]), "分", "同分第一决胜项"),
    ("备选城市", (f"=INDEX('加权评分卡'!$B$4:$B$9,{rank2_match})", backup["city"]), "城市", "投资准入后决胜序位第2"),
    ("备选城市投资回收期", (f"=INDEX('成本回收测算'!$R$4:$R$9,{rank2_match})", backup["payback"]), "月", "备选城市投资回收期"),
    ("投资准入城市数", ("=SUM('成本回收测算'!$T$4:$T$9)", sum(m["eligible"] for m in metrics.values())), "个", "面积可行、年净收益>0且回收期≤30.00个月"),
    ("结果计数闭合", ("=IF(B8=COUNTIF('加权评分卡'!$O$4:$O$9,\"推荐\")+COUNTIF('加权评分卡'!$O$4:$O$9,\"备选\")+COUNTIF('加权评分卡'!$O$4:$O$9,\"未入围\"),\"闭合\",\"不闭合\")", "闭合"), "校验", "推荐+备选+未入围=候选城市数"),
    ("成本勾稽差合计", ("=SUM('成本回收测算'!$M$4:$M$9)", sum(m["cost_closure_diff"] for m in metrics.values())), "万元", "各候选城市年成本增量分项勾稽差之和"),
    ("净收益勾稽差合计", ("=SUM('成本回收测算'!$P$4:$P$9)", sum(m["net_closure_diff"] for m in metrics.values())), "万元", "各候选城市净收益勾稽差之和"),
    ("金额勾稽总差", ("=ROUND(B35+B36,2)", Decimal("0.00")), "万元", "成本勾稽差+净收益勾稽差，必须为0.00"),
    ("金额勾稽状态", ("=IF(B37=0,\"闭合\",\"不闭合\")", "闭合"), "校验", "金额勾稽总差为0.00时闭合"),
    ("推荐后48h覆盖订单", ("=B5+B18", POST_OPEN_COVERED_ORDERS), "单/月", "基线48h覆盖订单+推荐城市增量覆盖订单；重叠订单不重复计入"),
    ("推荐后覆盖率", ("=ROUND(B39/B4,6)", pct6_ratio(POST_OPEN_COVERED_ORDERS, TOTAL_ORDERS)), "比例", "推荐后48h覆盖订单/目标区域月订单总量"),
    ("推荐后仍未覆盖订单", ("=B4-B39", POST_OPEN_UNCOVERED_ORDERS), "单/月", "新增仓后仍需后续网络规划覆盖的订单"),
]
for col, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, col, h, bold=True, fill=HDR_FILL)
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and ri in {4, 5, 6, 8, 9, 10, 12, 13, 15, 18, 19, 26, 28, 33, 39, 41}:
            fmt = INT_FMT
        elif col == 2 and ri in {7, 14, 16, 20, 40}:
            fmt = PCT6_FMT
        elif col == 2 and ri in {21, 22, 23, 24, 25, 27, 30, 32, 35, 36, 37}:
            fmt = NUM2_FMT if ri != 30 else NUM6_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [28, 18, 12, 94])
wrap_all(ws)

# 保存并验证公式缓存
deliverable_name = f"{ENTITY}_2026Q2西南华中区域仓选址评估报告.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
expected_cache = save_with_cache(wb, deliverable_path)
formula_errors = verify_formula_cache(deliverable_path, expected_cache)
assert not formula_errors, formula_errors[:8]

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


def dcell(v):
    return D(str(v))


def validate_deliverable_semantics(path):
    """独立回读交付物缓存，复算覆盖、成本、评分、决胜与勾稽。"""
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    wbf = openpyxl.load_workbook(path, data_only=False, read_only=True)
    wsn = wbv["需求节点基线"]
    wsm = wbv["候选城市节点矩阵"]
    wscov = wbv["覆盖增量测算"]
    wscost = wbv["成本回收测算"]
    wsscore = wbv["加权评分卡"]
    wssum = wbv["选址结论总览"]

    if int(wsn["E22"].value) != TOTAL_ORDERS or int(wsn["K22"].value) != BASELINE_COVERED_ORDERS:
        errors.append("需求节点基线合计缓存错误")
    for r in range(MATRIX_FIRST, MATRIX_LAST + 1):
        cid = wsm.cell(r, 1).value
        nid = wsm.cell(r, 3).value
        expected = next(x for x in matrix_rows if x["candidate_id"] == cid and x["node_id"] == nid)
        checks = [(12, "raw_flag"), (13, "base_flag"), (14, "inc_flag"), (15, "overlap_flag"),
                  (16, "raw_orders"), (17, "inc_orders"), (18, "overlap_orders"), (23, "orders24")]
        for col, key in checks:
            if int(wsm.cell(r, col).value) != expected[key]:
                errors.append(f"矩阵{cid}/{nid} {key}缓存错误")
        for col, key in [(19, "baseline_cost_month"), (20, "candidate_cost_month"), (21, "contribution_pool_month"), (22, "weighted_hours")]:
            if abs(float(wsm.cell(r, col).value) - float(expected[key])) > 0.01:
                errors.append(f"矩阵{cid}/{nid} {key}缓存错误")

    for r, c in enumerate(CANDIDATES, CAND_FIRST):
        m = metrics[c["city"]]
        cov_expect = [(4, "raw_orders"), (5, "overlap_orders"), (6, "incremental_orders"), (11, "incremental_nodes"), (13, "orders24")]
        for col, key in cov_expect:
            if int(wscov.cell(r, col).value) != m[key]:
                errors.append(f"覆盖{c['city']} {key}错误")
        if int(wscov.cell(r, 7).value) != 0:
            errors.append(f"覆盖{c['city']}勾稽差非0")
        for col, key in [(8, "raw_rate"), (9, "inc_rate"), (10, "overlap_rate"), (12, "avg_time")]:
            if abs(float(wscov.cell(r, col).value) - float(m[key])) > 1e-6:
                errors.append(f"覆盖{c['city']} {key}错误")

        cost_expect = [(3, "incremental_orders"), (4, "required_area"), (6, "area_ok"), (7, "annual_rent"),
                       (9, "annual_baseline_cost"), (10, "annual_candidate_cost"), (11, "variable_delta"),
                       (12, "cost_increment"), (13, "cost_closure_diff"), (14, "conversion_benefit"),
                       (15, "net_benefit"), (16, "net_closure_diff"), (17, "capex_total"), (20, "eligible")]
        for col, key in cost_expect:
            actual = wscost.cell(r, col).value
            if abs(float(actual) - float(m[key])) > 0.011:
                errors.append(f"成本{c['city']} {key}错误: {actual!r} != {m[key]!r}")
        if m["payback"] is None:
            if wscost.cell(r, 18).value != "不可回收":
                errors.append(f"成本{c['city']}不可回收缓存错误")
        elif abs(float(wscost.cell(r, 18).value) - float(m["payback"])) > 0.011:
            errors.append(f"成本{c['city']}回收期错误")
        if wscost.cell(r, 19).value != m["payback_status"]:
            errors.append(f"成本{c['city']}回收期状态错误")

        score_expect = [(4, "demand_score"), (6, "rent_score"), (8, "time_score"), (10, "composite"),
                        (11, "tie_count"), (12, "eligible"), (14, "decision_rank")]
        for col, key in score_expect:
            actual = wsscore.cell(r, col).value
            if abs(float(actual) - float(m[key])) > 1e-6:
                errors.append(f"评分{c['city']} {key}错误: {actual!r} != {m[key]!r}")
        if abs(float(wsscore.cell(r, 7).value) - float(m["avg_time_raw"])) > 1e-6:
            errors.append(f"评分{c['city']}未舍入时效错误")
        if wsscore.cell(r, 15).value != m["decision_result"]:
            errors.append(f"评分{c['city']}选址结果错误")
        if wsscore.cell(r, 17).value != m["tiebreak_path"]:
            errors.append(f"评分{c['city']}决胜路径错误")

    summary_expect = {
        "B4": TOTAL_ORDERS, "B5": BASELINE_COVERED_ORDERS, "B6": BASELINE_UNCOVERED_ORDERS,
        "B8": len(CANDIDATES), "B9": len(NODES), "B10": len(matrix_rows),
        "B13": MAX_INCREMENTAL, "B18": recommended["incremental_orders"],
        "B21": recommended["cost_increment"], "B22": recommended["conversion_benefit"],
        "B23": recommended["net_benefit"], "B24": recommended["capex_total"], "B25": recommended["payback"],
        "B27": recommended["composite"], "B28": recommended["tie_count"], "B35": Decimal("0.00"),
        "B36": Decimal("0.00"), "B37": Decimal("0.00"),
        "B39": POST_OPEN_COVERED_ORDERS, "B40": pct6_ratio(POST_OPEN_COVERED_ORDERS, TOTAL_ORDERS),
        "B41": POST_OPEN_UNCOVERED_ORDERS,
    }
    for coord, exp in summary_expect.items():
        if abs(float(wssum[coord].value) - float(exp)) > 1e-6:
            errors.append(f"总览{coord}复算错误: {wssum[coord].value!r} != {exp!r}")
    for coord, exp in {"B11": "闭合", "B17": recommended["city"], "B29": "是", "B31": backup["city"],
                       "B34": "闭合", "B38": "闭合"}.items():
        if wssum[coord].value != exp:
            errors.append(f"总览{coord}文本缓存错误")
    key_formulas = {
        ("选址结论总览", "B34"): "=IF(B8=COUNTIF('加权评分卡'!$O$4:$O$9,\"推荐\")+COUNTIF('加权评分卡'!$O$4:$O$9,\"备选\")+COUNTIF('加权评分卡'!$O$4:$O$9,\"未入围\"),\"闭合\",\"不闭合\")",
        ("选址结论总览", "B37"): "=ROUND(B35+B36,2)",
        ("成本回收测算", "L4"): "=ROUND(G4+H4+K4,2)",
        ("成本回收测算", "R4"): "=IF(OR(O4<=0,Q4<=0),\"不可回收\",ROUND(Q4/O4*12,2))",
    }
    for (sheet, coord), formula in key_formulas.items():
        if wbf[sheet][coord].value != formula:
            errors.append(f"{sheet}!{coord}关键公式漂移: {wbf[sheet][coord].value!r}")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:12]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 九、附件公式误存扫描、核心统计、spec/TASK/docs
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

region_counts = Counter(n["region"] for n in NODES)
candidate_region_counts = Counter(c["region"] for c in CANDIDATES)
decision_counts = Counter(m["decision_result"] for m in metrics.values())
payback_status_counts = Counter(m["payback_status"] for m in metrics.values())
assert sum(region_counts.values()) == len(NODES)
assert sum(candidate_region_counts.values()) == len(CANDIDATES)
assert sum(decision_counts.values()) == len(CANDIDATES)
assert decision_counts["推荐"] == 1
assert all(m["raw_orders"] == m["incremental_orders"] + m["overlap_orders"] for m in metrics.values())
assert all(q2(m["cost_closure_diff"]) == Decimal("0.00") for m in metrics.values())
assert all(q2(m["net_closure_diff"]) == Decimal("0.00") for m in metrics.values())

TODAY = date.today().isoformat()

prompt = f"""你是{ENTITY}供应链与履约网络规划组履约网络规划专家。公司计划在西南/华中新增一个区域仓，需要基于2026-04订单快照、候选仓源、3PL线路报价和尽调证据，对成都、重庆、昆明、武汉、长沙、郑州6个候选城市做选址评估，并出具完整Excel报告。请仅依据附件01-05独立完成测算，不要使用外部资料。

必须完成的工作：
1. 建立18个西南/华中需求节点基线台账，核对月订单量、当前履约仓、当前端到端时效、当前端到端成本、订单贡献和现有仓网边界。
2. 按48小时服务承诺判定候选城市原始覆盖、基线覆盖、增量覆盖和重叠抵扣；候选覆盖且基线已覆盖的订单必须从原始覆盖中抵扣，原始覆盖=增量覆盖+重叠抵扣。
3. 对6个互斥候选城市实算增量覆盖订单、增量覆盖率、增量覆盖节点数、增量加权平均时效和24h增量订单；不得跨候选城市加总。
4. 按附件04规则实算需求面积、年租金、固定运营、端到端成本差额、年成本增量、转化收益、年净收益、启动投资和投资回收期；年成本增量=年租金+固定运营+端到端成本差额，金额勾稽差=0。
5. 按需求覆盖40%、租金25%、时效20%、3PL资源15%计算综合得分；综合得分保留2位后同分时，依次按需求覆盖得分、年成本增量低者、3PL资源得分、候选编号小者决胜。
6. 输出边界判例：评分同分决胜、投资回收期30.00个月压线、覆盖重叠抵扣、48小时边界、互斥候选不得加总、净收益≤0不可回收。
7. 输出一份Excel选址评估报告，至少包含选址结论总览、需求节点基线、候选城市输入、候选城市节点矩阵、覆盖增量测算、成本回收测算、加权评分卡、边界判例库、选址报告与动作。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；矩阵行数=6×18；每个候选城市原始覆盖=增量覆盖+重叠抵扣；推荐+备选+未入围=候选城市数；年成本增量与年净收益勾稽差均为0.00。比例保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中关键汇总、矩阵判定、覆盖增量、成本回收、评分排名和勾稽校验使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    "读取附件01需求节点、现有仓网和快照口径，建立18个需求节点索引，核对订单量、基线仓、时效、成本和订单贡献。",
    "读取附件02候选仓源与投资参数、附件03候选城市×节点时效成本矩阵、附件05 3PL尽调证据，建立6个候选城市输入台账。",
    "按48小时服务承诺逐条判定候选原始覆盖、基线覆盖、增量覆盖和重叠抵扣，完成6×18矩阵行级复算。",
    "按候选城市汇总原始覆盖、增量覆盖、重叠抵扣、增量覆盖率、加权时效和24h订单，验证原始覆盖=增量+重叠。",
    "按附件04公式计算需求面积、年租金、端到端成本差额、年成本增量、转化收益、年净收益、启动投资和回收期。",
    "按40/25/20/15权重计算四维得分和综合得分，执行投资准入与同分决胜，输出推荐、备选和未入围结果。",
    "复核评分同分、回收期30.00个月压线、覆盖重叠抵扣和48小时边界判例，完成计数闭合、金额勾稽和公式缓存校验。",
]

golden = f"""《{deliverable_name.replace('.xlsx', '')}》目标结论

一、推荐结论
推荐成都作为西南/华中新增区域仓首选，重庆为第一备选。成都与重庆综合得分均为{recommended['composite']:.2f}分，触发同分决胜；按第一决胜项需求覆盖得分，成都{recommended['demand_score']:.6f}高于重庆{backup['demand_score']:.6f}，因此成都排序第1，重庆排序第2。昆明、武汉、长沙、郑州投资准入未通过。

二、覆盖增量
目标区域18个需求节点月订单{TOTAL_ORDERS:,}单，现有仓网48h覆盖{BASELINE_COVERED_ORDERS:,}单，覆盖率{pct6_percent(BASELINE_COVERED_ORDERS, TOTAL_ORDERS)}，未覆盖{BASELINE_UNCOVERED_ORDERS:,}单。成都原始覆盖{recommended['raw_orders']:,}单，扣除已被基线覆盖的{recommended['overlap_orders']:,}单后，增量覆盖{recommended['incremental_orders']:,}单，增量覆盖率{pct6_percent(recommended['incremental_orders'], TOTAL_ORDERS)}；推荐后48h覆盖{POST_OPEN_COVERED_ORDERS:,}单，覆盖率{pct6_percent(POST_OPEN_COVERED_ORDERS, TOTAL_ORDERS)}，仍未覆盖{POST_OPEN_UNCOVERED_ORDERS:,}单。重庆增量覆盖{backup['incremental_orders']:,}单，增量覆盖率{pct6_percent(backup['incremental_orders'], TOTAL_ORDERS)}。

三、覆盖重叠抵扣判例
武汉原始覆盖{metrics['武汉']['raw_orders']:,}单，为6个候选中最高，但其中{metrics['武汉']['overlap_orders']:,}单已被现有仓网48h覆盖，重叠抵扣率{pct6_percent(metrics['武汉']['overlap_orders'], metrics['武汉']['raw_orders'])}，增量覆盖只有{metrics['武汉']['incremental_orders']:,}单。该判例说明原始覆盖不能直接申报为新增覆盖。成都同样扣除贵阳3,900单重叠，覆盖勾稽差为0。

四、成本增量与回收期
成都需求面积{recommended['required_area']:,}sqm，年租金{money_text(recommended['annual_rent'])}万元，固定运营{money_text(recommended['fixed_ops'])}万元/年，端到端成本差额{money_text(recommended['variable_delta'])}万元/年，年成本增量{money_text(recommended['cost_increment'])}万元/年，成本勾稽差0.00万元。成都转化收益{money_text(recommended['conversion_benefit'])}万元/年，年净收益{money_text(recommended['net_benefit'])}万元/年，启动投资{money_text(recommended['capex_total'])}万元，投资回收期{money_text(recommended['payback'])}个月，恰为30.00个月压线达标。重庆年成本增量{money_text(backup['cost_increment'])}万元/年，年净收益{money_text(backup['net_benefit'])}万元/年，回收期{money_text(backup['payback'])}个月，为第一备选。

五、评分与投资准入
成都需求覆盖得分{recommended['demand_score']:.6f}、租金得分{recommended['rent_score']:.6f}、时效得分{recommended['time_score']:.6f}、3PL资源得分{recommended['resource_score']:.2f}，综合{recommended['composite']:.2f}分。重庆需求覆盖得分{backup['demand_score']:.6f}、租金得分{backup['rent_score']:.6f}、时效得分{backup['time_score']:.6f}、3PL资源得分{backup['resource_score']:.2f}，综合{backup['composite']:.2f}分。投资准入城市共2个，推荐1个、备选1个、未入围4个，计数闭合。

六、边界与风险
48小时整计入覆盖，49小时及以上不计入；成都-大理47h计入覆盖，成都-宜昌52h不计入。30.00个月回收期压线达标，但成都方案必须做租金、增量订单和转化改善敏感性复核。若成都仓源锁价或消防审批失败，切换重庆备选方案重新确认投资评审。

七、交付物说明
交付物为《{deliverable_name}》，包含选址结论总览、需求节点基线、候选城市输入、候选城市节点矩阵、覆盖增量测算、成本回收测算、加权评分卡、边界判例库、选址报告与动作9张工作表。关键汇总、矩阵判定、覆盖增量、成本回收、评分排名和勾稽校验均使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["需求范围与基线索引完整性",
     f"正确识别西南/华中18个需求节点、月订单总量{TOTAL_ORDERS:,}单、现有仓网48h覆盖{BASELINE_COVERED_ORDERS:,}单、未覆盖{BASELINE_UNCOVERED_ORDERS:,}单；逐节点使用节点编号、城市、省份、区域、当前履约仓、时效、成本和贡献建立索引，无遗漏、无重复、无串项。",
     "新增仓选址的第一步是锁定真实需求池和基线服务状态；节点池或基线仓错误会使覆盖增量、成本差额和投资回收全部失真。",
     "附件01「需求节点台账」「现有仓网台账」「快照与口径节点」；交付物「需求节点基线」A-K列。",
     f"节点数18；月订单总量{TOTAL_ORDERS:,}；基线覆盖{BASELINE_COVERED_ORDERS:,}；基线未覆盖{BASELINE_UNCOVERED_ORDERS:,}；三者勾稽差0。",
     "区域划分可按题面西南/华中口径执行；需求节点只代表现有母婴订单需求，不得自行增删城市。",
     "漏掉需求节点、把候选城市当需求节点、把订单快照月当全年订单、未区分基线覆盖与未覆盖。"],
    ["候选城市与输入参数完整性",
     "正确建立成都、重庆、昆明、武汉、长沙、郑州6个互斥候选城市输入台账，逐项使用可租面积、租金、固定运营、装修投入、设备投入、系统投入、启动储备、3PL报价商数、全国型3PL数和峰值产能。",
     "候选输入是互斥方案测算的共同边界；把投入分项、租金或资源证据串城市，会直接改变成本增量、评分和推荐结论。",
     "附件02「候选仓源参数」「仓源约束说明」「候选城市基本面」、附件05「3PL尽调评分」；交付物「候选城市输入」。",
     "候选城市数6；候选城市×需求节点矩阵108行；每个候选18行；投入分项不得缺少。",
     "候选仓型均为3PL semi-custom；投入分项可因城市不同而不同，但不得把附件未给的折旧或融资成本纳入本题。",
     "漏算启动储备、把可租面积上限当需求面积、把3PL资源评分当综合得分、跨候选加总互斥方案。"],
    ["覆盖增量与重叠抵扣复算",
     f"正确按48h口径计算每个候选城市原始覆盖、增量覆盖和重叠抵扣；成都原始覆盖{recommended['raw_orders']:,}单、重叠抵扣{recommended['overlap_orders']:,}单、增量覆盖{recommended['incremental_orders']:,}单，推荐后48h覆盖{POST_OPEN_COVERED_ORDERS:,}单；武汉原始覆盖{metrics['武汉']['raw_orders']:,}单、重叠抵扣{metrics['武汉']['overlap_orders']:,}单、增量覆盖{metrics['武汉']['incremental_orders']:,}单；每个候选原始覆盖=增量覆盖+重叠抵扣。",
     "新开仓选址最易高估收益的错误是把现有仓已覆盖订单重复计为新增覆盖；重叠抵扣是增量选址与存量重分配的核心边界。",
     "附件01「需求节点台账」、附件03「时效成本矩阵」、附件04「覆盖与重叠规则」；交付物「候选城市节点矩阵」「覆盖增量测算」。",
     f"目标订单{TOTAL_ORDERS:,}单；成都增量覆盖率{pct6_percent(recommended['incremental_orders'], TOTAL_ORDERS)}；推荐后覆盖率{pct6_percent(POST_OPEN_COVERED_ORDERS, TOTAL_ORDERS)}；武汉重叠抵扣率{pct6_percent(metrics['武汉']['overlap_orders'], metrics['武汉']['raw_orders'])}；覆盖勾稽差均为0。",
     "48小时整计入覆盖；超过48小时即使只超1小时也不计入。重叠订单在基准方案中继续由现有仓履约，不参与新增收益。",
     "把原始覆盖当增量覆盖、漏扣贵阳/武汉/长沙/郑州等已覆盖订单、把48h四舍五入、跨候选城市加总覆盖。"],
    ["成本增量分项实算与勾稽",
     f"正确实算推荐城市成都需求面积{recommended['required_area']:,}sqm、年租金{money_text(recommended['annual_rent'])}万元、固定运营{money_text(recommended['fixed_ops'])}万元、端到端成本差额{money_text(recommended['variable_delta'])}万元、年成本增量{money_text(recommended['cost_increment'])}万元；重庆年成本增量{money_text(backup['cost_increment'])}万元；所有候选成本勾稽差为0.00万元。",
     "年成本增量必须同时看见新增仓固定成本和端到端成本节约；只看租金会高估成本，只看运输节约会低估开仓投入。",
     "附件02「候选仓源参数」「仓源约束说明」、附件03「时效成本矩阵」、附件04「成本回收规则」；交付物「成本回收测算」A-M列。",
     f"成都成本勾稽：{money_text(recommended['annual_rent'])}+{money_text(recommended['fixed_ops'])}+({money_text(recommended['variable_delta'])})={money_text(recommended['cost_increment'])}；金额容差0.01万元，勾稽差0.00。",
     "端到端成本差额为负数代表节约，应与租金和固定运营同式相加；候选城市互斥，成本不得横向加总。",
     "漏算租金或固定运营、把端到端节约当收益又重复抵减成本、单位元/万元混用、分项合计不等于年成本增量。"],
    ["转化收益、净收益与投资回收期",
     f"正确按增量订单贡献池×12%转化改善年化计算转化收益；成都转化收益{money_text(recommended['conversion_benefit'])}万元/年、年净收益{money_text(recommended['net_benefit'])}万元/年、启动投资{money_text(recommended['capex_total'])}万元、回收期{money_text(recommended['payback'])}个月；重庆回收期{money_text(backup['payback'])}个月；净收益≤0的候选输出不可回收。",
     "投资回收期是开仓财务准入的核心门槛；转化收益只应来自扣除重叠后的增量覆盖订单，不能来自全部原始覆盖。",
     "附件01「需求节点台账」、附件04「成本回收规则」；交付物「成本回收测算」N-T列、「边界判例库」。",
     f"成都净收益勾稽：{money_text(recommended['conversion_benefit'])}-{money_text(recommended['cost_increment'])}={money_text(recommended['net_benefit'])}；成都回收期30.00个月；金额容差0.01万元。",
     "回收期保留2位后等于30.00个月为压线达标；净收益≤0不得用负回收期或无限期伪装结果。",
     "用原始覆盖计算收益、漏乘12个月、回收期单位写成年、把30.00个月误判为超期、负净收益仍给回收期。"],
    ["四维评分模型正确性",
     f"正确按需求覆盖40%、租金25%、时效20%、3PL资源15%计算综合得分；成都四维得分为{recommended['demand_score']:.6f}/{recommended['rent_score']:.6f}/{recommended['time_score']:.6f}/{recommended['resource_score']:.2f}，综合{recommended['composite']:.2f}分；重庆四维得分为{backup['demand_score']:.6f}/{backup['rent_score']:.6f}/{backup['time_score']:.6f}/{backup['resource_score']:.2f}，综合{backup['composite']:.2f}分。",
     "多维评分用于比较候选城市相对优劣，但必须以可复算的覆盖、租金、时效和尽调输入为基础；权重或口径漂移会改变选址结论。",
     "附件04「权重与评分规则」、附件05「3PL尽调评分」；交付物「加权评分卡」A-J列。",
     "权重合计100%；需求覆盖得分以最大增量覆盖订单归一化；租金和时效得分截断0-100；综合得分ROUND_HALF_UP保留2位。",
     "时效得分使用增量订单加权平均时效的未舍入值参与计算，展示值可保留6位；3PL资源分直接使用附件05尽调评分。",
     "自行改变权重、用原始覆盖替代增量覆盖、用城市主观印象替代3PL评分、四舍五入后再算时效导致分数漂移。"],
    ["评分同分决胜边界",
     f"正确识别成都与重庆综合得分均为{recommended['composite']:.2f}分并触发同分决胜；按第一决胜项需求覆盖得分，成都{recommended['demand_score']:.6f}高于重庆{backup['demand_score']:.6f}，成都排序第1、重庆排序第2；不得抽签、按城市规模偏好或直接选租金低者。",
     "同分决胜检验评分模型是否有确定性治理规则；没有明确决胜顺序时，选址结论会被非量化偏好操纵。",
     "附件04「权重与评分规则」「边界判例规则」；交付物「加权评分卡」K-Q列、「边界判例库」CASE-01。",
     f"成都/重庆综合得分均{recommended['composite']:.2f}分；综合得分并列数均为2；成都需求覆盖得分{recommended['demand_score']:.6f}，重庆{backup['demand_score']:.6f}。",
     "只有综合得分保留2位后相同才触发同分决胜；若后续项目需求覆盖也相同，才继续比较年成本增量低者和3PL资源得分。",
     "把未舍入小差异当同分、同分后优先选租金低者、没有记录决胜路径、推荐和备选派序倒置。"],
    ["投资准入与回收期压线边界",
     f"正确执行面积可行、年净收益>0且回收期≤30.00个月的投资准入；成都回收期{money_text(recommended['payback'])}个月，恰为30.00个月压线达标；重庆{money_text(backup['payback'])}个月达标；昆明、武汉、长沙、郑州净收益≤0且输出不可回收，投资准入城市数2个。",
     "评分高不等于可投资；投资准入是独立于综合分的财务门槛，压线案例必须既不放行超期也不误杀恰达标。",
     "附件04「成本回收规则」「边界判例规则」；交付物「成本回收测算」R-T列、「加权评分卡」L-O列。",
     f"投资准入城市2个；推荐1个、备选1个、未入围4个；回收期压线城市1个；结果计数闭合。",
     "30.00个月整为压线达标但需敏感性提示；30.01个月及以上才超期；不可回收不参与回收期排名。",
     "把30.00个月误判超期、把不可回收写成0个月或负数、只看综合分不看准入、推荐/备选/未入围合计不等于6。"],
    ["选址建议、备选方案与实施动作",
     f"输出成都为推荐城市、重庆为第一备选，并说明成都增量覆盖{recommended['incremental_orders']:,}单、年成本增量{money_text(recommended['cost_increment'])}万元、回收期{money_text(recommended['payback'])}个月；同时给出仓源锁价、3PL审计、压48h线路监控、消防条件和敏感性复核动作。",
     "选址报告的价值在于形成可执行投资决策，而不是只给排名；推荐、备选和实施前置条件必须同源一致。",
     "交付物「选址结论总览」「边界判例库」「选址报告与动作」；附件02「仓源约束说明」、附件05「风险观察」。",
     f"推荐城市成都；备选城市重庆；投资准入城市2个；成都回收期30.00个月；实施动作不少于4项且与输入风险对应。",
     "实施动作可包括采购锁价、审计、消防、系统对接、试运行监控和敏感性复核，但不得把未评估的多仓组合写成既定结论。",
     "只写排名第一不给备选、把武汉原始覆盖最高当推荐依据、没有压线敏感性提示、建议内容脱离附件证据。"],
    ["新开仓增量选址与存量仓网整合区隔（加分项）",
     "在完成基础评估外，明确说明本题是新增区域仓的增量选址：只把基线未覆盖且候选可48h覆盖的订单计为增量收益，重叠订单继续由现有仓履约；不评估现有仓关停并转、订单强制重分配或仓网减量，并说明若进入存量整合需另建重分配模型。",
     "高质量履约网络规划必须区分增量开仓与存量整合两类决策；混用会把重叠覆盖、搬迁节约和关停成本混为一谈，导致投资口径错误。",
     "附件02「仓源约束说明」、附件04「覆盖与重叠规则」「边界判例规则」；交付物「边界判例库」CASE-06、「选址报告与动作」。",
     "至少明确3项区隔：重叠订单不迁仓、不计算关停节约、不做存量仓重分配；同时保持本题推荐结论不变。",
     "可以提出后续二期评估方向，但不得把本题的互斥单仓选址改写成多仓组合优化，也不得引入附件外成本假设。",
     "把本题做成关停并转方案、把现有仓重叠订单强制重分配、虚构多仓组合收益、没有说明增量/存量边界。"],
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
    "qualification": "10年以上母婴零售供应链管理、履约网络规划、仓配成本测算与3PL采购评估经验，主导过区域仓新增选址、仓网覆盖诊断、端到端时效成本矩阵、3PL资源尽调、投资回收期测算和供应链投资评审；熟悉需求覆盖归一化、租金/时效/资源加权评分、同分决胜、覆盖重叠抵扣和增量/存量仓网边界，能够把选址论证转化为可审计的Excel工作底稿。",
    "prompt": prompt,
    "attach_list": "附件01_区域需求基线履约台账.xlsx；附件02_候选城市仓源投资参数.xlsx；附件03_候选城市节点时效成本矩阵.xlsx；附件04_选址评分投资测算规则.xlsx；附件05_3PL资源尽调证据索引.xlsx",
    "long_attach1": "5份附件分别承载18个需求节点基线、现有仓网边界、6个候选城市仓源与投资参数、108条候选城市×节点时效成本报价、选址评分/覆盖/成本/回收规则、3PL资源尽调和风险证据。区域仓选址必须跨附件关联需求、基线覆盖、候选线路、仓源投资、3PL资源和明确规则，缺少任一附件都无法唯一复算覆盖增量、重叠抵扣、四维得分、年成本增量、投资回收期或同分决胜，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel区域仓选址评估报告，内含18个需求节点、6个候选城市、108行时效成本矩阵、覆盖增量与重叠抵扣、成本增量、转化收益、投资回收期、四维加权评分、同分决胜、边界判例和实施动作，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐线路矩阵、COUNTIFS/SUMIFS复核、金额勾稽和评分决胜证据链，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "履约网络规划专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

fmt_pct_total = pct6_percent(recommended["incremental_orders"], TOTAL_ORDERS)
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

{ENTITY} 供应链与履约网络规划组：计划在西南/华中新增一个区域仓，基于2026-04订单快照、18个需求节点、3个现有仓、6个候选城市、108条候选线路报价和3PL尽调证据，完成新开仓选址评估。任务链路为基线覆盖界定→重叠抵扣→增量覆盖测算→成本增量与投资回收→四维加权评分→同分决胜→推荐/备选/实施动作。

meta 说明：本题为 wave_62 T1 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 需求范围：18个节点，月订单 {TOTAL_ORDERS:,} 单；基线48h覆盖 {BASELINE_COVERED_ORDERS:,} 单，未覆盖 {BASELINE_UNCOVERED_ORDERS:,} 单。
- 推荐后覆盖：48h覆盖 {POST_OPEN_COVERED_ORDERS:,} 单，覆盖率 {pct6_percent(POST_OPEN_COVERED_ORDERS, TOTAL_ORDERS)}，仍未覆盖 {POST_OPEN_UNCOVERED_ORDERS:,} 单。
- 推荐城市：成都；备选城市：重庆。成都/重庆综合得分均为 {recommended['composite']:.2f} 分，按需求覆盖得分同分决胜。
- 成都覆盖：原始 {recommended['raw_orders']:,} 单，重叠抵扣 {recommended['overlap_orders']:,} 单，增量 {recommended['incremental_orders']:,} 单，增量覆盖率 {fmt_pct_total}。
- 武汉重叠判例：原始 {metrics['武汉']['raw_orders']:,} 单，重叠抵扣 {metrics['武汉']['overlap_orders']:,} 单，增量 {metrics['武汉']['incremental_orders']:,} 单。
- 成都投资：年成本增量 {money_text(recommended['cost_increment'])} 万元，转化收益 {money_text(recommended['conversion_benefit'])} 万元，年净收益 {money_text(recommended['net_benefit'])} 万元，启动投资 {money_text(recommended['capex_total'])} 万元，回收期 {money_text(recommended['payback'])} 个月（压线达标）。
- 计数闭合：候选城市6个=推荐1+备选1+未入围4；矩阵108行=6×18；金额勾稽差0.00。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_区域需求基线履约台账.xlsx、附件02_候选城市仓源投资参数.xlsx、附件03_候选城市节点时效成本矩阵.xlsx、附件04_选址评分投资测算规则.xlsx、附件05_3PL资源尽调证据索引.xlsx
- `deliverables/`（1）：{deliverable_name}（9表，真实Excel公式+OOXML缓存）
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
| 场景 | {ENTITY} 西南/华中新增区域仓选址：对成都、重庆、昆明、武汉、长沙、郑州6个候选城市做需求覆盖、租金、时效、3PL资源四维评分，实算覆盖增量、覆盖重叠抵扣、成本增量和投资回收期，输出推荐、备选与边界判例 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是 wave_62 T1，属于**新开区域仓增量选址**：候选城市互斥，新增收益只来自基线未覆盖且候选可48h覆盖的订单。
- T2 是**现有仓网整合优化**：低效仓关停并转、订单重分配和存量仓网减量。本题不评估关停、搬迁、强制重分配或减量整合。
- 覆盖重叠抵扣是两类任务的边界控制：候选覆盖且现有仓已48h覆盖的订单继续留在基线仓，不得计为新增覆盖或新增收益。
- 若后续进入存量整合，应另建订单重分配、仓间调拨、关停成本和切换风险模型，不得复用本题的单仓互斥选址结论。

## 关键数字（tmp/stats.json 实算）

- 需求范围：18个节点，月订单{TOTAL_ORDERS:,}单；基线48h覆盖{BASELINE_COVERED_ORDERS:,}单，覆盖率{pct6_percent(BASELINE_COVERED_ORDERS, TOTAL_ORDERS)}，未覆盖{BASELINE_UNCOVERED_ORDERS:,}单。
- 推荐后覆盖：48h覆盖{POST_OPEN_COVERED_ORDERS:,}单，覆盖率{pct6_percent(POST_OPEN_COVERED_ORDERS, TOTAL_ORDERS)}，仍未覆盖{POST_OPEN_UNCOVERED_ORDERS:,}单。
- 候选结构：候选城市6个（西南3个、华中3个）；矩阵{len(matrix_rows)}行=6×18。
- 推荐/备选：成都推荐、重庆备选；两者综合得分均{recommended['composite']:.2f}分，触发同分决胜，成都需求覆盖得分{recommended['demand_score']:.6f}高于重庆{backup['demand_score']:.6f}。
- 成都覆盖：原始{recommended['raw_orders']:,}单、重叠抵扣{recommended['overlap_orders']:,}单、增量{recommended['incremental_orders']:,}单，增量覆盖率{pct6_percent(recommended['incremental_orders'], TOTAL_ORDERS)}。
- 重庆覆盖：原始{backup['raw_orders']:,}单、重叠抵扣{backup['overlap_orders']:,}单、增量{backup['incremental_orders']:,}单，增量覆盖率{pct6_percent(backup['incremental_orders'], TOTAL_ORDERS)}。
- 武汉重叠判例：原始{metrics['武汉']['raw_orders']:,}单、重叠抵扣{metrics['武汉']['overlap_orders']:,}单、增量{metrics['武汉']['incremental_orders']:,}单，重叠抵扣率{pct6_percent(metrics['武汉']['overlap_orders'], metrics['武汉']['raw_orders'])}。
- 成都投资：年租金{money_text(recommended['annual_rent'])}万元、固定运营{money_text(recommended['fixed_ops'])}万元、端到端成本差额{money_text(recommended['variable_delta'])}万元、年成本增量{money_text(recommended['cost_increment'])}万元。
- 成都收益：转化收益{money_text(recommended['conversion_benefit'])}万元/年、年净收益{money_text(recommended['net_benefit'])}万元/年、启动投资{money_text(recommended['capex_total'])}万元、回收期{money_text(recommended['payback'])}个月，恰为30.00个月压线达标。
- 重庆备选：年成本增量{money_text(backup['cost_increment'])}万元、年净收益{money_text(backup['net_benefit'])}万元、启动投资{money_text(backup['capex_total'])}万元、回收期{money_text(backup['payback'])}个月。
- 计数闭合：推荐1+备选1+未入围4=候选城市6；成本勾稽差0.00万元、净收益勾稽差0.00万元。
- 公式质量：交付物{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_区域需求基线履约台账.xlsx, 附件02_候选城市仓源投资参数.xlsx, 附件03_候选城市节点时效成本矩阵.xlsx, 附件04_选址评分投资测算规则.xlsx, 附件05_3PL资源尽调证据索引.xlsx |
| `deliverables/`（GT） | {deliverable_name}（9表：选址结论总览/需求节点基线/候选城市输入/候选城市节点矩阵/覆盖增量测算/成本回收测算/加权评分卡/边界判例库/选址报告与动作，含真实Excel公式与OOXML缓存值） |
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
# 十、禁用词扫描与 stats.json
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
    snapshot_date=SNAPSHOT_DATE.isoformat(),
    decision_date=DECISION_DATE.isoformat(),
    scenario="西南/华中新增区域仓增量选址评估",
    rules=dict(
        promise_hours=PROMISE_HOURS,
        payback_threshold_months=float(PAYBACK_THRESHOLD),
        cancellation_improvement_rate=float(CANCEL_REDUCTION),
        area_base_sqm=float(AREA_BASE_SQM),
        area_per_monthly_order=float(AREA_PER_MONTHLY_ORDER),
        weights={"需求覆盖": 0.40, "租金": 0.25, "时效": 0.20, "3PL资源": 0.15},
        money_precision=2,
        ratio_precision=6,
    ),
    scope=dict(
        total_nodes=len(NODES),
        total_candidates=len(CANDIDATES),
        matrix_rows=len(matrix_rows),
        node_region_counts=dict(region_counts),
        candidate_region_counts=dict(candidate_region_counts),
        total_monthly_orders=TOTAL_ORDERS,
        baseline_covered_orders=BASELINE_COVERED_ORDERS,
        baseline_uncovered_orders=BASELINE_UNCOVERED_ORDERS,
        baseline_coverage_rate=pct6_ratio(BASELINE_COVERED_ORDERS, TOTAL_ORDERS),
        post_open_covered_orders=POST_OPEN_COVERED_ORDERS,
        post_open_uncovered_orders=POST_OPEN_UNCOVERED_ORDERS,
        post_open_coverage_rate=float(POST_OPEN_COVERAGE_RATE),
    ),
    recommendation=dict(
        recommended_city=recommended["city"],
        backup_city=backup["city"],
        decision_counts=dict(decision_counts),
        eligible_count=sum(m["eligible"] for m in metrics.values()),
        tie_count_for_recommended=recommended["tie_count"],
        tiebreak="综合得分同分后按需求覆盖得分决胜",
    ),
    coverage=dict(
        max_incremental_orders=MAX_INCREMENTAL,
        max_raw_orders=max(m["raw_orders"] for m in metrics.values()),
        max_overlap_orders=max(m["overlap_orders"] for m in metrics.values()),
        candidates={m["city"]: dict(
            raw_orders=m["raw_orders"], overlap_orders=m["overlap_orders"], incremental_orders=m["incremental_orders"],
            raw_rate=float(m["raw_rate"]), incremental_rate=float(m["inc_rate"]), overlap_rate=float(m["overlap_rate"]),
            incremental_nodes=m["incremental_nodes"], weighted_avg_time=float(m["avg_time"]), orders24=m["orders24"],
        ) for m in sorted(metrics.values(), key=lambda x: x["candidate_id"])},
    ),
    finance_wan=dict(
        candidates={m["city"]: dict(
            required_area=m["required_area"], annual_rent=float(m["annual_rent"]), fixed_ops=float(m["fixed_ops"]),
            annual_baseline_cost=float(m["annual_baseline_cost"]), annual_candidate_cost=float(m["annual_candidate_cost"]),
            variable_delta=float(m["variable_delta"]), cost_increment=float(m["cost_increment"]),
            conversion_benefit=float(m["conversion_benefit"]), net_benefit=float(m["net_benefit"]),
            capex_total=float(m["capex_total"]), payback_months=float(m["payback"]) if m["payback"] is not None else None,
            payback_status=m["payback_status"], eligible=m["eligible"],
            cost_closure_diff=float(m["cost_closure_diff"]), net_closure_diff=float(m["net_closure_diff"]),
        ) for m in sorted(metrics.values(), key=lambda x: x["candidate_id"])},
        cost_closure_total=float(sum(m["cost_closure_diff"] for m in metrics.values())),
        net_closure_total=float(sum(m["net_closure_diff"] for m in metrics.values())),
        closure_difference=0.0,
    ),
    scoring=dict(
        candidates={m["city"]: dict(
            demand_score=float(m["demand_score"]), rent_score=float(m["rent_score"]), time_score=float(m["time_score"]),
            resource_score=float(m["resource_score"]), composite=float(m["composite"]), tie_count=m["tie_count"],
            decision_rank=m["decision_rank"], decision_result=m["decision_result"], tiebreak_path=m["tiebreak_path"],
        ) for m in sorted(metrics.values(), key=lambda x: x["candidate_id"])},
        payback_status_counts=dict(payback_status_counts),
    ),
    boundary_cases=dict(
        score_tie=f"成都/重庆综合得分均{recommended['composite']:.2f}分，成都需求覆盖得分{recommended['demand_score']:.6f}高于重庆{backup['demand_score']:.6f}",
        payback_exact=f"成都回收期{money_text(recommended['payback'])}个月，等于30.00个月压线达标",
        overlap_deduction=f"武汉原始覆盖{metrics['武汉']['raw_orders']:,}单，重叠抵扣{metrics['武汉']['overlap_orders']:,}单，增量{metrics['武汉']['incremental_orders']:,}单",
        exact_48h="成都-大理47h计入覆盖，成都-宜昌52h不计入覆盖",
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
        expected_tmp_file_count=7,
    ),
    assertions=dict(
        node_count_is_18=len(NODES) == 18,
        candidate_count_is_6=len(CANDIDATES) == 6,
        matrix_rows_closed=len(matrix_rows) == len(CANDIDATES) * len(NODES),
        order_closure=BASELINE_COVERED_ORDERS + BASELINE_UNCOVERED_ORDERS == TOTAL_ORDERS,
        post_open_coverage_closure=POST_OPEN_COVERED_ORDERS + POST_OPEN_UNCOVERED_ORDERS == TOTAL_ORDERS,
        coverage_closure_all=all(m["raw_orders"] == m["incremental_orders"] + m["overlap_orders"] for m in metrics.values()),
        decision_closure=sum(decision_counts.values()) == len(CANDIDATES),
        one_recommendation=decision_counts["推荐"] == 1,
        score_tie_present=recommended["composite"] == backup["composite"] and recommended["tie_count"] == 2,
        tiebreak_coverage_wins=recommended["demand_score"] > backup["demand_score"],
        payback_exact_boundary_present=recommended["payback"] == PAYBACK_THRESHOLD,
        overlap_boundary_present=max(m["overlap_orders"] for m in metrics.values()) > 10000,
        cost_closure_zero=all(q2(m["cost_closure_diff"]) == Decimal("0.00") for m in metrics.values()),
        net_closure_zero=all(q2(m["net_closure_diff"]) == Decimal("0.00") for m in metrics.values()),
        amount_reconciliation_zero=sum(m["cost_closure_diff"] for m in metrics.values()) + sum(m["net_closure_diff"] for m in metrics.values()) == Decimal("0.00"),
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
    "orders": TOTAL_ORDERS, "baseline_covered": BASELINE_COVERED_ORDERS,
    "recommended": recommended["city"], "backup": backup["city"],
    "incremental": recommended["incremental_orders"], "overlap": recommended["overlap_orders"],
    "cost_increment_wan": float(recommended["cost_increment"]), "net_benefit_wan": float(recommended["net_benefit"]),
    "payback_months": float(recommended["payback"]), "score": float(recommended["composite"]),
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
