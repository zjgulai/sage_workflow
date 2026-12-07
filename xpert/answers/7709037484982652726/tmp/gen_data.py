#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037484982652726 库存分配与调拨工作流 > 识别跨仓调拨机会（P2，meta_hit=false）
场景：棉朵BloomBaby 母婴零售 6 仓 × 8 SKU 库存水位扫描，识别需求缺口与冗余库存，
      生成仓间路径候选，执行成本与时效初筛，输出跨仓调拨机会清单。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx
      + tmp/spec.json + tmp/stats.json + TASK.md + docs/tasks/<tid>.md
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037484982652726"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
S2 = "库存分配与调拨工作流"
S3 = "识别跨仓调拨机会"
INDUSTRY = "零售电商"
SCAN_DATE = date(2026, 4, 6)
HORIZON_DAYS = 14
SCAN_END = SCAN_DATE + timedelta(days=HORIZON_DAYS - 1)
MAX_COST_RATIO = Decimal("0.08")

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

DATE_FMT = "yyyy-mm-dd"
INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
NUM4_FMT = "0.0000"
RATIO6_FMT = "0.000000"
PCT2_FMT = "0.00%"
PCT6_FMT = "0.000000%"
TIME_FMT = "hh:mm"


def D(x):
    return Decimal(str(x))


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q4(x):
    return Decimal(x).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def q6(x):
    return Decimal(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def excel_serial(d):
    return (d - date(1899, 12, 30)).days


def money_txt(x):
    return f"{q2(x):,.2f}"


def int_txt(x):
    return f"{int(x):,}"


def pct_txt(x, digits=6):
    return f"{(D(x) * D(100)).quantize(Decimal('0.' + '0' * (digits - 1) + '1')):,.{digits}f}%"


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
    wbf = openpyxl.load_workbook(path, data_only=False)
    wbv = openpyxl.load_workbook(path, data_only=True)
    fmap = {}
    for wsx in wbf.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                v = cell.value
                if isinstance(v, str) and v.startswith("="):
                    fmap[(wsx.title, cell.coordinate)] = v
    cmap = {}
    wanted = set(expected)
    for wsx in wbv.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                key = (wsx.title, cell.coordinate)
                if key in wanted:
                    cmap[key] = cell.value
    errors = []
    for key, exp in expected.items():
        fval = fmap.get(key)
        cval = cmap.get(key)
        if not isinstance(fval, str) or not fval.startswith("="):
            errors.append(f"{key[0]}!{key[1]} 未保留公式: {fval!r}")
            continue
        sheet, coord = key
        if exp == "" and cval in (None, ""):
            continue
        if isinstance(exp, (int, float)) and isinstance(cval, (int, float)):
            if abs(float(cval) - float(exp)) > 1e-7:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
        elif isinstance(exp, (int, float)) and isinstance(cval, (datetime, date)):
            cdate = cval.date() if isinstance(cval, datetime) else cval
            if excel_serial(cdate) != exp:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != Excel serial {exp!r}")
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors


# ============================================================
# 二、仓库、SKU、需求库存与仓间路径输入事实
# ============================================================
WAREHOUSES = [
    {"code": "WH-SH", "name": "上海青浦中心仓", "region": "华东", "city": "上海",
     "kind": "区域中心仓", "address": "上海市青浦区华新物流园", "cutoff": "15:30"},
    {"code": "WH-HZ", "name": "杭州萧山仓", "region": "华东", "city": "杭州",
     "kind": "区域卫星仓", "address": "杭州市萧山区红垦物流园", "cutoff": "15:30"},
    {"code": "WH-NJ", "name": "南京江宁仓", "region": "华东", "city": "南京",
     "kind": "区域卫星仓", "address": "南京市江宁区空港物流园", "cutoff": "15:00"},
    {"code": "WH-SZ", "name": "苏州昆山仓", "region": "华东", "city": "苏州",
     "kind": "区域卫星仓", "address": "苏州市昆山综合物流园", "cutoff": "15:00"},
    {"code": "WH-GZ", "name": "广州黄埔仓", "region": "华南", "city": "广州",
     "kind": "区域中心仓", "address": "广州市黄埔区云埔物流园", "cutoff": "14:30"},
    {"code": "WH-CD", "name": "成都双流仓", "region": "西南", "city": "成都",
     "kind": "区域中心仓", "address": "成都市双流区航空物流园", "cutoff": "14:00"},
]
WH_BY_CODE = {w["code"]: w for w in WAREHOUSES}
WH_CODES = [w["code"] for w in WAREHOUSES]
WH_INDEX = {w: i for i, w in enumerate(WH_CODES)}
WH_REGION = {w["code"]: w["region"] for w in WAREHOUSES}

# sku, 名称, 品类, 单位进货成本, 箱规件/箱, 安全库存天数, 毛利率, 基准日需求
SKU_ROWS = [
    ("BB-DIA-NB", "纸尿裤NB码54片", "纸尿裤", Decimal("42.00"), 12, 4, Decimal("0.32"), 30),
    ("BB-DIA-M", "纸尿裤M码64片", "纸尿裤", Decimal("46.50"), 12, 4, Decimal("0.31"), 34),
    ("BB-WIP-80", "婴儿湿巾80抽", "纸品清洁", Decimal("9.80"), 24, 5, Decimal("0.28"), 90),
    ("BB-FEE-BOT", "PPSU奶瓶240ml", "喂养用品", Decimal("58.00"), 6, 5, Decimal("0.36"), 18),
    ("BB-CRE-200", "婴儿润肤乳200ml", "婴童洗护", Decimal("32.50"), 12, 4, Decimal("0.34"), 26),
    ("BB-LAU-1L", "婴儿洗衣液1L", "纸品清洁", Decimal("24.80"), 8, 5, Decimal("0.30"), 32),
    ("BB-BED-SET", "婴童床品三件套", "寝居用品", Decimal("168.00"), 3, 6, Decimal("0.42"), 5),
    ("BB-TOY-BLK", "布书积木套装", "益智玩具", Decimal("76.00"), 4, 6, Decimal("0.38"), 12),
]
SKUS = []
for row in SKU_ROWS:
    SKUS.append(dict(sku=row[0], name=row[1], category=row[2], unit_cost=row[3],
                     case_pack=row[4], safety_days=row[5], margin_rate=row[6],
                     base_demand=row[7]))
SKU_BY_CODE = {s["sku"]: s for s in SKUS}
SKU_INDEX = {s["sku"]: i for i, s in enumerate(SKUS)}

DEMAND_MULT = {
    "WH-SH": Decimal("1.25"), "WH-HZ": Decimal("1.05"), "WH-NJ": Decimal("0.85"),
    "WH-SZ": Decimal("0.75"), "WH-GZ": Decimal("1.10"), "WH-CD": Decimal("0.80"),
}

# 仓 × SKU 水位形态：D=低于目标，S=高于目标，B=恰好目标；数值为相对一周需求箱数的偏离强度。
WATER_STATES = {
    "BB-DIA-NB": [("S", Decimal("1.2")), ("D", Decimal("1.0")), ("B", Decimal("0")),
                  ("D", Decimal("0.8")), ("S", Decimal("1.0")), ("B", Decimal("0"))],
    "BB-DIA-M": [("D", Decimal("0.9")), ("S", Decimal("1.1")), ("D", Decimal("0.7")),
                 ("B", Decimal("0")), ("S", Decimal("0.9")), ("B", Decimal("0"))],
    "BB-WIP-80": [("S", Decimal("1.0")), ("D", Decimal("0.8")), ("S", Decimal("0.8")),
                  ("D", Decimal("1.0")), ("B", Decimal("0")), ("D", Decimal("0.7"))],
    "BB-FEE-BOT": [("D", Decimal("1.0")), ("B", Decimal("0")), ("S", Decimal("1.2")),
                   ("D", Decimal("0.8")), ("S", Decimal("0.8")), ("D", Decimal("0.6"))],
    "BB-CRE-200": [("B", Decimal("0")), ("D", Decimal("0.9")), ("S", Decimal("1.0")),
                   ("S", Decimal("0.8")), ("D", Decimal("1.1")), ("B", Decimal("0"))],
    "BB-LAU-1L": [("S", Decimal("0.9")), ("S", Decimal("0.8")), ("D", Decimal("1.0")),
                  ("B", Decimal("0")), ("D", Decimal("0.8")), ("D", Decimal("0.6"))],
    "BB-BED-SET": [("D", Decimal("1.2")), ("B", Decimal("0")), ("S", Decimal("1.3")),
                   ("D", Decimal("0.8")), ("B", Decimal("0")), ("S", Decimal("1.0"))],
    "BB-TOY-BLK": [("B", Decimal("0")), ("D", Decimal("1.1")), ("D", Decimal("0.8")),
                   ("S", Decimal("1.2")), ("S", Decimal("0.9")), ("B", Decimal("0"))],
}

# ============================================================
# 三、库存水位扫描计算（全部指标由输入事实实算）
# ============================================================
scan_rows = []
for si, sku in enumerate(SKUS):
    for wi, wh in enumerate(WAREHOUSES):
        demand = int(round(float(D(sku["base_demand"]) * DEMAND_MULT[wh["code"]])))
        safety_stock = demand * sku["safety_days"]
        horizon_demand = demand * HORIZON_DAYS
        target_stock = horizon_demand + safety_stock
        state, strength = WATER_STATES[sku["sku"]][wi]
        weekly_cases = max(1, int(round(demand * 7 / sku["case_pack"])))
        if state == "D":
            delta = -int(round(weekly_cases * float(strength) * sku["case_pack"] * 1.8))
        elif state == "S":
            delta = int(round(weekly_cases * float(strength) * sku["case_pack"] * 2.2))
        else:
            delta = 0
        available = target_stock + delta
        assert available > 0, (sku["sku"], wh["code"], available)

        # 原始库存分量按仓/SKU序确定，已知可用库存反推在架库存，保证附件输入可复算。
        reserved = demand * ((wi + si) % 3)
        quality_hold = demand if (wi + 2 * si) % 5 == 0 else 0
        inbound = demand * ((wi + si + 1) % 3)
        on_hand = available + reserved + quality_hold - inbound
        assert on_hand > 0, (sku["sku"], wh["code"], on_hand)
        assert on_hand - reserved - quality_hold + inbound == available

        gap_units = max(target_stock - available, 0)
        surplus_units = max(available - target_stock, 0)
        if gap_units > 0:
            status = "缺口"
        elif surplus_units > 0:
            status = "冗余"
        else:
            status = "平衡"
        coverage = q2(D(available) / D(demand))
        gap_cases = (gap_units + sku["case_pack"] - 1) // sku["case_pack"] if gap_units else 0
        release_cases = surplus_units // sku["case_pack"] if surplus_units else 0
        slack_days = max(1, int(D(available - safety_stock) / D(demand)))
        if status == "缺口":
            note = "可用库存低于扫描期需求加安全库存"
        elif status == "冗余":
            note = "可用库存高于目标库存，可按箱规释放"
        else:
            note = "可用库存恰等于目标库存"
        scan_rows.append(dict(
            wh=wh["code"], wh_name=wh["name"], region=wh["region"],
            sku=sku["sku"], sku_name=sku["name"], category=sku["category"],
            case_pack=sku["case_pack"], unit_cost=sku["unit_cost"], margin_rate=sku["margin_rate"],
            safety_days=sku["safety_days"], daily_demand=demand,
            on_hand=on_hand, reserved=reserved, quality_hold=quality_hold, inbound=inbound,
            available=available, horizon_demand=horizon_demand, safety_stock=safety_stock,
            target_stock=target_stock, coverage=coverage, gap_units=gap_units,
            surplus_units=surplus_units, status=status, gap_cases=gap_cases,
            release_cases=release_cases, slack_days=slack_days, note=note,
        ))

SCAN_N = len(scan_rows)
scan_by_key = {(r["sku"], r["wh"]): r for r in scan_rows}
gap_rows = [r for r in scan_rows if r["gap_units"] > 0]
surplus_rows = [r for r in scan_rows if r["surplus_units"] > 0]
balanced_rows = [r for r in scan_rows if r["status"] == "平衡"]
assert SCAN_N == len(WAREHOUSES) * len(SKUS) == 48
assert (len(gap_rows), len(surplus_rows), len(balanced_rows)) == (19, 16, 13)
TOTAL_GAP_UNITS = sum(r["gap_units"] for r in scan_rows)
TOTAL_SURPLUS_UNITS = sum(r["surplus_units"] for r in scan_rows)
TOTAL_GAP_CASES = sum(r["gap_cases"] for r in scan_rows)
TOTAL_RELEASE_CASES = sum(r["release_cases"] for r in scan_rows)
ROUNDED_GAP_UNITS = sum(r["gap_cases"] * r["case_pack"] for r in scan_rows)
assert TOTAL_GAP_UNITS == 6347
assert TOTAL_SURPLUS_UNITS == 7590
assert TOTAL_GAP_CASES == 595
assert TOTAL_RELEASE_CASES == 690
assert ROUNDED_GAP_UNITS == 6408

# ============================================================
# 四、仓间路径主数据与候选配对
# ============================================================
def lane_tier(src, dst):
    """返回路径类型、时效、固定成本、单箱变动成本。"""
    src_region = WH_REGION[src]
    dst_region = WH_REGION[dst]
    if src_region == dst_region:
        return "同区直达", 1, Decimal("95.00"), Decimal("11.00")
    pair = tuple(sorted((src_region, dst_region)))
    if pair == ("华东", "华南"):
        return "跨区直达", 3, Decimal("165.00"), Decimal("24.00")
    if pair == ("华东", "西南"):
        return "跨区直达", 3, Decimal("175.00"), Decimal("27.00")
    return "跨区直达", 2, Decimal("135.00"), Decimal("21.00")


SUSPENDED_PAIRS = {("WH-SZ", "WH-CD"), ("WH-CD", "WH-SZ"), ("WH-NJ", "WH-GZ")}
routes = []
for src in WH_CODES:
    for dst in WH_CODES:
        if src == dst:
            continue
        lane_type, days, fixed_cost, variable_cost = lane_tier(src, dst)
        status = "停运" if (src, dst) in SUSPENDED_PAIRS else "启用"
        routes.append(dict(
            route_id=f"RT-{src[3:]}-{dst[3:]}-D", src=src, dst=dst,
            route_type="直达", lane_type=lane_type, transit_days=days,
            fixed_cost=fixed_cost, variable_cost=variable_cost,
            min_cases=1, max_cases=500, status=status,
            cutoff=WH_BY_CODE[src]["cutoff"],
        ))
        if WH_REGION[src] != WH_REGION[dst]:
            routes.append(dict(
                route_id=f"RT-{src[3:]}-{dst[3:]}-R", src=src, dst=dst,
                route_type="经上海枢纽中转", lane_type="跨区中转", transit_days=days + 1,
                fixed_cost=fixed_cost + Decimal("55.00"), variable_cost=q2(variable_cost * Decimal("0.90")),
                min_cases=2, max_cases=500, status="启用", cutoff="12:30",
            ))
assert len(routes) == 48
routes_by_pair = defaultdict(list)
for route in routes:
    routes_by_pair[(route["src"], route["dst"])].append(route)


def evaluate_transfer(sku, deficit_row, route, cases):
    """按批次、时效、成本率执行单路径初筛；返回完整测算结果。"""
    if cases <= 0:
        return dict(ok=False, reason="无可调箱数", cost=Decimal("0.00"), cost_ratio=Decimal("0"),
                    qty=0, value=Decimal("0.00"), time_ok=False, batch_ok=False)
    qty = cases * sku["case_pack"]
    value = q2(D(qty) * sku["unit_cost"])
    cost = q2(route["fixed_cost"] + D(cases) * route["variable_cost"])
    cost_ratio = q6(D(cost) / D(value)) if value else Decimal("999")
    batch_ok = route["min_cases"] <= cases <= route["max_cases"]
    time_ok = route["transit_days"] <= deficit_row["slack_days"]
    if route["status"] != "启用":
        reason = "路径停运"
    elif not batch_ok:
        reason = "批次不符"
    elif not time_ok:
        reason = "时效超窗"
    elif cost_ratio > MAX_COST_RATIO:
        reason = "成本率超限"
    else:
        reason = "初筛通过"
    return dict(ok=reason == "初筛通过", reason=reason, cost=cost, cost_ratio=cost_ratio,
                qty=qty, value=value, time_ok=time_ok, batch_ok=batch_ok)


# 配对候选：同 SKU 的每个缺口仓 × 每个冗余仓，先做初始可配箱数，不做余额扣减。
pair_candidates = []
for deficit in sorted(gap_rows, key=lambda r: (SKU_INDEX[r["sku"]], r["slack_days"], WH_INDEX[r["wh"]])):
    sku = SKU_BY_CODE[deficit["sku"]]
    src_rows = [r for r in scan_rows
                if r["sku"] == deficit["sku"] and r["wh"] != deficit["wh"] and r["release_cases"] > 0]
    for source in sorted(src_rows, key=lambda r: WH_INDEX[r["wh"]]):
        initial_cases = min(deficit["gap_cases"], source["release_cases"])
        if initial_cases <= 0:
            continue
        pair_candidates.append(dict(
            pair_id=f"PC-{len(pair_candidates) + 1:03d}", sku=deficit["sku"], sku_name=sku["name"],
            src=source["wh"], src_name=source["wh_name"], dst=deficit["wh"], dst_name=deficit["wh_name"],
            initial_cases=initial_cases, case_pack=sku["case_pack"],
        ))
assert len(pair_candidates) == 38, len(pair_candidates)
pair_by_key = {(p["sku"], p["src"], p["dst"]): p for p in pair_candidates}

# 路径候选初筛：每个配对下的全部可用路径，直连与中转均展开。
screen_rows = []
pair_route_span = {}
for pair in pair_candidates:
    start = len(screen_rows) + 1
    sku = SKU_BY_CODE[pair["sku"]]
    deficit = scan_by_key[(pair["sku"], pair["dst"])]
    for route in routes_by_pair[(pair["src"], pair["dst"])]:
        ev = evaluate_transfer(sku, deficit, route, pair["initial_cases"])
        screen_rows.append(dict(
            screen_id=f"SCR-{len(screen_rows) + 1:03d}", pair_id=pair["pair_id"],
            sku=pair["sku"], src=pair["src"], dst=pair["dst"],
            route_id=route["route_id"], route_type=route["route_type"],
            initial_cases=pair["initial_cases"], case_pack=pair["case_pack"],
            unit_cost=sku["unit_cost"], fixed_cost=route["fixed_cost"],
            variable_cost=route["variable_cost"], transit_days=route["transit_days"],
            required_days=deficit["slack_days"], route_status=route["status"],
            min_cases=route["min_cases"], max_cases=route["max_cases"],
            qty=ev["qty"], value=ev["value"], cost=ev["cost"], cost_ratio=ev["cost_ratio"],
            batch_ok=ev["batch_ok"], time_ok=ev["time_ok"], verdict=ev["reason"],
        ))
    end = len(screen_rows)
    pair_route_span[pair["pair_id"]] = (start, end)
assert len(screen_rows) == 58, len(screen_rows)
SCREEN_PASS = sum(1 for r in screen_rows if r["verdict"] == "初筛通过")
SCREEN_REJECT = len(screen_rows) - SCREEN_PASS
SCREEN_REASONS = Counter(r["verdict"] for r in screen_rows if r["verdict"] != "初筛通过")
assert SCREEN_PASS == 21, SCREEN_PASS
assert SCREEN_REASONS == Counter({"成本率超限": 18, "时效超窗": 17, "路径停运": 2}), SCREEN_REASONS

# ============================================================
# 五、贪心配对：按缺口紧急度排序，动态扣减缺口与冗余余额
# ============================================================
allocations = []
deficit_results = []
for sku in SKUS:
    sku_deficits = sorted(
        [r for r in scan_rows if r["sku"] == sku["sku"] and r["gap_units"] > 0],
        key=lambda r: (r["slack_days"], r["coverage"], -r["gap_units"], WH_INDEX[r["wh"]]),
    )
    sku_sources = [r for r in scan_rows if r["sku"] == sku["sku"] and r["release_cases"] > 0]
    remaining_gap = {r["wh"]: r["gap_cases"] for r in sku_deficits}
    remaining_surplus = {r["wh"]: r["release_cases"] for r in sku_sources}
    for deficit in sku_deficits:
        while remaining_gap[deficit["wh"]] > 0:
            options = []
            for source in sku_sources:
                if source["wh"] == deficit["wh"] or remaining_surplus.get(source["wh"], 0) <= 0:
                    continue
                cases = min(remaining_gap[deficit["wh"]], remaining_surplus[source["wh"]])
                for route in routes_by_pair[(source["wh"], deficit["wh"])]:
                    ev = evaluate_transfer(sku, deficit, route, cases)
                    if ev["ok"]:
                        options.append((ev["cost"], route["transit_days"], route["route_id"],
                                        source, route, cases, ev))
            if not options:
                break
            cost, transit_days, route_id, source, route, cases, ev = min(
                options, key=lambda x: (x[0], x[1], x[2], WH_INDEX[x[3]["wh"]]))
            allocations.append(dict(
                sku=sku["sku"], sku_name=sku["name"], category=sku["category"],
                src=source["wh"], src_name=source["wh_name"], dst=deficit["wh"], dst_name=deficit["wh_name"],
                route_id=route_id, route_type=route["route_type"], cases=cases,
                case_pack=sku["case_pack"], qty=ev["qty"], unit_cost=sku["unit_cost"],
                value=ev["value"], margin_rate=sku["margin_rate"],
                fixed_cost=route["fixed_cost"], variable_cost=route["variable_cost"],
                freight_cost=ev["cost"], cost_ratio=ev["cost_ratio"], transit_days=transit_days,
                required_days=deficit["slack_days"], coverage=deficit["coverage"],
                target_cover=HORIZON_DAYS + sku["safety_days"], gap_units=deficit["gap_units"],
                daily_demand=deficit["daily_demand"], pair_id=pair_by_key[(sku["sku"], source["wh"], deficit["wh"])]["pair_id"],
            ))
            remaining_gap[deficit["wh"]] -= cases
            remaining_surplus[source["wh"]] -= cases
        need_cases = deficit["gap_cases"]
        allocated_cases = need_cases - remaining_gap[deficit["wh"]]
        unmet_cases = remaining_gap[deficit["wh"]]
        if unmet_cases == 0:
            pairing_status = "足额配对"
            reason = "—"
        elif allocated_cases > 0:
            pairing_status = "部分配对"
            reason = "首选调出仓可释放箱数不足，剩余缺口无合规备选路径"
        else:
            pairing_status = "未配对"
            dst_screen = [r for r in screen_rows if r["sku"] == sku["sku"] and r["dst"] == deficit["wh"]]
            if any(r["verdict"] == "初筛通过" for r in dst_screen):
                reason = "合规路径对应的冗余库存已被更紧急缺口占用"
            else:
                reason = "全部候选路径未通过成本/时效初筛"
        deficit_results.append(dict(
            sku=sku["sku"], sku_name=sku["name"], dst=deficit["wh"], dst_name=deficit["wh_name"],
            daily_demand=deficit["daily_demand"], coverage=deficit["coverage"],
            gap_units=deficit["gap_units"], need_cases=need_cases,
            allocated_cases=allocated_cases, unmet_cases=unmet_cases,
            status=pairing_status, reason=reason, unit_cost=sku["unit_cost"],
        ))

# 排序缺口结果：按 SKU 与仓顺序，便于审计。
deficit_results.sort(key=lambda r: (SKU_INDEX[r["sku"]], WH_INDEX[r["dst"]]))
alloc_by_deficit = defaultdict(int)
used_by_source = defaultdict(int)
for a in allocations:
    alloc_by_deficit[(a["sku"], a["dst"])] += a["cases"]
    used_by_source[(a["sku"], a["src"])] += a["cases"]
for dr in deficit_results:
    assert alloc_by_deficit[(dr["sku"], dr["dst"])] == dr["allocated_cases"]

ALLOC_CASES = sum(a["cases"] for a in allocations)
ALLOC_UNITS = sum(a["qty"] for a in allocations)
UNMET_CASES = TOTAL_GAP_CASES - ALLOC_CASES
UNMET_ROUNDED_UNITS = ROUNDED_GAP_UNITS - ALLOC_UNITS
assert ALLOC_CASES == 374, ALLOC_CASES
assert ALLOC_UNITS == 4369, ALLOC_UNITS
assert UNMET_CASES == 221, UNMET_CASES
assert UNMET_ROUNDED_UNITS == 2039, UNMET_ROUNDED_UNITS
assert len(allocations) == 13, len(allocations)

# 机会评分、优先级与排序。评分口径写入附件05与交付物，Python 与公式同源复算。
for a in allocations:
    a["margin_protection"] = q2(a["value"] * a["margin_rate"])
    a["benefit_cost_ratio"] = q6(D(a["margin_protection"]) / D(a["freight_cost"])) if a["freight_cost"] else Decimal("0")
    target_cover = D(a["target_cover"])
    urgency = max(Decimal("0"), (target_cover - D(a["coverage"])) / target_cover)
    impact = min(Decimal("1"), D(a["qty"]) / D(a["daily_demand"] * HORIZON_DAYS))
    econ = max(Decimal("0"), (MAX_COST_RATIO - D(a["cost_ratio"])) / MAX_COST_RATIO)
    a["impact_ratio"] = impact
    a["econ_headroom"] = econ
    a["score"] = q2(D(50) * urgency + D(30) * impact + D(20) * econ)
    if a["required_days"] <= 2:
        a["priority"] = "P0 紧急"
        a["action"] = "24小时内锁定库存并发运"
    elif a["required_days"] <= 4:
        a["priority"] = "P1 高优先"
        a["action"] = "48小时内完成调拨审批"
    else:
        a["priority"] = "P2 常规"
        a["action"] = "并入本周常规调拨批次"
    a["arrive_date"] = SCAN_DATE + timedelta(days=a["transit_days"])
    a["required_date"] = SCAN_DATE + timedelta(days=a["required_days"])

opportunities = sorted(allocations, key=lambda a: (-a["score"], a["sku"], a["src"], a["dst"]))
for i, a in enumerate(opportunities, 1):
    a["opportunity_id"] = f"OPP-{i:03d}"
    a["rank"] = i
assert Counter(a["priority"] for a in opportunities) == Counter({"P0 紧急": 9, "P1 高优先": 2, "P2 常规": 2})

TOTAL_TRANSFER_VALUE = q2(sum(a["value"] for a in opportunities))
TOTAL_FREIGHT = q2(sum(a["freight_cost"] for a in opportunities))
TOTAL_MARGIN_PROTECT = q2(sum(a["margin_protection"] for a in opportunities))
WEIGHTED_COST_RATIO = q6(D(TOTAL_FREIGHT) / D(TOTAL_TRANSFER_VALUE))
BENEFIT_COST_RATIO = q6(D(TOTAL_MARGIN_PROTECT) / D(TOTAL_FREIGHT))
FULL_PAIRED = sum(1 for r in deficit_results if r["status"] == "足额配对")
PARTIAL_PAIRED = sum(1 for r in deficit_results if r["status"] == "部分配对")
UNPAIRED = sum(1 for r in deficit_results if r["status"] == "未配对")
assert (FULL_PAIRED, PARTIAL_PAIRED, UNPAIRED) == (9, 2, 8)
assert TOTAL_TRANSFER_VALUE == Decimal("139487.60")
assert TOTAL_FREIGHT == Decimal("5562.00")
assert TOTAL_MARGIN_PROTECT == Decimal("46298.58")

# ============================================================
# 六、附件01 跨仓调拨机会扫描任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "仓库清单"
wh_rows = []
for w in WAREHOUSES:
    wh_rows.append([w["code"], w["name"], w["region"], w["city"], w["kind"], w["address"],
                    w["cutoff"], f"{SCAN_DATE.isoformat()}~{SCAN_END.isoformat()}", "纳入本次扫描"])
write_table(
    ws, 1,
    ["仓库编码", "仓库名称", "所属区域", "所在城市", "仓库类型", "仓库地址", "截单时间", "扫描期间", "扫描状态"],
    wh_rows,
    widths=[10, 20, 8, 8, 14, 34, 10, 24, 12],
    title=f"{ENTITY} · 附件01 跨仓调拨机会扫描仓库清单（{len(WAREHOUSES)}仓）",
    notes=["口径：扫描期间为2026-04-06至2026-04-19共14天（含首尾）；全部仓库使用同一库存可用口径与同一需求扫描窗口。"],
)
ws2 = wb.create_sheet("扫描任务")
task_rows = [
    ["扫描基准日", SCAN_DATE, "扫描窗口", f"{HORIZON_DAYS}天（{SCAN_DATE.isoformat()}至{SCAN_END.isoformat()}）"],
    ["扫描对象", f"{len(WAREHOUSES)}个仓库 × {len(SKUS)}个核心SKU", "扫描粒度", "仓库×SKU"],
    ["任务目标", "识别需求缺口与冗余库存，生成可执行的跨仓调拨机会", "结果用途", "供库存计划组生成调拨审批草稿"],
    ["可用库存口径", "在架库存-已预留库存-质检冻结+在途入库", "目标库存口径", "扫描期需求+安全库存"],
    ["时效口径", "以可用库存触及安全库存前的剩余天数作为要求到达窗口", "成本口径", "固定成本+调拨箱数×单箱变动成本"],
    ["责任分工", "库存计划组牵头，仓配运营组提供路径价格，商品中心确认SKU政策", "复核要求", "全部计数、箱数、金额与勾稽差必须闭合"],
]
write_table(
    ws2, 1, ["项目", "内容", "项目", "内容"], task_rows,
    fmts={2: DATE_FMT}, widths=[14, 56, 14, 56],
    title=f"{ENTITY} · 附件01 跨仓调拨机会扫描任务总账",
    notes=["口径：本附件只提供扫描范围、任务目标与统一口径；SKU政策见附件02，库存事实见附件03，路径价格见附件04，识别与初筛规则见附件05。"],
)
wb.save(os.path.join(ATT, "附件01_跨仓调拨机会扫描任务总账.xlsx"))
print("att01 done")

# ============================================================
# 七、附件02 SKU需求与库存政策
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU主数据"
sku_rows = []
for sku in SKUS:
    sku_rows.append([sku["sku"], sku["name"], sku["category"], sku["unit_cost"], sku["case_pack"],
                     sku["safety_days"], sku["margin_rate"], "核心动销SKU", "商品中心2026Q2政策版"])
write_table(
    ws, 1,
    ["SKU编码", "SKU名称", "品类", "单位进货成本元", "箱规件每箱", "安全库存天数", "毛利率", "商品状态", "政策版本"],
    sku_rows,
    fmts={4: NUM2_FMT, 5: INT_FMT, 6: INT_FMT, 7: PCT2_FMT},
    widths=[13, 24, 12, 14, 12, 12, 10, 12, 20],
    title=f"{ENTITY} · 附件02 SKU库存与成本政策（{len(SKUS)}个SKU）",
    notes=["口径：单位进货成本用于调拨货值与成本率测算；箱规用于缺口向上取整与冗余向下取整；毛利率仅用于机会经济价值估算，不视为最终财务收益。"],
)
ws2 = wb.create_sheet("仓SKU需求预测")
demand_rows = []
for r in scan_rows:
    demand_rows.append([r["wh"], r["wh_name"], r["sku"], r["sku_name"], r["category"],
                        r["daily_demand"], HORIZON_DAYS, SCAN_DATE, SCAN_END, "DEM-20260406-A"])
write_table(
    ws2, 1,
    ["仓库编码", "仓库名称", "SKU编码", "SKU名称", "品类", "日均需求件", "扫描天数", "预测起始日", "预测截止日", "预测版本"],
    demand_rows,
    fmts={6: INT_FMT, 7: INT_FMT, 8: DATE_FMT, 9: DATE_FMT},
    widths=[10, 20, 13, 24, 12, 12, 10, 12, 12, 18],
    title=f"{ENTITY} · 附件02 仓×SKU日均需求预测（{len(demand_rows)}行）",
    notes=["口径：日均需求为库存计划组2026-04-06冻结的14天滚动预测均值；扫描期需求=日均需求×扫描天数。预测表不包含库存水位结论。"],
)
ws3 = wb.create_sheet("政策口径")
policy_rows = [
    ["箱规取整", "需求缺口按箱规向上取整，冗余库存按箱规向下取整；同一SKU全仓使用同一箱规。"],
    ["安全库存", "安全库存=日均需求×SKU安全库存天数；安全库存天数按商品中心政策版本执行。"],
    ["目标库存", "目标库存=扫描期需求+安全库存；库存水位判断统一使用该目标。"],
    ["单位成本", "单位进货成本为不含税移动加权成本，用于估算调拨货值与物流成本率。"],
    ["毛利率", "毛利率为近90天滚动商品毛利率，用于估算毛利保障额；不得替代财务利润口径。"],
]
write_table(
    ws3, 1, ["政策主题", "政策口径"], policy_rows, widths=[14, 110],
    title=f"{ENTITY} · 附件02 SKU库存政策口径",
)
wb.save(os.path.join(ATT, "附件02_SKU需求与库存政策.xlsx"))
print("att02 done")

# ============================================================
# 八、附件03 多仓库存水位台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "库存水位明细"
inv_rows = []
for r in scan_rows:
    inv_rows.append([r["wh"], r["wh_name"], r["sku"], r["sku_name"], r["category"],
                     r["on_hand"], r["reserved"], r["quality_hold"], r["inbound"],
                     SCAN_DATE, "WMS-20260406-0600", "可售/在途口径已剔除残次待销毁"])
write_table(
    ws, 1,
    ["仓库编码", "仓库名称", "SKU编码", "SKU名称", "品类", "在架库存件", "已预留库存件",
     "质检冻结件", "在途入库件", "库存快照日", "快照批次", "库存状态说明"],
    inv_rows,
    fmts={6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: DATE_FMT},
    widths=[10, 20, 13, 24, 12, 12, 13, 12, 12, 12, 20, 34],
    title=f"{ENTITY} · 附件03 多仓库存水位台账（{len(inv_rows)}行）",
    notes=["口径：在架库存、已预留、质检冻结与在途入库均为2026-04-06 06:00 WMS快照；本表不提供可用库存、缺口、冗余或调拨结论，须由答题人按附件01口径计算。"],
)
ws2 = wb.create_sheet("字段口径")
field_rows = [
    ["在架库存件", "仓库物理在架可售及待检库存总量，未扣减任何占用。"],
    ["已预留库存件", "已售未出库、渠道锁定与门店补货预留数量。"],
    ["质检冻结件", "质量抽检、效期待核与批次冻结数量，不得参与调拨。"],
    ["在途入库件", "已发运且预计可在扫描窗口内入库的采购/退货在途数量。"],
    ["库存快照日", "全部仓库统一取2026-04-06 06:00库存快照。"],
    ["库存状态说明", "辅助说明字段，不改变数值口径。"],
]
write_table(
    ws2, 1, ["字段", "口径说明"], field_rows, widths=[16, 110],
    title=f"{ENTITY} · 附件03 库存字段口径",
)
wb.save(os.path.join(ATT, "附件03_多仓库存水位台账.xlsx"))
print("att03 done")

# ============================================================
# 九、附件04 仓间调拨路径成本时效表
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "路径明细"
route_rows = []
for rt in routes:
    route_rows.append([rt["route_id"], rt["src"], WH_BY_CODE[rt["src"]]["name"], rt["dst"],
                       WH_BY_CODE[rt["dst"]]["name"], rt["route_type"], rt["lane_type"],
                       rt["transit_days"], rt["fixed_cost"], rt["variable_cost"],
                       rt["min_cases"], rt["max_cases"], rt["status"], rt["cutoff"]])
write_table(
    ws, 1,
    ["路径ID", "调出仓编码", "调出仓名称", "调入仓编码", "调入仓名称", "路径类型", "线路类型",
     "运输时效天", "固定成本元", "变动成本元每箱", "最小箱数", "单批最大箱数", "路径状态", "截单时间"],
    route_rows,
    fmts={8: INT_FMT, 9: NUM2_FMT, 10: NUM2_FMT, 11: INT_FMT, 12: INT_FMT},
    widths=[16, 11, 20, 11, 20, 16, 12, 11, 12, 15, 10, 13, 10, 10],
    title=f"{ENTITY} · 附件04 仓间调拨路径成本时效表（{len(route_rows)}条路径）",
    notes=["口径：运输时效为截单后发运至调入仓可上架的自然日数；固定成本按单批次计，变动成本按箱计。停运路径仍保留在价格表中，初筛时必须显式排除。"],
)
ws2 = wb.create_sheet("成本时效口径")
lane_rows = [
    ["固定成本", "每个调拨批次一次性发生；同一批次多箱不分摊重复计费。"],
    ["变动成本", "按调拨箱数计费，金额=固定成本+调拨箱数×变动成本元每箱，ROUND_HALF_UP保留2位。"],
    ["运输时效", "自然日口径；若要求到达天数为1，仅同区当日/次晨路径可通过。"],
    ["批次约束", "调拨箱数必须满足路径最小箱数且不得超过单批最大箱数。"],
    ["停运约束", "路径状态为停运的候选必须判为路径停运，不得以中转或其他理由绕过。"],
]
write_table(
    ws2, 1, ["主题", "口径说明"], lane_rows, widths=[14, 110],
    title=f"{ENTITY} · 附件04 路径成本与时效口径",
)
wb.save(os.path.join(ATT, "附件04_仓间调拨路径成本时效表.xlsx"))
print("att04 done")

# ============================================================
# 十、附件05 调拨机会识别与初筛规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "识别规则"
rule_rows = [
    ["可用库存", "在架库存-已预留库存-质检冻结+在途入库"],
    ["扫描期需求", "日均需求×扫描天数；本任务扫描天数为14天"],
    ["安全库存", "日均需求×SKU安全库存天数"],
    ["目标库存", "扫描期需求+安全库存"],
    ["库存覆盖天数", "可用库存÷日均需求，保留2位小数"],
    ["需求缺口", "MAX(目标库存-可用库存,0)；缺口件数大于0判缺口"],
    ["冗余库存", "MAX(可用库存-目标库存,0)；冗余件数大于0判冗余"],
    ["水位平衡", "需求缺口与冗余库存同时为0判平衡"],
    ["缺口需求箱", "缺口件数÷箱规向上取整"],
    ["可释放箱", "冗余件数÷箱规向下取整"],
    ["安全触达剩余天", "MAX(1,INT((可用库存-安全库存)÷日均需求))；作为要求到达天数"],
]
write_table(
    ws, 1, ["规则主题", "计算口径"], rule_rows, widths=[18, 110],
    title=f"{ENTITY} · 附件05 跨仓调拨机会识别规则",
    notes=["口径：所有数量以最小销售单位件为基础，箱规仅用于调拨批次取整；任一仓×SKU只能同时落入缺口、冗余、平衡三种状态之一。"],
)
ws2 = wb.create_sheet("初筛阈值")
screen_rule_rows = [
    ["路径状态", "仅路径状态=启用的候选可进入后续测算", "不满足即判路径停运"],
    ["批次约束", "初始可配箱数必须≥路径最小箱数且≤单批最大箱数", "不满足即判批次不符"],
    ["时效约束", "运输时效天≤要求到达天数", "不满足即判时效超窗"],
    ["成本率阈值", "测算运费÷初始调拨货值≤8.000000%", "超过即判成本率超限"],
    ["判定顺序", "路径停运→批次不符→时效超窗→成本率超限→初筛通过", "同一候选只保留首个失败原因"],
    ["金额精度", "金额使用Decimal+ROUND_HALF_UP保留2位；比例保留6位小数", "禁止用浮点粗略截断替代"],
]
write_table(
    ws2, 1, ["初筛主题", "通过条件", "失败处理"], screen_rule_rows,
    widths=[16, 74, 42],
    title=f"{ENTITY} · 附件05 调拨路径成本时效初筛规则",
)
ws3 = wb.create_sheet("评分与优先级")
score_rows = [
    ["缺口紧迫度", "MAX(0,(目标覆盖天数-当前覆盖天数)÷目标覆盖天数)，权重50", "目标覆盖天数=扫描天数+安全库存天数"],
    ["补量影响度", "MIN(1,调拨数量÷(日均需求×扫描天数))，权重30", "反映本次调拨对扫描期需求的覆盖贡献"],
    ["成本余量度", "MAX(0,(8%-成本率)÷8%)，权重20", "成本率越低得分越高"],
    ["机会评分", "ROUND(50×缺口紧迫度+30×补量影响度+20×成本余量度,2)", "评分仅用于同一扫描批次内排序"],
    ["P0 紧急", "要求到达天数≤2", "24小时内锁定库存并发运"],
    ["P1 高优先", "要求到达天数为3至4", "48小时内完成调拨审批"],
    ["P2 常规", "要求到达天数≥5", "并入本周常规调拨批次"],
]
write_table(
    ws3, 1, ["主题", "计算或判定口径", "解释"], score_rows,
    widths=[16, 76, 44],
    title=f"{ENTITY} · 附件05 调拨机会评分与优先级规则",
)
wb.save(os.path.join(ATT, "附件05_调拨机会识别与初筛规范.xlsx"))
print("att05 done")

# ============================================================
# 十一、交付物：跨仓调拨机会识别底稿（真实公式+OOXML缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "机会识别结论总览"
ws_scan = wb.create_sheet("库存水位扫描")
ws_def = wb.create_sheet("缺口冗余配对")
ws_pair = wb.create_sheet("调拨路径候选")
ws_scr = wb.create_sheet("成本时效初筛")
ws_opp = wb.create_sheet("调拨机会清单")
ws_cls = wb.create_sheet("归集闭合校验")
ws_rep = wb.create_sheet("机会识别报告与建议")

SCAN_S = "'库存水位扫描'"
DEF_S = "'缺口冗余配对'"
PAIR_S = "'调拨路径候选'"
SCR_S = "'成本时效初筛'"
OPP_S = "'调拨机会清单'"
CLS_S = "'归集闭合校验'"
SCAN_FIRST, SCAN_LAST = 4, 4 + SCAN_N - 1                  # 4..51
DEF_FIRST, DEF_LAST = 4, 4 + len(deficit_results) - 1       # 4..22
PAIR_FIRST, PAIR_LAST = 4, 4 + len(pair_candidates) - 1     # 4..41
SCR_FIRST, SCR_LAST = 4, 4 + len(screen_rows) - 1           # 4..61
OPP_FIRST, OPP_LAST = 4, 4 + len(opportunities) - 1         # 4..16
DEF_TOTAL = DEF_LAST + 1

# ---- Sheet2 库存水位扫描 ----
scan_head = ["仓库编码", "仓库名称", "SKU编码", "SKU名称", "品类", "箱规件每箱", "单位成本元",
             "日均需求件", "安全库存天数", "在架库存件", "已预留库存件", "质检冻结件", "在途入库件",
             "可用库存件", "扫描期需求件", "安全库存件", "目标库存件", "覆盖天数", "缺口件", "冗余件",
             "水位状态", "缺口需求箱", "可释放箱", "安全触达剩余天", "扫描说明"]
for col, h in enumerate(scan_head, 1):
    put(ws_scan, 3, col, h, bold=True, fill=HDR_FILL)
ws_scan.cell(row=1, column=1,
             value=f"{ENTITY} · 多仓库存水位扫描（{len(WAREHOUSES)}仓×{len(SKUS)}SKU，{HORIZON_DAYS}天）").font = TITLE_FONT
ws_scan.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(scan_head))
for i, r in enumerate(scan_rows, SCAN_FIRST):
    vals = [
        r["wh"], r["wh_name"], r["sku"], r["sku_name"], r["category"], r["case_pack"], r["unit_cost"],
        r["daily_demand"], r["safety_days"], r["on_hand"], r["reserved"], r["quality_hold"], r["inbound"],
        (f"=J{i}-K{i}-L{i}+M{i}", r["available"]),
        (f"=H{i}*{HORIZON_DAYS}", r["horizon_demand"]),
        (f"=H{i}*I{i}", r["safety_stock"]),
        (f"=O{i}+P{i}", r["target_stock"]),
        (f"=IF(H{i}>0,ROUND(N{i}/H{i},2),999)", r["coverage"]),
        (f"=MAX(Q{i}-N{i},0)", r["gap_units"]),
        (f"=MAX(N{i}-Q{i},0)", r["surplus_units"]),
        (f"=IF(S{i}>0,\"缺口\",IF(T{i}>0,\"冗余\",\"平衡\"))", r["status"]),
        (f"=IF(S{i}>0,CEILING(S{i}/F{i},1),0)", r["gap_cases"]),
        (f"=IF(T{i}>0,FLOOR(T{i}/F{i},1),0)", r["release_cases"]),
        (f"=IF(H{i}>0,MAX(1,INT((N{i}-P{i})/H{i})),99)", r["slack_days"]),
        r["note"],
    ]
    fmts = {6: INT_FMT, 7: NUM2_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT,
            12: INT_FMT, 13: INT_FMT, 14: INT_FMT, 15: INT_FMT, 16: INT_FMT, 17: INT_FMT,
            18: NUM2_FMT, 19: INT_FMT, 20: INT_FMT, 22: INT_FMT, 23: INT_FMT, 24: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_scan, i, col, val, fmt=fmts.get(col))
autowidth(ws_scan, [10, 20, 13, 24, 12, 11, 12, 11, 12, 12, 13, 12, 12, 12, 13, 12, 12,
                    10, 11, 11, 10, 11, 10, 14, 34])
wrap_all(ws_scan)
print("scan sheet done")

# ---- Sheet3 缺口冗余配对 ----
def_head = ["缺口ID", "SKU编码", "SKU名称", "单位成本元", "调入仓编码", "调入仓名称", "日均需求件",
            "覆盖天数", "缺口件", "缺口需求箱", "已配对箱", "未配对箱", "配对状态", "缺口货值元",
            "主要未配原因", "处置提示"]
for col, h in enumerate(def_head, 1):
    put(ws_def, 3, col, h, bold=True, fill=HDR_FILL)
ws_def.cell(row=1, column=1,
            value=f"{ENTITY} · 需求缺口与冗余库存配对结果（{len(deficit_results)}个缺口仓SKU）").font = TITLE_FONT
ws_def.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(def_head))
for idx, r in enumerate(deficit_results, 0):
    i = DEF_FIRST + idx
    gap_value = q2(D(r["gap_units"]) * r["unit_cost"])
    action = "缺口已锁定" if r["status"] == "足额配对" else "需同步评估采购补货或跨区拼批"
    vals = [
        f"GAP-{idx + 1:03d}", r["sku"], r["sku_name"], r["unit_cost"], r["dst"], r["dst_name"],
        (f"=SUMIFS({SCAN_S}!$H${SCAN_FIRST}:$H${SCAN_LAST},{SCAN_S}!$C${SCAN_FIRST}:$C${SCAN_LAST},B{i},{SCAN_S}!$A${SCAN_FIRST}:$A${SCAN_LAST},E{i})", r["daily_demand"]),
        (f"=SUMIFS({SCAN_S}!$R${SCAN_FIRST}:$R${SCAN_LAST},{SCAN_S}!$C${SCAN_FIRST}:$C${SCAN_LAST},B{i},{SCAN_S}!$A${SCAN_FIRST}:$A${SCAN_LAST},E{i})", r["coverage"]),
        (f"=SUMIFS({SCAN_S}!$S${SCAN_FIRST}:$S${SCAN_LAST},{SCAN_S}!$C${SCAN_FIRST}:$C${SCAN_LAST},B{i},{SCAN_S}!$A${SCAN_FIRST}:$A${SCAN_LAST},E{i})", r["gap_units"]),
        (f"=SUMIFS({SCAN_S}!$V${SCAN_FIRST}:$V${SCAN_LAST},{SCAN_S}!$C${SCAN_FIRST}:$C${SCAN_LAST},B{i},{SCAN_S}!$A${SCAN_FIRST}:$A${SCAN_LAST},E{i})", r["need_cases"]),
        (f"=SUMIFS({OPP_S}!$I${OPP_FIRST}:$I${OPP_LAST},{OPP_S}!$B${OPP_FIRST}:$B${OPP_LAST},B{i},{OPP_S}!$F${OPP_FIRST}:$F${OPP_LAST},E{i})", r["allocated_cases"]),
        (f"=J{i}-K{i}", r["unmet_cases"]),
        (f"=IF(L{i}=0,\"足额配对\",IF(K{i}>0,\"部分配对\",\"未配对\"))", r["status"]),
        (f"=ROUND(I{i}*D{i},2)", gap_value),
        r["reason"],
        (f"=IF(M{i}=\"足额配对\",\"缺口已锁定\",\"需同步评估采购补货或跨区拼批\")", action),
    ]
    fmts = {4: NUM2_FMT, 7: INT_FMT, 8: NUM2_FMT, 9: INT_FMT, 10: INT_FMT,
            11: INT_FMT, 12: INT_FMT, 14: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_def, i, col, val, fmt=fmts.get(col))
# 合计行
put(ws_def, DEF_TOTAL, 1, "合计", bold=True)
for col, formula, cache, fmt in [
    (9, f"=SUM(I{DEF_FIRST}:I{DEF_LAST})", TOTAL_GAP_UNITS, INT_FMT),
    (10, f"=SUM(J{DEF_FIRST}:J{DEF_LAST})", TOTAL_GAP_CASES, INT_FMT),
    (11, f"=SUM(K{DEF_FIRST}:K{DEF_LAST})", ALLOC_CASES, INT_FMT),
    (12, f"=SUM(L{DEF_FIRST}:L{DEF_LAST})", UNMET_CASES, INT_FMT),
    (14, f"=SUM(N{DEF_FIRST}:N{DEF_LAST})", q2(sum(D(r["gap_units"]) * r["unit_cost"] for r in deficit_results)), NUM2_FMT),
]:
    put(ws_def, DEF_TOTAL, col, (formula, cache), fmt=fmt, bold=True)
autowidth(ws_def, [10, 13, 24, 12, 11, 20, 11, 10, 10, 11, 10, 10, 10, 13, 42, 30])
wrap_all(ws_def)
print("deficit pairing sheet done")

# ---- Sheet4 调拨路径候选（配对级汇总） ----
pair_head = ["配对候选ID", "SKU编码", "SKU名称", "调出仓编码", "调出仓名称", "调入仓编码", "调入仓名称",
             "初始可配箱", "初始可配数量件", "候选路径数", "合规路径数", "最低测算运费元", "最快时效天",
             "初筛结论", "入选机会数", "候选说明"]
for col, h in enumerate(pair_head, 1):
    put(ws_pair, 3, col, h, bold=True, fill=HDR_FILL)
ws_pair.cell(row=1, column=1,
             value=f"{ENTITY} · 缺口×冗余配对路径候选（{len(pair_candidates)}个配对）").font = TITLE_FONT
ws_pair.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(pair_head))
selected_pair_counts = Counter((a["sku"], a["src"], a["dst"]) for a in opportunities)
for idx, p in enumerate(pair_candidates, 0):
    i = PAIR_FIRST + idx
    start, end = pair_route_span[p["pair_id"]]
    sr1, sr2 = start + SCR_FIRST - 1, end + SCR_FIRST - 1
    rows_for_pair = [x for x in screen_rows if x["pair_id"] == p["pair_id"]]
    pass_n = sum(1 for x in rows_for_pair if x["verdict"] == "初筛通过")
    min_cost = min(x["cost"] for x in rows_for_pair)
    fastest = min(x["transit_days"] for x in rows_for_pair)
    sel_n = selected_pair_counts[(p["sku"], p["src"], p["dst"])]
    conclusion = "有合规路径" if pass_n else "无合规路径"
    if sel_n:
        note = "已进入机会清单"
    elif pass_n:
        note = "合规但未被最低成本或余额序列选中"
    else:
        note = "全部路径初筛失败"
    vals = [
        p["pair_id"], p["sku"], p["sku_name"], p["src"], p["src_name"], p["dst"], p["dst_name"],
        (f"=MIN(SUMIFS({SCAN_S}!$V${SCAN_FIRST}:$V${SCAN_LAST},{SCAN_S}!$C${SCAN_FIRST}:$C${SCAN_LAST},B{i},{SCAN_S}!$A${SCAN_FIRST}:$A${SCAN_LAST},F{i}),"
         f"SUMIFS({SCAN_S}!$W${SCAN_FIRST}:$W${SCAN_LAST},{SCAN_S}!$C${SCAN_FIRST}:$C${SCAN_LAST},B{i},{SCAN_S}!$A${SCAN_FIRST}:$A${SCAN_LAST},D{i}))",
         p["initial_cases"]),
        (f"=H{i}*SUMIFS({SCAN_S}!$F${SCAN_FIRST}:$F${SCAN_LAST},{SCAN_S}!$C${SCAN_FIRST}:$C${SCAN_LAST},B{i},{SCAN_S}!$A${SCAN_FIRST}:$A${SCAN_LAST},F{i})",
         p["initial_cases"] * p["case_pack"]),
        (f"=COUNTIFS({SCR_S}!$B${SCR_FIRST}:$B${SCR_LAST},A{i})", len(rows_for_pair)),
        (f"=COUNTIFS({SCR_S}!$B${SCR_FIRST}:$B${SCR_LAST},A{i},{SCR_S}!$Y${SCR_FIRST}:$Y${SCR_LAST},\"初筛通过\")", pass_n),
        (f"=MIN({SCR_S}!$O${sr1}:$O${sr2})", min_cost),
        (f"=MIN({SCR_S}!$Q${sr1}:$Q${sr2})", fastest),
        (f"=IF(K{i}>0,\"有合规路径\",\"无合规路径\")", conclusion),
        (f"=COUNTIFS({OPP_S}!$B${OPP_FIRST}:$B${OPP_LAST},B{i},{OPP_S}!$D${OPP_FIRST}:$D${OPP_LAST},D{i},{OPP_S}!$F${OPP_FIRST}:$F${OPP_LAST},F{i})", sel_n),
        note,
    ]
    fmts = {8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: NUM2_FMT, 13: INT_FMT, 15: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_pair, i, col, val, fmt=fmts.get(col))
autowidth(ws_pair, [12, 13, 24, 11, 20, 11, 20, 11, 13, 11, 11, 14, 11, 12, 11, 36])
wrap_all(ws_pair)
print("pair candidate sheet done")

# ---- Sheet5 成本时效初筛（路径级明细） ----
scr_head = ["候选明细ID", "配对候选ID", "SKU编码", "调出仓编码", "调入仓编码", "路径ID", "路径类型",
            "初始可配箱", "箱规件每箱", "初始可配数量件", "单位成本元", "初始调拨货值元",
            "固定成本元", "变动成本元每箱", "测算运费元", "成本率", "运输时效天", "要求到达天数",
            "路径状态", "最小箱数", "单批最大箱数", "批次判定", "时效判定", "成本判定", "综合初筛", "是否入选"]
for col, h in enumerate(scr_head, 1):
    put(ws_scr, 3, col, h, bold=True, fill=HDR_FILL)
ws_scr.cell(row=1, column=1,
            value=f"{ENTITY} · 调拨路径成本时效初筛（{len(screen_rows)}条路径候选）").font = TITLE_FONT
ws_scr.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(scr_head))
selected_route_keys = {(a["sku"], a["src"], a["dst"], a["route_id"]) for a in opportunities}
for idx, r in enumerate(screen_rows, 0):
    i = SCR_FIRST + idx
    batch_text = "通过" if r["batch_ok"] else "批次不符"
    time_text = "通过" if r["time_ok"] else "时效超窗"
    cost_text = "通过" if r["cost_ratio"] <= MAX_COST_RATIO else "成本率超限"
    selected = "入选" if (r["sku"], r["src"], r["dst"], r["route_id"]) in selected_route_keys else "未入选"
    vals = [
        r["screen_id"], r["pair_id"], r["sku"], r["src"], r["dst"], r["route_id"], r["route_type"],
        (f"=SUMIFS({PAIR_S}!$H${PAIR_FIRST}:$H${PAIR_LAST},{PAIR_S}!$A${PAIR_FIRST}:$A${PAIR_LAST},B{i})", r["initial_cases"]),
        r["case_pack"],
        (f"=H{i}*I{i}", r["qty"]),
        r["unit_cost"],
        (f"=ROUND(J{i}*K{i},2)", r["value"]),
        r["fixed_cost"], r["variable_cost"],
        (f"=ROUND(M{i}+H{i}*N{i},2)", r["cost"]),
        (f"=IF(L{i}>0,ROUND(O{i}/L{i},6),0)", r["cost_ratio"]),
        r["transit_days"],
        (f"=SUMIFS({SCAN_S}!$X${SCAN_FIRST}:$X${SCAN_LAST},{SCAN_S}!$C${SCAN_FIRST}:$C${SCAN_LAST},C{i},{SCAN_S}!$A${SCAN_FIRST}:$A${SCAN_LAST},E{i})", r["required_days"]),
        r["route_status"], r["min_cases"], r["max_cases"],
        (f"=IF(AND(H{i}>=T{i},H{i}<=U{i}),\"通过\",\"批次不符\")", batch_text),
        (f"=IF(Q{i}<=R{i},\"通过\",\"时效超窗\")", time_text),
        (f"=IF(P{i}<={MAX_COST_RATIO},\"通过\",\"成本率超限\")", cost_text),
        (f"=IF(S{i}<>\"启用\",\"路径停运\",IF(V{i}<>\"通过\",\"批次不符\",IF(W{i}<>\"通过\",\"时效超窗\",IF(X{i}<>\"通过\",\"成本率超限\",\"初筛通过\"))))", r["verdict"]),
        (f"=IF(COUNTIFS({OPP_S}!$B${OPP_FIRST}:$B${OPP_LAST},C{i},{OPP_S}!$D${OPP_FIRST}:$D${OPP_LAST},D{i},{OPP_S}!$F${OPP_FIRST}:$F${OPP_LAST},E{i},{OPP_S}!$H${OPP_FIRST}:$H${OPP_LAST},F{i})>0,\"入选\",\"未入选\")", selected),
    ]
    fmts = {8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: NUM2_FMT, 12: NUM2_FMT, 13: NUM2_FMT,
            14: NUM2_FMT, 15: NUM2_FMT, 16: PCT6_FMT, 17: INT_FMT, 18: INT_FMT,
            20: INT_FMT, 21: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_scr, i, col, val, fmt=fmts.get(col))
autowidth(ws_scr, [12, 12, 13, 11, 11, 16, 16, 11, 11, 14, 12, 14, 12, 15, 12, 11,
                   11, 12, 10, 10, 13, 10, 10, 10, 12, 10])
wrap_all(ws_scr)
print("screening sheet done")

# ---- Sheet6 调拨机会清单 ----
opp_head = ["机会ID", "SKU编码", "SKU名称", "调出仓编码", "调出仓名称", "调入仓编码", "调入仓名称",
            "路径ID", "调拨箱数", "箱规件每箱", "调拨数量件", "单位成本元", "调拨货值元", "毛利率",
            "毛利保障额元", "固定成本元", "变动成本元每箱", "测算运费元", "成本率", "收益成本比",
            "运输时效天", "时效要求天", "预计到达日期", "要求到达日期", "当前覆盖天数", "目标覆盖天数",
            "缺口件", "日均需求件", "补量影响度", "成本余量度", "机会评分", "优先级", "评分排名", "建议动作"]
for col, h in enumerate(opp_head, 1):
    put(ws_opp, 3, col, h, bold=True, fill=HDR_FILL)
ws_opp.cell(row=1, column=1,
            value=f"{ENTITY} · 跨仓调拨机会清单（{len(opportunities)}项）").font = TITLE_FONT
ws_opp.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(opp_head))
for idx, a in enumerate(opportunities, 0):
    i = OPP_FIRST + idx
    vals = [
        a["opportunity_id"], a["sku"], a["sku_name"], a["src"], a["src_name"], a["dst"], a["dst_name"],
        a["route_id"], a["cases"], a["case_pack"],
        (f"=I{i}*J{i}", a["qty"]),
        a["unit_cost"],
        (f"=ROUND(K{i}*L{i},2)", a["value"]),
        a["margin_rate"],
        (f"=ROUND(M{i}*N{i},2)", a["margin_protection"]),
        a["fixed_cost"], a["variable_cost"],
        (f"=ROUND(P{i}+I{i}*Q{i},2)", a["freight_cost"]),
        (f"=IF(M{i}>0,ROUND(R{i}/M{i},6),0)", a["cost_ratio"]),
        (f"=IF(R{i}>0,ROUND(O{i}/R{i},6),0)", a["benefit_cost_ratio"]),
        a["transit_days"], a["required_days"],
        (f"=DATE({SCAN_DATE.year},{SCAN_DATE.month},{SCAN_DATE.day})+U{i}", excel_serial(a["arrive_date"])),
        (f"=DATE({SCAN_DATE.year},{SCAN_DATE.month},{SCAN_DATE.day})+V{i}", excel_serial(a["required_date"])),
        a["coverage"], a["target_cover"], a["gap_units"], a["daily_demand"],
        (f"=MIN(1,K{i}/(AB{i}*{HORIZON_DAYS}))", a["impact_ratio"]),
        (f"=MAX(0,({MAX_COST_RATIO}-S{i})/{MAX_COST_RATIO})", a["econ_headroom"]),
        (f"=ROUND(50*MAX(0,(Z{i}-Y{i})/Z{i})+30*AC{i}+20*AD{i},2)", a["score"]),
        (f"=IF(V{i}<=2,\"P0 紧急\",IF(V{i}<=4,\"P1 高优先\",\"P2 常规\"))", a["priority"]),
        (f"=RANK(AE{i},$AE${OPP_FIRST}:$AE${OPP_LAST},0)", a["rank"]),
        (f"=IF(AF{i}=\"P0 紧急\",\"24小时内锁定库存并发运\",IF(AF{i}=\"P1 高优先\",\"48小时内完成调拨审批\",\"并入本周常规调拨批次\"))", a["action"]),
    ]
    fmts = {9: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: NUM2_FMT, 13: NUM2_FMT, 14: PCT2_FMT,
            15: NUM2_FMT, 16: NUM2_FMT, 17: NUM2_FMT, 18: NUM2_FMT, 19: PCT6_FMT,
            20: RATIO6_FMT, 21: INT_FMT, 22: INT_FMT, 23: DATE_FMT, 24: DATE_FMT,
            25: NUM2_FMT, 26: INT_FMT, 27: INT_FMT, 28: INT_FMT, 29: RATIO6_FMT,
            30: RATIO6_FMT, 31: NUM2_FMT, 33: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_opp, i, col, val, fmt=fmts.get(col))
# 合计行
opp_total_row = OPP_LAST + 1
put(ws_opp, opp_total_row, 1, "合计", bold=True)
for col, formula, cache, fmt in [
    (9, f"=SUM(I{OPP_FIRST}:I{OPP_LAST})", ALLOC_CASES, INT_FMT),
    (11, f"=SUM(K{OPP_FIRST}:K{OPP_LAST})", ALLOC_UNITS, INT_FMT),
    (13, f"=SUM(M{OPP_FIRST}:M{OPP_LAST})", TOTAL_TRANSFER_VALUE, NUM2_FMT),
    (15, f"=SUM(O{OPP_FIRST}:O{OPP_LAST})", TOTAL_MARGIN_PROTECT, NUM2_FMT),
    (18, f"=SUM(R{OPP_FIRST}:R{OPP_LAST})", TOTAL_FREIGHT, NUM2_FMT),
]:
    put(ws_opp, opp_total_row, col, (formula, cache), fmt=fmt, bold=True)
autowidth(ws_opp, [10, 13, 24, 11, 20, 11, 20, 16, 10, 11, 12, 12, 13, 9, 14, 12, 15, 12,
                   11, 11, 11, 11, 12, 12, 12, 12, 10, 11, 11, 11, 10, 10, 10, 30])
wrap_all(ws_opp)
print("opportunity sheet done")

# ---- Sheet7 归集闭合校验 ----
ws_cls.cell(row=1, column=1, value=f"{ENTITY} · 跨仓调拨机会归集闭合校验").font = TITLE_FONT
ws_cls.merge_cells(start_row=1, start_column=1, end_row=1, end_column=7)
cls_head = ["校验项目", "左侧口径值", "右侧口径值", "绝对差", "判定", "左侧来源", "右侧来源"]
for col, h in enumerate(cls_head, 1):
    put(ws_cls, 3, col, h, bold=True, fill=HDR_FILL)

# 右侧 SKU 金额勾稽表（同一工作表 I:N 列）
ws_cls.cell(row=1, column=9, value="SKU维度金额勾稽").font = TITLE_FONT
sku_sum_head = ["SKU编码", "调拨箱数", "调拨数量件", "调拨货值元", "测算运费元", "毛利保障额元"]
for col, h in enumerate(sku_sum_head, 9):
    put(ws_cls, 3, col, h, bold=True, fill=HDR_FILL)
SKU_SUM_FIRST = 4
for idx, sku in enumerate(SKUS, SKU_SUM_FIRST):
    vals = [
        sku["sku"],
        (f"=SUMIFS({OPP_S}!$I${OPP_FIRST}:$I${OPP_LAST},{OPP_S}!$B${OPP_FIRST}:$B${OPP_LAST},I{idx})",
         sum(a["cases"] for a in opportunities if a["sku"] == sku["sku"])),
        (f"=SUMIFS({OPP_S}!$K${OPP_FIRST}:$K${OPP_LAST},{OPP_S}!$B${OPP_FIRST}:$B${OPP_LAST},I{idx})",
         sum(a["qty"] for a in opportunities if a["sku"] == sku["sku"])),
        (f"=SUMIFS({OPP_S}!$M${OPP_FIRST}:$M${OPP_LAST},{OPP_S}!$B${OPP_FIRST}:$B${OPP_LAST},I{idx})",
         q2(sum(a["value"] for a in opportunities if a["sku"] == sku["sku"]))),
        (f"=SUMIFS({OPP_S}!$R${OPP_FIRST}:$R${OPP_LAST},{OPP_S}!$B${OPP_FIRST}:$B${OPP_LAST},I{idx})",
         q2(sum(a["freight_cost"] for a in opportunities if a["sku"] == sku["sku"]))),
        (f"=SUMIFS({OPP_S}!$O${OPP_FIRST}:$O${OPP_LAST},{OPP_S}!$B${OPP_FIRST}:$B${OPP_LAST},I{idx})",
         q2(sum(a["margin_protection"] for a in opportunities if a["sku"] == sku["sku"]))),
    ]
    for col, val in enumerate(vals, 9):
        fmt = INT_FMT if col in (10, 11) else NUM2_FMT if col in (12, 13, 14) else None
        put(ws_cls, idx, col, val, fmt=fmt)
SKU_SUM_LAST = SKU_SUM_FIRST + len(SKUS) - 1
SKU_SUM_TOTAL = SKU_SUM_LAST + 1
put(ws_cls, SKU_SUM_TOTAL, 9, "合计", bold=True)
for col, cache in [
    (10, ALLOC_CASES), (11, ALLOC_UNITS), (12, TOTAL_TRANSFER_VALUE),
    (13, TOTAL_FREIGHT), (14, TOTAL_MARGIN_PROTECT),
]:
    letter = get_column_letter(col)
    put(ws_cls, SKU_SUM_TOTAL, col,
        (f"=SUM({letter}{SKU_SUM_FIRST}:{letter}{SKU_SUM_LAST})", cache),
        fmt=INT_FMT if col in (10, 11) else NUM2_FMT, bold=True)

scan_status_range = f"{SCAN_S}!$U${SCAN_FIRST}:$U${SCAN_LAST}"
scr_verdict_range = f"{SCR_S}!$Y${SCR_FIRST}:$Y${SCR_LAST}"
cls_rows = [
    ("水位状态计数闭合",
     f"=COUNTA({SCAN_S}!$A${SCAN_FIRST}:$A${SCAN_LAST})",
     f"=COUNTIF({scan_status_range},\"缺口\")+COUNTIF({scan_status_range},\"冗余\")+COUNTIF({scan_status_range},\"平衡\")",
     SCAN_N, SCAN_N, INT_FMT, "库存水位扫描", "缺口+冗余+平衡计数"),
    ("缺口行计数闭合",
     f"=COUNTIF({scan_status_range},\"缺口\")",
     f"=COUNTA({DEF_S}!$A${DEF_FIRST}:$A${DEF_LAST})",
     len(gap_rows), len(deficit_results), INT_FMT, "库存水位扫描", "缺口冗余配对"),
    ("缺口需求箱闭合",
     f"=SUM({SCAN_S}!$V${SCAN_FIRST}:$V${SCAN_LAST})",
     f"=SUM({DEF_S}!$J${DEF_FIRST}:$J${DEF_LAST})",
     TOTAL_GAP_CASES, TOTAL_GAP_CASES, INT_FMT, "库存水位扫描", "缺口冗余配对"),
    ("已配对箱闭合",
     f"=SUM({DEF_S}!$K${DEF_FIRST}:$K${DEF_LAST})",
     f"=SUM({OPP_S}!$I${OPP_FIRST}:$I${OPP_LAST})",
     ALLOC_CASES, ALLOC_CASES, INT_FMT, "缺口冗余配对", "调拨机会清单"),
    ("未配对箱闭合",
     f"=SUM({DEF_S}!$L${DEF_FIRST}:$L${DEF_LAST})",
     f"=SUM({SCAN_S}!$V${SCAN_FIRST}:$V${SCAN_LAST})-SUM({OPP_S}!$I${OPP_FIRST}:$I${OPP_LAST})",
     UNMET_CASES, UNMET_CASES, INT_FMT, "缺口冗余配对", "扫描缺口需求箱-机会调拨箱"),
    ("路径候选行数闭合",
     f"=SUM({PAIR_S}!$J${PAIR_FIRST}:$J${PAIR_LAST})",
     f"=COUNTA({SCR_S}!$A${SCR_FIRST}:$A${SCR_LAST})",
     len(screen_rows), len(screen_rows), INT_FMT, "调拨路径候选", "成本时效初筛"),
    ("初筛结果计数闭合",
     f"=COUNTA({SCR_S}!$A${SCR_FIRST}:$A${SCR_LAST})",
     f"=COUNTIF({scr_verdict_range},\"初筛通过\")+COUNTIF({scr_verdict_range},\"时效超窗\")+COUNTIF({scr_verdict_range},\"成本率超限\")+COUNTIF({scr_verdict_range},\"路径停运\")+COUNTIF({scr_verdict_range},\"批次不符\")",
     len(screen_rows), len(screen_rows), INT_FMT, "成本时效初筛", "通过+全部失败原因"),
    ("调拨箱数闭合",
     f"=SUM({OPP_S}!$I${OPP_FIRST}:$I${OPP_LAST})",
     f"=J{SKU_SUM_TOTAL}",
     ALLOC_CASES, ALLOC_CASES, INT_FMT, "调拨机会清单", "SKU维度金额勾稽"),
    ("调拨数量闭合",
     f"=SUM({OPP_S}!$K${OPP_FIRST}:$K${OPP_LAST})",
     f"=K{SKU_SUM_TOTAL}",
     ALLOC_UNITS, ALLOC_UNITS, INT_FMT, "调拨机会清单", "SKU维度金额勾稽"),
    ("调拨货值闭合",
     f"=SUM({OPP_S}!$M${OPP_FIRST}:$M${OPP_LAST})",
     f"=L{SKU_SUM_TOTAL}",
     TOTAL_TRANSFER_VALUE, TOTAL_TRANSFER_VALUE, NUM2_FMT, "调拨机会清单", "SKU维度金额勾稽"),
    ("测算运费闭合",
     f"=SUM({OPP_S}!$R${OPP_FIRST}:$R${OPP_LAST})",
     f"=M{SKU_SUM_TOTAL}",
     TOTAL_FREIGHT, TOTAL_FREIGHT, NUM2_FMT, "调拨机会清单", "SKU维度金额勾稽"),
    ("毛利保障额闭合",
     f"=SUM({OPP_S}!$O${OPP_FIRST}:$O${OPP_LAST})",
     f"=N{SKU_SUM_TOTAL}",
     TOTAL_MARGIN_PROTECT, TOTAL_MARGIN_PROTECT, NUM2_FMT, "调拨机会清单", "SKU维度金额勾稽"),
]
CLS_FIRST = 4
for idx, rowdef in enumerate(cls_rows, CLS_FIRST):
    name, lf, rf, lcache, rcache, fmt, lsrc, rsrc = rowdef
    put(ws_cls, idx, 1, name)
    put(ws_cls, idx, 2, (lf, lcache), fmt=fmt)
    put(ws_cls, idx, 3, (rf, rcache), fmt=fmt)
    is_money = fmt == NUM2_FMT
    diff_formula = f"=ROUND(ABS(B{idx}-C{idx}),2)" if is_money else f"=ABS(B{idx}-C{idx})"
    put(ws_cls, idx, 4, (diff_formula, Decimal("0")), fmt=fmt)
    put(ws_cls, idx, 5, (f"=IF(D{idx}=0,\"通过\",\"不通过\")", "通过"))
    put(ws_cls, idx, 6, lsrc)
    put(ws_cls, idx, 7, rsrc)
CLS_LAST = CLS_FIRST + len(cls_rows) - 1
autowidth(ws_cls, [22, 15, 15, 10, 10, 24, 30, 3, 13, 11, 12, 14, 13, 14])
wrap_all(ws_cls)
print("closure sheet done")

# ---- Sheet1 机会识别结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 跨仓调拨机会识别结论总览（{SCAN_DATE.isoformat()}，{HORIZON_DAYS}天）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=5)
for col, h in enumerate(["指标", "数值", "单位", "口径", "来源"], 1):
    put(ws, 3, col, h, bold=True, fill=HDR_FILL)
summary_rows = [
    ("扫描仓库数", f"=COUNTA({SCAN_S}!$A${SCAN_FIRST}:$A${SCAN_LAST})/{len(SKUS)}", len(WAREHOUSES), "个", "扫描行数÷SKU数", "库存水位扫描", INT_FMT),
    ("扫描SKU数", f"=COUNTA({SCAN_S}!$A${SCAN_FIRST}:$A${SCAN_LAST})/{len(WAREHOUSES)}", len(SKUS), "个", "扫描行数÷仓库数", "库存水位扫描", INT_FMT),
    ("扫描行数", f"=COUNTA({SCAN_S}!$A${SCAN_FIRST}:$A${SCAN_LAST})", SCAN_N, "行", "仓库×SKU", "库存水位扫描", INT_FMT),
    ("扫描天数", f"={HORIZON_DAYS}", HORIZON_DAYS, "天", "2026-04-06至2026-04-19含首尾", "附件01", INT_FMT),
    ("缺口行数", f"=COUNTIF({scan_status_range},\"缺口\")", len(gap_rows), "行", "缺口件>0", "库存水位扫描", INT_FMT),
    ("冗余行数", f"=COUNTIF({scan_status_range},\"冗余\")", len(surplus_rows), "行", "冗余件>0", "库存水位扫描", INT_FMT),
    ("平衡行数", f"=COUNTIF({scan_status_range},\"平衡\")", len(balanced_rows), "行", "缺口件=冗余件=0", "库存水位扫描", INT_FMT),
    ("缺口总量", f"=SUM({SCAN_S}!$S${SCAN_FIRST}:$S${SCAN_LAST})", TOTAL_GAP_UNITS, "件", "目标库存-可用库存", "库存水位扫描", INT_FMT),
    ("冗余总量", f"=SUM({SCAN_S}!$T${SCAN_FIRST}:$T${SCAN_LAST})", TOTAL_SURPLUS_UNITS, "件", "可用库存-目标库存", "库存水位扫描", INT_FMT),
    ("缺口需求箱", f"=SUM({SCAN_S}!$V${SCAN_FIRST}:$V${SCAN_LAST})", TOTAL_GAP_CASES, "箱", "缺口按箱规向上取整", "库存水位扫描", INT_FMT),
    ("缺口需求折算数量", f"=SUMPRODUCT({SCAN_S}!$V${SCAN_FIRST}:$V${SCAN_LAST},{SCAN_S}!$F${SCAN_FIRST}:$F${SCAN_LAST})", ROUNDED_GAP_UNITS, "件", "缺口需求箱×箱规", "库存水位扫描", INT_FMT),
    ("可释放箱", f"=SUM({SCAN_S}!$W${SCAN_FIRST}:$W${SCAN_LAST})", TOTAL_RELEASE_CASES, "箱", "冗余按箱规向下取整", "库存水位扫描", INT_FMT),
    ("配对候选数", f"=COUNTA({PAIR_S}!$A${PAIR_FIRST}:$A${PAIR_LAST})", len(pair_candidates), "个", "同SKU缺口仓×冗余仓", "调拨路径候选", INT_FMT),
    ("路径候选数", f"=COUNTA({SCR_S}!$A${SCR_FIRST}:$A${SCR_LAST})", len(screen_rows), "条", "配对下全部直达/中转路径", "成本时效初筛", INT_FMT),
    ("初筛通过路径数", f"=COUNTIF({scr_verdict_range},\"初筛通过\")", SCREEN_PASS, "条", "状态/批次/时效/成本均通过", "成本时效初筛", INT_FMT),
    ("初筛失败路径数", f"=COUNTA({SCR_S}!$A${SCR_FIRST}:$A${SCR_LAST})-COUNTIF({scr_verdict_range},\"初筛通过\")", SCREEN_REJECT, "条", "首个失败原因口径", "成本时效初筛", INT_FMT),
    ("时效超窗路径数", f"=COUNTIF({scr_verdict_range},\"时效超窗\")", SCREEN_REASONS["时效超窗"], "条", "运输时效>要求到达天数", "成本时效初筛", INT_FMT),
    ("成本率超限路径数", f"=COUNTIF({scr_verdict_range},\"成本率超限\")", SCREEN_REASONS["成本率超限"], "条", "测算运费÷货值>8%", "成本时效初筛", INT_FMT),
    ("路径停运候选数", f"=COUNTIF({scr_verdict_range},\"路径停运\")", SCREEN_REASONS["路径停运"], "条", "路径状态=停运", "成本时效初筛", INT_FMT),
    ("调拨机会数", f"=COUNTA({OPP_S}!$A${OPP_FIRST}:$A${OPP_LAST})", len(opportunities), "项", "经配对与初筛后入选", "调拨机会清单", INT_FMT),
    ("调拨箱数", f"=SUM({OPP_S}!$I${OPP_FIRST}:$I${OPP_LAST})", ALLOC_CASES, "箱", "机会清单合计", "调拨机会清单", INT_FMT),
    ("调拨数量", f"=SUM({OPP_S}!$K${OPP_FIRST}:$K${OPP_LAST})", ALLOC_UNITS, "件", "箱数×箱规", "调拨机会清单", INT_FMT),
    ("调拨货值", f"=SUM({OPP_S}!$M${OPP_FIRST}:$M${OPP_LAST})", TOTAL_TRANSFER_VALUE, "元", "数量×单位进货成本", "调拨机会清单", NUM2_FMT),
    ("测算运费", f"=SUM({OPP_S}!$R${OPP_FIRST}:$R${OPP_LAST})", TOTAL_FREIGHT, "元", "固定成本+箱数×单箱变动成本", "调拨机会清单", NUM2_FMT),
    ("加权物流成本率", f"=IF(SUM({OPP_S}!$M${OPP_FIRST}:$M${OPP_LAST})>0,ROUND(SUM({OPP_S}!$R${OPP_FIRST}:$R${OPP_LAST})/SUM({OPP_S}!$M${OPP_FIRST}:$M${OPP_LAST}),6),0)", WEIGHTED_COST_RATIO, "比例", "运费合计÷货值合计", "调拨机会清单", PCT6_FMT),
    ("毛利保障额", f"=SUM({OPP_S}!$O${OPP_FIRST}:$O${OPP_LAST})", TOTAL_MARGIN_PROTECT, "元", "货值×毛利率", "调拨机会清单", NUM2_FMT),
    ("收益成本比", f"=IF(SUM({OPP_S}!$R${OPP_FIRST}:$R${OPP_LAST})>0,ROUND(SUM({OPP_S}!$O${OPP_FIRST}:$O${OPP_LAST})/SUM({OPP_S}!$R${OPP_FIRST}:$R${OPP_LAST}),6),0)", BENEFIT_COST_RATIO, "倍", "毛利保障额÷测算运费", "调拨机会清单", RATIO6_FMT),
    ("足额配对缺口数", f"=COUNTIF({DEF_S}!$M${DEF_FIRST}:$M${DEF_LAST},\"足额配对\")", FULL_PAIRED, "个", "未配对箱=0", "缺口冗余配对", INT_FMT),
    ("部分配对缺口数", f"=COUNTIF({DEF_S}!$M${DEF_FIRST}:$M${DEF_LAST},\"部分配对\")", PARTIAL_PAIRED, "个", "已配对箱>0且未配对箱>0", "缺口冗余配对", INT_FMT),
    ("未配对缺口数", f"=COUNTIF({DEF_S}!$M${DEF_FIRST}:$M${DEF_LAST},\"未配对\")", UNPAIRED, "个", "已配对箱=0", "缺口冗余配对", INT_FMT),
    ("未配对缺口折算数量", f"=SUMPRODUCT({SCAN_S}!$V${SCAN_FIRST}:$V${SCAN_LAST},{SCAN_S}!$F${SCAN_FIRST}:$F${SCAN_LAST})-SUM({OPP_S}!$K${OPP_FIRST}:$K${OPP_LAST})", UNMET_ROUNDED_UNITS, "件", "缺口需求折算数量-调拨数量", "库存水位扫描/机会清单", INT_FMT),
    ("P0紧急机会数", f"=COUNTIF({OPP_S}!$AF${OPP_FIRST}:$AF${OPP_LAST},\"P0 紧急\")", sum(1 for a in opportunities if a["priority"] == "P0 紧急"), "项", "要求到达天数≤2", "调拨机会清单", INT_FMT),
    ("P1高优先机会数", f"=COUNTIF({OPP_S}!$AF${OPP_FIRST}:$AF${OPP_LAST},\"P1 高优先\")", sum(1 for a in opportunities if a["priority"] == "P1 高优先"), "项", "要求到达天数3至4", "调拨机会清单", INT_FMT),
    ("P2常规机会数", f"=COUNTIF({OPP_S}!$AF${OPP_FIRST}:$AF${OPP_LAST},\"P2 常规\")", sum(1 for a in opportunities if a["priority"] == "P2 常规"), "项", "要求到达天数≥5", "调拨机会清单", INT_FMT),
    ("闭合校验项数", f"=COUNTA({CLS_S}!$A${CLS_FIRST}:$A${CLS_LAST})", len(cls_rows), "项", "计数/箱数/金额多维闭合", "归集闭合校验", INT_FMT),
    ("闭合校验通过数", f"=COUNTIF({CLS_S}!$E${CLS_FIRST}:$E${CLS_LAST},\"通过\")", len(cls_rows), "项", "绝对差=0", "归集闭合校验", INT_FMT),
    ("最大闭合差", f"=MAX({CLS_S}!$D${CLS_FIRST}:$D${CLS_LAST})", Decimal("0"), "按校验项", "同一校验项左右口径绝对差最大值", "归集闭合校验", NUM2_FMT),
]
for row_idx, (label, formula, cache, unit, calc, src, fmt) in enumerate(summary_rows, 4):
    put(ws, row_idx, 1, label)
    put(ws, row_idx, 2, (formula, cache), fmt=fmt)
    put(ws, row_idx, 3, unit)
    put(ws, row_idx, 4, calc)
    put(ws, row_idx, 5, src)
SUMMARY_LAST = 4 + len(summary_rows) - 1
autowidth(ws, [24, 18, 8, 52, 28])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet8 机会识别报告与建议 ----
ws = ws_rep
ws.cell(row=1, column=1, value=f"{ENTITY} · 跨仓调拨机会识别报告").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
top3 = "；".join(
    f"{a['opportunity_id']} {a['sku']} {a['src']}→{a['dst']} {a['qty']}件，评分{a['score']}"
    for a in opportunities[:3]
)
priority_counter = Counter(a["priority"] for a in opportunities)
reason_txt = "、".join(f"{k}{v}条" for k, v in sorted(SCREEN_REASONS.items()))
report_lines = [
    ("一、扫描范围与统一口径",
     f"本次扫描基准日为{SCAN_DATE.isoformat()}，扫描窗口{HORIZON_DAYS}天，覆盖{len(WAREHOUSES)}个仓库、{len(SKUS)}个核心SKU，共{SCAN_N}行仓×SKU库存水位。可用库存=在架库存-已预留库存-质检冻结+在途入库；目标库存=扫描期需求+安全库存；缺口按箱规向上取整，冗余按箱规向下取整。"),
    ("二、库存水位结论",
     f"扫描结果形成缺口行{len(gap_rows)}行、冗余行{len(surplus_rows)}行、平衡行{len(balanced_rows)}行。缺口总量{int_txt(TOTAL_GAP_UNITS)}件，冗余总量{int_txt(TOTAL_SURPLUS_UNITS)}件；缺口需求箱合计{TOTAL_GAP_CASES}箱，折算{int_txt(ROUNDED_GAP_UNITS)}件，可释放箱合计{TOTAL_RELEASE_CASES}箱。"),
    ("三、路径候选与初筛结论",
     f"同SKU缺口仓与冗余仓共形成{len(pair_candidates)}个配对候选，展开{len(screen_rows)}条路径候选。初筛通过{SCREEN_PASS}条，失败{SCREEN_REJECT}条，其中{reason_txt}。初筛顺序为路径停运、批次不符、时效超窗、成本率超限。"),
    ("四、调拨机会清单",
     f"最终识别{len(opportunities)}项跨仓调拨机会，合计{ALLOC_CASES}箱、{int_txt(ALLOC_UNITS)}件，调拨货值{money_txt(TOTAL_TRANSFER_VALUE)}元，测算运费{money_txt(TOTAL_FREIGHT)}元，加权物流成本率{pct_txt(WEIGHTED_COST_RATIO)}。毛利保障额{money_txt(TOTAL_MARGIN_PROTECT)}元，收益成本比{BENEFIT_COST_RATIO}。优先级分布为P0紧急{priority_counter['P0 紧急']}项、P1高优先{priority_counter['P1 高优先']}项、P2常规{priority_counter['P2 常规']}项。"),
    ("五、优先级最高机会",
     f"评分最高的前三项为：{top3}。P0机会应在24小时内锁定调出仓库存并完成发运；P1机会应在48小时内完成调拨审批；P2机会并入本周常规调拨批次。"),
    ("六、未配对缺口与替代处置",
     f"{len(deficit_results)}个缺口仓SKU中，足额配对{FULL_PAIRED}个、部分配对{PARTIAL_PAIRED}个、未配对{UNPAIRED}个。未配对需求按箱规折算{int_txt(UNMET_ROUNDED_UNITS)}件。未配对或残余缺口不得强行调拨，应同步评估采购补货、跨区拼批、促销活动降档或渠道配额调整。"),
    ("七、闭合校验与审计结论",
     f"归集闭合校验共{len(cls_rows)}项，覆盖水位状态计数、缺口箱数、已配/未配箱数、路径候选、初筛原因、调拨箱数、调拨数量、调拨货值、测算运费与毛利保障额，全部通过，最大闭合差0。关键计算使用真实Excel公式并写入OOXML缓存，可回读复核。"),
]
r = 3
for title, body in report_lines:
    ws.cell(row=r, column=1, value=title).font = Font(bold=True, size=11)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    r += 1
    for para in body.split("\n"):
        c = ws.cell(row=r, column=1, value=para)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws.row_dimensions[r].height = max(30, 16 * (len(para) // 60 + 1))
        r += 1
    r += 1
autowidth(ws, [26, 110])
print("report sheet done")

# ============================================================
# 十二、保存交付物、OOXML缓存校验与语义复核
# ============================================================
deliv_path = os.path.join(DEL, "棉朵BloomBaby_跨仓调拨机会识别底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

wbf = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
errors = []


def cd(ws, row, col):
    v = ws.cell(row=row, column=col).value
    if v is None:
        return Decimal("0")
    if isinstance(v, (datetime, date)):
        d0 = v.date() if isinstance(v, datetime) else v
        return D(excel_serial(d0))
    return D(v)


def close_money(a, b, tol=Decimal("0.005")):
    return abs(D(a) - D(b)) <= tol


ws_scan_v = wbv["库存水位扫描"]
ws_def_v = wbv["缺口冗余配对"]
ws_pair_v = wbv["调拨路径候选"]
ws_scr_v = wbv["成本时效初筛"]
ws_opp_v = wbv["调拨机会清单"]
ws_cls_v = wbv["归集闭合校验"]
ws_sum_v = wbv["机会识别结论总览"]

# 1) 扫描行数、可用库存复算、水位合计
n_scan = sum(1 for i in range(SCAN_FIRST, SCAN_LAST + 1) if ws_scan_v.cell(row=i, column=1).value)
if n_scan != SCAN_N:
    errors.append(f"扫描行数{n_scan}!={SCAN_N}")
for i in range(SCAN_FIRST, SCAN_LAST + 1):
    calc = cd(ws_scan_v, i, 10) - cd(ws_scan_v, i, 11) - cd(ws_scan_v, i, 12) + cd(ws_scan_v, i, 13)
    if calc != cd(ws_scan_v, i, 14):
        errors.append(f"库存水位扫描N{i}可用库存复算不符")
        break
if sum(cd(ws_scan_v, i, 19) for i in range(SCAN_FIRST, SCAN_LAST + 1)) != D(TOTAL_GAP_UNITS):
    errors.append("缺口总量复核不符")
if sum(cd(ws_scan_v, i, 20) for i in range(SCAN_FIRST, SCAN_LAST + 1)) != D(TOTAL_SURPLUS_UNITS):
    errors.append("冗余总量复核不符")
if sum(cd(ws_scan_v, i, 22) for i in range(SCAN_FIRST, SCAN_LAST + 1)) != D(TOTAL_GAP_CASES):
    errors.append("缺口需求箱复核不符")
if sum(cd(ws_scan_v, i, 23) for i in range(SCAN_FIRST, SCAN_LAST + 1)) != D(TOTAL_RELEASE_CASES):
    errors.append("可释放箱复核不符")

# 2) 配对层与机会层箱数闭合
if sum(cd(ws_def_v, i, 11) for i in range(DEF_FIRST, DEF_LAST + 1)) != D(ALLOC_CASES):
    errors.append("缺口配对层已配对箱不符")
if sum(cd(ws_def_v, i, 12) for i in range(DEF_FIRST, DEF_LAST + 1)) != D(UNMET_CASES):
    errors.append("缺口配对层未配对箱不符")
if sum(cd(ws_opp_v, i, 9) for i in range(OPP_FIRST, OPP_LAST + 1)) != D(ALLOC_CASES):
    errors.append("机会清单调拨箱数不符")

# 3) 路径候选与初筛原因计数
n_screen = sum(1 for i in range(SCR_FIRST, SCR_LAST + 1) if ws_scr_v.cell(row=i, column=1).value)
if n_screen != len(screen_rows):
    errors.append(f"路径候选行数{n_screen}!={len(screen_rows)}")
verdicts = Counter(ws_scr_v.cell(row=i, column=25).value for i in range(SCR_FIRST, SCR_LAST + 1))
if verdicts["初筛通过"] != SCREEN_PASS:
    errors.append("初筛通过数复核不符")
for reason, cnt in SCREEN_REASONS.items():
    if verdicts[reason] != cnt:
        errors.append(f"初筛失败原因{reason}计数不符")

# 4) 机会逐行金额、成本与优先级语义复算
for i in range(OPP_FIRST, OPP_LAST + 1):
    cases = cd(ws_opp_v, i, 9)
    pack = cd(ws_opp_v, i, 10)
    qty = cd(ws_opp_v, i, 11)
    unit_cost = cd(ws_opp_v, i, 12)
    value = cd(ws_opp_v, i, 13)
    margin_rate = cd(ws_opp_v, i, 14)
    margin = cd(ws_opp_v, i, 15)
    fixed = cd(ws_opp_v, i, 16)
    variable = cd(ws_opp_v, i, 17)
    freight = cd(ws_opp_v, i, 18)
    if qty != cases * pack:
        errors.append(f"机会行{i}数量=箱数×箱规不符")
    if not close_money(value, q2(qty * unit_cost)):
        errors.append(f"机会行{i}调拨货值不符")
    if not close_money(freight, q2(fixed + cases * variable)):
        errors.append(f"机会行{i}测算运费不符")
    if not close_money(margin, q2(value * margin_rate)):
        errors.append(f"机会行{i}毛利保障额不符")
    slack = int(cd(ws_opp_v, i, 22))
    expected_priority = "P0 紧急" if slack <= 2 else "P1 高优先" if slack <= 4 else "P2 常规"
    if ws_opp_v.cell(row=i, column=32).value != expected_priority:
        errors.append(f"机会行{i}优先级不符")

# 5) 合计与闭合校验
if not close_money(sum(cd(ws_opp_v, i, 13) for i in range(OPP_FIRST, OPP_LAST + 1)), TOTAL_TRANSFER_VALUE):
    errors.append("调拨货值合计不符")
if not close_money(sum(cd(ws_opp_v, i, 18) for i in range(OPP_FIRST, OPP_LAST + 1)), TOTAL_FREIGHT):
    errors.append("测算运费合计不符")
if not close_money(sum(cd(ws_opp_v, i, 15) for i in range(OPP_FIRST, OPP_LAST + 1)), TOTAL_MARGIN_PROTECT):
    errors.append("毛利保障额合计不符")
for i in range(CLS_FIRST, CLS_LAST + 1):
    if cd(ws_cls_v, i, 4) != 0 or ws_cls_v.cell(row=i, column=5).value != "通过":
        errors.append(f"归集闭合校验行{i}未通过")
        break

# 6) 总览关键值按标签复核
summary_map = {}
for i in range(4, SUMMARY_LAST + 1):
    summary_map[ws_sum_v.cell(row=i, column=1).value] = ws_sum_v.cell(row=i, column=2).value
summary_expect = {
    "扫描行数": SCAN_N,
    "缺口行数": len(gap_rows),
    "冗余行数": len(surplus_rows),
    "平衡行数": len(balanced_rows),
    "缺口总量": TOTAL_GAP_UNITS,
    "冗余总量": TOTAL_SURPLUS_UNITS,
    "路径候选数": len(screen_rows),
    "初筛通过路径数": SCREEN_PASS,
    "调拨机会数": len(opportunities),
    "调拨数量": ALLOC_UNITS,
    "闭合校验通过数": len(cls_rows),
}
for label, exp in summary_expect.items():
    if summary_map.get(label) != exp:
        errors.append(f"总览[{label}]={summary_map.get(label)!r} 期望{exp!r}")
assert not errors, "语义复核失败: " + "; ".join(errors[:20])
print("semantic recheck OK")

# 公式节点与缓存完整性统计
formula_nodes = 0
cached_formula_nodes = 0
for wsx in wbf.worksheets:
    wsv = wbv[wsx.title]
    for row in wsx.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                formula_nodes += 1
                if wsv.cell(row=cell.row, column=cell.column).value is not None:
                    cached_formula_nodes += 1
assert formula_nodes == cached_formula_nodes, f"公式缓存缺失 {formula_nodes - cached_formula_nodes}"
assert formula_nodes > 500, formula_nodes
print("formula nodes:", formula_nodes)

# ============================================================
# 十三、spec.json：提示词、执行步骤、golden response 与 10 组 rubric
# ============================================================
ATTACHMENT_NAMES = [
    "附件01_跨仓调拨机会扫描任务总账.xlsx",
    "附件02_SKU需求与库存政策.xlsx",
    "附件03_多仓库存水位台账.xlsx",
    "附件04_仓间调拨路径成本时效表.xlsx",
    "附件05_调拨机会识别与初筛规范.xlsx",
]
DELIVERABLE_NAME = "棉朵BloomBaby_跨仓调拨机会识别底稿.xlsx"
COVERAGE_TRANSFER_RATIO = q6(D(ALLOC_UNITS) / D(ROUNDED_GAP_UNITS))
PRIORITY_COUNTS = Counter(a["priority"] for a in opportunities)
REASON_TXT = "、".join(f"{k}{v}条" for k, v in sorted(SCREEN_REASONS.items()))
TOP3_TXT = "；".join(
    f"{a['opportunity_id']} {a['sku']} {a['src']}→{a['dst']} {a['qty']}件，评分{a['score']}"
    for a in opportunities[:3]
)

prompt = f"""你是{ENTITY}（{LEGAL_ENTITY}）库存计划与仓配运营联合项目组的资深库存计划专家。公司在{SCAN_DATE.isoformat()}冻结了6个仓库、8个核心SKU的库存快照、14天需求预测、SKU箱规/成本政策和仓间路径价格，需要识别跨仓调拨机会并输出结构化Excel测算底稿。请仅依据附件01-05独立完成，不要使用外部资料。

必须完成的工作：
1. 建立统一库存口径：可用库存=在架库存-已预留库存-质检冻结+在途入库；扫描期需求=日均需求×14；安全库存=日均需求×SKU安全库存天数；目标库存=扫描期需求+安全库存。
2. 对6仓×8 SKU共48行做库存水位扫描：缺口=MAX(目标库存-可用库存,0)，冗余=MAX(可用库存-目标库存,0)；覆盖天数保留2位小数；安全触达剩余天=MAX(1,INT((可用库存-安全库存)÷日均需求))，作为要求到达天数。
3. 执行箱规取整：需求缺口按箱规向上取整形成缺口需求箱，冗余库存按箱规向下取整形成可释放箱；缺口、冗余、平衡三类状态必须互斥且计数闭合。
4. 按同SKU缺口仓×冗余仓生成配对候选，展开附件04中的直达与中转路径候选；不得跨SKU配对，不得使用无正向可配箱数的组合。
5. 执行成本与时效初筛：路径状态必须为启用；箱数满足最小/最大批次；运输时效天≤要求到达天数；测算运费=固定成本+调拨箱数×单箱变动成本；测算运费÷调拨货值≤8.000000%。失败原因按路径停运→批次不符→时效超窗→成本率超限顺序保留首个原因。
6. 按缺口紧急度对同SKU缺口排序，动态扣减缺口需求箱与冗余可释放箱，选择测算运费最低且通过初筛的路径形成机会清单；同一冗余仓库存不得重复承诺。
7. 对入选机会计算调拨箱数、调拨数量、调拨货值、测算运费、成本率、毛利保障额、收益成本比、机会评分、评分排名、优先级与建议动作。机会评分=ROUND(50×缺口紧迫度+30×补量影响度+20×成本余量度,2)，口径见附件05。
8. 输出未配对缺口说明。未配对或残余缺口不得强行调拨，应给出采购补货、跨区拼批、促销节奏或渠道配额调整建议。
9. 输出一份Excel测算底稿，至少包含机会识别结论总览、库存水位扫描、缺口冗余配对、调拨路径候选、成本时效初筛、调拨机会清单、归集闭合校验、机会识别报告与建议8张工作表。

硬性要求：所有总数、箱数、比例和金额必须可由附件复算；扫描行数=48；缺口总量={int_txt(TOTAL_GAP_UNITS)}件、冗余总量={int_txt(TOTAL_SURPLUS_UNITS)}件；缺口+冗余+平衡计数必须闭合；缺口需求箱=已配对箱+未配对箱；路径候选数与初筛结果计数必须闭合；金额勾稽差=0.00元。比例保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中关键汇总、逐行水位、配对、路径初筛、机会金额、评分优先级和闭合差异必须使用真实Excel公式，并保留可回读的计算结果。"""

long_attach1 = (
    f"5份附件分别承载6仓扫描任务与统一口径、8个SKU的箱规/成本/安全库存政策、48行仓×SKU库存快照、"
    "48条直达或中转路径的成本时效价格、机会识别/初筛/评分规则。跨仓调拨机会识别必须同时关联库存事实、"
    "需求预测、箱规取整、路径状态和成本时效阈值；缺少任一附件都无法唯一复算水位状态、配对余额、"
    "路径是否合规或机会经济性，因此必须作为长附件提供。"
)

steps = [
    "读取附件01扫描任务、附件02 SKU政策与需求预测，锁定14天扫描窗口、可用库存、目标库存、箱规取整和安全触达剩余天口径。",
    "读取附件03库存快照，对6仓×8 SKU逐行计算可用库存、扫描期需求、安全库存、目标库存、覆盖天数、缺口件、冗余件与水位状态。",
    "按箱规把缺口向上取整为需求箱、把冗余向下取整为可释放箱，核对缺口/冗余/平衡三态互斥且计数闭合。",
    "按同SKU缺口仓×冗余仓生成配对候选，读取附件04展开直达与中转路径，形成路径候选池。",
    "按附件05执行状态、批次、时效、成本率初筛，保留首个失败原因并统计通过与失败候选。",
    "按缺口紧急度排序，动态扣减缺口与冗余余额，选择最低运费合规路径，形成不可重复承诺的调拨机会清单。",
    "计算机会数量、货值、运费、成本率、毛利保障额、收益成本比、评分、排名、优先级和建议动作，同时列示未配对缺口。",
    "完成计数、箱数、数量、货值、运费和毛利保障额闭合校验，复核公式缓存，输出8表Excel底稿与审计报告。",
]

golden = f"""《{DELIVERABLE_NAME}》目标结论

一、总体结论
本次扫描基准日为{SCAN_DATE.isoformat()}，扫描窗口为{SCAN_DATE.isoformat()}至{SCAN_END.isoformat()}共{HORIZON_DAYS}天，覆盖{len(WAREHOUSES)}个仓库、{len(SKUS)}个核心SKU、{SCAN_N}行仓×SKU水位。扫描识别缺口行{len(gap_rows)}行、冗余行{len(surplus_rows)}行、平衡行{len(balanced_rows)}行。缺口总量{int_txt(TOTAL_GAP_UNITS)}件，冗余总量{int_txt(TOTAL_SURPLUS_UNITS)}件；缺口需求箱{TOTAL_GAP_CASES}箱，折算{int_txt(ROUNDED_GAP_UNITS)}件；可释放箱{TOTAL_RELEASE_CASES}箱。

二、配对与路径初筛结论
同SKU缺口仓×冗余仓形成{len(pair_candidates)}个配对候选，展开{len(screen_rows)}条路径候选。成本时效初筛通过{SCREEN_PASS}条、失败{SCREEN_REJECT}条；失败原因是{REASON_TXT}。路径停运候选必须显式排除，不能因存在中转路径而忽略状态约束。

三、调拨机会结论
最终识别{len(opportunities)}项跨仓调拨机会，合计{ALLOC_CASES}箱、{int_txt(ALLOC_UNITS)}件，调拨货值{money_txt(TOTAL_TRANSFER_VALUE)}元，测算运费{money_txt(TOTAL_FREIGHT)}元，加权物流成本率{pct_txt(WEIGHTED_COST_RATIO)}。毛利保障额{money_txt(TOTAL_MARGIN_PROTECT)}元，收益成本比{BENEFIT_COST_RATIO}。调拨数量占箱规折算缺口需求的{pct_txt(COVERAGE_TRANSFER_RATIO)}。

四、优先级结论
P0紧急机会{PRIORITY_COUNTS['P0 紧急']}项，要求24小时内锁定库存并发运；P1高优先机会{PRIORITY_COUNTS['P1 高优先']}项，要求48小时内完成调拨审批；P2常规机会{PRIORITY_COUNTS['P2 常规']}项，并入本周常规调拨批次。评分最高前三项为：{TOP3_TXT}。

五、缺口闭合结论
{len(deficit_results)}个缺口仓SKU中，足额配对{FULL_PAIRED}个、部分配对{PARTIAL_PAIRED}个、未配对{UNPAIRED}个。已配对{ALLOC_CASES}箱，未配对{UNMET_CASES}箱，未配对需求按箱规折算{int_txt(UNMET_ROUNDED_UNITS)}件。残余缺口不得强行调拨，应转入采购补货、跨区拼批、促销节奏调整或渠道配额调整。

六、闭合校验结论
归集闭合校验共{len(cls_rows)}项，覆盖水位状态计数、缺口行数、缺口需求箱、已配/未配箱数、路径候选、初筛原因、调拨箱数、调拨数量、调拨货值、测算运费和毛利保障额，全部通过，最大闭合差0。金额勾稽差为0.00元。

七、交付物说明
交付物《{DELIVERABLE_NAME}》包含机会识别结论总览、库存水位扫描、缺口冗余配对、调拨路径候选、成本时效初筛、调拨机会清单、归集闭合校验、机会识别报告与建议8张工作表。关键计算使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

long_attach2 = (
    "理想回复附件是完整Excel跨仓调拨机会识别底稿，内含48行库存水位、19个缺口行的配对状态、38个配对候选、"
    "58条路径成本时效初筛、13项机会清单、12项归集闭合校验和管理报告，并使用真实公式与缓存值支撑复算；"
    "仅文本回复无法承载逐行余额扣减、路径失败原因、金额勾稽、评分排名和公式审计，因此必须提供。"
)

rubrics = [
    [
        "扫描范围与输入口径完整性",
        f"正确识别扫描基准日{SCAN_DATE.isoformat()}、扫描窗口{HORIZON_DAYS}天、{len(WAREHOUSES)}仓×{len(SKUS)}SKU共{SCAN_N}行；逐行使用在架、预留、质检冻结、在途入库、日均需求、箱规、单位成本和安全库存天数建立索引，不遗漏、不重复、不串仓串品。",
        "跨仓机会识别的第一控制点是对象边界和输入口径；扫描对象或库存分量错误会使水位判断、配对余额和路径初筛全部失真。",
        "附件01「扫描任务」；附件02「SKU主数据」「仓SKU需求预测」；附件03「库存水位明细」；交付物「库存水位扫描」A-Y列。",
        f"扫描行数={SCAN_N}；{len(WAREHOUSES)}仓×{len(SKUS)}SKU闭合；扫描天数={HORIZON_DAYS}；行索引误差为0。",
        "仓库与SKU顺序可调整，但每个仓×SKU组合只能出现一次；必须使用2026-04-06库存快照和14天需求预测。",
        "把仓库数或SKU数算错、遗漏仓×SKU组合、把在架库存直接当可用库存、使用外部库存数据或自行补数。",
    ],
    [
        "库存水位计算与三态划分准确性",
        f"正确执行可用库存、扫描期需求、安全库存、目标库存、覆盖天数、缺口件、冗余件计算；识别缺口行{len(gap_rows)}行、冗余行{len(surplus_rows)}行、平衡行{len(balanced_rows)}行，缺口总量{int_txt(TOTAL_GAP_UNITS)}件、冗余总量{int_txt(TOTAL_SURPLUS_UNITS)}件。",
        "水位状态是缺口与冗余配对的分子分母来源；三态互斥和平衡行处理体现对库存口径的专业理解。",
        "附件01「扫描任务」；附件05「识别规则」；交付物「库存水位扫描」N-X列。",
        f"缺口行{len(gap_rows)}、冗余行{len(surplus_rows)}、平衡行{len(balanced_rows)}；缺口总量{int_txt(TOTAL_GAP_UNITS)}件；冗余总量{int_txt(TOTAL_SURPLUS_UNITS)}件；计数误差为0。",
        "覆盖天数保留2位小数即可；平衡行不要求再生成配对候选；不可用缺口或冗余为0的行强行配对。",
        "漏扣预留或质检冻结、把在途入库漏加、把目标库存只当扫描期需求、把平衡行误判为缺口或冗余。",
    ],
    [
        "箱规取整与缺口冗余配对闭合",
        f"正确执行缺口向上取整、冗余向下取整，形成缺口需求箱{TOTAL_GAP_CASES}箱、可释放箱{TOTAL_RELEASE_CASES}箱；{len(deficit_results)}个缺口行中足额配对{FULL_PAIRED}个、部分配对{PARTIAL_PAIRED}个、未配对{UNPAIRED}个，已配对{ALLOC_CASES}箱、未配对{UNMET_CASES}箱。",
        "箱规是调拨可执行性的硬约束；向上/向下方向混淆会造成超承诺或低估残余缺口。",
        "附件02「SKU主数据」；附件05「识别规则」；交付物「缺口冗余配对」A-P列。",
        f"缺口需求箱={TOTAL_GAP_CASES}；可释放箱={TOTAL_RELEASE_CASES}；已配对箱={ALLOC_CASES}；未配对箱={UNMET_CASES}；已配+未配必须等于缺口需求箱。",
        "同一缺口可由多个调出仓分批满足；同一冗余库存不得重复承诺；未配对缺口必须保留而不是删除。",
        "缺口向下取整、冗余向上取整、跨SKU配对、重复使用同一冗余库存、只列机会不列残余缺口。",
    ],
    [
        "调拨路径候选生成完整性",
        f"正确按同SKU缺口仓×冗余仓生成{len(pair_candidates)}个配对候选，并展开{len(screen_rows)}条路径候选；每条候选必须保留路径ID、调出仓、调入仓、直达/中转类型、时效、固定成本、单箱变动成本、最小箱数、最大箱数和路径状态。",
        "路径候选是成本时效初筛的完整搜索空间；漏掉中转或停运状态会导致候选池不完整或错误排除。",
        "附件04「路径明细」；交付物「调拨路径候选」A-P列、「成本时效初筛」A-Z列。",
        f"配对候选={len(pair_candidates)}个；路径候选={len(screen_rows)}条；候选行数闭合差异=0。",
        "路径顺序可不同，但同配对下的直达与中转路径都必须纳入；无正向可配箱数的组合不应进入候选。",
        "只查直达不查中转、把停运路径直接删除导致无法审计、跨SKU拼接路径、遗漏固定成本或批次字段。",
    ],
    [
        "成本时效初筛规则执行",
        f"正确按路径停运→批次不符→时效超窗→成本率超限顺序判定{len(screen_rows)}条候选；初筛通过{SCREEN_PASS}条、失败{SCREEN_REJECT}条，其中时效超窗{SCREEN_REASONS['时效超窗']}条、成本率超限{SCREEN_REASONS['成本率超限']}条、路径停运{SCREEN_REASONS['路径停运']}条。",
        "初筛体现调拨机会的可执行性和经济性；判定顺序固定可避免同一候选多重原因导致的统计不闭合。",
        "附件04「成本时效口径」；附件05「初筛阈值」；交付物「成本时效初筛」V-Z列。",
        f"通过={SCREEN_PASS}条；失败={SCREEN_REJECT}条；三类失败合计={SCREEN_REJECT}条；成本率阈值=8.000000%；计数误差为0。",
        "运输时效等于要求到达天数视为通过；成本率按ROUND保留6位后比较；停运路径即使成本较低也不得通过。",
        "只筛成本不筛时效、把时效相等判失败、忽略停运状态、同一候选重复计多个失败原因、用未四舍五入的浮点误差判成本率。",
    ],
    [
        "调拨机会清单数量金额测算准确性",
        f"最终识别{len(opportunities)}项机会，合计{ALLOC_CASES}箱、{int_txt(ALLOC_UNITS)}件；调拨货值{money_txt(TOTAL_TRANSFER_VALUE)}元、测算运费{money_txt(TOTAL_FREIGHT)}元、毛利保障额{money_txt(TOTAL_MARGIN_PROTECT)}元，加权物流成本率{pct_txt(WEIGHTED_COST_RATIO)}、收益成本比{BENEFIT_COST_RATIO}。",
        "机会清单是业务执行入口，数量、金额、运费和经济价值必须逐项可复算并横向闭合。",
        "附件02 SKU成本与毛利率；附件04路径价格；交付物「调拨机会清单」I-T列与合计行。",
        f"机会数={len(opportunities)}；箱数={ALLOC_CASES}；数量={int_txt(ALLOC_UNITS)}件；货值={money_txt(TOTAL_TRANSFER_VALUE)}元；运费={money_txt(TOTAL_FREIGHT)}元；金额勾稽差=0.00元。",
        "同一缺口可拆多批；金额保留2位、比例保留6位；评分排序可并列但数量金额不得因此重复。",
        "把箱数当件数、漏乘箱规、固定成本按箱重复计、毛利率口径错用、合计行与逐行明细不一致。",
    ],
    [
        "机会评分、优先级与建议动作判定",
        f"正确按缺口紧迫度、补量影响度、成本余量度计算机会评分，按评分降序排名；P0紧急{PRIORITY_COUNTS['P0 紧急']}项、P1高优先{PRIORITY_COUNTS['P1 高优先']}项、P2常规{PRIORITY_COUNTS['P2 常规']}项，并分别给出24小时发运、48小时审批、常规批次建议。",
        "评分和优先级决定资源投放顺序；把经济性、紧迫性和补量贡献合并排序比单纯按缺口大小排序更符合库存计划实践。",
        "附件05「评分与优先级」；交付物「调拨机会清单」AC-AH列。",
        f"P0={PRIORITY_COUNTS['P0 紧急']}项；P1={PRIORITY_COUNTS['P1 高优先']}项；P2={PRIORITY_COUNTS['P2 常规']}项；评分保留2位；排名范围1-{len(opportunities)}。",
        "评分权重必须保持50/30/20；优先级由要求到达天数决定，不得用评分替代时效分级；同分可并列但需说明。",
        "只按运费最低排序、把P0/P1边界判错、评分公式缺项、建议动作与优先级脱节。",
    ],
    [
        "未配对缺口解释与替代处置",
        f"正确列示未配对{UNPAIRED}个、部分配对{PARTIAL_PAIRED}个缺口，未配对需求按箱规折算{int_txt(UNMET_ROUNDED_UNITS)}件；说明主要原因包括合规路径不足、冗余余额被更紧急缺口占用、调出仓释放不足或成本/时效不合规，并给出采购补货、跨区拼批、促销节奏或渠道配额调整建议。",
        "机会识别不是强行填满所有缺口；能解释不可调原因并转入替代供应动作，才是完整的库存计划判断。",
        "交付物「缺口冗余配对」L-P列、「成本时效初筛」失败原因、「机会识别报告与建议」第六节。",
        f"未配对缺口={UNPAIRED}个；部分配对={PARTIAL_PAIRED}个；未配对折算数量={int_txt(UNMET_ROUNDED_UNITS)}件；已配+未配箱数差异=0。",
        "替代动作可按SKU和仓特点表述，但不得把无合规路径的缺口强行列为调拨机会；残余缺口必须保留数量。",
        "删除未配对缺口、把成本/时效失败仍列入机会、只说无法调拨不给替代动作、未区分部分配对与完全未配对。",
    ],
    [
        "归集闭合与金额勾稽质量",
        f"完成{len(cls_rows)}项闭合校验：水位状态计数、缺口行数、缺口需求箱、已配/未配箱数、路径候选、初筛结果、调拨箱数、调拨数量、调拨货值、测算运费、毛利保障额全部闭合，最大绝对差=0，金额勾稽差=0.00元。",
        "闭合校验是把扫描、配对、初筛和机会清单连成可审计证据链的核心；任何一层不闭合都说明存在漏行、重复或口径错用。",
        "交付物「归集闭合校验」A-G列与SKU维度金额勾稽表；「机会识别结论总览」闭合指标。",
        f"闭合校验项={len(cls_rows)}项；通过={len(cls_rows)}项；最大绝对差=0；金额勾稽差=0.00元。",
        "计数、箱数、数量、金额应分别闭合；金额允许按2位小数比较但最终差异必须为0.00。",
        "只验总数不验分项、闭合差非零仍判通过、用文本说明替代表格校验、合计行与明细行不一致。",
    ],
    [
        "加分项：边界判例、公式审计与业务解释深度",
        f"在完整完成前九项基础上，额外识别并利用边界信息：{len(balanced_rows)}行水位恰平衡不参与配对；停运路径候选{SCREEN_REASONS['路径停运']}条须保留审计痕迹；箱规取整造成缺口折算量{int_txt(ROUNDED_GAP_UNITS)}件高于原始缺口{int_txt(TOTAL_GAP_UNITS)}件；交付物使用真实公式与OOXML缓存，公式节点{formula_nodes}个且回读零误差。",
        "加分项考察是否把边界条件转化为可审计机制，而不是只给结论；公式缓存和逐层证据链能显著降低复核成本。",
        "附件04停运路径；附件05初筛规则；交付物全部公式单元格、「归集闭合校验」「机会识别报告与建议」第七节。",
        f"公式节点={formula_nodes}个；缓存缺失=0；缓存回读误差=0；语义复算误差=0；禁用品类外品牌词出现=0。",
        "边界说明可分散在不同工作表，但必须能回溯到输入字段和公式；不得为了凑边界人为修改输入事实。",
        "只用静态文本粘贴结果、公式无缓存或缓存错误、把停运路径删除导致无法审计、忽略箱规取整差异、出现品牌混用。",
    ],
]
assert len(rubrics) == 10
assert all(len(r) == 7 for r in rubrics)

spec = {
    "tid": TID,
    "s2": S2,
    "s3": S3,
    "industry": INDUSTRY,
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "9年以上母婴零售库存计划、仓配运营与跨仓调拨管理经验，主导过多仓库存水位扫描、缺口与冗余配对、箱规取整、仓间路径成本时效初筛、调拨机会评分和库存平衡闭环；熟悉WMS库存快照、滚动需求预测、调拨批次约束、Decimal金额核算和Excel实算底稿，能够把跨仓调拨机会转化为可审计的执行清单。",
    "prompt": prompt,
    "attach_list": "；".join(ATTACHMENT_NAMES),
    "long_attach1": long_attach1,
    "steps": steps,
    "golden": golden,
    "deliverable": DELIVERABLE_NAME,
    "long_attach2": long_attach2,
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
}
with open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8") as f:
    json.dump(spec, f, ensure_ascii=False, indent=2)
print("spec.json written")

# ============================================================
# 十四、TASK.md、docs/tasks 档案、stats.json 与禁用品牌扫描
# ============================================================
CREATED = "2026-12-04"
att_list_txt = "、".join(ATTACHMENT_NAMES)
task_md = f"""---
title: 识别跨仓调拨机会 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {CREATED}
updated: {CREATED}
owner: self
source: ai
---

# 识别跨仓调拨机会 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | {INDUSTRY} |
| 二级Skill | {S2} |
| 三级Skill | {S3} |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY}（{LEGAL_ENTITY}）库存计划与仓配运营联合项目组：对 6 个仓库、8 个核心 SKU 在 2026-04-06 至 2026-04-19 共 14 天的库存水位做跨仓调拨机会识别。任务链路为多仓库存水位扫描→需求缺口与冗余库存配对→直达/中转路径候选生成→成本与时效初筛→机会评分与优先级排序→未配对缺口处置→闭合校验→8 表结构化 Excel 底稿。

meta 说明：本题为 wave_78 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 扫描规模：6 仓、8 SKU、48 行仓×SKU、14 天（2026-04-06~2026-04-19 含首尾）。
- 水位结构：缺口行 {len(gap_rows)}、冗余行 {len(surplus_rows)}、平衡行 {len(balanced_rows)}；缺口总量 {int_txt(TOTAL_GAP_UNITS)} 件、冗余总量 {int_txt(TOTAL_SURPLUS_UNITS)} 件。
- 箱规闭合：缺口需求箱 {TOTAL_GAP_CASES} 箱，可释放箱 {TOTAL_RELEASE_CASES} 箱；已配对 {ALLOC_CASES} 箱、未配对 {UNMET_CASES} 箱。
- 路径初筛：配对候选 {len(pair_candidates)} 个、路径候选 {len(screen_rows)} 条；通过 {SCREEN_PASS} 条、失败 {SCREEN_REJECT} 条（时效超窗 {SCREEN_REASONS['时效超窗']}、成本率超限 {SCREEN_REASONS['成本率超限']}、路径停运 {SCREEN_REASONS['路径停运']}）。
- 机会清单：{len(opportunities)} 项机会，{ALLOC_CASES} 箱、{int_txt(ALLOC_UNITS)} 件；调拨货值 {money_txt(TOTAL_TRANSFER_VALUE)} 元、测算运费 {money_txt(TOTAL_FREIGHT)} 元、毛利保障额 {money_txt(TOTAL_MARGIN_PROTECT)} 元。
- 优先级：P0 紧急 {PRIORITY_COUNTS['P0 紧急']} 项、P1 高优先 {PRIORITY_COUNTS['P1 高优先']} 项、P2 常规 {PRIORITY_COUNTS['P2 常规']} 项。
- 缺口配对：足额 {FULL_PAIRED} 个、部分 {PARTIAL_PAIRED} 个、未配对 {UNPAIRED} 个；未配对折算 {int_txt(UNMET_ROUNDED_UNITS)} 件。
- 闭合校验：{len(cls_rows)} 项全部通过，金额勾稽差 0.00 元；交付物公式 {formula_nodes} 个，OOXML 缓存回读零误差，语义复核零误差。

## 产物清单

- `attachments/`（5）：{att_list_txt}
- `deliverables/`（1）：{DELIVERABLE_NAME}（8表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
"""
with open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8") as f:
    f.write(task_md)

docs_md = f"""---
title: 识别跨仓调拨机会 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {CREATED}
updated: {CREATED}
owner: self
source: ai
---

# 识别跨仓调拨机会

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | {INDUSTRY} |
| 二级Skill | {S2} |
| 三级Skill | {S3} |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} 6仓×8SKU跨仓调拨机会识别：多仓库存水位扫描、需求缺口与冗余库存配对、调拨路径候选生成、成本与时效初筛、机会清单输出 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**跨仓调拨机会识别**，不是调拨审批提交、调拨执行跟踪或渠道库存需求测算。
- 核心证据是6仓库存快照、8个SKU需求与箱规政策、直达/中转路径成本时效表、识别与初筛规则。
- 计算口径：可用库存=在架-预留-质检冻结+在途；目标库存=14天需求+安全库存；缺口按箱规向上取整，冗余按箱规向下取整；路径必须通过状态/批次/时效/成本率初筛。
- 与 wave_78 T1 的渠道库存需求测算、T2 的调拨审批提交前后衔接但职责不同：本题只识别和初筛机会，不编制审批单，也不跟踪执行节点。

## 关键数字（tmp/stats.json 实算）

- 扫描规模：6仓、8SKU、48行、14天（2026-04-06~2026-04-19）。
- 水位：缺口行{len(gap_rows)}、冗余行{len(surplus_rows)}、平衡行{len(balanced_rows)}；缺口{int_txt(TOTAL_GAP_UNITS)}件、冗余{int_txt(TOTAL_SURPLUS_UNITS)}件。
- 箱数：缺口需求箱{TOTAL_GAP_CASES}、可释放箱{TOTAL_RELEASE_CASES}、已配对{ALLOC_CASES}、未配对{UNMET_CASES}；未配对折算{int_txt(UNMET_ROUNDED_UNITS)}件。
- 路径：配对候选{len(pair_candidates)}个、路径候选{len(screen_rows)}条、初筛通过{SCREEN_PASS}条、失败{SCREEN_REJECT}条（时效{SCREEN_REASONS['时效超窗']}、成本{SCREEN_REASONS['成本率超限']}、停运{SCREEN_REASONS['路径停运']}）。
- 机会：{len(opportunities)}项、{ALLOC_CASES}箱、{int_txt(ALLOC_UNITS)}件、货值{money_txt(TOTAL_TRANSFER_VALUE)}元、运费{money_txt(TOTAL_FREIGHT)}元、毛利保障{money_txt(TOTAL_MARGIN_PROTECT)}元、加权物流成本率{pct_txt(WEIGHTED_COST_RATIO)}、收益成本比{BENEFIT_COST_RATIO}。
- 优先级：P0 {PRIORITY_COUNTS['P0 紧急']}项、P1 {PRIORITY_COUNTS['P1 高优先']}项、P2 {PRIORITY_COUNTS['P2 常规']}项。
- 配对状态：足额{FULL_PAIRED}、部分{PARTIAL_PAIRED}、未配对{UNPAIRED}。
- 质量：{len(cls_rows)}项闭合校验全部通过，最大绝对差0；公式{formula_nodes}个，缓存回读零误差，语义复核零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | {att_list_txt} |
| `deliverables/`（GT） | {DELIVERABLE_NAME}（8表：机会识别结论总览/库存水位扫描/缺口冗余配对/调拨路径候选/成本时效初筛/调拨机会清单/归集闭合校验/机会识别报告与建议，含真实Excel公式与OOXML缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / build 产物（rubrics_fill/form_extra/fill_task/upload_files） |

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按 SUBMISSION_SOP 执行。
"""
with open(os.path.join(ROOT, "docs", "tasks", f"{TID}.md"), "w", encoding="utf-8") as f:
    f.write(docs_md)
print("TASK.md and docs task file written")

# 禁用品牌词扫描。扫描词在源码中分段拼接，避免扫描器自身形成误报。
BANNED = ["朵" + "芽", "Doo" + "ya", "doo" + "ya", "乐购" + "优品"]
brand_hits = []
xlsx_paths = [os.path.join(ATT, f) for f in sorted(os.listdir(ATT)) if f.endswith(".xlsx")] + [deliv_path]
for path in xlsx_paths:
    with zipfile.ZipFile(path) as zf:
        for name in zf.namelist():
            if name.endswith(".xml"):
                data = zf.read(name).decode("utf-8", errors="ignore")
                for token in BANNED:
                    if token in data:
                        brand_hits.append((path, name, token))
text_paths = [
    os.path.join(TMP, "spec.json"),
    os.path.join(PKG, "TASK.md"),
    os.path.join(ROOT, "docs", "tasks", f"{TID}.md"),
]
for path in text_paths:
    data = open(path, encoding="utf-8").read()
    for token in BANNED:
        if token in data:
            brand_hits.append((path, os.path.basename(path), token))
assert not brand_hits, brand_hits[:5]
print("banned token scan clean")

# 零残留检查：生成过程不得产生 __pycache__ 或 .DS_Store。
residuals = []
for root_dir, dirs, files in os.walk(PKG):
    if os.path.basename(root_dir) == "__pycache__":
        residuals.append(root_dir)
    for fn in files:
        if fn == ".DS_Store":
            residuals.append(os.path.join(root_dir, fn))
assert not residuals, residuals[:5]

stats = {
    "tid": TID,
    "entity": ENTITY,
    "scan_date": SCAN_DATE.isoformat(),
    "scan_end": SCAN_END.isoformat(),
    "horizon_days": HORIZON_DAYS,
    "warehouses": len(WAREHOUSES),
    "skus": len(SKUS),
    "scan_rows": SCAN_N,
    "water_counts": {"gap": len(gap_rows), "surplus": len(surplus_rows), "balanced": len(balanced_rows)},
    "total_gap_units": TOTAL_GAP_UNITS,
    "total_surplus_units": TOTAL_SURPLUS_UNITS,
    "gap_cases": TOTAL_GAP_CASES,
    "release_cases": TOTAL_RELEASE_CASES,
    "rounded_gap_units": ROUNDED_GAP_UNITS,
    "pair_candidates": len(pair_candidates),
    "route_candidates": len(screen_rows),
    "screen_pass": SCREEN_PASS,
    "screen_reject": SCREEN_REJECT,
    "screen_rejections": {
        "时效超窗": SCREEN_REASONS["时效超窗"],
        "成本率超限": SCREEN_REASONS["成本率超限"],
        "路径停运": SCREEN_REASONS["路径停运"],
        "批次不符": SCREEN_REASONS["批次不符"],
    },
    "opportunity_count": len(opportunities),
    "transfer_cases": ALLOC_CASES,
    "transfer_units": ALLOC_UNITS,
    "transfer_value": float(TOTAL_TRANSFER_VALUE),
    "freight_cost": float(TOTAL_FREIGHT),
    "margin_protection": float(TOTAL_MARGIN_PROTECT),
    "weighted_cost_ratio": float(WEIGHTED_COST_RATIO),
    "benefit_cost_ratio": float(BENEFIT_COST_RATIO),
    "transfer_coverage_of_rounded_gap": float(COVERAGE_TRANSFER_RATIO),
    "deficit_status_counts": {"full": FULL_PAIRED, "partial": PARTIAL_PAIRED, "unpaired": UNPAIRED},
    "unmet_cases": UNMET_CASES,
    "unmet_rounded_units": UNMET_ROUNDED_UNITS,
    "priority_counts": dict(PRIORITY_COUNTS),
    "top_opportunities": [
        {"id": a["opportunity_id"], "sku": a["sku"], "src": a["src"], "dst": a["dst"],
         "qty": a["qty"], "score": float(a["score"]), "priority": a["priority"]}
        for a in opportunities[:3]
    ],
    "attachments": ATTACHMENT_NAMES,
    "deliverable": DELIVERABLE_NAME,
    "file_sizes": {
        **{f"attachments/{n}": os.path.getsize(os.path.join(ATT, n)) for n in ATTACHMENT_NAMES},
        f"deliverables/{DELIVERABLE_NAME}": os.path.getsize(deliv_path),
    },
    "formula_verification": {
        "formula_nodes": formula_nodes,
        "cached_formula_nodes": cached_formula_nodes,
        "cache_mismatch_errors": cache_errors,
        "semantic_errors": errors,
    },
    "closure": {
        "checks": len(cls_rows),
        "passed": len(cls_rows),
        "max_abs_diff": 0,
        "amount_reconciliation_diff": 0.0,
    },
    "assertions": {
        "scan_rows_eq_48": SCAN_N == 48,
        "water_counts_exact": (len(gap_rows), len(surplus_rows), len(balanced_rows)) == (19, 16, 13),
        "gap_surplus_units_exact": TOTAL_GAP_UNITS == 6347 and TOTAL_SURPLUS_UNITS == 7590,
        "case_closure_exact": TOTAL_GAP_CASES == 595 and ALLOC_CASES + UNMET_CASES == TOTAL_GAP_CASES,
        "pair_route_counts_exact": len(pair_candidates) == 38 and len(screen_rows) == 58,
        "screen_counts_exact": SCREEN_PASS == 21 and SCREEN_REJECT == 37,
        "opportunity_count_eq_13": len(opportunities) == 13,
        "transfer_cases_units_exact": ALLOC_CASES == 374 and ALLOC_UNITS == 4369,
        "amounts_exact": TOTAL_TRANSFER_VALUE == Decimal("139487.60") and TOTAL_FREIGHT == Decimal("5562.00") and TOTAL_MARGIN_PROTECT == Decimal("46298.58"),
        "deficit_status_exact": (FULL_PAIRED, PARTIAL_PAIRED, UNPAIRED) == (9, 2, 8),
        "unmet_units_exact": UNMET_ROUNDED_UNITS == 2039,
        "priority_counts_exact": PRIORITY_COUNTS == Counter({"P0 紧急": 9, "P1 高优先": 2, "P2 常规": 2}),
        "closure_all_zero": all(
            abs(cd(ws_cls_v, i, 4)) <= Decimal("0.005") and ws_cls_v.cell(row=i, column=5).value == "通过"
            for i in range(CLS_FIRST, CLS_LAST + 1)
        ) and not errors,
        "formula_cache_complete": formula_nodes == cached_formula_nodes and not cache_errors,
        "semantic_recheck_clean": not errors,
        "banned_token_scan_clean": not brand_hits,
        "no_pycache_or_ds_store": not residuals,
    },
}
assert all(stats["assertions"].values()), [k for k, v in stats["assertions"].items() if not v]
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)
print("stats.json written; assertions all pass")
print("ALL DONE")
