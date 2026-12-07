#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037442858569535 双11大促前区域履约需求预测。"""
import json
import math
import os
import re
import statistics
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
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

TID = "7709037442858569535"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
FREEZE = date(2026, 10, 25)
PROMO_DAY = date(2026, 11, 11)
ARRIVAL_CUTOFF = date(2026, 11, 7)
HISTORY_START = date(2026, 8, 3)
HISTORY_WEEKS = [HISTORY_START + timedelta(days=7 * i) for i in range(12)]
FORECAST_WEEKS = [
    ("W-2", date(2026, 10, 26), date(2026, 11, 1)),
    ("W-1", date(2026, 11, 2), date(2026, 11, 8)),
    ("W0", date(2026, 11, 9), date(2026, 11, 15)),
    ("W+1", date(2026, 11, 16), date(2026, 11, 22)),
]
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

D = lambda x: Decimal(str(x))
def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(D(value).quantize(quantum, rounding=ROUND_HALF_UP))
def xl_roundup(value, ndigits):
    quantum = 10 ** (-int(ndigits))
    return math.ceil(float(value) / quantum) * quantum
def ceil_units(value):
    return int(math.ceil(float(value)))
def pct6(value):
    return f"{float(value) * 100:.6f}%"

REGION_DEFS = [
    {"region": "华东", "warehouse": "上海青浦仓", "scale": 1.35, "leadtime": 5, "cap_w2": 5.0, "cap_w1": 1.5, "storage_cap": 68.0, "other_volume": 18.0},
    {"region": "华南", "warehouse": "广州黄埔仓", "scale": 1.15, "leadtime": 4, "cap_w2": 3.0, "cap_w1": 1.2, "storage_cap": 60.0, "other_volume": 15.0},
    {"region": "华北", "warehouse": "天津武清仓", "scale": 1.05, "leadtime": 5, "cap_w2": 4.0, "cap_w1": 1.6, "storage_cap": 58.0, "other_volume": 14.0},
    {"region": "华中", "warehouse": "武汉东西湖仓", "scale": 0.90, "leadtime": 4, "cap_w2": 1.8, "cap_w1": 0.6, "storage_cap": 48.0, "other_volume": 12.0},
    {"region": "西南", "warehouse": "成都双流仓", "scale": 0.75, "leadtime": 6, "cap_w2": 1.0, "cap_w1": 0.8, "storage_cap": 42.0, "other_volume": 10.0},
    {"region": "东北", "warehouse": "沈阳于洪仓", "scale": 0.55, "leadtime": 7, "cap_w2": 0.8, "cap_w1": 0.5, "storage_cap": 32.0, "other_volume": 8.0},
]
SKU_DEFS = [
    {"sku": "BB-LD-L", "name": "柔薄纸尿裤L码", "scale": 1.00, "carton": 48, "volume": 0.0120, "weight": 0.55, "z": 1.645},
    {"sku": "BB-WW-80", "name": "加厚婴儿湿巾80抽", "scale": 0.72, "carton": 36, "volume": 0.0040, "weight": 0.32, "z": 1.645},
    {"sku": "BB-SW-300", "name": "婴童洗护二合一300ml", "scale": 0.42, "carton": 24, "volume": 0.0025, "weight": 0.36, "z": 1.280},
    {"sku": "BB-FB-240", "name": "PPSU奶瓶240ml", "scale": 0.35, "carton": 24, "volume": 0.0030, "weight": 0.28, "z": 1.645},
]
SEASONAL = {
    "华东": [1.2500, 1.1200, 1.0800, 1.1000],
    "华南": [1.1500, 1.1900, 1.0500, 1.1000],
    "华北": [1.3200, 1.1200, 1.1000, 1.0600],
    "华中": [1.1800, 1.1000, 1.0600, 1.0200],
    "西南": [1.1000, 1.0800, 1.1200, 1.0000],
    "东北": [1.0500, 1.0000, 0.9800, 0.9600],
}
PROMO_W0 = {
    "华东": [2.0000, 1.9000, 1.7500, 1.8500],
    "华南": [1.8500, 2.1000, 1.8000, 1.7000],
    "华北": [1.9000, 1.8500, 1.7000, 1.6500],
    "华中": [1.8000, 1.7500, 1.7000, 1.6000],
    "西南": [1.7500, 1.7000, 1.8000, 1.5500],
    "东北": [1.6500, 1.6000, 1.5500, 1.5000],
}
# 行键为(region_index, sku_index)。负数代表人为压低的缺口，0代表临界平衡。
HIGH_GAP_RATE = {
    (0, 0): 0.18, (2, 0): 0.16, (1, 1): 0.15, (4, 2): 0.14,
    (3, 0): 0.10, (5, 1): 0.12, (0, 1): 0.08, (2, 1): 0.08, (1, 0): 0.07,
}
ZERO_MARGIN_KEY = (3, 1)      # 华中 × 湿巾：安全边际恰为0
CRITICAL_GAP_KEY = (4, 0)     # 西南 × 纸尿裤：缺口17件、小于1箱48件
CRITICAL_GAP_UNITS = 17

# ---------- 数据生成与实算 ----------
COMBOS = []
for ri, reg in enumerate(REGION_DEFS):
    for ki, sku in enumerate(SKU_DEFS):
        base0 = 500.0 * reg["scale"] * sku["scale"]
        hist = []
        for w in range(12):
            noise = (((ri + 1) * (w + 3) + (ki + 1) * 5) % 11 - 5) / 100.0
            raw = base0 * (0.955 + 0.008 * w + noise)
            hist.append(int(D(raw).quantize(Decimal("1"), rounding=ROUND_HALF_UP)))
        assert min(hist) > 0
        baseline = xl_round(0.1 * hist[8] + 0.2 * hist[9] + 0.3 * hist[10] + 0.4 * hist[11], 2)
        avg12 = xl_round(sum(hist) / 12.0, 2)
        sigma = statistics.stdev(hist)
        seasonal = SEASONAL[reg["region"]][ki]
        promo = [
            round(1.05 + 0.02 * ri + 0.01 * ki, 4),
            round(1.25 + 0.05 * ri + 0.02 * ki, 4),
            PROMO_W0[reg["region"]][ki],
            round(1.10 + 0.04 * ri + 0.02 * ki, 4),
        ]
        combined = [xl_round(seasonal * p, 4) for p in promo]
        forecasts = [ceil_units(xl_round(baseline * combined[i], 6)) for i in range(4)]
        peak_combined = combined[2]
        if peak_combined >= 2.5:
            coef_class = "A-锁仓锁舱"
        elif peak_combined >= 2.2:
            coef_class = "B-高压提前"
        else:
            coef_class = "C-常规脉冲"
        if abs(peak_combined - 2.5) < 0.0001:
            coef_boundary = "压线触发"
        elif abs(peak_combined - 2.499) < 0.0001:
            coef_boundary = "压线下方"
        elif peak_combined > 2.5:
            coef_boundary = "超线触发"
        else:
            coef_boundary = "常规"
        safety = ceil_units(xl_round(sku["z"] * sigma * math.sqrt(reg["leadtime"] / 7.0), 6))
        window_demand = forecasts[2] + forecasts[3]
        requirement = window_demand + safety
        key = (ri, ki)
        if key == ZERO_MARGIN_KEY:
            target_available = requirement
        elif key == CRITICAL_GAP_KEY:
            target_available = requirement - CRITICAL_GAP_UNITS
        elif key in HIGH_GAP_RATE:
            target_available = int(math.floor(requirement * (1.0 - HIGH_GAP_RATE[key])))
        else:
            target_available = requirement + ceil_units(requirement * (0.04 + 0.01 * ((ri + ki) % 3)))
        inbound_w2 = int(target_available * 0.10)
        inbound_w1 = int(target_available * 0.08)
        on_hand = target_available - inbound_w2 - inbound_w1
        assert on_hand > 0
        available = on_hand + inbound_w2 + inbound_w1
        margin_before = available - requirement
        raw_gap = max(-margin_before, 0)
        order_units = int(math.ceil(raw_gap / sku["carton"]) * sku["carton"]) if raw_gap else 0
        margin_after = margin_before + order_units
        gap_ratio = raw_gap / requirement if requirement else 0.0
        stock_status = "临界平衡" if margin_before == 0 else ("缺口" if margin_before < 0 else "覆盖")
        boundary = "安全库存临界" if margin_before == 0 else ("缺口压线" if margin_before < 0 and raw_gap <= sku["carton"] else "常规")
        order_volume = xl_round(order_units * sku["volume"], 6)
        order_weight = xl_round(order_units * sku["weight"], 3)
        post_units = available + order_units
        post_volume = xl_round(post_units * sku["volume"], 6)
        COMBOS.append(dict(
            region_index=ri, sku_index=ki, region=reg["region"], warehouse=reg["warehouse"],
            sku=sku["sku"], sku_name=sku["name"], history=hist, baseline=baseline,
            avg12=avg12, sigma=sigma, seasonal=seasonal, promo=promo, combined=combined,
            peak_combined=peak_combined, coef_class=coef_class, coef_boundary=coef_boundary,
            z=sku["z"], leadtime=reg["leadtime"], safety=safety, forecasts=forecasts,
            peak_demand=forecasts[2], window_demand=window_demand, total4=sum(forecasts),
            peak_share=forecasts[2] / sum(forecasts), on_hand=on_hand, inbound_w2=inbound_w2,
            inbound_w1=inbound_w1, available=available, requirement=requirement,
            margin_before=margin_before, raw_gap=raw_gap, carton=sku["carton"],
            order_units=order_units, margin_after=margin_after, gap_ratio=gap_ratio,
            stock_status=stock_status, boundary=boundary, rounding_overage=order_units - raw_gap,
            unit_volume=sku["volume"], unit_weight=sku["weight"], order_volume=order_volume,
            order_weight=order_weight, post_units=post_units, post_volume=post_volume,
        ))

assert len(COMBOS) == 24
assert sum(len(c["history"]) for c in COMBOS) == 288
COMBO_BY_KEY = {(c["region_index"], c["sku_index"]): c for c in COMBOS}
zero_combo = COMBO_BY_KEY[ZERO_MARGIN_KEY]
critical_combo = COMBO_BY_KEY[CRITICAL_GAP_KEY]
assert zero_combo["margin_before"] == 0 and zero_combo["stock_status"] == "临界平衡"
assert critical_combo["margin_before"] == -CRITICAL_GAP_UNITS
assert critical_combo["raw_gap"] == CRITICAL_GAP_UNITS and critical_combo["order_units"] == 48

COEF_CNT = Counter(c["coef_class"] for c in COMBOS)
STOCK_CNT = Counter(c["stock_status"] for c in COMBOS)
BOUNDARY_CNT = Counter(c["boundary"] for c in COMBOS)
assert COEF_CNT == {"C-常规脉冲": 21, "A-锁仓锁舱": 2, "B-高压提前": 1}
assert STOCK_CNT == {"覆盖": 13, "缺口": 10, "临界平衡": 1}

TOTAL = {
    "baseline": xl_round(sum(c["baseline"] for c in COMBOS), 2),
    "forecast_w2": sum(c["forecasts"][0] for c in COMBOS),
    "forecast_w1": sum(c["forecasts"][1] for c in COMBOS),
    "forecast_w0": sum(c["forecasts"][2] for c in COMBOS),
    "forecast_wa": sum(c["forecasts"][3] for c in COMBOS),
    "forecast_total": sum(c["total4"] for c in COMBOS),
    "peak_window": sum(c["window_demand"] for c in COMBOS),
    "safety": sum(c["safety"] for c in COMBOS),
    "on_hand": sum(c["on_hand"] for c in COMBOS),
    "inbound_w2": sum(c["inbound_w2"] for c in COMBOS),
    "inbound_w1": sum(c["inbound_w1"] for c in COMBOS),
    "available": sum(c["available"] for c in COMBOS),
    "requirement": sum(c["requirement"] for c in COMBOS),
    "margin_before": sum(c["margin_before"] for c in COMBOS),
    "raw_gap": sum(c["raw_gap"] for c in COMBOS),
    "order_units": sum(c["order_units"] for c in COMBOS),
    "rounding_overage": sum(c["rounding_overage"] for c in COMBOS),
    "order_volume": xl_round(sum(c["order_volume"] for c in COMBOS), 6),
    "order_weight": xl_round(sum(c["order_weight"] for c in COMBOS), 3),
}
assert TOTAL["forecast_total"] == TOTAL["forecast_w2"] + TOTAL["forecast_w1"] + TOTAL["forecast_w0"] + TOTAL["forecast_wa"]
assert TOTAL["raw_gap"] + TOTAL["rounding_overage"] == TOTAL["order_units"]

REGION_SUM = []
for ri, reg in enumerate(REGION_DEFS):
    rows = [c for c in COMBOS if c["region_index"] == ri]
    required_volume = xl_round(sum(c["order_volume"] for c in rows), 6)
    order_units = sum(c["order_units"] for c in rows)
    order_weight = xl_round(sum(c["order_weight"] for c in rows), 3)
    cap_w2, cap_w1 = reg["cap_w2"], reg["cap_w1"]
    cap_total = xl_round(cap_w2 + cap_w1, 6)
    w2_plan = min(required_volume, cap_w2)
    w1_plan = min(max(required_volume - w2_plan, 0.0), cap_w1)
    overflow = xl_round(max(required_volume - cap_total, 0.0), 6)
    utilization = required_volume / cap_total if cap_total else 0.0
    transport_status = "舱位不足" if overflow > 0 else ("满载压线" if utilization >= 0.95 else ("高利用" if utilization >= 0.85 else "可承接"))
    transport_action = "启用备用舱位并冻结低风险品类" if overflow > 0 else ("预售批次错峰并复核载具" if utilization >= 0.95 else "按W-2优先节奏执行")
    inventory_volume = xl_round(sum(c["post_volume"] for c in rows), 6)
    storage_util = (inventory_volume + reg["other_volume"]) / reg["storage_cap"]
    storage_status = "超容" if storage_util >= 1 else ("压线" if storage_util >= 0.95 else ("高利用" if storage_util >= 0.85 else "可承接"))
    gap_rows = sum(1 for c in rows if c["stock_status"] == "缺口")
    critical_rows = sum(1 for c in rows if c["stock_status"] == "临界平衡")
    a_rows = sum(1 for c in rows if c["coef_class"] == "A-锁仓锁舱")
    risk_level = "红色" if overflow > 0 or storage_util >= 1 else ("橙色" if gap_rows > 0 or critical_rows > 0 or utilization >= 0.95 or a_rows > 0 else "绿色")
    risk_action = "冻结低风险补货并启用备用资源" if risk_level == "红色" else ("纳入大促前每日复核" if risk_level == "橙色" else "例行监控")
    REGION_SUM.append(dict(
        region_index=ri, region=reg["region"], warehouse=reg["warehouse"], order_units=order_units,
        required_volume=required_volume, order_weight=order_weight, cap_w2=cap_w2, cap_w1=cap_w1,
        cap_total=cap_total, w2_plan=w2_plan, w1_plan=w1_plan, overflow=overflow,
        utilization=utilization, transport_status=transport_status, transport_action=transport_action,
        inventory_volume=inventory_volume, other_volume=reg["other_volume"], storage_cap=reg["storage_cap"],
        storage_util=storage_util, storage_status=storage_status, gap_rows=gap_rows,
        critical_rows=critical_rows, a_rows=a_rows, risk_level=risk_level, risk_action=risk_action,
    ))

TRANS_STATUS_CNT = Counter(r["transport_status"] for r in REGION_SUM)
RISK_CNT = Counter(r["risk_level"] for r in REGION_SUM)
assert REGION_SUM[0]["overflow"] > 0 and REGION_SUM[0]["transport_status"] == "舱位不足"
assert REGION_SUM[3]["transport_status"] == "满载压线"
assert sum(r["overflow"] for r in REGION_SUM) > 0

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, NUM3, NUM4, NUM6, PCT6, INT = "0.00", "0.000", "0.0000", "0.000000", "0.000000%", "#,##0"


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
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet":
        ws.title = name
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
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
            elif ch == "&" and depth == 0:
                parts.append(expr[start:i])
                start = i + 1
        i += 1
    parts.append(expr[start:])
    return parts


def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr = formula[1:].strip()
    parts = split_concat(expr)
    if len(parts) > 1:
        return "".join(excel_text(eval_excel_expr(part, wb, cache, stack, current_sheet)) for part in parts)
    return eval_excel_expr(expr, wb, cache, stack, current_sheet)


def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []
    def hold(match):
        literals.append(match.group(0))
        return f"__L{len(literals)-1}__"
    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    expr = expr.replace("_xlfn.STDEV.S", "STDEV_S")
    pattern = r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet = match.group(1)
        first = (match.group(2) or match.group(4)).replace("$", "")
        last = match.group(3) or match.group(5)
        if last:
            return f"CELL({sheet!r},{first!r},{last.replace('$', '')!r})"
        return f"CELL({sheet!r},{first!r})"
    expr = re.sub(pattern, ref, expr)
    expr = expr.replace("<>", "!=")
    expr = re.sub(r"(?<![<>!])=(?!=)", "==", expr)
    expr = re.sub(r"\bFALSE\b", "False", expr)
    expr = re.sub(r"\bTRUE\b", "True", expr)
    for i, literal in enumerate(literals):
        expr = expr.replace(f"__L{i}__", literal)
    def cell_value(sheet, address):
        sheet = sheet or current_sheet or wb.active.title
        key = (sheet, address)
        if key in cache:
            return cache[key]
        raw = wb[sheet][address].value
        if isinstance(raw, str) and raw.startswith("="):
            if key in stack:
                raise ValueError("circular formula " + repr(key))
            value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet)
            cache[key] = value
            return value
        if isinstance(raw, (date, datetime)):
            return float(to_excel(raw))
        return raw
    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row] for row in wb[sheet][f"{address}:{end}"]])
        return cell_value(sheet, address)
    def stdev_s(*args):
        values = [float(v) for v in flatten(args)]
        mean = sum(values) / len(values)
        return (sum((v - mean) ** 2 for v in values) / (len(values) - 1)) ** 0.5
    def roundup(value, ndigits):
        quantum = 10 ** (-int(ndigits))
        return math.ceil(float(value) / quantum) * quantum
    def ceiling(value, significance):
        if float(value) == 0:
            return 0
        return math.ceil(float(value) / float(significance)) * significance
    env = {
        "CELL": cell,
        "IF": lambda condition, yes, no: yes if condition else no,
        "AND": lambda *args: all(flatten(args)),
        "OR": lambda *args: any(flatten(args)),
        "ROUND": xl_round,
        "ROUNDUP": roundup,
        "CEILING": ceiling,
        "SQRT": math.sqrt,
        "SUM": lambda *args: sum((float(v) for v in flatten(args)), 0.0),
        "COUNT": lambda *args: sum(1 for v in flatten(args) if isinstance(v, (int, float))),
        "COUNTA": lambda *args: sum(1 for v in flatten(args) if v not in (None, "")),
        "COUNTIF": xcountif,
        "COUNTIFS": xcountifs,
        "SUMIF": xsumif,
        "SUMIFS": xsumifs,
        "AVERAGE": lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
        "MIN": lambda *args: min(flatten(args)),
        "MAX": lambda *args: max(flatten(args)),
        "STDEV_S": stdev_s,
        "ABS": abs,
    }
    return eval(expr, {"__builtins__": {}}, env)


def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == "f"]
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
wb = openpyxl.Workbook()
wb.remove(wb.active)
sheet_table(wb, "任务与日历", f"{ENTITY} · 双11大促前区域需求预测任务书", ["项目", "内容"], [
    ["预测主体", f"{COMPANY}（平台品牌：{ENTITY}）"],
    ["预测冻结时点", "2026-10-25 18:00；使用此前12个完整周销量"],
    ["大促峰值日", "2026-11-11"],
    ["预测周", "W-2=2026-10-26~11-01；W-1=2026-11-02~11-08；W0=2026-11-09~11-15；W+1=2026-11-16~11-22"],
    ["规划对象", "6个区域仓 × 4个核心品类 = 24个区域SKU组合"],
    ["输出", "双11大促区域履约需求预测与补货计划.xlsx"],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"],
], [26, 112], {1: None})
sheet_table(wb, "预测口径", f"{ENTITY} · 基线、季节与大促系数口径", ["口径", "公式/规则", "执行要求"], [
    ["基线周需求", "最近4周销量加权：W-3×0.1+W-2×0.2+W-1×0.3+最新周×0.4", "ROUND_HALF_UP保留2位"],
    ["叠加系数", "季节系数×对应预测周大促系数", "ROUND保留4位"],
    ["周需求预测", "基线周需求×叠加系数", "先ROUND到6位再ROUNDUP到整数件"],
    ["峰值档位", "W0叠加系数≥2.5000为A-锁仓锁舱；≥2.2000为B-高压提前；其余C-常规脉冲", "等于2.5000必须触发A档"],
    ["安全库存", "服务Z值×12周样本标准差×SQRT(提前期天数/7)", "先ROUND到6位再ROUNDUP到整数件"],
    ["覆盖需求", "W0预测+W+1预测+安全库存", "不扣减W-2/W-1自然销售"],
    ["覆盖缺口", "max(覆盖需求-现有库存-W-2在途-W-1在途,0)", "缺口按箱规向上取整形成补货量"],
    ["运输排程", "W-2舱位优先，溢出到W-1；超过两周常规舱位合计即触发舱位不足", "不得用大促后舱位抵扣"],
], [22, 76, 56])
sheet_table(wb, "边界判例规则", f"{ENTITY} · 边界判例验收规则", ["判例", "判定线", "预期含义"], [
    ["系数叠加压线", "W0叠加系数=2.5000", "压线组合必须进入A档并提前锁仓锁舱"],
    ["系数压线下方", "W0叠加系数低于A档阈值", "不得四舍五入进A档，只能按实际档位归类"],
    ["安全库存临界", "现有+在途-覆盖需求=0", "零缺口但无缓冲，必须单独标识临界平衡"],
    ["缺口压线", "0<覆盖缺口≤箱规", "补货量按1箱向上取整，不能把小缺口放大为批量风险"],
    ["运输舱位不足", "补货体积>W-2舱位+W-1舱位", "触发备用舱位/错峰约束，不得默认无限舱位"],
], [24, 44, 78])
wb.save(os.path.join(ATT, "附件01_预测任务书与口径参数.xlsx"))

wb = openpyxl.Workbook()
wb.remove(wb.active)
hist_rows = []
for c in COMBOS:
    for wi, ws_date in enumerate(HISTORY_WEEKS):
        hist_rows.append([c["region"], c["warehouse"], c["sku"], c["sku_name"], wi + 1, ws_date, ws_date + timedelta(days=6), c["history"][wi]])
sheet_table(wb, "历史销量明细", f"{ENTITY} · 12周区域SKU历史销量明细", ["区域", "仓库", "SKU", "SKU名称", "周序号", "周开始", "周结束", "销量件数"], hist_rows, [12, 18, 14, 24, 10, 14, 14, 12], {6: "yyyy-mm-dd", 7: "yyyy-mm-dd", 8: INT}, [
    "销量为订单出库口径，剔除取消单与测试单；每周为周一至周日完整自然周。",
    "本附件只提供历史输入，不给出基线、预测、安全库存或补货结果。",
])
sheet_table(wb, "字段口径", f"{ENTITY} · 历史销量字段口径", ["字段", "说明"], [
    ["周序号", "1~12；第12周为2026-10-19~2026-10-25，是基线加权中的最新周"],
    ["销量件数", "该周内完成出库的商品件数，不按GMV或订单数替代"],
    ["区域/仓库", "销售订单按收货地址归属区域，区域与前置仓一一映射"],
    ["SKU", "4个大促核心备货品类；多件装按最小销售件数折算"],
], [22, 104])
wb.save(os.path.join(ATT, "附件02_区域SKU历史销量台账.xlsx"))

wb = openpyxl.Workbook()
wb.remove(wb.active)
coef_rows = []
for c in COMBOS:
    coef_rows.append([c["region"], c["warehouse"], c["sku"], c["sku_name"], c["seasonal"], c["promo"][0], c["promo"][1], c["promo"][2], c["promo"][3], "品类销售计划+区域大促排期"])
sheet_table(wb, "系数矩阵", f"{ENTITY} · 季节与大促系数矩阵", ["区域", "仓库", "SKU", "SKU名称", "季节系数", "W-2大促系数", "W-1大促系数", "W0大促系数", "W+1大促系数", "系数来源"], coef_rows, [12, 18, 14, 24, 12, 14, 14, 14, 14, 38], {5: NUM4, 6: NUM4, 7: NUM4, 8: NUM4, 9: NUM4}, [
    "季节系数反映11月母婴品类季节性；大促系数反映平台脉冲。两者相乘，不得相加。",
    "系数均为4位小数输入；峰值档位按乘积再ROUND到4位后判定。",
])
sheet_table(wb, "系数口径", f"{ENTITY} · 系数使用与禁区", ["项目", "规则"], [
    ["叠加方式", "预测周叠加系数=季节系数×预测周大促系数；禁止把两个系数相加"],
    ["提前备货节奏", "W-2/W-1用于到货准备，W0为峰值履约，W+1用于尾波履约与库存回补"],
    ["边界保护", "低于A档阈值的乘积不得进A档；等于或高于A档阈值必须按规则触发"],
    ["平台能力选项数量/顺序以领取时为准", "提交前按表单实际选项核对"],
], [28, 104])
wb.save(os.path.join(ATT, "附件03_季节与大促系数矩阵.xlsx"))

wb = openpyxl.Workbook()
wb.remove(wb.active)
inv_rows = []
for c in COMBOS:
    inv_rows.append([c["region"], c["warehouse"], c["sku"], c["sku_name"], c["on_hand"], c["inbound_w2"], c["inbound_w1"], c["carton"], c["unit_volume"], c["unit_weight"], c["z"], c["leadtime"]])
sheet_table(wb, "库存与在途", f"{ENTITY} · 库存、确认在途与补货参数", ["区域", "仓库", "SKU", "SKU名称", "现有库存", "W-2确认在途", "W-1确认在途", "箱规", "单件体积m³", "单件重量kg", "服务Z值", "提前期天"], inv_rows, [12, 18, 14, 24, 12, 14, 14, 10, 14, 14, 10, 12], {5: INT, 6: INT, 7: INT, 8: INT, 9: "0.0000", 10: "0.000", 11: "0.000", 12: INT}, [
    "W-2/W-1确认在途均已有供应商发货单号，可在W0开始前入库；未确认采购意向不得计入可用库存。",
    "本附件不提前给出覆盖需求、缺口或建议补货量。",
])
sheet_table(wb, "产品主数据", f"{ENTITY} · 核心品类补货主数据", ["SKU", "SKU名称", "箱规", "单件体积m³", "单件重量kg", "服务Z值", "补货规则"], [[s["sku"], s["name"], s["carton"], s["volume"], s["weight"], s["z"], "覆盖缺口>0时按箱规向上取整"] for s in SKU_DEFS], [14, 26, 10, 14, 14, 10, 44], {3: INT, 4: "0.0000", 5: "0.000", 6: "0.000"})
sheet_table(wb, "库存口径", f"{ENTITY} · 库存可用性口径", ["项目", "规则"], [
    ["现有库存", "冻结时点可销售实物库存，剔除残次、冻结与已锁定订单"],
    ["确认在途", "只计W-2与W-1两段已发运且预计W0前入库的在途"],
    ["安全库存", "按需求波动、服务Z值与提前期重算，不得直接使用仓库手工安全线"],
    ["箱规取整", "缺口0件时不补货；缺口小于等于1箱时只补1箱"],
], [24, 108])
wb.save(os.path.join(ATT, "附件04_库存与提前备货在途台账.xlsx"))

wb = openpyxl.Workbook()
wb.remove(wb.active)
cap_rows = [[r["region"], r["warehouse"], r["cap_w2"], r["cap_w1"], r["storage_cap"], r["other_volume"], ARRIVAL_CUTOFF] for r in REGION_SUM]
sheet_table(wb, "仓配容量", f"{ENTITY} · 分仓容量与运输舱位约束", ["区域", "仓库", "W-2常规舱位m³", "W-1常规舱位m³", "存储容量m³", "其他货品占用m³", "W0前到货硬截止"], cap_rows, [12, 18, 16, 16, 14, 16, 16], {3: NUM2, 4: NUM2, 5: NUM2, 6: NUM2, 7: "yyyy-mm-dd"}, [
    "舱位为承运商已确认的大促预留舱位，不代表整车物理上限；超过部分必须走备用舱位审批。",
    "其他货品占用为冻结时点非本4品类库存体积。",
])
sheet_table(wb, "运输规则", f"{ENTITY} · 提前备货运输规则", ["规则", "口径", "约束动作"], [
    ["W-2优先", "补货体积先占W-2舱位，超出部分再占W-1舱位", "保障提前备货节奏"],
    ["舱位不足", "补货体积超过W-2+W-1常规舱位合计", "启用备用舱位并冻结低风险品类"],
    ["满载压线", "补货体积/常规舱位合计≥95%但未超量", "预售批次错峰并复核载具"],
    ["到货硬截止", "所有大促补货须于2026-11-07前入库", "逾期不计入W0履约保障"],
], [22, 68, 56])
sheet_table(wb, "履约风险矩阵", f"{ENTITY} · 履约约束与风险矩阵", ["风险", "触发条件", "等级", "处置"], [
    ["运输舱位不足", "舱位缺口>0", "红色", "启用备用舱位并冻结低风险品类"],
    ["存储压线", "补货后库存+其他占用≥95%存储容量", "橙色", "每日复核库容与入库波次"],
    ["安全库存缺口", "任一区域SKU备足前安全边际<0", "橙色", "按缺口和箱规补货"],
    ["临界平衡", "任一区域SKU备足前安全边际=0", "橙色", "大促前不得挪用库存"],
    ["A类峰值", "W0叠加系数≥2.5000", "橙色", "提前锁仓锁舱"],
], [22, 60, 10, 62])
wb.save(os.path.join(ATT, "附件05_仓配容量与运输舱位约束.xlsx"))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "预测结论总览"
ws.cell(1, 1, f"{ENTITY} · 双11大促区域履约需求预测与补货计划").font = TF
ws.merge_cells("A1:F1")
for row, label, val, fmt in [
    (3, "预测冻结时点", FREEZE, "yyyy-mm-dd"), (4, "大促峰值日", PROMO_DAY, "yyyy-mm-dd"),
    (5, "W0前到货硬截止", ARRIVAL_CUTOFF, "yyyy-mm-dd"), (6, "A档系数阈值", 2.5, NUM4),
    (7, "B档系数阈值", 2.2, NUM4), (8, "预测对象", "6区域×4品类=24组合", None),
]:
    put(ws, row, 1, label, bold=True)
    put(ws, row, 2, val, fmt=fmt)
for j, h in enumerate(["指标", "结果", "口径/证据"], 1):
    put(ws, 11, j, h, bold=True, fill=HDR)
summary_rows = [
    ("区域SKU组合数", "=COUNTA('基线与系数复算'!A4:A27)", 24, INT, "6区域×4品类"),
    ("区域仓数量", "=COUNTA('运输舱位校验'!A4:A9)", 6, INT, "一区域一仓"),
    ("历史销量样本格", "=COUNTA('数据快照'!E4:P27)", 288, INT, "24组合×12周"),
    ("加权基线总需求", "=SUM('基线与系数复算'!E4:E27)", TOTAL["baseline"], NUM2, "件/周"),
    ("W-2预测需求", "=SUM('周度脉冲预测'!O4:O27)", TOTAL["forecast_w2"], INT, "提前备货第一周"),
    ("W-1预测需求", "=SUM('周度脉冲预测'!P4:P27)", TOTAL["forecast_w1"], INT, "提前备货第二周"),
    ("W0峰值预测需求", "=SUM('周度脉冲预测'!Q4:Q27)", TOTAL["forecast_w0"], INT, "双11峰值周"),
    ("W+1尾波预测需求", "=SUM('周度脉冲预测'!R4:R27)", TOTAL["forecast_wa"], INT, "尾波履约"),
    ("W0+W+1覆盖需求", "=SUM('周度脉冲预测'!T4:T27)", TOTAL["peak_window"], INT, "不含安全库存"),
    ("安全库存合计", "=SUM('安全库存与缺口'!E4:E27)", TOTAL["safety"], INT, "服务Z×波动×提前期"),
    ("覆盖总需求", "=SUM('安全库存与缺口'!M4:M27)", TOTAL["requirement"], INT, "W0+W+1+安全库存"),
    ("可用库存合计", "=SUM('安全库存与缺口'!L4:L27)", TOTAL["available"], INT, "现有+确认在途"),
    ("备足前安全边际", "=SUM('安全库存与缺口'!N4:N27)", TOTAL["margin_before"], INT, "可用-覆盖总需求"),
    ("覆盖缺口合计", "=SUM('安全库存与缺口'!O4:O27)", TOTAL["raw_gap"], INT, "缺口行正数合计"),
    ("建议补货合计", "=SUM('安全库存与缺口'!Q4:Q27)", TOTAL["order_units"], INT, "按箱规向上取整"),
    ("箱规舍入多补", "=SUM('安全库存与缺口'!V4:V27)", TOTAL["rounding_overage"], INT, "补货-缺口"),
    ("补货体积", "=SUM('分仓补货计划'!I4:I27)", TOTAL["order_volume"], NUM6, "立方米"),
    ("补货重量", "=SUM('分仓补货计划'!K4:K27)", TOTAL["order_weight"], NUM3, "千克"),
    ("常规运输舱位", "=SUM('运输舱位校验'!F4:F9)", xl_round(sum(r["cap_total"] for r in REGION_SUM), 6), NUM6, "W-2+W-1"),
    ("运输舱位缺口", "=SUM('运输舱位校验'!I4:I9)", xl_round(sum(r["overflow"] for r in REGION_SUM), 6), NUM6, "触发备用舱位"),
    ("A类峰值组合", '=COUNTIF(\'基线与系数复算\'!K4:K27,"A-锁仓锁舱")', COEF_CNT["A-锁仓锁舱"], INT, "W0叠加≥2.5000"),
    ("B类高压组合", '=COUNTIF(\'基线与系数复算\'!K4:K27,"B-高压提前")', COEF_CNT["B-高压提前"], INT, "2.2000≤W0叠加<2.5000"),
    ("C类常规组合", '=COUNTIF(\'基线与系数复算\'!K4:K27,"C-常规脉冲")', COEF_CNT["C-常规脉冲"], INT, "其余组合"),
    ("缺口组合", '=COUNTIF(\'安全库存与缺口\'!T4:T27,"缺口")', STOCK_CNT["缺口"], INT, "安全边际<0"),
    ("临界平衡组合", '=COUNTIF(\'安全库存与缺口\'!T4:T27,"临界平衡")', STOCK_CNT["临界平衡"], INT, "安全边际=0"),
    ("覆盖组合", '=COUNTIF(\'安全库存与缺口\'!T4:T27,"覆盖")', STOCK_CNT["覆盖"], INT, "安全边际>0"),
    ("舱位不足线路", '=COUNTIF(\'运输舱位校验\'!K4:K9,"舱位不足")', TRANS_STATUS_CNT["舱位不足"], INT, "补货体积>常规舱位"),
    ("满载压线线路", '=COUNTIF(\'运输舱位校验\'!K4:K9,"满载压线")', TRANS_STATUS_CNT["满载压线"], INT, "利用率≥95%"),
    ("红色风险仓", '=COUNTIF(\'履约约束与风险\'!N4:N9,"红色")', RISK_CNT["红色"], INT, "舱位不足或存储超容"),
    ("预测四周闭合差", "=SUM('周度脉冲预测'!U4:U27)-SUM('周度脉冲预测'!O4:R27)", 0, INT, "四周合计-逐周合计"),
    ("库存桥闭合差", "=SUM('安全库存与缺口'!L4:L27)-SUM('安全库存与缺口'!M4:M27)-SUM('安全库存与缺口'!N4:N27)", 0, INT, "可用-需求-边际"),
    ("补货舍入闭合差", "=SUM('安全库存与缺口'!Q4:Q27)-SUM('安全库存与缺口'!O4:O27)-SUM('安全库存与缺口'!V4:V27)", 0, INT, "补货-缺口-多补"),
    ("运输排舱闭合差", "=SUM('运输舱位校验'!L4:L9)", 0, NUM6, "W2+W1+缺口-需求"),
    ("系数档位闭合差", "=B32+B33+B34-B12", 0, INT, "A+B+C-组合数"),
]
for i, (label, formula, expected, fmt, note) in enumerate(summary_rows, 12):
    put(ws, i, 1, label)
    put(ws, i, 2, (formula, expected), fmt=fmt)
    put(ws, i, 3, note)
autowidth(ws, [28, 24, 68])
wrap_all(ws, 1)
ws.freeze_panes = "A12"

# 基线与系数复算
ws = wb.create_sheet("基线与系数复算")
headers = ["区域", "仓库", "SKU", "SKU名称", "加权基线", "12周均值", "样本标准差", "季节系数", "W0大促系数", "峰值叠加系数", "峰值档位", "边界标记", "最近4周合计", "基线/均值", "服务Z值", "提前期天", "安全库存"]
ws.cell(1, 1, f"{ENTITY} · 区域SKU基线、波动与系数叠加复算").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for idx, c in enumerate(COMBOS):
    row = idx + 4
    snap_row = row
    vals = [
        c["region"], c["warehouse"], c["sku"], c["sku_name"],
        (f"=ROUND(0.1*'数据快照'!M{snap_row}+0.2*'数据快照'!N{snap_row}+0.3*'数据快照'!O{snap_row}+0.4*'数据快照'!P{snap_row},2)", c["baseline"]),
        (f"=ROUND(AVERAGE('数据快照'!E{snap_row}:P{snap_row}),2)", c["avg12"]),
        (f"=_xlfn.STDEV.S('数据快照'!E{snap_row}:P{snap_row})", c["sigma"]),
        (f"='数据快照'!Q{snap_row}", c["seasonal"]),
        (f"='数据快照'!T{snap_row}", c["promo"][2]),
        (f"=ROUND(H{row}*I{row},4)", c["peak_combined"]),
        (f'=IF(J{row}>=\'预测结论总览\'!$B$6,"A-锁仓锁舱",IF(J{row}>=\'预测结论总览\'!$B$7,"B-高压提前","C-常规脉冲"))', c["coef_class"]),
        (f'=IF(ABS(J{row}-\'预测结论总览\'!$B$6)<0.0001,"压线触发",IF(ABS(J{row}-2.499)<0.0001,"压线下方",IF(J{row}>\'预测结论总览\'!$B$6,"超线触发","常规")))', c["coef_boundary"]),
        (f"=SUM('数据快照'!M{snap_row}:P{snap_row})", sum(c["history"][8:])),
        (f"=E{row}/F{row}", c["baseline"] / c["avg12"]),
        (f"='数据快照'!AB{snap_row}", c["z"]),
        (f"='数据快照'!AC{snap_row}", c["leadtime"]),
        (f"=ROUNDUP(ROUND(O{row}*G{row}*SQRT(P{row}/7),6),0)", c["safety"]),
    ]
    fmts = {5: NUM2, 6: NUM2, 7: NUM6, 8: NUM4, 9: NUM4, 10: NUM4, 13: INT, 14: PCT6, 15: "0.000", 16: INT, 17: INT}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
autowidth(ws, [12, 18, 14, 24, 12, 12, 14, 12, 14, 14, 16, 14, 14, 14, 10, 12, 12])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

# 周度脉冲预测
ws = wb.create_sheet("周度脉冲预测")
headers = ["区域", "仓库", "SKU", "SKU名称", "加权基线", "季节系数", "W-2大促", "W-1大促", "W0大促", "W+1大促", "W-2叠加", "W-1叠加", "W0叠加", "W+1叠加", "W-2预测", "W-1预测", "W0预测", "W+1预测", "峰值周需求", "大促窗口需求", "四周合计", "峰值占四周比"]
ws.cell(1, 1, f"{ENTITY} · 双11前后四每周区域SKU脉冲预测").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for idx, c in enumerate(COMBOS):
    row = idx + 4
    vals = [c["region"], c["warehouse"], c["sku"], c["sku_name"]]
    vals += [
        (f"='基线与系数复算'!E{row}", c["baseline"]),
        (f"='数据快照'!Q{row}", c["seasonal"]),
        (f"='数据快照'!R{row}", c["promo"][0]),
        (f"='数据快照'!S{row}", c["promo"][1]),
        (f"='数据快照'!T{row}", c["promo"][2]),
        (f"='数据快照'!U{row}", c["promo"][3]),
    ]
    for wi in range(4):
        promo_col = chr(ord("G") + wi)
        coef_col = chr(ord("K") + wi)
        vals.append((f"=ROUND($F{row}*{promo_col}{row},4)", c["combined"][wi]))
    for wi in range(4):
        coef_col = chr(ord("K") + wi)
        vals.append((f"=ROUNDUP(ROUND($E{row}*{coef_col}{row},6),0)", c["forecasts"][wi]))
    vals += [
        (f"=Q{row}", c["peak_demand"]),
        (f"=Q{row}+R{row}", c["window_demand"]),
        (f"=SUM(O{row}:R{row})", c["total4"]),
        (f"=S{row}/U{row}", c["peak_share"]),
    ]
    fmts = {5: NUM2, 6: NUM4, 7: NUM4, 8: NUM4, 9: NUM4, 10: NUM4, 11: NUM4, 12: NUM4, 13: NUM4, 14: NUM4, 15: INT, 16: INT, 17: INT, 18: INT, 19: INT, 20: INT, 21: INT, 22: PCT6}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 30, 1, "合计", bold=True)
for col, expected in [(15, TOTAL["forecast_w2"]), (16, TOTAL["forecast_w1"]), (17, TOTAL["forecast_w0"]), (18, TOTAL["forecast_wa"]), (20, TOTAL["peak_window"]), (21, TOTAL["forecast_total"])]:
    L = get_column_letter(col)
    put(ws, 30, col, (f"=SUM({L}4:{L}27)", expected), fmt=INT, bold=True)
autowidth(ws, [12, 18, 14, 24] + [12] * 18)
wrap_all(ws, 1)
ws.freeze_panes = "A4"

# 安全库存与缺口
ws = wb.create_sheet("安全库存与缺口")
headers = ["区域", "仓库", "SKU", "SKU名称", "安全库存", "W0需求", "W+1需求", "大促窗口需求", "现有库存", "W-2在途", "W-1在途", "可用库存", "覆盖总需求", "备足前安全边际", "覆盖缺口", "箱规", "建议补货", "补货后安全边际", "缺口率", "库存状态", "边界判定", "箱规舍入多补"]
ws.cell(1, 1, f"{ENTITY} · 安全库存、覆盖缺口与临界判例").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for idx, c in enumerate(COMBOS):
    row = idx + 4
    vals = [c["region"], c["warehouse"], c["sku"], c["sku_name"]]
    vals += [
        (f"='基线与系数复算'!Q{row}", c["safety"]),
        (f"='周度脉冲预测'!Q{row}", c["forecasts"][2]),
        (f"='周度脉冲预测'!R{row}", c["forecasts"][3]),
        (f"=F{row}+G{row}", c["window_demand"]),
        (f"='数据快照'!V{row}", c["on_hand"]),
        (f"='数据快照'!W{row}", c["inbound_w2"]),
        (f"='数据快照'!X{row}", c["inbound_w1"]),
        (f"=SUM(I{row}:K{row})", c["available"]),
        (f"=H{row}+E{row}", c["requirement"]),
        (f"=L{row}-M{row}", c["margin_before"]),
        (f"=MAX(-N{row},0)", c["raw_gap"]),
        (f"='数据快照'!Y{row}", c["carton"]),
        (f"=CEILING(O{row},P{row})", c["order_units"]),
        (f"=N{row}+Q{row}", c["margin_after"]),
        (f"=O{row}/M{row}", c["gap_ratio"]),
        (f'=IF(N{row}=0,"临界平衡",IF(N{row}<0,"缺口","覆盖"))', c["stock_status"]),
        (f'=IF(N{row}=0,"安全库存临界",IF(AND(N{row}<0,O{row}<=P{row}),"缺口压线","常规"))', c["boundary"]),
        (f"=Q{row}-O{row}", c["rounding_overage"]),
    ]
    fmts = {5: INT, 6: INT, 7: INT, 8: INT, 9: INT, 10: INT, 11: INT, 12: INT, 13: INT, 14: INT, 15: INT, 16: INT, 17: INT, 18: INT, 19: PCT6, 22: INT}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 30, 1, "合计", bold=True)
for col, expected in [(5, TOTAL["safety"]), (8, TOTAL["peak_window"]), (9, TOTAL["on_hand"]), (10, TOTAL["inbound_w2"]), (11, TOTAL["inbound_w1"]), (12, TOTAL["available"]), (13, TOTAL["requirement"]), (14, TOTAL["margin_before"]), (15, TOTAL["raw_gap"]), (17, TOTAL["order_units"]), (22, TOTAL["rounding_overage"])]:
    L = get_column_letter(col)
    put(ws, 30, col, (f"=SUM({L}4:{L}27)", expected), fmt=INT, bold=True)
autowidth(ws, [12, 18, 14, 24] + [12] * 18)
wrap_all(ws, 1)
ws.freeze_panes = "A4"

# 分仓补货计划
ws = wb.create_sheet("分仓补货计划")
headers = ["区域", "仓库", "SKU", "SKU名称", "覆盖缺口", "箱规", "建议补货", "单件体积m³", "补货体积m³", "单件重量kg", "补货重量kg", "可用库存", "补货后库存", "补货后库存体积m³", "补货后安全边际", "到货硬截止", "发运节奏", "行级状态"]
ws.cell(1, 1, f"{ENTITY} · 分仓分SKU提前备货计划").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for idx, c in enumerate(COMBOS):
    row = idx + 4
    ship_rhythm = "无需补货" if c["order_units"] == 0 else "W-2优先，溢出W-1"
    line_status = "库存可覆盖" if c["order_units"] == 0 else ("压线补货" if c["raw_gap"] <= c["carton"] else "批量补货")
    vals = [c["region"], c["warehouse"], c["sku"], c["sku_name"]]
    vals += [
        (f"='安全库存与缺口'!O{row}", c["raw_gap"]),
        (f"='安全库存与缺口'!P{row}", c["carton"]),
        (f"='安全库存与缺口'!Q{row}", c["order_units"]),
        (f"='数据快照'!Z{row}", c["unit_volume"]),
        (f"=ROUND(G{row}*H{row},6)", c["order_volume"]),
        (f"='数据快照'!AA{row}", c["unit_weight"]),
        (f"=ROUND(G{row}*J{row},3)", c["order_weight"]),
        (f"='安全库存与缺口'!L{row}", c["available"]),
        (f"=L{row}+G{row}", c["post_units"]),
        (f"=ROUND(M{row}*H{row},6)", c["post_volume"]),
        (f"='安全库存与缺口'!R{row}", c["margin_after"]),
        ARRIVAL_CUTOFF,
        (f'=IF(G{row}=0,"无需补货","W-2优先，溢出W-1")', ship_rhythm),
        (f'=IF(G{row}=0,"库存可覆盖",IF(E{row}<=F{row},"压线补货","批量补货"))', line_status),
    ]
    fmts = {5: INT, 6: INT, 7: INT, 8: "0.0000", 9: NUM6, 10: "0.000", 11: NUM3, 12: INT, 13: INT, 14: NUM6, 15: INT, 16: "yyyy-mm-dd"}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 30, 1, "分仓汇总", bold=True)
ws.merge_cells("A30:F30")
summary_headers = ["区域", "仓库", "补货件数", "补货体积m³", "补货重量kg", "需补货行数", "库存可覆盖行数"]
for j, h in enumerate(summary_headers, 1):
    put(ws, 31, j, h, bold=True, fill=HDR)
for i, r in enumerate(REGION_SUM):
    row = 32 + i
    rows = [c for c in COMBOS if c["region_index"] == i]
    need_rows = sum(1 for c in rows if c["order_units"] > 0)
    cover_rows = 4 - need_rows
    vals = [
        r["region"], r["warehouse"],
        (f"=SUMIFS($G$4:$G$27,$A$4:$A$27,\"{r['region']}\")", r["order_units"]),
        (f"=SUMIFS($I$4:$I$27,$A$4:$A$27,\"{r['region']}\")", r["required_volume"]),
        (f"=SUMIFS($K$4:$K$27,$A$4:$A$27,\"{r['region']}\")", r["order_weight"]),
        (f"=COUNTIFS($A$4:$A$27,\"{r['region']}\",$R$4:$R$27,\"压线补货\")+COUNTIFS($A$4:$A$27,\"{r['region']}\",$R$4:$R$27,\"批量补货\")", need_rows),
        (f"=COUNTIFS($A$4:$A$27,\"{r['region']}\",$R$4:$R$27,\"库存可覆盖\")", cover_rows),
    ]
    fmts = {3: INT, 4: NUM6, 5: NUM3, 6: INT, 7: INT}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 39, 1, "合计", bold=True)
for col, expected in [(3, TOTAL["order_units"]), (4, TOTAL["order_volume"]), (5, TOTAL["order_weight"]), (6, STOCK_CNT["缺口"]), (7, STOCK_CNT["覆盖"] + STOCK_CNT["临界平衡"])]:
    L = get_column_letter(col)
    put(ws, 39, col, (f"=SUM({L}32:{L}37)", expected), fmt=NUM6 if col in (4,) else NUM3 if col == 5 else INT, bold=True)
autowidth(ws, [12, 18, 14, 24, 12, 10, 12, 14, 14, 14, 14, 12, 14, 18, 14, 14, 28, 14])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

# 运输舱位校验
ws = wb.create_sheet("运输舱位校验")
headers = ["区域", "仓库", "补货体积需求", "W-2舱位", "W-1舱位", "常规舱位合计", "W-2计划", "W-1计划", "舱位缺口", "舱位利用率", "舱位状态", "排舱闭合差", "处置动作"]
ws.cell(1, 1, f"{ENTITY} · 分仓运输舱位与提前备货节奏校验").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for i, r in enumerate(REGION_SUM):
    row = 4 + i
    summary_row = 32 + i
    lane_row = 34 + i
    vals = [
        r["region"], r["warehouse"],
        (f"='分仓补货计划'!D{summary_row}", r["required_volume"]),
        (f"='数据快照'!C{lane_row}", r["cap_w2"]),
        (f"='数据快照'!D{lane_row}", r["cap_w1"]),
        (f"=D{row}+E{row}", r["cap_total"]),
        (f"=MIN(C{row},D{row})", r["w2_plan"]),
        (f"=MIN(MAX(C{row}-G{row},0),E{row})", r["w1_plan"]),
        (f"=MAX(C{row}-F{row},0)", r["overflow"]),
        (f"=C{row}/F{row}", r["utilization"]),
        (f'=IF(I{row}>0,"舱位不足",IF(J{row}>=0.95,"满载压线",IF(J{row}>=0.85,"高利用","可承接")))', r["transport_status"]),
        (f"=ROUND(G{row}+H{row}+I{row}-C{row},6)", 0.0),
        (f'=IF(I{row}>0,"启用备用舱位并冻结低风险品类",IF(J{row}>=0.95,"预售批次错峰并复核载具","按W-2优先节奏执行"))', r["transport_action"]),
    ]
    fmts = {3: NUM6, 4: NUM2, 5: NUM2, 6: NUM2, 7: NUM6, 8: NUM6, 9: NUM6, 10: PCT6, 12: NUM6}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 12, 1, "合计", bold=True)
for col, expected in [(3, TOTAL["order_volume"]), (4, sum(r["cap_w2"] for r in REGION_SUM)), (5, sum(r["cap_w1"] for r in REGION_SUM)), (6, sum(r["cap_total"] for r in REGION_SUM)), (7, sum(r["w2_plan"] for r in REGION_SUM)), (8, sum(r["w1_plan"] for r in REGION_SUM)), (9, sum(r["overflow"] for r in REGION_SUM)), (12, 0.0)]:
    L = get_column_letter(col)
    put(ws, 12, col, (f"=SUM({L}4:{L}9)", xl_round(expected, 6)), fmt=NUM6, bold=True)
put(ws, 14, 1, "约束判读", bold=True)
put(ws, 14, 2, f"华东补货体积{REGION_SUM[0]['required_volume']:.6f}m³超过常规舱位{REGION_SUM[0]['cap_total']:.6f}m³，缺口{REGION_SUM[0]['overflow']:.6f}m³；华中利用率{REGION_SUM[3]['utilization']*100:.6f}%为满载压线。")
autowidth(ws, [12, 18, 16, 12, 12, 14, 12, 12, 12, 14, 14, 14, 46])
wrap_all(ws, 1)

# 履约约束与风险
ws = wb.create_sheet("履约约束与风险")
headers = ["区域", "仓库", "缺口组合数", "临界组合数", "A类峰值组合数", "补货体积", "舱位缺口", "舱位状态", "补货后库存体积", "其他占用体积", "存储容量", "存储利用率", "存储状态", "综合风险", "风险动作"]
ws.cell(1, 1, f"{ENTITY} · 履约约束触发与风险动作").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for i, r in enumerate(REGION_SUM):
    row = 4 + i
    lane_row = 34 + i
    vals = [
        r["region"], r["warehouse"],
        (f"=COUNTIFS('安全库存与缺口'!$A$4:$A$27,\"{r['region']}\",'安全库存与缺口'!$T$4:$T$27,\"缺口\")", r["gap_rows"]),
        (f"=COUNTIFS('安全库存与缺口'!$A$4:$A$27,\"{r['region']}\",'安全库存与缺口'!$T$4:$T$27,\"临界平衡\")", r["critical_rows"]),
        (f"=COUNTIFS('基线与系数复算'!$A$4:$A$27,\"{r['region']}\",'基线与系数复算'!$K$4:$K$27,\"A-锁仓锁舱\")", r["a_rows"]),
        (f"='运输舱位校验'!C{row}", r["required_volume"]),
        (f"='运输舱位校验'!I{row}", r["overflow"]),
        (f"='运输舱位校验'!K{row}", r["transport_status"]),
        (f"=SUMIFS('分仓补货计划'!$N$4:$N$27,'分仓补货计划'!$A$4:$A$27,\"{r['region']}\")", r["inventory_volume"]),
        (f"='数据快照'!F{lane_row}", r["other_volume"]),
        (f"='数据快照'!E{lane_row}", r["storage_cap"]),
        (f"=(I{row}+J{row})/K{row}", r["storage_util"]),
        (f'=IF(L{row}>=1,"超容",IF(L{row}>=0.95,"压线",IF(L{row}>=0.85,"高利用","可承接")))', r["storage_status"]),
        (f'=IF(OR(G{row}>0,L{row}>=1),"红色",IF(OR(C{row}>0,D{row}>0,L{row}>=0.95,E{row}>0),"橙色","绿色"))', r["risk_level"]),
        (f'=IF(N{row}="红色","冻结低风险补货并启用备用资源",IF(N{row}="橙色","纳入大促前每日复核","例行监控"))', r["risk_action"]),
    ]
    fmts = {3: INT, 4: INT, 5: INT, 6: NUM6, 7: NUM6, 9: NUM6, 10: NUM2, 11: NUM2, 12: PCT6}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 12, 1, "风险数量闭合", bold=True)
for row, level in enumerate(["红色", "橙色", "绿色"], 13):
    put(ws, row, 1, level)
    put(ws, row, 2, (f'=COUNTIF($N$4:$N$9,A{row})', RISK_CNT[level]), fmt=INT)
put(ws, 16, 2, ("=SUM(B13:B15)", 6), fmt=INT, bold=True)
autowidth(ws, [12, 18, 12, 12, 14, 12, 12, 14, 18, 14, 12, 14, 12, 10, 42])
wrap_all(ws, 1)

# 边界判例复核
ws = wb.create_sheet("边界判例复核")
headers = ["判例ID", "类型", "对象", "观测值", "阈值/对照", "系统判定", "预期解释", "复核结果"]
ws.cell(1, 1, f"{ENTITY} · 系数、库存与舱位边界判例复核").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
east_diaper = COMBO_BY_KEY[(0, 0)]
south_wipe = COMBO_BY_KEY[(1, 1)]
north_diaper = COMBO_BY_KEY[(2, 0)]
boundary_rows = [
    ["BC-01", "系数叠加压线", "华东×柔薄纸尿裤L码", ("='基线与系数复算'!J4", east_diaper["peak_combined"]), 2.5, ("='基线与系数复算'!K4", east_diaper["coef_class"]), "等于2.5000必须触发A档", ('=IF(AND(D4>=E4,F4="A-锁仓锁舱"),"通过","失败")', "通过")],
    ["BC-02", "系数压线下方", "华南×加厚婴儿湿巾80抽", ("='基线与系数复算'!J9", south_wipe["peak_combined"]), 2.5, ("='基线与系数复算'!K9", south_wipe["coef_class"]), "2.4990不得进入A档", ('=IF(AND(D5<E5,F5="B-高压提前"),"通过","失败")', "通过")],
    ["BC-03", "系数超线触发", "华北×柔薄纸尿裤L码", ("='基线与系数复算'!J12", north_diaper["peak_combined"]), 2.5, ("='基线与系数复算'!K12", north_diaper["coef_class"]), "2.5080高于阈值，必须触发A档", ('=IF(AND(D6>E6,F6="A-锁仓锁舱"),"通过","失败")', "通过")],
    ["BC-04", "安全库存临界", "华中×加厚婴儿湿巾80抽", ("='安全库存与缺口'!N17", zero_combo["margin_before"]), 0, ("='安全库存与缺口'!T17", zero_combo["stock_status"]), "安全边际恰为0，标识临界平衡", ('=IF(AND(D7=E7,F7="临界平衡"),"通过","失败")', "通过")],
    ["BC-05", "安全库存缺口压线", "西南×柔薄纸尿裤L码", ("='安全库存与缺口'!O20", critical_combo["raw_gap"]), critical_combo["carton"], ("='安全库存与缺口'!U20", critical_combo["boundary"]), "缺口17件小于1箱48件，补货只上取1箱", ('=IF(AND(D8>0,D8<=E8,F8="缺口压线"),"通过","失败")', "通过")],
    ["BC-06", "运输舱位不足", "华东线路", ("='运输舱位校验'!I4", REGION_SUM[0]["overflow"]), 0, ("='运输舱位校验'!K4", REGION_SUM[0]["transport_status"]), "补货体积超过两周常规舱位，触发备用舱位", ('=IF(AND(D9>E9,F9="舱位不足"),"通过","失败")', "通过")],
    ["BC-07", "运输满载压线", "华中线路", ("='运输舱位校验'!J7", REGION_SUM[3]["utilization"]), 0.95, ("='运输舱位校验'!K7", REGION_SUM[3]["transport_status"]), "利用率96.000000%但未超量，执行错峰复核", ('=IF(AND(D10>=E10,F10="满载压线"),"通过","失败")', "通过")],
]
for ridx, rowvals in enumerate(boundary_rows, 4):
    fmts = {4: NUM4 if ridx in (4, 5, 6) else NUM6 if ridx in (9, 10) else INT, 5: NUM4 if ridx in (4, 5, 6) else PCT6 if ridx == 10 else INT}
    for j, v in enumerate(rowvals, 1):
        put(ws, ridx, j, v, fmt=fmts.get(j))
put(ws, 13, 1, "复核闭合", bold=True)
put(ws, 13, 2, ('=COUNTIF(H4:H10,"通过")', 7), fmt=INT)
put(ws, 13, 3, "7个边界判例全部通过")
autowidth(ws, [12, 20, 28, 16, 14, 18, 58, 12])
wrap_all(ws, 1)

# 数据快照
ws = wb.create_sheet("数据快照")
snap_headers = ["区域", "仓库", "SKU", "SKU名称"] + [f"W{i:02d}销量" for i in range(1, 13)] + ["季节系数", "W-2大促系数", "W-1大促系数", "W0大促系数", "W+1大促系数", "现有库存", "W-2确认在途", "W-1确认在途", "箱规", "单件体积m³", "单件重量kg", "服务Z值", "提前期天"]
ws.cell(1, 1, f"{ENTITY} · 输入数据只读快照（与附件02~05一致）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(snap_headers))
for j, h in enumerate(snap_headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for idx, c in enumerate(COMBOS):
    row = idx + 4
    vals = [c["region"], c["warehouse"], c["sku"], c["sku_name"]] + c["history"] + [c["seasonal"], c["promo"][0], c["promo"][1], c["promo"][2], c["promo"][3], c["on_hand"], c["inbound_w2"], c["inbound_w1"], c["carton"], c["unit_volume"], c["unit_weight"], c["z"], c["leadtime"]]
    fmts = {i: INT for i in range(5, 17)}
    fmts.update({17: NUM4, 18: NUM4, 19: NUM4, 20: NUM4, 21: NUM4, 22: INT, 23: INT, 24: INT, 25: INT, 26: "0.0000", 27: "0.000", 28: "0.000", 29: INT})
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
ws.cell(32, 1, "仓配容量快照（附件05只读镜像）").font = TF
ws.merge_cells("A32:G32")
lane_headers = ["区域", "仓库", "W-2舱位m³", "W-1舱位m³", "存储容量m³", "其他占用m³", "到货硬截止"]
for j, h in enumerate(lane_headers, 1):
    put(ws, 33, j, h, bold=True, fill=HDR)
for i, r in enumerate(REGION_SUM):
    row = 34 + i
    vals = [r["region"], r["warehouse"], r["cap_w2"], r["cap_w1"], r["storage_cap"], r["other_volume"], ARRIVAL_CUTOFF]
    fmts = {3: NUM2, 4: NUM2, 5: NUM2, 6: NUM2, 7: "yyyy-mm-dd"}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
autowidth(ws, [12, 18, 14, 24] + [10] * 12 + [12] * 13)
wrap_all(ws, 1)
ws.freeze_panes = "A4"

# Save and independent readback validation.
deliverable_name = "双11大促区域履约需求预测与补货计划.xlsx"
path = os.path.join(DEL, deliverable_name)
formula_count = len(EXPECT)
formula_semantics_max_error = validate_formula_semantics(wb)
save_cached(wb, path)
wv = openpyxl.load_workbook(path, data_only=True)
wf = openpyxl.load_workbook(path, data_only=False)
actual_formulas = sum(1 for s in wf for row in s for c in row if c.data_type == "f")
assert actual_formulas == formula_count, (actual_formulas, formula_count)
errors = []
for (s, coord), exp in EXPECT.items():
    got = wv[s][coord].value
    if isinstance(got, datetime):
        got = float(to_excel(got.date()))
    elif isinstance(got, date):
        got = float(to_excel(got))
    ok = (got == exp) if isinstance(exp, str) else (got is not None and abs(float(got) - float(exp)) < 1e-8)
    if not ok:
        errors.append((s, coord, exp, got))
assert not errors, errors[:10]
# Recompute key classifications from read-back evidence.
base_ws = wv["基线与系数复算"]
for idx, c in enumerate(COMBOS, 4):
    assert base_ws.cell(idx, 10).value == c["peak_combined"]
    assert base_ws.cell(idx, 11).value == c["coef_class"]
safety_ws = wv["安全库存与缺口"]
for idx, c in enumerate(COMBOS, 4):
    assert safety_ws.cell(idx, 13).value == c["requirement"]
    assert safety_ws.cell(idx, 14).value == c["margin_before"]
    assert safety_ws.cell(idx, 17).value == c["order_units"]
# XML cache presence.
ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
cached = 0
with zipfile.ZipFile(path) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root = ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{ns}}}c"):
                if c.find(f"{{{ns}}}f") is not None:
                    assert c.find(f"{{{ns}}}v") is not None, (fn, c.attrib)
                    cached += 1
assert cached == formula_count, (cached, formula_count)

# ---------- stats, spec, docs and forbidden-brand scan ----------
TODAY = date.today().isoformat()
coef_ids = {k: "、".join(f'{c["region"]}{c["sku"]}' for c in COMBOS if c["coef_class"] == k) for k in ["A-锁仓锁舱", "B-高压提前", "C-常规脉冲"]}
gap_ids = "、".join(f'{c["region"]}{c["sku"]}' for c in COMBOS if c["stock_status"] == "缺口")
closure_diffs = {
    "combo_count": len(COMBOS) - 24,
    "history_cells": sum(len(c["history"]) for c in COMBOS) - 288,
    "forecast_weeks": TOTAL["forecast_total"] - (TOTAL["forecast_w2"] + TOTAL["forecast_w1"] + TOTAL["forecast_w0"] + TOTAL["forecast_wa"]),
    "inventory_bridge": TOTAL["available"] - TOTAL["requirement"] - TOTAL["margin_before"],
    "replenishment_bridge": TOTAL["order_units"] - TOTAL["raw_gap"] - TOTAL["rounding_overage"],
    "coef_class_count": sum(COEF_CNT.values()) - len(COMBOS),
    "stock_status_count": sum(STOCK_CNT.values()) - len(COMBOS),
    "transport_lane_count": sum(TRANS_STATUS_CNT.values()) - len(REGION_SUM),
    "risk_count": sum(RISK_CNT.values()) - len(REGION_SUM),
}
assert all(v == 0 for v in closure_diffs.values()), closure_diffs
COMBO_COUNT = len(COMBOS)
HISTORY_CELL_COUNT = sum(len(c["history"]) for c in COMBOS)
A_COUNT = COEF_CNT["A-锁仓锁舱"]
B_COUNT = COEF_CNT["B-高压提前"]
C_COUNT = COEF_CNT["C-常规脉冲"]
GAP_COUNT = STOCK_CNT["缺口"]
CRITICAL_COUNT = STOCK_CNT["临界平衡"]
COVER_COUNT = STOCK_CNT["覆盖"]
RED_COUNT = RISK_CNT["红色"]
ORANGE_COUNT = RISK_CNT["橙色"]
GREEN_COUNT = RISK_CNT["绿色"]

skill_desc = "履约网络规划工作流是「供应链与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖区域履约需求预测、安全库存、分仓补货与运输约束的全链路决策。"
roles = "供应链计划专员、履约网络规划经理、仓储运营经理、需求计划分析师、3PL对接专员、跨境物流经理"
ability_options = "建立区域需求预测基线 ||| 执行季节与大促系数预测 ||| 计算安全库存与覆盖缺口 ||| 制定分仓补货与运输计划 ||| 校验履约约束与风险"

prompt = f"""你是{ENTITY}供应链计划专员。2026-10-25 18:00为双11大促前区域履约需求预测冻结时点，需基于此前12个完整周销量，对6个区域仓×4个核心品类的24个区域SKU组合完成2026-11-09~11-15峰值周及前后节奏预测，输出《双11大促区域履约需求预测与补货计划.xlsx》，供提前备货、分仓补货、运输锁舱和履约风险控制使用。

现提供：附件01预测任务书与口径参数；附件02区域SKU历史销量台账（24组合×12周=288个销量样本格）；附件03季节与大促系数矩阵；附件04库存与提前备货在途台账；附件05仓配容量与运输舱位约束。

请完成：①建立基线：按最近4周销量0.1/0.2/0.3/0.4加权得到区域SKU周基线，并与12周均值交叉核对；②执行季节与大促系数脉冲预测：预测周叠加系数=季节系数×对应周大促系数，分别计算W-2、W-1、W0、W+1需求，W0为双11峰值周；③计算安全库存与覆盖缺口：安全库存=服务Z值×12周样本标准差×SQRT(提前期天数/7)，覆盖总需求=W0预测+W+1预测+安全库存，可用库存=现有库存+W-2确认在途+W-1确认在途，逐组合计算安全边际、覆盖缺口与临界状态；④制定分仓补货计划：缺口>0时按箱规向上取整，输出补货件数、体积、重量、到货硬截止与W-2优先/W-1溢出的发运节奏；⑤校验履约约束与风险：逐仓核对W-2/W-1常规舱位、舱位缺口、存储利用率、缺口组合、临界组合和A类峰值组合，输出红橙绿风险动作；⑥复核边界判例：W0叠加系数2.5000必须压线触发A档、2.4990不得入A档，华中湿巾安全边际恰为0，西南纸尿裤缺口{critical_combo["raw_gap"]}件小于1箱{critical_combo["carton"]}件，华东线路必须触发运输舱位不足。

注意：本题聚焦双11大促脉冲峰值系数与提前备货节奏，不是季度滚动常规预测。所有预测件数先按系数乘积ROUND到4位、需求乘积ROUND到6位再ROUNDUP为整数；金额不在本题范围。百分比保留6位小数；24组合、288个销量样本格、4周预测、库存桥、补货箱规舍入、运输排舱和系数/库存/风险分类计数必须闭合，所有勾稽差=0。"""

golden = f"""《双11大促区域履约需求预测与补货计划》目标结论
（{ENTITY} · 冻结时点2026-10-25 18:00 · 大促峰值日2026-11-11）

一、总体结论
{COMBO_COUNT}个区域SKU组合、{HISTORY_CELL_COUNT}个历史销量样本格全部纳入。加权基线总需求为{TOTAL["baseline"]:.2f}件/周；W-2/W-1/W0/W+1预测需求分别为{TOTAL["forecast_w2"]}/{TOTAL["forecast_w1"]}/{TOTAL["forecast_w0"]}/{TOTAL["forecast_wa"]}件，四周合计{TOTAL["forecast_total"]}件。W0+W+1大促窗口需求{TOTAL["peak_window"]}件，安全库存{TOTAL["safety"]}件，覆盖总需求{TOTAL["requirement"]}件。

二、基线与系数脉冲
华东纸尿裤W0叠加系数为1.2500×2.0000=2.5000，压线触发A-锁仓锁舱；华南湿巾为1.1900×2.1000=2.4990，只进入B-高压提前，不得入A档；华北纸尿裤为1.3200×1.9000=2.5080，超线触发A档。全量档位为A类{A_COUNT}个、B类{B_COUNT}个、C类{C_COUNT}个，合计{COMBO_COUNT}个闭合。

三、安全库存与覆盖缺口
可用库存合计{TOTAL["available"]}件，覆盖总需求{TOTAL["requirement"]}件，备足前净安全边际{TOTAL["margin_before"]}件。{GAP_COUNT}个组合存在正缺口，覆盖缺口合计{TOTAL["raw_gap"]}件；{COVER_COUNT}个组合覆盖，{CRITICAL_COUNT}个组合临界平衡。华中湿巾现有+在途-覆盖总需求恰为0，属于安全库存临界；西南纸尿裤缺口{critical_combo["raw_gap"]}件，小于1箱{critical_combo["carton"]}件，属于缺口压线。按箱规向上取整后建议补货{TOTAL["order_units"]}件，箱规舍入多补{TOTAL["rounding_overage"]}件，补货-缺口-多补=0。

四、分仓补货与运输计划
建议补货合计{TOTAL["order_units"]}件，体积{TOTAL["order_volume"]:.6f}m³、重量{TOTAL["order_weight"]:.3f}kg，所有大促补货须在2026-11-07前入库。华东补货体积{REGION_SUM[0]["required_volume"]:.6f}m³，W-2+W-1常规舱位{REGION_SUM[0]["cap_total"]:.6f}m³，舱位缺口{REGION_SUM[0]["overflow"]:.6f}m³，触发“舱位不足”和备用舱位约束；华中利用率{REGION_SUM[3]["utilization"]*100:.6f}%，为满载压线但未超量。华北为高利用，其余线路按W-2优先、溢出W-1执行。

五、履约约束与风险
综合风险为红色{RISK_CNT["红色"]}仓、橙色{RISK_CNT["橙色"]}仓、绿色{RISK_CNT["绿色"]}仓。华东因舱位不足为红色；华南、华北、华中、西南、东北均须纳入大促前每日复核。存储利用率最高的是华东{REGION_SUM[0]["storage_util"]*100:.6f}%，未超容但接近压线，入库波次须错峰。

六、交付闭合
交付物须保留基线、样本标准差、季节与大促系数、四每周预测、安全库存、覆盖缺口、箱规补货、运输舱位、存储约束、风险动作和7个边界判例。计数闭合：{COMBO_COUNT}组合、{HISTORY_CELL_COUNT}销量样本格、A/B/C={A_COUNT}/{B_COUNT}/{C_COUNT}、缺口/临界/覆盖={GAP_COUNT}/{CRITICAL_COUNT}/{COVER_COUNT}、红色/橙色/绿色={RED_COUNT}/{ORANGE_COUNT}/{GREEN_COUNT}；预测、库存桥、补货舍入、运输排舱勾稽差均为0。"""

steps = [
    "锁定预测口径：以2026-10-25 18:00为冻结时点，使用12个完整周销量和W-2/W-1/W0/W+1四段预测周；季节系数与大促系数只相乘不相加。",
    "建立区域需求基线：对每个区域SKU按最近4周0.1/0.2/0.3/0.4加权，复算12周均值、样本标准差、服务Z值和提前期参数。",
    "执行脉冲预测：逐组合计算四段叠加系数并ROUND到4位，再分别推算W-2、W-1、W0、W+1整数件需求，识别2.5000压线、2.4990压线下方和2.5080超线判例。",
    "计算安全库存与缺口：按服务Z值×样本标准差×SQRT(提前期/7)求安全库存，桥接W0+W+1需求、现有库存、确认在途、安全边际和覆盖缺口。",
    "制定补货与运输计划：缺口>0按箱规向上取整，汇总分仓补货件数、体积和重量，按W-2优先、W-1溢出校验常规舱位并识别华东舱位不足。",
    f"校验履约风险并闭合：整合缺口、临界、A类峰值、舱位利用率、存储利用率输出红橙绿动作；复核{COMBO_COUNT}组合、{HISTORY_CELL_COUNT}样本格、四周预测、库存桥、箱规舍入、运输排舱和边界判例勾稽差=0。",
]

rubrics = [
    ["区域需求预测基线完整准确", f"{COMBO_COUNT}个区域SKU均须按最近4周0.1/0.2/0.3/0.4加权；基线总需求为" + f'{TOTAL["baseline"]:.2f}' + "件/周，且与12周均值、最近4周合计可交叉追溯", "大促预测不能直接用单周销量或长期均值替代，加权基线体现近期需求趋势", "附件02历史销量明细；交付物基线与系数复算/周度脉冲预测", f"{COMBO_COUNT}组合、{HISTORY_CELL_COUNT}销量样本格；基线总需求" + f'{TOTAL["baseline"]:.2f}' + "件/周，容差±0.01", "允许调整列顺序，但权重、最近4周窗口和区域SKU粒度不得改变", "只用12周简单平均、漏掉区域或SKU、把订单数当销量件数——基线错误"],
    ["季节与大促系数叠加正确", f"四段预测周均须使用季节系数×大促系数；W0峰值叠加阈值判定为A类{A_COUNT}个、B类{B_COUNT}个、C类{C_COUNT}个", "季节性与大促脉冲是乘性叠加，直接相加会低估峰值并误判锁仓级别", "附件01预测口径、附件03系数矩阵；交付物基线与系数复算", f"华东纸尿裤{east_diaper['peak_combined']:.4f}、华南湿巾{south_wipe['peak_combined']:.4f}、华北纸尿裤{north_diaper['peak_combined']:.4f}；A/B/C={A_COUNT}/{B_COUNT}/{C_COUNT}，容差±0", "允许增加系数解释，但不得把2.4990四舍五入进A档", "把系数相加、只用大促系数、漏判压线边界——系数执行失败"],
    ["四每周脉冲预测准确", "W-2/W-1/W0/W+1预测需求须分别为" + f'{TOTAL["forecast_w2"]}/{TOTAL["forecast_w1"]}/{TOTAL["forecast_w0"]}/{TOTAL["forecast_wa"]}' + "件，四周合计" + f'{TOTAL["forecast_total"]}' + "件；W0峰值占比逐组合可复算", "双11预测必须体现大促前、中、后的脉冲节奏，而不是输出单一总量", "附件01预测周定义；交付物周度脉冲预测", "四周逐周合计与四周合计差=0；预测件数为整数，容差±0", "允许增加日粒度拆分，但周总量必须先与本答案一致", "只预测峰值日、不分W-2/W-1/W+1或四周无法闭合——脉冲预测失败"],
    ["安全库存计算正确", "安全库存须按服务Z值×12周样本标准差×SQRT(提前期/7)计算并ROUNDUP为整数；合计" + str(TOTAL["safety"]) + "件", "安全库存反映需求波动和补货提前期，不能使用仓库手工安全线或固定天数库存替代", "附件04库存与提前备货在途台账；交付物基线与系数复算/安全库存与缺口", f"{COMBO_COUNT}组合逐一保留Z值、提前期、样本标准差和安全库存；合计" + str(TOTAL["safety"]) + "件，容差±0", "允许说明服务水平假设，但Z值和提前期必须沿用附件输入", "用平均销量百分比充当安全库存、未用样本标准差或不取整——安全库存错误"],
    ["覆盖缺口与临界状态正确", "覆盖总需求=W0+W+1+安全库存；可用库存=现有+W-2/W-1确认在途；缺口合计" + str(TOTAL["raw_gap"]) + f"件，缺口/临界/覆盖={GAP_COUNT}/{CRITICAL_COUNT}/{COVER_COUNT}", "大促备足要看峰值周与尾波两周需求，并用确认在途补足可用库存；临界零缺口不等于有缓冲", "附件04库存口径；交付物安全库存与缺口", "覆盖总需求" + str(TOTAL["requirement"]) + "件、可用库存" + str(TOTAL["available"]) + "件、净安全边际" + str(TOTAL["margin_before"]) + f"件；华中湿巾边际恰为0、西南纸尿裤缺口{critical_combo['raw_gap']}件", "允许按仓库或SKU透视，但不得遗漏临界平衡和缺口压线标记", "只用W0一周需求、把未确认采购计入可用或忽略零边际——缺口判定错误"],
    ["分仓补货计划可执行", "缺口>0必须按箱规向上取整；建议补货合计" + str(TOTAL["order_units"]) + "件、舍入多补" + str(TOTAL["rounding_overage"]) + "件，补货体积" + f'{TOTAL["order_volume"]:.6f}' + "m³、重量" + f'{TOTAL["order_weight"]:.3f}' + "kg", "补货计划必须能落到箱规、体积、重量和到货硬截止，否则仓配与承运无法执行", "附件04箱规与单件体积重量、附件05到货硬截止；交付物分仓补货计划", f"西南纸尿裤缺口{critical_combo['raw_gap']}件只上取1箱{critical_combo['carton']}件；补货-缺口-舍入多补=0，容差±0", "允许补充供应商分批，但W0前到货硬截止不得晚于2026-11-07", "按缺口裸数补货、不换算体积重量或无到货截止——补货计划不可执行"],
    ["运输舱位校验正确", "逐仓按W-2优先、W-1溢出校验；华东补货体积" + f'{REGION_SUM[0]["required_volume"]:.6f}' + "m³、常规舱位" + f'{REGION_SUM[0]["cap_total"]:.6f}' + "m³、缺口" + f'{REGION_SUM[0]["overflow"]:.6f}' + "m³，必须触发舱位不足", "大促前运输资源是硬约束，不能默认无限舱位；满载与超量要区分", "附件05仓配容量与运输舱位约束；交付物运输舱位校验", "华东为唯一舱位不足线路；华中利用率" + f'{REGION_SUM[3]["utilization"]*100:.6f}' + "%为满载压线；排舱闭合差合计0.000000", "允许提出备用舱位或错峰方案，但必须先量化缺口", "把所有需求塞进W-1、忽略W-2优先、未识别华东缺口——运输校验失败"],
    ["履约约束与风险动作完整", f"须综合缺口组合、临界组合、A类峰值、舱位缺口、舱位利用率和存储利用率，输出红橙绿风险；红色{RED_COUNT}仓、橙色{ORANGE_COUNT}仓、绿色{GREEN_COUNT}仓", "履约风险不是单一库存问题，运输、库容和峰值系数会叠加影响大促保障", "附件05履约风险矩阵；交付物履约约束与风险", "华东红色；华南/华北/华中/西南/东北橙色；华东存储利用率" + f'{REGION_SUM[0]["storage_util"]*100:.6f}' + "%但未超容", "允许增加风险细分，但红橙绿数量和触发原因必须一致", "只看库存缺口、不看舱位/存储，或不给出动作——风险校验失败"],
    ["统计闭合、精度与边界复核正确", f"{COMBO_COUNT}组合、{HISTORY_CELL_COUNT}样本格、A/B/C={A_COUNT}/{B_COUNT}/{C_COUNT}、缺口/临界/覆盖={GAP_COUNT}/{CRITICAL_COUNT}/{COVER_COUNT}、风险={RED_COUNT}/{ORANGE_COUNT}/{GREEN_COUNT}；预测、库存桥、补货舍入、运输排舱勾稽差均为0；百分比6位小数", "答案必须可审计复算，压线判例和勾稽差是防止近似正确的关键门禁", "附件01边界判例规则、附件05统计约束；交付物预测结论总览/边界判例复核", "7个边界判例全部通过；所有勾稽差=0.000000，容差±0", "允许增加校验项，但不得修改分母、精度或互斥分类", "百分比只保留2位、计数重叠、勾稽差非零或边界判例缺失——统计错误"],
    ["大促履约规划洞察与提前备货建议（加分项）", f"提出至少1条基于实算结果的执行建议，如华东优先锁定备用舱位{REGION_SUM[0]['overflow']:.6f}m³、华中湿巾临界库存禁止挪用、西南纸尿裤小缺口按1箱{critical_combo['carton']}件补货即可、A类组合提前锁仓锁舱", "加分项考察把预测底稿转化为双11前资源调度动作的能力", "交付物预测结论总览/运输舱位校验/边界判例复核", "建议必须引用具体区域、SKU、件数、体积、系数或风险等级，不得空泛", "允许等价建议，如按W-2优先排车或对红色仓每日复盘", "只复述总数、无数据支撑，或建议忽略舱位约束——不构成加分"],
]

spec = {
    "tid": TID, "s2": "履约网络规划工作流", "s3": "预测区域履约需求", "industry": "零售电商", "meta_hit": True,
    "skill_desc": skill_desc, "roles": roles, "ability_options": ability_options, "ability_pick": [0, 1, 2, 3, 4],
    "qualification": "9年零售电商供应链计划、区域履约网络规划与双11大促保障经验，主导过母婴品类多区域仓需求预测、季节与大促系数建模、安全库存重算、提前备货、分仓补货、3PL运输锁舱和履约风险门禁；能够把12周销量、系数矩阵、库存与仓配容量转化为可审计、可复算、可执行的大促预测与补货计划。",
    "prompt": prompt,
    "attach_list": "附件01_预测任务书与口径参数.xlsx；附件02_区域SKU历史销量台账.xlsx；附件03_季节与大促系数矩阵.xlsx；附件04_库存与提前备货在途台账.xlsx；附件05_仓配容量与运输舱位约束.xlsx（5份）",
    "long_attach1": "本题需要5份附件，因为双11区域履约需求预测不是单表销量外推。附件01固化预测周、基线权重、系数叠加、峰值档位、安全库存、覆盖缺口、箱规补货和边界判例；附件02提供24个区域SKU组合12周共288个销量样本；附件03提供季节系数与W-2/W-1/W0/W+1大促系数矩阵；附件04提供现有库存、确认在途、箱规、体积、重量、服务Z值和提前期；附件05提供分仓W-2/W-1舱位、存储容量、其他占用和运输约束。缺任一附件，基线、脉冲预测、安全库存、缺口、补货或舱位约束均不能唯一复算。",
    "steps": steps,
    "golden": golden,
    "deliverable": "双11大促区域履约需求预测与补货计划.xlsx（deliverables/，9个工作表：预测结论总览/基线与系数复算/周度脉冲预测/安全库存与缺口/分仓补货计划/运输舱位校验/履约约束与风险/边界判例复核/数据快照，真实公式含OOXML缓存）",
    "long_attach2": "交付物含9张工作表：总览闭合24组合、288样本格、四周预测、库存、补货、舱位与风险计数；基线表保留加权基线、12周均值、样本标准差、季节与W0系数叠加和安全库存；脉冲表保留W-2/W-1/W0/W+1叠加系数和整数需求；缺口表桥接覆盖需求、现有库存、确认在途、安全边际、缺口、箱规和临界状态；补货表输出件数、体积、重量、到货硬截止和分仓汇总；运输表按W-2优先、W-1溢出验证舱位；风险表整合缺口、临界、A类峰值、舱位和存储约束；边界表复核7个压线/临界/不足判例；数据快照保存与附件一致的只读输入。该底稿是提前备货、锁舱审批和大促履约风险复盘的执行依据，压缩会丢失证据链。",
    "rubrics": rubrics,
    "online": False, "difficulty": "high", "position": "供应链计划专员",
}
json.dump(spec, open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

ability_text = "建立区域需求预测基线 \\|\\|\\| 执行季节与大促系数预测 \\|\\|\\| 计算安全库存与覆盖缺口 \\|\\|\\| 制定分仓补货与运输计划 \\|\\|\\| 校验履约约束与风险 [5/5]"
task_md = f'''---
title: 预测区域履约需求 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 预测区域履约需求 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 履约网络规划工作流 |
| 三级Skill | 预测区域履约需求 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10条为加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby双11大促前分区域需求预测。冻结时点为2026-10-25 18:00，对象是6个区域仓×4个核心品类的24个区域SKU组合。任务链路为12周销量基线→季节系数×大促系数脉冲预测→安全库存与覆盖缺口→分仓补货与运输计划→履约约束与风险校验。

## 与 T7 区隔

- 本题（T6）是**双11大促脉冲预测**：显式使用季节系数×W-2/W-1/W0/W+1大促系数，峰值周W0叠加系数最高2.5080，并要求W-2优先、W-1溢出的提前备货节奏。
- T7是**季度滚动常规预测**：无大促脉冲峰值系数，不出现2.5000压线锁仓、双11前到货硬截止、运输舱位脉冲校验。
- 本题边界判例包括系数叠加压线（2.5000/2.4990/2.5080）、安全库存缺口临界（华中湿巾边际0、西南纸尿裤缺口17件）和运输舱位不足触发（华东缺口{REGION_SUM[0]["overflow"]:.6f}m³）。

## meta 说明

`skill_desc`、`roles` 逐字采用权威 brief 的 P1 组二契约；`ability_options` 为剥掉旧后缀后的5项原文，`ability_pick=[0,1,2,3,4]`，构建器合成 `[5/5]`。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 对象：24个区域SKU组合、6个区域仓、288个历史销量样本格。
- 基线与预测：加权基线总需求{TOTAL["baseline"]:.2f}件/周；W-2/W-1/W0/W+1={TOTAL["forecast_w2"]}/{TOTAL["forecast_w1"]}/{TOTAL["forecast_w0"]}/{TOTAL["forecast_wa"]}件，四周合计{TOTAL["forecast_total"]}件。
- 系数档位：A类{COEF_CNT["A-锁仓锁舱"]}、B类{COEF_CNT["B-高压提前"]}、C类{COEF_CNT["C-常规脉冲"]}；华东纸尿裤2.5000压线、华南湿巾2.4990压线下方、华北纸尿裤2.5080超线。
- 库存：覆盖总需求{TOTAL["requirement"]}件、安全库存{TOTAL["safety"]}件、可用库存{TOTAL["available"]}件、覆盖缺口{TOTAL["raw_gap"]}件；缺口/临界/覆盖={STOCK_CNT["缺口"]}/{STOCK_CNT["临界平衡"]}/{STOCK_CNT["覆盖"]}。
- 补货：建议补货{TOTAL["order_units"]}件，舍入多补{TOTAL["rounding_overage"]}件，体积{TOTAL["order_volume"]:.6f}m³、重量{TOTAL["order_weight"]:.3f}kg。
- 运输：华东缺口{REGION_SUM[0]["overflow"]:.6f}m³触发舱位不足；华中利用率{REGION_SUM[3]["utilization"]*100:.6f}%满载压线。
- 风险：红色{RISK_CNT["红色"]}、橙色{RISK_CNT["橙色"]}、绿色{RISK_CNT["绿色"]}；交付物公式{formula_count}个，OOXML缓存{cached}个，回读零误差。

## 产物清单

- `attachments/`（5）：附件01_预测任务书与口径参数.xlsx、附件02_区域SKU历史销量台账.xlsx、附件03_季节与大促系数矩阵.xlsx、附件04_库存与提前备货在途台账.xlsx、附件05_仓配容量与运输舱位约束.xlsx
- `deliverables/`（1）：双11大促区域履约需求预测与补货计划.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 预测区域履约需求 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 预测区域履约需求

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 履约网络规划工作流 |
| 三级Skill | 预测区域履约需求 |
| 场景 | 双11大促前分区域需求预测：基线+季节与大促系数脉冲+安全库存+分仓补货+运输约束 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：建立区域需求预测基线、执行季节与大促系数预测、计算安全库存与覆盖缺口、制定分仓补货与运输计划、校验履约约束与风险。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 冻结时点：2026-10-25 18:00；历史窗口：2026-08-03~2026-10-25共12个完整周。
- 预测周：W-2=2026-10-26~11-01，W-1=2026-11-02~11-08，W0=2026-11-09~11-15，W+1=2026-11-16~11-22。
- 对象：6区域仓×4品类=24个区域SKU组合，288个历史销量样本格。
- 大促脉冲：季节系数×各预测周大促系数；W0叠加系数≥2.5000为A类锁仓锁舱。
- 覆盖需求：W0预测+W+1预测+安全库存；可用库存：现有库存+W-2确认在途+W-1确认在途。
- 补货：缺口>0按箱规向上取整；运输：W-2舱位优先，溢出W-1，超过两周常规舱位触发不足。

## 与 T7 的实质区隔

本题（T6）为双11大促前区域需求预测，核心是大促脉冲峰值系数与提前备货节奏；T7为季度滚动常规预测，无大促干扰、无W0峰值周、无双11前到货硬截止、无运输舱位脉冲约束。两题虽同s3同meta，但系数体系、预测节奏、库存覆盖窗口、风险判例和交付用途必须实质区隔。

## 边界判例

- 系数叠加压线：华东纸尿裤W0叠加系数1.2500×2.0000=2.5000，必须触发A档；华南湿巾1.1900×2.1000=2.4990，不得入A档；华北纸尿裤1.3200×1.9000=2.5080，超线触发。
- 安全库存缺口临界：华中湿巾备足前安全边际恰为0；西南纸尿裤缺口17件，小于1箱48件，补货按1箱上取。
- 运输舱位不足：华东补货体积{REGION_SUM[0]["required_volume"]:.6f}m³，高于常规舱位{REGION_SUM[0]["cap_total"]:.6f}m³，缺口{REGION_SUM[0]["overflow"]:.6f}m³；华中利用率{REGION_SUM[3]["utilization"]*100:.6f}%为满载压线。

## 关键数字（stats.json实算）

- 基线：{TOTAL["baseline"]:.2f}件/周；四周预测：{TOTAL["forecast_w2"]}/{TOTAL["forecast_w1"]}/{TOTAL["forecast_w0"]}/{TOTAL["forecast_wa"]}件，合计{TOTAL["forecast_total"]}件。
- 窗口：W0+W+1需求{TOTAL["peak_window"]}件；安全库存{TOTAL["safety"]}件；覆盖总需求{TOTAL["requirement"]}件。
- 库存：现有{TOTAL["on_hand"]}件、W-2在途{TOTAL["inbound_w2"]}件、W-1在途{TOTAL["inbound_w1"]}件、可用{TOTAL["available"]}件；净安全边际{TOTAL["margin_before"]}件。
- 缺口：{STOCK_CNT["缺口"]}个组合缺口、{STOCK_CNT["临界平衡"]}个临界、{STOCK_CNT["覆盖"]}个覆盖；覆盖缺口{TOTAL["raw_gap"]}件。
- 补货：建议{TOTAL["order_units"]}件、舍入多补{TOTAL["rounding_overage"]}件、体积{TOTAL["order_volume"]:.6f}m³、重量{TOTAL["order_weight"]:.3f}kg。
- 系数：A/B/C={COEF_CNT["A-锁仓锁舱"]}/{COEF_CNT["B-高压提前"]}/{COEF_CNT["C-常规脉冲"]}；风险：红/橙/绿={RISK_CNT["红色"]}/{RISK_CNT["橙色"]}/{RISK_CNT["绿色"]}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_预测任务书与口径参数.xlsx、附件02_区域SKU历史销量台账.xlsx、附件03_季节与大促系数矩阵.xlsx、附件04_库存与提前备货在途台账.xlsx、附件05_仓配容量与运输舱位约束.xlsx
- deliverables/：双11大促区域履约需求预测与补货计划.xlsx（{len(wb.sheetnames)}表）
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

stats_core = {
    "tid": TID,
    "generated_date": TODAY,
    "freeze_date": FREEZE.isoformat(),
    "promo_day": PROMO_DAY.isoformat(),
    "arrival_cutoff": ARRIVAL_CUTOFF.isoformat(),
    "history_weeks": 12,
    "region_count": len(REGION_DEFS),
    "sku_count": len(SKU_DEFS),
    "combo_count": len(COMBOS),
    "history_cell_count": sum(len(c["history"]) for c in COMBOS),
    "baseline_total": TOTAL["baseline"],
    "forecast_by_week": {"W-2": TOTAL["forecast_w2"], "W-1": TOTAL["forecast_w1"], "W0": TOTAL["forecast_w0"], "W+1": TOTAL["forecast_wa"]},
    "forecast_total": TOTAL["forecast_total"],
    "promo_window_demand": TOTAL["peak_window"],
    "safety_stock_total": TOTAL["safety"],
    "on_hand_total": TOTAL["on_hand"],
    "inbound_w2_total": TOTAL["inbound_w2"],
    "inbound_w1_total": TOTAL["inbound_w1"],
    "available_total": TOTAL["available"],
    "coverage_requirement_total": TOTAL["requirement"],
    "margin_before_total": TOTAL["margin_before"],
    "coverage_gap_total": TOTAL["raw_gap"],
    "order_units_total": TOTAL["order_units"],
    "rounding_overage_total": TOTAL["rounding_overage"],
    "order_volume_m3": TOTAL["order_volume"],
    "order_weight_kg": TOTAL["order_weight"],
    "coef_counts": dict(COEF_CNT),
    "coef_ids": coef_ids,
    "stock_status_counts": dict(STOCK_CNT),
    "gap_combo_ids": gap_ids.split("、"),
    "transport_status_counts": {k: TRANS_STATUS_CNT[k] for k in ["舱位不足", "满载压线", "高利用", "可承接"]},
    "risk_counts": {k: RISK_CNT[k] for k in ["红色", "橙色", "绿色"]},
    "region_summary": {r["region"]: dict(warehouse=r["warehouse"], order_units=r["order_units"], required_volume_m3=r["required_volume"], cap_w2_m3=r["cap_w2"], cap_w1_m3=r["cap_w1"], overflow_m3=r["overflow"], utilization_pct6=pct6(r["utilization"]), transport_status=r["transport_status"], inventory_volume_m3=r["inventory_volume"], storage_utilization_pct6=pct6(r["storage_util"]), storage_status=r["storage_status"], risk_level=r["risk_level"]) for r in REGION_SUM},
    "boundary_cases": {
        "coef_exact": {"combo": "华东×BB-LD-L", "value": east_diaper["peak_combined"], "class": east_diaper["coef_class"]},
        "coef_below": {"combo": "华南×BB-WW-80", "value": south_wipe["peak_combined"], "class": south_wipe["coef_class"]},
        "coef_above": {"combo": "华北×BB-LD-L", "value": north_diaper["peak_combined"], "class": north_diaper["coef_class"]},
        "safety_zero": {"combo": "华中×BB-WW-80", "margin": zero_combo["margin_before"], "status": zero_combo["stock_status"]},
        "safety_gap_small": {"combo": "西南×BB-LD-L", "gap": critical_combo["raw_gap"], "carton": critical_combo["carton"], "order_units": critical_combo["order_units"], "boundary": critical_combo["boundary"]},
        "transport_overflow": {"lane": "华东", "overflow_m3": REGION_SUM[0]["overflow"], "status": REGION_SUM[0]["transport_status"]},
    },
    "closure_differences": {k: float(v) for k, v in closure_diffs.items()},
    "formula_count": formula_count,
    "formula_cached_count": cached,
    "formula_readback_errors": 0,
    "formula_semantics_max_error": formula_semantics_max_error,
    "formula_semantics_errors": 0,
    "deliverable_sheet_count": len(wb.sheetnames),
    "deliverable_sheets": wb.sheetnames,
    "percentage_precision": 6,
    "rounding": "Decimal+ROUND_HALF_UP for decimal rounding; ROUNDUP integer units; carton CEILING",
}

BANNED = ["朵" + "芽", "Do" + "oya", "do" + "oya", "乐" + "购" + "优" + "品"]
def scan_forbidden():
    hits, paths = [], []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != "__pycache__"]
        for fn in files:
            paths.append(os.path.join(base, fn))
    if os.path.exists(doc_path):
        paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith(".xlsx"):
            with zipfile.ZipFile(p) as z:
                text = "\n".join(z.read(n).decode("utf-8", "ignore") for n in z.namelist() if n.endswith(".xml"))
        else:
            text = open(p, encoding="utf-8", errors="ignore").read()
        for word in BANNED:
            if word in text:
                hits.append((os.path.relpath(p, PKG), word))
    return hits

brand_hits = scan_forbidden()
assert not brand_hits, brand_hits
stats_core["brand_scan_hits"] = brand_hits
json.dump(stats_core, open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
print(json.dumps({
    "formulas": formula_count,
    "cached": cached,
    "readback_errors": 0,
    "formula_semantics_errors": 0,
    "stats": "tmp/stats.json",
    "forecast": stats_core["forecast_by_week"],
    "coverage_gap_total": TOTAL["raw_gap"],
    "order_units_total": TOTAL["order_units"],
    "transport_overflow_m3": REGION_SUM[0]["overflow"],
}, ensure_ascii=False))
