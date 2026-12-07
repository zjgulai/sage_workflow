#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037467139247926 2027年度母婴类目供给缺口量化分析与招商配额。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP, ROUND_CEILING
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037467139247926"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
ANALYSIS_DATE = date(2026, 12, 1)
PLAN_YEAR = 2027
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def q6(x): return D(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)
def q2(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def pct6(x): return f"{(D(x) * D(100)).quantize(Decimal('0.000001'), rounding=ROUND_HALF_UP)}%"
def ceil_decimal(x): return int(D(x).to_integral_value(rounding=ROUND_CEILING))

# ---------- input model ----------
CAT_ORDER = ["纸尿裤/拉拉裤", "奶粉/辅食", "喂养用品", "洗护护肤", "玩具/早教", "孕产/出行"]
BAND_ORDER = ["平价", "大众", "中高端", "高端"]
LOW_BANDS, HIGH_BANDS = ("平价", "大众"), ("中高端", "高端")
CAT_META = {
    "纸尿裤/拉拉裤": {"growth": Decimal("0.12"), "weight": Decimal("1.20"), "capacity": {"平价": 45000, "大众": 40000, "中高端": 30000, "高端": 18000}},
    "奶粉/辅食": {"growth": Decimal("0.10"), "weight": Decimal("1.15"), "capacity": {"平价": 35000, "大众": 38000, "中高端": 30000, "高端": 20000}},
    "喂养用品": {"growth": Decimal("0.08"), "weight": Decimal("1.00"), "capacity": {"平价": 18000, "大众": 20000, "中高端": 16000, "高端": 10000}},
    "洗护护肤": {"growth": Decimal("0.11"), "weight": Decimal("1.05"), "capacity": {"平价": 25000, "大众": 22000, "中高端": 18000, "高端": 12000}},
    "玩具/早教": {"growth": Decimal("0.15"), "weight": Decimal("0.95"), "capacity": {"平价": 15000, "大众": 18000, "中高端": 16000, "高端": 12000}},
    "孕产/出行": {"growth": Decimal("0.18"), "weight": Decimal("1.10"), "capacity": {"平价": 12000, "大众": 14000, "中高端": 10000, "高端": 6000}},
}
CONVERSION = {"平价": Decimal("0.55"), "大众": Decimal("0.50"), "中高端": Decimal("0.45"), "高端": Decimal("0.40")}
TARGET_COVERAGE = {"P0紧急缺口": Decimal("1.20"), "P1重点缺口": Decimal("1.15"), "P2关注缺口": Decimal("1.10"), "P3轻微缺口": Decimal("1.05"), "平衡": Decimal("1.00"), "结构性过剩": Decimal("1.00")}
GRADE_ORDER = ["P0紧急缺口", "P1重点缺口", "P2关注缺口", "P3轻微缺口", "平衡", "结构性过剩"]
# 类目、价格带、2027预测需求件数、当前有效供给件数。需求与供给均为标准化年度件数。
CELL_INPUTS = [
    ("纸尿裤/拉拉裤", "平价", 480000, 336000), ("纸尿裤/拉拉裤", "大众", 360000, 288000), ("纸尿裤/拉拉裤", "中高端", 220000, 242000), ("纸尿裤/拉拉裤", "高端", 90000, 117000),
    ("奶粉/辅食", "平价", 300000, 270000), ("奶粉/辅食", "大众", 340000, 323000), ("奶粉/辅食", "中高端", 260000, 247000), ("奶粉/辅食", "高端", 110000, 143000),
    ("喂养用品", "平价", 180000, 126000), ("喂养用品", "大众", 220000, 176000), ("喂养用品", "中高端", 150000, 150000), ("喂养用品", "高端", 70000, 70000),
    ("洗护护肤", "平价", 260000, 221000), ("洗护护肤", "大众", 210000, 168000), ("洗护护肤", "中高端", 170000, 187000), ("洗护护肤", "高端", 80000, 96000),
    ("玩具/早教", "平价", 140000, 133000), ("玩具/早教", "大众", 180000, 162000), ("玩具/早教", "中高端", 160000, 176000), ("玩具/早教", "高端", 120000, 150000),
    ("孕产/出行", "平价", 90000, 72000), ("孕产/出行", "大众", 130000, 123500), ("孕产/出行", "中高端", 150000, 120000), ("孕产/出行", "高端", 100000, 85000),
]

def grade_of(gap_rate, supply, demand):
    if gap_rate >= Decimal("0.30"):
        return "P0紧急缺口"
    if gap_rate >= Decimal("0.20"):
        return "P1重点缺口"
    if gap_rate >= Decimal("0.10"):
        return "P2关注缺口"
    if gap_rate > Decimal("0"):
        return "P3轻微缺口"
    return "平衡" if supply == demand else "结构性过剩"

CELLS = []
for idx, (cat, band, demand, supply) in enumerate(CELL_INPUTS, 1):
    meta = CAT_META[cat]
    gap = max(demand - supply, 0)
    surplus = max(supply - demand, 0)
    ratio = D(supply) / D(demand)
    gap_rate = D(gap) / D(demand)
    surplus_rate = D(surplus) / D(demand)
    grade = grade_of(gap_rate, supply, demand)
    coverage = TARGET_COVERAGE[grade]
    target_supply = int((D(demand) * coverage).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    required = max(target_supply - supply, 0)
    capacity = meta["capacity"][band]
    conversion = CONVERSION[band]
    onboard = ceil_decimal(D(required) / D(capacity)) if required > 0 else 0
    outreach = ceil_decimal(D(onboard) / conversion) if onboard > 0 else 0
    priority = q2(D(gap) / D(1000) * (D(1) + meta["growth"]) * meta["weight"])
    boundary = "压线判例" if gap_rate in (Decimal("0.300000"), Decimal("0.200000"), Decimal("0.100000")) else ("零缺口平衡判例" if gap == 0 and surplus == 0 else "")
    action = "定向招商" if onboard > 0 else ("暂停新增并引导存量结构调整" if surplus > 0 else "保持监控")
    CELLS.append(dict(id=f"U-{idx:02d}", cat=cat, band=band, demand=demand, supply=supply,
                      growth=meta["growth"], weight=meta["weight"], ratio=ratio,
                      gap=gap, gap_rate=gap_rate, surplus=surplus, surplus_rate=surplus_rate,
                      grade=grade, coverage=coverage, target_supply=target_supply, required=required,
                      capacity=capacity, conversion=conversion, onboard=onboard, outreach=outreach,
                      priority=priority, boundary=boundary, action=action))

assert len(CELLS) == 24
GRADE_COUNT = Counter(c["grade"] for c in CELLS)
assert GRADE_COUNT == Counter({"结构性过剩": 7, "P1重点缺口": 5, "P2关注缺口": 4, "P3轻微缺口": 4, "P0紧急缺口": 2, "平衡": 2})
TOTAL_DEMAND = sum(c["demand"] for c in CELLS)
TOTAL_SUPPLY = sum(c["supply"] for c in CELLS)
POSITIVE_GAP = sum(c["gap"] for c in CELLS)
TOTAL_SURPLUS = sum(c["surplus"] for c in CELLS)
NET_GAP = TOTAL_DEMAND - TOTAL_SUPPLY
REQUIRED_TOTAL = sum(c["required"] for c in CELLS)
TARGET_SUPPLY_TOTAL = sum(c["target_supply"] for c in CELLS)
ONBOARD_TOTAL = sum(c["onboard"] for c in CELLS)
OUTREACH_TOTAL = sum(c["outreach"] for c in CELLS)
PRIORITY_TOTAL = sum((c["priority"] for c in CELLS), Decimal("0.00"))
assert (TOTAL_DEMAND, TOTAL_SUPPLY, POSITIVE_GAP, TOTAL_SURPLUS, NET_GAP) == (4570000, 4181500, 549500, 161000, 388500)
assert POSITIVE_GAP - TOTAL_SURPLUS == NET_GAP
assert (REQUIRED_TOTAL, ONBOARD_TOTAL, OUTREACH_TOTAL) == (963500, 48, 101)
SHORTAGE_CELLS = sorted([c for c in CELLS if c["gap"] > 0], key=lambda c: (-float(c["priority"]), c["id"]))
NO_GAP_CELLS = [c for c in CELLS if c["gap"] == 0]
assert len(SHORTAGE_CELLS) == 15 and len(NO_GAP_CELLS) == 9

# ---------- merchant supply mapping rows ----------
MERCHANT_POOL = {
    "纸尿裤/拉拉裤": [("SM-01", "贝安母婴连锁"), ("SM-02", "优哺时代商贸"), ("SM-03", "安睡宝婴童用品"), ("SM-04", "小奶牛供应链")],
    "奶粉/辅食": [("SM-05", "启初优选商贸"), ("SM-06", "禾贝亲子用品"), ("SM-07", "星糖母婴专营"), ("SM-08", "青柠婴童商贸")],
    "喂养用品": [("SM-09", "布谷优选供应链"), ("SM-10", "初阳亲子百货"), ("SM-11", "蓝鲸母婴连锁"), ("SM-12", "晨光喂养用品")],
    "洗护护肤": [("SM-13", "木果母婴专营"), ("SM-14", "白鹿婴童连锁"), ("SM-15", "柚见亲子用品"), ("SM-16", "森鹿洗护商贸")],
    "玩具/早教": [("SM-17", "星桥宝贝商贸"), ("SM-18", "乐玩启蒙用品"), ("SM-19", "拾光亲子用品"), ("SM-20", "橙意早教商贸")],
    "孕产/出行": [("SM-21", "启航婴童连锁"), ("SM-22", "小鹿蓝山商贸"), ("SM-23", "暖阳亲子用品"), ("SM-24", "禾木出行用品")],
}
ALIASES = {
    "纸尿裤/拉拉裤": ["纸尿裤", "拉拉裤", "尿裤尿裤"],
    "奶粉/辅食": ["婴配奶粉", "婴幼儿辅食", "奶粉辅食"],
    "喂养用品": ["奶瓶餐具", "喂养器具", "水杯餐具"],
    "洗护护肤": ["婴童洗护", "宝宝护肤", "洗护清洁"],
    "玩具/早教": ["益智玩具", "早教玩具", "婴童玩具"],
    "孕产/出行": ["孕产用品", "母婴出行", "推车座椅"],
}
SUPPLY_ROWS = []
for ci, cell in enumerate(CELLS):
    first = cell["supply"] * 58 // 100
    second = cell["supply"] - first
    assert first + second == cell["supply"] and first >= 0 and second >= 0
    band_idx = BAND_ORDER.index(cell["band"])
    merchants = MERCHANT_POOL[cell["cat"]]
    for k, units in enumerate((first, second)):
        mid, mname = merchants[(band_idx + k) % len(merchants)]
        alias = ALIASES[cell["cat"]][(band_idx + k) % len(ALIASES[cell["cat"]])]
        SUPPLY_ROWS.append(dict(row_id=f"MAP-{len(SUPPLY_ROWS)+1:03d}", merchant_id=mid, merchant_name=mname,
                                original_cat=alias, std_cat=cell["cat"], band=cell["band"], raw_capacity=units,
                                status="有效映射", include_flag=1, effective_units=units, exclusion_reason="",
                                evidence_date=date(2026, 11, 30)))
VALID_MAPPING_COUNT = len(SUPPLY_ROWS)
EXCLUDED_INPUTS = [
    ("SM-06", "禾贝亲子用品", "进口奶粉", "奶粉/辅食", "高端", 12000, "重复铺货剔除", "同一商家同一价格带重复铺货"),
    ("SM-15", "柚见亲子用品", "宝宝护肤", "洗护护肤", "中高端", 18000, "停售排除", "商家主推系列已停售"),
    ("SM-23", "暖阳亲子用品", "家居母婴杂项", "", "高端", 9000, "类目外排除", "原始类目不属于母婴类目范围"),
    ("SM-03", "安睡宝婴童用品", "纸尿裤", "纸尿裤/拉拉裤", "", 15000, "价格带未映射", "缺少价格带标签且人工复核未完成"),
    ("SM-18", "乐玩启蒙用品", "益智玩具", "玩具/早教", "高端", 11000, "商家停用排除", "商家账户停用"),
    ("SM-11", "蓝鲸母婴连锁", "奶瓶餐具", "喂养用品", "大众", 13000, "资质过期排除", "食品接触材料资质过期"),
]
for mid, mname, original, stdcat, band, raw, status, reason in EXCLUDED_INPUTS:
    SUPPLY_ROWS.append(dict(row_id=f"MAP-{len(SUPPLY_ROWS)+1:03d}", merchant_id=mid, merchant_name=mname,
                            original_cat=original, std_cat=stdcat, band=band, raw_capacity=raw,
                            status=status, include_flag=0, effective_units=0, exclusion_reason=reason,
                            evidence_date=date(2026, 11, 30)))
EXCLUDED_STATUS_ORDER = ["重复铺货剔除", "停售排除", "类目外排除", "价格带未映射", "商家停用排除", "资质过期排除"]
EXCLUDED_COUNT = len(EXCLUDED_INPUTS)
MAPPING_ROW_COUNT = len(SUPPLY_ROWS)
EXCLUDED_RAW_TOTAL = sum(r["raw_capacity"] for r in SUPPLY_ROWS if r["include_flag"] == 0)
assert (VALID_MAPPING_COUNT, EXCLUDED_COUNT, MAPPING_ROW_COUNT, EXCLUDED_RAW_TOTAL) == (48, 6, 54, 78000)
assert sum(r["effective_units"] for r in SUPPLY_ROWS) == TOTAL_SUPPLY

# ---------- aggregations ----------
def rate(n, d): return D(n) / D(d) if d else Decimal("0")
CAT_STATS = {}
for cat in CAT_ORDER:
    rows = [c for c in CELLS if c["cat"] == cat]
    low_rows = [c for c in rows if c["band"] in LOW_BANDS]
    high_rows = [c for c in rows if c["band"] in HIGH_BANDS]
    low_demand = sum(c["demand"] for c in low_rows)
    low_gap = sum(c["gap"] for c in low_rows)
    high_demand = sum(c["demand"] for c in high_rows)
    high_surplus = sum(c["surplus"] for c in high_rows)
    high_gap = sum(c["gap"] for c in high_rows)
    gap_total = sum(c["gap"] for c in rows)
    surplus_total = sum(c["surplus"] for c in rows)
    onboard = sum(c["onboard"] for c in rows)
    outreach = sum(c["outreach"] for c in rows)
    required = sum(c["required"] for c in rows)
    dual = 1 if low_gap > 0 and high_surplus > 0 else 0
    if dual:
        contradiction = "双向失衡"
        advice = "低价带定向补商，高价带暂停新增并做存量导流"
    elif low_gap > 0 and high_gap > 0:
        contradiction = "跨价带缺口"
        advice = "低价带与高价带同步补商，按单元优先级排期"
    elif low_gap > 0:
        contradiction = "低价缺口主导"
        advice = "优先补平价与大众价格带供给"
    elif high_surplus > 0:
        contradiction = "高价过剩主导"
        advice = "暂停高价带新增，优化存量结构"
    elif high_gap > 0:
        contradiction = "高价缺口主导"
        advice = "定向补充中高端与高端有效供给"
    else:
        contradiction = "结构均衡"
        advice = "保持监控并按季度复评"
    CAT_STATS[cat] = dict(low_demand=low_demand, low_gap=low_gap, low_gap_rate=rate(low_gap, low_demand),
                          high_demand=high_demand, high_gap=high_gap, high_surplus=high_surplus, high_surplus_rate=rate(high_surplus, high_demand),
                          gap_total=gap_total, surplus_total=surplus_total, net_gap=gap_total - surplus_total,
                          dual=dual, contradiction=contradiction, onboard=onboard, outreach=outreach,
                          required=required, advice=advice)
DUAL_CAT_COUNT = sum(v["dual"] for v in CAT_STATS.values())
assert DUAL_CAT_COUNT == 4
BAND_STATS = {}
for band in BAND_ORDER:
    rows = [c for c in CELLS if c["band"] == band]
    demand = sum(c["demand"] for c in rows)
    supply = sum(c["supply"] for c in rows)
    gap = sum(c["gap"] for c in rows)
    surplus = sum(c["surplus"] for c in rows)
    BAND_STATS[band] = dict(demand=demand, supply=supply, gap=gap, surplus=surplus, net_gap=gap - surplus,
                            gap_rate=rate(gap, demand), surplus_rate=rate(surplus, demand),
                            required=sum(c["required"] for c in rows), onboard=sum(c["onboard"] for c in rows),
                            outreach=sum(c["outreach"] for c in rows))
assert [BAND_STATS[b]["onboard"] for b in BAND_ORDER] == [20, 16, 7, 5]
assert [BAND_STATS[b]["outreach"] for b in BAND_ORDER] == [39, 32, 17, 13]
LOW_GAP_TOTAL = sum(CAT_STATS[c]["low_gap"] for c in CAT_ORDER)
LOW_DEMAND_TOTAL = sum(CAT_STATS[c]["low_demand"] for c in CAT_ORDER)
HIGH_SURPLUS_TOTAL = sum(CAT_STATS[c]["high_surplus"] for c in CAT_ORDER)
HIGH_DEMAND_TOTAL = sum(CAT_STATS[c]["high_demand"] for c in CAT_ORDER)
assert (LOW_GAP_TOTAL, LOW_DEMAND_TOTAL, HIGH_SURPLUS_TOTAL, HIGH_DEMAND_TOTAL) == (491500, 2890000, 161000, 1680000)

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, RATIO6 = "0.00", "0.000000%", "#,##0", "0.000000"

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
    def __init__(self, rows): self.rows = rows; self.flat = [v for row in rows for v in row]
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
def xl_roundup(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_CEILING))
def xcountif(rng, criteria): return sum(1 for value in flatten(rng) if value == criteria)
def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]; criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values, criterion in zip(ranges, criteria)))
def xsumif(rng, criteria, sumrng):
    values = flatten(rng); sums = flatten(sumrng)
    return sum((s for value, s in zip(values, sums) if value == criteria), 0)
def xsumifs(*args):
    sumrng = flatten(args[0]); ranges = [flatten(x) for x in args[1::2]]; criteria = args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(values[i] == criterion for values, criterion in zip(ranges, criteria))), 0)
def xvlookup(key, table, col_index, exact=False):
    for row in table.rows:
        if row and row[0] == key:
            return row[int(col_index) - 1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def excel_text(value):
    if value is None: return ""
    if isinstance(value, bool): return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)) and float(value).is_integer(): return str(int(value))
    return str(value)
def split_concat(expr):
    parts = []; depth = 0; in_string = False; start = 0; i = 0
    while i < len(expr):
        ch = expr[i]
        if ch == '"':
            if in_string and i + 1 < len(expr) and expr[i + 1] == '"':
                i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(': depth += 1
            elif ch == ')': depth -= 1
            elif ch == '&' and depth == 0:
                parts.append(expr[start:i]); start = i + 1
        i += 1
    parts.append(expr[start:])
    return parts
def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr = formula[1:].strip(); parts = split_concat(expr)
    if len(parts) > 1:
        return ''.join(excel_text(eval_excel_expr(part, wb, cache, stack, current_sheet)) for part in parts)
    return eval_excel_expr(expr, wb, cache, stack, current_sheet)
def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []
    def hold(match): literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    pattern = r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet = match.group(1); first = (match.group(2) or match.group(4)).replace('$', ''); last = match.group(3) or match.group(5)
        if last:
            return f'CELL({sheet!r},{first!r},{last.replace("$", "")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr = re.sub(pattern, ref, expr)
    expr = expr.replace('<>', '!=')
    expr = re.sub(r'(?<![<>!])=(?!=)', '==', expr)
    expr = re.sub(r'\bFALSE\b', 'False', expr); expr = re.sub(r'\bTRUE\b', 'True', expr)
    for i, literal in enumerate(literals):
        expr = expr.replace(f'__L{i}__', literal)
    def cell_value(sheet, address):
        sheet = sheet or current_sheet or wb.active.title; key = (sheet, address)
        if key in cache:
            return cache[key]
        raw = wb[sheet][address].value
        if isinstance(raw, str) and raw.startswith('='):
            if key in stack:
                raise ValueError('circular formula ' + repr(key))
            value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet); cache[key] = value; return value
        if isinstance(raw, datetime):
            return raw.timestamp() / 86400 + 25569
        if isinstance(raw, date):
            return (raw - date(1899, 12, 30)).days
        return raw
    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet, address)
    env = {'CELL': cell, 'IF': lambda condition, yes, no: yes if condition else no,
           'AND': lambda *args: all(flatten(args)), 'OR': lambda *args: any(flatten(args)),
           'ROUND': xl_round, 'ROUNDUP': xl_roundup,
           'SUM': lambda *args: sum((float(v) for v in flatten(args)), 0.0),
           'COUNTIF': xcountif, 'COUNTIFS': xcountifs, 'SUMIF': xsumif, 'SUMIFS': xsumifs,
           'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')),
           'AVERAGE': lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
           'MIN': lambda *args: min(flatten(args)), 'MAX': lambda *args: max(flatten(args)),
           'ABS': abs, 'VLOOKUP': xvlookup, 'LEN': lambda value: len(excel_text(value))}
    return eval(expr, {'__builtins__': {}}, env)
def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == 'f']
    expected_keys = {(s, coord) for (s, coord) in EXPECT}
    actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys - expected_keys)[:5], sorted(expected_keys - actual_keys)[:5])
    cache = {}; errors = []; max_error = 0.0
    for sheet, coord, formula in formulas:
        got = eval_excel_formula(formula, wb, cache, current_sheet=sheet); expected = EXPECT[(sheet, coord)]
        if isinstance(got, str) or isinstance(expected, str):
            if got != expected:
                errors.append((sheet, coord, expected, got, formula))
            continue
        diff = abs(float(got) - float(expected)); max_error = max(max_error, diff)
        if diff > 1e-7:
            errors.append((sheet, coord, expected, got, formula))
    assert not errors, errors[:10]
    return max_error

# ---------- attachments ----------
RULES = [
    ("R-01", "分析单元", "类目×价格带形成24个标准单元；不得跨单元净额抵消", "6类目×4价格带"),
    ("R-02", "有效供给映射", "仅映射状态=有效映射的流水计入；重复、停售、类目外、未映射、停用、资质过期均剔除", "以附件03状态字段为准"),
    ("R-03", "供需缺口", "缺口件数=max(需求-供给,0)；过剩件数=max(供给-需求,0)；缺口率=缺口/需求", "单元级分别计算"),
    ("R-04", "缺口分级", "缺口率≥30%为P0；≥20%为P1；≥10%为P2；>0为P3；恰为0且供给=需求为平衡；供给>需求为结构性过剩", "阈值下沿含，恰压线按更高优先级档位"),
    ("R-05", "优先级分", "缺口件数÷1000×(1+需求增长率)×类目战略权重", "仅用于缺口单元排序"),
    ("R-06", "结构矛盾", "低价带=平价+大众，高价带=中高端+高端；低价缺口>0且高价过剩>0即双向失衡；低价缺口与高价缺口同存且无高价过剩为跨价带缺口", "不得用类目总净额掩盖价格带错配"),
    ("R-07", "目标覆盖率", "P0=120%、P1=115%、P2=110%、P3=105%；平衡/过剩=100%", "覆盖目标含安全缓冲"),
    ("R-08", "需补供给", "需补供给=max(需求×目标覆盖率-有效供给,0)", "按单元独立计算"),
    ("R-09", "招商配额", "新增入驻配额=ROUNDUP(需补供给/标准商家年产能,0)；招商触达配额=ROUNDUP(新增入驻/转化率,0)", "转化率按价格带"),
    ("R-10", "闭合与精度", "单元、映射、缺口、配额、结构汇总全部闭合；百分比保留6位小数", "所有勾稽差=0"),
]

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "任务书", f"{ENTITY} · {PLAN_YEAR}年度母婴类目供给缺口分析任务书", ["项目", "内容"], [
    ["分析主体", f"{COMPANY}（平台品牌：{ENTITY}）"],
    ["分析基准日", ANALYSIS_DATE],
    ["规划年度", f"{PLAN_YEAR}年度"],
    ["分析对象", "平台母婴类目6个类目×4个价格带，共24个标准单元"],
    ["输入范围", "附件02含24条年度需求预测；附件03含54条商家供给映射流水；附件05含24条单元配额参数"],
    ["输出", f"{PLAN_YEAR}年度母婴类目供给缺口量化分析与招商配额报告.xlsx"],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"],
], [24, 112], {2: "yyyy-mm-dd"})
sheet_table(wb, "分析边界", f"{ENTITY} · 供给缺口分析边界", ["边界类型", "纳入口径", "排除/限制"], [
    ["类目边界", "纸尿裤/拉拉裤、奶粉/辅食、喂养用品、洗护护肤、玩具/早教、孕产/出行", "类目外商品不得借道计入"],
    ["价格带边界", "平价、大众、中高端、高端四个平台标准价格带", "未完成价格带映射的供给剔除"],
    ["供给边界", "在营且有效映射的标准化年度供给能力", "重复铺货、停售、主体停用、资质过期剔除"],
    ["缺口边界", "单元级正向缺口与结构性过剩分开列示", "不得用高价过剩直接抵消低价缺口"],
    ["配额边界", "只输出招商配额建议，不承诺签约结果", "不替代入驻审批、资质审核或合同签署"],
], [18, 82, 62])
sheet_table(wb, "验收口径", f"{ENTITY} · 验收与勾稽要求", ["验收项", "要求"], [
    ["计数闭合", "24个分析单元、54条映射流水、有效/剔除流水、六类等级分布必须闭合"],
    ["金额与件数勾稽", "正向缺口-结构性过剩=需求总量-有效供给总量；配额按类目与价格带两轴闭合"],
    ["边界判例", "缺口率恰为30%、20%、10%的单元必须按阈值下沿含规则入档；零缺口且供需相等必须判平衡"],
    ["结构性矛盾", "低价带缺口与高价带过剩同存的类目必须标记双向失衡"],
    ["平台能力选项数量/顺序以领取时为准", "不得在答案包内自行增删能力选项"],
], [28, 118])
wb.save(os.path.join(ATT, "附件01_年度供给缺口分析任务书.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "年度需求预测", f"{ENTITY} · 附件02 {PLAN_YEAR}年度类目×价格带需求预测明细", ["单元ID", "类目", "价格带", "预测需求件数", "需求同比增长率", "类目战略权重", "需求口径"],
            [[c["id"], c["cat"], c["band"], c["demand"], float(c["growth"]), float(c["weight"]), "平台年度成交需求预测，标准化件数"] for c in CELLS],
            [12, 18, 12, 16, 16, 14, 48], {4: INT, 5: PCT6, 6: "0.00"},
            ["需求预测为输入数据，不含缺口结论；增长率与战略权重用于优先级排序。"])
sheet_table(wb, "需求口径", f"{ENTITY} · 需求预测口径说明", ["字段", "说明"], [
    ["预测需求件数", "按平台母婴类目年度成交需求预测模型输出的标准化件数，已剔除异常大促瞬时峰值"],
    ["需求同比增长率", "2027年度相对2026年度基准的自然增长率，作为优先级分调整因子"],
    ["类目战略权重", "平台年度类目策略权重，最高1.20、最低0.95"],
    ["价格带", "平台标准价格带标签，映射规则见附件04"],
], [24, 110])
wb.save(os.path.join(ATT, "附件02_类目年度需求预测明细.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "供给映射流水", f"{ENTITY} · 附件03 商家供给类目映射流水", ["映射行ID", "商家ID", "商家名称", "原始类目", "标准类目", "价格带", "原始年供给能力", "映射状态", "计入标记", "有效供给件数", "排除原因", "证据日期"],
            [[r["row_id"], r["merchant_id"], r["merchant_name"], r["original_cat"], r["std_cat"], r["band"], r["raw_capacity"], r["status"], r["include_flag"], r["effective_units"], r["exclusion_reason"], r["evidence_date"]] for r in SUPPLY_ROWS],
            [12, 10, 20, 16, 18, 10, 16, 16, 10, 14, 44, 12], {7: INT, 9: INT, 10: INT, 12: "yyyy-mm-dd"},
            ["原始年供给能力为商家自报并经平台履约系数折算的年度件数；仅有效映射行计入有效供给。"])
sheet_table(wb, "映射状态字典", f"{ENTITY} · 供给映射状态字典", ["映射状态", "计入规则", "处置说明"], [
    ["有效映射", "计入", "标准类目与价格带均完成映射，主体在营且资质有效"],
    ["重复铺货剔除", "不计入", "同商家同单元重复铺货只保留主链路"],
    ["停售排除", "不计入", "商品或系列停售，不形成有效年度供给"],
    ["类目外排除", "不计入", "原始类目不属于平台母婴类目"],
    ["价格带未映射", "不计入", "缺少价格带标签且人工复核未完成"],
    ["商家停用排除", "不计入", "商家主体停用"],
    ["资质过期排除", "不计入", "关键类目资质过期"],
], [20, 14, 90])
wb.save(os.path.join(ATT, "附件03_商家供给类目映射流水.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "分级规则", f"{ENTITY} · 附件04 类目映射、缺口分级与配额规则", ["规则编号", "指标/规则", "计算口径", "阈值与动作"], [list(r) for r in RULES], [10, 22, 82, 56])
sheet_table(wb, "类目映射字典", f"{ENTITY} · 原始类目到标准类目映射字典", ["标准类目", "可接受原始类目", "映射说明"], [
    ["纸尿裤/拉拉裤", "纸尿裤、拉拉裤、尿裤尿裤", "全尺码婴儿尿裤类目"],
    ["奶粉/辅食", "婴配奶粉、婴幼儿辅食、奶粉辅食", "婴幼儿食品类目"],
    ["喂养用品", "奶瓶餐具、喂养器具、水杯餐具", "奶瓶、奶嘴、餐具、水杯"],
    ["洗护护肤", "婴童洗护、宝宝护肤、洗护清洁", "洗护、护肤、清洁"],
    ["玩具/早教", "益智玩具、早教玩具、婴童玩具", "玩具与早教内容"],
    ["孕产/出行", "孕产用品、母婴出行、推车座椅", "孕产、推车、安全座椅、腰凳"],
], [18, 52, 66])
sheet_table(wb, "价格带定义", f"{ENTITY} · 平台标准价格带定义", ["价格带", "运营定义", "招商含义"], [
    ["平价", "平台低价心智与高频刚需价格带", "走量型商家，重视履约稳定"],
    ["大众", "主流成交价格带", "品牌覆盖面与性价比并重"],
    ["中高端", "品质升级价格带", "重视品牌、成分与服务能力"],
    ["高端", "高客单与礼赠/专业场景价格带", "严格控制新增，优先优化存量结构"],
], [14, 64, 58])
wb.save(os.path.join(ATT, "附件04_类目价格带映射与分级规则.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
MERCHANT_TYPE = {"平价": "产业带走量型商家", "大众": "区域品牌分销型商家", "中高端": "品牌旗舰/专营型商家", "高端": "高客单品牌型商家"}
sheet_table(wb, "单元配额参数", f"{ENTITY} · 附件05 单元招商配额参数", ["单元ID", "类目", "价格带", "标准商家年产能", "招商转化率", "目标商家类型"],
            [[c["id"], c["cat"], c["band"], c["capacity"], float(c["conversion"]), MERCHANT_TYPE[c["band"]]] for c in CELLS],
            [12, 18, 12, 18, 14, 28], {4: INT, 5: PCT6},
            ["标准商家年产能是新入驻商家在该单元达产后的年度有效供给件数；招商转化率为线索到入驻的历史转化假设。"])
sheet_table(wb, "覆盖与转化规则", f"{ENTITY} · 目标覆盖率、转化率与动作规则", ["项目", "口径", "动作"], [
    ["P0目标覆盖率", "120%", "定向招商，30天内完成首批触达"],
    ["P1目标覆盖率", "115%", "定向招商，45天内完成首批触达"],
    ["P2目标覆盖率", "110%", "定向招商，60天内完成首批触达"],
    ["P3目标覆盖率", "105%", "低成本补商或现有商家扩品"],
    ["平衡/结构性过剩", "100%", "不新增配额；过剩单元优先调整存量结构"],
    ["转化率", "平价55%、大众50%、中高端45%、高端40%", "触达配额=入驻配额/转化率向上取整"],
], [22, 62, 62])
sheet_table(wb, "候选商家类型", f"{ENTITY} · 候选商家类型与配额使用约束", ["商家类型", "适用价格带", "约束"], [[MERCHANT_TYPE[b], b, "配额只代表招商资源投入上限，不替代入驻审批"] for b in BAND_ORDER], [28, 14, 82])
wb.save(os.path.join(ATT, "附件05_招商配额参数与候选产能.xlsx"))

# ---------- deliverable ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "分析总览"
ws.cell(1, 1, f"{ENTITY} · {PLAN_YEAR}年度母婴类目供给缺口量化分析与招商配额报告").font = TF
ws.merge_cells("A1:F1")
put(ws, 3, 1, "分析基准日", bold=True); put(ws, 3, 2, ANALYSIS_DATE, fmt="yyyy-mm-dd")
put(ws, 4, 1, "规划年度", bold=True); put(ws, 4, 2, PLAN_YEAR, fmt=INT)
put(ws, 5, 1, "标准单元", bold=True); put(ws, 5, 2, 24, fmt=INT)
put(ws, 6, 1, "能力说明", bold=True); put(ws, 6, 2, "平台能力选项数量/顺序以领取时为准")
for j, h in enumerate(["指标", "数值", "单位/格式", "口径", "来源", "校验"], 1):
    put(ws, 8, j, h, bold=True, fill=HDR)
overview_rows = [
    (9, "分析单元数", ("=COUNTA('类目单元测算'!$A$4:$A$27)", 24), INT, "个", "6类目×4价格带", "闭合"),
    (10, "年需求总量", ("=SUM('类目单元测算'!$F$4:$F$27)", TOTAL_DEMAND), INT, "件", "附件02年度预测", "闭合"),
    (11, "有效供给总量", ("=SUM('类目单元测算'!$G$4:$G$27)", TOTAL_SUPPLY), INT, "件", "附件03有效映射", "闭合"),
    (12, "净供需缺口", ("=B10-B11", NET_GAP), INT, "件", "需求-供给", "桥接"),
    (13, "正向缺口总量", ("=SUM('类目单元测算'!$I$4:$I$27)", POSITIVE_GAP), INT, "件", "单元级缺口不互抵", "桥接"),
    (14, "结构性过剩总量", ("=SUM('类目单元测算'!$K$4:$K$27)", TOTAL_SURPLUS), INT, "件", "单元级过剩不互抵", "桥接"),
    (15, "净缺口勾稽差", ("=B13-B14-B12", 0), INT, "件", "正向缺口-过剩-净缺口", "必须为0"),
    (16, "P0紧急缺口单元", ("=COUNTIF('类目单元测算'!$M$4:$M$27,\"P0紧急缺口\")", GRADE_COUNT["P0紧急缺口"]), INT, "个", "缺口率≥30%", "分级"),
    (17, "P1重点缺口单元", ("=COUNTIF('类目单元测算'!$M$4:$M$27,\"P1重点缺口\")", GRADE_COUNT["P1重点缺口"]), INT, "个", "20%≤缺口率<30%", "分级"),
    (18, "P2关注缺口单元", ("=COUNTIF('类目单元测算'!$M$4:$M$27,\"P2关注缺口\")", GRADE_COUNT["P2关注缺口"]), INT, "个", "10%≤缺口率<20%", "分级"),
    (19, "P3轻微缺口单元", ("=COUNTIF('类目单元测算'!$M$4:$M$27,\"P3轻微缺口\")", GRADE_COUNT["P3轻微缺口"]), INT, "个", "0<缺口率<10%", "分级"),
    (20, "平衡单元", ("=COUNTIF('类目单元测算'!$M$4:$M$27,\"平衡\")", GRADE_COUNT["平衡"]), INT, "个", "供需恰等", "分级"),
    (21, "结构性过剩单元", ("=COUNTIF('类目单元测算'!$M$4:$M$27,\"结构性过剩\")", GRADE_COUNT["结构性过剩"]), INT, "个", "供给>需求", "分级"),
    (22, "双向失衡类目数", ("=COUNTIF('类目结构矩阵'!$K$4:$K$9,1)", DUAL_CAT_COUNT), INT, "个", "低价缺口且高价过剩", "结构"),
    (23, "需补供给总量", ("=SUM('类目单元测算'!$P$4:$P$27)", REQUIRED_TOTAL), INT, "件", "按目标覆盖率计算", "配额"),
    (24, "新增入驻配额", ("=SUM('类目单元测算'!$T$4:$T$27)", ONBOARD_TOTAL), INT, "家", "达产后年度供给", "配额"),
    (25, "招商触达配额", ("=SUM('类目单元测算'!$U$4:$U$27)", OUTREACH_TOTAL), INT, "个线索", "按转化率折算", "配额"),
    (26, "正向缺口率", ("=B13/B10", float(rate(POSITIVE_GAP, TOTAL_DEMAND))), PCT6, "%", "正向缺口/需求", "比例"),
    (27, "结构性过剩率", ("=B14/B10", float(rate(TOTAL_SURPLUS, TOTAL_DEMAND))), PCT6, "%", "结构性过剩/需求", "比例"),
    (28, "净缺口率", ("=B12/B10", float(rate(NET_GAP, TOTAL_DEMAND))), PCT6, "%", "净缺口/需求", "比例"),
]
for row, label, val, fmt, unit, basis, check in overview_rows:
    put(ws, row, 1, label, bold=True); put(ws, row, 2, val, fmt=fmt); put(ws, row, 3, unit); put(ws, row, 4, basis); put(ws, row, 5, "交付物公式复算"); put(ws, row, 6, check)
put(ws, 31, 1, "管理结论", bold=True); ws.merge_cells("A31:F31")
conclusions = [
    f"全盘需求{TOTAL_DEMAND:,}件、有效供给{TOTAL_SUPPLY:,}件；净缺口{NET_GAP:,}件，但单元级正向缺口{POSITIVE_GAP:,}件与结构性过剩{TOTAL_SURPLUS:,}件并存。",
    f"双向失衡类目{DUAL_CAT_COUNT}个；低价带缺口{LOW_GAP_TOTAL:,}件，高价带过剩{HIGH_SURPLUS_TOTAL:,}件，不能用总量净额替代结构治理。",
    f"建议新增入驻配额{ONBOARD_TOTAL}家、招商触达配额{OUTREACH_TOTAL}个线索，重点投向P0/P1单元。",
]
for i, text in enumerate(conclusions, 32):
    put(ws, i, 1, text); ws.merge_cells(start_row=i, start_column=1, end_row=i, end_column=6)
autowidth(ws, [26, 18, 14, 34, 24, 14]); wrap_all(ws, 1)

# Cell calculation sheet
ws = wb.create_sheet("类目单元测算")
headers = ["单元ID", "类目", "价格带", "需求增长率", "战略权重", "年需求件数", "有效供给件数", "供需比", "缺口件数", "缺口率", "过剩件数", "过剩率", "缺口等级", "目标覆盖率", "目标供给件数", "需补供给件数", "优先级分", "标准商家年产能", "招商转化率", "新增入驻配额", "招商触达配额", "招商动作", "边界/结构标签"]
ws.cell(1, 1, f"{ENTITY} · 24个类目×价格带单元供需缺口测算").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for idx, cell in enumerate(CELLS):
    row = idx + 4; src = 17 + idx; param = 101 + idx
    cat_lit = cell["cat"]; band_lit = cell["band"]
    supply_formula = f'=SUMIFS(\'分析说明\'!$J$44:$J$97,\'分析说明\'!$E$44:$E$97,"{cat_lit}",\'分析说明\'!$F$44:$F$97,"{band_lit}",\'分析说明\'!$H$44:$H$97,"有效映射")'
    vals = [
        cell["id"], cell["cat"], cell["band"],
        (f"='分析说明'!E{src}", float(cell["growth"])),
        (f"='分析说明'!F{src}", float(cell["weight"])),
        (f"='分析说明'!D{src}", cell["demand"]),
        (supply_formula, cell["supply"]),
        (f"=G{row}/F{row}", float(cell["ratio"])),
        (f"=MAX(F{row}-G{row},0)", cell["gap"]),
        (f"=I{row}/F{row}", float(cell["gap_rate"])),
        (f"=MAX(G{row}-F{row},0)", cell["surplus"]),
        (f"=K{row}/F{row}", float(cell["surplus_rate"])),
        (f'=IF(J{row}>=0.3,"P0紧急缺口",IF(J{row}>=0.2,"P1重点缺口",IF(J{row}>=0.1,"P2关注缺口",IF(J{row}>0,"P3轻微缺口",IF(K{row}=0,"平衡","结构性过剩")))))', cell["grade"]),
        (f'=IF(M{row}="P0紧急缺口",1.2,IF(M{row}="P1重点缺口",1.15,IF(M{row}="P2关注缺口",1.1,IF(M{row}="P3轻微缺口",1.05,1))))', float(cell["coverage"])),
        (f"=ROUND(F{row}*N{row},0)", cell["target_supply"]),
        (f"=MAX(O{row}-G{row},0)", cell["required"]),
        (f"=ROUND(I{row}/1000*(1+D{row})*E{row},2)", float(cell["priority"])),
        (f"='分析说明'!B{param}", cell["capacity"]),
        (f"='分析说明'!C{param}", float(cell["conversion"])),
        (f"=IF(P{row}>0,ROUNDUP(P{row}/R{row},0),0)", cell["onboard"]),
        (f"=IF(T{row}>0,ROUNDUP(T{row}/S{row},0),0)", cell["outreach"]),
        (f'=IF(T{row}>0,"定向招商",IF(K{row}>0,"暂停新增并引导存量结构调整","保持监控"))', cell["action"]),
        (f'=IF(OR(J{row}=0.3,J{row}=0.2,J{row}=0.1),"压线判例",IF(AND(I{row}=0,K{row}=0),"零缺口平衡判例",""))', cell["boundary"]),
    ]
    fmts = {4: PCT6, 5: "0.00", 6: INT, 7: INT, 8: RATIO6, 9: INT, 10: PCT6, 11: INT, 12: PCT6, 14: PCT6, 15: INT, 16: INT, 17: "0.00", 18: INT, 19: PCT6, 20: INT, 21: INT}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 29, 1, "合计", bold=True)
for col, val, fmt in [(6, TOTAL_DEMAND, INT), (7, TOTAL_SUPPLY, INT), (9, POSITIVE_GAP, INT), (11, TOTAL_SURPLUS, INT), (15, TARGET_SUPPLY_TOTAL, INT), (16, REQUIRED_TOTAL, INT), (17, float(PRIORITY_TOTAL), "0.00"), (20, ONBOARD_TOTAL, INT), (21, OUTREACH_TOTAL, INT)]:
    L = get_column_letter(col)
    put(ws, 29, col, (f"=SUM({L}4:{L}27)", val), fmt=fmt, bold=True)
autowidth(ws, [10, 18, 10, 13, 10, 14, 14, 11, 13, 12, 13, 12, 15, 12, 14, 14, 11, 16, 12, 13, 13, 30, 18])
wrap_all(ws, 1); ws.freeze_panes = "A4"

# Category structural matrix
ws = wb.create_sheet("类目结构矩阵")
sh = ["类目", "低价带需求", "低价带缺口", "低价缺口率", "高价带需求", "高价带过剩", "高价过剩率", "正向缺口合计", "结构性过剩合计", "净供需缺口", "双向失衡标记", "结构矛盾类型", "新增入驻配额", "招商触达配额", "结构处置建议"]
ws.cell(1, 1, f"{ENTITY} · 类目结构矛盾识别").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sh))
for j, h in enumerate(sh, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
def sumifs_metric(metric_col, pairs):
    out = f"=SUMIFS('类目单元测算'!${metric_col}$4:${metric_col}$27"
    for col, val in pairs:
        out += f",'类目单元测算'!${col}$4:${col}$27,\"{val}\""
    return out + ")"
def sumifs_two_bands(metric_col, cat, bands):
    return "+".join(sumifs_metric(metric_col, [("B", cat), ("C", band)])[1:] for band in bands)
for ridx, cat in enumerate(CAT_ORDER, 4):
    st = CAT_STATS[cat]
    vals = [
        cat,
        ("=" + sumifs_two_bands("F", cat, LOW_BANDS), st["low_demand"]),
        ("=" + sumifs_two_bands("I", cat, LOW_BANDS), st["low_gap"]),
        (f"=C{ridx}/B{ridx}", float(st["low_gap_rate"])),
        ("=" + sumifs_two_bands("F", cat, HIGH_BANDS), st["high_demand"]),
        ("=" + sumifs_two_bands("K", cat, HIGH_BANDS), st["high_surplus"]),
        (f"=F{ridx}/E{ridx}", float(st["high_surplus_rate"])),
        (sumifs_metric("I", [("B", cat)]), st["gap_total"]),
        (sumifs_metric("K", [("B", cat)]), st["surplus_total"]),
        (f"=H{ridx}-I{ridx}", st["net_gap"]),
        (f"=IF(AND(C{ridx}>0,F{ridx}>0),1,0)", st["dual"]),
        (f'=IF(K{ridx}=1,"双向失衡",IF(AND(C{ridx}>0,(H{ridx}-C{ridx})>0),"跨价带缺口",IF(C{ridx}>0,"低价缺口主导",IF(F{ridx}>0,"高价过剩主导",IF((H{ridx}-C{ridx})>0,"高价缺口主导","结构均衡")))))', st["contradiction"]),
        (sumifs_metric("T", [("B", cat)]), st["onboard"]),
        (sumifs_metric("U", [("B", cat)]), st["outreach"]),
        st["advice"],
    ]
    fmts = {2: INT, 3: INT, 4: PCT6, 5: INT, 6: INT, 7: PCT6, 8: INT, 9: INT, 10: INT, 11: INT, 13: INT, 14: INT}
    for j, v in enumerate(vals, 1):
        put(ws, ridx, j, v, fmt=fmts.get(j))
put(ws, 11, 1, "合计", bold=True)
for col, val in [(2, LOW_DEMAND_TOTAL), (3, LOW_GAP_TOTAL), (5, HIGH_DEMAND_TOTAL), (6, HIGH_SURPLUS_TOTAL), (8, POSITIVE_GAP), (9, TOTAL_SURPLUS), (10, NET_GAP), (11, DUAL_CAT_COUNT), (13, ONBOARD_TOTAL), (14, OUTREACH_TOTAL)]:
    L = get_column_letter(col)
    put(ws, 11, col, (f"=SUM({L}4:{L}9)", val), fmt=INT, bold=True)
put(ws, 11, 4, ("=C11/B11", float(rate(LOW_GAP_TOTAL, LOW_DEMAND_TOTAL))), fmt=PCT6, bold=True)
put(ws, 11, 7, ("=F11/E11", float(rate(HIGH_SURPLUS_TOTAL, HIGH_DEMAND_TOTAL))), fmt=PCT6, bold=True)
put(ws, 13, 1, "价格带结构汇总", bold=True); ws.merge_cells("A13:L13")
bh = ["价格带", "需求件数", "有效供给件数", "正向缺口", "结构性过剩", "净供需缺口", "缺口率", "过剩率", "需补供给", "新增入驻配额", "招商触达配额", "结构含义"]
for j, h in enumerate(bh, 1):
    put(ws, 14, j, h, bold=True, fill=HDR)
BAND_ADVICE = {"平价": "全盘最大缺口来源，优先补商", "大众": "次优先缺口来源，结合扩品补商", "中高端": "总量略过剩但孕产/奶粉局部缺口", "高端": "总体显著过剩，仅孕产局部补商"}
for ridx, band in enumerate(BAND_ORDER, 15):
    st = BAND_STATS[band]
    vals = [
        band,
        (sumifs_metric("F", [("C", band)]), st["demand"]),
        (sumifs_metric("G", [("C", band)]), st["supply"]),
        (sumifs_metric("I", [("C", band)]), st["gap"]),
        (sumifs_metric("K", [("C", band)]), st["surplus"]),
        (f"=D{ridx}-E{ridx}", st["net_gap"]),
        (f"=D{ridx}/B{ridx}", float(st["gap_rate"])),
        (f"=E{ridx}/B{ridx}", float(st["surplus_rate"])),
        (sumifs_metric("P", [("C", band)]), st["required"]),
        (sumifs_metric("T", [("C", band)]), st["onboard"]),
        (sumifs_metric("U", [("C", band)]), st["outreach"]),
        BAND_ADVICE[band],
    ]
    fmts = {2: INT, 3: INT, 4: INT, 5: INT, 6: INT, 7: PCT6, 8: PCT6, 9: INT, 10: INT, 11: INT}
    for j, v in enumerate(vals, 1):
        put(ws, ridx, j, v, fmt=fmts.get(j))
put(ws, 19, 1, "合计", bold=True)
for col, val in [(2, TOTAL_DEMAND), (3, TOTAL_SUPPLY), (4, POSITIVE_GAP), (5, TOTAL_SURPLUS), (6, NET_GAP), (9, REQUIRED_TOTAL), (10, ONBOARD_TOTAL), (11, OUTREACH_TOTAL)]:
    L = get_column_letter(col)
    put(ws, 19, col, (f"=SUM({L}15:{L}18)", val), fmt=INT, bold=True)
put(ws, 19, 7, ("=D19/B19", float(rate(POSITIVE_GAP, TOTAL_DEMAND))), fmt=PCT6, bold=True)
put(ws, 19, 8, ("=E19/B19", float(rate(TOTAL_SURPLUS, TOTAL_DEMAND))), fmt=PCT6, bold=True)
autowidth(ws, [18, 15, 15, 13, 15, 15, 13, 15, 15, 14, 13, 16, 14, 14, 58])
wrap_all(ws, 1)

# Priority and quota sheet
ws = wb.create_sheet("优先级与配额")
qh = ["优先级排名", "单元ID", "类目", "价格带", "缺口等级", "缺口件数", "缺口率", "优先级分", "需补供给件数", "新增入驻配额", "招商触达配额", "目标覆盖率", "配额建议", "边界标记"]
ws.cell(1, 1, f"{ENTITY} · 缺口优先级排序与招商配额建议").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(qh))
for j, h in enumerate(qh, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for rank, cell in enumerate(SHORTAGE_CELLS, 1):
    row = rank + 3; src = 4 + CELLS.index(cell)
    advice = f"建议新增入驻{cell['onboard']}家、触达{cell['outreach']}个线索；优先补充{cell['cat']}{cell['band']}供给"
    vals = [rank,
            (f"='类目单元测算'!A{src}", cell["id"]), (f"='类目单元测算'!B{src}", cell["cat"]), (f"='类目单元测算'!C{src}", cell["band"]),
            (f"='类目单元测算'!M{src}", cell["grade"]), (f"='类目单元测算'!I{src}", cell["gap"]), (f"='类目单元测算'!J{src}", float(cell["gap_rate"])),
            (f"='类目单元测算'!Q{src}", float(cell["priority"])), (f"='类目单元测算'!P{src}", cell["required"]),
            (f"='类目单元测算'!T{src}", cell["onboard"]), (f"='类目单元测算'!U{src}", cell["outreach"]),
            (f"='类目单元测算'!N{src}", float(cell["coverage"])), advice,
            (f"='类目单元测算'!W{src}", cell["boundary"])]
    fmts = {1: INT, 6: INT, 7: PCT6, 8: "0.00", 9: INT, 10: INT, 11: INT, 12: PCT6}
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 20, 1, "缺口单元合计", bold=True)
put(ws, 20, 6, ("=SUM(F4:F18)", POSITIVE_GAP), fmt=INT, bold=True)
put(ws, 20, 8, ("=SUM(H4:H18)", float(PRIORITY_TOTAL)), fmt="0.00", bold=True)
put(ws, 20, 9, ("=SUM(I4:I18)", REQUIRED_TOTAL), fmt=INT, bold=True)
put(ws, 20, 10, ("=SUM(J4:J18)", ONBOARD_TOTAL), fmt=INT, bold=True)
put(ws, 20, 11, ("=SUM(K4:K18)", OUTREACH_TOTAL), fmt=INT, bold=True)
put(ws, 23, 1, "非招商单元监控清单", bold=True); ws.merge_cells("A23:H23")
mh = ["单元ID", "类目", "价格带", "缺口等级", "过剩件数", "过剩率", "招商动作", "说明"]
for j, h in enumerate(mh, 1):
    put(ws, 24, j, h, bold=True, fill=HDR)
for idx, cell in enumerate(NO_GAP_CELLS, 25):
    src = 4 + CELLS.index(cell)
    note = "供需恰等，按季度复评" if cell["grade"] == "平衡" else "供给高于需求，暂停新增并调整存量结构"
    vals = [(f"='类目单元测算'!A{src}", cell["id"]), (f"='类目单元测算'!B{src}", cell["cat"]), (f"='类目单元测算'!C{src}", cell["band"]),
            (f"='类目单元测算'!M{src}", cell["grade"]), (f"='类目单元测算'!K{src}", cell["surplus"]), (f"='类目单元测算'!L{src}", float(cell["surplus_rate"])),
            (f"='类目单元测算'!V{src}", cell["action"]), note]
    for j, v in enumerate(vals, 1):
        put(ws, idx, j, v, fmt=INT if j == 5 else PCT6 if j == 6 else None)
autowidth(ws, [11, 10, 18, 10, 15, 13, 12, 11, 14, 14, 14, 12, 62, 18])
wrap_all(ws, 1); ws.freeze_panes = "A4"

# Boundary and structural case validation sheet
ws = wb.create_sheet("边界判例核验")
bh = ["判例类型", "单元ID", "类目", "价格带", "缺口率", "分级结果", "预期等级", "核验结果", "说明"]
ws.cell(1, 1, f"{ENTITY} · 分级边界与结构性矛盾判例核验").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(bh))
for j, h in enumerate(bh, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
boundary_cases = []
for threshold, label in [(Decimal("0.300000"), "30%压线"), (Decimal("0.200000"), "20%压线"), (Decimal("0.100000"), "10%压线")]:
    boundary_cases.extend((label, c) for c in CELLS if c["gap_rate"] == threshold)
boundary_cases.extend(("零缺口平衡", c) for c in CELLS if c["grade"] == "平衡")
assert len(boundary_cases) == 11
for row, (label, cell) in enumerate(boundary_cases, 4):
    src = 4 + CELLS.index(cell)
    vals = [label, (f"='类目单元测算'!A{src}", cell["id"]), (f"='类目单元测算'!B{src}", cell["cat"]), (f"='类目单元测算'!C{src}", cell["band"]),
            (f"='类目单元测算'!J{src}", float(cell["gap_rate"])), (f"='类目单元测算'!M{src}", cell["grade"]), cell["grade"],
            (f"=IF(F{row}=G{row},\"通过\",\"失败\")", "通过"),
            "阈值下沿含；零缺口判例要求供需恰等"]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=PCT6 if j == 5 else None)
put(ws, 17, 1, "结构性矛盾双向失衡判例", bold=True); ws.merge_cells("A17:G17")
sh2 = ["类目", "低价带缺口", "高价带过剩", "结构类型", "预期类型", "核验结果", "说明"]
for j, h in enumerate(sh2, 1):
    put(ws, 18, j, h, bold=True, fill=HDR)
dual_cats = [cat for cat in CAT_ORDER if CAT_STATS[cat]["dual"] == 1]
assert dual_cats == ["纸尿裤/拉拉裤", "奶粉/辅食", "洗护护肤", "玩具/早教"]
for row, cat in enumerate(dual_cats, 19):
    src = 4 + CAT_ORDER.index(cat)
    vals = [cat, (f"='类目结构矩阵'!C{src}", CAT_STATS[cat]["low_gap"]), (f"='类目结构矩阵'!F{src}", CAT_STATS[cat]["high_surplus"]),
            (f"='类目结构矩阵'!L{src}", "双向失衡"), "双向失衡", (f"=IF(D{row}=E{row},\"通过\",\"失败\")", "通过"), "低价缺口与高价过剩同存，禁止互相抵消"]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=INT if j in (2, 3) else None)
put(ws, 25, 1, "判例闭合", bold=True)
put(ws, 25, 2, ("=COUNTIF($A$4:$A$14,\"30%压线\")+COUNTIF($A$4:$A$14,\"20%压线\")+COUNTIF($A$4:$A$14,\"10%压线\")+COUNTIF($A$4:$A$14,\"零缺口平衡\")", 11), fmt=INT)
put(ws, 25, 3, ("=COUNTIF($H$4:$H$14,\"通过\")+COUNTIF($F$19:$F$22,\"通过\")", 15), fmt=INT)
put(ws, 25, 4, ("=IF(AND(B25=11,C25=15),\"通过\",\"失败\")", "通过"))
autowidth(ws, [18, 10, 18, 10, 13, 15, 15, 12, 58])
wrap_all(ws, 1)

# Reconciliation sheet
ws = wb.create_sheet("勾稽校验")
ws.cell(1, 1, f"{ENTITY} · 计数、供需、结构与配额勾稽校验").font = TF
ws.merge_cells("A1:F1")
for j, h in enumerate(["校验项", "左侧值", "右侧值", "差异", "结果", "口径说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
status_count_formula = "=COUNTIF('分析说明'!$H$44:$H$97,\"有效映射\")" + "".join(f"+COUNTIF('分析说明'!$H$44:$H$97,\"{s}\")" for s in EXCLUDED_STATUS_ORDER)
grade_count_sum = "+".join(f"COUNTIF('类目单元测算'!$M$4:$M$27,\"{g}\")" for g in GRADE_ORDER)
shortage_count_sum = "+".join(f"COUNTIF('类目单元测算'!$M$4:$M$27,\"{g}\")" for g in GRADE_ORDER[:4])
checks = [
    ("分析单元数", "=COUNTA('类目单元测算'!$A$4:$A$27)", 24, "=24", 24, "24个标准单元"),
    ("需求输入闭合", "=SUM('类目单元测算'!$F$4:$F$27)", TOTAL_DEMAND, "=SUM('分析说明'!$D$17:$D$40)", TOTAL_DEMAND, "测算表=需求快照"),
    ("有效供给闭合", "=SUM('类目单元测算'!$G$4:$G$27)", TOTAL_SUPPLY, "=SUMIF('分析说明'!$H$44:$H$97,\"有效映射\",'分析说明'!$J$44:$J$97)", TOTAL_SUPPLY, "仅有效映射计入"),
    ("映射流水闭合", "=COUNTA('分析说明'!$A$44:$A$97)", MAPPING_ROW_COUNT, status_count_formula, MAPPING_ROW_COUNT, "有效48+剔除6=54"),
    ("净供需勾稽", "=SUM('类目单元测算'!$I$4:$I$27)-SUM('类目单元测算'!$K$4:$K$27)", NET_GAP, "=SUM('类目单元测算'!$F$4:$F$27)-SUM('类目单元测算'!$G$4:$G$27)", NET_GAP, "正向缺口-过剩=需求-供给"),
    ("分级计数闭合", "=" + grade_count_sum, 24, "=COUNTA('类目单元测算'!$A$4:$A$27)", 24, "六类等级互斥"),
    ("招商单元闭合", "=" + shortage_count_sum, 15, "=COUNTIF('类目单元测算'!$V$4:$V$27,\"定向招商\")", 15, "P0~P3缺口单元均定向招商"),
    ("非招商单元闭合", "=COUNTIF('类目单元测算'!$M$4:$M$27,\"平衡\")+COUNTIF('类目单元测算'!$M$4:$M$27,\"结构性过剩\")", 9, "=COUNTIF('类目单元测算'!$V$4:$V$27,\"暂停新增并引导存量结构调整\")+COUNTIF('类目单元测算'!$V$4:$V$27,\"保持监控\")", 9, "平衡与过剩不配置新增招商"),
    ("类目入驻配额闭合", "=SUM('类目结构矩阵'!$M$4:$M$9)", ONBOARD_TOTAL, "=SUM('类目单元测算'!$T$4:$T$27)", ONBOARD_TOTAL, "类目轴=单元明细"),
    ("价格带入驻配额闭合", "=SUM('类目结构矩阵'!$J$15:$J$18)", ONBOARD_TOTAL, "=SUM('类目单元测算'!$T$4:$T$27)", ONBOARD_TOTAL, "价格带轴=单元明细"),
    ("类目触达配额闭合", "=SUM('类目结构矩阵'!$N$4:$N$9)", OUTREACH_TOTAL, "=SUM('类目单元测算'!$U$4:$U$27)", OUTREACH_TOTAL, "触达配额按类目闭合"),
    ("价格带触达配额闭合", "=SUM('类目结构矩阵'!$K$15:$K$18)", OUTREACH_TOTAL, "=SUM('类目单元测算'!$U$4:$U$27)", OUTREACH_TOTAL, "触达配额按价格带闭合"),
    ("低价缺口结构闭合", "=SUM('类目结构矩阵'!$C$4:$C$9)", LOW_GAP_TOTAL, "='类目结构矩阵'!$D$15+'类目结构矩阵'!$D$16", LOW_GAP_TOTAL, "平价+大众"),
    ("高价过剩结构闭合", "=SUM('类目结构矩阵'!$F$4:$F$9)", HIGH_SURPLUS_TOTAL, "='类目结构矩阵'!$E$17+'类目结构矩阵'!$E$18", HIGH_SURPLUS_TOTAL, "中高端+高端"),
    ("判例核验闭合", "=COUNTIF('边界判例核验'!$H$4:$H$14,\"通过\")+COUNTIF('边界判例核验'!$F$19:$F$22,\"通过\")", 15, "=15", 15, "11条分级边界+4条双向失衡"),
]
for row, (name, lf, lv, rf, rv, note) in enumerate(checks, 4):
    put(ws, row, 1, name)
    put(ws, row, 2, (lf, lv), fmt=INT)
    put(ws, row, 3, (rf, rv), fmt=INT)
    put(ws, row, 4, (f"=ROUND(B{row}-C{row},6)", 0), fmt=INT)
    put(ws, row, 5, (f'=IF(ABS(D{row})<0.000001,"通过","失败")', "通过"))
    put(ws, row, 6, note)
autowidth(ws, [26, 20, 20, 12, 12, 58])
wrap_all(ws, 1)

# Audit notes and source snapshots. Positions are contractual for formulas above.
ws = wb.create_sheet("分析说明")
ws.cell(1, 1, f"{ENTITY} · 分析说明、规则与源数据快照").font = TF
ws.merge_cells("A1:K1")
for j, h in enumerate(["规则", "说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
notes = [
    ("分析单元", "6类目×4价格带=24个标准单元；所有缺口、过剩和配额均按单元计算"),
    ("映射口径", "仅有效映射流水计入有效供给；重复、停售、类目外、未映射、停用、资质过期均剔除"),
    ("缺口分级", "P0≥30%、P1≥20%、P2≥10%、P3>0；下沿含；供需相等为平衡；供给>需求为结构性过剩"),
    ("优先级", "缺口件数÷1000×(1+需求增长率)×类目战略权重，保留2位"),
    ("结构矛盾", "低价带=平价+大众；高价带=中高端+高端；低价缺口>0且高价过剩>0为双向失衡；低价缺口与高价缺口同存且无高价过剩为跨价带缺口"),
    ("目标覆盖率", "P0=120%、P1=115%、P2=110%、P3=105%；平衡/过剩=100%"),
    ("招商配额", "新增入驻=ROUNDUP(需补供给/标准商家年产能,0)；触达=ROUNDUP(新增入驻/转化率,0)"),
    ("舍入", "金额无本题不涉及；件数取整，百分比保留6位，优先级保留2位"),
    ("平台能力选项数量/顺序以领取时为准", "按form_extra.json索引核对"),
]
for row, (a, b) in enumerate(notes, 4):
    put(ws, row, 1, a); put(ws, row, 2, b)
ws.cell(15, 1, "需求输入快照（附件02只读镜像）").font = TF; ws.merge_cells("A15:F15")
for j, h in enumerate(["单元ID", "类目", "价格带", "预测需求件数", "需求增长率", "战略权重"], 1):
    put(ws, 16, j, h, bold=True, fill=HDR)
for row, cell in enumerate(CELLS, 17):
    vals = [cell["id"], cell["cat"], cell["band"], cell["demand"], float(cell["growth"]), float(cell["weight"])]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=INT if j == 4 else PCT6 if j == 5 else "0.00" if j == 6 else None)
ws.cell(42, 1, "供给映射快照（附件03只读镜像）").font = TF; ws.merge_cells("A42:K42")
for j, h in enumerate(["映射行ID", "商家ID", "商家名称", "原始类目", "标准类目", "价格带", "原始年供给能力", "映射状态", "计入标记", "有效供给件数", "排除原因"], 1):
    put(ws, 43, j, h, bold=True, fill=HDR)
for row, r in enumerate(SUPPLY_ROWS, 44):
    vals = [r["row_id"], r["merchant_id"], r["merchant_name"], r["original_cat"], r["std_cat"], r["band"], r["raw_capacity"], r["status"], r["include_flag"], r["effective_units"], r["exclusion_reason"]]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=INT if j in (7, 9, 10) else None)
ws.cell(99, 1, "招商配额参数快照（附件05只读镜像）").font = TF; ws.merge_cells("A99:E99")
for j, h in enumerate(["单元ID", "标准商家年产能", "招商转化率", "目标商家类型", "约束"], 1):
    put(ws, 100, j, h, bold=True, fill=HDR)
for row, cell in enumerate(CELLS, 101):
    vals = [cell["id"], cell["capacity"], float(cell["conversion"]), MERCHANT_TYPE[cell["band"]], "配额不替代入驻审批"]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=INT if j == 2 else PCT6 if j == 3 else None)
autowidth(ws, [14, 18, 12, 16, 14, 12, 16, 18, 10, 15, 52])
wrap_all(ws, 1)

# Save and independent readback validation.
DELIVERABLE_NAME = f"{PLAN_YEAR}年度母婴类目供给缺口量化分析与招商配额报告.xlsx"
path = os.path.join(DEL, DELIVERABLE_NAME)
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
    ok = ((got == exp) or (exp == "" and got is None)) if isinstance(exp, str) else (got is not None and abs(float(got) - float(exp)) < 1e-8)
    if not ok:
        errors.append((s, coord, exp, got))
assert not errors, errors[:10]
detail = wv["类目单元测算"]
for idx, cell in enumerate(CELLS, 4):
    assert detail.cell(idx, 13).value == cell["grade"], (idx, detail.cell(idx, 13).value, cell["grade"])
    assert detail.cell(idx, 20).value == cell["onboard"], (idx, detail.cell(idx, 20).value, cell["onboard"])
    assert detail.cell(idx, 21).value == cell["outreach"], (idx, detail.cell(idx, 21).value, cell["outreach"])
assert all(wv["勾稽校验"].cell(r, 5).value == "通过" for r in range(4, 4 + len(checks)))
ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"; cached = 0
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
grade_ids = {g: [c["id"] for c in CELLS if c["grade"] == g] for g in GRADE_ORDER}
grade_id_text = {g: "、".join(grade_ids[g]) for g in GRADE_ORDER}
boundary30 = [c["id"] for c in CELLS if c["gap_rate"] == Decimal("0.300000")]
boundary20 = [c["id"] for c in CELLS if c["gap_rate"] == Decimal("0.200000")]
boundary10 = [c["id"] for c in CELLS if c["gap_rate"] == Decimal("0.100000")]
zero_balance = [c["id"] for c in CELLS if c["grade"] == "平衡"]
assert (len(boundary30), len(boundary20), len(boundary10), len(zero_balance)) == (2, 5, 2, 2)
CLOSURE_DIFFS = {
    "unit_count": len(CELLS) - 24,
    "net_gap_bridge": POSITIVE_GAP - TOTAL_SURPLUS - NET_GAP,
    "grade_count": sum(GRADE_COUNT.values()) - len(CELLS),
    "mapping_rows": VALID_MAPPING_COUNT + EXCLUDED_COUNT - MAPPING_ROW_COUNT,
    "mapping_valid_supply": sum(r["effective_units"] for r in SUPPLY_ROWS if r["status"] == "有效映射") - TOTAL_SUPPLY,
    "category_onboard_quota": sum(CAT_STATS[c]["onboard"] for c in CAT_ORDER) - ONBOARD_TOTAL,
    "band_onboard_quota": sum(BAND_STATS[b]["onboard"] for b in BAND_ORDER) - ONBOARD_TOTAL,
    "category_outreach_quota": sum(CAT_STATS[c]["outreach"] for c in CAT_ORDER) - OUTREACH_TOTAL,
    "band_outreach_quota": sum(BAND_STATS[b]["outreach"] for b in BAND_ORDER) - OUTREACH_TOTAL,
    "low_high_structure": LOW_GAP_TOTAL + HIGH_SURPLUS_TOTAL - (BAND_STATS["平价"]["gap"] + BAND_STATS["大众"]["gap"] + BAND_STATS["中高端"]["surplus"] + BAND_STATS["高端"]["surplus"]),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()), CLOSURE_DIFFS
TODAY = date.today().isoformat()
fmt_int = lambda x: f"{x:,}"

top5_lines = "\n".join(
    f"{i}. {c['id']} {c['cat']}·{c['band']}：缺口{fmt_int(c['gap'])}件、缺口率{pct6(c['gap_rate'])}、优先级分{float(c['priority']):.2f}、新增入驻{c['onboard']}家/触达{c['outreach']}个线索。"
    for i, c in enumerate(SHORTAGE_CELLS[:5], 1)
)
cat_lines = "\n".join(
    f"- {cat}：低价带缺口{fmt_int(CAT_STATS[cat]['low_gap'])}件（{pct6(CAT_STATS[cat]['low_gap_rate'])}），高价带过剩{fmt_int(CAT_STATS[cat]['high_surplus'])}件（{pct6(CAT_STATS[cat]['high_surplus_rate'])}），类型={CAT_STATS[cat]['contradiction']}，新增入驻{CAT_STATS[cat]['onboard']}家/触达{CAT_STATS[cat]['outreach']}个线索。"
    for cat in CAT_ORDER
)
band_lines = "\n".join(
    f"- {band}：需求{fmt_int(BAND_STATS[band]['demand'])}件、正向缺口{fmt_int(BAND_STATS[band]['gap'])}件、结构性过剩{fmt_int(BAND_STATS[band]['surplus'])}件、需补供给{fmt_int(BAND_STATS[band]['required'])}件、新增入驻{BAND_STATS[band]['onboard']}家/触达{BAND_STATS[band]['outreach']}个线索。"
    for band in BAND_ORDER
)

skill_desc = "平台招商工作流是「平台生态」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖招商需求分析、商家筛选、准入审批、签约管理与供给质量治理的全周期运营。"
roles = "招商运营专员、平台运营经理、生态运营、商家管理专员、品类运营"
ability_options = "供需缺口量化分析 ||| 类目供给聚合与映射 ||| 缺口分级与优先级排序 ||| 结构性矛盾识别 ||| 招商配额建议输出 [5/5]"

prompt = f"""你是{ENTITY}平台招商运营专员。以{ANALYSIS_DATE.isoformat()}为分析基准日，需完成{PLAN_YEAR}年度平台母婴类目供给缺口量化分析，输出《{DELIVERABLE_NAME}》，供年度招商配额、类目供给治理和商家拓展排期使用。

现提供：附件01年度供给缺口分析任务书；附件02类目年度需求预测明细（6类目×4价格带）；附件03商家供给类目映射流水（含有效映射与剔除流水）；附件04类目价格带映射与分级规则；附件05招商配额参数与候选产能。

请完成：①按类目×价格带建立24个标准分析单元，完成原始类目到标准类目、价格带的供给聚合与映射；②只计入有效映射供给，剔除重复铺货、停售、类目外、价格带未映射、商家停用和资质过期流水；③逐单元计算供需比、缺口件数、缺口率、过剩件数与过剩率，按P0/P1/P2/P3/平衡/结构性过剩分级，正确处理缺口率恰为30%、20%、10%的压线判例和供需恰等的零缺口判例；④按“缺口件数÷1000×(1+需求增长率)×类目战略权重”计算优先级分并排序；⑤识别低价带（平价+大众）缺口与高价带（中高端+高端）过剩并存的结构性矛盾，标记双向失衡类目，不得用高价过剩抵消低价缺口；⑥按目标覆盖率、标准商家年产能和招商转化率输出新增入驻配额与招商触达配额，并完成单元、映射、结构、配额的全量勾稽。

注意：本题只做年度供给缺口分析与招商配额建议，不做商家入驻审批、签约材料核验或单商家筛选评分。所有数字须可由附件01~05独立复算；缺口与过剩必须单元级分别列示，百分比保留6位小数，计数与勾稽差必须为0。"""

golden = f"""《{DELIVERABLE_NAME[:-5]}》目标结论
（{ENTITY} · 分析基准日{ANALYSIS_DATE.isoformat()} · 规划年度{PLAN_YEAR}）

一、总体供需结论
24个类目×价格带标准单元完成测算。{PLAN_YEAR}年度预测需求{fmt_int(TOTAL_DEMAND)}件，有效供给{fmt_int(TOTAL_SUPPLY)}件，净供需缺口{fmt_int(NET_GAP)}件、净缺口率{pct6(rate(NET_GAP, TOTAL_DEMAND))}。单元级正向缺口{fmt_int(POSITIVE_GAP)}件、正向缺口率{pct6(rate(POSITIVE_GAP, TOTAL_DEMAND))}；结构性过剩{fmt_int(TOTAL_SURPLUS)}件、过剩率{pct6(rate(TOTAL_SURPLUS, TOTAL_DEMAND))}。正向缺口-结构性过剩-净供需缺口=0。

二、缺口分级与边界判例
分级分布为P0紧急缺口{GRADE_COUNT['P0紧急缺口']}个、P1重点缺口{GRADE_COUNT['P1重点缺口']}个、P2关注缺口{GRADE_COUNT['P2关注缺口']}个、P3轻微缺口{GRADE_COUNT['P3轻微缺口']}个、平衡{GRADE_COUNT['平衡']}个、结构性过剩{GRADE_COUNT['结构性过剩']}个，合计24个。P0={grade_id_text['P0紧急缺口']}；P1={grade_id_text['P1重点缺口']}；P2={grade_id_text['P2关注缺口']}；P3={grade_id_text['P3轻微缺口']}；平衡={grade_id_text['平衡']}；结构性过剩={grade_id_text['结构性过剩']}。30%压线单元为{'、'.join(boundary30)}，20%压线单元为{'、'.join(boundary20)}，10%压线单元为{'、'.join(boundary10)}，均按阈值下沿含规则进入更高优先级档；{'、'.join(zero_balance)}供需恰等，判为平衡。

三、优先级排序
优先级前五如下：
{top5_lines}
15个正向缺口单元均进入招商优先级清单；9个平衡或结构性过剩单元不配置新增招商额度，其中结构性过剩单元转入存量结构调整。

四、结构性矛盾识别
低价带（平价+大众）需求{fmt_int(LOW_DEMAND_TOTAL)}件、正向缺口{fmt_int(LOW_GAP_TOTAL)}件、缺口率{pct6(rate(LOW_GAP_TOTAL, LOW_DEMAND_TOTAL))}；高价带（中高端+高端）需求{fmt_int(HIGH_DEMAND_TOTAL)}件、结构性过剩{fmt_int(HIGH_SURPLUS_TOTAL)}件、过剩率{pct6(rate(HIGH_SURPLUS_TOTAL, HIGH_DEMAND_TOTAL))}。双向失衡类目共{DUAL_CAT_COUNT}个：{'、'.join(dual_cats)}。逐类目结果如下：
{cat_lines}
价格带结构如下：
{band_lines}

五、招商配额建议
按目标覆盖率（P0=120%、P1=115%、P2=110%、P3=105%）测算，需补供给合计{fmt_int(REQUIRED_TOTAL)}件；建议新增入驻{ONBOARD_TOTAL}家、招商触达{OUTREACH_TOTAL}个线索。分档配额为：P0新增11家/触达21个，P1新增21家/触达44个，P2新增12家/触达27个，P3新增4家/触达9个。类目配额：纸尿裤/拉拉裤10家、奶粉/辅食4家、喂养用品9家、洗护护肤7家、玩具/早教3家、孕产/出行15家；价格带配额：平价20家、大众16家、中高端7家、高端5家。配额只代表招商资源投入上限，不替代入驻审批与签约核验。

六、交付与勾稽要求
交付物须保留24个单元的需求、供给、供需比、缺口/过剩、等级、优先级、目标覆盖率、需补供给、入驻与触达配额；结构矩阵须同时呈现类目轴与价格带轴；边界判例表须核验9条压线/零缺口判例与4条双向失衡判例。映射流水闭合为48条有效+6条剔除=54条；分类、计数、净供需、低价/高价结构和两轴配额勾稽差均为0。"""

steps = [
    "锁定分析口径：以2026-12-01为基准日、2027年度为规划年度，按6类目×4价格带建立24个标准单元，确认有效映射、剔除状态、分级阈值与目标覆盖率。",
    "聚合供给映射：读取54条商家供给流水，仅计入有效映射48条，按标准类目与价格带聚合有效供给，保留6条剔除流水的排除原因。",
    "量化供需缺口：逐单元计算供需比、缺口件数、缺口率、过剩件数和过剩率，按阈值下沿含规则判定P0/P1/P2/P3、平衡与结构性过剩。",
    "排序招商优先级：用缺口件数、需求增长率和类目战略权重计算优先级分，输出15个正向缺口单元的排序清单，并核验30%/20%/10%压线与零缺口平衡判例。",
    "识别结构矛盾：按低价带和高价带分别聚合需求、缺口与过剩，标记双向失衡、低价缺口主导、高价过剩主导和结构均衡，禁止跨价格带净额抵消。",
    "输出配额并勾稽：按目标覆盖率计算需补供给，用标准商家年产能和转化率折算新增入驻与触达配额，复核单元、映射、结构、配额与判例全部闭合。",
]

rubrics = [
    ["类目供给聚合与映射完整准确", "24个类目×价格带单元均须建立；54条映射流水中48条有效计入、6条剔除；有效供给总量4,181,500件且与单元汇总闭合", "供给映射是缺口分析的前置条件，重复、停售、类目外、未映射、停用、资质过期流水会虚增供给", "附件03供给映射流水、附件04映射规则、交付物类目单元测算/分析说明/勾稽校验", "有效映射48条、剔除6条、合计54条；有效供给4,181,500件，容差±0", "允许调整列顺序，但必须保留映射行级状态、标准类目、价格带和有效供给字段", "直接把原始供给能力全部计入、不剔除无效流水或只按商家总数估算——映射失败"],
    ["供需缺口量化计算正确", "24单元均计算供需比、缺口件数、缺口率、过剩件数、过剩率；需求4,570,000件、净缺口388,500件、正向缺口549,500件、结构性过剩161,000件", "缺口和过剩必须单元级分列，净额只能说明总体，不足以指导招商", "附件02需求预测、交付物类目单元测算/分析总览/勾稽校验", "正向缺口率12.024070%、过剩率3.522976%、净缺口率8.501094%；勾稽差0，容差±0", "允许增加GMV或SKU宽度辅助指标，但不得替代年度件数缺口口径", "用总需求-总供给后直接当缺口、漏算结构性过剩或跨单元互抵——量化错误"],
    ["缺口分级规则与压线判例正确", "P0/P1/P2/P3/平衡/结构性过剩为2/5/4/4/2/7个，合计24；30%、20%、10%压线均按阈值下沿含进入更高优先级档", "分级阈值决定招商资源优先级，边界处理错误会导致配额错配", "附件04分级规则、交付物类目单元测算/边界判例核验", "30%压线U-01/U-09；20%压线U-02/U-10/U-14/U-21/U-23；10%压线U-05/U-18；平衡U-11/U-12，容差±0", "允许增加颜色或文字标签，但等级名称、阈值和互斥合计不得改变", "把20%压线降入P2、把10%压线降入P3、忽略供需恰等单元或等级合计不为24——分级失败"],
    ["优先级排序计算正确", "15个正向缺口单元按缺口件数÷1000×(1+增长率)×战略权重排序；首位U-01纸尿裤/拉拉裤平价，优先级分193.54", "优先级分同时反映缺口规模、增长和战略权重，不能只按缺口率或类目直觉排序", "附件02增长率与权重、附件04 R-05、交付物优先级与配额", "前五为U-01、U-02、U-09、U-14、U-10；优先级分193.54/96.77/58.32/48.95/47.52，容差±0.01", "允许并列展示缺口率排名，但必须保留规定公式形成的主排序", "只按类目排序、不计算优先级分、遗漏增长率或战略权重——排序失败"],
    ["结构性矛盾识别正确", "低价带缺口491,500件、缺口率17.006920%；高价带过剩161,000件、过剩率9.583333%；双向失衡类目4个", "高端过剩与平价不足并存是招商结构治理核心，不能用类目或全盘净额掩盖", "交付物类目结构矩阵/边界判例核验、附件04 R-06", "双向失衡类目为纸尿裤/拉拉裤、奶粉/辅食、洗护护肤、玩具/早教，容差±0", "允许增加中价带细分，但低价带=平价+大众、高价带=中高端+高端的口径不得改变", "只写‘供需不平衡’、把高价过剩抵消低价缺口或漏判双向失衡——结构识别失败"],
    ["招商配额测算正确", "需补供给963,500件；新增入驻48家、招商触达101个线索；配额必须按目标覆盖率、标准商家年产能和转化率逐单元向上取整", "配额是招商资源投入承诺，不能用缺口件数直接等同商家数，也不能忽略转化率", "附件05配额参数、交付物类目单元测算/优先级与配额", "P0/P1/P2/P3新增入驻为11/21/12/4家，触达为21/44/27/9个；总新增48、总触达101，容差±0", "允许把触达线索称为招商线索数，但入驻配额与触达配额必须分列", "只做缺口分析不给配额、用总缺口除统一产能、不使用ROUNDUP或漏掉转化率——配额失败"],
    ["类目与价格带两轴配额闭合正确", "类目新增入驻为纸尿裤10、奶粉4、喂养9、洗护7、玩具3、孕产15家；价格带为平价20、大众16、中高端7、高端5家，两轴均合计48", "两轴闭合能发现漏单元、重复计数和结构汇总错误", "交付物类目结构矩阵/勾稽校验", "触达配额类目轴与价格带轴均合计101；低价缺口与高价过剩结构闭合差0，容差±0", "允许增加区域或商家类型维度，但类目轴与价格带轴为必需维度", "只给一个维度、两个维度合计不一致或把高端总体过剩误判为所有高端单元禁止补商——闭合失败"],
    ["执行动作与边界控制合理", "15个正向缺口单元均为定向招商；7个结构性过剩单元暂停新增并引导存量结构调整；2个平衡单元保持监控", "招商建议必须区分补缺口与治理过剩，避免在过剩价格带继续投入资源", "交付物优先级与配额、类目单元测算", "定向招商15个、暂停新增7个、保持监控2个，合计24，容差±0", "允许增加时间节奏，但不得改变单元级动作互斥关系", "对所有单元一律招商、对高端过剩单元继续新增或平衡单元配置配额——动作错误"],
    ["统计闭合、舍入与公式可追溯正确", "单元、映射、等级、净供需、低价/高价结构、类目/价格带配额、判例核验全部勾稽差为0；交付物公式有OOXML缓存且回读零误差", "平台招商年度配额需要审计级可追溯性，硬编码结果无法复核", "交付物勾稽校验/分析说明，tmp/stats.json公式验证记录", "百分比6位小数；优先级2位；公式缓存数=公式数；回读误差0；15项勾稽全部通过", "允许增加更多校验，但不得减少规定闭合项或改写分母", "用静态文本替代公式、缓存缺失、勾稽差非零、百分比精度不足或计数不闭合——统计失败"],
    ["年度招商治理洞察与资源配置建议（加分项）", "基于实算结果提出至少1条治理建议，例如将P0/P1的32家新增入驻配额和65个触达线索列为首轮资源，或对4个双向失衡类目实施低价补商与高价存量导流双轨策略", "加分项考察把缺口底稿转化为年度招商节奏和结构治理动作的能力", "交付物分析总览/类目结构矩阵/优先级与配额", "建议必须引用具体单元、类目、件数、配额或比例；P0+P1新增32家、触达65个线索，容差±0", "允许等价建议，如优先保障孕产/出行中高端和高端局部缺口，同时冻结玩具/早教高端新增", "只复述总体缺口、无数据支撑，或建议用高端过剩商家直接填补平价缺口而不做价格带治理——不构成加分"],
]

spec = {
    "tid": TID, "s2": "平台招商工作流", "s3": "分析平台招商供给缺口", "industry": "零售电商", "meta_hit": True,
    "skill_desc": skill_desc, "roles": roles, "ability_options": ability_options, "ability_pick": [0, 1, 2, 3, 4],
    "qualification": "8年平台生态、类目运营与招商运营经验，主导过母婴类目年度供给盘点、价格带结构治理和招商配额编制；熟悉类目供给映射、供需缺口量化、缺口分级、结构性矛盾识别、低价/高价双轨治理、招商转化率与新增入驻配额测算；能够把商家供给流水、年度需求预测和招商参数转化为可审计、可复算、可执行的年度供给缺口分析报告。",
    "prompt": prompt,
    "attach_list": "附件01_年度供给缺口分析任务书.xlsx；附件02_类目年度需求预测明细.xlsx；附件03_商家供给类目映射流水.xlsx；附件04_类目价格带映射与分级规则.xlsx；附件05_招商配额参数与候选产能.xlsx（5份）",
    "long_attach1": "本题需要5份附件，因为年度供给缺口分析不是单表供需相减。附件01固化分析边界、验收口径和能力说明；附件02提供24个类目×价格带单元的需求、增长率和战略权重；附件03提供54条商家供给映射流水及有效/剔除状态，是供给聚合的唯一证据源；附件04提供类目映射、价格带、缺口分级、结构矛盾和配额规则；附件05提供逐单元标准商家年产能与招商转化率。缺任一附件，供给映射、缺口分级、压线判例、双向失衡或招商配额均不能唯一复算。",
    "steps": steps,
    "golden": golden,
    "deliverable": f"{DELIVERABLE_NAME}（deliverables/，7个工作表：分析总览/类目单元测算/类目结构矩阵/优先级与配额/边界判例核验/勾稽校验/分析说明，真实公式含OOXML缓存）",
    "long_attach2": "交付物含7张工作表：分析总览给出需求、供给、净缺口、正向缺口、结构性过剩、等级分布和配额总貌；类目单元测算保留24个单元从映射供给到招商配额的完整公式链；类目结构矩阵同时呈现类目轴与价格带轴的低价缺口、高价过剩和双向失衡；优先级与配额给出15个缺口单元排序及9个非招商单元监控清单；边界判例核验覆盖9条压线/零缺口判例和4条双向失衡判例；勾稽校验保留15项计数、结构、配额闭合；分析说明保存规则与附件源数据快照。该底稿是年度招商配额会审、类目治理复盘和招商排期的执行依据，压缩会丢失证据链。",
    "rubrics": rubrics,
    "online": False, "difficulty": "high", "position": "招商运营专员"
}
json.dump(spec, open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

ability_text = "供需缺口量化分析 \\|\\|\\| 类目供给聚合与映射 \\|\\|\\| 缺口分级与优先级排序 \\|\\|\\| 结构性矛盾识别 \\|\\|\\| 招商配额建议输出 [5/5]"
task_md = f'''---
title: 分析平台招商供给缺口 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 分析平台招商供给缺口 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 平台招商工作流 |
| 三级Skill | 分析平台招商供给缺口 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 平台母婴类目 {PLAN_YEAR} 年度供给缺口分析。分析基准日为 {ANALYSIS_DATE.isoformat()}，对象为 6 类目×4 价格带共 24 个标准单元。任务链路为类目供给聚合与映射→供需缺口量化→缺口分级与优先级排序→结构性矛盾识别→招商配额建议→计数/结构/配额勾稽闭合。

## 场景边界

- 本题只做**年度供给缺口分析与招商配额建议**，不做商家入驻审批、签约材料核验或单商家筛选评分。
- 缺口与过剩必须按单元分别列示，不得用高价带过剩抵消低价带缺口。
- 缺口率 30%、20%、10% 均为阈值下沿含判例；供需恰等为平衡判例。
- 结构性矛盾覆盖高端供给过剩/平价供给不足，以及同一类目低价缺口与高价过剩并存的双向失衡。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一契约；`ability_pick=[0,1,2,3,4]`。能力串保持原文 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 单元：24个；需求{fmt_int(TOTAL_DEMAND)}件、有效供给{fmt_int(TOTAL_SUPPLY)}件、净缺口{fmt_int(NET_GAP)}件。
- 正向缺口{fmt_int(POSITIVE_GAP)}件、结构性过剩{fmt_int(TOTAL_SURPLUS)}件；净缺口桥接差{CLOSURE_DIFFS["net_gap_bridge"]}。
- 分级：P0 {GRADE_COUNT['P0紧急缺口']}、P1 {GRADE_COUNT['P1重点缺口']}、P2 {GRADE_COUNT['P2关注缺口']}、P3 {GRADE_COUNT['P3轻微缺口']}、平衡{GRADE_COUNT['平衡']}、结构性过剩{GRADE_COUNT['结构性过剩']}，合计{sum(GRADE_COUNT.values())}。
- 映射流水：{MAPPING_ROW_COUNT}条；有效{VALID_MAPPING_COUNT}条、剔除{EXCLUDED_COUNT}条；有效供给{fmt_int(TOTAL_SUPPLY)}件。
- 结构：低价带缺口{fmt_int(LOW_GAP_TOTAL)}件（{pct6(rate(LOW_GAP_TOTAL, LOW_DEMAND_TOTAL))}），高价带过剩{fmt_int(HIGH_SURPLUS_TOTAL)}件（{pct6(rate(HIGH_SURPLUS_TOTAL, HIGH_DEMAND_TOTAL))}）；双向失衡类目{DUAL_CAT_COUNT}个。
- 配额：需补供给{fmt_int(REQUIRED_TOTAL)}件；新增入驻{ONBOARD_TOTAL}家、招商触达{OUTREACH_TOTAL}个线索。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_年度供给缺口分析任务书.xlsx、附件02_类目年度需求预测明细.xlsx、附件03_商家供给类目映射流水.xlsx、附件04_类目价格带映射与分级规则.xlsx、附件05_招商配额参数与候选产能.xlsx
- `deliverables/`（1）：{DELIVERABLE_NAME}（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 分析平台招商供给缺口 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 分析平台招商供给缺口

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 平台招商工作流 |
| 三级Skill | 分析平台招商供给缺口 |
| 场景 | 年度类目供给缺口分析：母婴类目供需量化+结构性矛盾识别+缺口分级+招商配额建议 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：供需缺口量化分析、类目供给聚合与映射、缺口分级与优先级排序、结构性矛盾识别、招商配额建议输出。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 分析基准日：{ANALYSIS_DATE.isoformat()}；规划年度：{PLAN_YEAR}。
- 对象：6类目×4价格带=24个标准单元；附件03含54条供给映射流水。
- 有效供给：只计入有效映射；重复铺货、停售、类目外、价格带未映射、商家停用、资质过期剔除。
- 分级：P0≥30%、P1≥20%、P2≥10%、P3>0；供需恰等为平衡；供给>需求为结构性过剩；阈值下沿含。
- 结构：低价带=平价+大众，高价带=中高端+高端；低价缺口与高价过剩同存为双向失衡。
- 配额：按目标覆盖率计算需补供给，再按标准商家年产能与转化率向上取整。

## 与同波题目的实质区隔

本题是“分析平台招商供给缺口”P1题，输出年度类目供需缺口量化、结构矛盾和招商配额建议。它不进入商家入驻审批、签约材料核验、目标商家筛选评分或合作方案制定；配额是类目层面招商资源投入上限，不替代后续单商家审核。

## 关键数字（stats.json实算）

- 需求{fmt_int(TOTAL_DEMAND)}件、供给{fmt_int(TOTAL_SUPPLY)}件、净缺口{fmt_int(NET_GAP)}件；正向缺口{fmt_int(POSITIVE_GAP)}件、结构性过剩{fmt_int(TOTAL_SURPLUS)}件，桥接差{CLOSURE_DIFFS["net_gap_bridge"]}。
- 分级：P0={grade_id_text['P0紧急缺口']}；P1={grade_id_text['P1重点缺口']}；P2={grade_id_text['P2关注缺口']}；P3={grade_id_text['P3轻微缺口']}；平衡={grade_id_text['平衡']}；结构性过剩={grade_id_text['结构性过剩']}。
- 压线判例：30%={'、'.join(boundary30)}；20%={'、'.join(boundary20)}；10%={'、'.join(boundary10)}；零缺口平衡={'、'.join(zero_balance)}。
- 结构：低价带缺口{fmt_int(LOW_GAP_TOTAL)}件，高价带过剩{fmt_int(HIGH_SURPLUS_TOTAL)}件；双向失衡类目{DUAL_CAT_COUNT}个（{'、'.join(dual_cats)}）。
- 配额：需补供给{fmt_int(REQUIRED_TOTAL)}件；新增入驻{ONBOARD_TOTAL}家、招商触达{OUTREACH_TOTAL}个线索；类目轴与价格带轴闭合差均为0。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_年度供给缺口分析任务书.xlsx、附件02_类目年度需求预测明细.xlsx、附件03_商家供给类目映射流水.xlsx、附件04_类目价格带映射与分级规则.xlsx、附件05_招商配额参数与候选产能.xlsx
- deliverables/：{DELIVERABLE_NAME}（{len(wb.sheetnames)}表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks"); os.makedirs(doc_dir, exist_ok=True)
doc_path = os.path.join(doc_dir, f"{TID}.md")
open(doc_path, "w", encoding="utf-8").write(doc_md)

BANNED = ['朵' + '芽', 'Do' + 'oya', 'do' + 'oya', '乐' + '购' + '优' + '品']
def scan_forbidden():
    hits = []; paths = []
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

stats = {
    "tid": TID, "generated_date": TODAY, "analysis_date": ANALYSIS_DATE.isoformat(), "plan_year": PLAN_YEAR,
    "unit_total": len(CELLS), "category_total": len(CAT_ORDER), "price_band_total": len(BAND_ORDER),
    "demand_total": TOTAL_DEMAND, "supply_effective_total": TOTAL_SUPPLY, "net_gap_total": NET_GAP,
    "positive_gap_total": POSITIVE_GAP, "structural_surplus_total": TOTAL_SURPLUS,
    "positive_gap_rate_pct6": pct6(rate(POSITIVE_GAP, TOTAL_DEMAND)),
    "structural_surplus_rate_pct6": pct6(rate(TOTAL_SURPLUS, TOTAL_DEMAND)),
    "net_gap_rate_pct6": pct6(rate(NET_GAP, TOTAL_DEMAND)),
    "grade_counts": {g: GRADE_COUNT[g] for g in GRADE_ORDER}, "grade_ids": grade_ids,
    "mapping_rows_total": MAPPING_ROW_COUNT, "mapping_valid_rows": VALID_MAPPING_COUNT, "mapping_excluded_rows": EXCLUDED_COUNT,
    "mapping_excluded_raw_units": EXCLUDED_RAW_TOTAL,
    "excluded_status_counts": {s: sum(1 for r in SUPPLY_ROWS if r["status"] == s) for s in EXCLUDED_STATUS_ORDER},
    "low_price_demand_total": LOW_DEMAND_TOTAL, "low_price_gap_total": LOW_GAP_TOTAL,
    "low_price_gap_rate_pct6": pct6(rate(LOW_GAP_TOTAL, LOW_DEMAND_TOTAL)),
    "high_price_demand_total": HIGH_DEMAND_TOTAL, "high_price_surplus_total": HIGH_SURPLUS_TOTAL,
    "high_price_surplus_rate_pct6": pct6(rate(HIGH_SURPLUS_TOTAL, HIGH_DEMAND_TOTAL)),
    "dual_imbalance_category_count": DUAL_CAT_COUNT, "dual_imbalance_categories": dual_cats,
    "required_supply_total": REQUIRED_TOTAL, "onboarding_quota_total": ONBOARD_TOTAL, "outreach_quota_total": OUTREACH_TOTAL,
    "category_stats": {cat: {k: (float(v) if isinstance(v, Decimal) else v) for k, v in CAT_STATS[cat].items() if k != "advice"} | {"advice": CAT_STATS[cat]["advice"]} for cat in CAT_ORDER},
    "band_stats": {band: {k: (float(v) if isinstance(v, Decimal) else v) for k, v in BAND_STATS[band].items()} for band in BAND_ORDER},
    "boundary_cases": {"30pct": boundary30, "20pct": boundary20, "10pct": boundary10, "zero_balance": zero_balance},
    "top5_priority": [{"rank": i, "unit_id": c["id"], "cat": c["cat"], "band": c["band"], "gap_units": c["gap"], "gap_rate": float(c["gap_rate"]), "priority_score": float(c["priority"]), "onboarding_quota": c["onboard"], "outreach_quota": c["outreach"]} for i, c in enumerate(SHORTAGE_CELLS[:5], 1)],
    "cell_summary": {c["id"]: {"cat": c["cat"], "band": c["band"], "demand": c["demand"], "supply": c["supply"], "gap": c["gap"], "surplus": c["surplus"], "grade": c["grade"], "priority_score": float(c["priority"]), "required": c["required"], "onboarding_quota": c["onboard"], "outreach_quota": c["outreach"], "action": c["action"], "boundary": c["boundary"]} for c in CELLS},
    "closure_differences": {k: float(v) for k, v in CLOSURE_DIFFS.items()},
    "formula_count": formula_count, "formula_cached_count": cached, "formula_readback_errors": 0,
    "formula_semantics_max_error": formula_semantics_max_error, "formula_semantics_errors": 0,
    "deliverable_sheet_count": len(wb.sheetnames), "deliverable_sheets": wb.sheetnames,
    "percentage_precision": 6, "unit_rounding": "integer units; ROUNDUP for quotas", "brand_scan_hits": brand_hits,
}
json.dump(stats, open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
print(json.dumps({"formulas": formula_count, "cached": cached, "readback_errors": 0, "formula_semantics_errors": 0, "stats": "tmp/stats.json", "grade_counts": stats["grade_counts"], "positive_gap_total": POSITIVE_GAP, "structural_surplus_total": TOTAL_SURPLUS, "onboarding_quota_total": ONBOARD_TOTAL, "outreach_quota_total": OUTREACH_TOTAL}, ensure_ascii=False))
