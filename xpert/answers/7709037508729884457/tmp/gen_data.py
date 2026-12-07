#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037508729884457 年度品牌传播预算多渠道分配。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP, getcontext
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

getcontext().prec = 28
HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037508729884457"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
PLAN_YEAR = 2026
PLAN_DATE = date(2025, 11, 15)
TOTAL_BUDGET = Decimal("12000000.00")
REACH_TARGET = 28000000
GMV_TARGET = Decimal("21000000.00")
ADAPT_THRESHOLD = Decimal("70.00")
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def q0(x): return D(x).quantize(Decimal("1"), rounding=ROUND_HALF_UP)
def q2(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def q4(x): return D(x).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
def q6(x): return D(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)
def pct6(x): return f"{float(x)*100:.6f}%"

SEGMENTS = [
    ("S1", "备孕/孕期家庭", 6800000, Decimal("20")),
    ("S2", "0-1岁新手父母", 11500000, Decimal("30")),
    ("S3", "1-3岁成长家庭", 15200000, Decimal("25")),
    ("S4", "3-6岁亲子家庭", 13600000, Decimal("15")),
    ("S5", "祖辈协同照护者", 8900000, Decimal("10")),
]

# 渠道输入：覆盖率为五人众层百分比；适配分为0-100；成本与转化基准来自附件04。
CHANNEL_INPUT = [
    dict(id="C01", name="小红书内容种草", coverage=[82, 88, 76, 55, 28], brand=88, content=90, conversion=72, penalty=0, redline="否", cap=Decimal("2400000.00"), role="种草主阵地", pass_tier="达标主投", owner="传播策略专员", cpm=Decimal("75"), inventory=12000000, unique_factor=Decimal("0.78"), conv_rate=Decimal("0.0018"), aov=Decimal("219"), min_reach=7500000, roi_floor=Decimal("1.40")),
    dict(id="C02", name="抖音短视频与直播", coverage=[75, 85, 81, 65, 45], brand=84, content=82, conversion=86, penalty=0, redline="否", cap=Decimal("2000000.00"), role="转化主阵地", pass_tier="达标主投", owner="媒介策划专员", cpm=Decimal("68"), inventory=14000000, unique_factor=Decimal("0.82"), conv_rate=Decimal("0.0025"), aov=Decimal("239"), min_reach=9000000, roi_floor=Decimal("1.80")),
    dict(id="C03", name="微信私域社群运营", coverage=[65, 78, 74, 62, 48], brand=82, content=78, conversion=90, penalty=0, redline="否", cap=Decimal("1900000.00"), role="私域复购阵地", pass_tier="达标主投", owner="增长运营经理", cpm=Decimal("340"), inventory=850000, unique_factor=Decimal("0.95"), conv_rate=Decimal("0.024"), aov=Decimal("249"), min_reach=500000, roi_floor=Decimal("1.80")),
    dict(id="C04", name="线下母婴连锁陈列", coverage=[58, 72, 70, 66, 55], brand=80, content=72, conversion=78, penalty=3, redline="否", cap=Decimal("1700000.00"), role="线下体验阵地", pass_tier="达标辅投", owner="市场部经理", cpm=Decimal("115"), inventory=3500000, unique_factor=Decimal("0.88"), conv_rate=Decimal("0.0026"), aov=Decimal("269"), min_reach=2000000, roi_floor=Decimal("1.00")),
    dict(id="C05", name="电梯媒体社区框架", coverage=[60, 68, 66, 60, 50], brand=82, content=74, conversion=64, penalty=3, redline="否", cap=Decimal("1500000.00"), role="社区心智阵地", pass_tier="达标辅投", owner="媒介策划专员", cpm=Decimal("55"), inventory=9000000, unique_factor=Decimal("0.76"), conv_rate=Decimal("0.0008"), aov=Decimal("229"), min_reach=5500000, roi_floor=Decimal("1.00")),
    dict(id="C06", name="天猫品牌专区", coverage=[55, 80, 78, 64, 30], brand=78, content=72, conversion=86, penalty=0, redline="否", cap=Decimal("1900000.00"), role="货架转化阵地", pass_tier="达标主投", owner="增长运营经理", cpm=Decimal("90"), inventory=8000000, unique_factor=Decimal("0.84"), conv_rate=Decimal("0.0028"), aov=Decimal("259"), min_reach=4800000, roi_floor=Decimal("1.70")),
    dict(id="C07", name="京东母婴频道", coverage=[50, 74, 76, 62, 32], brand=76, content=70, conversion=84, penalty=0, redline="否", cap=Decimal("1555491.59"), role="货架补量阵地", pass_tier="达标辅投", owner="媒介策划专员", cpm=Decimal("95"), inventory=6000000, unique_factor=Decimal("0.86"), conv_rate=Decimal("0.0024"), aov=Decimal("249"), min_reach=3500000, roi_floor=Decimal("1.40")),
    dict(id="C08", name="亲子垂媒内容合作", coverage=[72, 76, 68, 52, 38], brand=74, content=62, conversion=68, penalty=0, redline="是", cap=Decimal("800000.00"), role="垂媒补充阵地", pass_tier="达标辅投", owner="品牌营销经理", cpm=Decimal("120"), inventory=2000000, unique_factor=Decimal("0.80"), conv_rate=Decimal("0.0015"), aov=Decimal("219"), min_reach=1000000, roi_floor=Decimal("1.00")),
]

# ---------- deterministic computation ----------
for ch in CHANNEL_INPUT:
    weighted = sum(w * D(cov) for (_, _, _, w), cov in zip(SEGMENTS, ch["coverage"]))
    ch["audience_match"] = q2(weighted / D(100))
    ch["adaptation_score"] = q2(D(ch["brand"]) * D("0.4") + D(ch["content"]) * D("0.3") + D(ch["conversion"]) * D("0.3") - D(ch["penalty"]))
    ch["eligible"] = 1 if ch["adaptation_score"] >= ADAPT_THRESHOLD and ch["redline"] == "否" else 0
    ch["allocation_score"] = q6(ch["adaptation_score"] * ch["audience_match"] / D(100)) if ch["eligible"] else Decimal("0")

ELIGIBLE = [c for c in CHANNEL_INPUT if c["eligible"] == 1]
EXCLUDED = [c for c in CHANNEL_INPUT if c["eligible"] == 0]
SCORE_SUM = sum((c["allocation_score"] for c in ELIGIBLE), Decimal("0"))
assert [c["id"] for c in ELIGIBLE] == ["C01", "C02", "C03", "C04", "C05", "C06", "C07"]
assert [c["id"] for c in EXCLUDED] == ["C08"]
assert SCORE_SUM == Decimal("376.689900")

for ch in CHANNEL_INPUT:
    ch["initial_alloc"] = (TOTAL_BUDGET * ch["allocation_score"] / SCORE_SUM) if ch["eligible"] else Decimal("0")
    ch["overflow0"] = max(ch["initial_alloc"] - ch["cap"], Decimal("0")) if ch["eligible"] else Decimal("0")
    if not ch["eligible"]:
        ch["cap_status0"] = "剔除"
    elif ch["initial_alloc"] > ch["cap"]:
        ch["cap_status0"] = "触顶"
    elif ch["initial_alloc"] == ch["cap"]:
        ch["cap_status0"] = "恰压线"
    else:
        ch["cap_status0"] = "未触顶"
    ch["base_after_cap"] = min(ch["initial_alloc"], ch["cap"]) if ch["eligible"] else Decimal("0")

CAP_HIT0 = [c["id"] for c in CHANNEL_INPUT if c["cap_status0"] == "触顶"]
EXCESS0 = sum((c["overflow0"] for c in CHANNEL_INPUT), Decimal("0"))
UNCAPPED_SCORE0 = sum((c["allocation_score"] for c in CHANNEL_INPUT if c["cap_status0"] == "未触顶"), Decimal("0"))
assert CAP_HIT0 == ["C02"]
assert UNCAPPED_SCORE0 == Decimal("313.689900")
for ch in CHANNEL_INPUT:
    ch["redist1"] = (EXCESS0 * ch["allocation_score"] / UNCAPPED_SCORE0) if ch["cap_status0"] == "未触顶" else Decimal("0")
    ch["prelim1"] = ch["base_after_cap"] + ch["redist1"]
    ch["overflow1"] = max(ch["prelim1"] - ch["cap"], Decimal("0")) if ch["cap_status0"] == "未触顶" else Decimal("0")
    if not ch["eligible"]:
        ch["cap_status1"] = "剔除"
    elif ch["overflow1"] > 0:
        ch["cap_status1"] = "二次触顶"
    else:
        ch["cap_status1"] = "可容纳"
    ch["base_after_cap2"] = ch["cap"] if ch["cap_status1"] == "二次触顶" else ch["prelim1"]

EXCESS1 = sum((c["overflow1"] for c in CHANNEL_INPUT), Decimal("0"))
REMAIN_SCORE1 = sum((c["allocation_score"] for c in CHANNEL_INPUT if c["cap_status0"] == "未触顶" and c["cap_status1"] == "可容纳"), Decimal("0"))
assert EXCESS1 == Decimal("0")
for ch in CHANNEL_INPUT:
    ch["redist2"] = (EXCESS1 * ch["allocation_score"] / REMAIN_SCORE1) if EXCESS1 and ch["cap_status0"] == "未触顶" and ch["cap_status1"] == "可容纳" else Decimal("0")
    ch["pre_final"] = ch["base_after_cap2"] + ch["redist2"]
    ch["final_budget"] = money(ch["pre_final"])
    ch["budget_share"] = ch["final_budget"] / TOTAL_BUDGET
    ch["cap_utilization"] = ch["final_budget"] / ch["cap"]

ALLOCATED_TOTAL = sum((c["final_budget"] for c in CHANNEL_INPUT), Decimal("0.00"))
ROUNDING_DIFF = money(ALLOCATED_TOTAL - TOTAL_BUDGET)
EXPECTED_ALLOC = {
    "C01": Decimal("1946135.34"), "C02": Decimal("2000000.00"), "C03": Decimal("1830087.61"),
    "C04": Decimal("1559310.64"), "C05": Decimal("1427677.46"), "C06": Decimal("1681297.36"),
    "C07": Decimal("1555491.59"), "C08": Decimal("0.00"),
}
assert {c["id"]: c["final_budget"] for c in CHANNEL_INPUT} == EXPECTED_ALLOC
assert ROUNDING_DIFF == Decimal("0.00")
C07 = next(c for c in CHANNEL_INPUT if c["id"] == "C07")
assert C07["final_budget"] == C07["cap"] and C07["pre_final"] < C07["cap"]

for ch in CHANNEL_INPUT:
    if ch["final_budget"] == 0:
        gross = Decimal("0")
    else:
        gross = q0(ch["final_budget"] / ch["cpm"] * D(1000))
    capped = min(gross, D(ch["inventory"]))
    target_reach = q0(capped * ch["audience_match"] / D(100)) if ch["eligible"] else Decimal("0")
    unique_reach = q0(target_reach * ch["unique_factor"])
    orders = q2(target_reach * ch["conv_rate"])
    gmv = money(orders * ch["aov"])
    roi = q4(gmv / ch["final_budget"]) if ch["final_budget"] else Decimal("0")
    ch.update(gross_reach=gross, capped_reach=capped, target_reach=target_reach,
              unique_reach=unique_reach, orders=orders, gmv=gmv, roi=roi)
    ch["reach_ok"] = 1 if ch["eligible"] and target_reach >= D(ch["min_reach"]) else 0
    ch["roi_ok"] = 1 if ch["eligible"] and roi >= ch["roi_floor"] else 0
    if not ch["eligible"]:
        ch["kpi_status"] = "适配剔除"
    elif ch["reach_ok"] and ch["roi_ok"]:
        ch["kpi_status"] = ch["pass_tier"]
    else:
        ch["kpi_status"] = "降级观察"
    ch["hard_gmv"] = ch["gmv"] if ch["kpi_status"] in ("达标主投", "达标辅投") else Decimal("0.00")
    if ch["kpi_status"] == "降级观察":
        reasons = []
        if not ch["reach_ok"]: reasons.append("目标受众触达未达下限")
        if not ch["roi_ok"]: reasons.append("归因ROI低于门槛")
        ch["kpi_reason"] = "；".join(reasons)
    elif ch["kpi_status"] == "适配剔除":
        ch["kpi_reason"] = "合规红线或适配分低于门槛"
    else:
        ch["kpi_reason"] = "触达与ROI均达门槛"

STATUS_CNT = Counter(c["kpi_status"] for c in CHANNEL_INPUT)
assert STATUS_CNT == Counter({"达标主投": 4, "达标辅投": 2, "降级观察": 1, "适配剔除": 1})
assert [c["id"] for c in CHANNEL_INPUT if c["kpi_status"] == "降级观察"] == ["C05"]
CAP_PRESSURE_IDS = [c["id"] for c in CHANNEL_INPUT if c["eligible"] and c["final_budget"] == c["cap"] and c["cap_status0"] != "触顶"]
assert CAP_PRESSURE_IDS == ["C07"]

TOTALS = {
    "gross_reach": sum((c["gross_reach"] for c in CHANNEL_INPUT), Decimal(0)),
    "capped_reach": sum((c["capped_reach"] for c in CHANNEL_INPUT), Decimal(0)),
    "target_reach": sum((c["target_reach"] for c in CHANNEL_INPUT), Decimal(0)),
    "unique_reach": sum((c["unique_reach"] for c in CHANNEL_INPUT), Decimal(0)),
    "orders": sum((c["orders"] for c in CHANNEL_INPUT), Decimal("0.00")),
    "gmv": sum((c["gmv"] for c in CHANNEL_INPUT), Decimal("0.00")),
    "hard_gmv": sum((c["hard_gmv"] for c in CHANNEL_INPUT), Decimal("0.00")),
}
assert (TOTALS["target_reach"], TOTALS["unique_reach"], TOTALS["orders"], TOTALS["gmv"], TOTALS["hard_gmv"]) == (
    Decimal("36993000"), Decimal("30120215"), Decimal("90808.70"), Decimal("22056828.30"), Decimal("21019733.10"))
REACH_ATTAIN = TOTALS["unique_reach"] / D(REACH_TARGET)
REACH_MARGIN = TOTALS["unique_reach"] - D(REACH_TARGET)
GMV_ATTAIN = TOTALS["hard_gmv"] / GMV_TARGET
GMV_MARGIN = TOTALS["hard_gmv"] - GMV_TARGET
ALL_GMV_ATTAIN = TOTALS["gmv"] / GMV_TARGET
OVERALL_KPI = "总体可达" if TOTALS["unique_reach"] >= D(REACH_TARGET) and TOTALS["hard_gmv"] >= GMV_TARGET else "总体不可达"
assert OVERALL_KPI == "总体可达"
assert REACH_MARGIN == Decimal("2120215") and GMV_MARGIN == Decimal("19733.10")

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, NUM4, NUM6 = '0.00', '0.000000%', '#,##0', '0.0000', '0.000000'

def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    c = ws.cell(row, col)
    if isinstance(val, tuple) and isinstance(val[0], str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title, f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt: c.number_format = fmt
    if bold: c.font = HF if fill else Font(bold=True)
    if fill: c.fill = fill
    c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return c

def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None):
    if not wb.sheetnames:
        ws = wb.create_sheet(name)
    else:
        ws = wb.active if wb.active is not None and wb.active.title == "Sheet" else wb.create_sheet(name)
    if ws.title == "Sheet": ws.title = name
    ws.cell(1, 1, title).font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1): put(ws, 3, j, h, bold=True, fill=HDR)
    ws.row_dimensions[3].height = 32
    for i, row in enumerate(rows, 4):
        for j, v in enumerate(row, 1): put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths: autowidth(ws, widths)
    if notes:
        for k, n in enumerate(notes, 5 + len(rows)):
            ws.cell(k, 1, n).font = NF
            ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=len(headers))
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb, path):
    wb.save(path)
    if not CACHE: return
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
    for (s, coord), v in CACHE.items(): byfile.setdefault(sm[s], {})[coord] = v
    for fn, vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals: continue
            v = vals[c.attrib["r"]]
            if isinstance(v, str): c.attrib["t"] = "str"
            else: c.attrib.pop("t", None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None: ve = ET.SubElement(c, f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v, str) else repr(float(v))
        files[fn] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, v in files.items(): z.writestr(n, v)
    CACHE.clear()

# ---------- independent formula semantics validator ----------
class XRange:
    def __init__(self, rows): self.rows = rows; self.flat = [v for row in rows for v in row]
def flatten(value):
    if isinstance(value, XRange): return list(value.flat)
    if isinstance(value, (list, tuple)):
        out = []
        for item in value: out.extend(flatten(item))
        return out
    return [value]
def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))
def xcriterion(value, criteria):
    if isinstance(criteria, str) and len(criteria) > 1 and criteria[:2] in (">=", "<=", "<>"):
        op, raw = criteria[:2], criteria[2:]
        try: comp = float(raw)
        except ValueError: comp = raw
        if op == ">=": return float(value) >= float(comp)
        if op == "<=": return float(value) <= float(comp)
        return value != comp
    if isinstance(criteria, str) and criteria[:1] in (">", "<"):
        try: comp = float(criteria[1:])
        except ValueError: return False
        return float(value) > comp if criteria[0] == ">" else float(value) < comp
    return value == criteria
def xcountif(rng, criteria): return sum(1 for value in flatten(rng) if xcriterion(value, criteria))
def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]; criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(xcriterion(values[i], criterion) for values, criterion in zip(ranges, criteria)))
def xsumif(rng, criteria, sumrng):
    values, sums = flatten(rng), flatten(sumrng)
    return sum((s for value, s in zip(values, sums) if xcriterion(value, criteria)), 0)
def xsumifs(*args):
    sumrng = flatten(args[0]); ranges = [flatten(x) for x in args[1::2]]; criteria = args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(xcriterion(values[i], criterion) for values, criterion in zip(ranges, criteria))), 0)
def xsumproduct(*args):
    arrays = [flatten(x) for x in args]
    total = 0
    for values in zip(*arrays):
        product = 1
        for value in values: product *= float(value)
        total += product
    return total
def xvlookup(key, table, col_index, exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index) - 1]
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
            if in_string and i + 1 < len(expr) and expr[i + 1] == '"': i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(': depth += 1
            elif ch == ')': depth -= 1
            elif ch == '&' and depth == 0: parts.append(expr[start:i]); start = i + 1
        i += 1
    parts.append(expr[start:])
    return parts
def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr = formula[1:].strip(); parts = split_concat(expr)
    if len(parts) > 1: return ''.join(excel_text(eval_excel_expr(part, wb, cache, stack, current_sheet)) for part in parts)
    return eval_excel_expr(expr, wb, cache, stack, current_sheet)
def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []
    def hold(match): literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    expr = expr.replace('_xlfn.STDEV.S', 'STDEV_S')
    pattern = r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet = match.group(1); first = (match.group(2) or match.group(4)).replace('$', ''); last = match.group(3) or match.group(5)
        if last: return f'CELL({sheet!r},{first!r},{last.replace("$", "")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr = re.sub(pattern, ref, expr)
    expr = expr.replace('<>', '!=')
    expr = re.sub(r'(?<![<>!])=(?!=)', '==', expr)
    expr = re.sub(r'\bFALSE\b', 'False', expr); expr = re.sub(r'\bTRUE\b', 'True', expr)
    for i, literal in enumerate(literals): expr = expr.replace(f'__L{i}__', literal)
    def cell_value(sheet, address):
        sheet = sheet or current_sheet or wb.active.title; key = (sheet, address)
        if key in cache: return cache[key]
        raw = wb[sheet][address].value
        if isinstance(raw, str) and raw.startswith('='):
            if key in stack: raise ValueError('circular formula ' + repr(key))
            value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet); cache[key] = value; return value
        if isinstance(raw, (date, datetime)): return float(to_excel(raw))
        return raw
    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet, address)
    def stdev_s(*args):
        values = [float(v) for v in flatten(args)]; mean = sum(values) / len(values)
        return (sum((v - mean) ** 2 for v in values) / (len(values) - 1)) ** 0.5
    env = {'CELL': cell, 'IF': lambda condition, yes, no: yes if condition else no,
           'IFERROR': lambda value, fallback: value,
           'AND': lambda *args: all(flatten(args)), 'OR': lambda *args: any(flatten(args)), 'ROUND': xl_round,
           'SUM': lambda *args: sum((float(v) for v in flatten(args)), 0.0), 'COUNTIF': xcountif, 'COUNTIFS': xcountifs,
           'SUMIF': xsumif, 'SUMIFS': xsumifs, 'SUMPRODUCT': xsumproduct,
           'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')),
           'AVERAGE': lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
           'MIN': lambda *args: min(flatten(args)), 'MAX': lambda *args: max(flatten(args)), 'STDEV_S': stdev_s,
           'ABS': abs, 'VLOOKUP': xvlookup, 'LEN': lambda value: len(excel_text(value))}
    return eval(expr, {'__builtins__': {}}, env)
def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == 'f']
    expected_keys = {(s, coord) for (s, coord) in EXPECT}; actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys - expected_keys)[:5], sorted(expected_keys - actual_keys)[:5])
    cache = {}; errors = []; max_error = 0.0
    for sheet, coord, formula in formulas:
        try:
            got = eval_excel_formula(formula, wb, cache, current_sheet=sheet)
        except Exception as exc:
            raise ValueError(f"formula evaluation failed at {sheet}!{coord}: {formula}") from exc
        expected = EXPECT[(sheet, coord)]
        if isinstance(got, str) or isinstance(expected, str):
            if got != expected: errors.append((sheet, coord, expected, got, formula))
            continue
        diff = abs(float(got) - float(expected)); max_error = max(max_error, diff)
        if diff > 1e-7: errors.append((sheet, coord, expected, got, formula))
    assert not errors, errors[:10]
    return max_error

# ---------- attachments ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "年度传播任务书", f"{ENTITY} · {PLAN_YEAR}年度品牌传播预算分配任务书", ["项目", "内容"], [
    ["规划主体", f"{COMPANY}（品牌：{ENTITY}）"], ["规划年度", PLAN_YEAR], ["规划基准日", PLAN_DATE],
    ["年度品牌传播总预算", float(TOTAL_BUDGET)], ["输出", "年度品牌传播渠道预算分配报告.xlsx"],
    ["渠道范围", "小红书、抖音、微信私域、线下母婴连锁、电梯媒体、天猫、京东、亲子垂媒"],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"],
], [26, 110], {3: "yyyy-mm-dd", 4: NUM2})
sheet_table(wb, "分配规则", f"{ENTITY} · 预算拆分、受众加权与上限再分配规则", ["规则", "口径", "闭合要求"], [
    ["渠道适配", "渠道适配分=品牌适配×40%+内容适配×30%+转化适配×30%-风险扣分；适配分≥70且合规红线=否才进入分配", "适配通过与剔除合计=渠道总数"],
    ["受众匹配", "受众匹配分=Σ(受众层战略权重×渠道层覆盖率)/100；五人众层权重合计100", "每个渠道保留2位小数"],
    ["加权分配", "分配权重分=适配分×受众匹配分/100；剔除渠道权重为0；初始预算=总预算×渠道权重/合格渠道权重合计", "初始预算合计=总预算"],
    ["单渠道上限", "初始预算高于单渠道上限时，高出部分进入再分配池；等于上限为恰压线，不产生溢出", "最终预算不得高于上限"],
    ["再分配", "溢出预算按未触顶且仍有容量渠道的分配权重比例再分配；如二次触顶则重复同一规则", "再分配合计=溢出预算"],
    ["舍入闭合", "最终预算按Decimal+ROUND_HALF_UP保留2位；本题要求分配合计与总预算勾稽差为0.00", "预算压线率=100.000000%"],
], [18, 100, 46])
sheet_table(wb, "KPI规则", f"{ENTITY} · 触达、GMV与KPI可达性规则", ["规则", "口径", "判定"], [
    ["触达测算", "理论毛触达=预算/千人触达成本×1000；库存后触达=min(理论毛触达,年度可达库存)", "目标受众触达=库存后触达×受众匹配分/100"],
    ["唯一触达", "唯一目标受众触达=目标受众触达×增量唯一系数", "年度硬目标28000000人"],
    ["GMV测算", "预期订单=目标受众触达×归因转化率；归因GMV=预期订单×客单价", "金额保留2位"],
    ["渠道KPI", "适配通过且目标受众触达、归因ROI均达门槛时维持主投或辅投；任一不达即降级观察", "降级观察渠道只计触达，不计GMV硬指标"],
    ["总体KPI", "唯一目标受众触达合计须≥28000000；非降级渠道归因GMV合计须≥21000000.00", "两项同时成立为总体可达"],
], [18, 100, 46])
wb.save(os.path.join(ATT, "附件01_年度传播任务书与分配规则.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "渠道适配输入", f"{ENTITY} · 渠道适配评分与预算约束输入", ["渠道ID", "渠道名称", "品牌适配", "内容适配", "转化适配", "风险扣分", "合规红线", "单渠道上限", "渠道角色", "通过时应达层级"],
    [[c["id"], c["name"], c["brand"], c["content"], c["conversion"], c["penalty"], c["redline"], float(c["cap"]), c["role"], c["pass_tier"]] for c in CHANNEL_INPUT],
    [12, 24, 12, 12, 12, 12, 12, 16, 18, 18], {3: INT, 4: INT, 5: INT, 6: INT, 8: NUM2},
    ["本表只给原始评分、合规标记与上限，不预置适配分、分配权重或最终预算。"])
sheet_table(wb, "字段口径", f"{ENTITY} · 适配输入字段口径", ["字段", "说明"], [
    ["品牌适配", "渠道人群、内容语境与棉朵BloomBaby母婴品牌调性的匹配程度，0-100"],
    ["内容适配", "渠道内容形态承载成分安全、育儿知识、使用场景表达的适配程度，0-100"],
    ["转化适配", "渠道从触达到加购、成交或私域留资的链路完整度，0-100"],
    ["风险扣分", "媒介环境、舆情或执行复杂度扣分；合规红线另设一票剔除"],
    ["单渠道上限", "年度预算角度任一渠道可承受的最高投入；为财务审批的分位金额，允许精确到0.01元，不得自行取整，最终预算不得突破"],
], [22, 110])
wb.save(os.path.join(ATT, "附件02_渠道适配与预算约束.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "目标受众分层", f"{ENTITY} · 目标受众分层与战略权重", ["受众层ID", "受众层", "全国可触达规模", "战略权重"],
    [[sid, name, pop, float(weight)] for sid, name, pop, weight in SEGMENTS],
    [12, 28, 18, 14], {3: INT, 4: NUM2},
    ["战略权重为百分比数值，合计100；规模用于判断市场容量，不直接作为分配权重。"])
coverage_rows = [[c["id"], c["name"]] + c["coverage"] for c in CHANNEL_INPUT]
sheet_table(wb, "渠道覆盖矩阵", f"{ENTITY} · 渠道×受众层覆盖率矩阵", ["渠道ID", "渠道名称", "S1覆盖率", "S2覆盖率", "S3覆盖率", "S4覆盖率", "S5覆盖率"],
    coverage_rows, [12, 24, 12, 12, 12, 12, 12], {3: NUM2, 4: NUM2, 5: NUM2, 6: NUM2, 7: NUM2},
    ["覆盖率表示渠道在该受众层内可形成的有效触达比例，单位为百分比数值；受众匹配分须在交付物中复算。"])
sheet_table(wb, "受众口径", f"{ENTITY} · 受众分层口径", ["项目", "说明"], [
    ["S1备孕/孕期家庭", "关注孕期营养、待产包、新生儿安全与喂养准备"],
    ["S2 0-1岁新手父母", "纸尿裤、喂养、洗护高频刚需，是年度传播最高优先级"],
    ["S3 1-3岁成长家庭", "关注拉拉裤、辅食、出行与早教场景"],
    ["S4 3-6岁亲子家庭", "关注玩具、床品、出行与入园准备"],
    ["S5祖辈协同照护者", "影响购买决策与线下触点接受度，需用简明安全证据触达"],
], [24, 112])
wb.save(os.path.join(ATT, "附件03_目标受众分层与渠道覆盖.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "媒介成本转化基准", f"{ENTITY} · 渠道成本、库存、转化与KPI门槛", ["渠道ID", "渠道名称", "千人触达成本", "年度可达库存", "增量唯一系数", "归因转化率", "客单价", "最低目标受众触达", "ROI门槛"],
    [[c["id"], c["name"], float(c["cpm"]), c["inventory"], float(c["unique_factor"]), float(c["conv_rate"]), float(c["aov"]), c["min_reach"], float(c["roi_floor"])] for c in CHANNEL_INPUT],
    [12, 24, 16, 16, 16, 14, 12, 20, 12], {3: NUM2, 4: INT, 5: '0.00', 6: '0.0000', 7: NUM2, 8: INT, 9: NUM2},
    ["千人触达成本用于统一不同媒介形态；归因转化率为年度品牌传播可归因口径，不是即时效果广告ROI。"])
sheet_table(wb, "测算口径", f"{ENTITY} · 触达与GMV测算口径", ["字段", "说明"], [
    ["年度可达库存", "渠道在年度内可触达的去重前人群库存，尚未按品牌目标受众匹配折减；理论触达超过库存时按库存封顶，超出部分只形成频次加深，不计新增唯一触达"],
    ["增量唯一系数", "扣除跨渠道重叠后，某渠道对年度唯一触达的增量贡献比例"],
    ["归因转化率", "目标受众触达后90天内可归因订单转化率"],
    ["最低目标受众触达", "渠道维持年度层级的最低触达要求"],
    ["ROI门槛", "归因GMV/最终预算的最低要求；不达标即降级观察"],
], [24, 112])
wb.save(os.path.join(ATT, "附件04_媒介成本库存与转化基准.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "总体KPI目标", f"{ENTITY} · 年度总体KPI目标", ["指标", "目标值", "口径"], [
    ["唯一目标受众触达", REACH_TARGET, "所有适配通过渠道的唯一目标受众触达合计；降级观察渠道仍可计触达"],
    ["归因GMV硬指标", float(GMV_TARGET), "只汇总KPI状态为达标主投或达标辅投的渠道；降级观察渠道不计入"],
    ["预算勾稽差", 0, "最终预算合计-年度总预算；必须等于0.00"],
    ["上限违规数", 0, "任一渠道最终预算不得高于单渠道上限"],
], [24, 18, 100], {2: NUM2})
sheet_table(wb, "边界校验矩阵", f"{ENTITY} · 分配与KPI边界校验矩阵", ["边界类型", "触发条件", "正确处理", "禁止处理"], [
    ["单渠道上限触顶", "任一渠道初始预算>单渠道上限", "该渠道按上限封存，高出部分进入再分配池", "禁止直接保留超上限预算"],
    ["预算恰压线", "最终预算合计=年度总预算，或最终预算=单渠道上限", "等于上限按含边界放行；总预算勾稽差必须为0.00，预算压线率100.000000%", "禁止把等于上限误判为超限，也禁止用四舍五入尾差掩盖未分配或超分配"],
    ["KPI不可达降级", "适配通过渠道的触达或ROI任一不达门槛", "渠道降级观察；只计触达，不计GMV硬指标", "禁止为了达成GMV硬目标仍按达标渠道计入"],
    ["渠道适配剔除", "合规红线=是或适配分<70", "分配权重为0，最终预算为0", "禁止保留象征性测试预算"],
], [22, 52, 66, 56])
sheet_table(wb, "监测节奏", f"{ENTITY} · 年度监测节奏", ["监测项", "频率", "责任岗位", "动作"], [
    ["预算消耗与上限利用率", "月度", "媒介策划专员", "超过月度计划或接近年度上限时冻结加量"],
    ["目标受众触达", "月度", "传播策略专员", "低于进度时检查库存、素材与人群包"],
    ["归因ROI", "月度", "增长运营经理", "连续两期低于门槛时启动降级复核"],
    ["合规红线", "实时", "品牌营销经理", "命中红线即暂停投放并移出分配池"],
], [28, 12, 18, 78])
wb.save(os.path.join(ATT, "附件05_KPI目标与边界校验矩阵.xlsx"))

# ---------- deliverable ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "分配结论总览"
ws.cell(1, 1, f"{ENTITY} · {PLAN_YEAR}年度品牌传播渠道预算分配报告").font = TF; ws.merge_cells("A1:F1")
for row, label, val, fmt in [
    (3, "规划年度", PLAN_YEAR, INT), (4, "年度总预算", float(TOTAL_BUDGET), NUM2),
    (5, "唯一目标受众触达目标", REACH_TARGET, INT), (6, "归因GMV硬目标", float(GMV_TARGET), NUM2),
    (7, "渠道适配门槛", float(ADAPT_THRESHOLD), NUM2), (8, "渠道总数", len(CHANNEL_INPUT), INT)]:
    put(ws, row, 1, label, bold=True); put(ws, row, 2, val, fmt=fmt)
for j, h in enumerate(["模块", "结果", "依据"], 1): put(ws, 11, j, h, bold=True, fill=HDR)
overview = [
    ["参评渠道数", ("=COUNTA('预算加权分配'!A6:A13)", len(CHANNEL_INPUT)), "8个候选渠道"],
    ["适配通过渠道数", ("=SUM('预算加权分配'!C6:C13)", len(ELIGIBLE)), "适配分与合规双门槛"],
    ["适配剔除渠道数", ("=B12-B13", len(EXCLUDED)), "亲子垂媒内容合作剔除"],
    ["预算分配合计", ("=SUM('预算加权分配'!Q6:Q13)", float(ALLOCATED_TOTAL)), "七条合格渠道"],
    ["预算勾稽差", ("=ROUND(B15-B4,2)", 0.0), "预算恰压线"],
    ["首轮触顶渠道数", ("=COUNTIF('预算加权分配'!H6:H13,\"触顶\")", 1), "C02触发上限"],
    ["降级观察渠道数", ("=COUNTIF('KPI可达性判定'!K6:K13,\"降级观察\")", 1), "C05转化KPI不可达"],
    ["唯一目标受众触达", ("='KPI可达性判定'!B17", float(TOTALS["unique_reach"])), "跨渠道增量唯一口径"],
    ["触达目标达成率", ("=B19/B5", float(REACH_ATTAIN)), "目标28000000人"],
    ["硬指标归因GMV", ("='KPI可达性判定'!D18", float(TOTALS["hard_gmv"])), "剔除降级观察渠道"],
    ["GMV目标达成率", ("=B21/B6", float(GMV_ATTAIN)), "目标21000000.00"],
    ["硬GMV安全边际", ("=ROUND(B21-B6,2)", float(GMV_MARGIN)), "仅19733.10元"],
    ["全渠道归因GMV", ("='KPI可达性判定'!D17", float(TOTALS["gmv"])), "含降级观察渠道"],
]
for i, row in enumerate(overview, 12):
    for j, v in enumerate(row, 1):
        fmt = None
        if j == 2:
            if i in (15, 16, 21, 23, 24): fmt = NUM2
            elif i in (20, 22): fmt = PCT6
            elif i in (12, 13, 14, 17, 18, 19): fmt = INT
        put(ws, i, j, v, fmt=fmt)
put(ws, 27, 1, "渠道结果摘要", bold=True); ws.merge_cells("A27:F27")
for j, h in enumerate(["渠道ID", "渠道名称", "最终预算", "预算占比", "上限利用率", "KPI状态"], 1): put(ws, 28, j, h, bold=True, fill=HDR)
for idx, ch in enumerate(CHANNEL_INPUT):
    row = 29 + idx; src = 6 + idx
    vals = [
        (f"='预算加权分配'!A{src}", ch["id"]), (f"='预算加权分配'!B{src}", ch["name"]),
        (f"='预算加权分配'!Q{src}", float(ch["final_budget"])), (f"='预算加权分配'!R{src}", float(ch["budget_share"])),
        (f"='预算加权分配'!S{src}", float(ch["cap_utilization"])), (f"='KPI可达性判定'!K{src}", ch["kpi_status"]),
    ]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=NUM2 if j == 3 else PCT6 if j in (4, 5) else None)
autowidth(ws, [24, 24, 18, 16, 16, 18]); wrap_all(ws, 1)

# Audience and adaptation sheet
ws = wb.create_sheet("受众匹配测算")
ws.cell(1, 1, f"{ENTITY} · 受众匹配分与渠道适配评估").font = TF; ws.merge_cells("A1:P1")
for j, h in enumerate(["受众层ID", "受众层", "战略权重"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
for row, (sid, name, pop, weight) in enumerate(SEGMENTS, 4):
    put(ws, row, 1, sid); put(ws, row, 2, name); put(ws, row, 3, float(weight), fmt=NUM2)
put(ws, 9, 1, "权重合计", bold=True); put(ws, 9, 3, ("=SUM(C4:C8)", 100.0), fmt=NUM2, bold=True)
headers = ["渠道ID", "渠道名称", "S1覆盖率", "S2覆盖率", "S3覆盖率", "S4覆盖率", "S5覆盖率", "受众匹配分", "品牌适配", "内容适配", "转化适配", "风险扣分", "合规红线", "渠道适配分", "适配通过", "分配权重分"]
for j, h in enumerate(headers, 1): put(ws, 11, j, h, bold=True, fill=HDR)
for idx, ch in enumerate(CHANNEL_INPUT):
    row = 12 + idx
    vals = [ch["id"], ch["name"]] + ch["coverage"] + [
        (f"=ROUND(SUMPRODUCT($C$4:$C$8,C{row}:G{row})/100,2)", float(ch["audience_match"])),
        ch["brand"], ch["content"], ch["conversion"], ch["penalty"], ch["redline"],
        (f"=ROUND(I{row}*0.4+J{row}*0.3+K{row}*0.3-L{row},2)", float(ch["adaptation_score"])),
        (f"=IF(AND(N{row}>='分配结论总览'!$B$7,M{row}=\"否\"),1,0)", ch["eligible"]),
        (f"=IF(O{row}=1,ROUND(N{row}*H{row}/100,6),0)", float(ch["allocation_score"])),
    ]
    fmts = {3: NUM2, 4: NUM2, 5: NUM2, 6: NUM2, 7: NUM2, 8: NUM2, 9: INT, 10: INT, 11: INT, 12: INT, 14: NUM2, 15: INT, 16: NUM6}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 21, 1, "合格渠道权重合计", bold=True); put(ws, 21, 16, ("=SUM(P12:P19)", float(SCORE_SUM)), fmt=NUM6, bold=True)
put(ws, 22, 1, "渠道计数闭合", bold=True); put(ws, 22, 15, ("=SUM(O12:O19)", len(ELIGIBLE)), fmt=INT); put(ws, 22, 16, ("=COUNTA(A12:A19)-O22", len(EXCLUDED)), fmt=INT)
autowidth(ws, [12, 24, 12, 12, 12, 12, 12, 14, 12, 12, 12, 12, 12, 14, 12, 16]); wrap_all(ws, 1); ws.freeze_panes = "A12"

# Budget allocation sheet
ws = wb.create_sheet("预算加权分配")
ws.cell(1, 1, f"{ENTITY} · 受众匹配分加权分配与单渠道上限再分配").font = TF; ws.merge_cells("A1:U1")
put(ws, 3, 1, "适配权重合计", bold=True); put(ws, 3, 2, ("=SUM(D6:D13)", float(SCORE_SUM)), fmt=NUM6)
put(ws, 3, 3, "首轮溢出预算", bold=True); put(ws, 3, 4, ("=SUM(G6:G13)", float(EXCESS0)), fmt=NUM2)
put(ws, 3, 5, "首轮可容纳权重", bold=True); put(ws, 3, 6, ("=SUMIFS(D6:D13,H6:H13,\"未触顶\",C6:C13,1)", float(UNCAPPED_SCORE0)), fmt=NUM6)
put(ws, 4, 1, "二次溢出预算", bold=True); put(ws, 4, 2, ("=SUM(L6:L13)", float(EXCESS1)), fmt=NUM2)
put(ws, 4, 3, "二次可容纳权重", bold=True); put(ws, 4, 4, ("=SUMIFS(D6:D13,H6:H13,\"未触顶\",M6:M13,\"可容纳\")", float(REMAIN_SCORE1)), fmt=NUM6)
put(ws, 4, 5, "预算勾稽差", bold=True); put(ws, 4, 6, ("=ROUND(SUM(Q6:Q13)-'分配结论总览'!$B$4,2)", 0.0), fmt=NUM2)
headers = ["渠道ID", "渠道名称", "适配通过", "分配权重分", "单渠道上限", "初始比例分配", "首轮溢出额", "首轮状态", "上限后基数", "首轮再分配", "再分配后预算", "二次溢出额", "二次状态", "二次封顶基数", "二次再分配", "最终未圆整预算", "最终预算", "预算占比", "上限利用率", "上限校验", "边界说明"]
for j, h in enumerate(headers, 1): put(ws, 5, j, h, bold=True, fill=HDR)
for idx, ch in enumerate(CHANNEL_INPUT):
    row = 6 + idx; ar = 12 + idx
    edge = "C02首轮触顶，溢出进入再分配" if ch["id"] == "C02" else "C07再分配后恰压上限，按含边界规则放行" if ch["id"] == "C07" else "剔除渠道预算为0" if not ch["eligible"] else "未触顶，承接再分配"
    vals = [
        ch["id"], ch["name"],
        (f"='受众匹配测算'!O{ar}", ch["eligible"]), (f"='受众匹配测算'!P{ar}", float(ch["allocation_score"])), float(ch["cap"]),
        (f"=IF(C{row}=1,'分配结论总览'!$B$4*D{row}/$B$3,0)", float(ch["initial_alloc"])),
        (f"=IF(C{row}=1,MAX(F{row}-E{row},0),0)", float(ch["overflow0"])),
        (f"=IF(C{row}=0,\"剔除\",IF(F{row}>E{row},\"触顶\",IF(F{row}=E{row},\"恰压线\",\"未触顶\")))", ch["cap_status0"]),
        (f"=IF(C{row}=0,0,MIN(F{row},E{row}))", float(ch["base_after_cap"])),
        (f"=IF(AND(C{row}=1,H{row}=\"未触顶\"),$D$3*D{row}/MAX($F$3,1),0)", float(ch["redist1"])),
        (f"=I{row}+J{row}", float(ch["prelim1"])),
        (f"=IF(AND(C{row}=1,H{row}=\"未触顶\"),MAX(K{row}-E{row},0),0)", float(ch["overflow1"])),
        (f"=IF(C{row}=0,\"剔除\",IF(L{row}>0,\"二次触顶\",\"可容纳\"))", ch["cap_status1"]),
        (f"=IF(M{row}=\"二次触顶\",E{row},K{row})", float(ch["base_after_cap2"])),
        (f"=IF(AND(C{row}=1,H{row}=\"未触顶\",M{row}=\"可容纳\"),$B$4*D{row}/MAX($D$4,1),0)", float(ch["redist2"])),
        (f"=N{row}+O{row}", float(ch["pre_final"])),
        (f"=ROUND(P{row},2)", float(ch["final_budget"])),
        (f"=Q{row}/'分配结论总览'!$B$4", float(ch["budget_share"])),
        (f"=IF(E{row}=0,0,Q{row}/E{row})", float(ch["cap_utilization"])),
        (f"=IF(Q{row}<=E{row},\"通过\",\"失败\")", "通过"),
        edge,
    ]
    fmts = {3: INT, 4: NUM6, 5: NUM2, 6: NUM2, 7: NUM2, 9: NUM2, 10: NUM2, 11: NUM2, 12: NUM2, 14: NUM2, 15: NUM2, 16: NUM2, 17: NUM2, 18: PCT6, 19: PCT6}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 15, 1, "合计", bold=True)
for col, val in [(6, float(sum((c['initial_alloc'] for c in CHANNEL_INPUT), Decimal(0)))), (7, float(EXCESS0)), (9, float(sum((c['base_after_cap'] for c in CHANNEL_INPUT), Decimal(0)))), (10, float(EXCESS0)), (11, float(TOTAL_BUDGET)), (12, float(EXCESS1)), (14, float(TOTAL_BUDGET)), (15, 0.0), (16, float(TOTAL_BUDGET)), (17, float(ALLOCATED_TOTAL))]:
    L = get_column_letter(col); put(ws, 15, col, (f"=SUM({L}6:{L}13)", val), fmt=NUM2, bold=True)
put(ws, 15, 18, ("=SUM(R6:R13)", 1.0), fmt=PCT6, bold=True)
autowidth(ws, [12, 24, 12, 16, 16, 16, 16, 12, 16, 16, 16, 16, 12, 16, 16, 18, 16, 14, 14, 12, 34]); wrap_all(ws, 1); ws.freeze_panes = "A6"

# Reach and GMV sheet
ws = wb.create_sheet("触达GMV测算")
ws.cell(1, 1, f"{ENTITY} · 渠道组合触达、订单与归因GMV测算").font = TF; ws.merge_cells("A1:U1")
headers = ["渠道ID", "渠道名称", "最终预算", "适配通过", "千人触达成本", "理论毛触达", "年度可达库存", "库存后触达", "受众匹配分", "目标受众触达", "增量唯一系数", "唯一目标受众触达", "归因转化率", "预期订单", "客单价", "归因GMV", "归因ROI", "最低目标受众触达", "ROI门槛", "触达达标", "ROI达标"]
for j, h in enumerate(headers, 1): put(ws, 4, j, h, bold=True, fill=HDR)
for idx, ch in enumerate(CHANNEL_INPUT):
    row = 6 + idx; br = 6 + idx; ar = 12 + idx
    vals = [
        (f"='预算加权分配'!A{br}", ch["id"]), (f"='预算加权分配'!B{br}", ch["name"]),
        (f"='预算加权分配'!Q{br}", float(ch["final_budget"])), (f"='预算加权分配'!C{br}", ch["eligible"]), float(ch["cpm"]),
        (f"=IF(C{row}=0,0,ROUND(C{row}/E{row}*1000,0))", float(ch["gross_reach"])), ch["inventory"],
        (f"=MIN(F{row},G{row})", float(ch["capped_reach"])), (f"='受众匹配测算'!H{ar}", float(ch["audience_match"])),
        (f"=IF(D{row}=1,ROUND(H{row}*I{row}/100,0),0)", float(ch["target_reach"])), float(ch["unique_factor"]),
        (f"=ROUND(J{row}*K{row},0)", float(ch["unique_reach"])), float(ch["conv_rate"]),
        (f"=ROUND(J{row}*M{row},2)", float(ch["orders"])), float(ch["aov"]),
        (f"=ROUND(N{row}*O{row},2)", float(ch["gmv"])), (f"=IF(C{row}=0,0,ROUND(P{row}/MAX(C{row},1),4))", float(ch["roi"])),
        ch["min_reach"], float(ch["roi_floor"]),
        (f"=IF(AND(D{row}=1,J{row}>=R{row}),1,0)", ch["reach_ok"]), (f"=IF(AND(D{row}=1,Q{row}>=S{row}),1,0)", ch["roi_ok"]),
    ]
    fmts = {3: NUM2, 4: INT, 5: NUM2, 6: INT, 7: INT, 8: INT, 9: NUM2, 10: INT, 11: '0.00', 12: INT, 13: '0.0000', 14: NUM2, 15: NUM2, 16: NUM2, 17: NUM4, 18: INT, 19: NUM2, 20: INT, 21: INT}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 15, 1, "合计", bold=True)
for col, val in [(6, float(TOTALS['gross_reach'])), (8, float(TOTALS['capped_reach'])), (10, float(TOTALS['target_reach'])), (12, float(TOTALS['unique_reach'])), (14, float(TOTALS['orders'])), (16, float(TOTALS['gmv']))]:
    L = get_column_letter(col); put(ws, 15, col, (f"=SUM({L}6:{L}13)", val), fmt=INT if col in (6, 8, 10, 12) else NUM2, bold=True)
put(ws, 17, 1, "库存后触达为正渠道数", bold=True); put(ws, 17, 2, ("=COUNTIF(H6:H13,\">0\")", 7), fmt=INT)
autowidth(ws, [12, 24, 16, 12, 16, 16, 16, 16, 14, 18, 16, 20, 14, 14, 12, 16, 12, 20, 12, 12, 12]); wrap_all(ws, 1); ws.freeze_panes = "A6"

# KPI sheet
ws = wb.create_sheet("KPI可达性判定")
ws.cell(1, 1, f"{ENTITY} · 渠道KPI可达性与总体目标判定").font = TF; ws.merge_cells("A1:N1")
headers = ["渠道ID", "渠道名称", "适配通过", "目标受众触达", "最低触达目标", "触达达标", "归因ROI", "ROI门槛", "ROI达标", "通过时应达层级", "KPI状态", "硬指标GMV", "判定原因", "监测动作"]
for j, h in enumerate(headers, 1): put(ws, 4, j, h, bold=True, fill=HDR)
for idx, ch in enumerate(CHANNEL_INPUT):
    row = 6 + idx; sr = 6 + idx
    action = "暂停加量，先验证社区转化链路" if ch["id"] == "C05" else "移出年度分配池" if not ch["eligible"] else "按月监测，达标后维持季度节奏"
    reason_formula = (f"=IF(K{row}=\"降级观察\",IF(F{row}=0,\"目标受众触达未达下限\",\"归因ROI低于门槛\"),IF(K{row}=\"适配剔除\",\"合规红线或适配分低于门槛\",\"触达与ROI均达门槛\"))")
    vals = [
        (f"='触达GMV测算'!A{sr}", ch["id"]), (f"='触达GMV测算'!B{sr}", ch["name"]), (f"='触达GMV测算'!D{sr}", ch["eligible"]),
        (f"='触达GMV测算'!J{sr}", float(ch["target_reach"])), (f"='触达GMV测算'!R{sr}", ch["min_reach"]), (f"='触达GMV测算'!T{sr}", ch["reach_ok"]),
        (f"='触达GMV测算'!Q{sr}", float(ch["roi"])), (f"='触达GMV测算'!S{sr}", float(ch["roi_floor"])), (f"='触达GMV测算'!U{sr}", ch["roi_ok"]),
        ch["pass_tier"],
        (f"=IF(C{row}=0,\"适配剔除\",IF(AND(F{row}=1,I{row}=1),J{row},\"降级观察\"))", ch["kpi_status"]),
        (f"=IF(OR(K{row}=\"达标主投\",K{row}=\"达标辅投\"),'触达GMV测算'!P{sr},0)", float(ch["hard_gmv"])),
        (reason_formula, ch["kpi_reason"]), action,
    ]
    fmts = {3: INT, 4: INT, 5: INT, 6: INT, 7: NUM4, 8: NUM2, 9: INT, 12: NUM2}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 16, 1, "总体KPI判定", bold=True); ws.merge_cells("A16:N16")
summary_items = [
    (17, 1, "唯一目标受众触达合计", 2, ("=SUM('触达GMV测算'!L6:L13)", float(TOTALS["unique_reach"])), INT),
    (18, 1, "触达目标", 2, ("='分配结论总览'!$B$5", float(REACH_TARGET)), INT),
    (19, 1, "触达达成率", 2, ("=B17/B18", float(REACH_ATTAIN)), PCT6),
    (20, 1, "触达安全边际", 2, ("=B17-B18", float(REACH_MARGIN)), INT),
    (17, 3, "全渠道归因GMV", 4, ("=SUM('触达GMV测算'!P6:P13)", float(TOTALS["gmv"])), NUM2),
    (18, 3, "硬指标归因GMV", 4, ("=SUM(L6:L13)", float(TOTALS["hard_gmv"])), NUM2),
    (19, 3, "归因GMV硬目标", 4, ("='分配结论总览'!$B$6", float(GMV_TARGET)), NUM2),
    (20, 3, "硬GMV达成率", 4, ("=D18/D19", float(GMV_ATTAIN)), PCT6),
    (21, 3, "硬GMV安全边际", 4, ("=ROUND(D18-D19,2)", float(GMV_MARGIN)), NUM2),
]
for r, lc, label, vc, val, fmt in summary_items:
    put(ws, r, lc, label, bold=True); put(ws, r, vc, val, fmt=fmt)
put(ws, 22, 1, "总体结论", bold=True); put(ws, 22, 2, ("=IF(AND(B17>=B18,D18>=D19),\"总体可达\",\"总体不可达\")", OVERALL_KPI))
put(ws, 24, 1, "状态分布", bold=True); ws.merge_cells("A24:D24")
for j, h in enumerate(["KPI状态", "数量", "占比", "渠道"], 1): put(ws, 25, j, h, bold=True, fill=HDR)
status_order = ["达标主投", "达标辅投", "降级观察", "适配剔除"]
for row, st in enumerate(status_order, 26):
    ids = "、".join(c["id"] for c in CHANNEL_INPUT if c["kpi_status"] == st)
    vals = [st, (f"=COUNTIF($K$6:$K$13,A{row})", STATUS_CNT[st]), (f"=B{row}/8", STATUS_CNT[st] / 8), ids]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=PCT6 if j == 3 else INT if j == 2 else None)
put(ws, 30, 1, "合计", bold=True); put(ws, 30, 2, ("=SUM(B26:B29)", 8), fmt=INT, bold=True); put(ws, 30, 3, ("=SUM(C26:C29)", 1.0), fmt=PCT6, bold=True)
autowidth(ws, [12, 24, 12, 18, 18, 12, 12, 12, 12, 18, 16, 16, 36, 42]); wrap_all(ws, 1); ws.freeze_panes = "A6"

# Reconciliation and boundary validation sheet
ws = wb.create_sheet("勾稽与边界校验")
ws.cell(1, 1, f"{ENTITY} · 计数、预算、上限与KPI勾稽校验").font = TF; ws.merge_cells("A1:F1")
for j, h in enumerate(["校验项", "左侧值", "右侧值", "差异", "结果", "边界解释"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
checks = [
    ("预算分配合计", "=SUM('预算加权分配'!Q6:Q13)", float(ALLOCATED_TOTAL), "='分配结论总览'!$B$4", float(TOTAL_BUDGET), "预算恰压线，分配合计=总预算"),
    ("渠道计数闭合", "=COUNTIF('受众匹配测算'!O12:O19,1)+COUNTIF('受众匹配测算'!O12:O19,0)", 8.0, "='分配结论总览'!$B$8", 8.0, "适配通过+适配剔除=8"),
    ("首轮触顶计数", "=COUNTIF('预算加权分配'!H6:H13,\"触顶\")", 1.0, "=1", 1.0, "仅C02首轮超过上限"),
    ("C02触顶命中", "=COUNTIFS('预算加权分配'!A6:A13,\"C02\",'预算加权分配'!H6:H13,\"触顶\")", 1.0, "=1", 1.0, "上限触顶渠道定位"),
    ("首轮再分配闭合", "=ROUND(SUM('预算加权分配'!J6:J13),2)", round(float(EXCESS0), 2), "=ROUND('预算加权分配'!D3,2)", round(float(EXCESS0), 2), "再分配合计=溢出预算"),
    ("二次溢出为零", "=ROUND(SUM('预算加权分配'!L6:L13),2)", 0.0, "=0", 0.0, "首轮再分配后无二次触顶"),
    ("上限违规数", "=COUNTIF('预算加权分配'!T6:T13,\"失败\")", 0.0, "=0", 0.0, "最终预算均不超上限"),
    ("C07恰压线上限", "=COUNTIFS('预算加权分配'!A6:A13,\"C07\",'预算加权分配'!Q6:Q13,1555491.59)", 1.0, "=1", 1.0, "最终预算=上限，含边界放行"),
    ("降级观察计数", "=COUNTIF('KPI可达性判定'!K6:K13,\"降级观察\")", 1.0, "=1", 1.0, "KPI不可达渠道降级"),
    ("C05降级命中", "=COUNTIFS('KPI可达性判定'!A6:A13,\"C05\",'KPI可达性判定'!K6:K13,\"降级观察\")", 1.0, "=1", 1.0, "电梯媒体ROI低于门槛"),
    ("适配剔除计数", "=COUNTIF('KPI可达性判定'!K6:K13,\"适配剔除\")", 1.0, "=1", 1.0, "C08合规红线剔除"),
    ("硬GMV桥接", "=ROUND('KPI可达性判定'!D18+'触达GMV测算'!P10,2)", float(TOTALS["gmv"]), "='KPI可达性判定'!D17", float(TOTALS["gmv"]), "硬指标GMV+C05降级GMV=全渠道GMV"),
    ("硬GMV安全边际", "='KPI可达性判定'!D21", float(GMV_MARGIN), "=19733.10", float(GMV_MARGIN), "硬目标仅高出19733.10元"),
    ("触达安全边际", "='KPI可达性判定'!B20", float(REACH_MARGIN), "=2120215", float(REACH_MARGIN), "触达目标高出2120215人"),
]
for row, (name, lf, lv, rf, rv, note) in enumerate(checks, 4):
    put(ws, row, 1, name); put(ws, row, 2, (lf, lv), fmt=NUM2); put(ws, row, 3, (rf, rv), fmt=NUM2)
    put(ws, row, 4, (f"=ROUND(B{row}-C{row},2)", 0.0), fmt=NUM2)
    put(ws, row, 5, (f"=IF(ABS(D{row})<0.005,\"通过\",\"失败\")", "通过")); put(ws, row, 6, note)
put(ws, 19, 1, "边界判例复核", bold=True); ws.merge_cells("A19:F19")
for j, h in enumerate(["边界类型", "实际对象", "触发事实", "处理结果", "复核位置", "结论"], 1): put(ws, 20, j, h, bold=True, fill=HDR)
boundary_rows = [
    ["单渠道上限触顶再分配", "C02抖音短视频与直播", "初始比例分配高于2000000.00上限", "封存上限并将溢出额按未触顶渠道权重再分配", "预算加权分配H/J列", "通过"],
    ["预算恰压线", "C07京东母婴频道+年度总预算", "C07最终预算1555491.59=上限；七条合格渠道合计12000000.00", "含边界放行，勾稽差0.00，总预算压线率100.000000%", "预算加权分配Q/S列/F4", "通过"],
    ["KPI不可达渠道降级", "C05电梯媒体社区框架", "触达达门槛但归因ROI低于1.00", "降级观察；不计入GMV硬指标", "KPI可达性判定K/L列", "通过"],
    ["适配剔除", "C08亲子垂媒内容合作", "合规红线=是且适配分低于70", "权重和预算均为0", "受众匹配测算O/P列", "通过"],
]
for row, vals in enumerate(boundary_rows, 21):
    for j, v in enumerate(vals, 1): put(ws, row, j, v)
autowidth(ws, [28, 20, 20, 14, 12, 70]); wrap_all(ws, 1)

# Execution monitoring sheet
ws = wb.create_sheet("执行节奏与监测")
ws.cell(1, 1, f"{ENTITY} · 年度传播执行节奏与监测队列").font = TF; ws.merge_cells("A1:J1")
headers = ["渠道ID", "渠道名称", "最终预算", "预算占比", "渠道角色", "KPI状态", "主责岗位", "月度监测指标", "预警阈值", "执行动作"]
for j, h in enumerate(headers, 1): put(ws, 3, j, h, bold=True, fill=HDR)
monitor_metric = {"C01": "目标受众触达、收藏率、种草搜索指数", "C02": "目标受众触达、直播间转化、归因ROI", "C03": "私域新增、活跃、复购订单", "C04": "门店触达、试用转化、陈列合规", "C05": "社区触达、扫码留资、归因ROI", "C06": "站内搜索、加购、归因GMV", "C07": "频道触达、转化、归因GMV", "C08": "不执行"}
for idx, ch in enumerate(CHANNEL_INPUT):
    row = 4 + idx; br = 6 + idx
    warn = "ROI连续两期<门槛" if ch["id"] == "C05" else "预算利用率>95%或KPI低于进度" if ch["eligible"] else "不适用"
    action = "降级观察，预算不加码，先补转化链路" if ch["id"] == "C05" else "不进入年度执行" if not ch["eligible"] else "按季度节奏执行并月度复核"
    vals = [
        (f"='预算加权分配'!A{br}", ch["id"]), (f"='预算加权分配'!B{br}", ch["name"]), (f"='预算加权分配'!Q{br}", float(ch["final_budget"])),
        (f"='预算加权分配'!R{br}", float(ch["budget_share"])), ch["role"], (f"='KPI可达性判定'!K{br}", ch["kpi_status"]),
        ch["owner"], monitor_metric[ch["id"]], warn, action,
    ]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=NUM2 if j == 3 else PCT6 if j == 4 else None)
put(ws, 14, 1, "月度复核原则", bold=True); ws.merge_cells("A14:J14")
put(ws, 15, 1, "预算接近上限时先冻结加量；KPI降级渠道不得用触达成绩替代GMV硬指标；总体硬GMV安全边际仅19733.10元，月度偏差须当周纠偏。")
ws.merge_cells("A15:J15")
autowidth(ws, [12, 24, 16, 14, 18, 16, 18, 44, 34, 46]); wrap_all(ws, 1)

# Method notes and source snapshots
ws = wb.create_sheet("口径说明")
ws.cell(1, 1, f"{ENTITY} · 口径说明与源数据快照").font = TF; ws.merge_cells("A1:K1")
for j, h in enumerate(["规则", "说明"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
notes = [
    ("分配顺序", "渠道适配剔除→受众匹配分加权→单渠道上限封存→溢出预算再分配→金额分位舍入→勾稽闭合"),
    ("受众匹配", "受众匹配分=Σ(受众层战略权重×渠道覆盖率)/100，五人众层权重合计100"),
    ("渠道适配", "适配分=品牌适配×40%+内容适配×30%+转化适配×30%-风险扣分；门槛70且合规红线必须为否"),
    ("上限规则", "初始预算>上限为触顶；高出部分进入再分配池；本题C02触发，二次溢出为0"),
    ("触达GMV", "理论毛触达按CPM折算，库存封顶后乘受众匹配分；超出库存部分只形成频次加深，不计新增唯一触达；GMV=目标受众触达×归因转化率×客单价"),
    ("KPI降级", "适配通过渠道触达或ROI任一不达门槛即降级观察；降级渠道只计触达，不计GMV硬指标"),
    ("硬指标", "归因GMV硬指标只汇总达标主投和达标辅投渠道；本题硬GMV安全边际为19733.10元"),
    ("精度", "金额Decimal+ROUND_HALF_UP保留2位，百分比格式0.000000%，ROI保留4位"),
    ("平台能力选项数量/顺序以领取时为准", "按form_extra.json索引核对"),
]
for row, (a, b) in enumerate(notes, 4): put(ws, row, 1, a); put(ws, row, 2, b)
ws.cell(15, 1, "渠道输入快照（附件02/04合并只读镜像）").font = TF; ws.merge_cells("A15:K15")
snap_headers = ["渠道ID", "渠道名称", "单渠道上限", "千人触达成本", "年度可达库存", "增量唯一系数", "归因转化率", "客单价", "最低触达", "ROI门槛", "角色"]
for j, h in enumerate(snap_headers, 1): put(ws, 16, j, h, bold=True, fill=HDR)
for row, ch in enumerate(CHANNEL_INPUT, 17):
    vals = [ch["id"], ch["name"], float(ch["cap"]), float(ch["cpm"]), ch["inventory"], float(ch["unique_factor"]), float(ch["conv_rate"]), float(ch["aov"]), ch["min_reach"], float(ch["roi_floor"]), ch["role"]]
    fmts = {3: NUM2, 4: NUM2, 5: INT, 6: '0.00', 7: '0.0000', 8: NUM2, 9: INT, 10: NUM2}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
ws.cell(27, 1, "受众层快照（附件03只读镜像）").font = TF; ws.merge_cells("A27:D27")
for j, h in enumerate(["受众层ID", "受众层", "规模", "战略权重"], 1): put(ws, 28, j, h, bold=True, fill=HDR)
for row, (sid, name, pop, weight) in enumerate(SEGMENTS, 29):
    for j, v in enumerate([sid, name, pop, float(weight)], 1): put(ws, row, j, v, fmt=INT if j == 3 else NUM2 if j == 4 else None)
autowidth(ws, [24, 32, 16, 16, 18, 16, 14, 12, 14, 12, 18]); wrap_all(ws, 1)

# Save and independent readback validation
name = "年度品牌传播渠道预算分配报告.xlsx"; path = os.path.join(DEL, name); formula_count = len(EXPECT)
formula_semantics_max_error = validate_formula_semantics(wb)
save_cached(wb, path)
wv = openpyxl.load_workbook(path, data_only=True); wf = openpyxl.load_workbook(path, data_only=False)
actual_formulas = sum(1 for s in wf for row in s for c in row if c.data_type == "f")
assert actual_formulas == formula_count, (actual_formulas, formula_count)
errors = []
for (s, coord), exp in EXPECT.items():
    got = wv[s][coord].value
    if isinstance(got, datetime): got = float(to_excel(got.date()))
    elif isinstance(got, date): got = float(to_excel(got))
    ok = (got == exp) if isinstance(exp, str) else (got is not None and abs(float(got) - float(exp)) < 1e-8)
    if not ok: errors.append((s, coord, exp, got))
assert not errors, errors[:10]
# Recompute central decisions from read-back evidence.
budget_ws = wv["预算加权分配"]
assert round(sum(float(budget_ws.cell(r, 17).value or 0) for r in range(6, 14)), 2) == float(TOTAL_BUDGET)
assert sum(1 for r in range(6, 14) if budget_ws.cell(r, 8).value == "触顶") == 1
assert all(float(budget_ws.cell(r, 17).value or 0) <= float(budget_ws.cell(r, 5).value or 0) for r in range(6, 14))
kpi_ws = wv["KPI可达性判定"]
assert [kpi_ws.cell(r, 1).value for r in range(6, 14) if kpi_ws.cell(r, 11).value == "降级观察"] == ["C05"]
assert round(float(kpi_ws["D18"].value), 2) == float(TOTALS["hard_gmv"])
# XML cache presence.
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
TODAY = date.today().isoformat()
ids_by_status = {st: "、".join(c["id"] for c in CHANNEL_INPUT if c["kpi_status"] == st) for st in status_order}
alloc_pct = {c["id"]: pct6(c["budget_share"]) for c in CHANNEL_INPUT}
cap_util_pct = {c["id"]: pct6(c["cap_utilization"]) for c in CHANNEL_INPUT}
result_by_id = {c["id"]: c for c in CHANNEL_INPUT}
CLOSURE_DIFFS = {
    "budget_total": float(ALLOCATED_TOTAL - TOTAL_BUDGET),
    "channel_count": len(ELIGIBLE) + len(EXCLUDED) - len(CHANNEL_INPUT),
    "first_redistribution": float(sum((c["redist1"] for c in CHANNEL_INPUT), Decimal(0)) - EXCESS0),
    "second_overflow": float(EXCESS1),
    "hard_gmv_bridge": float(TOTALS["hard_gmv"] + result_by_id["C05"]["gmv"] - TOTALS["gmv"]),
    "status_count": sum(STATUS_CNT.values()) - len(CHANNEL_INPUT),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()), CLOSURE_DIFFS

stats_core = {
    "channel_total": len(CHANNEL_INPUT), "eligible_channel_count": len(ELIGIBLE), "excluded_channel_count": len(EXCLUDED),
    "total_budget": float(TOTAL_BUDGET), "allocated_total": float(ALLOCATED_TOTAL), "budget_closure_diff": float(ROUNDING_DIFF),
    "allocation_score_sum": float(SCORE_SUM), "first_cap_hit_ids": CAP_HIT0, "cap_pressure_ids": CAP_PRESSURE_IDS, "first_overflow_amount": float(EXCESS0),
    "first_redistribution_total": float(sum((c["redist1"] for c in CHANNEL_INPUT), Decimal(0))), "second_overflow_amount": float(EXCESS1),
    "final_allocations": {c["id"]: float(c["final_budget"]) for c in CHANNEL_INPUT},
    "final_allocation_pct6": alloc_pct, "cap_utilization_pct6": cap_util_pct,
    "audience_match_scores": {c["id"]: float(c["audience_match"]) for c in CHANNEL_INPUT},
    "adaptation_scores": {c["id"]: float(c["adaptation_score"]) for c in CHANNEL_INPUT},
    "allocation_scores": {c["id"]: float(c["allocation_score"]) for c in CHANNEL_INPUT},
    "gross_reach_total": int(TOTALS["gross_reach"]), "capped_reach_total": int(TOTALS["capped_reach"]),
    "target_reach_total": int(TOTALS["target_reach"]), "unique_target_reach_total": int(TOTALS["unique_reach"]),
    "orders_total": float(TOTALS["orders"]), "gmv_total": float(TOTALS["gmv"]), "hard_gmv_total": float(TOTALS["hard_gmv"]),
    "reach_target": REACH_TARGET, "gmv_target": float(GMV_TARGET), "reach_margin": int(REACH_MARGIN), "hard_gmv_margin": float(GMV_MARGIN),
    "reach_attainment_pct6": pct6(REACH_ATTAIN), "hard_gmv_attainment_pct6": pct6(GMV_ATTAIN), "all_gmv_attainment_pct6": pct6(ALL_GMV_ATTAIN),
    "kpi_status_counts": dict(STATUS_CNT), "kpi_status_ids": ids_by_status,
    "degraded_channel_ids": [c["id"] for c in CHANNEL_INPUT if c["kpi_status"] == "降级观察"],
    "c05_roi": float(result_by_id["C05"]["roi"]), "c05_roi_floor": float(result_by_id["C05"]["roi_floor"]),
}

skill_desc = "品牌定位与传播规划工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖品牌定位与心智目标设定、传播渠道策略规划、预算结构与分配约束校验、渠道组合触达与转化测算、传播效果复盘的全链路管理。"
roles = "品牌营销经理、传播策略专员、媒介策划专员、增长运营经理、市场部经理"
ability_options = "品牌传播渠道规划 ||| 目标预算拆分与渠道适配 ||| 受众匹配分加权分配 ||| 单渠道上限与再分配校验 ||| 触达与GMV测算 ||| KPI可达性判定 [6/6]"

prompt = f"""你是{ENTITY}传播策略专员。{PLAN_DATE.isoformat()}启动{PLAN_YEAR}年度品牌传播规划，年度品牌传播总预算12000000.00元，需在小红书、抖音、微信私域、线下母婴连锁、电梯媒体、天猫、京东、亲子垂媒8个候选渠道中完成预算拆分，输出《年度品牌传播渠道预算分配报告.xlsx》，供年度媒介计划、渠道排期和KPI承诺使用。

现提供：附件01年度传播任务书与分配规则；附件02渠道适配与预算约束；附件03目标受众分层与渠道覆盖；附件04媒介成本库存与转化基准；附件05 KPI目标与边界校验矩阵。

请完成：①按品牌适配40%、内容适配30%、转化适配30%并扣除风险扣分计算渠道适配分，适配分低于70或合规红线为是的渠道直接剔除；②用五层目标受众战略权重×渠道覆盖率计算受众匹配分，再以适配分×受众匹配分/100形成分配权重；③按权重拆分12000000.00元总预算，执行单渠道上限封存、溢出预算再分配和二次触顶校验，最终金额用Decimal+ROUND_HALF_UP保留2位，预算勾稽差必须为0.00；④按CPM、年度可达库存、受众匹配分、增量唯一系数、归因转化率和客单价测算触达、订单与GMV；⑤按最低触达和ROI门槛判定渠道KPI状态，降级观察渠道只计触达、不计GMV硬指标；⑥核对唯一目标受众触达28000000人与归因GMV硬目标21000000.00元的可达性，并复核上限触顶、预算恰压线、KPI不可达降级和适配剔除边界。

注意：本题只做年度品牌传播预算分配与可达性判定，不执行媒介采买、不细化到月度和素材层排期。所有数字须可由附件01~05独立复算；百分比保留6位小数，金额保留2位，计数与预算勾稽必须闭合。"""

golden = f"""《年度品牌传播渠道预算分配报告》目标结论
（{ENTITY} · {PLAN_YEAR}年度品牌传播 · 总预算12000000.00元）

一、总体结论
8个候选渠道中7个通过适配、1个剔除；最终预算合计12000000.00元，预算勾稽差0.00，预算压线率100.000000%。最终分配为：小红书内容种草1946135.34元（16.217795%）、抖音短视频与直播2000000.00元（16.666667%）、微信私域社群运营1830087.61元（15.250730%）、线下母婴连锁陈列1559310.64元（12.994255%）、电梯媒体社区框架1427677.46元（11.897312%）、天猫品牌专区1681297.36元（14.010811%）、京东母婴频道1555491.59元（12.962430%）、亲子垂媒内容合作0.00元。

二、渠道适配与受众加权
受众匹配分分别为小红书72.85、抖音75.00、微信私域69.00、线下连锁66.10、电梯媒体62.90、天猫67.10、京东63.70、亲子垂媒65.80。渠道适配分分别为83.80、84.00、83.20、74.00、71.20、78.60、76.60、68.60。亲子垂媒因合规红线=是且适配分低于70剔除；其余7个渠道进入分配，权重合计376.689900。

三、上限触顶与再分配
抖音短视频与直播初始比例分配2006955.85元，高于单渠道上限2000000.00元，首轮溢出6955.85元；该渠道按上限封存，溢出额按6个未触顶渠道的分配权重再分配。再分配后无二次触顶，二次溢出0.00元；所有最终预算均未突破上限。抖音是单渠道上限触顶判例。京东母婴频道承接再分配后最终预算1555491.59元，恰好等于单渠道上限1555491.59元，因“等于上限不溢出”的含边界规则放行，上限利用率100.000000%；总预算也按12000000.00元全额压线闭合。

四、触达与GMV测算
库存后触达合计53350000人，目标受众触达36993000人，唯一目标受众触达30120215人，高于28000000人目标2120215人，达成率107.572196%。理论触达超过年度可达库存的部分只形成频次加深，不计新增唯一触达。预期订单90808.70单，全渠道归因GMV 22056828.30元。归因GMV硬指标只计达标主投和达标辅投渠道，硬指标GMV为21019733.10元，高于21000000.00元目标19733.10元，达成率100.093967%，总体KPI可达但安全边际很窄。

五、KPI可达性与边界判例
KPI状态为达标主投4个（C01/C02/C03/C06）、达标辅投2个（C04/C07）、降级观察1个（C05）、适配剔除1个（C08）。电梯媒体社区框架目标受众触达5661000人，高于5500000人下限，但归因GMV1037095.20元、归因ROI 0.7264，低于1.00门槛，因此降级观察；其触达仍可计入年度触达，GMV不得计入硬指标。线下母婴连锁ROI 1.0377、微信私域ROI 1.9152、京东ROI 1.4684均达各自门槛。

六、交付要求
交付物须保留受众匹配、适配评估、初始分配、上限封存、溢出再分配、最终预算、触达库存、订单、GMV、ROI、KPI状态和边界校验。勾稽表须闭合8个渠道、7个适配通过、1个剔除、12000000.00元预算、1个首轮触顶、1个降级观察、30120215唯一目标受众触达、21019733.10元硬指标GMV，所有勾稽差为0.00。"""

steps = [
    "锁定口径：确认总预算12000000.00元、适配门槛70、合规红线一票剔除、总体触达目标28000000人和归因GMV硬目标21000000.00元。",
    "计算适配与受众匹配：按40%/30%/30%加权并扣风险分得到渠道适配分；用五层受众战略权重×覆盖率计算受众匹配分，剔除亲子垂媒。",
    "执行加权分配：以适配分×受众匹配分/100形成权重，先按比例拆分总预算，再识别单渠道上限触顶并将溢出额按未触顶渠道权重再分配。",
    "复核上限与舍入：检查二次触顶、最终预算不超上限，金额按Decimal+ROUND_HALF_UP保留2位，验证预算分配合计-总预算=0.00。",
    "测算触达与GMV：用CPM折算理论触达，按年度库存封顶，依次计算目标受众触达、唯一触达、订单、归因GMV和ROI。",
    "判定KPI并闭合：按最低触达和ROI门槛判定主投/辅投/降级/剔除，汇总硬指标GMV与总体触达，复核边界判例、计数和金额勾稽差均为0。",
]

rubrics = [
    ["渠道适配评估完整且门槛正确", "8个候选渠道均须计算渠道适配分；适配分83.80/84.00/83.20/74.00/71.20/78.60/76.60/68.60；亲子垂媒因合规红线=是且低于70剔除，7个通过、1个剔除", "适配评估决定渠道能否进入预算池，合规红线不能被高受众匹配抵消", "附件01/02、交付物受众匹配测算", "适配通过7、剔除1；适配分容差±0.01，计数容差±0", "允许调整列顺序，但品牌/内容/转化权重、风险扣分和红线规则必须保留", "只看媒介价格不看品牌与内容适配，或让红线渠道保留测试预算——适配评估失败"],
    ["受众匹配分加权计算正确", "五人众层权重20/30/25/15/10必须合计100；受众匹配分72.85/75.00/69.00/66.10/62.90/67.10/63.70/65.80；分配权重合计376.689900", "受众匹配是预算加权的核心，不同受众层优先级不能简单平均", "附件03、交付物受众匹配测算/预算加权分配", "受众匹配分容差±0.01；权重合计376.689900，容差±0.000001", "允许增加受众解释，但不得改变五层权重或覆盖率矩阵", "直接用渠道总覆盖率、漏掉祖辈协同照护者或权重不闭合——受众加权错误"],
    ["目标预算拆分与单渠道上限校验正确", "抖音初始分配2006955.85元高于上限2000000.00元，首轮溢出6955.85元；再分配后无二次触顶；京东最终预算1555491.59元恰等于上限，所有最终预算不超上限", "上限是品牌风险与媒介集中度约束，不能把超上限金额留在原渠道；等于上限属于含边界通过", "附件01/02/05、交付物预算加权分配/勾稽与边界校验", "首轮触顶1个且必须为C02；首轮溢出6955.85元，容差±0.01；二次溢出0.00；C07恰压线命中1次", "允许列示更多中间轮次，但触顶、溢出、再分配对象、恰压线和上限结果必须一致", "只按比例分配不检查上限，把溢出额平均分配，或把等于上限误判为超限——上限校验失败"],
    ["最终预算分配与勾稽闭合正确", "最终预算必须为1946135.34/2000000.00/1830087.61/1559310.64/1427677.46/1681297.36/1555491.59/0.00元；合计12000000.00元，勾稽差0.00", "年度预算方案必须全额、互斥、可审计地分配到渠道", "交付物预算加权分配、分配结论总览、勾稽与边界校验", "预算占比16.217795%/16.666667%/15.250730%/12.994255%/11.897312%/14.010811%/12.962430%/0.000000%；金额容差±0.01", "允许以万元展示，但底层金额必须保留元级两位小数且合计闭合", "预算合计不等于总预算、用尾差含糊处理或剔除渠道仍分配预算——分配失败"],
    ["触达测算与库存封顶正确", "理论毛触达须受年度可达库存约束；库存后触达合计53350000，目标受众触达36993000，唯一目标受众触达30120215", "触达不能按预算线性无限放大，库存封顶和受众匹配决定有效触达", "附件04、交付物触达GMV测算", "唯一触达较目标28000000高2120215，达成率107.572196%；人数容差±1", "允许补充分渠道频控说明，但不得绕开库存上限或增量唯一系数", "直接用 impressions 当目标受众、不去重或不扣受众匹配——触达测算错误"],
    ["订单与GMV测算正确", "预期订单90808.70单，全渠道归因GMV22056828.30元；分渠道GMV须等于目标受众触达×归因转化率×客单价", "GMV测算是KPI承诺和渠道优先级验证的基础，不能只给曝光", "附件04、交付物触达GMV测算", "订单容差±0.01单；GMV容差±0.01元；全渠道GMV达成率105.032516%", "允许增加敏感性分析，但主测算必须使用附件给定转化率和客单价", "用销售额目标倒推GMV、漏乘客单价或把订单当人数——测算错误"],
    ["KPI可达性判定正确", "状态必须为达标主投4、达标辅投2、降级观察1、适配剔除1；C05触达5661000达标但ROI 0.7264低于1.00，必须降级观察", "KPI判定要把触达能力和转化质量分开，不能用高触达掩盖低ROI", "附件04/05、交付物KPI可达性判定", "四类状态4/2/1/1合计8；C05降级命中1次；ROI容差±0.0001", "允许把降级命名为观察/辅投观察，但必须不计入GMV硬指标", "只看总体GMV达标而漏判单渠道不可达，或让C05继续计入硬指标——KPI判定失败"],
    ["总体KPI与安全边际判断正确", "唯一目标受众触达30120215≥28000000；硬指标GMV21019733.10≥21000000.00；硬GMV安全边际19733.10、达成率100.093967%，应判定总体可达但边际窄", "总体判定必须使用降级后硬指标口径，不能用含降级渠道的全渠道GMV替代", "附件05、交付物KPI可达性判定/分配结论总览", "硬GMV达成率100.093967%；安全边际19733.10元；触达安全边际2120215人，容差±0.01/±1", "允许同时展示全渠道GMV，但必须明确硬指标GMV才是目标判定口径", "用22056828.30元直接判定GMV达标、不扣降级渠道，或忽略安全边际——总体判断错误"],
    ["统计闭合、边界判例与精度正确", "渠道8=通过7+剔除1；预算勾稽差0.00；首轮再分配合计=溢出预算；C07最终预算恰等于1555491.59元上限；硬GMV+C05 GMV=全渠道GMV；金额2位、百分比6位、ROI4位", "边界判例验证规则被真正执行，统计闭合保证报告可审计", "附件01/05、交付物勾稽与边界校验", "所有勾稽差=0.00；边界判例须覆盖C02触顶、C07预算恰压线、C05降级、C08剔除", "允许增加校验项，但不得改变显式COUNTIF/COUNTIFS判据和精度", "只给结论表不留校验表、百分比不足6位或勾稽差非零——闭合失败"],
    ["年度传播组合优化洞察（加分项）", "提出至少1条基于实算结果的优化建议，例如C05降级后硬GMV安全边际仅19733.10元，应优先用C02直播转化或C06站内承接补足安全垫；或C02已100.000000%触顶，后续增量只能投向未触顶渠道", "加分项考察把预算底稿转化为年度传播组合风险管理与执行决策的能力", "交付物分配结论总览、KPI可达性判定、执行节奏与监测", "建议必须引用具体渠道、金额、ROI、触达或上限利用率，不得为空泛表述", "允许其他等价建议，如月度冻结加量、对C05先补扫码留资链路再复评", "只复述分配结果、无数据支撑，或建议突破单渠道上限——不构成加分"],
]

spec = {
    "tid": TID, "s2": "品牌定位与传播规划工作流", "s3": "规划品牌传播渠道", "industry": "零售电商", "meta_hit": True,
    "skill_desc": skill_desc, "roles": roles, "ability_options": ability_options, "ability_pick": [0, 1, 2, 3, 4, 5],
    "qualification": "8年母婴品牌营销、媒介策划与增长运营经验，主导过年度品牌传播预算拆分、多渠道组合排期和KPI承诺复核；熟悉渠道适配评估、受众分层加权、单渠道上限与溢出再分配、库存封顶触达测算、归因GMV与ROI门槛判定；能够把受众矩阵、媒介成本和合规约束转化为可复算、可审计、可执行的年度传播预算分配报告。",
    "prompt": prompt,
    "attach_list": "附件01_年度传播任务书与分配规则.xlsx；附件02_渠道适配与预算约束.xlsx；附件03_目标受众分层与渠道覆盖.xlsx；附件04_媒介成本库存与转化基准.xlsx；附件05_KPI目标与边界校验矩阵.xlsx（5份）",
    "long_attach1": "本题需要5份附件，因为年度传播预算分配不是单表报价比较。附件01固化总预算、适配、加权、上限再分配和KPI口径；附件02提供8个候选渠道的评分、合规红线和单渠道上限；附件03提供五层受众权重与渠道覆盖矩阵；附件04提供CPM、库存、唯一系数、转化率、客单价和KPI门槛；附件05提供总体目标、边界校验与监测规则。缺任一附件，渠道准入、受众加权、预算上限、触达GMV或KPI降级均不能唯一复算。",
    "steps": steps,
    "golden": golden,
    "deliverable": "年度品牌传播渠道预算分配报告.xlsx（deliverables/，8个工作表：分配结论总览/受众匹配测算/预算加权分配/触达GMV测算/KPI可达性判定/勾稽与边界校验/执行节奏与监测/口径说明，真实公式含OOXML缓存）",
    "long_attach2": "交付物含8张工作表：总览汇总预算、触达、GMV和状态；受众匹配测算保留五层受众加权与渠道适配；预算加权分配保留初始分配、C02触顶、溢出再分配和最终金额；触达GMV测算保留库存封顶、唯一触达、订单、GMV和ROI；KPI表判定主投、辅投、降级和剔除；勾稽表复核预算、计数、上限、边界和GMV桥接；执行表给出岗位与监测动作；说明表保存口径和源数据快照。该底稿是年度媒介计划与KPI承诺依据，压缩会丢失复算链。",
    "rubrics": rubrics,
    "online": False, "difficulty": "high", "position": "传播策略专员"
}
json.dump(spec, open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

ability_text = "品牌传播渠道规划 \\|\\|\\| 目标预算拆分与渠道适配 \\|\\|\\| 受众匹配分加权分配 \\|\\|\\| 单渠道上限与再分配校验 \\|\\|\\| 触达与GMV测算 \\|\\|\\| KPI可达性判定 [6/6]"
task_md = f'''---
title: 规划品牌传播渠道 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 规划品牌传播渠道 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 品牌定位与传播规划工作流 |
| 三级Skill | 规划品牌传播渠道 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby {PLAN_YEAR}年度品牌传播预算多渠道分配。总预算12000000.00元，候选渠道覆盖小红书、抖音、微信私域、线下母婴连锁、电梯媒体、天猫、京东和亲子垂媒。任务链路为渠道适配评估→受众匹配分加权分配→单渠道上限与再分配校验→触达与GMV测算→KPI可达性判定。

## 与同波其他题区隔

- 本题做**年度品牌传播预算分配**，不是品牌认知诊断、传播主题制定或目标受众定义。
- 核心证据是渠道适配、受众覆盖矩阵、媒介成本库存、单渠道上限、归因转化与KPI门槛。
- 边界判例为C02单渠道上限触顶再分配、C07最终预算恰压单渠道上限、C05 KPI不可达降级、总预算100.000000%闭合、C08适配剔除。
- 本题不执行媒介采买，不细化素材排期，不做传播主题创意。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组二契约；`ability_pick=[0,1,2,3,4,5]`。能力串保持原文 `[6/6]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 渠道：8个候选；适配通过{len(ELIGIBLE)}、剔除{len(EXCLUDED)}；分配权重合计{SCORE_SUM}。
- 预算：合计{ALLOCATED_TOTAL:.2f}元，勾稽差{ROUNDING_DIFF:.2f}元；C01 {EXPECTED_ALLOC['C01']:.2f}、C02 {EXPECTED_ALLOC['C02']:.2f}、C03 {EXPECTED_ALLOC['C03']:.2f}、C04 {EXPECTED_ALLOC['C04']:.2f}、C05 {EXPECTED_ALLOC['C05']:.2f}、C06 {EXPECTED_ALLOC['C06']:.2f}、C07 {EXPECTED_ALLOC['C07']:.2f}。
- 上限：首轮触顶{len(CAP_HIT0)}个（{CAP_HIT0[0]}），溢出{EXCESS0:.2f}元；二次溢出{EXCESS1:.2f}元；恰压线{len(CAP_PRESSURE_IDS)}个（{CAP_PRESSURE_IDS[0]}=1555491.59元）。
- 触达：目标受众{TOTALS['target_reach']}人，唯一目标受众{TOTALS['unique_reach']}人；触达安全边际{REACH_MARGIN}人，达成率{pct6(REACH_ATTAIN)}。
- GMV：全渠道归因{TOTALS['gmv']:.2f}元；硬指标{TOTALS['hard_gmv']:.2f}元，安全边际{GMV_MARGIN:.2f}元，达成率{pct6(GMV_ATTAIN)}。
- KPI：达标主投{STATUS_CNT['达标主投']}、达标辅投{STATUS_CNT['达标辅投']}、降级观察{STATUS_CNT['降级观察']}、适配剔除{STATUS_CNT['适配剔除']}；C05 ROI {result_by_id['C05']['roi']}低于门槛{result_by_id['C05']['roi_floor']:.2f}。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_年度传播任务书与分配规则.xlsx、附件02_渠道适配与预算约束.xlsx、附件03_目标受众分层与渠道覆盖.xlsx、附件04_媒介成本库存与转化基准.xlsx、附件05_KPI目标与边界校验矩阵.xlsx
- `deliverables/`（1）：年度品牌传播渠道预算分配报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 规划品牌传播渠道 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 规划品牌传播渠道

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 品牌定位与传播规划工作流 |
| 三级Skill | 规划品牌传播渠道 |
| 场景 | 年度品牌传播预算多渠道分配：渠道适配、受众加权、上限再分配、触达GMV与KPI可达性 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：品牌传播渠道规划、目标预算拆分与渠道适配、受众匹配分加权分配、单渠道上限与再分配校验、触达与GMV测算、KPI可达性判定。
- ability_pick=[0,1,2,3,4,5]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 规划基准日：{PLAN_DATE.isoformat()}；规划年度：{PLAN_YEAR}；总预算12000000.00元。
- 候选渠道：8个；五人众层战略权重20/30/25/15/10。
- 渠道适配门槛：70分；合规红线一票剔除。
- 分配权重：适配分×受众匹配分/100；剔除渠道权重为0。
- 预算边界：C02首轮触顶，溢出再分配；C07最终预算1555491.59元恰压单渠道上限；预算合计必须全额闭合，勾稽差0.00。
- KPI边界：C05触达达标但ROI低于门槛，降级观察且不计入GMV硬指标。

## 与同波题目的实质区隔

本题是“规划品牌传播渠道”P1题，焦点在预算结构与渠道组合，不诊断品牌认知差距、不制定传播主题、不定义目标受众。与认知诊断题相比，本题使用媒介成本、库存、上限和转化门槛做前瞻分配；与主题制定题相比，本题不产出创意主题；与受众定义题相比，本题直接使用给定五层受众矩阵并计算渠道匹配。

## 关键数字（stats.json实算）

- 适配：通过{len(ELIGIBLE)}、剔除{len(EXCLUDED)}；权重合计{SCORE_SUM}；受众匹配分C01 {result_by_id['C01']['audience_match']:.2f}、C02 {result_by_id['C02']['audience_match']:.2f}、C05 {result_by_id['C05']['audience_match']:.2f}。
- 分配：{EXPECTED_ALLOC['C01']:.2f}/{EXPECTED_ALLOC['C02']:.2f}/{EXPECTED_ALLOC['C03']:.2f}/{EXPECTED_ALLOC['C04']:.2f}/{EXPECTED_ALLOC['C05']:.2f}/{EXPECTED_ALLOC['C06']:.2f}/{EXPECTED_ALLOC['C07']:.2f}/0.00元；合计{ALLOCATED_TOTAL:.2f}元，闭合差{CLOSURE_DIFFS['budget_total']:.2f}。
- 上限：C02初始{result_by_id['C02']['initial_alloc']:.2f}元，上限{result_by_id['C02']['cap']:.2f}元，溢出{EXCESS0:.2f}元；C07最终{result_by_id['C07']['final_budget']:.2f}元恰压上限{result_by_id['C07']['cap']:.2f}元；再分配闭合差{CLOSURE_DIFFS['first_redistribution']:.2f}。
- 触达：库存后{TOTALS['capped_reach']}、目标受众{TOTALS['target_reach']}、唯一目标受众{TOTALS['unique_reach']}；触达达成率{pct6(REACH_ATTAIN)}。
- GMV：订单{TOTALS['orders']:.2f}单，全渠道GMV{TOTALS['gmv']:.2f}元，硬指标GMV{TOTALS['hard_gmv']:.2f}元；硬GMV达成率{pct6(GMV_ATTAIN)}，安全边际{GMV_MARGIN:.2f}元。
- KPI：{ids_by_status['达标主投']}为达标主投；{ids_by_status['达标辅投']}为达标辅投；{ids_by_status['降级观察']}降级观察；{ids_by_status['适配剔除']}适配剔除。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_年度传播任务书与分配规则.xlsx、附件02_渠道适配与预算约束.xlsx、附件03_目标受众分层与渠道覆盖.xlsx、附件04_媒介成本库存与转化基准.xlsx、附件05_KPI目标与边界校验矩阵.xlsx
- deliverables/：年度品牌传播渠道预算分配报告.xlsx（{len(wb.sheetnames)}表）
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
        for fn in files: paths.append(os.path.join(base, fn))
    if os.path.exists(doc_path): paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith('.xlsx'):
            with zipfile.ZipFile(p) as z:
                text = '\n'.join(z.read(n).decode('utf-8', 'ignore') for n in z.namelist() if n.endswith('.xml'))
        else:
            text = open(p, encoding='utf-8', errors='ignore').read()
        for word in BANNED:
            if word in text: hits.append((os.path.relpath(p, PKG), word))
    return hits
brand_hits = scan_forbidden()
assert not brand_hits, brand_hits

stats = dict(stats_core)
stats.update({
    "tid": TID, "generated_date": TODAY, "plan_date": PLAN_DATE.isoformat(), "plan_year": PLAN_YEAR,
    "adaptation_threshold": float(ADAPT_THRESHOLD), "segment_weights": {sid: float(weight) for sid, _n, _p, weight in SEGMENTS},
    "channel_summary": {c["id"]: dict(name=c["name"], eligible=c["eligible"], audience_match=float(c["audience_match"]), adaptation_score=float(c["adaptation_score"]), allocation_score=float(c["allocation_score"]), initial_alloc=float(c["initial_alloc"]), cap=float(c["cap"]), final_budget=float(c["final_budget"]), target_reach=int(c["target_reach"]), unique_reach=int(c["unique_reach"]), orders=float(c["orders"]), gmv=float(c["gmv"]), roi=float(c["roi"]), kpi_status=c["kpi_status"], hard_gmv=float(c["hard_gmv"])) for c in CHANNEL_INPUT},
    "closure_differences": CLOSURE_DIFFS,
    "formula_count": formula_count, "formula_cached_count": cached, "formula_readback_errors": 0,
    "formula_semantics_max_error": formula_semantics_max_error, "formula_semantics_errors": 0,
    "deliverable_sheet_count": len(wb.sheetnames), "deliverable_sheets": wb.sheetnames,
    "percentage_precision": 6, "money_rounding": "Decimal+ROUND_HALF_UP, 2dp", "brand_scan_hits": brand_hits,
})
json.dump(stats, open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
print(json.dumps({"formulas": formula_count, "cached": cached, "readback_errors": 0, "formula_semantics_errors": 0, "stats": "tmp/stats.json", "allocated_total": float(ALLOCATED_TOTAL), "budget_diff": float(ROUNDING_DIFF), "unique_reach": int(TOTALS["unique_reach"]), "hard_gmv": float(TOTALS["hard_gmv"]), "kpi_status_counts": dict(STATUS_CNT)}, ensure_ascii=False))
