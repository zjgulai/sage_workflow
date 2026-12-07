#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037509585866538 618大促增量传播预算分配。"""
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

TID = "7709037509585866538"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
WINDOW_START = date(2027, 5, 8)
WINDOW_END = date(2027, 6, 18)
WINDOW_DAYS = (WINDOW_END - WINDOW_START).days + 1
TOTAL_BUDGET = Decimal("3600000.00")
GMV_TARGET = Decimal("16200000.00")
SESSION_TARGET = 1200000
NEW_CUSTOMER_TARGET = 82000
PORTFOLIO_ROAS_THRESHOLD = Decimal("4.30")
TALENT_MIN_ROAS = Decimal("3.20")
MAX_DAILY_ACTIVE = 4
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def int_round(x): return int(D(x).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
def pct6(x): return f"{float(x)*100:.6f}%"
def f2(x): return float(money(x))

# 渠道输入：名称、初始盘、保底、上限、基础ROAS门槛、大促上浮、预测ROAS、会话成本、新客成本、优先级、角色
CHANNEL_ROWS = [
    ("天猫站内效果广告", "800000", "500000", "1150000", "4.00", "0.40", "5.20", "2.80", "38.50", 1, "货架场转化承接"),
    ("抖音电商信息流", "850000", "450000", "950000", "3.60", "0.35", "4.65", "3.20", "45.00", 2, "兴趣电商拉新与直播引流"),
    ("微信私域再营销", "480000", "180000", "420000", "4.20", "0.30", "6.10", "1.80", "52.00", 3, "会员复购与社群召回"),
    ("达人合作专项", "950000", "550000", "850000", "3.10", "0.25", "4.05", "4.00", "41.00", 4, "达人集中投放单列核算"),
    ("小红书内容种草", "520000", "320000", "700000", "2.90", "0.45", "3.28", "2.50", "48.00", 5, "搜索心智与种草承接"),
]
CHANNELS = []
for name, initial, floor, cap, base, uplift, pred, cps, cac, priority, role in CHANNEL_ROWS:
    c = dict(
        name=name, initial=money(initial), floor=money(floor), cap=money(cap),
        base_threshold=D(base), uplift=D(uplift), uplifted_threshold=D(base) + D(uplift),
        predicted_roas=D(pred), cps=D(cps), cac=D(cac), priority=priority, role=role,
    )
    c["threshold_pass"] = c["predicted_roas"] >= c["uplifted_threshold"]
    c["cap_release"] = money(max(c["initial"] - c["cap"], Decimal("0.00")))
    c["threshold_release"] = money(max(c["initial"] - c["cap_release"] - c["floor"], Decimal("0.00"))) if not c["threshold_pass"] else Decimal("0.00")
    c["validated"] = money(c["initial"] - c["cap_release"] - c["threshold_release"])
    c["headroom"] = money(max(c["cap"] - c["validated"], Decimal("0.00"))) if c["threshold_pass"] else Decimal("0.00")
    c["release"] = money(c["cap_release"] + c["threshold_release"])
    CHANNELS.append(c)
assert sum(c["initial"] for c in CHANNELS) == TOTAL_BUDGET
RELEASE_TOTAL = money(sum(c["release"] for c in CHANNELS))
remaining = RELEASE_TOTAL
for c in CHANNELS:
    c["received"] = money(min(c["headroom"], remaining))
    remaining = money(remaining - c["received"])
    c["final"] = money(c["validated"] + c["received"])
    c["share"] = c["final"] / TOTAL_BUDGET
    c["direct_gmv"] = money(c["final"] * c["predicted_roas"])
    c["sessions"] = int_round(c["final"] / c["cps"])
    c["new_customers"] = int_round(c["final"] / c["cac"])
assert remaining == Decimal("0.00")
FINAL_TOTAL = money(sum(c["final"] for c in CHANNELS))
VALIDATED_TOTAL = money(sum(c["validated"] for c in CHANNELS))
RECEIVED_TOTAL = money(sum(c["received"] for c in CHANNELS))
DIRECT_GMV = money(sum(c["direct_gmv"] for c in CHANNELS))
SESSIONS_TOTAL = sum(c["sessions"] for c in CHANNELS)
NEW_CUSTOMERS_TOTAL = sum(c["new_customers"] for c in CHANNELS)
DIRECT_ROAS = DIRECT_GMV / TOTAL_BUDGET
assert FINAL_TOTAL == TOTAL_BUDGET and RECEIVED_TOTAL == RELEASE_TOTAL
assert VALIDATED_TOTAL + RELEASE_TOTAL == TOTAL_BUDGET

# SKU货盘：需求占比合计100%，库存价值按618价计算。
SKU_ROWS = [
    ("SKU-01", "云柔纸尿裤M码箱装", "169", 28000, "0.27"),
    ("SKU-02", "柔护拉拉裤L码箱装", "189", 22000, "0.24"),
    ("SKU-03", "婴儿纯棉湿巾80抽12包", "99", 35000, "0.20"),
    ("SKU-04", "亲肤棉柔巾100抽18包", "129", 18000, "0.14"),
    ("SKU-05", "婴幼儿氨基酸洗护二合一", "139", 12000, "0.10"),
    ("SKU-06", "孕妇待产护理组合", "299", 2000, "0.05"),
]
SKUS = []
for sku, name, price, stock, mix in SKU_ROWS:
    price_d, mix_d = money(price), D(mix)
    capacity = money(price_d * stock)
    demand = money(DIRECT_GMV * mix_d)
    shortage = money(max(demand - capacity, Decimal("0.00")))
    surplus = money(max(capacity - demand, Decimal("0.00")))
    supported = money(min(demand, capacity))
    SKUS.append(dict(sku=sku, name=name, price=price_d, stock=stock, mix=mix_d,
                     capacity=capacity, demand=demand, shortage=shortage,
                     surplus=surplus, supported=supported,
                     fulfilment=supported / demand if demand else Decimal("0"),
                     capacity_utilization=supported / capacity if capacity else Decimal("0")))
assert sum(s["mix"] for s in SKUS) == Decimal("1.00")
assert sum(s["demand"] for s in SKUS) == DIRECT_GMV
SKU_CAPACITY_TOTAL = money(sum(s["capacity"] for s in SKUS))
SKU_SHORTAGE_TOTAL = money(sum(s["shortage"] for s in SKUS))
SKU_SURPLUS_TOTAL = money(sum(s["surplus"] for s in SKUS))
REACHABLE_GMV = money(sum(s["supported"] for s in SKUS))
INVENTORY_ROAS = REACHABLE_GMV / TOTAL_BUDGET
GMV_ATTAINMENT = REACHABLE_GMV / GMV_TARGET
SESSION_ATTAINMENT = D(SESSIONS_TOTAL) / D(SESSION_TARGET)
NEW_CUSTOMER_ATTAINMENT = D(NEW_CUSTOMERS_TOTAL) / D(NEW_CUSTOMER_TARGET)
ROAS_ATTAINMENT = INVENTORY_ROAS / PORTFOLIO_ROAS_THRESHOLD
KPI_PASS_COUNT = sum(1 for x in (GMV_ATTAINMENT, SESSION_ATTAINMENT, NEW_CUSTOMER_ATTAINMENT, ROAS_ATTAINMENT) if x >= 1)
assert REACHABLE_GMV + SKU_SHORTAGE_TOTAL == DIRECT_GMV
assert SKU_CAPACITY_TOTAL - DIRECT_GMV == SKU_SURPLUS_TOTAL - SKU_SHORTAGE_TOTAL

# 达人候选与排期池。费用单位为人民币元；D08为淘汰判例，不在附件中预设结论。
TALENT_ROWS = [
    ("D01", "林小满", "抖音", "母婴直播", "180000", "760000", "就绪", "无"),
    ("D02", "沈知夏", "小红书", "母婴测评", "170000", "570000", "就绪", "无"),
    ("D03", "何清欢", "抖音", "短视频矩阵", "95000", "365000", "就绪", "无"),
    ("D04", "赵以宁", "天猫", "淘宝直播", "160000", "705000", "就绪", "无"),
    ("D05", "陆星澜", "微信", "社群团购", "85000", "398000", "就绪", "无"),
    ("D06", "白鹿鸣", "小红书", "笔记种草", "70000", "260000", "就绪", "无"),
    ("D07", "宋青禾", "抖音", "亲子剧情号", "90000", "384500", "就绪", "无"),
    ("D08", "陈栖迟", "B站", "母婴知识", "80000", "190000", "待定", "与D04平台排他冲突"),
]
TALENTS = []
for tid, name, platform, kind, fee, gmv, readiness, conflict in TALENT_ROWS:
    fee_d, gmv_d = money(fee), money(gmv)
    roas = gmv_d / fee_d
    selected = roas >= TALENT_MIN_ROAS and readiness == "就绪" and conflict == "无"
    TALENTS.append(dict(id=tid, name=name, platform=platform, kind=kind, fee=fee_d, projected_gmv=gmv_d,
                        roas=roas, readiness=readiness, conflict=conflict, selected=selected))
EVENT_ROWS = [
    ("E01", "D01", "2027-05-30", "直播预热场", "50000", "种草转化"),
    ("E02", "D01", "2027-06-08", "开门红直播", "60000", "爆发冲刺"),
    ("E03", "D01", "2027-06-17", "返场冲刺直播", "70000", "爆发冲刺"),
    ("E04", "D02", "2027-05-12", "测评笔记一", "35000", "蓄水预热"),
    ("E05", "D02", "2027-05-28", "测评笔记二", "40000", "种草转化"),
    ("E06", "D02", "2027-06-05", "测评笔记三", "45000", "种草转化"),
    ("E07", "D02", "2027-06-14", "大促清单笔记", "50000", "爆发冲刺"),
    ("E08", "D03", "2027-05-20", "剧情短视频一", "15000", "蓄水预热"),
    ("E09", "D03", "2027-05-27", "剧情短视频二", "15000", "种草转化"),
    ("E10", "D03", "2027-06-03", "直播引流视频", "20000", "种草转化"),
    ("E11", "D03", "2027-06-10", "爆品种草视频", "20000", "爆发冲刺"),
    ("E12", "D03", "2027-06-16", "末班车视频", "25000", "爆发冲刺"),
    ("E13", "D04", "2027-05-31", "店铺直播预热", "45000", "种草转化"),
    ("E14", "D04", "2027-06-08", "开门红淘宝直播", "55000", "爆发冲刺"),
    ("E15", "D04", "2027-06-15", "品类日淘宝直播", "60000", "爆发冲刺"),
    ("E16", "D05", "2027-05-22", "社群种草课", "15000", "蓄水预热"),
    ("E17", "D05", "2027-05-29", "会员团购一", "20000", "种草转化"),
    ("E18", "D05", "2027-06-06", "会员团购二", "20000", "种草转化"),
    ("E19", "D05", "2027-06-13", "会员返场团购", "30000", "爆发冲刺"),
    ("E20", "D06", "2027-05-12", "清单笔记一", "10000", "蓄水预热"),
    ("E21", "D06", "2027-05-19", "清单笔记二", "10000", "蓄水预热"),
    ("E22", "D06", "2027-05-26", "使用测评笔记", "15000", "种草转化"),
    ("E23", "D06", "2027-06-02", "囤货攻略笔记", "15000", "种草转化"),
    ("E24", "D06", "2027-06-09", "大促比价笔记", "20000", "爆发冲刺"),
    ("E25", "D07", "2027-05-14", "亲子剧情一", "15000", "蓄水预热"),
    ("E26", "D07", "2027-05-21", "亲子剧情二", "15000", "蓄水预热"),
    ("E27", "D07", "2027-06-04", "大促预热剧情", "20000", "种草转化"),
    ("E28", "D07", "2027-06-11", "爆发期剧情", "20000", "爆发冲刺"),
    ("E29", "D07", "2027-06-18", "收官剧情", "20000", "爆发冲刺"),
    ("E30", "D08", "2027-05-16", "知识视频一", "20000", "蓄水预热"),
    ("E31", "D08", "2027-05-30", "知识视频二", "25000", "种草转化"),
    ("E32", "D08", "2027-06-13", "知识视频三", "35000", "爆发冲刺"),
]
TALENT_BY_ID = {t["id"]: t for t in TALENTS}
EVENTS = []
for eid, tid, day, title, fee, phase in EVENT_ROWS:
    d0 = date.fromisoformat(day)
    talent = TALENT_BY_ID[tid]
    EVENTS.append(dict(id=eid, talent_id=tid, date=d0, title=title, fee=money(fee), phase=phase,
                       selected=talent["selected"], selected_fee=money(fee) if talent["selected"] else Decimal("0.00")))
assert len(EVENTS) == 32
assert sum(e["fee"] for e in EVENTS) == sum(t["fee"] for t in TALENTS)
SELECTED_TALENTS = [t for t in TALENTS if t["selected"]]
EXCLUDED_TALENTS = [t for t in TALENTS if not t["selected"]]
SELECTED_TALENT_COST = money(sum(t["fee"] for t in SELECTED_TALENTS))
TALENT_POOL_COST = money(sum(t["fee"] for t in TALENTS))
SELECTED_EVENTS = [e for e in EVENTS if e["selected"]]
SELECTED_EVENT_COST = money(sum(e["fee"] for e in SELECTED_EVENTS))
assert len(SELECTED_TALENTS) == 7 and len(EXCLUDED_TALENTS) == 1
assert len(SELECTED_EVENTS) == 29 and SELECTED_EVENT_COST == SELECTED_TALENT_COST
TALENT_CHANNEL_FINAL = next(c["final"] for c in CHANNELS if c["name"] == "达人合作专项")
TALENT_CHANNEL_DIRECT_GMV = next(c["direct_gmv"] for c in CHANNELS if c["name"] == "达人合作专项")
SELECTED_TALENT_GMV = money(sum(t["projected_gmv"] for t in SELECTED_TALENTS))
assert SELECTED_TALENT_COST == TALENT_CHANNEL_FINAL
assert SELECTED_TALENT_GMV == TALENT_CHANNEL_DIRECT_GMV
PHASES = ["蓄水预热", "种草转化", "爆发冲刺"]
PHASE_COST = {p: money(sum(e["fee"] for e in SELECTED_EVENTS if e["phase"] == p)) for p in PHASES}
PHASE_COUNT = {p: sum(1 for e in SELECTED_EVENTS if e["phase"] == p) for p in PHASES}
assert sum(PHASE_COST.values()) == SELECTED_EVENT_COST
assert sum(PHASE_COUNT.values()) == len(SELECTED_EVENTS)
EVENT_DATES = sorted({e["date"] for e in EVENTS})
DAILY_ACTIVE = {d0: sum(1 for e in SELECTED_EVENTS if e["date"] == d0) for d0 in EVENT_DATES}
DAILY_COST = {d0: money(sum(e["fee"] for e in SELECTED_EVENTS if e["date"] == d0)) for d0 in EVENT_DATES}
MAX_CONCURRENCY = max(DAILY_ACTIVE.values())
assert MAX_CONCURRENCY <= MAX_DAILY_ACTIVE
CONCENTRATION_COST = PHASE_COST["种草转化"] + PHASE_COST["爆发冲刺"]
CONCENTRATION_RATIO = CONCENTRATION_COST / SELECTED_EVENT_COST

# 再分配流水：按渠道表源顺序释放，按优先级顺序承接。
LEDGER = []
source_release = {c["name"]: c["release"] for c in CHANNELS}
receiver_need = {c["name"]: c["received"] for c in CHANNELS}
source_names = [c["name"] for c in CHANNELS if c["release"] > 0]
receiver_names = [c["name"] for c in CHANNELS if c["received"] > 0]
si = ri = 0
s_rem = source_release[source_names[si]]
r_rem = receiver_need[receiver_names[ri]]
while si < len(source_names) and ri < len(receiver_names):
    amount = money(min(s_rem, r_rem))
    LEDGER.append((source_names[si], receiver_names[ri], amount))
    s_rem, r_rem = money(s_rem - amount), money(r_rem - amount)
    if s_rem == 0:
        si += 1
        if si < len(source_names): s_rem = source_release[source_names[si]]
    if r_rem == 0:
        ri += 1
        if ri < len(receiver_names): r_rem = receiver_need[receiver_names[ri]]
assert LEDGER == [
    ("微信私域再营销", "天猫站内效果广告", Decimal("60000.00")),
    ("达人合作专项", "天猫站内效果广告", Decimal("100000.00")),
    ("小红书内容种草", "天猫站内效果广告", Decimal("190000.00")),
    ("小红书内容种草", "抖音电商信息流", Decimal("10000.00")),
]

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, ROAS4 = "0.00", "0.000000%", "#,##0", "0.000000"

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
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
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
def excel_serial(value):
    epoch = date(1899, 12, 30)
    if isinstance(value, datetime): value = value.date()
    return float((value - epoch).days)
def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []
    def hold(match): literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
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
        if isinstance(raw, (date, datetime)): return excel_serial(raw)
        return raw
    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet, address)
    env = {'CELL': cell, 'IF': lambda condition, yes, no: yes if condition else no,
           'AND': lambda *args: all(flatten(args)), 'OR': lambda *args: any(flatten(args)), 'ROUND': xl_round,
           'SUM': lambda *args: sum((float(v) for v in flatten(args)), 0.0), 'COUNTIF': xcountif, 'COUNTIFS': xcountifs,
           'SUMIF': xsumif, 'SUMIFS': xsumifs, 'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')),
           'AVERAGE': lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
           'MIN': lambda *args: min(flatten(args)), 'MAX': lambda *args: max(flatten(args)),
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
            raise RuntimeError(f"formula eval failed: {sheet}!{coord} {formula}: {exc}") from exc
        expected = EXPECT[(sheet, coord)]
        if isinstance(got, str) or isinstance(expected, str):
            if got != expected: errors.append((sheet, coord, expected, got, formula))
            continue
        diff = abs(float(got) - float(expected)); max_error = max(max_error, diff)
        if diff > 1e-7: errors.append((sheet, coord, expected, got, formula))
    assert not errors, errors[:10]
    return max_error

# ---------- attachments ----------
ATT_NAMES = [
    "附件01_618增量预算规则与KPI口径.xlsx",
    "附件02_渠道初始盘与效能预测.xlsx",
    "附件03_达人候选资源与集中排期池.xlsx",
    "附件04_大促货盘库存与需求结构.xlsx",
    "附件05_ROAS上浮校验与再分配规则.xlsx",
]

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "预算总控", f"{ENTITY} · 618大促增量传播预算规则", ["项目", "规则/数值"], [
    ["预算性质", "618大促增量传播预算；在年度常规预算之外追加，不与年度常规盘混用"],
    ["增量预算总额", f2(TOTAL_BUDGET)],
    ["冲刺窗口", "2027-05-08至2027-06-18，含首尾日共42天"],
    ["阶段划分", "蓄水预热2027-05-08至2027-05-24；种草转化2027-05-25至2027-06-07；爆发冲刺2027-06-08至2027-06-18"],
    ["执行主体", f"{COMPANY}（平台品牌：{ENTITY}）"],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"],
], [28, 110], {2: NUM2})
sheet_table(wb, "KPI口径", f"{ENTITY} · 618大促KPI与可达性口径", ["指标", "目标/门槛", "口径"], [
    ["增量GMV", f2(GMV_TARGET), "库存约束后的可承接GMV；不以无库存需求直接认定"],
    ["增量会话", SESSION_TARGET, "渠道预测会话按最终分配/会话成本并取整"],
    ["新客", NEW_CUSTOMER_TARGET, "渠道预测新客按最终分配/新客成本并取整"],
    ["组合ROAS门槛", float(PORTFOLIO_ROAS_THRESHOLD), "库存调整后GMV/最终增量预算，大促上浮后组合门槛"],
    ["判定", "四项均达成", "任一未达即为存在缺口，需给出差距和处置建议"],
], [24, 24, 86], {2: NUM2})
sheet_table(wb, "阶段日历", f"{ENTITY} · 618冲刺阶段日历", ["阶段", "开始日期", "结束日期", "天数", "投放目的"], [
    ["蓄水预热", date(2027, 5, 8), date(2027, 5, 24), 17, "内容铺垫、搜索心智、会员预热"],
    ["种草转化", date(2027, 5, 25), date(2027, 6, 7), 14, "达人密集种草、加购收藏、直播预约"],
    ["爆发冲刺", date(2027, 6, 8), date(2027, 6, 18), 11, "开门红、品类日、618收官转化"],
], [18, 16, 16, 10, 70], {2: "yyyy-mm-dd", 3: "yyyy-mm-dd", 4: INT},
["窗口为4-6周短周期冲刺；不得按年度常规预算的月度匀速节奏处理。"])
wb.save(os.path.join(ATT, ATT_NAMES[0]))

wb = openpyxl.Workbook(); wb.remove(wb.active)
channel_rows = [[c["name"], f2(c["initial"]), f2(c["floor"]), f2(c["cap"]), float(c["base_threshold"]), float(c["uplift"]), float(c["predicted_roas"]), float(c["cps"]), float(c["cac"]), c["priority"], c["role"]] for c in CHANNELS]
sheet_table(wb, "渠道初始盘", f"{ENTITY} · 渠道初始分配盘与效能预测", ["渠道", "初始分配", "保底", "上限", "基础ROAS门槛", "大促上浮值", "预测ROAS", "会话成本", "新客成本", "再分配优先级", "渠道角色"], channel_rows,
            [24, 16, 16, 16, 16, 14, 14, 12, 12, 14, 46], {2: NUM2, 3: NUM2, 4: NUM2, 5: ROAS4, 6: ROAS4, 7: ROAS4, 8: NUM2, 9: NUM2, 10: INT},
            ["初始分配盘合计等于增量预算总额；本表只给校验前输入，不给校验后结论。"])
sheet_table(wb, "字段口径", f"{ENTITY} · 渠道字段口径", ["字段", "说明"], [
    ["初始分配", "业务团队提交的校验前增量预算盘，必须先做保底/上限/ROAS门槛校验"],
    ["保底/上限", "渠道在618窗口内的最低有效投入与最高可承接投入"],
    ["大促ROAS门槛", "基础ROAS门槛+大促上浮值；预测ROAS低于该门槛时冻结至保底"],
    ["再分配优先级", "数值越小越优先承接释放预算；只允许承接给门槛通过且未满上限的渠道"],
    ["会话/新客成本", "用于KPI可达性测算的效率输入，不是渠道报价"],
], [24, 110])
wb.save(os.path.join(ATT, ATT_NAMES[1]))

wb = openpyxl.Workbook(); wb.remove(wb.active)
talent_rows = [[t["id"], t["name"], t["platform"], t["kind"], f2(t["fee"]), f2(t["projected_gmv"]), float(t["roas"]), float(TALENT_MIN_ROAS), t["readiness"], t["conflict"]] for t in TALENTS]
sheet_table(wb, "达人候选池", f"{ENTITY} · 618达人候选资源池", ["达人ID", "达人", "平台", "合作类型", "费用", "预测GMV", "预测ROAS", "准入ROAS", "内容状态", "排期冲突"], talent_rows,
            [12, 14, 12, 18, 14, 16, 12, 12, 12, 28], {5: NUM2, 6: NUM2, 7: ROAS4, 8: ROAS4},
            ["候选池不等于入选名单；入选须同时满足预测ROAS准入、内容就绪且无排期冲突。"])
event_rows = [[e["id"], e["talent_id"], e["date"], e["title"], f2(e["fee"]), e["phase"]] for e in EVENTS]
sheet_table(wb, "集中排期池", f"{ENTITY} · 达人候选排期池", ["事件ID", "达人ID", "日期", "场次/内容", "费用", "阶段"], event_rows,
            [12, 12, 14, 28, 14, 16], {3: "yyyy-mm-dd", 5: NUM2},
            [f"集中投放约束：同一日期入选达人不超过{MAX_DAILY_ACTIVE}个；达人费用按事件颗粒度单列核算。"])
sheet_table(wb, "排期规则", f"{ENTITY} · 达人集中投放规则", ["规则", "口径"], [
    ["单列核算", "达人合同费用只进达人合作专项，不得摊入媒介效果渠道"],
    ["准入", f"预测ROAS≥{TALENT_MIN_ROAS}、内容就绪且无排期冲突"],
    ["集中投放", "种草转化+爆发冲刺费用占比应显著高于蓄水预热；爆发冲刺为最高权重阶段"],
    ["日程约束", f"同一日期入选达人不超过{MAX_DAILY_ACTIVE}个；候选排期可用于改期但不能突破预算"],
], [24, 110])
wb.save(os.path.join(ATT, ATT_NAMES[2]))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sku_rows = [[s["sku"], s["name"], f2(s["price"]), s["stock"], float(s["mix"])] for s in SKUS]
sheet_table(wb, "货盘库存", f"{ENTITY} · 618货盘库存与需求结构", ["SKU", "商品名称", "618价", "可售库存件数", "需求GMV占比"], sku_rows,
            [12, 34, 12, 16, 14], {3: NUM2, 4: INT, 5: PCT6},
            ["需求GMV占比为渠道转化后的需求结构输入；库存可售GMV=618价×可售库存件数。"])
sheet_table(wb, "库存口径", f"{ENTITY} · 库存可达性口径", ["项目", "口径"], [
    ["预测需求", "渠道直接GMV×SKU需求GMV占比"],
    ["库存缺口", "max(预测需求-库存可售GMV,0)"],
    ["可承接GMV", "min(预测需求,库存可售GMV)，按SKU逐项取小后汇总"],
    ["保守原则", "不假设跨SKU替代；库存不足部分不得计入可达GMV"],
], [24, 110])
wb.save(os.path.join(ATT, ATT_NAMES[3]))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "上浮校验规则", f"{ENTITY} · 大促ROAS门槛上浮校验规则", ["规则", "口径", "后果"], [
    ["渠道门槛", "大促ROAS门槛=基础ROAS门槛+上浮值", "预测ROAS低于门槛即不得承接增量"],
    ["冻结机制", "未过门槛渠道冻结至保底", "初始盘高出保底部分进入释放池"],
    ["上限机制", "初始盘高出渠道上限部分释放", "不得用算法突破上限"],
    ["组合门槛", f"库存调整后组合ROAS≥{PORTFOLIO_ROAS_THRESHOLD}", "组合未过门槛则判定KPI存在缺口"],
], [24, 76, 66])
sheet_table(wb, "再分配算法", f"{ENTITY} · 超限再分配算法", ["步骤", "规则"], [
    ["1", "先执行上限校验，再执行ROAS门槛冻结，形成校验后分配"],
    ["2", "超限释放+门槛冻结释放构成释放池"],
    ["3", "门槛通过渠道的可承接余量=上限-校验后分配"],
    ["4", "按再分配优先级从小到大承接释放池，单渠道承接不超过可承接余量"],
    ["5", "释放池必须全部承接或明示剩余；最终分配合计必须等于增量预算总额"],
], [10, 112])
sheet_table(wb, "边界判例", f"{ENTITY} · 校验边界判例", ["判例", "正确处理方式"], [
    ["预测ROAS等于上浮后门槛", "视为通过"],
    ["初始盘低于保底", "先补足到保底；本题初始盘均不低于保底"],
    ["上限与门槛同时触发", "不得重复释放同一金额，先上限后门槛"],
    ["未过门槛渠道仍有保底", "保底用于维持基础心智，不得继续追加"],
    ["释放池小于首优先渠道余量", "全部由首优先渠道承接"],
    ["释放池大于首优先渠道余量", "首优先渠道装满上限后顺延下一优先级"],
], [40, 96])
wb.save(os.path.join(ATT, ATT_NAMES[4]))

# ---------- deliverable ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "分配结论总览"
ws.cell(1, 1, f"{ENTITY} · 618大促增量传播预算分配报告").font = TF; ws.merge_cells("A1:F1")
for row, label, val, fmt in [
    (3, "增量预算总额", f2(TOTAL_BUDGET), NUM2),
    (4, "冲刺窗口开始", WINDOW_START, "yyyy-mm-dd"),
    (5, "冲刺窗口结束", WINDOW_END, "yyyy-mm-dd"),
    (6, "窗口天数", (f"=B5-B4+1", WINDOW_DAYS), INT),
    (7, "GMV目标", f2(GMV_TARGET), NUM2),
    (8, "会话目标", SESSION_TARGET, INT),
    (9, "新客目标", NEW_CUSTOMER_TARGET, INT),
    (10, "组合ROAS门槛", float(PORTFOLIO_ROAS_THRESHOLD), ROAS4),
]:
    put(ws, row, 1, label, bold=True); put(ws, row, 2, val, fmt=fmt)
for j, h in enumerate(["核心结果", "数值", "判定/说明"], 1): put(ws, 12, j, h, bold=True, fill=HDR)
overview_rows = [
    ("初始盘合计", ("='渠道门槛校验'!B10", f2(TOTAL_BUDGET)), NUM2, ("=IF(ROUND(B13-B3,2)=0,\"闭合\",\"差异\")", "闭合"), "校验前初始盘"),
    ("校验后分配", ("='渠道门槛校验'!L10", f2(VALIDATED_TOTAL)), NUM2, None, "上限/门槛后、再分配前"),
    ("释放池", ("='渠道门槛校验'!N10", f2(RELEASE_TOTAL)), NUM2, None, "超限释放+门槛冻结"),
    ("再分配承接", ("='渠道门槛校验'!O10", f2(RECEIVED_TOTAL)), NUM2, ("=IF(ROUND(B16-B15,2)=0,\"全部承接\",\"存在剩余\")", "全部承接"), "按优先级承接"),
    ("最终分配合计", ("='渠道门槛校验'!P10", f2(FINAL_TOTAL)), NUM2, ("=IF(ROUND(B17-B3,2)=0,\"闭合\",\"差异\")", "闭合"), "必须等于总预算"),
    ("直接预测GMV", ("='渠道门槛校验'!R10", f2(DIRECT_GMV)), NUM2, None, "未扣库存约束"),
    ("库存调整后可承接GMV", ("='货盘KPI可达性'!J11", f2(REACHABLE_GMV)), NUM2, None, "SKU逐项取小"),
    ("库存调整后组合ROAS", ("=B19/B17", float(INVENTORY_ROAS)), ROAS4, ("=IF(B20>=B10,\"通过\",\"未通过\")", "通过"), "大促组合门槛"),
    ("GMV达成率", ("=B19/B7", float(GMV_ATTAINMENT)), PCT6, ("=IF(B21>=1,\"通过\",\"未通过\")", "通过"), "库存约束后口径"),
    ("会话达成率", ("='货盘KPI可达性'!D17", float(SESSION_ATTAINMENT)), PCT6, ("=IF(B22>=1,\"通过\",\"未通过\")", "通过"), "增量会话"),
    ("新客达成率", ("='货盘KPI可达性'!D18", float(NEW_CUSTOMER_ATTAINMENT)), PCT6, ("=IF(B23>=1,\"通过\",\"未通过\")", "通过"), "新客"),
    ("KPI综合判定", ("='货盘KPI可达性'!C20", "可达"), None, None, "四项全部达成"),
]
for i, row in enumerate(overview_rows, 13):
    label, valcell, fmt, verdict, note = row
    put(ws, i, 1, label)
    put(ws, i, 2, valcell, fmt=fmt)
    if verdict: put(ws, i, 3, verdict)
    else: put(ws, i, 3, note)
put(ws, 27, 1, "最终渠道分配", bold=True); ws.merge_cells("A27:F27")
for j, h in enumerate(["渠道", "最终分配", "占比", "预测ROAS", "直接GMV", "再分配说明"], 1): put(ws, 28, j, h, bold=True, fill=HDR)
for idx, c in enumerate(CHANNELS, 29):
    src = idx - 25
    note = "门槛未过，冻结至保底" if c["threshold_release"] > 0 else "承接释放预算" if c["received"] > 0 else "超限下调" if c["cap_release"] > 0 else "维持校验盘"
    vals = [
        (f"='渠道门槛校验'!A{src}", c["name"]),
        (f"='渠道门槛校验'!P{src}", f2(c["final"])),
        (f"='渠道门槛校验'!Q{src}", float(c["share"])),
        (f"='渠道门槛校验'!H{src}", float(c["predicted_roas"])),
        (f"='渠道门槛校验'!R{src}", f2(c["direct_gmv"])),
        note,
    ]
    for j, v in enumerate(vals, 1): put(ws, idx, j, v, fmt=NUM2 if j in (2, 5) else PCT6 if j == 3 else ROAS4 if j == 4 else None)
put(ws, 35, 1, "合计", bold=True)
put(ws, 35, 2, ("=SUM(B29:B33)", f2(FINAL_TOTAL)), fmt=NUM2, bold=True)
put(ws, 35, 3, ("=SUM(C29:C33)", 1.0), fmt=PCT6, bold=True)
put(ws, 35, 5, ("=SUM(E29:E33)", f2(DIRECT_GMV)), fmt=NUM2, bold=True)
autowidth(ws, [28, 20, 18, 16, 20, 52]); wrap_all(ws, 1)

# Sheet: channel validation and allocation
ws = wb.create_sheet("渠道门槛校验")
headers = ["渠道", "初始分配", "保底", "上限", "基础ROAS门槛", "上浮值", "大促ROAS门槛", "预测ROAS", "门槛通过", "超限释放", "门槛冻结释放", "校验后分配", "可承接余量", "释放合计", "再分配接收", "最终分配", "最终占比", "直接GMV", "会话成本", "新客成本", "预测会话", "预测新客", "优先级", "渠道角色", "状态说明", "边界合规"]
ws.cell(1, 1, f"{ENTITY} · 渠道保底/上限/ROAS门槛校验与初始分配").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1): put(ws, 3, j, h, bold=True, fill=HDR)
for r, c in enumerate(CHANNELS, 4):
    status = "门槛未过，冻结至保底" if c["threshold_release"] > 0 else "承接再分配" if c["received"] > 0 else "超限下调" if c["cap_release"] > 0 else "维持校验盘"
    if r == 4:
        receive_formula = "=MIN(M4,$N$10)"
    else:
        receive_formula = f"=MIN(M{r},MAX($N$10-SUM($O$4:O{r-1}),0))"
    vals = [
        c["name"], f2(c["initial"]), f2(c["floor"]), f2(c["cap"]), float(c["base_threshold"]), float(c["uplift"]),
        (f"=E{r}+F{r}", float(c["uplifted_threshold"])), float(c["predicted_roas"]),
        (f"=IF(H{r}>=G{r},1,0)", 1 if c["threshold_pass"] else 0),
        (f"=MAX(B{r}-D{r},0)", f2(c["cap_release"])),
        (f"=IF(I{r}=0,MAX(B{r}-J{r}-C{r},0),0)", f2(c["threshold_release"])),
        (f"=B{r}-J{r}-K{r}", f2(c["validated"])),
        (f"=IF(I{r}=1,MAX(D{r}-L{r},0),0)", f2(c["headroom"])),
        (f"=J{r}+K{r}", f2(c["release"])),
        (receive_formula, f2(c["received"])),
        (f"=L{r}+O{r}", f2(c["final"])),
        (f"=P{r}/$P$10", float(c["share"])),
        (f"=P{r}*H{r}", f2(c["direct_gmv"])),
        float(c["cps"]), float(c["cac"]),
        (f"=ROUND(P{r}/S{r},0)", c["sessions"]),
        (f"=ROUND(P{r}/T{r},0)", c["new_customers"]),
        c["priority"], c["role"],
        (f"=IF(K{r}>0,\"门槛未过，冻结至保底\",IF(J{r}>0,\"超限下调\",IF(O{r}>0,\"承接再分配\",\"维持校验盘\")))", status),
        (f"=IF(AND(P{r}>=C{r},P{r}<=D{r}),1,0)", 1),
    ]
    fmts = {2: NUM2, 3: NUM2, 4: NUM2, 5: ROAS4, 6: ROAS4, 7: ROAS4, 8: ROAS4, 9: INT, 10: NUM2, 11: NUM2, 12: NUM2, 13: NUM2, 14: NUM2, 15: NUM2, 16: NUM2, 17: PCT6, 18: NUM2, 19: NUM2, 20: NUM2, 21: INT, 22: INT, 23: INT, 26: INT}
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=fmts.get(j))
put(ws, 10, 1, "合计", bold=True)
for col, val, fmt in [
    (2, f2(TOTAL_BUDGET), NUM2), (3, f2(sum(c["floor"] for c in CHANNELS)), NUM2), (4, f2(sum(c["cap"] for c in CHANNELS)), NUM2),
    (9, sum(1 for c in CHANNELS if c["threshold_pass"]), INT), (10, f2(sum(c["cap_release"] for c in CHANNELS)), NUM2),
    (11, f2(sum(c["threshold_release"] for c in CHANNELS)), NUM2), (12, f2(VALIDATED_TOTAL), NUM2), (13, f2(sum(c["headroom"] for c in CHANNELS)), NUM2),
    (14, f2(RELEASE_TOTAL), NUM2), (15, f2(RECEIVED_TOTAL), NUM2), (16, f2(FINAL_TOTAL), NUM2), (17, 1.0, PCT6),
    (18, f2(DIRECT_GMV), NUM2), (21, SESSIONS_TOTAL, INT), (22, NEW_CUSTOMERS_TOTAL, INT), (26, len(CHANNELS), INT),
]:
    L = get_column_letter(col)
    put(ws, 10, col, (f"=SUM({L}4:{L}8)", val), fmt=fmt, bold=True)
autowidth(ws, [24, 15, 15, 15, 15, 12, 15, 12, 12, 14, 15, 15, 15, 14, 15, 15, 14, 16, 12, 12, 12, 12, 10, 36, 28, 12]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# Sheet: redistribution ledger
ws = wb.create_sheet("超限再分配")
ws.cell(1, 1, f"{ENTITY} · 超限释放与再分配流水").font = TF; ws.merge_cells("A1:H1")
summary = [
    ("初始盘合计", "='渠道门槛校验'!B10", f2(TOTAL_BUDGET)),
    ("校验后分配", "='渠道门槛校验'!L10", f2(VALIDATED_TOTAL)),
    ("释放池", "='渠道门槛校验'!N10", f2(RELEASE_TOTAL)),
    ("再分配承接", "='渠道门槛校验'!O10", f2(RECEIVED_TOTAL)),
    ("未承接余额", "=B5-B6", 0.0),
    ("最终分配合计", "='渠道门槛校验'!P10", f2(FINAL_TOTAL)),
    ("预算勾稽差", "=B8-B3", 0.0),
]
for row, (label, formula, expected) in enumerate(summary, 3):
    put(ws, row, 1, label, bold=True); put(ws, row, 2, (formula, expected), fmt=NUM2)
for j, h in enumerate(["渠道", "初始分配", "上限释放", "门槛冻结", "校验后分配", "可承接余量", "再分配接收", "最终分配"], 1): put(ws, 12, j, h, bold=True, fill=HDR)
for idx, c in enumerate(CHANNELS, 13):
    src = idx - 9
    vals = [
        (f"='渠道门槛校验'!A{src}", c["name"]), (f"='渠道门槛校验'!B{src}", f2(c["initial"])),
        (f"='渠道门槛校验'!J{src}", f2(c["cap_release"])), (f"='渠道门槛校验'!K{src}", f2(c["threshold_release"])),
        (f"='渠道门槛校验'!L{src}", f2(c["validated"])), (f"='渠道门槛校验'!M{src}", f2(c["headroom"])),
        (f"='渠道门槛校验'!O{src}", f2(c["received"])), (f"='渠道门槛校验'!P{src}", f2(c["final"])),
    ]
    for j, v in enumerate(vals, 1): put(ws, idx, j, v, fmt=NUM2 if j > 1 else None)
put(ws, 20, 1, "逐笔再分配流水", bold=True); ws.merge_cells("A20:H20")
for j, h in enumerate(["序号", "释放来源", "承接渠道", "金额", "来源释放校验", "承接校验", "说明"], 1): put(ws, 21, j, h, bold=True, fill=HDR)
ledger_formulas = [
    "=MIN(C15+D15,G13)",
    "=MIN(C16+D16,G13-D22)",
    "=G13-D22-D23",
    "=C17+D17-D24",
]
for i, ((src, dst, amount), formula) in enumerate(zip(LEDGER, ledger_formulas), 22):
    vals = [i - 21, src, dst, (formula, f2(amount)),
            (f"='渠道门槛校验'!N{next(x + 4 for x, c in enumerate(CHANNELS) if c['name'] == src)}", f2(source_release[src])),
            (f"='渠道门槛校验'!O{next(x + 4 for x, c in enumerate(CHANNELS) if c['name'] == dst)}", f2(receiver_need[dst])),
            "按来源行序与承接优先级瀑布拆分"]
    for j, v in enumerate(vals, 1): put(ws, i, j, v, fmt=NUM2 if j in (4, 5, 6) else INT if j == 1 else None)
put(ws, 27, 3, "合计", bold=True); put(ws, 27, 4, ("=SUM(D22:D25)", f2(RECEIVED_TOTAL)), fmt=NUM2, bold=True)
put(ws, 30, 1, "流水闭合校验", bold=True); ws.merge_cells("A30:F30")
for j, h in enumerate(["校验项", "左侧值", "右侧值", "差异", "结果", "说明"], 1): put(ws, 31, j, h, bold=True, fill=HDR)
redist_checks = [
    ("释放池=逐笔流水", "=B5", f2(RELEASE_TOTAL), "=D27", f2(RECEIVED_TOTAL), "释放来源与承接金额闭合"),
    ("校验后+释放=初始", "=B4+B5", f2(TOTAL_BUDGET), "=B3", f2(TOTAL_BUDGET), "先切出释放池"),
    ("校验后+承接=最终", "=B4+B6", f2(FINAL_TOTAL), "=B8", f2(FINAL_TOTAL), "承接后形成最终盘"),
]
for row, (name, lf, lv, rf, rv, note) in enumerate(redist_checks, 32):
    put(ws, row, 1, name); put(ws, row, 2, (lf, lv), fmt=NUM2); put(ws, row, 3, (rf, rv), fmt=NUM2)
    put(ws, row, 4, (f"=ROUND(B{row}-C{row},2)", 0.0), fmt=NUM2)
    put(ws, row, 5, (f"=IF(ABS(D{row})<0.005,\"通过\",\"失败\")", "通过")); put(ws, row, 6, note)
autowidth(ws, [24, 20, 20, 18, 18, 18, 54]); wrap_all(ws, 1)

# Sheet: talent scheduling
ws = wb.create_sheet("达人排期核算")
ws.cell(1, 1, f"{ENTITY} · 达人合作预算单列核算与集中投放排期").font = TF; ws.merge_cells("A1:L1")
th = ["达人ID", "达人", "平台", "合作类型", "费用", "预测GMV", "预测ROAS", "准入ROAS", "内容状态", "排期冲突", "入选标记", "入选费用"]
for j, h in enumerate(th, 1): put(ws, 3, j, h, bold=True, fill=HDR)
for r, t in enumerate(TALENTS, 4):
    vals = [t["id"], t["name"], t["platform"], t["kind"], f2(t["fee"]), f2(t["projected_gmv"]),
            (f"=F{r}/E{r}", float(t["roas"])), float(TALENT_MIN_ROAS), t["readiness"], t["conflict"],
            (f"=IF(AND(G{r}>=H{r},I{r}=\"就绪\",J{r}=\"无\"),1,0)", 1 if t["selected"] else 0),
            (f"=E{r}*K{r}", f2(t["fee"]) if t["selected"] else 0.0)]
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=NUM2 if j in (5, 6, 12) else ROAS4 if j in (7, 8) else INT if j == 11 else None)
put(ws, 13, 1, "候选池合计", bold=True); put(ws, 13, 5, ("=SUM(E4:E11)", f2(TALENT_POOL_COST)), fmt=NUM2, bold=True)
put(ws, 13, 11, ("=SUM(K4:K11)", len(SELECTED_TALENTS)), fmt=INT, bold=True); put(ws, 13, 12, ("=SUM(L4:L11)", f2(SELECTED_TALENT_COST)), fmt=NUM2, bold=True)
put(ws, 15, 1, "事件级排期", bold=True); ws.merge_cells("A15:H15")
eh = ["事件ID", "达人ID", "日期", "场次/内容", "候选费用", "阶段", "入选费用", "入选事件"]
for j, h in enumerate(eh, 1): put(ws, 16, j, h, bold=True, fill=HDR)
for r, e in enumerate(EVENTS, 17):
    vals = [e["id"], e["talent_id"], e["date"], e["title"], f2(e["fee"]), e["phase"],
            (f"=IF(VLOOKUP(B{r},$A$4:$K$11,11,FALSE)=1,E{r},0)", f2(e["selected_fee"])),
            (f"=IF(G{r}>0,1,0)", 1 if e["selected"] else 0)]
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt="yyyy-mm-dd" if j == 3 else NUM2 if j in (5, 7) else INT if j == 8 else None)
summary_row = 51
put(ws, summary_row, 1, "排期与预算汇总", bold=True); ws.merge_cells("A51:H51")
for j, h in enumerate(["项目", "数值", "口径"], 1): put(ws, 52, j, h, bold=True, fill=HDR)
talent_summary = [
    ("候选事件数", ("=COUNTA(A17:A48)", len(EVENTS)), INT, "候选池全部事件"),
    ("入选事件数", ("=SUM(H17:H48)", len(SELECTED_EVENTS)), INT, "入选达人对应事件"),
    ("入选事件费用", ("=SUM(G17:G48)", f2(SELECTED_EVENT_COST)), NUM2, "事件级费用合计"),
    ("达人入选费用", ("=L13", f2(SELECTED_TALENT_COST)), NUM2, "候选池费用合计"),
    ("达人专项最终分配", ("='渠道门槛校验'!P7", f2(TALENT_CHANNEL_FINAL)), NUM2, "渠道最终分配"),
    ("单列核算差异", ("=ROUND(B55-B57,2)", 0.0), NUM2, "事件费用-专项最终分配"),
]
for row, (label, valcell, fmt, note) in enumerate(talent_summary, 53):
    put(ws, row, 1, label); put(ws, row, 2, valcell, fmt=fmt); put(ws, row, 3, note)
put(ws, 61, 1, "阶段集中度", bold=True); ws.merge_cells("A61:F61")
for j, h in enumerate(["阶段", "入选费用", "费用占比", "入选事件数", "事件占比", "口径"], 1): put(ws, 62, j, h, bold=True, fill=HDR)
for row, phase in enumerate(PHASES, 63):
    cost, count = PHASE_COST[phase], PHASE_COUNT[phase]
    vals = [phase,
            (f"=SUMIF($F$17:$F$48,A{row},$G$17:$G$48)", f2(cost)),
            (f"=B{row}/$B$55", float(cost / SELECTED_EVENT_COST)),
            (f"=COUNTIFS($F$17:$F$48,A{row},$H$17:$H$48,1)", count),
            (f"=D{row}/$B$54", float(count / len(SELECTED_EVENTS))),
            "蓄水预热/种草转化/爆发冲刺"]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=NUM2 if j == 2 else PCT6 if j in (3, 5) else INT if j == 4 else None)
put(ws, 67, 1, "种草转化+爆发冲刺", bold=True)
put(ws, 67, 2, ("=B64+B65", f2(CONCENTRATION_COST)), fmt=NUM2, bold=True)
put(ws, 67, 3, ("=B67/$B$55", float(CONCENTRATION_RATIO)), fmt=PCT6, bold=True)
put(ws, 67, 4, ("=D64+D65", PHASE_COUNT["种草转化"] + PHASE_COUNT["爆发冲刺"]), fmt=INT, bold=True)
put(ws, 69, 1, "日期并发", bold=True); ws.merge_cells("A69:D69")
for j, h in enumerate(["日期", "入选达人场次数", "入选费用", "并发判定"], 1): put(ws, 70, j, h, bold=True, fill=HDR)
for row, d0 in enumerate(EVENT_DATES, 71):
    cnt, cost = DAILY_ACTIVE[d0], DAILY_COST[d0]
    vals = [d0,
            (f"=COUNTIFS($C$17:$C$48,A{row},$H$17:$H$48,1)", cnt),
            (f"=SUMIFS($G$17:$G$48,$C$17:$C$48,A{row},$H$17:$H$48,1)", f2(cost)),
            (f"=IF(B{row}<={MAX_DAILY_ACTIVE},\"通过\",\"超限\")", "通过")]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt="yyyy-mm-dd" if j == 1 else INT if j == 2 else NUM2 if j == 3 else None)
end_daily = 70 + len(EVENT_DATES)
put(ws, end_daily + 2, 1, "最大日并发", bold=True)
put(ws, end_daily + 2, 2, (f"=MAX(B71:B{end_daily})", MAX_CONCURRENCY), fmt=INT, bold=True)
put(ws, end_daily + 2, 3, MAX_DAILY_ACTIVE, fmt=INT)
put(ws, end_daily + 2, 4, (f"=IF(B{end_daily+2}<=C{end_daily+2},\"通过\",\"超限\")", "通过"))
autowidth(ws, [13, 12, 14, 28, 15, 15, 15, 12, 12, 26, 12, 15]); wrap_all(ws, 1); ws.freeze_panes = "A17"

# Sheet: inventory and KPI reachability
ws = wb.create_sheet("货盘KPI可达性")
ws.cell(1, 1, f"{ENTITY} · 货盘库存约束与KPI可达性测算").font = TF; ws.merge_cells("A1:L1")
sh = ["SKU", "商品名称", "618价", "库存件数", "库存可售GMV", "需求占比", "预测需求GMV", "库存缺口", "库存余量", "可承接GMV", "需求满足率", "库存利用率"]
for j, h in enumerate(sh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
for r, s in enumerate(SKUS, 4):
    vals = [s["sku"], s["name"], f2(s["price"]), s["stock"],
            (f"=C{r}*D{r}", f2(s["capacity"])), float(s["mix"]),
            (f"='渠道门槛校验'!$R$10*F{r}", f2(s["demand"])),
            (f"=MAX(G{r}-E{r},0)", f2(s["shortage"])),
            (f"=MAX(E{r}-G{r},0)", f2(s["surplus"])),
            (f"=MIN(G{r},E{r})", f2(s["supported"])),
            (f"=J{r}/G{r}", float(s["fulfilment"])),
            (f"=J{r}/E{r}", float(s["capacity_utilization"]))]
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=NUM2 if j in (3, 5, 7, 8, 9, 10) else INT if j == 4 else PCT6 if j in (6, 11, 12) else None)
put(ws, 11, 1, "合计", bold=True)
for col, val, fmt in [(5, f2(SKU_CAPACITY_TOTAL), NUM2), (6, 1.0, PCT6), (7, f2(DIRECT_GMV), NUM2), (8, f2(SKU_SHORTAGE_TOTAL), NUM2), (9, f2(SKU_SURPLUS_TOTAL), NUM2), (10, f2(REACHABLE_GMV), NUM2)]:
    L = get_column_letter(col); put(ws, 11, col, (f"=SUM({L}4:{L}9)", val), fmt=fmt, bold=True)
put(ws, 14, 1, "KPI可达性", bold=True); ws.merge_cells("A14:F14")
for j, h in enumerate(["指标", "目标/门槛", "预测/可达", "达成率", "判定", "口径"], 1): put(ws, 15, j, h, bold=True, fill=HDR)
kpi_rows = [
    ("增量GMV", f2(GMV_TARGET), ("=J11", f2(REACHABLE_GMV)), float(GMV_ATTAINMENT), "库存约束后的可承接GMV"),
    ("增量会话", SESSION_TARGET, ("='渠道门槛校验'!U10", SESSIONS_TOTAL), float(SESSION_ATTAINMENT), "按渠道最终分配/会话成本取整"),
    ("新客", NEW_CUSTOMER_TARGET, ("='渠道门槛校验'!V10", NEW_CUSTOMERS_TOTAL), float(NEW_CUSTOMER_ATTAINMENT), "按渠道最终分配/新客成本取整"),
    ("组合ROAS", float(PORTFOLIO_ROAS_THRESHOLD), ("=J11/'渠道门槛校验'!P10", float(INVENTORY_ROAS)), float(ROAS_ATTAINMENT), "库存调整后GMV/最终预算"),
]
for row, (metric, target, proj, attain, note) in enumerate(kpi_rows, 16):
    put(ws, row, 1, metric); put(ws, row, 2, target, fmt=NUM2 if row == 16 else INT if row in (17, 18) else ROAS4)
    put(ws, row, 3, proj, fmt=NUM2 if row == 16 else INT if row in (17, 18) else ROAS4)
    put(ws, row, 4, (f"=C{row}/B{row}", attain), fmt=PCT6)
    put(ws, row, 5, (f"=IF(D{row}>=1,\"通过\",\"未通过\")", "通过")); put(ws, row, 6, note)
put(ws, 20, 1, "综合判定", bold=True); put(ws, 20, 2, ("=COUNTIF(E16:E19,\"通过\")", KPI_PASS_COUNT), fmt=INT)
put(ws, 20, 3, ("=IF(B20=4,\"可达\",\"存在缺口\")", "可达")); put(ws, 20, 4, ("=B20/4", KPI_PASS_COUNT / 4), fmt=PCT6)
put(ws, 23, 1, "库存桥接", bold=True); ws.merge_cells("A23:F23")
for j, h in enumerate(["项目", "金额", "说明"], 1): put(ws, 24, j, h, bold=True, fill=HDR)
inventory_bridge = [
    ("直接预测GMV", ("='渠道门槛校验'!R10", f2(DIRECT_GMV)), "未扣库存约束"),
    ("库存缺口", ("=H11", f2(SKU_SHORTAGE_TOTAL)), "主要集中在SKU-04/SKU-05/SKU-06"),
    ("可承接GMV", ("=J11", f2(REACHABLE_GMV)), "直接GMV-库存缺口"),
    ("桥接差异", ("=ROUND(B25-B26-B27,2)", 0.0), "必须为0"),
]
for row, (label, valcell, note) in enumerate(inventory_bridge, 25):
    put(ws, row, 1, label); put(ws, row, 2, valcell, fmt=NUM2); put(ws, row, 3, note)
autowidth(ws, [12, 34, 13, 13, 17, 13, 17, 15, 15, 17, 14, 14]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# Sheet: ROAS and GMV validation
ws = wb.create_sheet("ROAS与GMV复算")
ws.cell(1, 1, f"{ENTITY} · ROAS门槛上浮与GMV复算").font = TF; ws.merge_cells("A1:H1")
rh = ["渠道", "最终分配", "预测ROAS", "直接GMV", "上浮后门槛", "门槛判定", "预算占比", "GMV占比"]
for j, h in enumerate(rh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
for idx, c in enumerate(CHANNELS, 4):
    src = idx
    vals = [
        (f"='渠道门槛校验'!A{src}", c["name"]), (f"='渠道门槛校验'!P{src}", f2(c["final"])),
        (f"='渠道门槛校验'!H{src}", float(c["predicted_roas"])), (f"=B{idx}*C{idx}", f2(c["direct_gmv"])),
        (f"='渠道门槛校验'!G{src}", float(c["uplifted_threshold"])),
        (f"=IF(C{idx}>=E{idx},\"通过\",\"未通过\")", "通过" if c["threshold_pass"] else "未通过"),
        (f"=B{idx}/$B$10", float(c["share"])), (f"=D{idx}/$D$10", float(c["direct_gmv"] / DIRECT_GMV)),
    ]
    for j, v in enumerate(vals, 1): put(ws, idx, j, v, fmt=NUM2 if j in (2, 4) else ROAS4 if j in (3, 5) else PCT6 if j in (7, 8) else None)
put(ws, 10, 1, "合计", bold=True)
for col, val, fmt in [(2, f2(FINAL_TOTAL), NUM2), (4, f2(DIRECT_GMV), NUM2), (7, 1.0, PCT6), (8, 1.0, PCT6)]:
    L = get_column_letter(col); put(ws, 10, col, (f"=SUM({L}4:{L}8)", val), fmt=fmt, bold=True)
put(ws, 13, 1, "组合校验", bold=True); ws.merge_cells("A13:D13")
for j, h in enumerate(["项目", "数值", "门槛/比较", "结果"], 1): put(ws, 14, j, h, bold=True, fill=HDR)
portfolio_rows = [
    ("直接加权ROAS", ("=D10/B10", float(DIRECT_ROAS)), float(PORTFOLIO_ROAS_THRESHOLD), ("=IF(B15>=C15,\"通过\",\"未通过\")", "通过")),
    ("库存缺口", ("='货盘KPI可达性'!H11", f2(SKU_SHORTAGE_TOTAL)), 0.0, None),
    ("库存调整后可承接GMV", ("='货盘KPI可达性'!J11", f2(REACHABLE_GMV)), f2(GMV_TARGET), ("=IF(B17>=C17,\"通过\",\"未通过\")", "通过")),
    ("库存调整后组合ROAS", ("=B17/B10", float(INVENTORY_ROAS)), float(PORTFOLIO_ROAS_THRESHOLD), ("=IF(B18>=C18,\"通过\",\"未通过\")", "通过")),
    ("大促门槛上浮逻辑", ("=COUNTIF(F4:F8,\"未通过\")", 1), 1, ("=IF(B19=C19,\"识别正确\",\"识别异常\")", "识别正确")),
]
for row, (label, valcell, compare, result) in enumerate(portfolio_rows, 15):
    put(ws, row, 1, label); put(ws, row, 2, valcell, fmt=NUM2 if row in (16, 17) else ROAS4 if row in (15, 18) else INT)
    put(ws, row, 3, compare, fmt=NUM2 if row == 17 else ROAS4 if row in (15, 18) else INT)
    if result: put(ws, row, 4, result)
autowidth(ws, [24, 17, 14, 18, 15, 14, 14, 14]); wrap_all(ws, 1)

# Sheet: closure checks
ws = wb.create_sheet("预算勾稽闭合")
ws.cell(1, 1, f"{ENTITY} · 预算、计数、排期与KPI勾稽闭合").font = TF; ws.merge_cells("A1:F1")
for j, h in enumerate(["校验项", "左侧值", "右侧值", "差异", "结果", "口径"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
checks = [
    ("初始盘=总预算", "='渠道门槛校验'!B10", f2(TOTAL_BUDGET), "='分配结论总览'!B3", f2(TOTAL_BUDGET), "校验前初始盘合计", "money"),
    ("校验后+释放=初始", "='渠道门槛校验'!L10+'渠道门槛校验'!N10", f2(TOTAL_BUDGET), "='渠道门槛校验'!B10", f2(TOTAL_BUDGET), "上限/门槛切分", "money"),
    ("释放池=再分配承接", "='渠道门槛校验'!N10", f2(RELEASE_TOTAL), "='渠道门槛校验'!O10", f2(RECEIVED_TOTAL), "超限再分配", "money"),
    ("最终分配=总预算", "='渠道门槛校验'!P10", f2(FINAL_TOTAL), "='分配结论总览'!B3", f2(TOTAL_BUDGET), "预算勾稽差=0", "money"),
    ("渠道计数闭合", "=COUNTA('渠道门槛校验'!A4:A8)", len(CHANNELS), "=5", len(CHANNELS), "5个渠道/专项", "count"),
    ("渠道边界合规计数", "=SUM('渠道门槛校验'!Z4:Z8)", len(CHANNELS), "=5", len(CHANNELS), "最终分配均在保底/上限内", "count"),
    ("达人入选成本=专项最终分配", "='达人排期核算'!L13", f2(SELECTED_TALENT_COST), "='渠道门槛校验'!P7", f2(TALENT_CHANNEL_FINAL), "达人预算单列", "money"),
    ("达人事件成本=入选成本", "='达人排期核算'!B55", f2(SELECTED_EVENT_COST), "='达人排期核算'!B56", f2(SELECTED_TALENT_COST), "事件级费用闭合", "money"),
    ("达人事件计数闭合", "='达人排期核算'!B54+COUNTIF('达人排期核算'!H17:H48,0)", len(EVENTS), "='达人排期核算'!B53", len(EVENTS), "入选+未入选=候选事件", "count"),
    ("阶段费用闭合", "=SUM('达人排期核算'!B63:B65)", f2(SELECTED_EVENT_COST), "='达人排期核算'!B55", f2(SELECTED_EVENT_COST), "三阶段合计", "money"),
    ("日期费用闭合", f"=SUM('达人排期核算'!C71:C{end_daily})", f2(SELECTED_EVENT_COST), "='达人排期核算'!B55", f2(SELECTED_EVENT_COST), "逐日费用合计", "money"),
    ("SKU需求占比闭合", "='货盘KPI可达性'!F11", 1.0, "=1", 1.0, "需求结构合计100%", "pct"),
    ("SKU需求GMV=直接GMV", "='货盘KPI可达性'!G11", f2(DIRECT_GMV), "='渠道门槛校验'!R10", f2(DIRECT_GMV), "货盘需求桥接", "money"),
    ("可承接+缺口=直接GMV", "='货盘KPI可达性'!J11+'货盘KPI可达性'!H11", f2(DIRECT_GMV), "='渠道门槛校验'!R10", f2(DIRECT_GMV), "库存约束", "money"),
    ("KPI通过项闭合", "=COUNTIF('货盘KPI可达性'!E16:E19,\"通过\")", KPI_PASS_COUNT, "=4", KPI_PASS_COUNT, "GMV/会话/新客/ROAS", "count"),
    ("门槛未过渠道计数", "=COUNTIF('ROAS与GMV复算'!F4:F8,\"未通过\")", 1, "=1", 1, "仅小红书内容种草", "count"),
]
fmt_by_kind = {"money": NUM2, "count": INT, "pct": PCT6}
for row, (name, lf, lv, rf, rv, note, kind) in enumerate(checks, 4):
    row_fmt = fmt_by_kind[kind]
    put(ws, row, 1, name); put(ws, row, 2, (lf, lv), fmt=row_fmt)
    put(ws, row, 3, (rf, rv), fmt=row_fmt)
    put(ws, row, 4, (f"=ROUND(B{row}-C{row},6)", 0.0), fmt="0.000000")
    put(ws, row, 5, (f"=IF(ABS(D{row})<0.000001,\"通过\",\"失败\")", "通过")); put(ws, row, 6, note)
autowidth(ws, [34, 22, 22, 14, 12, 44]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# Sheet: methodology and snapshots
ws = wb.create_sheet("口径说明")
ws.cell(1, 1, f"{ENTITY} · 口径说明与源数据快照").font = TF; ws.merge_cells("A1:K1")
notes = [
    ("预算边界", "本报告只分配618大促增量传播预算，不重排年度常规预算；总额3,600,000.00元为追加盘"),
    ("冲刺窗口", "2027-05-08至2027-06-18，共42天；蓄水预热/种草转化/爆发冲刺分别为17/14/11天"),
    ("校验顺序", "上限校验→ROAS门槛冻结→释放池→按优先级再分配→最终分配"),
    ("大促门槛", "渠道大促ROAS门槛=基础门槛+上浮值；预测ROAS低于门槛冻结至保底"),
    ("再分配", "只有门槛通过且未满上限的渠道可承接；优先级数值小者先承接"),
    ("达人专项", "达人合同费用单列；入选条件为预测ROAS≥3.20、内容就绪且无排期冲突"),
    ("库存口径", "SKU可承接GMV=min(预测需求,库存可售GMV)，不假设跨SKU替代"),
    ("精度口径", "金额用Decimal+ROUND_HALF_UP保留2位；百分比格式0.000000%"),
    ("平台能力选项数量/顺序以领取时为准", "按form_extra.json索引核对"),
]
for j, h in enumerate(["规则", "说明"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
for row, (a, b) in enumerate(notes, 4): put(ws, row, 1, a); put(ws, row, 2, b)
put(ws, 15, 1, "渠道输入快照", bold=True); ws.merge_cells("A15:K15")
snap_headers = ["渠道", "初始分配", "保底", "上限", "基础门槛", "上浮", "预测ROAS", "会话成本", "新客成本", "优先级", "角色"]
for j, h in enumerate(snap_headers, 1): put(ws, 16, j, h, bold=True, fill=HDR)
for r, c in enumerate(CHANNELS, 17):
    vals = [c["name"], f2(c["initial"]), f2(c["floor"]), f2(c["cap"]), float(c["base_threshold"]), float(c["uplift"]), float(c["predicted_roas"]), float(c["cps"]), float(c["cac"]), c["priority"], c["role"]]
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=NUM2 if j in (2, 3, 4, 8, 9) else ROAS4 if j in (5, 6, 7) else INT if j == 10 else None)
put(ws, 24, 1, "SKU输入快照", bold=True); ws.merge_cells("A24:E24")
for j, h in enumerate(["SKU", "商品名称", "618价", "库存件数", "需求占比"], 1): put(ws, 25, j, h, bold=True, fill=HDR)
for r, s in enumerate(SKUS, 26):
    vals = [s["sku"], s["name"], f2(s["price"]), s["stock"], float(s["mix"])]
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=NUM2 if j == 3 else INT if j == 4 else PCT6 if j == 5 else None)
put(ws, 34, 1, "达人候选快照", bold=True); ws.merge_cells("A34:J34")
for j, h in enumerate(["达人ID", "达人", "平台", "合作类型", "费用", "预测GMV", "准入ROAS", "内容状态", "排期冲突"], 1): put(ws, 35, j, h, bold=True, fill=HDR)
for r, t in enumerate(TALENTS, 36):
    vals = [t["id"], t["name"], t["platform"], t["kind"], f2(t["fee"]), f2(t["projected_gmv"]), float(TALENT_MIN_ROAS), t["readiness"], t["conflict"]]
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=NUM2 if j in (5, 6) else ROAS4 if j == 7 else None)
put(ws, 46, 1, "排期池快照", bold=True); ws.merge_cells("A46:F46")
for j, h in enumerate(["事件ID", "达人ID", "日期", "场次/内容", "费用", "阶段"], 1): put(ws, 47, j, h, bold=True, fill=HDR)
for r, e in enumerate(EVENTS, 48):
    vals = [e["id"], e["talent_id"], e["date"], e["title"], f2(e["fee"]), e["phase"]]
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt="yyyy-mm-dd" if j == 3 else NUM2 if j == 5 else None)
autowidth(ws, [26, 18, 16, 16, 14, 14, 14, 14, 14, 12, 42]); wrap_all(ws, 1)

# Save and independent readback validation.
deliverable_name = "618大促增量传播预算分配报告.xlsx"
path = os.path.join(DEL, deliverable_name)
formula_count = len(EXPECT)
formula_semantics_max_error = validate_formula_semantics(wb)
save_cached(wb, path)
wv = openpyxl.load_workbook(path, data_only=True); wf = openpyxl.load_workbook(path, data_only=False)
actual_formulas = sum(1 for s in wf for row in s for c in row if c.data_type == "f")
assert actual_formulas == formula_count, (actual_formulas, formula_count)
errors = []
for (s, coord), exp in EXPECT.items():
    got = wv[s][coord].value
    if isinstance(got, datetime): got = float(excel_serial(got))
    elif isinstance(got, date): got = float(excel_serial(got))
    ok = (got == exp) if isinstance(exp, str) else (got is not None and abs(float(got) - float(exp)) < 1e-8)
    if not ok: errors.append((s, coord, exp, got))
assert not errors, errors[:10]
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
# Recompute final allocation and key KPI from readback values.
ch = wv["渠道门槛校验"]
assert round(ch["P10"].value, 2) == float(FINAL_TOTAL)
assert round(ch["N10"].value, 2) == float(RELEASE_TOTAL)
assert round(ch["O10"].value, 2) == float(RECEIVED_TOTAL)
assert round(wv["货盘KPI可达性"]["J11"].value, 2) == float(REACHABLE_GMV)
assert wv["货盘KPI可达性"]["C20"].value == "可达"

# ---------- stats, spec, docs and forbidden-brand scan ----------
TODAY = date.today().isoformat()
channel_by_name = {c["name"]: c for c in CHANNELS}
final_ids = {c["name"]: f2(c["final"]) for c in CHANNELS}
initial_ids = {c["name"]: f2(c["initial"]) for c in CHANNELS}
release_ids = {c["name"]: f2(c["release"]) for c in CHANNELS}
received_ids = {c["name"]: f2(c["received"]) for c in CHANNELS}
CLOSURE_DIFFS = {
    "initial_budget": float(sum(c["initial"] for c in CHANNELS) - TOTAL_BUDGET),
    "validated_release_initial": float(VALIDATED_TOTAL + RELEASE_TOTAL - TOTAL_BUDGET),
    "release_received": float(RELEASE_TOTAL - RECEIVED_TOTAL),
    "final_budget": float(FINAL_TOTAL - TOTAL_BUDGET),
    "talent_cost_channel": float(SELECTED_TALENT_COST - TALENT_CHANNEL_FINAL),
    "talent_event_cost": float(SELECTED_EVENT_COST - SELECTED_TALENT_COST),
    "talent_gmv_channel": float(SELECTED_TALENT_GMV - TALENT_CHANNEL_DIRECT_GMV),
    "phase_cost": float(sum(PHASE_COST.values()) - SELECTED_EVENT_COST),
    "phase_count": sum(PHASE_COUNT.values()) - len(SELECTED_EVENTS),
    "sku_mix": float(sum(s["mix"] for s in SKUS) - Decimal("1.00")),
    "sku_demand_direct_gmv": float(sum(s["demand"] for s in SKUS) - DIRECT_GMV),
    "inventory_bridge": float(REACHABLE_GMV + SKU_SHORTAGE_TOTAL - DIRECT_GMV),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()), CLOSURE_DIFFS

skill_desc = "整合营销传播工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖营销传播目标设定、渠道策略制定、预算分配与约束校验、传播内容一致性核验与效果复盘的全链路管理。"
roles = "品牌营销经理、整合营销专员、媒介采购经理、增长运营经理、市场部经理"
ability_options = "传播渠道预算分配 ||| 保底/上限/ROAS门槛约束校验 ||| 达人合作预算单列核算 ||| 超限再分配算法执行 ||| KPI可达性测算"

fmt_money = lambda x: f"{float(x):,.2f}"
fmt_int = lambda x: f"{int(x):,}"
phase_text = "；".join(f"{p}{f2(PHASE_COST[p]):,.2f}元/{PHASE_COUNT[p]}场" for p in PHASES)
ledger_text = "；".join(f"{s}→{d}{f2(a):,.2f}元" for s, d, a in LEDGER)
shortage_skus = "、".join(f"{s['sku']}（{f2(s['shortage']):,.2f}元）" for s in SKUS if s["shortage"] > 0)

prompt = f"""你是{ENTITY}品牌营销经理。2027年618大促增量传播预算为{fmt_money(TOTAL_BUDGET)}元，这是在年度常规预算之外单独追加的冲刺盘，执行窗口为2027-05-08至2027-06-18，共42天。请输出《618大促增量传播预算分配报告.xlsx》，供品牌营销、媒介采购、增长运营和达人投放排期会使用。

现提供：附件01_618增量预算规则与KPI口径.xlsx；附件02_渠道初始盘与效能预测.xlsx；附件03_达人候选资源与集中排期池.xlsx；附件04_大促货盘库存与需求结构.xlsx；附件05_ROAS上浮校验与再分配规则.xlsx。

请完成：①把初始分配盘先按渠道保底/上限校验，再按“基础ROAS门槛+大促上浮值”逐渠道校验，预测ROAS未达上浮后门槛的渠道冻结至保底，超限部分和冻结部分进入释放池；②按再分配优先级把释放池分配给门槛通过且未满上限的渠道，单渠道承接不得超过可承接余量，最终分配合计必须等于{fmt_money(TOTAL_BUDGET)}元；③达人合作预算单列核算，从候选池筛选预测ROAS达标、内容就绪且无排期冲突的达人，按事件级费用核对入选成本，输出蓄水预热/种草转化/爆发冲刺三阶段集中排期，同一日期入选达人不得超过{MAX_DAILY_ACTIVE}个；④按SKU需求占比与库存可售GMV逐项测算可承接GMV，不得把库存缺口计入可达GMV；⑤测算增量GMV、增量会话、新客和库存调整后组合ROAS的KPI可达性，所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；⑥给出计数、费用、阶段、日期并发、货盘与预算勾稽，所有勾稽差必须为0。

注意：本题是618大促增量预算的4-6周短周期冲刺分配，不是年度常规预算的全年节奏分配；不要改动年度常规预算，也不要把达人费用摊入媒介渠道。附件只提供输入与规则，最终结论必须由你复算得出。"""

golden = f"""《618大促增量传播预算分配报告》目标结论
（{ENTITY} · 618大促增量预算 · 2027-05-08至2027-06-18）

一、预算分配结论
618增量预算总额为{fmt_money(TOTAL_BUDGET)}元，与年度常规预算隔离。初始分配盘合计{fmt_money(TOTAL_BUDGET)}元。上限校验释放微信私域再营销60,000.00元、达人合作专项100,000.00元；小红书内容种草预测ROAS为3.280000，低于上浮后门槛3.350000，从初始520,000.00元冻结至保底320,000.00元，释放200,000.00元。释放池合计{fmt_money(RELEASE_TOTAL)}元。按优先级再分配后，天猫站内效果广告承接350,000.00元，抖音电商信息流承接10,000.00元，未承接余额0.00元。

最终分配为：天猫站内效果广告{fmt_money(channel_by_name['天猫站内效果广告']['final'])}元、抖音电商信息流{fmt_money(channel_by_name['抖音电商信息流']['final'])}元、微信私域再营销{fmt_money(channel_by_name['微信私域再营销']['final'])}元、达人合作专项{fmt_money(channel_by_name['达人合作专项']['final'])}元、小红书内容种草{fmt_money(channel_by_name['小红书内容种草']['final'])}元；合计{fmt_money(FINAL_TOTAL)}元，预算勾稽差0.00元。逐笔流水为{ledger_text}。

二、ROAS门槛上浮校验
五个渠道的上浮后门槛分别为4.400000、3.950000、4.500000、3.350000、3.350000。天猫、抖音、微信、达人均通过；小红书预测ROAS低于门槛0.070000，仅保留保底预算，不得承接追加。直接预测GMV为{fmt_money(DIRECT_GMV)}元，直接加权ROAS为{float(DIRECT_ROAS):.6f}。

三、达人合作单列与集中排期
候选池8名达人、32场候选事件、候选费用{fmt_money(TALENT_POOL_COST)}元。D08预测ROAS仅2.375000且内容待定、存在排期冲突，不入选；其余7名达人入选，入选费用{fmt_money(SELECTED_TALENT_COST)}元，与达人合作专项最终分配完全一致。事件级入选费用同为{fmt_money(SELECTED_EVENT_COST)}元，入选29场，未入选3场。阶段费用为{phase_text}；种草转化+爆发冲刺费用{fmt_money(CONCENTRATION_COST)}元，占入选费用{float(CONCENTRATION_RATIO)*100:.6f}%。最大同日并发{MAX_CONCURRENCY}场，低于上限{MAX_DAILY_ACTIVE}场。

四、货盘库存约束
SKU需求占比合计100.000000%，按直接GMV映射的需求合计{fmt_money(DIRECT_GMV)}元。库存可售GMV合计{fmt_money(SKU_CAPACITY_TOTAL)}元，但SKU结构不完全匹配：库存缺口合计{fmt_money(SKU_SHORTAGE_TOTAL)}元，其中{shortage_skus}；SKU-01至SKU-03合计余量{fmt_money(SKU_SURPLUS_TOTAL)}元。按SKU逐项取min后，可承接GMV为{fmt_money(REACHABLE_GMV)}元，桥接关系“可承接{fmt_money(REACHABLE_GMV)}+缺口{fmt_money(SKU_SHORTAGE_TOTAL)}=直接GMV{fmt_money(DIRECT_GMV)}”闭合。

五、KPI可达性
库存调整后可承接GMV为{fmt_money(REACHABLE_GMV)}元，对{fmt_money(GMV_TARGET)}元目标的达成率为{float(GMV_ATTAINMENT)*100:.6f}%；预测会话{fmt_int(SESSIONS_TOTAL)}，达成率{float(SESSION_ATTAINMENT)*100:.6f}%；预测新客{fmt_int(NEW_CUSTOMERS_TOTAL)}，达成率{float(NEW_CUSTOMER_ATTAINMENT)*100:.6f}%；库存调整后组合ROAS为{float(INVENTORY_ROAS):.6f}，高于4.300000门槛，达成率{float(ROAS_ATTAINMENT)*100:.6f}%。四项KPI全部通过，综合判定为可达，但SKU-04/SKU-05/SKU-06库存是618窗口的首要补货或需求转移风险。

六、交付要求
交付物须保留渠道校验、超限再分配、达人候选筛选、事件排期、日期并发、SKU库存约束、KPI可达性和预算勾稽。渠道计数5个、候选达人8名、候选事件32场、入选达人7名、入选事件29场、SKU6个、KPI4项必须全部闭合，所有勾稽差为0.00。"""

steps = [
    "锁定预算边界：确认3,600,000.00元为618大促增量盘，窗口为2027-05-08至2027-06-18，不触碰年度常规预算。",
    "执行渠道校验：按保底/上限检查初始盘，再用基础ROAS门槛+大促上浮值逐渠道判定；未过门槛渠道冻结至保底。",
    "执行超限再分配：汇总超限释放与门槛冻结释放，按优先级和可承接余量瀑布分配，核对释放池、承接额和最终预算勾稽。",
    "核算达人专项：按预测ROAS、内容状态和排期冲突筛选达人，按事件级费用单列核算，并验证三阶段集中度与同日并发上限。",
    "测算库存约束：用直接GMV×SKU需求占比得到预测需求，与库存可售GMV逐项取小，识别库存缺口和可承接GMV。",
    "完成KPI与闭合：测算GMV、会话、新客、组合ROAS可达性，复核渠道、达人、事件、阶段、日期、SKU和预算计数/金额勾稽差均为0。",
]

rubrics = [
    ["增量预算边界与短周期冲刺场景识别正确", "明确3,600,000.00元是618大促增量追加盘，窗口2027-05-08至2027-06-18共42天；不得按年度常规预算全年节奏处理", "本题核心是大促增量预算的短周期冲刺分配，预算边界错误会导致全部口径偏离", "附件01预算总控/阶段日历、TASK场景说明、交付物口径说明", "窗口42天；阶段17/14/11天；预算3,600,000.00元，容差±0", "允许拆分预热、转化、爆发名称略有差异，但必须保持同一窗口和增量盘性质", "把本题写成年度常规预算、月均分配或全年度传播节奏——场景识别失败"],
    ["保底/上限与ROAS门槛上浮校验正确", "逐渠道计算大促ROAS门槛=基础门槛+上浮值；天猫/抖音/微信/达人通过，小红书未通过并冻结至保底320,000.00元", "门槛上浮是大促竞争环境下的约束校验，漏判会把低效增量继续投入", "附件02渠道初始盘、附件05上浮校验规则、交付物渠道门槛校验", "门槛为4.400000/3.950000/4.500000/3.350000/3.350000；小红书差0.070000，容差±0.000001", "允许调整表头顺序，但必须逐渠道保留基础门槛、上浮值、预测ROAS和判定", "只做预算数学分配、不做ROAS上浮，或让小红书继续承接追加——校验失败"],
    ["超限释放和再分配算法正确", "微信释放60,000.00元、达人释放100,000.00元、小红书冻结释放200,000.00元；释放池360,000.00元全部承接，天猫350,000.00元、抖音10,000.00元", "超限再分配必须按优先级和余量瀑布执行，不能主观拍脑袋重排", "附件05再分配算法、交付物超限再分配", "校验后分配3,240,000.00元；释放=承接=360,000.00元；未承接余额0.00元", "允许逐笔流水拆分顺序不同，只要来源、承接方和总额一致且不超过余量", "释放池有剩余未说明、突破上限、分配给未过门槛渠道或总额不闭合——算法失败"],
    ["最终预算分配与勾稽正确", "最终分配为天猫1,150,000.00、抖音860,000.00、微信420,000.00、达人850,000.00、小红书320,000.00元；合计3,600,000.00元", "最终分配是本题主交付，任何金额错误都会影响投放执行", "交付物分配结论总览/渠道门槛校验/预算勾稽闭合", "五渠道合计差0.00元；预算占比为31.944444%/23.888889%/11.666667%/23.611111%/8.888889%，容差±0.000001个百分点", "允许增加图示或排序，但金额、占比、合计必须可追溯", "只给比例不给金额、四舍五入导致合计不等、或遗漏达人专项——分配失败"],
    ["达人合作预算单列核算正确", "从8名候选达人中入选7名，入选费用850,000.00元，与达人专项最终分配一致；D08因ROAS、状态和冲突不入选", "达人费用必须单独核算，不能淹没在媒介渠道或只凭名气选择", "附件03达人候选池、交付物达人排期核算", "候选池930,000.00元；入选850,000.00元；准入ROAS3.200000；入选7名/未入选1名，容差±0", "允许用筛选矩阵替代嵌套公式，但准入条件和费用勾稽必须完整", "把达人费用摊入其他渠道、预选D08或入选成本与专项不等——单列核算失败"],
    ["达人集中投放排期正确", "入选29场，阶段费用为蓄水预热115,000.00元/7场、种草转化305,000.00元/11场、爆发冲刺430,000.00元/11场；转化+爆发占86.470588%", "618投放必须体现集中排期而非全年均匀铺排，阶段集中度直接影响转化势能", "附件03集中排期池、交付物达人排期核算", "候选事件32场、入选29场；种草+爆发735,000.00元；最大同日并发2场且≤4场，容差±0", "允许按场次或费用两种口径同时呈现，但三阶段合计必须闭合", "只看达人名单不看日期、阶段费用不闭合、同日并发超限或按全年月均排期——排期失败"],
    ["货盘库存约束与可承接GMV测算正确", "按SKU需求占比映射直接GMV17,033,100.00元；库存缺口351,599.00元，可承接GMV16,681,501.00元；可承接+缺口=直接GMV", "库存是大促短周期冲刺的硬约束，缺货GMV不能计为可达", "附件04货盘库存、交付物货盘KPI可达性", "SKU-04缺口62,634.00元、SKU-05缺口35,310.00元、SKU-06缺口253,655.00元；金额容差±0.01", "允许增加补货建议，但不得假设跨SKU替代或忽略结构性错配", "直接用库存总额掩盖SKU错配、把无库存需求计入GMV或桥接不平——库存测算失败"],
    ["KPI可达性测算完整正确", "GMV达成率102.972228%、会话104.441417%、新客102.996341%、库存调整后组合ROAS4.633750且高于4.300000；四项均通过，综合判定可达", "KPI可达性要把预算分配转化为管理层可决策的目标判断", "附件01KPI口径、交付物货盘KPI可达性/ROAS与GMV复算", "预测会话1,253,297、新客84,457、可承接GMV16,681,501.00元；百分比容差±0.000001个百分点", "允许补充分渠道KPI，但四项核心指标和综合判定不得缺失", "只算GMV不算会话/新客/ROAS，或用未扣库存GMV判定可达——KPI失败"],
    ["计数、金额、日期与统计闭合正确", "渠道5个、候选达人8名、候选事件32场、入选达人7名、入选事件29场、SKU6个、KPI4项；所有金额与计数勾稽差为0", "答案包用于执行和审计，闭合关系比叙述性结论更关键", "交付物预算勾稽闭合、达人排期核算、货盘KPI可达性", "阶段费用115,000+305,000+430,000=850,000；日期费用合计850,000；勾稽差0.00", "允许增加更多校验项，但不得改变分母、计数对象或精度", "漏做勾稽表、阶段/日期费用不等于专项、计数无法闭合或用约数——统计失败"],
    ["大促冲刺预算治理洞察与执行建议（加分项）", "提出至少1条基于实算结果的治理建议，如SKU-06缺口253,655.00元需补货或转移需求、小红书仅保保底、天猫已达上限、爆发冲刺占50.588235%", "加分项考察把预算底稿转化为618冲刺治理动作的能力", "交付物分配结论总览、超限再分配、货盘KPI可达性", "建议必须引用具体渠道、SKU、金额、场次或比例，不得为空泛表述", "允许等价洞察，如监控小红书3.280000预测ROAS或复盘达人D02低安全边际", "只复述结论、无数据支撑，或建议突破上限/绕过门槛——不构成加分"],
]

spec = {
    "tid": TID, "s2": "整合营销传播工作流", "s3": "分配传播渠道预算", "industry": "零售电商", "meta_hit": True,
    "skill_desc": skill_desc, "roles": roles, "ability_options": ability_options, "ability_pick": [0, 1, 2, 3, 4],
    "qualification": "9年母婴品牌整合营销、媒介预算治理与电商大促增长经验，主导过618/双11增量预算分配、达人集中投放排期、渠道ROAS门槛校验、库存约束下KPI可达性测算与跨部门预算复盘；熟悉保底/上限约束、超限再分配瀑布算法、达人费用单列核算和Decimal级财务勾稽，能够把渠道效率预测、货盘库存和大促目标转化为可审计、可执行的短周期预算分配报告。",
    "prompt": prompt,
    "attach_list": "附件01_618增量预算规则与KPI口径.xlsx；附件02_渠道初始盘与效能预测.xlsx；附件03_达人候选资源与集中排期池.xlsx；附件04_大促货盘库存与需求结构.xlsx；附件05_ROAS上浮校验与再分配规则.xlsx（5份）",
    "long_attach1": "本题需要5份附件，因为大促增量预算分配不是单表按比例切分。附件01固化预算性质、42天冲刺窗口、KPI目标和组合ROAS口径；附件02提供校验前初始盘、保底/上限、基础门槛、大促上浮和渠道效率输入；附件03提供达人候选、费用、准入条件、事件级排期和并发约束；附件04提供SKU价格、库存和需求结构，决定可承接GMV；附件05提供上限校验、ROAS冻结、释放池和再分配瀑布算法。缺任一附件，最终分配、达人排期、库存约束或KPI可达性均不能唯一复算。",
    "steps": steps,
    "golden": golden,
    "deliverable": "618大促增量传播预算分配报告.xlsx（deliverables/，8个工作表：分配结论总览/渠道门槛校验/超限再分配/达人排期核算/货盘KPI可达性/ROAS与GMV复算/预算勾稽闭合/口径说明，真实公式含OOXML缓存）",
    "long_attach2": "交付物含8张工作表：总览给出预算、窗口、最终渠道分配和KPI结论；渠道门槛校验保留初始盘、保底/上限、上浮门槛、冻结和最终分配；超限再分配保留释放池、承接余量和逐笔流水；达人排期核算保留候选筛选、事件费用、阶段集中度和日期并发；货盘KPI可达性保留SKU库存缺口与四项KPI；ROAS与GMV复算交叉验证渠道和组合门槛；预算勾稽闭合集中呈现计数、金额、日期和货盘桥接；口径说明保存规则和源数据快照。该底稿是大促投放审批、达人排期和库存协同的执行依据，压缩会丢失证据链。",
    "rubrics": rubrics,
    "online": False, "difficulty": "high", "position": "品牌营销经理"
}
json.dump(spec, open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

ability_text = ability_options.replace("|", "\\|") + " [5/5]"
task_md = f'''---
title: 分配传播渠道预算 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 分配传播渠道预算 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 整合营销传播工作流 |
| 三级Skill | 分配传播渠道预算 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 2027年618大促增量传播预算。预算总额{fmt_money(TOTAL_BUDGET)}元，是年度常规预算之外单独追加的增量盘；执行窗口为2027-05-08至2027-06-18，共42天。任务链路为渠道初始盘→保底/上限校验→大促ROAS门槛上浮校验→超限释放池→优先级再分配→达人合作单列与集中排期→库存约束下KPI可达性测算。

## 与同波T1区隔

- T1是年度常规传播预算分配，重点是全年节奏、月度/季度均衡和常规渠道组合。
- 本题是618大促增量预算分配，重点是4-6周短周期冲刺、爆发窗口集中投放、大促ROAS门槛上浮和库存硬约束。
- 本题不重排年度常规预算，不把常规盘与追加盘混用；达人费用在专项内单列核算。
- 判定参数、期间、排期密度和库存约束均为618冲刺专属，不能复用年度常规节奏结论。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一契约；原始能力为旧格式`[5/6]`，本包剥掉后缀后由构建器合成`[5/5]`，`ability_pick=[0,1,2,3,4]`。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 预算：总额{fmt_money(TOTAL_BUDGET)}元；初始盘合计{fmt_money(TOTAL_BUDGET)}元；校验后{fmt_money(VALIDATED_TOTAL)}元；释放池{fmt_money(RELEASE_TOTAL)}元；承接{fmt_money(RECEIVED_TOTAL)}元；最终合计{fmt_money(FINAL_TOTAL)}元。
- 最终分配：天猫{fmt_money(channel_by_name['天猫站内效果广告']['final'])}、抖音{fmt_money(channel_by_name['抖音电商信息流']['final'])}、微信{fmt_money(channel_by_name['微信私域再营销']['final'])}、达人{fmt_money(channel_by_name['达人合作专项']['final'])}、小红书{fmt_money(channel_by_name['小红书内容种草']['final'])}元。
- ROAS：直接GMV{fmt_money(DIRECT_GMV)}元；库存缺口{fmt_money(SKU_SHORTAGE_TOTAL)}元；可承接GMV{fmt_money(REACHABLE_GMV)}元；库存调整后组合ROAS{float(INVENTORY_ROAS):.6f}。
- 达人：候选8名/32场，入选7名/29场；入选费用{fmt_money(SELECTED_EVENT_COST)}元；种草转化+爆发冲刺占{float(CONCENTRATION_RATIO)*100:.6f}%；最大日并发{MAX_CONCURRENCY}场。
- KPI：GMV达成{float(GMV_ATTAINMENT)*100:.6f}%、会话{float(SESSION_ATTAINMENT)*100:.6f}%、新客{float(NEW_CUSTOMER_ATTAINMENT)*100:.6f}%、ROAS达成{float(ROAS_ATTAINMENT)*100:.6f}%，综合可达。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：{ATT_NAMES[0]}、{ATT_NAMES[1]}、{ATT_NAMES[2]}、{ATT_NAMES[3]}、{ATT_NAMES[4]}
- `deliverables/`（1）：{deliverable_name}（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 分配传播渠道预算 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 分配传播渠道预算

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 整合营销传播工作流 |
| 三级Skill | 分配传播渠道预算 |
| 场景 | 618大促增量预算：4-6周短周期冲刺、达人集中投放、大促ROAS门槛上浮、超限再分配、库存约束KPI可达性 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：传播渠道预算分配、保底/上限/ROAS门槛约束校验、达人合作预算单列核算、超限再分配算法执行、KPI可达性测算。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 预算总额{fmt_money(TOTAL_BUDGET)}元，属于年度常规预算之外的618大促增量追加盘。
- 冲刺窗口为2027-05-08至2027-06-18，共42天；蓄水预热17天、种草转化14天、爆发冲刺11天。
- 渠道校验顺序为上限校验→ROAS门槛冻结→释放池→按优先级再分配→最终分配。
- 达人专项单列核算；准入条件为预测ROAS≥3.20、内容就绪且无排期冲突；同日入选达人不超过4个。
- KPI可达性必须使用SKU库存约束后的可承接GMV，不把缺货需求计为可达。

## 与同波T1的实质区隔

T1是年度常规传播预算分配，关注全年节奏与常规渠道组合。本题是618大促增量预算分配，关注短周期冲刺、4-6周集中窗口、达人密集排期、大促ROAS门槛上浮、库存硬约束和爆发期转化承接。两者虽然同meta同s3，但期间、约束参数、判例、输出动作均不同；本题不复用年度常规分配结论。

## 关键数字（stats.json实算）

- 分配：初始{fmt_money(TOTAL_BUDGET)}元；校验后{fmt_money(VALIDATED_TOTAL)}元；释放{fmt_money(RELEASE_TOTAL)}元；承接{fmt_money(RECEIVED_TOTAL)}元；最终{fmt_money(FINAL_TOTAL)}元；预算勾稽差{CLOSURE_DIFFS['final_budget']:.2f}元。
- 最终渠道：天猫{fmt_money(channel_by_name['天猫站内效果广告']['final'])}元、抖音{fmt_money(channel_by_name['抖音电商信息流']['final'])}元、微信{fmt_money(channel_by_name['微信私域再营销']['final'])}元、达人{fmt_money(channel_by_name['达人合作专项']['final'])}元、小红书{fmt_money(channel_by_name['小红书内容种草']['final'])}元。
- 再分配流水：{ledger_text}。
- ROAS：小红书预测3.280000低于门槛3.350000；直接GMV{fmt_money(DIRECT_GMV)}元；库存调整后可承接GMV{fmt_money(REACHABLE_GMV)}元；库存调整后组合ROAS{float(INVENTORY_ROAS):.6f}。
- 达人：候选{len(TALENTS)}名/{len(EVENTS)}场/{fmt_money(TALENT_POOL_COST)}元；入选{len(SELECTED_TALENTS)}名/{len(SELECTED_EVENTS)}场/{fmt_money(SELECTED_EVENT_COST)}元；阶段费用{phase_text}；最大日并发{MAX_CONCURRENCY}场。
- 货盘：库存可售GMV{fmt_money(SKU_CAPACITY_TOTAL)}元；库存缺口{fmt_money(SKU_SHORTAGE_TOTAL)}元；缺口SKU为{shortage_skus}。
- KPI：GMV{float(GMV_ATTAINMENT)*100:.6f}%、会话{float(SESSION_ATTAINMENT)*100:.6f}%、新客{float(NEW_CUSTOMER_ATTAINMENT)*100:.6f}%、ROAS{float(ROAS_ATTAINMENT)*100:.6f}%；综合可达。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：{ATT_NAMES[0]}、{ATT_NAMES[1]}、{ATT_NAMES[2]}、{ATT_NAMES[3]}、{ATT_NAMES[4]}
- deliverables/：{deliverable_name}（{len(wb.sheetnames)}表）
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

stats_core = {
    "budget_total": f2(TOTAL_BUDGET), "initial_total": f2(TOTAL_BUDGET), "validated_total": f2(VALIDATED_TOTAL),
    "release_total": f2(RELEASE_TOTAL), "received_total": f2(RECEIVED_TOTAL), "final_total": f2(FINAL_TOTAL),
    "channel_count": len(CHANNELS), "channel_initial": initial_ids, "channel_final": final_ids,
    "channel_release": release_ids, "channel_received": received_ids,
    "channel_threshold_pass": {c["name"]: c["threshold_pass"] for c in CHANNELS},
    "channel_uplifted_threshold": {c["name"]: float(c["uplifted_threshold"]) for c in CHANNELS},
    "channel_predicted_roas": {c["name"]: float(c["predicted_roas"]) for c in CHANNELS},
    "channel_direct_gmv": {c["name"]: f2(c["direct_gmv"]) for c in CHANNELS},
    "channel_sessions": {c["name"]: c["sessions"] for c in CHANNELS},
    "channel_new_customers": {c["name"]: c["new_customers"] for c in CHANNELS},
    "direct_gmv": f2(DIRECT_GMV), "direct_roas": float(DIRECT_ROAS),
    "talent_candidate_count": len(TALENTS), "talent_selected_count": len(SELECTED_TALENTS), "talent_excluded_count": len(EXCLUDED_TALENTS),
    "talent_candidate_event_count": len(EVENTS), "talent_selected_event_count": len(SELECTED_EVENTS),
    "talent_pool_cost": f2(TALENT_POOL_COST), "talent_selected_cost": f2(SELECTED_TALENT_COST), "talent_selected_event_cost": f2(SELECTED_EVENT_COST),
    "talent_selected_projected_gmv": f2(SELECTED_TALENT_GMV), "talent_channel_direct_gmv": f2(TALENT_CHANNEL_DIRECT_GMV),
    "phase_cost": {p: f2(PHASE_COST[p]) for p in PHASES}, "phase_count": PHASE_COUNT,
    "conversion_burst_cost": f2(CONCENTRATION_COST), "conversion_burst_ratio": float(CONCENTRATION_RATIO),
    "max_daily_active": MAX_CONCURRENCY, "max_daily_active_limit": MAX_DAILY_ACTIVE,
    "sku_count": len(SKUS), "sku_capacity_total": f2(SKU_CAPACITY_TOTAL), "sku_demand_total": f2(DIRECT_GMV),
    "sku_shortage_total": f2(SKU_SHORTAGE_TOTAL), "sku_surplus_total": f2(SKU_SURPLUS_TOTAL), "reachable_gmv": f2(REACHABLE_GMV),
    "sku_shortage": {s["sku"]: f2(s["shortage"]) for s in SKUS}, "sku_supported_gmv": {s["sku"]: f2(s["supported"]) for s in SKUS},
    "gmv_target": f2(GMV_TARGET), "session_target": SESSION_TARGET, "new_customer_target": NEW_CUSTOMER_TARGET,
    "sessions_total": SESSIONS_TOTAL, "new_customers_total": NEW_CUSTOMERS_TOTAL,
    "gmv_attainment": float(GMV_ATTAINMENT), "session_attainment": float(SESSION_ATTAINMENT),
    "new_customer_attainment": float(NEW_CUSTOMER_ATTAINMENT), "inventory_roas": float(INVENTORY_ROAS),
    "portfolio_roas_threshold": float(PORTFOLIO_ROAS_THRESHOLD), "roas_attainment": float(ROAS_ATTAINMENT), "kpi_pass_count": KPI_PASS_COUNT,
}
stats = dict(stats_core)
stats.update({
    "tid": TID, "generated_date": TODAY, "window_start": WINDOW_START.isoformat(), "window_end": WINDOW_END.isoformat(), "window_days": WINDOW_DAYS,
    "redistribution_ledger": [{"source": s, "receiver": d, "amount": f2(a)} for s, d, a in LEDGER],
    "closure_differences": CLOSURE_DIFFS,
    "formula_count": formula_count, "formula_cached_count": cached, "formula_readback_errors": 0,
    "formula_semantics_max_error": formula_semantics_max_error, "formula_semantics_errors": 0,
    "deliverable_sheet_count": len(wb.sheetnames), "deliverable_sheets": wb.sheetnames,
    "percentage_precision": 6, "money_rounding": "Decimal+ROUND_HALF_UP, 2dp", "brand_scan_hits": brand_hits,
})
json.dump(stats, open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
print(json.dumps({"formulas": formula_count, "cached": cached, "readback_errors": 0, "formula_semantics_errors": 0, "stats": "tmp/stats.json", "final_total": stats["final_total"], "release_total": stats["release_total"], "reachable_gmv": stats["reachable_gmv"], "inventory_roas": stats["inventory_roas"], "kpi_pass_count": KPI_PASS_COUNT}, ensure_ascii=False))
