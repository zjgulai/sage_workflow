#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037484982767414 计算渠道库存需求（棉朵BloomBaby 多渠道目标库存测算）。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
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
from xlsx_common import autowidth, wrap_all

TID = "7709037484982767414"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
REPORT_DATE = date(2026, 12, 4)
PLAN_START = date(2026, 12, 7)
PLAN_END = date(2026, 12, 16)
HORIZON_DAYS = 10
HIGH_FILL, MED_FILL = 0.75, 0.95
HIGH_TARGET_FILL, MED_TARGET_FILL = 0.60, 0.90
HIGH_COVER, MED_COVER = 5.0, 8.0
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))
def pct6(x): return f"{float(x)*100:.6f}%"
def amt(x): return f"{float(x):,.2f}"
def qty(x): return f"{float(x):,.0f}"

CHANNELS = ["天猫", "京东", "抖音", "私域", "跨境"]
PRIORITY_ORDER = ["天猫", "京东", "跨境", "抖音", "私域"]
PRIORITY = {ch: i + 1 for i, ch in enumerate(PRIORITY_ORDER)}
TARGET_COVER = {"天猫": 14, "京东": 14, "抖音": 10, "私域": 12, "跨境": 18}
SAFETY_COVER = {"天猫": 7, "京东": 7, "抖音": 5, "私域": 6, "跨境": 10}
UPLIFT = {"天猫": Decimal("0.20"), "京东": Decimal("0.10"), "抖音": Decimal("0.35"),
          "私域": Decimal("0.00"), "跨境": Decimal("0.15")}
SKUS = [
    ("BB-NB01", "棉柔纸尿裤NB码", 58.00),
    ("BB-S01", "云柔纸尿裤S码", 62.00),
    ("BB-M01", "超薄纸尿裤M码", 68.00),
    ("BB-L01", "拉拉裤L码", 72.00),
    ("BB-W01", "婴儿柔湿巾80抽", 18.00),
    ("BB-C01", "奶瓶果蔬清洗剂", 25.00),
]
SKU_INDEX = {sku: i for i, (sku, _, _) in enumerate(SKUS)}
SKU_NAME = {sku: name for sku, name, _ in SKUS}
SKU_COST = {sku: cost for sku, _, cost in SKUS}
BASE_DEMAND = {
    "天猫": [70, 85, 95, 62, 125, 40],
    "京东": [60, 75, 85, 55, 110, 35],
    "抖音": [35, 42, 52, 38, 72, 20],
    "私域": [18, 25, 30, 22, 48, 12],
    "跨境": [20, 25, 32, 18, 50, 16],
}
CHANNEL_STOCK = {
    "天猫": [620, 900, 980, 550, 1300, 360],
    "京东": [530, 700, 850, 450, 1200, 330],
    "抖音": [220, 330, 380, 260, 570, 140],
    "私域": [90, 150, 190, 110, 350, 70],
    "跨境": [150, 260, 340, 150, 620, 150],
}
CHANNEL_INBOUND = {
    "天猫": [100, 80, 120, 60, 180, 40],
    "京东": [80, 70, 100, 50, 150, 30],
    "抖音": [30, 40, 50, 30, 80, 20],
    "私域": [20, 20, 30, 15, 40, 8],
    "跨境": [30, 50, 60, 25, 80, 30],
}

# 仓组供给设计：数量为已释放至统一分配池的口径；在手合格量由净可用+扣减项反推。
WAREHOUSES = [("WH-HD", "华东中心仓"), ("WH-HN", "华南中心仓"), ("WH-XB", "西部前置仓组")]
SUPPLY_SPLIT = {
    "BB-NB01": [470, 370, 210],
    "BB-S01": [590, 480, 250],
    "BB-M01": [540, 430, 230],
    "BB-L01": [630, 500, 270],
    "BB-W01": [680, 520, 300],
    "BB-C01": [370, 290, 160],
}
CONFIRMED_INBOUND = {
    "BB-NB01": [100, 50, 0],
    "BB-S01": [120, 80, 20],
    "BB-M01": [100, 80, 0],
    "BB-L01": [130, 90, 30],
    "BB-W01": [150, 100, 40],
    "BB-C01": [80, 50, 0],
}
AFTER_HORIZON_CONFIRMED = {
    "BB-NB01": [60, 40, 80], "BB-S01": [50, 30, 70], "BB-M01": [70, 50, 60],
    "BB-L01": [40, 60, 50], "BB-W01": [90, 70, 80], "BB-C01": [30, 20, 40],
}
UNCONFIRMED_INBOUND = {
    "BB-NB01": [70, 50, 90], "BB-S01": [60, 40, 80], "BB-M01": [80, 60, 70],
    "BB-L01": [50, 70, 60], "BB-W01": [100, 80, 90], "BB-C01": [40, 30, 50],
}
DEDUCTIONS = [(40, 12, 6), (30, 10, 4), (20, 8, 2)]

# ---------- 输入行与仓组供给核算 ----------
DEMAND_ROWS = []
for ch in CHANNELS:
    for sku, name, cost in SKUS:
        i = SKU_INDEX[sku]
        eff_dec = Decimal(BASE_DEMAND[ch][i]) * (Decimal("1") + UPLIFT[ch])
        # 与 Excel ROUND 同序计算，保证语义复算一致；同时用 Decimal 验证业务口径。
        eff_raw = float(BASE_DEMAND[ch][i]) * (1.0 + float(UPLIFT[ch]))
        eff = xl_round(eff_raw, 4)
        target = int(xl_round(eff * TARGET_COVER[ch], 0))
        target_dec = int((eff_dec * TARGET_COVER[ch]).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
        assert target == target_dec, (ch, sku, target, target_dec)
        stock, inbound = CHANNEL_STOCK[ch][i], CHANNEL_INBOUND[ch][i]
        effective = stock + inbound
        gap = max(target - effective, 0)
        DEMAND_ROWS.append(dict(key=f"{ch}|{sku}", channel=ch, sku=sku, sku_name=name,
            base_daily=float(BASE_DEMAND[ch][i]), uplift=float(UPLIFT[ch]), effective_daily=eff,
            target_cover=TARGET_COVER[ch], safety_cover=SAFETY_COVER[ch], target_inventory=target,
            channel_stock=stock, channel_inbound=inbound, channel_effective=effective,
            target_gap=gap, priority=PRIORITY[ch], unit_cost=cost,
            horizon_demand=xl_round(eff * HORIZON_DAYS, 2), gap_amount=gap * cost))

WAREHOUSE_ROWS = []
for sku, splits in SUPPLY_SPLIT.items():
    si = SKU_INDEX[sku]
    for wi, ((wh_id, wh_name), desired) in enumerate(zip(WAREHOUSES, splits)):
        confirmed = CONFIRMED_INBOUND[sku][wi]
        net_onhand = desired - confirmed
        reserved, frozen, damaged = DEDUCTIONS[wi]
        onhand_pass = net_onhand + reserved + frozen + damaged
        eta = PLAN_START + timedelta(days=1 + (si * 2 + wi * 3) % 7)
        after_eta = PLAN_END + timedelta(days=2 + (si + wi) % 4)
        assert net_onhand > 0 and confirmed <= desired
        WAREHOUSE_ROWS.append(dict(sku=sku, warehouse=wh_id, warehouse_name=wh_name,
            onhand_pass=onhand_pass, reserved=reserved, frozen=frozen, damaged=damaged,
            net_onhand=net_onhand, confirmed_inbound=confirmed, confirmed_eta=eta,
            after_horizon_confirmed=AFTER_HORIZON_CONFIRMED[sku][wi],
            after_eta=after_eta, unconfirmed_inbound=UNCONFIRMED_INBOUND[sku][wi],
            counted_available=desired, unit_cost=SKU_COST[sku],
            counted_value=desired * SKU_COST[sku]))
SUPPLY_BY_SKU = {sku: sum(r["counted_available"] for r in WAREHOUSE_ROWS if r["sku"] == sku) for sku, _, _ in SKUS}
assert SUPPLY_BY_SKU == {sku: sum(v) for sku, v in SUPPLY_SPLIT.items()}

# ---------- 池内优先级分配、风险与闭合 ----------
def higher_gap_expr_channels(rank):
    return [ch for ch in PRIORITY_ORDER if PRIORITY[ch] < rank]

for row in DEMAND_ROWS:
    higher = sum(x["target_gap"] for x in DEMAND_ROWS
                 if x["sku"] == row["sku"] and x["priority"] < row["priority"])
    remaining = max(SUPPLY_BY_SKU[row["sku"]] - higher, 0)
    row["higher_priority_gap"] = higher
    row["remaining_before"] = remaining
    row["allocated"] = min(row["target_gap"], remaining)
    row["unmet"] = row["target_gap"] - row["allocated"]
    row["allocated_amount"] = row["allocated"] * row["unit_cost"]
    row["unmet_amount"] = row["unmet"] * row["unit_cost"]
    if row["target_gap"] == 0:
        row["alloc_status"] = "无缺口"
    elif row["unmet"] == 0:
        row["alloc_status"] = "满足"
    elif row["allocated"] == 0:
        row["alloc_status"] = "未分配"
    else:
        row["alloc_status"] = "部分满足"
    projected = row["channel_effective"] + row["allocated"]
    row["projected_inventory"] = projected
    row["coverage_days"] = projected / max(row["effective_daily"], 1.0)
    row["fill_rate"] = min(projected / max(row["horizon_demand"], 1.0), 1.0)
    row["target_fill_rate"] = row["allocated"] / max(row["target_gap"], 1)
    high_reasons, med_reasons = [], []
    if row["fill_rate"] < HIGH_FILL: high_reasons.append("规划期满足率低于75%")
    if row["target_fill_rate"] < HIGH_TARGET_FILL: high_reasons.append("目标缺口满足率低于60%")
    if row["coverage_days"] < HIGH_COVER: high_reasons.append("覆盖天数低于5天")
    if row["fill_rate"] < MED_FILL: med_reasons.append("规划期满足率低于95%")
    if row["target_fill_rate"] < MED_TARGET_FILL: med_reasons.append("目标缺口满足率低于90%")
    if row["coverage_days"] < MED_COVER: med_reasons.append("覆盖天数低于8天")
    if high_reasons:
        row["risk"] = "高风险"
        row["risk_reason"] = "；".join(high_reasons)
    elif med_reasons:
        row["risk"] = "中风险"
        row["risk_reason"] = "；".join(med_reasons)
    else:
        row["risk"] = "低风险"
        row["risk_reason"] = "三项指标均高于中风险阈值"
    if row["unmet"] == 0:
        row["action"] = "不新增补货；按周复核渠道库存水位"
    elif row["risk"] == "高风险":
        row["action"] = "48小时内紧急补货；优先确认采购在途并锁定仓组净可用"
    else:
        row["action"] = "3个工作日内优先补货；推动未确认在途转确认"

ALLOC_ROWS = sorted(DEMAND_ROWS, key=lambda r: (SKU_INDEX[r["sku"]], r["priority"]))
UNMET_ROWS = [r for r in ALLOC_ROWS if r["unmet"] > 0]
CNT_RISK = Counter(r["risk"] for r in DEMAND_ROWS)
CNT_ALLOC = Counter(r["alloc_status"] for r in DEMAND_ROWS)
TOTAL_TARGET = sum(r["target_inventory"] for r in DEMAND_ROWS)
TOTAL_CHANNEL_EFFECTIVE = sum(r["channel_effective"] for r in DEMAND_ROWS)
TOTAL_GAP = sum(r["target_gap"] for r in DEMAND_ROWS)
TOTAL_GAP_AMOUNT = sum(r["gap_amount"] for r in DEMAND_ROWS)
TOTAL_SUPPLY = sum(SUPPLY_BY_SKU.values())
TOTAL_SUPPLY_AMOUNT = sum(r["counted_value"] for r in WAREHOUSE_ROWS)
TOTAL_ALLOC = sum(r["allocated"] for r in DEMAND_ROWS)
TOTAL_ALLOC_AMOUNT = sum(r["allocated_amount"] for r in DEMAND_ROWS)
TOTAL_UNMET = sum(r["unmet"] for r in DEMAND_ROWS)
TOTAL_UNMET_AMOUNT = sum(r["unmet_amount"] for r in DEMAND_ROWS)
TOTAL_UNUSED = sum(max(SUPPLY_BY_SKU[sku] - sum(r["target_gap"] for r in DEMAND_ROWS if r["sku"] == sku), 0)
                   for sku, _, _ in SKUS)
TOTAL_UNUSED_AMOUNT = sum(max(SUPPLY_BY_SKU[sku] - sum(r["target_gap"] for r in DEMAND_ROWS if r["sku"] == sku), 0) * SKU_COST[sku]
                          for sku, _, _ in SKUS)
AVG_FILL = sum(r["fill_rate"] for r in DEMAND_ROWS) / len(DEMAND_ROWS)
MIN_COVER = min(r["coverage_days"] for r in DEMAND_ROWS)
assert len(DEMAND_ROWS) == 30 and len(WAREHOUSE_ROWS) == 18
assert len(UNMET_ROWS) == 7
assert TOTAL_ALLOC + TOTAL_UNMET == TOTAL_GAP
assert money(TOTAL_ALLOC_AMOUNT + TOTAL_UNMET_AMOUNT - TOTAL_GAP_AMOUNT) == money(0)
assert TOTAL_ALLOC + TOTAL_UNUSED == TOTAL_SUPPLY
assert money(TOTAL_ALLOC_AMOUNT + TOTAL_UNUSED_AMOUNT - TOTAL_SUPPLY_AMOUNT) == money(0)
assert CNT_RISK == Counter({"低风险": 23, "高风险": 5, "中风险": 2})
assert CNT_ALLOC == Counter({"满足": 23, "部分满足": 4, "未分配": 3})
for r in DEMAND_ROWS:
    for value, bounds in ((r["fill_rate"], (HIGH_FILL, MED_FILL)),
                          (r["target_fill_rate"], (HIGH_TARGET_FILL, MED_TARGET_FILL)),
                          (r["coverage_days"], (HIGH_COVER, MED_COVER))):
        for b in bounds:
            assert abs(value - b) > 0.01, (r["key"], value, b)
print("demand_rows=30 warehouse_rows=18 unmet_rows=7")
print("gap/alloc/unmet/unused=", TOTAL_GAP, TOTAL_ALLOC, TOTAL_UNMET, TOTAL_UNUSED)
print("risk:", dict(CNT_RISK), "alloc:", dict(CNT_ALLOC))

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, INTG, NUM4 = '0.00', '0.000000%', '#,##0', '0.000000', '0.0000'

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

def sheet_table(wb,name,title,headers,rows,widths=None,fmts=None,notes=None,start=4):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1,1,title).font = TF
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
    for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
    ws.row_dimensions[3].height = 32
    for i,row in enumerate(rows,start):
        for j,v in enumerate(row,1): put(ws,i,j,v,fmt=(fmts or {}).get(j))
    if widths: autowidth(ws,widths)
    if notes:
        for k,n in enumerate(notes,start+len(rows)):
            ws.cell(k,1,n).font = NF
            ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=len(headers))
    wrap_all(ws,1)
    ws.freeze_panes = "A4"
    return ws

def _norm_readback(value):
    if isinstance(value,(date,datetime)):
        return float(to_excel(value))
    return value

def save_cached(wb,path):
    formula_count = len(EXPECT)
    wb.save(path)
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
    rb = openpyxl.load_workbook(path,data_only=True,read_only=True)
    mismatches, max_error = [], 0.0
    for (sheet,coord),expected in EXPECT.items():
        got = _norm_readback(rb[sheet][coord].value)
        exp = _norm_readback(expected)
        if isinstance(got,str) or isinstance(exp,str):
            if got != exp: mismatches.append((sheet,coord,exp,got))
            continue
        if got is None:
            mismatches.append((sheet,coord,exp,got)); continue
        diff = abs(float(got)-float(exp))
        max_error = max(max_error,diff)
        if diff > 1e-7: mismatches.append((sheet,coord,exp,got))
    rb.close()
    CACHE.clear()
    return formula_count, len(mismatches), max_error, mismatches[:10]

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
    expr=expr.replace('_xlfn.STDEV.S','STDEV_S')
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
        if isinstance(raw,(date,datetime)): return float(to_excel(raw))
        return raw
    def cell(sheet,address,end=None):
        sheet=sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet,c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet,address)
    def stdev_s(*args):
        values=[float(v) for v in flatten(args)]; mean=sum(values)/len(values)
        return (sum((v-mean)**2 for v in values)/(len(values)-1))**0.5
    env={'CELL':cell,'IF':lambda condition,yes,no: yes if condition else no,'IFERROR':lambda value,fallback:value,
         'AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'ROUND':xl_round,
         'SUM':lambda *args: sum((float(v) for v in flatten(args)),0.0),'COUNTIF':xcountif,'COUNTIFS':xcountifs,
         'SUMIF':xsumif,'SUMIFS':xsumifs,'COUNTA':lambda *args: sum(1 for v in flatten(args) if v not in (None,'')),
         'AVERAGE':lambda *args: sum(float(v) for v in flatten(args))/len(flatten(args)),
         'MIN':lambda *args: min(flatten(args)),'MAX':lambda *args: max(flatten(args)),'STDEV_S':stdev_s,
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
    return max_error,len(formulas)

# ---------- attachments ----------
# 附件01：库存测算任务书与口径规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"测算任务书",f"{ENTITY} · 多渠道库存需求测算任务书",["项目","内容"],[
 ["测算主体",f"{COMPANY}（品牌：{ENTITY}）"],
 ["测算对象","天猫/京东/抖音/私域/跨境5个渠道×6个母婴核心SKU的渠道库存需求"],
 ["规划窗口",f"{PLAN_START.isoformat()}至{PLAN_END.isoformat()}，共{HORIZON_DAYS}天；报告基准日{REPORT_DATE.isoformat()}"],
 ["测算目标","计算渠道目标库存与需求缺口，核算仓组可用库存和在途口径，执行池内优先级分配，输出断货风险、满足率与需求缺口清单"],
 ["交付文件","多渠道库存需求测算报告.xlsx"],
 ["边界说明","本题只做库存需求测算与分配建议，不提交调拨审批、不执行采购下单、不改仓库库存台账"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[28,112])
sheet_table(wb,"核心测算口径",f"{ENTITY} · 目标库存与需求缺口口径",["口径项","公式/规则","说明"],[
 ["有效日需求","基准日需求×(1+需求增幅)","增幅按渠道活动计划给定；结果保留4位小数参与后续计算"],
 ["规划期需求",f"有效日需求×{HORIZON_DAYS}天","规划窗口首尾日均计入"],
 ["目标库存","ROUND(有效日需求×目标覆盖天数,0)","Excel ROUND半进位；目标覆盖天数含安全库存与周转库存"],
 ["渠道有效库存","渠道现货+渠道确认在途","渠道在途为已确认且将在规划期内可售的数量"],
 ["目标缺口","MAX(目标库存-渠道有效库存,0)","缺口只反映需要池内补充的数量"],
 ["缺口金额","目标缺口×SKU单位成本","金额单位为元；所有金额勾稽差必须为0.00元"],
 ["统计精度","数量整数；金额2位小数；比率6位小数","金额采用Decimal+ROUND_HALF_UP口径"]],
 [22,52,76])
sheet_table(wb,"供给与风险口径",f"{ENTITY} · 仓组供给、在途与风险口径",["口径项","规则","说明"],[
 ["在手净可用","合格在手-预留-冻结-残损","四类数量均为仓组快照事实；净可用不得小于0"],
 ["确认在途计入","确认在途且预计到货日≤规划期止","本题确认在途均已通过质检并释放至统一分配池"],
 ["排除在途","晚于规划期止的确认在途+未确认在途","排除项单独列示，不计入池供给"],
 ["仓组可用合计","在手净可用+计入确认在途","按SKU跨仓组汇总形成统一分配池"],
 ["池内分配顺序","优先级1→5依次分配","同SKU内先扣减更高优先级目标缺口，再对当前渠道分配"],
 ["分配量","MIN(当前目标缺口,分配前剩余供给)","分配前剩余供给=池供给合计-更高优先级目标缺口合计"],
 ["满足率","规划期满足率与目标缺口满足率双口径","规划期满足率 capped at 100%；目标缺口满足率=分配量/目标缺口"],
 ["断货风险","高风险优先，其次中风险，否则低风险","阈值见附件05；判定结果互斥"]],
 [22,58,78])
wb.save(os.path.join(ATT,"附件01_库存测算任务书与口径规则.xlsx"))

# 附件02：渠道需求与目标库存参数
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"渠道需求参数",f"{ENTITY} · 渠道×SKU需求与库存输入参数",
 ["渠道","SKU","SKU名称","基准日需求","需求增幅","目标覆盖天数","安全覆盖天数","渠道现货","渠道确认在途","优先级","单位成本"],
 [[r["channel"],r["sku"],r["sku_name"],r["base_daily"],r["uplift"],r["target_cover"],r["safety_cover"],r["channel_stock"],r["channel_inbound"],r["priority"],r["unit_cost"]] for r in DEMAND_ROWS],
 [10,12,22,12,12,12,12,12,14,10,10],{4:NUM2,5:'0.00%',6:INT,7:INT,8:INT,9:INT,10:INT,11:NUM2},
 ["本表只列输入参数，不列有效日需求、目标库存、目标缺口等测算结果；数量单位均为件，金额单位为元。"])
sheet_table(wb,"渠道服务参数",f"{ENTITY} · 渠道目标库存服务参数",["渠道","需求增幅","目标覆盖天数","安全覆盖天数","优先级","参数解释"],[
 [ch,float(UPLIFT[ch]),TARGET_COVER[ch],SAFETY_COVER[ch],PRIORITY[ch],{
  "天猫":"核心货架电商渠道，大促承接与搜索流量稳定，优先级1",
  "京东":"履约时效承诺高，退货逆向上架快，优先级2",
  "跨境":"跨境订单清关履约链条长，目标覆盖天数最高，优先级3",
  "抖音":"内容渠道波动最大，需求增幅最高，优先级4",
  "私域":"社群与小程序渠道体量较小，优先级5"}[ch]] for ch in CHANNELS],
 [10,12,12,12,10,72],{2:'0.00%',3:INT,4:INT,5:INT})
sheet_table(wb,"输入口径说明",f"{ENTITY} · 输入字段口径",["字段","口径","来源/用途"],[
 ["基准日需求","报告基准日前7日去除异常订单后的日均件数","渠道运营日报"],
 ["需求增幅","规划窗口相对基准日需求的活动增幅","渠道活动计划"],
 ["目标覆盖天数","目标库存需要覆盖的自然日数，含安全库存","渠道库存策略"],
 ["安全覆盖天数","断货风险判定使用的安全水位","附件05风险矩阵"],
 ["渠道现货","渠道仓/平台仓已可售且未被订单占用的库存","渠道库存快照"],
 ["渠道确认在途","已确认并将在规划期内可售的渠道补货在途","渠道补货单"],
 ["优先级","池内分配顺序；数值越小越优先","附件04分配规则"],
 ["单位成本","SKU标准成本，用于缺口金额与分配金额勾稽","成本主数据"]],
 [18,68,44])
wb.save(os.path.join(ATT,"附件02_渠道需求与目标库存参数.xlsx"))

# 附件03：仓组库存与在途台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"仓组库存台账",f"{ENTITY} · 仓组库存与在途台账（报告基准日快照）",
 ["SKU","仓组ID","仓组名称","合格在手","预留","冻结","残损","确认在途","确认到货日","逾期确认在途","逾期到货日","未确认在途","单位成本"],
 [[r["sku"],r["warehouse"],r["warehouse_name"],r["onhand_pass"],r["reserved"],r["frozen"],r["damaged"],r["confirmed_inbound"],r["confirmed_eta"],r["after_horizon_confirmed"],r["after_eta"],r["unconfirmed_inbound"],r["unit_cost"]] for r in WAREHOUSE_ROWS],
 [12,12,16,12,10,10,10,12,14,14,14,12,10],
 {4:INT,5:INT,6:INT,7:INT,8:INT,9:"yyyy-mm-dd",10:INT,11:"yyyy-mm-dd",12:INT,13:NUM2},
 ["本表只列仓组事实输入，不列在手净可用、计入在途、池供给合计等测算结果；逾期确认在途指预计到货日晚于规划期止。"])
sheet_table(wb,"仓组清单",f"{ENTITY} · 仓组与释放口径",["仓组ID","仓组名称","释放口径","说明"],[
 [wh_id,wh_name,"质检合格并完成预留/冻结/残损扣减后释放至统一分配池","跨渠道库存需求测算只使用已释放数量"]
 for wh_id,wh_name in WAREHOUSES],
 [12,18,56,58])
sheet_table(wb,"在途口径说明",f"{ENTITY} · 在途库存计入口径",["在途类型","是否计入池供给","判定规则","说明"],[
 ["确认在途且到货日≤规划期止","计入","按确认数量全额计入","已具备到货计划与质检释放条件"],
 ["确认在途但到货日>规划期止","不计入","列入逾期确认在途","可供下轮规划使用，本轮不得提前计入"],
 ["未确认在途","不计入","列入未确认在途","供应商或仓配计划未确认，不得作为分配依据"],
 ["渠道确认在途","计入渠道有效库存","只计入对应渠道，不进入统一分配池","与仓组池供给严格分离，避免重复计算"]],
 [24,14,42,64])
wb.save(os.path.join(ATT,"附件03_仓组库存与在途台账.xlsx"))

# 附件04：分配优先级与服务规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"优先级矩阵",f"{ENTITY} · 池内分配优先级矩阵",["优先级","渠道","服务承诺","分配理由","同级处理"],[
 [PRIORITY[ch],ch,{
  "天猫":"核心货架渠道，缺货影响搜索权重与平台活动资源位",
  "京东":"时效履约承诺强，缺货影响PLUS与平台履约评分",
  "跨境":"清关与入境履约链条长，缺货恢复周期最长",
  "抖音":"直播排期波动大，可用短视频排期调节需求",
  "私域":"社群与小程序可用预约制缓冲需求"}[ch],
  {
  "天猫":"销售规模与活动承接优先级最高",
  "京东":"服务时效罚款敏感度高",
  "跨境":"补货提前期长且跨境订单取消损失高",
  "抖音":"需求峰值高但排期可调整",
  "私域":"体量较小且可用社群预售缓冲"}[ch],
  "本题渠道优先级全局唯一，无同级并列"] for ch in PRIORITY_ORDER],
 [10,10,52,52,34],{1:INT})
sheet_table(wb,"分配算法",f"{ENTITY} · 池内优先级分配算法",["步骤","规则","输出"],[
 [1,"按SKU汇总仓组可用合计，形成该SKU统一分配池","SKU池供给"],
 [2,"按优先级1→5排列同SKU渠道需求缺口","分配顺序"],
 [3,"当前渠道分配前剩余=池供给合计-更高优先级目标缺口合计","分配前剩余"],
 [4,"当前渠道分配量=MIN(当前目标缺口,MAX(分配前剩余,0))","池内分配量"],
 [5,"未满足缺口=目标缺口-池内分配量","未满足缺口"],
 [6,"分配状态=无缺口/满足/部分满足/未分配","状态标签"],
 [7,"按SKU复核：分配量+未满足缺口=目标缺口；分配量+未利用供给=池供给","数量与金额双勾稽"]],
 [8,86,34])
sheet_table(wb,"分配边界",f"{ENTITY} · 分配执行边界",["事项","规则","禁止事项"],[
 ["渠道库存隔离","渠道现货与渠道确认在途先抵扣该渠道目标库存，不进入统一分配池","禁止把渠道库存重复计入池供给"],
 ["仓组供给隔离","仓组在手净可用与合格确认在途组成统一分配池","禁止把冻结、残损、未确认或逾期在途计入池供给"],
 ["优先级执行","高优先级缺口先于低优先级缺口分配","禁止按渠道关系或人工偏好跳序"],
 ["盈余处理","SKU池供给超过目标缺口的部分记为未利用供给","禁止用盈余抵消其他SKU缺口"],
 ["审批边界","本题只输出分配建议与缺口清单","禁止生成调拨审批单或执行库存移动"]],
 [18,66,58])
wb.save(os.path.join(ATT,"附件04_分配优先级与服务规则.xlsx"))

# 附件05：断货风险与输出要求
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"风险阈值矩阵",f"{ENTITY} · 断货风险阈值矩阵",["风险级别","触发条件（满足其一）","判定优先级","处置要求"],[
 ["高风险","规划期满足率<75%；或目标缺口满足率<60%；或覆盖天数<5天",1,"48小时内紧急补货，优先确认采购在途"],
 ["中风险","规划期满足率<95%；或目标缺口满足率<90%；或覆盖天数<8天",2,"3个工作日内优先补货并复核在途"],
 ["低风险","不满足高风险与中风险任一条件",3,"按周复核渠道库存水位"]],
 [12,86,12,52])
sheet_table(wb,"满足率口径",f"{ENTITY} · 满足率与覆盖天数口径",["指标","公式","解释"],[
 ["覆盖天数","测算后库存÷有效日需求","测算后库存=渠道有效库存+池内分配量"],
 ["规划期满足率",f"MIN(测算后库存÷规划期需求,1)","规划期需求=有效日需求×{HORIZON_DAYS}天；上限100%"],
 ["目标缺口满足率","池内分配量÷目标缺口","目标缺口为0时按100%列示；本题30行均有缺口"],
 ["平均规划期满足率","30行规划期满足率算术平均","用于总体服务水平观察"],
 ["最低覆盖天数","30行覆盖天数最小值","用于识别最薄弱渠道SKU"]],
 [22,62,72])
sheet_table(wb,"输出要求",f"{ENTITY} · 交付物结构与闭合要求",["输出模块","必须包含","闭合要求"],[
 ["测算结论总览","阈值参数、供需总览、风险分布、分配状态分布、勾稽差","关键数字必须由公式得出"],
 ["渠道目标库存测算","30行渠道×SKU有效需求、目标库存、渠道有效库存、目标缺口、缺口金额","30行计数闭合"],
 ["仓组供给核算","18行仓组库存行、在手净可用、计入在途、排除在途、可用合计","18行计数闭合"],
 ["池内优先级分配","30行分配顺序、分配量、未满足缺口、状态、金额","分配量+未满足缺口=目标缺口"],
 ["断货风险满足率","30行覆盖天数、规划期满足率、目标缺口满足率、风险级别","风险三档合计=30"],
 ["需求缺口清单","仅列未满足缺口>0的渠道SKU，给出责任岗位与时限","清单行数=未满足行数"],
 ["统计与核验","数量勾稽、金额勾稽、计数闭合、公式缓存核验","金额勾稽差=0.00元"]],
 [22,72,58])
sheet_table(wb,"统计口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["渠道SKU行","5渠道×6SKU","合计30行"],
 ["仓组库存行","6SKU×3仓组","合计18行"],
 ["风险分档","高风险/中风险/低风险互斥","合计30行"],
 ["分配状态","无缺口/满足/部分满足/未分配互斥","合计30行"],
 ["需求缺口清单","仅未满足缺口>0","清单行数与未满足行数一致"],
 ["金额勾稽","分配金额+未满足金额-目标缺口金额","差异=0.00元"],
 ["供给勾稽","分配量+未利用供给-池供给","差异=0件"]],
 [20,54,44])
wb.save(os.path.join(ATT,"附件05_断货风险与输出要求.xlsx"))

# ---------- deliverable ----------
CH_START, CH_END = 5, 34
WH_START, WH_END = 38, 55
CH_TABLE = "'计算底稿快照'!$A$5:$M$34"
TOTAL_HORIZON = sum(r["horizon_demand"] for r in DEMAND_ROWS)
wb=openpyxl.Workbook(); ws=wb.active; ws.title="测算结论总览"
ws.cell(1,1,f"{ENTITY} · 多渠道库存需求测算报告").font=TF; ws.merge_cells("A1:C1")
params=[
 (3,"报告基准日",REPORT_DATE,"yyyy-mm-dd"),(4,"规划期起",PLAN_START,"yyyy-mm-dd"),
 (5,"规划期止",PLAN_END,"yyyy-mm-dd"),(6,"规划天数",HORIZON_DAYS,INT),
 (7,"高风险满足率阈值",HIGH_FILL,PCT6),(8,"中风险满足率阈值",MED_FILL,PCT6),
 (9,"高风险目标满足率阈值",HIGH_TARGET_FILL,PCT6),(10,"中风险目标满足率阈值",MED_TARGET_FILL,PCT6),
 (11,"高风险覆盖天数阈值",HIGH_COVER,NUM2),(12,"中风险覆盖天数阈值",MED_COVER,NUM2),
]
for row,label,val,fmt in params:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,16,j,h,bold=True,fill=HDR)
SNAP="'计算底稿快照'"; TGT="'渠道目标库存测算'"; SUP="'仓组供给核算'"; ALS="'池内优先级分配'"; RSK="'断货风险满足率'"; GAP="'需求缺口清单'"
overview=[
 ("渠道数",(f"=COUNTA({SNAP}!A5:A34)/6",5),INT,"5个渠道"),
 ("SKU数",(f"=COUNTA({SNAP}!A5:A34)/5",6),INT,"6个核心SKU"),
 ("渠道SKU测算行数",(f"=COUNTA({TGT}!A4:A33)",30),INT,"5×6=30"),
 ("仓组库存行数",(f"=COUNTA({SUP}!A4:A21)",18),INT,"6×3=18"),
 ("目标库存合计",(f"={TGT}!K34",TOTAL_TARGET),INT,"30行目标库存合计"),
 ("渠道有效库存合计",(f"={TGT}!N34",TOTAL_CHANNEL_EFFECTIVE),INT,"渠道现货+渠道确认在途"),
 ("目标缺口合计",(f"={TGT}!O34",TOTAL_GAP),INT,"需要池内补充"),
 ("目标缺口金额",(f"={TGT}!R34",TOTAL_GAP_AMOUNT),NUM2,"按SKU单位成本"),
 ("池供给合计",(f"=SUM({SUP}!O4:O21)",TOTAL_SUPPLY),INT,"仓组可用+计入在途"),
 ("池供给金额",(f"=SUM({SUP}!Q4:Q21)",TOTAL_SUPPLY_AMOUNT),NUM2,"按SKU单位成本"),
 ("池内分配量合计",(f"=SUM({ALS}!J4:J33)",TOTAL_ALLOC),INT,"优先级分配结果"),
 ("未满足缺口合计",(f"=SUM({ALS}!K4:K33)",TOTAL_UNMET),INT,"需求缺口清单口径"),
 ("未满足缺口金额",(f"=SUM({ALS}!O4:O33)",TOTAL_UNMET_AMOUNT),NUM2,"按SKU单位成本"),
 ("未利用供给合计",(f"=SUM({ALS}!F38:F43)",TOTAL_UNUSED),INT,"仅同SKU盈余，不跨SKU抵扣"),
 ("需求缺口清单行数",(f"=COUNTA({GAP}!B4:B10)",len(UNMET_ROWS)),INT,"未满足缺口>0"),
 ("高风险",(f'=COUNTIF({RSK}!L4:L33,"高风险")',CNT_RISK["高风险"]),INT,"风险分档"),
 ("中风险",(f'=COUNTIF({RSK}!L4:L33,"中风险")',CNT_RISK["中风险"]),INT,"风险分档"),
 ("低风险",(f'=COUNTIF({RSK}!L4:L33,"低风险")',CNT_RISK["低风险"]),INT,"风险分档"),
 ("风险合计",(f"=COUNTA({RSK}!L4:L33)",30),INT,"三档互斥"),
 ("满足",(f'=COUNTIF({ALS}!L4:L33,"满足")',CNT_ALLOC["满足"]),INT,"分配状态"),
 ("部分满足",(f'=COUNTIF({ALS}!L4:L33,"部分满足")',CNT_ALLOC["部分满足"]),INT,"分配状态"),
 ("未分配",(f'=COUNTIF({ALS}!L4:L33,"未分配")',CNT_ALLOC["未分配"]),INT,"分配状态"),
 ("分配状态合计",(f"=COUNTA({ALS}!L4:L33)",30),INT,"状态互斥"),
 ("数量勾稽差",(f"=SUM({ALS}!J4:J33)+SUM({ALS}!K4:K33)-{TGT}!O34",0),INT,"分配量+未满足-目标缺口"),
 ("金额勾稽差",(f"=ROUND(SUM({ALS}!N4:N33)+SUM({ALS}!O4:O33)-{TGT}!R34,2)",0.0),NUM2,"必须为0.00"),
 ("供给勾稽差",(f"=SUM({ALS}!J4:J33)+SUM({ALS}!F38:F43)-SUM({SUP}!O4:O21)",0),INT,"分配量+未利用-池供给"),
 ("平均规划期满足率",(f"=AVERAGE({RSK}!J4:J33)",AVG_FILL),PCT6,"30行算术平均"),
 ("最低覆盖天数",(f"=MIN({RSK}!I4:I33)",MIN_COVER),NUM2,"30行最小值"),
]
for i,(name,fe,fmt,note) in enumerate(overview,17):
    put(ws,i,1,name); put(ws,i,2,fe,fmt=fmt); put(ws,i,3,note)
autowidth(ws,[26,20,58]); wrap_all(ws,1)

# 渠道目标库存测算（30行）
ws=wb.create_sheet("渠道目标库存测算")
headers=["需求键","渠道","SKU","SKU名称","基准日需求","需求增幅","有效日需求","规划期需求","目标覆盖天数","安全覆盖天数","目标库存","渠道现货","渠道确认在途","渠道有效库存","目标缺口","优先级","单位成本","缺口金额"]
ws.cell(1,1,f"{ENTITY} · 渠道目标库存测算（5渠道×6SKU）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
target_row_by_key={}
for i,r in enumerate(DEMAND_ROWS):
    row=4+i; target_row_by_key[r["key"]]=row
    vals=[r["key"],
      (f'=VLOOKUP($A{row},{CH_TABLE},2,FALSE)',r["channel"]),
      (f'=VLOOKUP($A{row},{CH_TABLE},3,FALSE)',r["sku"]),
      (f'=VLOOKUP($A{row},{CH_TABLE},4,FALSE)',r["sku_name"]),
      (f'=VLOOKUP($A{row},{CH_TABLE},5,FALSE)',r["base_daily"]),
      (f'=VLOOKUP($A{row},{CH_TABLE},6,FALSE)',r["uplift"]),
      (f'=ROUND(E{row}*(1+F{row}),4)',r["effective_daily"]),
      (f'=ROUND(G{row}*\'测算结论总览\'!$B$6,2)',r["horizon_demand"]),
      (f'=VLOOKUP($A{row},{CH_TABLE},7,FALSE)',r["target_cover"]),
      (f'=VLOOKUP($A{row},{CH_TABLE},8,FALSE)',r["safety_cover"]),
      (f'=ROUND(G{row}*I{row},0)',r["target_inventory"]),
      (f'=VLOOKUP($A{row},{CH_TABLE},9,FALSE)',r["channel_stock"]),
      (f'=VLOOKUP($A{row},{CH_TABLE},10,FALSE)',r["channel_inbound"]),
      (f'=SUM(L{row}:M{row})',r["channel_effective"]),
      (f'=MAX(K{row}-N{row},0)',r["target_gap"]),
      (f'=VLOOKUP($A{row},{CH_TABLE},11,FALSE)',r["priority"]),
      (f'=VLOOKUP($A{row},{CH_TABLE},12,FALSE)',r["unit_cost"]),
      (f'=O{row}*Q{row}',r["gap_amount"])]
    fmts={5:NUM2,6:'0.00%',7:NUM4,8:NUM2,9:INT,10:INT,11:INT,12:INT,13:INT,14:INT,15:INT,16:INT,17:NUM2,18:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,34,1,"合计",bold=True)
for col,letter,expected,fmt in [
    (8,"H",TOTAL_HORIZON,NUM2),(11,"K",TOTAL_TARGET,INT),(12,"L",sum(r["channel_stock"] for r in DEMAND_ROWS),INT),
    (13,"M",sum(r["channel_inbound"] for r in DEMAND_ROWS),INT),(14,"N",TOTAL_CHANNEL_EFFECTIVE,INT),
    (15,"O",TOTAL_GAP,INT),(18,"R",TOTAL_GAP_AMOUNT,NUM2)]:
    put(ws,34,col,(f"=SUM({letter}4:{letter}33)",expected),fmt=fmt,bold=True)
autowidth(ws,[20,10,12,22,12,10,12,12,12,12,12,12,14,14,12,10,10,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# 仓组供给核算（18行+6行SKU汇总）
ws=wb.create_sheet("仓组供给核算")
headers=["SKU","仓组ID","仓组名称","合格在手","预留","冻结","残损","在手净可用","确认在途","确认到货日","计入确认在途","逾期确认在途","未确认在途","排除在途合计","仓组可用合计","单位成本","可用金额"]
ws.cell(1,1,f"{ENTITY} · 仓组可用库存与在途口径核算").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,r in enumerate(WAREHOUSE_ROWS):
    row=4+i; snap=WH_START+i
    vals=[(f"='计算底稿快照'!A{snap}",r["sku"]),(f"='计算底稿快照'!B{snap}",r["warehouse"]),
      (f"='计算底稿快照'!C{snap}",r["warehouse_name"]),(f"='计算底稿快照'!D{snap}",r["onhand_pass"]),
      (f"='计算底稿快照'!E{snap}",r["reserved"]),(f"='计算底稿快照'!F{snap}",r["frozen"]),
      (f"='计算底稿快照'!G{snap}",r["damaged"]),(f'=MAX(D{row}-E{row}-F{row}-G{row},0)',r["net_onhand"]),
      (f"='计算底稿快照'!H{snap}",r["confirmed_inbound"]),(f"='计算底稿快照'!I{snap}",float(to_excel(r["confirmed_eta"]))),
      (f"=IF(J{row}<='测算结论总览'!$B$5,I{row},0)",r["confirmed_inbound"]),
      (f"='计算底稿快照'!J{snap}",r["after_horizon_confirmed"]),(f"='计算底稿快照'!K{snap}",r["unconfirmed_inbound"]),
      (f'=L{row}+M{row}',r["after_horizon_confirmed"]+r["unconfirmed_inbound"]),
      (f'=H{row}+K{row}',r["counted_available"]),(f"='计算底稿快照'!L{snap}",r["unit_cost"]),
      (f'=O{row}*P{row}',r["counted_value"])]
    fmts={4:INT,5:INT,6:INT,7:INT,8:INT,9:INT,10:"yyyy-mm-dd",11:INT,12:INT,13:INT,14:INT,15:INT,16:NUM2,17:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,23,1,"SKU池供给汇总",bold=True); ws.merge_cells("A23:G23")
for j,h in enumerate(["SKU","SKU名称","池供给合计","池供给金额","目标缺口合计","理论未利用供给","供给行数"],1): put(ws,24,j,h,bold=True,fill=HDR)
for i,(sku,name,cost) in enumerate(SKUS,25):
    gap_s=sum(r["target_gap"] for r in DEMAND_ROWS if r["sku"]==sku)
    supply=SUPPLY_BY_SKU[sku]
    vals=[sku,name,(f'=SUMIFS($O$4:$O$21,$A$4:$A$21,$A{i})',supply),
      (f'=SUMIFS($Q$4:$Q$21,$A$4:$A$21,$A{i})',supply*cost),
      (f"=SUMIFS('渠道目标库存测算'!$O$4:$O$33,'渠道目标库存测算'!$C$4:$C$33,$A{i})",gap_s),
      (f'=MAX(C{i}-E{i},0)',max(supply-gap_s,0)),(f'=COUNTIF($A$4:$A$21,$A{i})',3)]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=INT if j in (3,5,6,7) else NUM2 if j==4 else None)
put(ws,31,1,"合计",bold=True)
for col,letter,expected,fmt in [(3,"C",TOTAL_SUPPLY,INT),(4,"D",TOTAL_SUPPLY_AMOUNT,NUM2),(5,"E",TOTAL_GAP,INT),(6,"F",TOTAL_UNUSED,INT),(7,"G",18,INT)]:
    put(ws,31,col,(f"=SUM({letter}25:{letter}30)",expected),fmt=fmt,bold=True)
autowidth(ws,[12,12,16,12,10,10,10,12,12,14,14,14,14,14,14,10,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# 池内优先级分配（30行，按SKU×优先级排序）
ws=wb.create_sheet("池内优先级分配")
headers=["需求键","SKU","渠道","优先级","目标缺口","SKU缺口合计","池供给合计","更高优先级缺口","分配前剩余","池内分配量","未满足缺口","分配状态","单位成本","分配金额","未满足金额","执行规则"]
ws.cell(1,1,f"{ENTITY} · 池内优先级分配（统一分配池）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
alloc_row_by_key={}
sku_gap_total={sku:sum(r["target_gap"] for r in DEMAND_ROWS if r["sku"]==sku) for sku,_,_ in SKUS}
sku_alloc_total={sku:sum(r["allocated"] for r in DEMAND_ROWS if r["sku"]==sku) for sku,_,_ in SKUS}
sku_unmet_total={sku:sum(r["unmet"] for r in DEMAND_ROWS if r["sku"]==sku) for sku,_,_ in SKUS}
for i,r in enumerate(ALLOC_ROWS):
    row=4+i; alloc_row_by_key[r["key"]]=row; trow=target_row_by_key[r["key"]]
    prior=higher_gap_expr_channels(r["priority"])
    if prior:
        terms=[f'SUMIFS($E$4:$E$33,$B$4:$B$33,$B{row},$C$4:$C$33,"{ch}")' for ch in prior]
        higher_formula='=' + '+'.join(terms)
    else:
        higher_formula='=0'
    vals=[r["key"],
      (f"='渠道目标库存测算'!C{trow}",r["sku"]),(f"='渠道目标库存测算'!B{trow}",r["channel"]),
      (f"='渠道目标库存测算'!P{trow}",r["priority"]),(f"='渠道目标库存测算'!O{trow}",r["target_gap"]),
      (f'=SUMIFS($E$4:$E$33,$B$4:$B$33,$B{row})',sku_gap_total[r["sku"]]),
      (f"=SUMIFS('仓组供给核算'!$O$4:$O$21,'仓组供给核算'!$A$4:$A$21,$B{row})",SUPPLY_BY_SKU[r["sku"]]),
      (higher_formula,r["higher_priority_gap"]),(f'=MAX(G{row}-H{row},0)',r["remaining_before"]),
      (f'=MIN(E{row},I{row})',r["allocated"]),(f'=E{row}-J{row}',r["unmet"]),
      (f'=IF(E{row}=0,"无缺口",IF(K{row}=0,"满足",IF(J{row}=0,"未分配","部分满足")))',r["alloc_status"]),
      (f"='渠道目标库存测算'!Q{trow}",r["unit_cost"]),(f'=J{row}*M{row}',r["allocated_amount"]),
      (f'=K{row}*M{row}',r["unmet_amount"]),f"优先级{r['priority']}；同SKU按1→5顺序分配"]
    fmts={3:INT,4:INT,5:INT,6:INT,7:INT,8:INT,9:INT,10:INT,11:INT,13:NUM2,14:NUM2,15:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,36,1,"SKU分配闭合汇总",bold=True); ws.merge_cells("A36:I36")
for j,h in enumerate(["SKU","目标缺口合计","池供给合计","分配合计","未满足合计","未利用供给","数量勾稽差","金额勾稽差","供给勾稽差"],1): put(ws,37,j,h,bold=True,fill=HDR)
for i,(sku,name,cost) in enumerate(SKUS,38):
    gap_s,supply=sku_gap_total[sku],SUPPLY_BY_SKU[sku]
    alloc_s,unmet_s=sku_alloc_total[sku],sku_unmet_total[sku]
    unused=max(supply-gap_s,0)
    vals=[sku,
      (f'=SUMIFS($E$4:$E$33,$B$4:$B$33,$A{i})',gap_s),
      (f"=SUMIFS('仓组供给核算'!$O$4:$O$21,'仓组供给核算'!$A$4:$A$21,$A{i})",supply),
      (f'=SUMIFS($J$4:$J$33,$B$4:$B$33,$A{i})',alloc_s),
      (f'=SUMIFS($K$4:$K$33,$B$4:$B$33,$A{i})',unmet_s),
      (f'=MAX(C{i}-B{i},0)',unused),
      (f'=ROUND(D{i}+E{i}-B{i},0)',0),
      (f"=ROUND(SUMIFS($N$4:$N$33,$B$4:$B$33,$A{i})+SUMIFS($O$4:$O$33,$B$4:$B$33,$A{i})-SUMIFS('渠道目标库存测算'!$R$4:$R$33,'渠道目标库存测算'!$C$4:$C$33,$A{i}),2)",0.0),
      (f'=ROUND(D{i}+F{i}-C{i},0)',0)]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=INT if j in (2,3,4,5,6,7,9) else NUM2 if j==8 else None)
put(ws,44,1,"合计",bold=True)
for col,letter,expected,fmt in [(2,"B",TOTAL_GAP,INT),(3,"C",TOTAL_SUPPLY,INT),(4,"D",TOTAL_ALLOC,INT),(5,"E",TOTAL_UNMET,INT),(6,"F",TOTAL_UNUSED,INT),(7,"G",0,INT),(8,"H",0.0,NUM2),(9,"I",0,INT)]:
    put(ws,44,col,(f"=SUM({letter}38:{letter}43)",expected),fmt=fmt,bold=True)
autowidth(ws,[20,12,10,10,12,12,12,14,12,12,12,12,10,14,14,34]); wrap_all(ws,1); ws.freeze_panes="A4"

# 断货风险满足率（30行）
ws=wb.create_sheet("断货风险满足率")
headers=["需求键","SKU","渠道","有效日需求","规划期需求","渠道有效库存","池内分配量","测算后库存","覆盖天数","规划期满足率","目标缺口满足率","断货风险","风险原因","处置建议"]
ws.cell(1,1,f"{ENTITY} · 断货风险与满足率分析").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,r in enumerate(ALLOC_ROWS):
    row=4+i; trow=target_row_by_key[r["key"]]; arow=alloc_row_by_key[r["key"]]
    risk_formula=(f"=IF(OR(J{row}<'测算结论总览'!$B$7,K{row}<'测算结论总览'!$B$9,I{row}<'测算结论总览'!$B$11),\"高风险\","
                  f"IF(OR(J{row}<'测算结论总览'!$B$8,K{row}<'测算结论总览'!$B$10,I{row}<'测算结论总览'!$B$12),\"中风险\",\"低风险\"))")
    vals=[r["key"],(f"='池内优先级分配'!B{arow}",r["sku"]),(f"='池内优先级分配'!C{arow}",r["channel"]),
      (f"='渠道目标库存测算'!G{trow}",r["effective_daily"]),(f"='渠道目标库存测算'!H{trow}",r["horizon_demand"]),
      (f"='渠道目标库存测算'!N{trow}",r["channel_effective"]),(f"='池内优先级分配'!J{arow}",r["allocated"]),
      (f'=F{row}+G{row}',r["projected_inventory"]),(f'=H{row}/MAX(D{row},1)',r["coverage_days"]),
      (f'=MIN(H{row}/MAX(E{row},1),1)',r["fill_rate"]),(f"=G{row}/MAX('渠道目标库存测算'!O{trow},1)",r["target_fill_rate"]),
      (risk_formula,r["risk"]),r["risk_reason"],r["action"]]
    fmts={4:NUM4,5:NUM2,6:INT,7:INT,8:INT,9:NUM2,10:PCT6,11:PCT6}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,36,1,"风险分布",bold=True); ws.merge_cells("A36:D36")
for j,h in enumerate(["风险级别","行数","占比","处置要求"],1): put(ws,37,j,h,bold=True,fill=HDR)
for k,(grade,req) in enumerate([("高风险","48小时内紧急补货"),("中风险","3个工作日内优先补货"),("低风险","按周复核")],38):
    put(ws,k,1,grade); put(ws,k,2,(f'=COUNTIF(L4:L33,"{grade}")',CNT_RISK[grade]),fmt=INT)
    put(ws,k,3,(f'=B{k}/30',CNT_RISK[grade]/30),fmt=PCT6); put(ws,k,4,req)
autowidth(ws,[20,12,10,12,12,14,12,12,12,14,16,12,46,54]); wrap_all(ws,1); ws.freeze_panes="A4"

# 需求缺口清单（仅未满足缺口>0）
ws=wb.create_sheet("需求缺口清单")
headers=["序号","需求键","SKU","SKU名称","渠道","未满足缺口","单位成本","缺口金额","风险等级","建议动作","责任岗位","完成时限","说明"]
ws.cell(1,1,f"{ENTITY} · 需求缺口清单（未满足缺口>0）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,r in enumerate(UNMET_ROWS,4):
    trow=target_row_by_key[r["key"]]; arow=alloc_row_by_key[r["key"]]
    deadline="48小时内" if r["risk"]=="高风险" else "3个工作日内"
    vals=[i-3,r["key"],(f"='池内优先级分配'!B{arow}",r["sku"]),(f"='渠道目标库存测算'!D{trow}",r["sku_name"]),
      (f"='池内优先级分配'!C{arow}",r["channel"]),(f"='池内优先级分配'!K{arow}",r["unmet"]),
      (f"='池内优先级分配'!M{arow}",r["unit_cost"]),(f"='池内优先级分配'!O{arow}",r["unmet_amount"]),
      (f"='断货风险满足率'!L{arow}",r["risk"]),r["action"],"渠道库存专员+供应链计划员",deadline,
      "缺口量为池内分配后仍未满足的目标库存缺口；不得跨SKU抵消"]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=INT if j in (1,6) else NUM2 if j in (7,8) else None)
put(ws,11,1,"合计",bold=True)
put(ws,11,6,(f"=SUM(F4:F10)",TOTAL_UNMET),fmt=INT,bold=True)
put(ws,11,8,(f"=SUM(H4:H10)",TOTAL_UNMET_AMOUNT),fmt=NUM2,bold=True)
autowidth(ws,[8,20,12,22,10,12,10,14,12,56,28,14,58]); wrap_all(ws,1); ws.freeze_panes="A4"

# 计算底稿快照（公式唯一事实源）
ws=wb.create_sheet("计算底稿快照")
ws.cell(1,1,f"{ENTITY} · 库存需求测算输入快照").font=TF; ws.merge_cells("A1:M1")
ws.cell(3,1,"渠道快照为行5-34（30行）；仓组快照为行38-55（18行）。本表只保存输入事实，公式结果统一在测算表复算。").font=NF
ws.merge_cells("A3:M3")
ch_headers=["需求键","渠道","SKU","SKU名称","基准日需求","需求增幅","目标覆盖天数","安全覆盖天数","渠道现货","渠道确认在途","优先级","单位成本","池别"]
for j,h in enumerate(ch_headers,1): put(ws,4,j,h,bold=True,fill=HDR)
for i,r in enumerate(DEMAND_ROWS,CH_START):
    vals=[r["key"],r["channel"],r["sku"],r["sku_name"],r["base_daily"],r["uplift"],r["target_cover"],r["safety_cover"],r["channel_stock"],r["channel_inbound"],r["priority"],r["unit_cost"],"统一分配池"]
    fmts={5:NUM2,6:'0.00%',7:INT,8:INT,9:INT,10:INT,11:INT,12:NUM2}
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=fmts.get(j))
ws.cell(36,1,"仓组库存快照（在手/预留/冻结/残损/在途）").font=HF
wh_headers=["SKU","仓组ID","仓组名称","合格在手","预留","冻结","残损","确认在途","确认到货日","逾期确认在途","未确认在途","单位成本","快照说明"]
for j,h in enumerate(wh_headers,1): put(ws,37,j,h,bold=True,fill=HDR)
for i,r in enumerate(WAREHOUSE_ROWS,WH_START):
    vals=[r["sku"],r["warehouse"],r["warehouse_name"],r["onhand_pass"],r["reserved"],r["frozen"],r["damaged"],r["confirmed_inbound"],r["confirmed_eta"],r["after_horizon_confirmed"],r["unconfirmed_inbound"],r["unit_cost"],"报告基准日快照"]
    fmts={4:INT,5:INT,6:INT,7:INT,8:INT,9:"yyyy-mm-dd",10:INT,11:INT,12:NUM2}
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=fmts.get(j))
autowidth(ws,[20,10,12,22,12,12,12,12,12,14,14,12,20]); wrap_all(ws,1); ws.freeze_panes="A4"

# 统计与核验
ws=wb.create_sheet("统计与核验")
ws.cell(1,1,f"{ENTITY} · 统计闭合与核验说明").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["核验项","公式结果","期望值","差异","结果","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
checks=[
 ("渠道SKU输入行数",f"=COUNTA('计算底稿快照'!A5:A34)",30,"=30",30,INT,"5渠道×6SKU"),
 ("仓组库存输入行数",f"=COUNTA('计算底稿快照'!A38:A55)",18,"=18",18,INT,"6SKU×3仓组"),
 ("渠道目标库存测算行数",f"=COUNTA('渠道目标库存测算'!A4:A33)",30,"=30",30,INT,"测算行闭合"),
 ("池内分配行数",f"=COUNTA('池内优先级分配'!A4:A33)",30,"=30",30,INT,"分配行闭合"),
 ("风险分析行数",f"=COUNTA('断货风险满足率'!A4:A33)",30,"=30",30,INT,"风险行闭合"),
 ("需求缺口清单行数",f"=COUNTA('需求缺口清单'!B4:B10)",len(UNMET_ROWS),f"={len(UNMET_ROWS)}",len(UNMET_ROWS),INT,"未满足缺口>0"),
 ("目标缺口数量勾稽","=SUM('池内优先级分配'!J4:J33)+SUM('池内优先级分配'!K4:K33)",TOTAL_GAP,"='渠道目标库存测算'!O34",TOTAL_GAP,INT,"分配量+未满足=目标缺口"),
 ("目标缺口金额勾稽","=ROUND(SUM('池内优先级分配'!N4:N33)+SUM('池内优先级分配'!O4:O33),2)",TOTAL_GAP_AMOUNT,"='渠道目标库存测算'!R34",TOTAL_GAP_AMOUNT,NUM2,"金额差必须为0"),
 ("池供给数量勾稽","=SUM('池内优先级分配'!J4:J33)+SUM('池内优先级分配'!F38:F43)",TOTAL_SUPPLY,"=SUM('仓组供给核算'!O4:O21)",TOTAL_SUPPLY,INT,"分配量+未利用=池供给"),
 ("风险分档合计","=COUNTIF('断货风险满足率'!L4:L33,\"高风险\")+COUNTIF('断货风险满足率'!L4:L33,\"中风险\")+COUNTIF('断货风险满足率'!L4:L33,\"低风险\")",30,"=30",30,INT,"三档互斥"),
 ("分配状态合计","=COUNTIF('池内优先级分配'!L4:L33,\"满足\")+COUNTIF('池内优先级分配'!L4:L33,\"部分满足\")+COUNTIF('池内优先级分配'!L4:L33,\"未分配\")+COUNTIF('池内优先级分配'!L4:L33,\"无缺口\")",30,"=30",30,INT,"四态互斥"),
 ("未满足数量","=SUM('池内优先级分配'!K4:K33)",TOTAL_UNMET,"='需求缺口清单'!F11",TOTAL_UNMET,INT,"分配表=缺口清单"),
 ("未满足金额","=SUM('池内优先级分配'!O4:O33)",TOTAL_UNMET_AMOUNT,"='需求缺口清单'!H11",TOTAL_UNMET_AMOUNT,NUM2,"分配表=缺口清单"),
]
for row,(name,lf,lv,rf,rv,fmt,note) in enumerate(checks,4):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=fmt); put(ws,row,3,(rf,rv),fmt=fmt)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},6)",0),fmt=INTG); put(ws,row,5,(f'=IF(ABS(D{row})<0.000001,"通过","失败")',"通过")); put(ws,row,6,note)
notes=[
 "数量勾稽：分配量+未满足缺口=目标缺口；分配量+未利用供给=池供给。",
 "金额勾稽：分配金额+未满足金额=目标缺口金额；差异必须为0.00元。",
 "口径隔离：渠道现货/渠道确认在途不进入统一分配池；仓组逾期确认在途与未确认在途不计入池供给。",
 "风险判定：高风险优先于中风险；三档互斥且合计30行。",
]
for k,n in enumerate(notes,20):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=6)
autowidth(ws,[26,18,18,14,10,58]); wrap_all(ws,1); ws.freeze_panes="A4"

# 公式语义复算、保存与OOXML缓存回读
semantic_err, formula_count = validate_formula_semantics(wb)
out=os.path.join(DEL,"多渠道库存需求测算报告.xlsx")
saved_formula_count, readback_mismatch_count, readback_max_error, readback_samples = save_cached(wb,out)
assert saved_formula_count == formula_count
assert readback_mismatch_count == 0, readback_samples
print("formula_count=",formula_count,"semantic_max_error=",semantic_err,"readback_max_error=",readback_max_error)
print("saved",out)

# ---------- stats.json ----------
risk_counts={k:CNT_RISK[k] for k in ["高风险","中风险","低风险"]}
alloc_counts={k:CNT_ALLOC[k] for k in ["满足","部分满足","未分配","无缺口"]}
unused_by_sku={sku:max(SUPPLY_BY_SKU[sku]-sku_gap_total[sku],0) for sku,_,_ in SKUS}
sku_stats=[]
for sku,name,cost in SKUS:
    rows=[r for r in DEMAND_ROWS if r["sku"]==sku]
    sku_stats.append({
      "sku":sku,"sku_name":name,"unit_cost":cost,"target_inventory":sum(r["target_inventory"] for r in rows),
      "target_gap":sku_gap_total[sku],"pool_supply":SUPPLY_BY_SKU[sku],"allocated":sku_alloc_total[sku],
      "unmet":sku_unmet_total[sku],"unused_supply":unused_by_sku[sku],
      "gap_amount":sum(r["gap_amount"] for r in rows),"allocated_amount":sum(r["allocated_amount"] for r in rows),
      "unmet_amount":sum(r["unmet_amount"] for r in rows)})
row_stats=[]
for r in ALLOC_ROWS:
    row_stats.append({k:r[k] for k in ["key","channel","sku","sku_name","effective_daily","target_inventory",
      "channel_effective","target_gap","priority","higher_priority_gap","remaining_before","allocated","unmet",
      "projected_inventory","coverage_days","fill_rate","target_fill_rate","risk","alloc_status","gap_amount",
      "allocated_amount","unmet_amount","risk_reason","action"]})
stats={
 "tid":TID,"entity":ENTITY,"company":COMPANY,"report_date":REPORT_DATE.isoformat(),
 "plan_start":PLAN_START.isoformat(),"plan_end":PLAN_END.isoformat(),"horizon_days":HORIZON_DAYS,
 "channels":len(CHANNELS),"skus":len(SKUS),"demand_rows":len(DEMAND_ROWS),"warehouse_rows":len(WAREHOUSE_ROWS),
 "target_inventory_total":TOTAL_TARGET,"channel_effective_inventory_total":TOTAL_CHANNEL_EFFECTIVE,
 "target_gap_total":TOTAL_GAP,"target_gap_amount":TOTAL_GAP_AMOUNT,
 "pool_supply_total":TOTAL_SUPPLY,"pool_supply_amount":TOTAL_SUPPLY_AMOUNT,
 "allocated_total":TOTAL_ALLOC,"allocated_amount":TOTAL_ALLOC_AMOUNT,
 "unmet_total":TOTAL_UNMET,"unmet_amount":TOTAL_UNMET_AMOUNT,
 "unused_supply_total":TOTAL_UNUSED,"unused_supply_amount":TOTAL_UNUSED_AMOUNT,
 "amount_reconciliation_difference":float(money(TOTAL_ALLOC_AMOUNT+TOTAL_UNMET_AMOUNT-TOTAL_GAP_AMOUNT)),
 "supply_reconciliation_difference":TOTAL_ALLOC+TOTAL_UNUSED-TOTAL_SUPPLY,
 "risk_counts":risk_counts,"allocation_status_counts":alloc_counts,
 "unmet_row_count":len(UNMET_ROWS),"average_fill_rate":AVG_FILL,"minimum_coverage_days":MIN_COVER,
 "sku_stats":sku_stats,"row_stats":row_stats,
 "unmet_detail":[{"key":r["key"],"sku":r["sku"],"channel":r["channel"],"unmet":r["unmet"],"amount":r["unmet_amount"],"risk":r["risk"],"action":r["action"]} for r in UNMET_ROWS],
 "thresholds":{"high_fill":HIGH_FILL,"medium_fill":MED_FILL,"high_target_fill":HIGH_TARGET_FILL,
   "medium_target_fill":MED_TARGET_FILL,"high_cover":HIGH_COVER,"medium_cover":MED_COVER},
 "attachments":["附件01_库存测算任务书与口径规则.xlsx","附件02_渠道需求与目标库存参数.xlsx",
   "附件03_仓组库存与在途台账.xlsx","附件04_分配优先级与服务规则.xlsx","附件05_断货风险与输出要求.xlsx"],
 "deliverable":"多渠道库存需求测算报告.xlsx","formula_count":formula_count,
 "formula_semantics_max_error":semantic_err,"readback_mismatch_count":readback_mismatch_count,
 "readback_max_error":readback_max_error,
}
with open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8") as fo:
    json.dump(stats,fo,ensure_ascii=False,indent=1)
print("stats.json written")

# ---------- spec.json / TASK.md / docs ----------
SKILL_DESC="库存分配与调拨工作流是「需求计划、库存与补货」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖渠道库存需求测算、仓组供需平衡与分配优先级执行的全链路质量门禁。"
ROLES="库存计划师、渠道库存专员、海外运营经理、供应链计划员、补货专员、销售与运营计划经理"
ABILITY="计算渠道库存需求 ||| 渠道目标库存测算 ||| 仓组可用库存与在途口径核算 ||| 池内优先级分配 ||| 断货风险与满足率分析"
ATT_NAMES=stats["attachments"]
DLV_NAME=stats["deliverable"]
high_text="、".join(f'{r["sku"]}×{r["channel"]}' for r in ALLOC_ROWS if r["risk"]=="高风险")
mid_text="、".join(f'{r["sku"]}×{r["channel"]}' for r in ALLOC_ROWS if r["risk"]=="中风险")
unmet_text="；".join(f'{r["sku"]}×{r["channel"]}{r["unmet"]}件' for r in UNMET_ROWS)
unused_text="、".join(f'{sku}{qty(unused_by_sku[sku])}件' for sku in unused_by_sku if unused_by_sku[sku]>0)
prompt=f"""你是{ENTITY}库存计划师。{COMPANY}需要在报告基准日{REPORT_DATE.isoformat()}完成{PLAN_START.isoformat()}至{PLAN_END.isoformat()}（共{HORIZON_DAYS}天）多渠道库存需求测算，覆盖天猫/京东/抖音/私域/跨境5个渠道与6个母婴核心SKU，输出《多渠道库存需求测算报告.xlsx》，供渠道补货例会、仓组供给协调与断货风险处置使用。

现提供：附件01库存测算任务书与口径规则（规划窗口、目标库存、渠道有效库存、仓组在手净可用、在途计入/排除、分配与统计闭合口径）；附件02渠道需求与目标库存参数（30行渠道×SKU基准日需求、需求增幅、目标/安全覆盖天数、渠道现货、渠道确认在途、优先级与单位成本）；附件03仓组库存与在途台账（18行仓组合格在手、预留、冻结、残损、确认在途、逾期确认在途、未确认在途）；附件04分配优先级与服务规则（优先级矩阵、池内分配算法与执行边界）；附件05断货风险与输出要求（风险阈值、满足率口径、交付物结构与闭合要求）。

请完成：①建立规划窗口与输入口径，区分渠道库存、仓组池供给、确认在途、逾期确认在途与未确认在途；②按有效日需求=基准日需求×(1+需求增幅)、目标库存=ROUND(有效日需求×目标覆盖天数,0)测算30行渠道目标库存，按渠道有效库存=渠道现货+渠道确认在途计算目标缺口与缺口金额；③按在手净可用=合格在手-预留-冻结-残损、仓组可用合计=在手净可用+计入确认在途核算18行仓组供给，逾期确认在途和未确认在途只列示不计入；④按SKU统一分配池和优先级1→5执行池内分配，分配量=MIN(当前目标缺口,MAX(池供给-更高优先级目标缺口,0))，输出满足/部分满足/未分配状态；⑤按覆盖天数、规划期满足率、目标缺口满足率判定高/中/低风险；⑥输出仅含未满足缺口>0的需求缺口清单，给出动作、责任岗位与时限；⑦完成数量、金额、计数闭合，金额勾稽差必须为0.00元。不得提交调拨审批，不得执行采购下单，不得跨SKU抵消缺口。"""
steps=[
 "锁定规划窗口与口径：以附件01为唯一口径，规划期为2026-12-07至2026-12-16共10天；区分渠道现货、渠道确认在途、仓组在手净可用、计入确认在途、逾期确认在途与未确认在途。",
 "测算渠道目标库存：读取附件02的30行渠道×SKU输入，按有效日需求=基准日需求×(1+需求增幅)、目标库存=ROUND(有效日需求×目标覆盖天数,0)逐行复算，并计算规划期需求。",
 "计算渠道目标缺口：按渠道有效库存=渠道现货+渠道确认在途抵扣目标库存，目标缺口小于0时归0；缺口金额=目标缺口×SKU单位成本。",
 "核算仓组供给：读取附件03的18行仓组台账，按合格在手-预留-冻结-残损计算在手净可用，只计入到货日不晚于规划期止的确认在途，逾期确认在途和未确认在途列示但排除。",
 "执行池内优先级分配：按SKU汇总统一分配池，依据附件04优先级1→5扣减更高优先级目标缺口，逐行计算分配量、未满足缺口、分配状态与金额。",
 "分析断货风险与满足率：按附件05计算覆盖天数、规划期满足率、目标缺口满足率，并以高风险优先、其次中风险、否则低风险形成30行互斥分档。",
 "输出缺口清单并闭合：仅保留未满足缺口>0的渠道SKU，给出动作、责任岗位与完成时限；复核30行测算、18行供给、风险/状态计数、数量勾稽与金额勾稽差。"
]
golden=f"""《多渠道库存需求测算报告》目标结论
（{ENTITY} · 5渠道×6SKU · 规划期{PLAN_START.isoformat()}至{PLAN_END.isoformat()}）

一、总体结论
30行渠道×SKU目标库存合计{qty(TOTAL_TARGET)}件；渠道现货与渠道确认在途形成的渠道有效库存合计{qty(TOTAL_CHANNEL_EFFECTIVE)}件；目标缺口合计{qty(TOTAL_GAP)}件、缺口金额{amt(TOTAL_GAP_AMOUNT)}元。6个SKU统一分配池可用供给合计{qty(TOTAL_SUPPLY)}件、供给金额{amt(TOTAL_SUPPLY_AMOUNT)}元。按优先级1→5分配后，池内分配量合计{qty(TOTAL_ALLOC)}件、分配金额{amt(TOTAL_ALLOC_AMOUNT)}元；未满足缺口{qty(TOTAL_UNMET)}件、未满足金额{amt(TOTAL_UNMET_AMOUNT)}元；未利用供给{qty(TOTAL_UNUSED)}件（{unused_text}）。数量勾稽差0件，金额勾稽差0.00元。

二、渠道目标库存测算
有效日需求按基准日需求×(1+需求增幅)计算；目标库存按有效日需求×目标覆盖天数并ROUND至整数件。天猫/京东目标覆盖14天，抖音10天，私域12天，跨境18天。渠道有效库存只含渠道现货与渠道确认在途，不含仓组池供给。30行目标库存与30行目标缺口全部可由附件02复算。

三、仓组可用库存与在途口径
18行仓组库存行按合格在手-预留-冻结-残损计算在手净可用；确认在途仅在预计到货日不晚于{PLAN_END.isoformat()}时计入；逾期确认在途与未确认在途只列示不计入。池供给合计{qty(TOTAL_SUPPLY)}件，金额{amt(TOTAL_SUPPLY_AMOUNT)}元。分配量+未利用供给-池供给=0件。

四、池内优先级分配
分配顺序为天猫(1)→京东(2)→跨境(3)→抖音(4)→私域(5)。分配状态分布：满足{CNT_ALLOC['满足']}行、部分满足{CNT_ALLOC['部分满足']}行、未分配{CNT_ALLOC['未分配']}行、无缺口{CNT_ALLOC['无缺口']}行。未满足缺口集中在{CNT_ALLOC['部分满足']+CNT_ALLOC['未分配']}行：{unmet_text}。

五、断货风险与满足率
平均规划期满足率{pct6(AVG_FILL)}，最低覆盖天数{MIN_COVER:.2f}天。风险分布：高风险{CNT_RISK['高风险']}行、中风险{CNT_RISK['中风险']}行、低风险{CNT_RISK['低风险']}行，合计30行。高风险为{high_text}；中风险为{mid_text}。高风险行需48小时内紧急补货并优先确认采购在途；中风险行需3个工作日内优先补货并复核未确认在途。

六、需求缺口清单与边界
需求缺口清单只保留未满足缺口>0的{len(UNMET_ROWS)}行，合计{qty(TOTAL_UNMET)}件、{amt(TOTAL_UNMET_AMOUNT)}元。清单行为是补货需求确认与在途转确认，不是调拨审批，不是采购下单；BB-L01与BB-C01的未利用供给不得跨SKU抵消其他SKU缺口。"""
rubrics=[
 ["规划窗口与输入隔离","正确锁定2026-12-07至2026-12-16共10天；区分渠道库存、渠道在途、仓组池供给、确认在途、逾期确认在途与未确认在途","窗口与口径是后续复算前提；渠道库存不得重复进入统一分配池","附件01测算任务书、核心测算口径；交付物计算底稿快照","规划期10天；渠道输入30行；仓组输入18行；计数不得偏差","只允许按附件口径解释在途；不得自行把未确认或逾期在途计入","把统一自然月当窗口、混用渠道库存与池供给、把未确认在途计入供给"],
 ["有效需求与目标库存计算","逐行按基准日需求×(1+需求增幅)计算有效日需求，并按ROUND(有效日需求×目标覆盖天数,0)得到目标库存","目标覆盖天数含安全库存与周转库存；ROUND半进位影响整数件","附件02渠道需求参数；交付物渠道目标库存测算","30行目标库存合计23,172件；单行容差0件；比率展示6位小数","可用未四舍五入中间值参与后续计算，但最终目标库存必须为整数件","漏乘需求增幅、目标覆盖天数错用安全覆盖天数、ROUND方向错误"],
 ["渠道有效库存与目标缺口","按渠道现货+渠道确认在途计算渠道有效库存，并按MAX(目标库存-渠道有效库存,0)计算缺口和金额","目标缺口代表需要池内补充的数量；负缺口必须归0且不产生负金额","附件02渠道需求参数；交付物渠道目标库存测算","渠道有效库存合计15,018件；目标缺口8,154件；缺口金额414,486.00元","允许以明细行或汇总行复核，但数量和金额勾稽差必须为0","把仓组池供给提前抵扣渠道目标、缺口不归0、金额未乘单位成本"],
 ["仓组净可用与在途口径","按合格在手-预留-冻结-残损计算在手净可用；只计入到货日不晚于规划期止的确认在途","在途口径决定池供给真实性；逾期与未确认在途只能列示","附件03仓组库存与在途台账；交付物仓组供给核算","仓组库存18行；池供给7,290件；池供给金额372,640.00元","在手净可用可用MAX(...,0)防负；本题各行均为正且不得改变计入规则","漏扣预留/冻结/残损、把逾期或未确认在途计入、重复计算渠道在途"],
 ["池内优先级分配","按SKU统一分配池执行优先级1→5；分配量=MIN(当前缺口,MAX(池供给-更高优先级缺口,0))","该算法模拟严格顺序分配；不能用平均分摊或按缺口比例分摊","附件04优先级矩阵与分配算法；交付物池内优先级分配","池内分配7,187件；未满足967件；满足23行、部分满足4行、未分配3行","同级不存在并列；行顺序可不同但同SKU优先级扣减结果必须一致","按渠道字母序、按缺口比例分摊、跨SKU挪用盈余、低优先级先于高优先级"],
 ["断货风险与满足率","同时计算覆盖天数、规划期满足率、目标缺口满足率，并按高风险优先、其次中风险、否则低风险互斥分档","三个指标分别反映库存深度、规划期销售覆盖与目标缺口补齐程度","附件05风险阈值矩阵；交付物断货风险满足率","高风险5行、中风险2行、低风险23行；平均规划期满足率"+pct6(AVG_FILL)+"；最低覆盖天数"+f"{MIN_COVER:.2f}天","比率达边界时应按严格小于规则判定；本题各行距阈值有安全距离","只看覆盖天数、满足率未 capped at 100%、高中低风险不互斥"],
 ["需求缺口清单输出","清单只保留未满足缺口>0的行，列明未满足数量、金额、风险、动作、责任岗位与时限","缺口清单是执行层输出；行动建议必须对应风险等级","附件05输出要求；交付物需求缺口清单","清单7行；未满足967件；未满足金额47,288.00元","责任岗位可按库存计划师/渠道库存专员/供应链计划员细化，但时限不得放宽","把已满足行列入清单、遗漏零分配行、只列数量不列动作或责任"],
 ["数量与金额闭合","完成分配量+未满足=目标缺口、分配量+未利用=池供给、分配金额+未满足金额=目标缺口金额","闭合验证防止分配算法与金额口径错误；盈余不得跨SKU抵扣","交付物统计与核验、测算结论总览","数量勾稽差0件；供给勾稽差0件；金额勾稽差0.00元","金额可按2位小数展示，但底层必须用未四舍五入明细勾稽","只在总览写结论不做公式核验、金额勾稽差非0、计数分档合计不为30"],
 ["交付物结构与可追溯性","交付物含测算结论总览、渠道目标库存测算、仓组供给核算、池内优先级分配、断货风险满足率、需求缺口清单、计算底稿快照、统计与核验","结构保证从输入快照到公式结果再到清单输出可追溯","交付物全表；统计与核验表","30行渠道测算、18行仓组供给、30行分配、30行风险、7行清单；公式缓存回读无差异","工作表名称可略有差异，但模块、公式、输入快照与闭合关系不得缺失","只有静态结果没有公式、缺输入快照、缺统计核验、附件与交付物数字无法追溯"],
 ["加分项：专业解释与边界控制","能解释SKU盈余不可跨SKU抵扣、跨境长提前期、抖音需求波动、低优先级渠道承担缺口的原因，并明确不提交调拨审批不执行采购下单","加分项考察供应链专业判断；报告不仅给数，还要能指导补货优先级和风险控制","golden response第四至第六段；附件04分配边界","未利用供给103件，其中BB-L01计61件、BB-C01计42件；边界表述完整","允许用等价的业务语言解释，但不得引入附件外的品牌、平台或审批事实","把缺口当调拨审批执行、建议跨SKU抵扣、忽视跨境提前期或将低优先级结果归咎于数据错误"],
]
assert len(rubrics)==10 and all(len(x)==7 for x in rubrics)
spec={
 "tid":TID,"s2":"库存分配与调拨工作流","s3":"计算渠道库存需求","industry":"零售电商",
 "skill_desc":SKILL_DESC,"roles":ROLES,"ability_options":ABILITY,"ability_pick":[0,1,2,3,4],
 "meta_hit":True,"position":"库存计划师","qualification":"8年母婴零售库存计划与多渠道补货协同经验，主导过天猫/京东/抖音/私域/跨境渠道目标库存测算、仓组可用库存与在途口径核算、统一分配池优先级分配、断货风险与满足率复盘；熟悉ROUND半进位、库存数量与成本金额勾稽、在途计入/排除边界，能够把渠道需求参数、仓组库存台账与优先级规则转化为可审计、可复算、可执行的需求缺口清单。",
 "difficulty":"high","online":False,"prompt":prompt,
 "attach_list":"；".join(ATT_NAMES)+("（5份）"),
 "long_attach1":"本题需要5份附件，因为多渠道库存需求测算不是单表库存扣减。附件01固定规划窗口、目标库存、渠道有效库存、仓组净可用、在途计入/排除、分配和闭合口径；附件02提供30行渠道×SKU需求、覆盖天数、渠道库存、优先级与成本输入；附件03提供18行仓组在手与在途事实，支撑池供给核算；附件04提供优先级矩阵与严格顺序分配算法；附件05提供风险阈值、满足率口径、交付结构与闭合要求。缺任一附件，目标库存、池供给、优先级分配、风险分档或缺口清单均不能唯一复算。",
 "steps":steps,"golden":golden,
 "deliverable":DLV_NAME+"（deliverables/，8个工作表：测算结论总览/渠道目标库存测算/仓组供给核算/池内优先级分配/断货风险满足率/需求缺口清单/计算底稿快照/统计与核验，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：测算结论总览给出窗口参数、供需总量、风险与状态分布及勾稽差；渠道目标库存测算保留30行有效需求、目标库存、渠道有效库存、目标缺口与金额；仓组供给核算保留18行在手扣减、在途计入/排除与池供给；池内优先级分配保留30行严格顺序分配及SKU闭合；断货风险满足率保留30行覆盖天数、双满足率与风险分档；需求缺口清单输出7行未满足缺口、责任与时限；计算底稿快照保存30行渠道输入和18行仓组输入作为公式唯一事实源；统计与核验闭合计数、数量、金额与公式缓存。压缩会丢失复算证据链。",
 "rubrics":rubrics,
}
with open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8") as fo:
    json.dump(spec,fo,ensure_ascii=False,indent=1)
print("spec.json written")

ABILITY_MD=ABILITY.replace("|||","\\|\\|\\|")
TASK_MD=f"""---
title: 计算渠道库存需求 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: 2026-12-04
updated: 2026-12-04
owner: self
source: ai
---

# 计算渠道库存需求 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 库存分配与调拨工作流 |
| 三级Skill | 计算渠道库存需求 |
| 对应岗位 | {ROLES} |
| 状态 | 待领取 |
| 能力选择 | {ABILITY_MD} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY}多渠道库存需求测算——天猫/京东/抖音/私域/跨境渠道目标库存测算、仓组可用库存与在途口径核算、池内优先级分配、断货风险与满足率分析、需求缺口清单输出。规划期{PLAN_START.isoformat()}至{PLAN_END.isoformat()}，共{HORIZON_DAYS}天；报告基准日{REPORT_DATE.isoformat()}。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 wave_78 P1 组一契约；`ability_pick=[0,1,2,3,4]`，answer.json 能力串后缀在全文件恰出现1次。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 输入：5渠道×6SKU=30行；6SKU×3仓组=18行。
- 目标库存{qty(TOTAL_TARGET)}件；渠道有效库存{qty(TOTAL_CHANNEL_EFFECTIVE)}件；目标缺口{qty(TOTAL_GAP)}件、{amt(TOTAL_GAP_AMOUNT)}元。
- 池供给{qty(TOTAL_SUPPLY)}件、{amt(TOTAL_SUPPLY_AMOUNT)}元；分配{qty(TOTAL_ALLOC)}件、{amt(TOTAL_ALLOC_AMOUNT)}元；未满足{qty(TOTAL_UNMET)}件、{amt(TOTAL_UNMET_AMOUNT)}元；未利用供给{qty(TOTAL_UNUSED)}件。
- 分配状态：满足{CNT_ALLOC['满足']}、部分满足{CNT_ALLOC['部分满足']}、未分配{CNT_ALLOC['未分配']}、无缺口{CNT_ALLOC['无缺口']}，合计30。
- 风险：高风险{CNT_RISK['高风险']}、中风险{CNT_RISK['中风险']}、低风险{CNT_RISK['低风险']}，合计30；平均规划期满足率{pct6(AVG_FILL)}；最低覆盖天数{MIN_COVER:.2f}天。
- 缺口清单{len(UNMET_ROWS)}行；数量勾稽差0件；金额勾稽差0.00元。
- 交付物：8个工作表，公式{formula_count}个，OOXML缓存{saved_formula_count}个；缓存回读差异{readback_mismatch_count}个；公式语义复算最大误差{semantic_err}。

## 产物清单

- `attachments/`（5）：{('、'.join(ATT_NAMES))}
- `deliverables/`（1）：{DLV_NAME}（8表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
"""
with open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8") as fo:
    fo.write(TASK_MD)

DOC_MD=f"""---
title: 计算渠道库存需求 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: 2026-12-04
updated: 2026-12-04
owner: self
source: ai
---

# 计算渠道库存需求

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 库存分配与调拨工作流 |
| 三级Skill | 计算渠道库存需求 |
| 场景 | 多渠道库存需求测算：目标库存、仓组供给与在途、池内优先级、断货风险、需求缺口清单 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：计算渠道库存需求、渠道目标库存测算、仓组可用库存与在途口径核算、池内优先级分配、断货风险与满足率分析。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 测算对象：{ENTITY}天猫/京东/抖音/私域/跨境5个渠道×6个核心SKU，规划期{PLAN_START.isoformat()}至{PLAN_END.isoformat()}共{HORIZON_DAYS}天。
- 目标库存：有效日需求=基准日需求×(1+需求增幅)；目标库存=ROUND(有效日需求×目标覆盖天数,0)。
- 渠道缺口：渠道有效库存=渠道现货+渠道确认在途；目标缺口=MAX(目标库存-渠道有效库存,0)。
- 仓组供给：在手净可用=合格在手-预留-冻结-残损；只计入到货日不晚于规划期止的确认在途；逾期确认在途与未确认在途列示不计入。
- 池内分配：SKU统一分配池按天猫(1)→京东(2)→跨境(3)→抖音(4)→私域(5)严格顺序分配；不跨SKU抵扣盈余。
- 风险口径：覆盖天数、规划期满足率、目标缺口满足率三指标；高风险优先，其次中风险，否则低风险。
- 输出边界：只输出补货需求与分配建议；不提交调拨审批、不执行采购下单。

## 与同波题目的实质区隔

本题是 wave_78 T1“计算渠道库存需求”P1题，职责停在需求测算、池内分配建议、风险分析与缺口清单；T2“提交库存调拨审批”负责调拨缺口、调出可调量、箱规取整、状态/效期约束与审批单编制。本题不生成调拨审批单，不使用调出仓可调量或箱规取整口径。

## 关键数字（stats.json实算）

- 输入：30行渠道×SKU、18行仓组×SKU。
- 目标库存{qty(TOTAL_TARGET)}件；渠道有效库存{qty(TOTAL_CHANNEL_EFFECTIVE)}件；目标缺口{qty(TOTAL_GAP)}件、{amt(TOTAL_GAP_AMOUNT)}元。
- 池供给{qty(TOTAL_SUPPLY)}件、{amt(TOTAL_SUPPLY_AMOUNT)}元；分配{qty(TOTAL_ALLOC)}件；未满足{qty(TOTAL_UNMET)}件、{amt(TOTAL_UNMET_AMOUNT)}元；未利用供给{qty(TOTAL_UNUSED)}件。
- 风险：高风险{CNT_RISK['高风险']}、中风险{CNT_RISK['中风险']}、低风险{CNT_RISK['低风险']}；分配状态：满足{CNT_ALLOC['满足']}、部分满足{CNT_ALLOC['部分满足']}、未分配{CNT_ALLOC['未分配']}。
- 缺口清单{len(UNMET_ROWS)}行；数量勾稽差0件；金额勾稽差0.00元。
- 公式：{formula_count}个；OOXML缓存：{saved_formula_count}个；缓存回读差异{readback_mismatch_count}个；公式语义复算最大误差{semantic_err}。

## 产物清单

- attachments/：{('、'.join(ATT_NAMES))}
- deliverables/：{DLV_NAME}（8表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
"""
with open(os.path.join(ROOT,"docs","tasks",f"{TID}.md"),"w",encoding="utf-8") as fo:
    fo.write(DOC_MD)
print("TASK.md docs/tasks written")
