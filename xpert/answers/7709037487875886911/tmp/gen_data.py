#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037487875886911 棉朵BloomBaby 2027年度常规传播预算分配。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime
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

TID = "7709037487875886911"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
YEAR = 2027
FREEZE = date(2026, 12, 15)
TOTAL_BUDGET = Decimal("12000000.00")
INFLUENCER_ENVELOPE = Decimal("1250000.00")
GMV_TARGET = Decimal("40000000.00")
NEW_CUSTOMER_TARGET = Decimal("9000.00")
REACH_TARGET = Decimal("24000000.00")
USAGE_RATE = Decimal("0.08")
SERVICE_RATE = Decimal("0.05")
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
CENT = Decimal("0.01")
def money(x): return D(x).quantize(CENT, rounding=ROUND_HALF_UP)
def q2(x): return D(x).quantize(CENT, rounding=ROUND_HALF_UP)
def q0(x): return D(x).quantize(Decimal("1"), rounding=ROUND_HALF_UP)
def pct6(x): return f"{float(x)*100:.6f}%"
def fm(x): return f"{D(x):,.2f}"

# 渠道输入：id, 名称, 年度战略权重, 保底, 渠道上限, 预测ROAS, ROAS门槛,
# 优先级分, 新客/万元, 有效触达/万元, 达人标记, Q1-Q4占比, 渠道职责
CHANNEL_ROWS = [
 ("C01","效果信息流广告","0.21","1000000.00","3000000.00","3.20","2.60",95,"8.5","24000",0,"0.22","0.27","0.25","0.26","效果获客","母婴人群定向与效果转化收口"),
 ("C02","搜索与购物意图广告","0.15","800000.00","2200000.00","4.10","3.00",90,"7.2","12000",0,"0.24","0.26","0.24","0.26","意图承接","承接品牌词、品类词与购物意图流量"),
 ("C03","电商站内推广","0.18","900000.00","2100000.00","4.60","3.20",98,"9.1","15000",0,"0.22","0.28","0.23","0.27","站内转化","站内搜索、推荐位与店铺活动承接"),
 ("C04","内容种草与社媒传播","0.12","600000.00","1800000.00","2.40","2.40",78,"5.4","30000",0,"0.25","0.25","0.24","0.26","心智种草","育儿场景内容、社媒话题与口碑沉淀"),
 ("C05","达人合作（专户）","0.15","700000.00","2000000.00","2.90","2.20",88,"6.8","42000",1,"0.20","0.30","0.22","0.28","信任背书","头部/腰部达人与KOC分层合作，专户单列"),
 ("C06","私域会员运营","0.08","400000.00","1000000.00","5.20","3.50",84,"3.5","8000",0,"0.25","0.25","0.25","0.25","复购经营","会员分层、复购唤醒与私域活动"),
 ("C07","线下亲子体验活动","0.07","300000.00","900000.00","1.90","2.00",52,"4.0","10000",0,"0.20","0.25","0.30","0.25","体验转化","门店体验、亲子活动与本地社群联动"),
 ("C08","PR与品牌公关","0.04","500000.00","800000.00","1.60","1.50",45,"1.8","18000",0,"0.25","0.20","0.25","0.30","品牌信任","媒体关系、公益议题与品牌背书"),
]

CHANNELS = []
for row in CHANNEL_ROWS:
    cid,name,weight,floor,cap,roas,threshold,priority,newcoef,reachcoef,infl,q1,q2s,q3,q4,role,note = row
    ch = dict(id=cid,name=name,weight=D(weight),floor=money(floor),cap=money(cap),roas=D(roas),threshold=D(threshold),
              priority=priority,newcoef=D(newcoef),reachcoef=D(reachcoef),influencer=bool(infl),
              qshares=[D(q1),D(q2s),D(q3),D(q4)],role=role,note=note)
    ch["initial"] = money(TOTAL_BUDGET * ch["weight"])
    ch["effective_cap"] = min(ch["cap"], INFLUENCER_ENVELOPE) if ch["influencer"] else ch["cap"]
    ch["roas_pass"] = ch["roas"] >= ch["threshold"]
    ch["roas_equal"] = ch["roas"] == ch["threshold"]
    ch["floor_flag"] = ch["initial"] < ch["floor"]
    ch["pre_cap"] = ch["floor"] if not ch["roas_pass"] else max(ch["initial"], ch["floor"])
    ch["cap_release"] = money(max(ch["pre_cap"] - ch["cap"], Decimal("0.00")))
    after_cap = ch["pre_cap"] - ch["cap_release"]
    ch["influencer_release"] = money(max(after_cap - INFLUENCER_ENVELOPE, Decimal("0.00"))) if ch["influencer"] else Decimal("0.00")
    ch["base"] = money(after_cap - ch["influencer_release"])
    ch["roas_release"] = money(max(ch["initial"] - ch["floor"], Decimal("0.00"))) if not ch["roas_pass"] else Decimal("0.00")
    ch["floor_uplift"] = money(max(ch["floor"] - ch["initial"], Decimal("0.00"))) if ch["floor_flag"] else Decimal("0.00")
    ch["base_delta"] = money(ch["base"] - ch["initial"])
    if not ch["roas_pass"]:
        ch["constraint_status"] = "ROAS未达门槛压至保底"
    elif ch["influencer_release"] > 0:
        ch["constraint_status"] = "达人专户超限单列封存"
    elif ch["cap_release"] > 0:
        ch["constraint_status"] = "渠道上限触顶"
    elif ch["floor_uplift"] > 0:
        ch["constraint_status"] = "初始低于保底抬升"
    elif ch["roas_equal"]:
        ch["constraint_status"] = "ROAS压线通过"
    else:
        ch["constraint_status"] = "常规约束内"
    CHANNELS.append(ch)

assert len(CHANNELS) == 8
assert sum(ch["weight"] for ch in CHANNELS) == Decimal("1.00")
assert all(sum(ch["qshares"]) == Decimal("1.00") for ch in CHANNELS)
assert sum(ch["initial"] for ch in CHANNELS) == TOTAL_BUDGET
assert all(ch["cap"] >= ch["floor"] for ch in CHANNELS)

BASE_TOTAL = sum(ch["base"] for ch in CHANNELS)
SURPLUS0 = money(TOTAL_BUDGET - BASE_TOTAL)
assert SURPLUS0 > 0

# 两轮 capped proportional redistribution + 分位残差闭环。
for ch in CHANNELS:
    ch["headroom0"] = money(max(ch["effective_cap"] - ch["base"], Decimal("0.00")))
    ch["eligible1"] = ch["roas_pass"] and ch["headroom0"] > 0
SCORE1 = sum(ch["priority"] for ch in CHANNELS if ch["eligible1"])
assert SCORE1 > 0
assigned1 = Decimal("0.00")
for ch in CHANNELS:
    if ch["eligible1"]:
        ch["round1_raw"] = q2(SURPLUS0 * D(ch["priority"]) / D(SCORE1))
        ch["round1"] = min(ch["round1_raw"], ch["headroom0"])
    else:
        ch["round1_raw"] = Decimal("0.00")
        ch["round1"] = Decimal("0.00")
    ch["after1"] = money(ch["base"] + ch["round1"])
    ch["headroom1"] = money(max(ch["effective_cap"] - ch["after1"], Decimal("0.00")))
    assigned1 += ch["round1"]
REMAIN1 = money(SURPLUS0 - assigned1)
assert REMAIN1 > 0
for ch in CHANNELS:
    ch["eligible2"] = ch["eligible1"] and ch["headroom1"] > 0
SCORE2 = sum(ch["priority"] for ch in CHANNELS if ch["eligible2"])
assert SCORE2 > 0
assigned2 = Decimal("0.00")
for ch in CHANNELS:
    if ch["eligible2"]:
        ch["round2_raw"] = q2(REMAIN1 * D(ch["priority"]) / D(SCORE2))
        ch["round2"] = min(ch["round2_raw"], ch["headroom1"])
    else:
        ch["round2_raw"] = Decimal("0.00")
        ch["round2"] = Decimal("0.00")
    ch["pre_final"] = money(ch["after1"] + ch["round2"])
    assigned2 += ch["round2"]
RESIDUAL = money(TOTAL_BUDGET - sum(ch["pre_final"] for ch in CHANNELS))

candidates = []
for ch in CHANNELS:
    head = money(ch["effective_cap"] - ch["pre_final"])
    above_floor = money(ch["pre_final"] - ch["floor"])
    fits = head >= RESIDUAL if RESIDUAL >= 0 else above_floor >= -RESIDUAL
    if ch["eligible2"] and fits:
        candidates.append(ch)
assert candidates
RESIDUAL_RECIPIENT = max(candidates, key=lambda x: x["priority"])["id"]
for ch in CHANNELS:
    ch["residual_adjust"] = RESIDUAL if ch["id"] == RESIDUAL_RECIPIENT else Decimal("0.00")
    ch["final"] = money(ch["pre_final"] + ch["residual_adjust"])
    ch["final_share"] = ch["final"] / TOTAL_BUDGET
    ch["final_cap_headroom"] = money(ch["effective_cap"] - ch["final"])
    ch["final_above_floor"] = money(ch["final"] - ch["floor"])
    ch["at_effective_cap"] = abs(ch["final_cap_headroom"]) < Decimal("0.005")
    ch["at_floor"] = abs(ch["final_above_floor"]) < Decimal("0.005")
    if not ch["roas_pass"]:
        ch["algorithm_status"] = "ROAS未达标，保底冻结"
    elif ch["influencer"]:
        ch["algorithm_status"] = "专户上限封存，不接受回流"
    elif ch["at_effective_cap"]:
        ch["algorithm_status"] = "再分配后触顶" if (ch["round1"] > 0 or ch["round2"] > 0 or ch["residual_adjust"] != 0) else "基础约束触顶封存"
    elif ch["round1"] > 0 or ch["round2"] > 0 or ch["residual_adjust"] != 0:
        ch["algorithm_status"] = "承接超限再分配"
    else:
        ch["algorithm_status"] = "维持基础分配"

FINAL_TOTAL = sum(ch["final"] for ch in CHANNELS)
assert FINAL_TOTAL == TOTAL_BUDGET
assert all(ch["floor"] <= ch["final"] <= ch["effective_cap"] for ch in CHANNELS)
assert abs(RESIDUAL) <= Decimal("0.01")

# 季度节奏：Q1-Q3四舍五入到分，Q4承接尾差，确保年度闭合。
for ch in CHANNELS:
    vals = [money(ch["final"] * ch["qshares"][i]) for i in range(3)]
    vals.append(money(ch["final"] - sum(vals)))
    ch["quarter_budgets"] = vals
    ch["quarter_diff"] = money(sum(vals) - ch["final"])
assert all(ch["quarter_diff"] == 0 for ch in CHANNELS)
QUARTER_TOTALS = [sum(ch["quarter_budgets"][i] for ch in CHANNELS) for i in range(4)]
assert sum(QUARTER_TOTALS) == TOTAL_BUDGET

# KPI测算：分渠道先按口径舍入，再汇总，保证表内可复算。
for ch in CHANNELS:
    ch["gmv"] = q2(ch["final"] * ch["roas"])
    ch["new_customers"] = q2(ch["final"] / D(10000) * ch["newcoef"])
    ch["reach"] = q0(ch["final"] / D(10000) * ch["reachcoef"])
GMV_TOTAL = sum(ch["gmv"] for ch in CHANNELS)
NEW_TOTAL = sum(ch["new_customers"] for ch in CHANNELS)
REACH_TOTAL = sum(ch["reach"] for ch in CHANNELS)
BLENDED_ROAS = GMV_TOTAL / TOTAL_BUDGET
KPI_ROWS = [
    ("增量GMV", GMV_TOTAL, GMV_TARGET, "元"),
    ("新客数", NEW_TOTAL, NEW_CUSTOMER_TARGET, "人"),
    ("有效触达", REACH_TOTAL, REACH_TARGET, "人次"),
]
KPI = []
for name, actual, target, unit in KPI_ROWS:
    KPI.append(dict(name=name, actual=actual, target=target, gap=actual-target,
                    attainment=actual/target, reachable=actual >= target, unit=unit))
KPI_REACHABLE_COUNT = sum(1 for x in KPI if x["reachable"])
KPI_GAP_COUNT = len(KPI) - KPI_REACHABLE_COUNT

# 达人专户费用输入与单列核算。
INFLUENCER_PACKAGES = [
    ("头部母婴达人", 2, Decimal("180000.00"), "深度测评+直播专场"),
    ("腰部垂类达人", 6, Decimal("80000.00"), "场景短视频+图文笔记"),
    ("KOC真实体验", 20, Decimal("10000.00"), "试用反馈+社群种草"),
]
INFL_ROWS = []
for name, count, fee, note in INFLUENCER_PACKAGES:
    INFL_ROWS.append(dict(name=name, count=count, fee=fee, amount=money(D(count)*fee), note=note))
CREATOR_SUBTOTAL = sum(x["amount"] for x in INFL_ROWS)
USAGE_COST = money(CREATOR_SUBTOTAL * USAGE_RATE)
SERVICE_COST = money(CREATOR_SUBTOTAL * SERVICE_RATE)
COMMITTED_COST = money(CREATOR_SUBTOTAL + USAGE_COST + SERVICE_COST)
INCENTIVE_POOL = money(INFLUENCER_ENVELOPE - COMMITTED_COST)
INFLUENCER_COST_TOTAL = money(COMMITTED_COST + INCENTIVE_POOL)
INFLUENCER_COUNT = sum(x["count"] for x in INFL_ROWS)
INFL = next(ch for ch in CHANNELS if ch["influencer"])
INFLUENCER_BACKFLOW = money(INFL["final"] - INFL["base"])
assert INFLUENCER_COST_TOTAL == INFLUENCER_ENVELOPE == INFL["final"]
assert INCENTIVE_POOL >= 0 and INFLUENCER_BACKFLOW == 0

# 计数与勾稽。
ROAS_PASS_COUNT = sum(1 for ch in CHANNELS if ch["roas_pass"])
ROAS_FAIL_COUNT = len(CHANNELS) - ROAS_PASS_COUNT
ROAS_EQUAL_COUNT = sum(1 for ch in CHANNELS if ch["roas_equal"])
FLOOR_UPLIFT_COUNT = sum(1 for ch in CHANNELS if ch["floor_uplift"] > 0)
ROAS_RELEASE_COUNT = sum(1 for ch in CHANNELS if ch["roas_release"] > 0)
INFLUENCER_OVERRUN_COUNT = sum(1 for ch in CHANNELS if ch["influencer_release"] > 0)
CAP_HIT_COUNT = sum(1 for ch in CHANNELS if ch["cap_release"] > 0)
FINAL_CAP_COUNT = sum(1 for ch in CHANNELS if ch["at_effective_cap"])
FINAL_FLOOR_COUNT = sum(1 for ch in CHANNELS if ch["at_floor"])
ROUND1_COUNT = sum(1 for ch in CHANNELS if ch["round1"] > 0)
ROUND2_COUNT = sum(1 for ch in CHANNELS if ch["round2"] > 0)
RESIDUAL_COUNT = sum(1 for ch in CHANNELS if ch["residual_adjust"] != 0)
INITIAL_TOTAL = sum(ch["initial"] for ch in CHANNELS)
FLOOR_UPLIFT_TOTAL = sum(ch["floor_uplift"] for ch in CHANNELS)
ROAS_RELEASE_TOTAL = sum(ch["roas_release"] for ch in CHANNELS)
INFLUENCER_RELEASE_TOTAL = sum(ch["influencer_release"] for ch in CHANNELS)
CAP_RELEASE_TOTAL = sum(ch["cap_release"] for ch in CHANNELS)
BRIDGE_BASE = money(INITIAL_TOTAL + FLOOR_UPLIFT_TOTAL - ROAS_RELEASE_TOTAL - INFLUENCER_RELEASE_TOTAL - CAP_RELEASE_TOTAL)
assert BRIDGE_BASE == BASE_TOTAL
assert ROAS_PASS_COUNT + ROAS_FAIL_COUNT == len(CHANNELS)
assert KPI_REACHABLE_COUNT + KPI_GAP_COUNT == len(KPI)
assert ROAS_EQUAL_COUNT == 1 and INFLUENCER_OVERRUN_COUNT == 1 and CAP_HIT_COUNT == 1

CLOSURE_DIFFS = {
    "initial_budget": money(INITIAL_TOTAL - TOTAL_BUDGET),
    "constraint_bridge": money(INITIAL_TOTAL + FLOOR_UPLIFT_TOTAL - ROAS_RELEASE_TOTAL - INFLUENCER_RELEASE_TOTAL - CAP_RELEASE_TOTAL - BASE_TOTAL),
    "final_budget": money(FINAL_TOTAL - TOTAL_BUDGET),
    "redistribution_pool": money(assigned1 + assigned2 + sum(ch["residual_adjust"] for ch in CHANNELS) - SURPLUS0),
    "influencer_budget": money(INFL["final"] - INFLUENCER_ENVELOPE),
    "influencer_cost": money(INFLUENCER_COST_TOTAL - INFLUENCER_ENVELOPE),
    "quarter_budget": money(sum(QUARTER_TOTALS) - TOTAL_BUDGET),
    "roas_count": ROAS_PASS_COUNT + ROAS_FAIL_COUNT - len(CHANNELS),
    "kpi_count": KPI_REACHABLE_COUNT + KPI_GAP_COUNT - len(KPI),
    "quarter_channel_diff_rows": sum(1 for ch in CHANNELS if ch["quarter_diff"] != 0),
    "constraint_violation_count": sum(1 for ch in CHANNELS if not (ch["floor"] <= ch["final"] <= ch["effective_cap"])),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()), CLOSURE_DIFFS

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, RATIO6 = '0.00', '0.000000%', '#,##0', '0.000000'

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
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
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
    return max_error

# ---------- attachments：只放输入、规则与验收口径，不放结果数字 ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"任务书",f"{ENTITY} · {YEAR}年度常规传播预算分配任务书",["项目","内容"],[
 ["任务主体",f"{COMPANY}（品牌：{ENTITY}）"],["规划周期",f"{YEAR}年度四个季度常规传播节奏"],["预算冻结日",FREEZE.isoformat()],["任务范围","年度常规传播预算多渠道分配、约束校验、达人专户单列、超限再分配、KPI可达性测算"],
 ["年度总预算输入","12000000.00元；最终分配合计必须等于该输入"],["达人专户输入","1250000.00元；单列核算，不与非达人渠道混用"],["输出","年度常规传播预算分配报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112])
sheet_table(wb,"约束规则",f"{ENTITY} · 保底/上限/ROAS门槛约束",["规则","执行口径","优先级"],[
 ["总预算守恒","所有渠道最终年度预算合计必须等于年度总预算，勾稽差为0.00","1"],
 ["保底约束","渠道最终预算不得低于保底预算；初始加权低于保底时先抬升","2"],
 ["上限约束","渠道最终预算不得高于渠道上限；达人渠道同时受达人专户上限约束","3"],
 ["ROAS门槛","预测ROAS≥门槛为达标；低于门槛的渠道压至保底且不参与再分配；等于门槛视为达标","4"],
 ["达人单列","达人合作预算以专户上限封存；超限部分释放后不得回流达人专户","5"],
 ["再分配","超限与压缩释放的预算按优先级分进行两轮 capped proportional redistribution，最后处理分位残差","6"]],[20,92,12])
sheet_table(wb,"再分配算法",f"{ENTITY} · 超限再分配算法输入契约",["步骤","算法动作","闭合要求"],[
 ["1","先计算战略权重×年度总预算的初始加权预算","初始合计=年度总预算"],
 ["2","执行保底抬升、ROAS门槛压缩、渠道上限截断、达人专户封存","基础分配不得低于保底或高于有效上限"],
 ["3","第一轮按可参与渠道优先级分占比分配再分配池，单渠道不超过剩余上限","触顶溢出进入第二轮"],
 ["4","第二轮在未触顶且ROAS达标渠道中重复同一规则","两轮后只允许分位级残差"],
 ["5","将分位残差调整给优先级最高且仍有合规空间的承接渠道","最终合计勾稽差=0.00"]],[12,88,42])
wb.save(os.path.join(ATT,"附件01_年度预算约束与分配规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"渠道主数据",f"{ENTITY} · 渠道输入与效率基线",["渠道ID","渠道名称","战略权重","保底预算","渠道上限","预测ROAS","ROAS门槛","优先级分","新客/万元","有效触达/万元","达人标记"],
 [[ch["id"],ch["name"],float(ch["weight"]),float(ch["floor"]),float(ch["cap"]),float(ch["roas"]),float(ch["threshold"]),ch["priority"],float(ch["newcoef"]),float(ch["reachcoef"]),ch["influencer"] and 1 or 0] for ch in CHANNELS],
 [12,24,12,16,16,12,12,12,12,16,10],{3:PCT6,4:NUM2,5:NUM2,6:'0.00',7:'0.00',8:INT,9:'0.0',10:INT,11:INT},
 ["本表为输入基线，不包含初始分配、基础分配、再分配或最终分配结果。"])
sheet_table(wb,"季度节奏系数",f"{ENTITY} · 年度常规季度节奏系数",["渠道ID","渠道名称","Q1占比","Q2占比","Q3占比","Q4占比","节奏说明"],
 [[ch["id"],ch["name"],float(ch["qshares"][0]),float(ch["qshares"][1]),float(ch["qshares"][2]),float(ch["qshares"][3]),"全年常规节奏；Q4承接分位尾差"] for ch in CHANNELS],
 [12,24,12,12,12,12,58],{3:PCT6,4:PCT6,5:PCT6,6:PCT6},
 ["季度系数是输入，不是结果；每个渠道四个季度占比合计为100%。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 渠道字段口径",["字段","说明"],[
 ["战略权重","年度常规传播资源倾向，用于计算初始加权预算"],["保底预算","渠道全年最低经营预算"],["渠道上限","渠道年度合规上限"],["预测ROAS","按近两年同渠道常规投放剔除异常大促后的年度化基线"],["ROAS门槛","年度常规投放最低效率要求"],["优先级分","再分配时使用的综合优先级，不是结果权重"],["新客/万元","每万元预算对应新客数基线"],["有效触达/万元","每万元预算对应有效触达人次基线"]],[24,104])
wb.save(os.path.join(ATT,"附件02_渠道输入与效率基线.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"专户规则",f"{ENTITY} · 达人合作专户规则",["项目","内容"],[
 ["专户上限",f"{INFLUENCER_ENVELOPE:.2f}元"],["核算原则","达人酬劳、内容授权、平台服务费和效果激励池均在专户内列支"],["隔离原则","专户超限释放额只进入非达人合规渠道；专户达到上限后不接受回流"],["验收要求","专户成本合计=达人最终预算=专户上限，勾稽差0.00"],["人数口径","头部、腰部、KOC数量为本题输入配置，不代表外部市场报价"]],[24,104])
sheet_table(wb,"达人组合输入",f"{ENTITY} · 达人合作组合单价输入",["类型","数量","单人单价","合作内容"],
 [[x["name"],x["count"],float(x["fee"]),x["note"]] for x in INFL_ROWS],[22,12,16,72],{2:INT,3:NUM2},
 ["本表只给数量与单价输入，不预先列示组合金额、专户使用率或超限结论。"])
sheet_table(wb,"费用口径",f"{ENTITY} · 达人专户费用口径",["费用项","计费口径"],[
 ["达人酬劳","各类达人数量×单人单价"],["内容授权与二创","达人酬劳小计×8%"],["平台服务费","达人酬劳小计×5%"],["效果激励池","专户上限扣除已承诺成本后的剩余额度"],["专户合计","已承诺成本+效果激励池"]],[24,96])
wb.save(os.path.join(ATT,"附件03_达人合作专户台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"KPI目标",f"{ENTITY} · {YEAR}年度传播KPI目标",["指标","目标值","单位","口径"],[
 ["增量GMV",float(GMV_TARGET),"元","最终年度预算×分渠道预测ROAS后汇总"],["新客数",float(NEW_CUSTOMER_TARGET),"人","最终年度预算/10000×分渠道新客系数后汇总"],["有效触达",float(REACH_TARGET),"人次","最终年度预算/10000×分渠道触达系数后汇总"]],[24,18,12,86],{2:NUM2})
sheet_table(wb,"测算口径",f"{ENTITY} · KPI可达性测算口径",["项目","口径"],[
 ["可达判定","实算值≥目标值为可达，否则为缺口"],["差额","实算值-目标值；负数表示不足"],["达成率","实算值/目标值，百分比保留6位小数"],["blended ROAS","增量GMV合计/年度总预算，保留6位小数"],["边界","测算只评估可达性，不为达成KPI突破保底、上限、ROAS门槛或达人专户"]],[24,110])
sheet_table(wb,"年度节奏说明",f"{ENTITY} · 年度常规节奏与短促增量区隔",["项目","说明"],[
 ["本题范围","年度四个季度常规传播预算分配，季度节奏来自全年经营日历"],["不纳入","618大促增量预算、短周期冲刺、日级投放排期和大促ROAS门槛上浮"],["区隔原因","年度常规预算强调全年稳定性、渠道约束和KPI可达；大促增量预算强调短周期冲刺与增量回收"]],[24,110])
wb.save(os.path.join(ATT,"附件04_年度KPI目标与测算口径.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"边界判例",f"{ENTITY} · 边界判例设计矩阵",["判例","输入构造","必须验证的行为"],[
 ["ROAS门槛压线","至少一个渠道预测ROAS等于门槛","按≥门槛判定为达标，不得压至保底"],
 ["上限触顶再分配","至少一个渠道初始加权预算高于渠道上限","截断后释放额进入再分配池"],
 ["达人预算单列超限","达人渠道初始加权预算高于专户上限","专户封存，超限额不得回流达人"],
 ["ROAS低于门槛","至少一个渠道预测ROAS低于门槛","压至保底且不参与再分配"],
 ["保底抬升","至少一个渠道初始加权预算低于保底","先抬升至保底，再参与约束桥接"]],[24,62,76])
sheet_table(wb,"验收矩阵",f"{ENTITY} · 勾稽验收矩阵",["验收项","闭合口径","容差"],[
 ["预算守恒","Σ最终年度预算-年度总预算","0.00"],["约束桥接","初始合计+保底抬升-ROAS释放-达人释放-上限释放-基础分配合计","0.00"],["再分配","一轮分配+二轮分配+残差调整-再分配池","0.00"],["达人专户","达人最终预算-专户上限；专户成本合计-专户上限","0.00"],["季度节奏","四个季度合计-年度总预算；分渠道季度合计-年度分配","0.00"],["计数","ROAS达标+未达标=渠道数；KPI可达+缺口=KPI指标数","0"],["精度","金额2位小数，百分比6位小数","格式验收"]],[24,88,16])
sheet_table(wb,"场景区隔",f"{ENTITY} · 年度常规预算场景边界",["边界","本题处理"],[
 ["年度常规节奏","覆盖全年四个季度，保留常规渠道经营和大促外的基础节奏"],["非618增量冲刺","不计算618专项增量预算，不做短周期冲刺排期，不适用大促门槛上浮"],["达人合作","只按年度专户进行单列核算，不做大促集中投放"],["结果使用","供年度预算审批、季度执行分解和KPI风险预警使用"]],[24,108])
wb.save(os.path.join(ATT,"附件05_边界判例与验收矩阵.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="分配结论总览"
ws.cell(1,1,f"{ENTITY} · {YEAR}年度常规传播预算分配报告").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [
 (3,"规划年度",YEAR,INT),(4,"预算冻结日",FREEZE,"yyyy-mm-dd"),
 (5,"年度总预算",("='输入快照'!$B$17",float(TOTAL_BUDGET)),NUM2),
 (6,"达人专户上限",("='输入快照'!$B$18",float(INFLUENCER_ENVELOPE)),NUM2),
 (7,"渠道数",("=COUNTA('输入快照'!A4:A11)",len(CHANNELS)),INT)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
put(ws,8,1,"算法",bold=True); put(ws,8,2,"两轮capped proportional redistribution+分位残差闭环")
for j,h in enumerate(["模块","结果","依据"],1): put(ws,11,j,h,bold=True,fill=HDR)
overview=[
 ("年度预算合计",("=SUM('超限再分配演算'!P9:P16)",float(FINAL_TOTAL)),NUM2,"最终渠道预算汇总"),
 ("预算勾稽差",("=ROUND(B12-'输入快照'!$B$17,2)",0.0),NUM2,"必须为0.00"),
 ("ROAS达标渠道",('=COUNTIF(\'渠道约束校验\'!J4:J11,"是")',ROAS_PASS_COUNT),INT,"含压线通过"),
 ("ROAS未达门槛",('=COUNTIF(\'渠道约束校验\'!J4:J11,"否")',ROAS_FAIL_COUNT),INT,"压至保底"),
 ("ROAS压线通过",("=SUM('渠道约束校验'!K4:K11)",ROAS_EQUAL_COUNT),INT,"等于门槛视为达标"),
 ("保底抬升渠道",("=SUM('渠道约束校验'!L4:L11)",FLOOR_UPLIFT_COUNT),INT,"初始低于保底"),
 ("上限触顶释放渠道",("=SUM('渠道约束校验'!O4:O11)",CAP_HIT_COUNT),INT,"初始超过渠道上限"),
 ("达人专户超限渠道",("=SUM('渠道约束校验'!N4:N11)",INFLUENCER_OVERRUN_COUNT),INT,"单列封存"),
 ("初始再分配池",("='超限再分配演算'!B2",float(SURPLUS0)),NUM2,"超限与压缩释放净额"),
 ("一轮再分配",("=SUM('超限再分配演算'!H9:H16)",float(assigned1)),NUM2,"按优先级分 capped proportional"),
 ("二轮再分配",("=SUM('超限再分配演算'!M9:M16)",float(assigned2)),NUM2,"未触顶渠道继续承接"),
 ("分位残差调整",("=SUM('超限再分配演算'!O9:O16)",float(sum(ch['residual_adjust'] for ch in CHANNELS))),NUM2,"保证预算勾稽差为0"),
 ("最终有效上限触顶",("=SUM('超限再分配演算'!S9:S16)",FINAL_CAP_COUNT),INT,"含达人专户上限"),
 ("达人最终预算",("='达人专户核算'!B8",float(INFL["final"])),NUM2,"专户单列"),
 ("达人成本合计",("='达人专户核算'!E22",float(INFLUENCER_COST_TOTAL)),NUM2,"酬劳+授权+服务费+激励池"),
 ("增量GMV测算",("='KPI可达性测算'!B17",float(GMV_TOTAL)),NUM2,"预算×预测ROAS"),
 ("新客测算",("='KPI可达性测算'!B18",float(NEW_TOTAL)),NUM2,"预算/万元×新客系数"),
 ("有效触达测算",("='KPI可达性测算'!B19",float(REACH_TOTAL)),INT,"预算/万元×触达系数"),
 ("KPI可达项",("='KPI可达性测算'!B22",KPI_REACHABLE_COUNT),INT,"实算值≥目标"),
 ("KPI缺口项",("='KPI可达性测算'!B23",KPI_GAP_COUNT),INT,"实算值<目标"),
 ("Q1预算",("='季度节奏分配'!E12",float(QUARTER_TOTALS[0])),NUM2,"年度常规节奏"),
 ("Q2预算",("='季度节奏分配'!G12",float(QUARTER_TOTALS[1])),NUM2,"年度常规节奏"),
 ("Q3预算",("='季度节奏分配'!I12",float(QUARTER_TOTALS[2])),NUM2,"年度常规节奏"),
 ("Q4预算",("='季度节奏分配'!K12",float(QUARTER_TOTALS[3])),NUM2,"Q4承接分位尾差"),
]
for i,(label,formula,fmt,note) in enumerate(overview,12):
    put(ws,i,1,label); put(ws,i,2,formula,fmt=fmt); put(ws,i,3,note)
put(ws,39,1,"最终分配明细",bold=True); ws.merge_cells("A39:E39")
for j,h in enumerate(["渠道ID","渠道名称","最终年度预算","最终占比","算法状态"],1): put(ws,40,j,h,bold=True,fill=HDR)
for idx,ch in enumerate(CHANNELS):
    r=41+idx; rr=9+idx; ir=4+idx
    vals=[(f"='超限再分配演算'!A{rr}",ch["id"]),(f"='输入快照'!B{ir}",ch["name"]),(f"='超限再分配演算'!P{rr}",float(ch["final"])),(f"='超限再分配演算'!Q{rr}",float(ch["final_share"])),(f"='超限再分配演算'!U{rr}",ch["algorithm_status"])]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=NUM2 if j==3 else PCT6 if j==4 else None)
put(ws,49,1,"合计",bold=True); put(ws,49,3,("=SUM(C41:C48)",float(FINAL_TOTAL)),fmt=NUM2,bold=True); put(ws,49,4,("=SUM(D41:D48)",float(FINAL_TOTAL/TOTAL_BUDGET)),fmt=PCT6,bold=True)
autowidth(ws,[28,24,68,18,30]); wrap_all(ws,1)

# 渠道约束校验
ws=wb.create_sheet("渠道约束校验")
headers=["渠道ID","渠道名称","战略权重","初始加权预算","保底预算","渠道上限","有效上限","预测ROAS","ROAS门槛","ROAS达标","ROAS压线","保底抬升标记","ROAS压缩标记","达人超限标记","上限触顶标记","基础分配","基础-初始差异","保底抬升金额","ROAS释放金额","达人释放金额","上限释放金额","约束状态"]
ws.cell(1,1,f"{ENTITY} · 渠道保底/上限/ROAS门槛约束校验").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,ch in enumerate(CHANNELS):
    r=4+idx; ir=4+idx
    vals=[(f"='输入快照'!A{ir}",ch["id"]),(f"='输入快照'!B{ir}",ch["name"]),(f"='输入快照'!C{ir}",float(ch["weight"])),
      (f"=ROUND('输入快照'!C{ir}*'输入快照'!$B$17,2)",float(ch["initial"])),(f"='输入快照'!D{ir}",float(ch["floor"])),(f"='输入快照'!E{ir}",float(ch["cap"])),
      (f"=IF('输入快照'!K{ir}=1,MIN(F{r},'输入快照'!$B$18),F{r})",float(ch["effective_cap"])),(f"='输入快照'!F{ir}",float(ch["roas"])),(f"='输入快照'!G{ir}",float(ch["threshold"])),
      (f'=IF(H{r}>=I{r},"是","否")',"是" if ch["roas_pass"] else "否"),(f'=IF(H{r}=I{r},1,0)',1 if ch["roas_equal"] else 0),
      (f'=IF(D{r}<E{r},1,0)',1 if ch["floor_flag"] else 0),(f'=IF(J{r}="否",1,0)',0 if ch["roas_pass"] else 1),
      (f'=IF(AND(\'输入快照\'!K{ir}=1,MAX(D{r},E{r})>\'输入快照\'!$B$18),1,0)',1 if ch["influencer_release"]>0 else 0),
      (f'=IF(MAX(D{r},E{r})>F{r},1,0)',1 if ch["cap_release"]>0 else 0),
      (f'=IF(M{r}=1,E{r},MIN(MAX(D{r},E{r}),G{r}))',float(ch["base"])),(f'=ROUND(P{r}-D{r},2)',float(ch["base_delta"])),
      (f'=IF(L{r}=1,ROUND(E{r}-D{r},2),0)',float(ch["floor_uplift"])),(f'=IF(M{r}=1,ROUND(MAX(D{r}-E{r},0),2),0)',float(ch["roas_release"])),
      (f'=IF(N{r}=1,ROUND(MAX(D{r},E{r})-\'输入快照\'!$B$18,2),0)',float(ch["influencer_release"])),(f'=IF(O{r}=1,ROUND(MAX(D{r},E{r})-F{r},2),0)',float(ch["cap_release"])),
      (f'=IF(M{r}=1,"ROAS未达门槛压至保底",IF(N{r}=1,"达人专户超限单列封存",IF(O{r}=1,"渠道上限触顶",IF(L{r}=1,"初始低于保底抬升",IF(K{r}=1,"ROAS压线通过","常规约束内")))))',ch["constraint_status"])]
    fmts={3:PCT6,4:NUM2,5:NUM2,6:NUM2,7:NUM2,8:'0.00',9:'0.00',11:INT,12:INT,13:INT,14:INT,15:INT,16:NUM2,17:NUM2,18:NUM2,19:NUM2,20:NUM2,21:NUM2}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,12,1,"合计",bold=True)
for col,val in [(4,float(INITIAL_TOTAL)),(11,ROAS_EQUAL_COUNT),(12,FLOOR_UPLIFT_COUNT),(13,ROAS_RELEASE_COUNT),(14,INFLUENCER_OVERRUN_COUNT),(15,CAP_HIT_COUNT),(16,float(BASE_TOTAL)),(17,float(sum(ch['base_delta'] for ch in CHANNELS))),(18,float(FLOOR_UPLIFT_TOTAL)),(19,float(ROAS_RELEASE_TOTAL)),(20,float(INFLUENCER_RELEASE_TOTAL)),(21,float(CAP_RELEASE_TOTAL))]:
    L=get_column_letter(col); put(ws,12,col,(f"=SUM({L}4:{L}11)",val),fmt=NUM2 if col in (4,16,17,18,19,20,21) else INT,bold=True)
put(ws,15,1,"约束桥接校验",bold=True); ws.merge_cells("A15:F15")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,16,j,h,bold=True,fill=HDR)
bridge_checks=[
 ("初始预算闭合","=D12","='输入快照'!$B$17",float(INITIAL_TOTAL),float(TOTAL_BUDGET),"战略权重合计100%"),
 ("约束桥接","=D12+R12-S12-T12-U12","=P12",float(BRIDGE_BASE),float(BASE_TOTAL),"初始+抬升-释放=基础分配"),
 ("再分配池","='输入快照'!$B$17-P12","=D12-P12",float(SURPLUS0),float(SURPLUS0),"总预算-基础分配"),
 ("ROAS计数闭合",'=COUNTIF(J4:J11,"是")+COUNTIF(J4:J11,"否")',"=COUNTA(A4:A11)",len(CHANNELS),len(CHANNELS),"达标+未达标=渠道数"),
]
for row,(name,lf,rf,lv,rv,note) in enumerate(bridge_checks,17):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0.0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,24,12,16,16,16,16,12,12,12,12,14,14,14,14,16,16,16,16,16,16,30]); wrap_all(ws,1); ws.freeze_panes="A4"

# 超限再分配演算
ws=wb.create_sheet("超限再分配演算")
ws.cell(1,1,f"{ENTITY} · 超限再分配两轮演算").font=TF; ws.merge_cells("A1:U1")
for row,label,formula,val in [
 (2,"初始再分配池","='输入快照'!$B$17-SUM('渠道约束校验'!P4:P11)",float(SURPLUS0)),
 (3,"一轮参与优先级合计","=SUMIF(E9:E16,1,F9:F16)",SCORE1),
 (4,"二轮剩余池","=B2-SUM(H9:H16)",float(REMAIN1)),
 (5,"二轮参与优先级合计","=SUMIF(K9:K16,1,F9:F16)",SCORE2),
 (6,"分位残差","='输入快照'!$B$17-SUM(N9:N16)",float(RESIDUAL))]:
    put(ws,row,1,label,bold=True); put(ws,row,2,(formula,val),fmt=NUM2 if row in (2,4,6) else INT)
headers2=["渠道ID","基础分配","有效上限","基础后余量","一轮参与","优先级分","一轮理论分配","一轮实际分配","一轮后累计","一轮后余量","二轮参与","二轮理论分配","二轮实际分配","调整前最终","残差调整","最终年度预算","最终占比","上限余量","触顶标记","高出保底","算法状态"]
for j,h in enumerate(headers2,1): put(ws,8,j,h,bold=True,fill=HDR)
for idx,ch in enumerate(CHANNELS):
    r=9+idx; cr=4+idx; ir=4+idx
    vals=[(f"='渠道约束校验'!A{cr}",ch["id"]),(f"='渠道约束校验'!P{cr}",float(ch["base"])),(f"='渠道约束校验'!G{cr}",float(ch["effective_cap"])),
      (f"=MAX(C{r}-B{r},0)",float(ch["headroom0"])),(f'=IF(AND(\'渠道约束校验\'!J{cr}="是",D{r}>0),1,0)',1 if ch["eligible1"] else 0),(f"='输入快照'!H{ir}",ch["priority"]),
      (f"=IF(E{r}=1,ROUND($B$2*F{r}/$B$3,2),0)",float(ch["round1_raw"])),(f"=MIN(G{r},D{r})",float(ch["round1"])),(f"=ROUND(B{r}+H{r},2)",float(ch["after1"])),
      (f"=MAX(C{r}-I{r},0)",float(ch["headroom1"])),(f"=IF(AND(E{r}=1,J{r}>0),1,0)",1 if ch["eligible2"] else 0),
      (f"=IF(K{r}=1,ROUND($B$4*F{r}/$B$5,2),0)",float(ch["round2_raw"])),(f"=MIN(L{r},J{r})",float(ch["round2"])),(f"=ROUND(I{r}+M{r},2)",float(ch["pre_final"])),
      (f'=IF(A{r}="{RESIDUAL_RECIPIENT}",$B$6,0)',float(ch["residual_adjust"])),(f"=ROUND(N{r}+O{r},2)",float(ch["final"])),
      (f"=P{r}/'输入快照'!$B$17",float(ch["final_share"])),(f"=ROUND(C{r}-P{r},2)",float(ch["final_cap_headroom"])),(f"=IF(ABS(R{r})<0.005,1,0)",1 if ch["at_effective_cap"] else 0),
      (f"=ROUND(P{r}-'输入快照'!D{ir},2)",float(ch["final_above_floor"])),
      (f'=IF(\'渠道约束校验\'!M{cr}=1,"ROAS未达标，保底冻结",IF(\'输入快照\'!K{ir}=1,"专户上限封存，不接受回流",IF(S{r}=1,IF(OR(H{r}>0,M{r}>0,O{r}<>0),"再分配后触顶","基础约束触顶封存"),IF(OR(H{r}>0,M{r}>0,O{r}<>0),"承接超限再分配","维持基础分配"))))',ch["algorithm_status"])]
    fmts={2:NUM2,3:NUM2,4:NUM2,5:INT,6:INT,7:NUM2,8:NUM2,9:NUM2,10:NUM2,11:INT,12:NUM2,13:NUM2,14:NUM2,15:NUM2,16:NUM2,17:PCT6,18:NUM2,19:INT,20:NUM2}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,17,1,"合计",bold=True)
for col,val in [(7,float(sum(ch['round1_raw'] for ch in CHANNELS))),(8,float(assigned1)),(12,float(sum(ch['round2_raw'] for ch in CHANNELS))),(13,float(assigned2)),(15,float(sum(ch['residual_adjust'] for ch in CHANNELS))),(16,float(FINAL_TOTAL)),(17,float(FINAL_TOTAL/TOTAL_BUDGET)),(19,FINAL_CAP_COUNT)]:
    L=get_column_letter(col); put(ws,17,col,(f"=SUM({L}9:{L}16)",val),fmt=PCT6 if col==17 else INT if col==19 else NUM2,bold=True)
put(ws,20,1,"算法闭合校验",bold=True); ws.merge_cells("A20:F20")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,21,j,h,bold=True,fill=HDR)
alg_checks=[
 ("最终预算闭合","=P17","='输入快照'!$B$17",float(FINAL_TOTAL),float(TOTAL_BUDGET),"最终合计=年度总预算"),
 ("一轮池闭合","=SUM(H9:H16)+B4","=B2",float(assigned1+REMAIN1),float(SURPLUS0),"一轮实分+二轮剩余=初始池"),
 ("残差闭合","=SUM(H9:H16)+SUM(M9:M16)+SUM(O9:O16)","=B2",float(assigned1+assigned2+sum(ch['residual_adjust'] for ch in CHANNELS)),float(SURPLUS0),"两轮+残差=再分配池"),
 ("上限不越界","=IF(MIN(R9:R16)>=0,0,1)","=0",0,0,"上限余量不得为负"),
 ("保底不越界","=IF(MIN(T9:T16)>=0,0,1)","=0",0,0,"最终预算不得低于保底"),
 ("占比闭合","=Q17","=1",1.0,1.0,"最终占比合计100%"),
]
for row,(name,lf,rf,lv,rv,note) in enumerate(alg_checks,22):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0.0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,16,16,16,12,12,16,16,16,16,12,16,16,16,14,16,14,16,12,16,30]); wrap_all(ws,1); ws.freeze_panes="A9"

# 达人专户核算
ws=wb.create_sheet("达人专户核算")
ws.cell(1,1,f"{ENTITY} · 达人合作预算单列核算").font=TF; ws.merge_cells("A1:F1")
infl_idx=next(i for i,ch in enumerate(CHANNELS) if ch["influencer"]); infl_cr=4+infl_idx; infl_rr=9+infl_idx
key_rows=[
 ("初始加权达人预算",f"='渠道约束校验'!D{infl_cr}",float(INFL["initial"]),NUM2,"战略权重×年度总预算"),
 ("达人专户上限","='输入快照'!$B$18",float(INFLUENCER_ENVELOPE),NUM2,"专户硬上限"),
 ("专户超限释放",f"=ROUND(MAX(B3-B4,0),2)",float(INFL["influencer_release"]),NUM2,"只释放，不回流"),
 ("基础封存后预算",f"='渠道约束校验'!P{infl_cr}",float(INFL["base"]),NUM2,"约束校验后基础分配"),
 ("再分配回流",f"='超限再分配演算'!P{infl_rr}-B6",float(INFLUENCER_BACKFLOW),NUM2,"必须为0.00"),
 ("最终达人预算",f"='超限再分配演算'!P{infl_rr}",float(INFL["final"]),NUM2,"专户最终控制额"),
 ("单列核算差异","=ROUND(B8-B4,2)",0.0,NUM2,"最终预算-专户上限"),
]
for r,(label,formula,val,fmt,note) in enumerate(key_rows,3):
    put(ws,r,1,label,bold=True); put(ws,r,2,(formula,val),fmt=fmt); put(ws,r,3,note)
put(ws,12,1,"专户成本拆分",bold=True); ws.merge_cells("A12:F12")
for j,h in enumerate(["费用项","数量/基数","单价/费率","计算口径","金额","占专户比例"],1): put(ws,13,j,h,bold=True,fill=HDR)
for r,x in enumerate(INFL_ROWS,14):
    vals=[x["name"],x["count"],float(x["fee"]),"数量×单人单价",(f"=B{r}*C{r}",float(x["amount"])),(f"=E{r}/'输入快照'!$B$18",float(x["amount"]/INFLUENCER_ENVELOPE))]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=INT if j==2 else NUM2 if j in (3,5) else PCT6 if j==6 else None)
r=17
put(ws,r,1,"达人酬劳小计",bold=True); put(ws,r,4,"三类达人酬劳合计"); put(ws,r,5,("=SUM(E14:E16)",float(CREATOR_SUBTOTAL)),fmt=NUM2,bold=True); put(ws,r,6,(f"=E{r}/'输入快照'!$B$18",float(CREATOR_SUBTOTAL/INFLUENCER_ENVELOPE)),fmt=PCT6)
r+=1
put(ws,r,1,"内容授权与二创"); put(ws,r,2,("='输入快照'!$B$22",float(USAGE_RATE)),fmt=PCT6); put(ws,r,4,"达人酬劳小计×授权费率"); put(ws,r,5,(f"=ROUND(E17*B{r},2)",float(USAGE_COST)),fmt=NUM2); put(ws,r,6,(f"=E{r}/'输入快照'!$B$18",float(USAGE_COST/INFLUENCER_ENVELOPE)),fmt=PCT6)
r+=1
put(ws,r,1,"平台服务费"); put(ws,r,2,("='输入快照'!$B$23",float(SERVICE_RATE)),fmt=PCT6); put(ws,r,4,"达人酬劳小计×服务费率"); put(ws,r,5,(f"=ROUND(E17*B{r},2)",float(SERVICE_COST)),fmt=NUM2); put(ws,r,6,(f"=E{r}/'输入快照'!$B$18",float(SERVICE_COST/INFLUENCER_ENVELOPE)),fmt=PCT6)
r+=1
put(ws,r,1,"已承诺成本小计",bold=True); put(ws,r,4,"酬劳+授权+服务费"); put(ws,r,5,("=SUM(E17:E19)",float(COMMITTED_COST)),fmt=NUM2,bold=True); put(ws,r,6,(f"=E{r}/'输入快照'!$B$18",float(COMMITTED_COST/INFLUENCER_ENVELOPE)),fmt=PCT6)
r+=1
put(ws,r,1,"效果激励池"); put(ws,r,4,"专户上限-已承诺成本"); put(ws,r,5,("=ROUND('输入快照'!$B$18-E20,2)",float(INCENTIVE_POOL)),fmt=NUM2); put(ws,r,6,(f"=E{r}/'输入快照'!$B$18",float(INCENTIVE_POOL/INFLUENCER_ENVELOPE)),fmt=PCT6)
r+=1
put(ws,r,1,"专户成本合计",bold=True); put(ws,r,4,"已承诺成本+效果激励池"); put(ws,r,5,("=ROUND(E20+E21,2)",float(INFLUENCER_COST_TOTAL)),fmt=NUM2,bold=True); put(ws,r,6,(f"=E{r}/'输入快照'!$B$18",float(INFLUENCER_COST_TOTAL/INFLUENCER_ENVELOPE)),fmt=PCT6,bold=True)
put(ws,25,1,"专户闭合校验",bold=True); ws.merge_cells("A25:F25")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,26,j,h,bold=True,fill=HDR)
infl_checks=[
 ("专户成本闭合","=E22","='输入快照'!$B$18",float(INFLUENCER_COST_TOTAL),float(INFLUENCER_ENVELOPE),"成本合计=专户上限"),
 ("预算专户闭合","=B8","=E22",float(INFL["final"]),float(INFLUENCER_COST_TOTAL),"最终达人预算=专户成本"),
 ("超限不回流","=B7","=0",0.0,0.0,"专户达到上限后无再分配回流"),
 ("达人数量合计","=SUM(B14:B16)","=SUM('输入快照'!B28:B30)",INFLUENCER_COUNT,INFLUENCER_COUNT,"头部+腰部+KOC"),
]
for row,(name,lf,rf,lv,rv,note) in enumerate(infl_checks,27):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0.0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[28,18,18,38,18,18]); wrap_all(ws,1)

# KPI可达性测算
ws=wb.create_sheet("KPI可达性测算")
ws.cell(1,1,f"{ENTITY} · 年度传播KPI可达性测算").font=TF; ws.merge_cells("A1:J1")
kh=["渠道ID","渠道名称","最终年度预算","预测ROAS","增量GMV","新客/万元","新客数","有效触达/万元","有效触达","GMV占比"]
for j,h in enumerate(kh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,ch in enumerate(CHANNELS):
    r=4+idx; rr=9+idx; ir=4+idx
    vals=[(f"='输入快照'!A{ir}",ch["id"]),(f"='输入快照'!B{ir}",ch["name"]),(f"='超限再分配演算'!P{rr}",float(ch["final"])),
          (f"='输入快照'!F{ir}",float(ch["roas"])),(f"=ROUND(C{r}*D{r},2)",float(ch["gmv"])),(f"='输入快照'!I{ir}",float(ch["newcoef"])),
          (f"=ROUND(C{r}/10000*F{r},2)",float(ch["new_customers"])),(f"='输入快照'!J{ir}",float(ch["reachcoef"])),(f"=ROUND(C{r}/10000*H{r},0)",float(ch["reach"])),
          (f"=E{r}/$E$12",float(ch["gmv"]/GMV_TOTAL))]
    fmts={3:NUM2,4:'0.00',5:NUM2,6:'0.0',7:NUM2,8:INT,9:INT,10:PCT6}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,12,1,"合计",bold=True)
for col,val in [(3,float(FINAL_TOTAL)),(5,float(GMV_TOTAL)),(7,float(NEW_TOTAL)),(9,float(REACH_TOTAL)),(10,1.0)]:
    L=get_column_letter(col); put(ws,12,col,(f"=SUM({L}4:{L}11)",val),fmt=PCT6 if col==10 else INT if col==9 else NUM2,bold=True)
put(ws,15,1,"KPI目标可达性",bold=True); ws.merge_cells("A15:G15")
for j,h in enumerate(["指标","实算值","目标值","差额（实算-目标）","达成率","判定","单位/口径"],1): put(ws,16,j,h,bold=True,fill=HDR)
kpi_refs=[("增量GMV","=E12","='输入快照'!$B$19",float(GMV_TOTAL),float(GMV_TARGET),KPI[0]),("新客数","=G12","='输入快照'!$B$20",float(NEW_TOTAL),float(NEW_CUSTOMER_TARGET),KPI[1]),("有效触达","=I12","='输入快照'!$B$21",float(REACH_TOTAL),float(REACH_TARGET),KPI[2])]
for r,(name,af,tf,av,tv,k) in enumerate(kpi_refs,17):
    put(ws,r,1,name); put(ws,r,2,(af,av),fmt=NUM2); put(ws,r,3,(tf,tv),fmt=NUM2)
    put(ws,r,4,(f"=ROUND(B{r}-C{r},2)",float(k["gap"])),fmt=NUM2); put(ws,r,5,(f"=B{r}/C{r}",float(k["attainment"])),fmt=PCT6)
    put(ws,r,6,(f'=IF(B{r}>=C{r},"可达","缺口")',"可达" if k["reachable"] else "缺口")); put(ws,r,7,k["unit"])
put(ws,21,1,"blended ROAS",bold=True); put(ws,21,2,("=E12/'输入快照'!$B$17",float(BLENDED_ROAS)),fmt=RATIO6); put(ws,21,3,"增量GMV/年度总预算")
put(ws,22,1,"KPI可达项",bold=True); put(ws,22,2,('=COUNTIF(F17:F19,"可达")',KPI_REACHABLE_COUNT),fmt=INT)
put(ws,23,1,"KPI缺口项",bold=True); put(ws,23,2,('=COUNTIF(F17:F19,"缺口")',KPI_GAP_COUNT),fmt=INT)
put(ws,24,1,"KPI计数闭合差",bold=True); put(ws,24,2,("=B22+B23-COUNTA(A17:A19)",0),fmt=INT)
autowidth(ws,[12,24,16,12,18,12,14,16,16,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# 季度节奏分配
ws=wb.create_sheet("季度节奏分配")
ws.cell(1,1,f"{ENTITY} · 年度常规季度节奏分配").font=TF; ws.merge_cells("A1:M1")
qh=["渠道ID","渠道名称","年度最终预算","Q1占比","Q1预算","Q2占比","Q2预算","Q3占比","Q3预算","Q4占比","Q4预算","季度-年度差","闭合结果"]
for j,h in enumerate(qh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,ch in enumerate(CHANNELS):
    r=4+idx; rr=9+idx; ir=4+idx
    vals=[(f"='输入快照'!A{ir}",ch["id"]),(f"='输入快照'!B{ir}",ch["name"]),(f"='超限再分配演算'!P{rr}",float(ch["final"])),
          (f"='输入快照'!L{ir}",float(ch["qshares"][0])),(f"=ROUND(C{r}*D{r},2)",float(ch["quarter_budgets"][0])),
          (f"='输入快照'!M{ir}",float(ch["qshares"][1])),(f"=ROUND(C{r}*F{r},2)",float(ch["quarter_budgets"][1])),
          (f"='输入快照'!N{ir}",float(ch["qshares"][2])),(f"=ROUND(C{r}*H{r},2)",float(ch["quarter_budgets"][2])),
          (f"='输入快照'!O{ir}",float(ch["qshares"][3])),(f"=ROUND(C{r}-E{r}-G{r}-I{r},2)",float(ch["quarter_budgets"][3])),
          (f"=ROUND(E{r}+G{r}+I{r}+K{r}-C{r},2)",0.0),(f'=IF(ABS(L{r})<0.005,"闭合","差异")',"闭合")]
    fmts={3:NUM2,4:PCT6,5:NUM2,6:PCT6,7:NUM2,8:PCT6,9:NUM2,10:PCT6,11:NUM2,12:NUM2}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,12,1,"合计",bold=True)
for col,val in [(3,float(FINAL_TOTAL)),(5,float(QUARTER_TOTALS[0])),(7,float(QUARTER_TOTALS[1])),(9,float(QUARTER_TOTALS[2])),(11,float(QUARTER_TOTALS[3])),(12,0.0)]:
    L=get_column_letter(col); put(ws,12,col,(f"=SUM({L}4:{L}11)",val),fmt=NUM2,bold=True)
put(ws,13,1,"季度占全年比例",bold=True)
for col,val in [(5,float(QUARTER_TOTALS[0]/TOTAL_BUDGET)),(7,float(QUARTER_TOTALS[1]/TOTAL_BUDGET)),(9,float(QUARTER_TOTALS[2]/TOTAL_BUDGET)),(11,float(QUARTER_TOTALS[3]/TOTAL_BUDGET))]:
    L=get_column_letter(col); put(ws,13,col,(f"={L}12/'输入快照'!$B$17",val),fmt=PCT6,bold=True)
put(ws,16,1,"节奏闭合校验",bold=True); ws.merge_cells("A16:F16")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,17,j,h,bold=True,fill=HDR)
qchecks=[
 ("季度合计闭合","=E12+G12+I12+K12","='输入快照'!$B$17",float(sum(QUARTER_TOTALS)),float(TOTAL_BUDGET),"四个季度=年度总预算"),
 ("分渠道闭合差","=SUM(L4:L11)","=0",0.0,0.0,"每渠道Q1-Q4合计=年度最终预算"),
 ("覆盖渠道数","=COUNTA(A4:A11)","=COUNTA('输入快照'!A4:A11)",len(CHANNELS),len(CHANNELS),"8个渠道全覆盖"),
]
for row,(name,lf,rf,lv,rv,note) in enumerate(qchecks,18):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0.0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,24,16,12,16,12,16,12,16,12,16,16,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# 勾稽与判例验证
ws=wb.create_sheet("勾稽与判例验证")
ws.cell(1,1,f"{ENTITY} · 预算分配勾稽与边界判例验证").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["验证项","左侧值","右侧值","差异","结果","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
checks=[
 ("年度预算守恒","=SUM('超限再分配演算'!P9:P16)","='输入快照'!$B$17",float(FINAL_TOTAL),float(TOTAL_BUDGET),"最终分配合计=总预算"),
 ("约束桥接","='渠道约束校验'!D12+'渠道约束校验'!R12-'渠道约束校验'!S12-'渠道约束校验'!T12-'渠道约束校验'!U12","='渠道约束校验'!P12",float(BRIDGE_BASE),float(BASE_TOTAL),"初始+抬升-释放=基础"),
 ("再分配闭合","=SUM('超限再分配演算'!H9:H16)+SUM('超限再分配演算'!M9:M16)+SUM('超限再分配演算'!O9:O16)","='超限再分配演算'!B2",float(assigned1+assigned2+sum(ch['residual_adjust'] for ch in CHANNELS)),float(SURPLUS0),"两轮+残差=再分配池"),
 ("达人预算单列","='达人专户核算'!B8","='输入快照'!$B$18",float(INFL["final"]),float(INFLUENCER_ENVELOPE),"达人最终=专户上限"),
 ("达人成本单列","='达人专户核算'!E22","='输入快照'!$B$18",float(INFLUENCER_COST_TOTAL),float(INFLUENCER_ENVELOPE),"成本合计=专户上限"),
 ("季度节奏闭合","='季度节奏分配'!E12+'季度节奏分配'!G12+'季度节奏分配'!I12+'季度节奏分配'!K12","='输入快照'!$B$17",float(sum(QUARTER_TOTALS)),float(TOTAL_BUDGET),"四季度合计=年度预算"),
 ("ROAS计数闭合",'=COUNTIF(\'渠道约束校验\'!J4:J11,"是")+COUNTIF(\'渠道约束校验\'!J4:J11,"否")',"=COUNTA('渠道约束校验'!A4:A11)",len(CHANNELS),len(CHANNELS),"达标+未达标=渠道数"),
 ("KPI计数闭合","='KPI可达性测算'!B22+'KPI可达性测算'!B23","=COUNTA('KPI可达性测算'!A17:A19)",len(KPI),len(KPI),"可达+缺口=指标数"),
 ("ROAS压线判例存在","=IF(SUM('渠道约束校验'!K4:K11)>=1,1,0)","=1",1,1,"等于门槛按达标处理"),
 ("上限触顶判例存在","=IF(SUM('渠道约束校验'!O4:O11)>=1,1,0)","=1",1,1,"上限释放进入再分配"),
 ("达人超限判例存在","=IF(SUM('渠道约束校验'!N4:N11)>=1,1,0)","=1",1,1,"专户超限且不回流"),
 ("新客缺口被识别","=IF('KPI可达性测算'!F18=\"缺口\",1,0)","=1",1,1,"KPI可达性不得全部粉饰"),
]
for r,(name,lf,rf,lv,rv,note) in enumerate(checks,4):
    put(ws,r,1,name); put(ws,r,2,(lf,lv),fmt=NUM2); put(ws,r,3,(rf,rv),fmt=NUM2)
    put(ws,r,4,(f"=ROUND(B{r}-C{r},2)",0.0),fmt=NUM2); put(ws,r,5,(f'=IF(ABS(D{r})<0.005,"通过","失败")',"通过")); put(ws,r,6,note)
autowidth(ws,[28,26,26,14,12,58]); wrap_all(ws,1); ws.freeze_panes="A4"

# 输入快照（位置为公式契约）
ws=wb.create_sheet("输入快照")
ws.cell(1,1,f"{ENTITY} · 输入数据快照（附件01~05只读镜像）").font=TF; ws.merge_cells("A1:R1")
ih=["渠道ID","渠道名称","战略权重","保底预算","渠道上限","预测ROAS","ROAS门槛","优先级分","新客/万元","有效触达/万元","达人标记","Q1占比","Q2占比","Q3占比","Q4占比","季度占比合计","渠道职责","输入说明"]
for j,h in enumerate(ih,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,ch in enumerate(CHANNELS):
    r=4+idx
    vals=[ch["id"],ch["name"],float(ch["weight"]),float(ch["floor"]),float(ch["cap"]),float(ch["roas"]),float(ch["threshold"]),ch["priority"],float(ch["newcoef"]),float(ch["reachcoef"]),1 if ch["influencer"] else 0,float(ch["qshares"][0]),float(ch["qshares"][1]),float(ch["qshares"][2]),float(ch["qshares"][3]),(f"=SUM(L{r}:O{r})",1.0),ch["role"],ch["note"]]
    fmts={3:PCT6,4:NUM2,5:NUM2,6:'0.00',7:'0.00',8:INT,9:'0.0',10:INT,11:INT,12:PCT6,13:PCT6,14:PCT6,15:PCT6,16:PCT6}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,12,1,"合计/校验",bold=True)
put(ws,12,3,("=SUM(C4:C11)",float(sum(ch['weight'] for ch in CHANNELS))),fmt=PCT6,bold=True)
put(ws,12,16,("=COUNTIF(P4:P11,1)",len(CHANNELS)),fmt=INT,bold=True)
put(ws,14,1,"关键常量",bold=True); ws.merge_cells("A14:D14")
constants=[("规划年度",YEAR,INT),("预算冻结日",FREEZE,"yyyy-mm-dd"),("年度总预算",float(TOTAL_BUDGET),NUM2),("达人专户上限",float(INFLUENCER_ENVELOPE),NUM2),("增量GMV目标",float(GMV_TARGET),NUM2),("新客目标",float(NEW_CUSTOMER_TARGET),NUM2),("有效触达目标",float(REACH_TARGET),NUM2),("内容授权费率",float(USAGE_RATE),PCT6),("平台服务费率",float(SERVICE_RATE),PCT6)]
for r,(label,val,fmt) in enumerate(constants,15): put(ws,r,1,label,bold=True); put(ws,r,2,val,fmt=fmt)
put(ws,26,1,"达人组合输入",bold=True); ws.merge_cells("A26:D26")
for j,h in enumerate(["类型","数量","单人单价","合作内容"],1): put(ws,27,j,h,bold=True,fill=HDR)
for r,x in enumerate(INFL_ROWS,28):
    for j,v in enumerate([x["name"],x["count"],float(x["fee"]),x["note"]],1): put(ws,r,j,v,fmt=INT if j==2 else NUM2 if j==3 else None)
put(ws,33,1,"说明",bold=True); put(ws,33,2,"本表为输入快照；所有结果均由前置工作表公式计算，季度Q4承接分位尾差。平台能力选项数量/顺序以领取时为准。")
autowidth(ws,[12,24,12,16,16,12,12,12,12,16,10,12,12,12,12,14,18,64]); wrap_all(ws,1); ws.freeze_panes="A4"

# Save and independent readback validation.
name="年度常规传播预算分配报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
formula_semantics_max_error=validate_formula_semantics(wb)
save_cached(wb,path)
wv=openpyxl.load_workbook(path,data_only=True); wf=openpyxl.load_workbook(path,data_only=False)
actual_formulas=sum(1 for s in wf for row in s for c in row if c.data_type=="f")
assert actual_formulas == formula_count,(actual_formulas,formula_count)
errors=[]
for (s,coord),exp in EXPECT.items():
    got=wv[s][coord].value
    if isinstance(got,datetime): got=float(to_excel(got.date()))
    elif isinstance(got,date): got=float(to_excel(got))
    ok=(got == exp) if isinstance(exp,str) else (got is not None and abs(float(got)-float(exp)) < 1e-8)
    if not ok: errors.append((s,coord,exp,got))
assert not errors,errors[:10]
# Recompute critical decisions from read-back evidence.
realloc=wv["超限再分配演算"]
assert abs(realloc["P17"].value-float(TOTAL_BUDGET)) < 1e-8
assert all(realloc.cell(r,18).value >= -1e-8 for r in range(9,17))
assert all(realloc.cell(r,20).value >= -1e-8 for r in range(9,17))
assert wv["达人专户核算"]["B7"].value == 0
assert wv["KPI可达性测算"]["B24"].value == 0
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
ids_by_status={s:"、".join(ch["id"] for ch in CHANNELS if ch["constraint_status"]==s) for s in sorted(set(ch["constraint_status"] for ch in CHANNELS))}
cap_ids="、".join(ch["id"] for ch in CHANNELS if ch["cap_release"]>0)
infl_ids="、".join(ch["id"] for ch in CHANNELS if ch["influencer_release"]>0)
roas_equal_ids="、".join(ch["id"] for ch in CHANNELS if ch["roas_equal"])
roas_fail_ids="、".join(ch["id"] for ch in CHANNELS if not ch["roas_pass"])
floor_ids="、".join(ch["id"] for ch in CHANNELS if ch["floor_uplift"]>0)
final_cap_ids="、".join(ch["id"] for ch in CHANNELS if ch["at_effective_cap"])
round1_ids="、".join(ch["id"] for ch in CHANNELS if ch["round1"]>0)
round2_ids="、".join(ch["id"] for ch in CHANNELS if ch["round2"]>0)
alloc_text="；".join(f"{ch['id']} {ch['name']}{fm(ch['final'])}元" for ch in CHANNELS)
share_text="、".join(f"{ch['id']}占{pct6(ch['final_share'])}" for ch in CHANNELS)
TODAY=date.today().isoformat()

stats_core={
 "channel_total":len(CHANNELS),"year":YEAR,"total_budget":float(TOTAL_BUDGET),"influencer_envelope":float(INFLUENCER_ENVELOPE),
 "initial_budget_total":float(INITIAL_TOTAL),"base_budget_total":float(BASE_TOTAL),"redistribution_pool":float(SURPLUS0),
 "floor_uplift_total":float(FLOOR_UPLIFT_TOTAL),"roas_release_total":float(ROAS_RELEASE_TOTAL),"influencer_release_total":float(INFLUENCER_RELEASE_TOTAL),"cap_release_total":float(CAP_RELEASE_TOTAL),
 "round1_assigned":float(assigned1),"round1_remaining":float(REMAIN1),"round2_assigned":float(assigned2),"residual_adjustment":float(RESIDUAL),"residual_recipient":RESIDUAL_RECIPIENT,
 "final_budget_total":float(FINAL_TOTAL),"roas_pass_count":ROAS_PASS_COUNT,"roas_fail_count":ROAS_FAIL_COUNT,"roas_equal_count":ROAS_EQUAL_COUNT,
 "floor_uplift_count":FLOOR_UPLIFT_COUNT,"roas_release_count":ROAS_RELEASE_COUNT,"influencer_overrun_count":INFLUENCER_OVERRUN_COUNT,"cap_hit_count":CAP_HIT_COUNT,
 "final_cap_count":FINAL_CAP_COUNT,"final_floor_count":FINAL_FLOOR_COUNT,"round1_recipient_count":ROUND1_COUNT,"round2_recipient_count":ROUND2_COUNT,"residual_adjust_count":RESIDUAL_COUNT,
 "quarter_totals":[float(x) for x in QUARTER_TOTALS],"gmv_total":float(GMV_TOTAL),"new_customer_total":float(NEW_TOTAL),"reach_total":float(REACH_TOTAL),"blended_roas":float(BLENDED_ROAS),
 "kpi_reachable_count":KPI_REACHABLE_COUNT,"kpi_gap_count":KPI_GAP_COUNT,
 "influencer_creator_subtotal":float(CREATOR_SUBTOTAL),"influencer_usage_cost":float(USAGE_COST),"influencer_service_cost":float(SERVICE_COST),
 "influencer_committed_cost":float(COMMITTED_COST),"influencer_incentive_pool":float(INCENTIVE_POOL),"influencer_cost_total":float(INFLUENCER_COST_TOTAL),"influencer_count":INFLUENCER_COUNT,
}

skill_desc="整合营销传播工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖营销传播目标设定、渠道策略制定、预算分配与约束校验、传播内容一致性核验与效果复盘的全链路管理。"
roles="品牌营销经理、整合营销专员、媒介采购经理、增长运营经理、市场部经理"
ability_options="传播渠道预算分配 ||| 保底/上限/ROAS门槛约束校验 ||| 达人合作预算单列核算 ||| 超限再分配算法执行 ||| KPI可达性测算"

prompt=f"""你是{ENTITY}品牌营销经理。{FREEZE.isoformat()}为{YEAR}年度常规传播预算冻结日，需将年度传播预算{fm(TOTAL_BUDGET)}元分配到8个渠道，输出《年度常规传播预算分配报告.xlsx》，供年度预算审批、季度执行分解和KPI风险预警使用。

现提供：附件01年度预算约束与分配规则；附件02渠道输入与效率基线（战略权重、保底、上限、预测ROAS、门槛、优先级分、季度节奏）；附件03达人合作专户台账；附件04年度KPI目标与测算口径；附件05边界判例与验收矩阵。

请完成：①按战略权重计算8个渠道初始加权预算，并校验合计等于年度总预算；②执行保底、上限、ROAS门槛约束：预测ROAS≥门槛为达标，等于门槛必须放行，低于门槛压至保底且不参与再分配，初始低于保底先抬升；③达人合作预算按专户{fm(INFLUENCER_ENVELOPE)}元单列核算，专户超限释放额不得回流达人渠道，专户内拆分达人酬劳、内容授权、平台服务费和效果激励池；④执行超限再分配算法：释放净额按优先级分进行两轮capped proportional redistribution，单渠道不得超过有效上限，最后处理分位残差并保证预算勾稽差为0.00；⑤按季度节奏系数拆分年度预算，Q4承接分位尾差；⑥测算增量GMV、新客数、有效触达的KPI可达性，明确可达项和缺口项。

注意：本题是年度常规传播预算分配，不是618大促增量预算短周期冲刺；不使用大促ROAS门槛上浮，不做日级投放排期。所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；预算分配合计=总预算且勾稽差=0，计数和季度拆分必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《年度常规传播预算分配报告》目标结论
（{ENTITY} · {YEAR}年度常规节奏 · 冻结日{FREEZE.isoformat()}）

一、总体分配结论
年度总预算{fm(TOTAL_BUDGET)}元已全部分配，最终合计{fm(FINAL_TOTAL)}元，预算勾稽差0.00元。最终分配为：{alloc_text}。渠道占比为{share_text}。四个季度预算分别为Q1 {fm(QUARTER_TOTALS[0])}元、Q2 {fm(QUARTER_TOTALS[1])}元、Q3 {fm(QUARTER_TOTALS[2])}元、Q4 {fm(QUARTER_TOTALS[3])}元，合计等于年度总预算。

二、保底/上限/ROAS门槛约束
8个渠道中ROAS达标{ROAS_PASS_COUNT}个、未达标{ROAS_FAIL_COUNT}个。{roas_equal_ids}预测ROAS等于门槛，按“≥门槛”规则压线通过，不得压至保底；{roas_fail_ids}预测ROAS低于门槛，压至保底并退出再分配。{floor_ids}初始加权低于保底，抬升{fm(FLOOR_UPLIFT_TOTAL)}元；{cap_ids}触发渠道上限，释放{fm(CAP_RELEASE_TOTAL)}元。约束桥接为初始{fm(INITIAL_TOTAL)}元+保底抬升{fm(FLOOR_UPLIFT_TOTAL)}元-ROAS释放{fm(ROAS_RELEASE_TOTAL)}元-达人释放{fm(INFLUENCER_RELEASE_TOTAL)}元-上限释放{fm(CAP_RELEASE_TOTAL)}元=基础分配{fm(BASE_TOTAL)}元。

三、达人合作预算单列
达人渠道初始加权预算{fm(INFL['initial'])}元，超过专户上限{fm(INFLUENCER_ENVELOPE)}元，超限释放{fm(INFL['influencer_release'])}元；最终达人预算封存为{fm(INFL['final'])}元，再分配回流0.00元。专户内达人酬劳{fm(CREATOR_SUBTOTAL)}元、内容授权{fm(USAGE_COST)}元、平台服务费{fm(SERVICE_COST)}元、效果激励池{fm(INCENTIVE_POOL)}元，成本合计{fm(INFLUENCER_COST_TOTAL)}元，与专户上限和最终达人预算勾稽差均为0.00。达人组合共{INFLUENCER_COUNT}人。

四、超限再分配算法
基础分配后形成再分配池{fm(SURPLUS0)}元。第一轮{ROUND1_COUNT}个合规渠道按优先级分参与，实际分配{fm(assigned1)}元，其中C06触顶导致{fm(REMAIN1)}元进入第二轮；第二轮{ROUND2_COUNT}个未触顶渠道实际分配{fm(assigned2)}元；分位残差{fm(RESIDUAL)}元调整给{RESIDUAL_RECIPIENT}。一轮承接渠道为{round1_ids}，二轮承接渠道为{round2_ids}。最终{FINAL_CAP_COUNT}个渠道达到有效上限（{final_cap_ids}），{FINAL_FLOOR_COUNT}个渠道保持保底，所有渠道均不低于保底且不高于有效上限。

五、KPI可达性测算
按最终预算测算，增量GMV为{fm(GMV_TOTAL)}元，对比目标{fm(GMV_TARGET)}元，差额{fm(KPI[0]['gap'])}元，达成率{pct6(KPI[0]['attainment'])}，判定可达；新客数为{fm(NEW_TOTAL)}人，对比目标{fm(NEW_CUSTOMER_TARGET)}人，差额{fm(KPI[1]['gap'])}人，达成率{pct6(KPI[1]['attainment'])}，判定缺口；有效触达为{fm(REACH_TOTAL)}人次，对比目标{fm(REACH_TARGET)}人次，差额{fm(KPI[2]['gap'])}人次，达成率{pct6(KPI[2]['attainment'])}，判定可达。blended ROAS为{BLENDED_ROAS:.6f}。KPI可达{KPI_REACHABLE_COUNT}项、缺口{KPI_GAP_COUNT}项，计数闭合。

六、交付要求
交付物须保留初始加权、保底抬升、ROAS压缩、上限截断、达人封存、两轮再分配、残差调整、最终年度预算、季度节奏和KPI测算链路。校验表须闭合8个渠道、{fm(TOTAL_BUDGET)}元年度预算、{fm(SURPLUS0)}元再分配池、{fm(INFLUENCER_ENVELOPE)}元达人专户、4个季度和3项KPI计数，所有金额勾稽差为0.00。"""

steps=[
 f"锁定口径：以{FREEZE.isoformat()}为冻结日，年度总预算{fm(TOTAL_BUDGET)}元、达人专户{fm(INFLUENCER_ENVELOPE)}元；确认本题是{YEAR}年度常规节奏，不进入618增量冲刺口径。",
 "计算初始加权预算：用战略权重×年度总预算得到8个渠道初始值，校验权重合计100%和初始合计等于总预算。",
 "执行约束校验：先处理保底抬升，再按预测ROAS与门槛判定达标/压缩；等于门槛视为达标，随后执行渠道上限截断和达人专户封存，形成基础分配与约束桥接。",
 "单列达人专户：比较达人初始预算与专户上限，超限部分只释放不回流；在专户内核算达人酬劳、内容授权、平台服务费和效果激励池。",
 "执行超限再分配：将释放净额按优先级分进行两轮capped proportional redistribution，触顶溢出进入下一轮，最后把分位残差调整给合规承接渠道。",
 "拆分季度并测算KPI：按季度节奏系数拆分年度最终预算，Q4承接尾差；测算增量GMV、新客和有效触达，输出可达/缺口判定与全部勾稽校验。",
]

rubrics=[
 ["年度预算分配完整且守恒","8个渠道均须有最终年度预算，最终合计等于年度总预算；任一渠道缺失、重复或合计不等均不得分","预算分配是年度审批的主对象，守恒性决定方案能否进入执行","附件01任务书、附件02渠道主数据、交付物超限再分配演算/勾稽与判例验证",f"渠道数8；年度总预算{fm(TOTAL_BUDGET)}元；最终合计{fm(FINAL_TOTAL)}元；勾稽差0.00，容差±0.00","允许调整列顺序和展示粒度，但8个渠道、最终金额和合计必须可追溯","只给比例不给金额、漏掉渠道、合计不等于总预算或用约数凑整——预算分配失败"],
 ["保底、上限与ROAS门槛校验正确","必须逐渠道执行保底抬升、上限截断和ROAS门槛；预测ROAS等于门槛按达标处理，低于门槛压至保底","门槛约束决定预算能否进入效率渠道，压线和低门槛判例最容易误判","附件01约束规则、附件02渠道主数据、交付物渠道约束校验",f"ROAS达标{ROAS_PASS_COUNT}个、未达标{ROAS_FAIL_COUNT}个；压线渠道{roas_equal_ids}；ROAS释放{fm(ROAS_RELEASE_TOTAL)}元；保底抬升{fm(FLOOR_UPLIFT_TOTAL)}元，容差±0.00","允许用矩阵或并列规则表达，但不得把‘等于门槛’误判为不达标","把ROAS压线渠道压至保底、忽略保底抬升、只检查上限不检查ROAS——约束校验失败"],
 ["约束桥接与基础分配复算正确","初始合计、保底抬升、ROAS释放、达人释放、上限释放和基础分配之间必须形成闭合桥接","桥接关系证明再分配池来源合法，避免同一笔预算重复释放或漏算","附件01再分配算法、交付物渠道约束校验",f"初始{fm(INITIAL_TOTAL)}+抬升{fm(FLOOR_UPLIFT_TOTAL)}-ROAS{fm(ROAS_RELEASE_TOTAL)}-达人{fm(INFLUENCER_RELEASE_TOTAL)}-上限{fm(CAP_RELEASE_TOTAL)}=基础{fm(BASE_TOTAL)}；差异0.00","允许改变桥接表布局，但金额方向和正负号必须一致","把上限释放和达人释放重复计算、漏掉保底抬升、无法解释再分配池来源——桥接失败"],
 ["达人合作预算单列核算正确","达人初始预算、专户上限、超限释放、最终预算和专户成本必须单独列示；超限释放不得回流达人渠道","达人合作有专户隔离要求，混入普通渠道会破坏预算治理和投放审计","附件03达人合作专户台账、交付物达人专户核算",f"初始{fm(INFL['initial'])}元、专户{fm(INFLUENCER_ENVELOPE)}元、释放{fm(INFL['influencer_release'])}元、回流0.00元、成本合计{fm(INFLUENCER_COST_TOTAL)}元，容差±0.00","允许增加达人层级或执行排期，但不得突破专户上限或把释放额回流","只把达人当普通渠道、漏算授权/服务费、专户成本与预算不等或超限后仍回流——单列核算失败"],
 ["超限再分配算法执行正确","必须按优先级分执行两轮capped proportional redistribution；单渠道不得超过有效上限；触顶溢出进入下一轮；分位残差闭环","算法体现预算治理的可解释性，随意拍脑袋再分配无法审计","附件01再分配算法、交付物超限再分配演算",f"再分配池{fm(SURPLUS0)}元；一轮{fm(assigned1)}元、二轮{fm(assigned2)}元、残差{fm(RESIDUAL)}元；承接渠道一轮{ROUND1_COUNT}个、二轮{ROUND2_COUNT}个，容差±0.00","允许使用等价的先比例后触顶溢出算法，但必须说明规则并保持上限约束","平均分摊、不按优先级、突破上限、不处理触顶溢出或留下未分配余额——算法失败"],
 ["边界判例识别与处置正确","必须识别ROAS压线、上限触顶再分配、达人预算单列超限、ROAS低于门槛和保底抬升五类判例","这些判例是本题设计的核心陷阱，直接影响最终金额分布","附件05边界判例、交付物勾稽与判例验证",f"压线{roas_equal_ids}、上限{cap_ids}、达人超限{infl_ids}、低门槛{roas_fail_ids}、保底{floor_ids}；判例验证均通过","允许用文字或矩阵说明判例，但必须对应到具体渠道和规则","只复述规则不定位渠道，或把达人超限与渠道上限混为一谈——判例处置失败"],
 ["季度常规节奏拆分正确","必须按输入季度系数拆分最终年度预算，Q4承接分位尾差；分渠道和总量均闭合","本题是年度常规预算，季度节奏是执行落地必要视图，也用于和618短促增景区隔","附件02季度节奏系数、交付物季度节奏分配",f"Q1 {fm(QUARTER_TOTALS[0])}、Q2 {fm(QUARTER_TOTALS[1])}、Q3 {fm(QUARTER_TOTALS[2])}、Q4 {fm(QUARTER_TOTALS[3])}；四季度合计{fm(sum(QUARTER_TOTALS))}，容差±0.00","允许改为月度节奏，但必须仍体现年度常规节奏且分渠道闭合","只做年度总额不做节奏、把本题写成618冲刺、季度合计不等——节奏拆分失败"],
 ["KPI可达性测算正确","必须按最终预算×预测ROAS和效率系数测算增量GMV、新客、有效触达，并与目标比较输出可达/缺口","预算分配必须服务年度KPI，粉饰缺口会导致执行层错误承诺","附件04 KPI目标、交付物KPI可达性测算",f"GMV {fm(GMV_TOTAL)}/{fm(GMV_TARGET)}，达成率{pct6(KPI[0]['attainment'])}；新客{fm(NEW_TOTAL)}/{fm(NEW_CUSTOMER_TARGET)}，达成率{pct6(KPI[1]['attainment'])}；触达{fm(REACH_TOTAL)}/{fm(REACH_TARGET)}，达成率{pct6(KPI[2]['attainment'])}；容差金额±0.01、比例±0.000001","允许增加CAC、ROI等辅助指标，但三项指定KPI和缺口判定不得缺失","只用总预算×平均ROAS、不识别新客缺口、把缺口写成可达或缺目标对比——KPI测算失败"],
 ["统计闭合、舍入与精度正确","金额用Decimal+ROUND_HALF_UP保留2位；百分比保留6位小数；预算、达人、季度、ROAS计数、KPI计数勾稽差均为0","年度预算具有财务审批属性，舍入和计数闭合直接影响审计可信度","附件05验收矩阵、交付物勾稽与判例验证",f"预算差0.00；达人差0.00；季度差0.00；ROAS {ROAS_PASS_COUNT}+{ROAS_FAIL_COUNT}=8；KPI {KPI_REACHABLE_COUNT}+{KPI_GAP_COUNT}=3；容差±0.00","允许增加更多校验项，但不得改变精度、分母或互斥计数","用银行家舍入、百分比只留2位、计数不闭合、勾稽差非零——统计失败"],
 ["年度预算治理洞察与执行建议（加分项）",f"提出至少1条基于实算结果的治理建议，例如优先处理新客缺口{fm(abs(KPI[1]['gap']))}人、复盘C07低ROAS保底投放、监控C03/C06触顶后的增量空间或按季度滚动微调","加分项考察把预算底稿转化为年度经营管理动作的能力","交付物分配结论总览、KPI可达性测算、季度节奏分配","建议必须引用具体渠道、金额、缺口或比例，不得为空泛表述","允许其他等价洞察，如达人激励池分批释放或按季度复盘效率系数","只复述分配结果、无数据支撑，或建议突破专户/上限/ROAS门槛——不构成加分"],
]

spec={
 "tid":TID,"s2":"整合营销传播工作流","s3":"分配传播渠道预算","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"8年品牌营销、整合传播与媒介预算治理经验，主导过母婴品牌年度常规传播预算编制、渠道保底/上限/ROAS门槛治理、达人合作专户核算、超限预算再分配算法设计和年度KPI可达性评估；熟悉母婴行业效果广告、站内推广、内容种草、私域会员、线下体验和PR组合的预算约束；能够把多渠道输入转化为可审计、可复算、可执行的年度预算分配底稿。",
 "prompt":prompt,
 "attach_list":"附件01_年度预算约束与分配规则.xlsx；附件02_渠道输入与效率基线.xlsx；附件03_达人合作专户台账.xlsx；附件04_年度KPI目标与测算口径.xlsx；附件05_边界判例与验收矩阵.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为年度预算分配不是单表加权计算。附件01固化总预算守恒、保底/上限/ROAS门槛和两轮再分配算法；附件02提供8个渠道的权重、约束、效率基线与季度节奏输入；附件03提供达人专户上限、组合数量单价和费用口径；附件04提供GMV、新客、有效触达目标及可达性口径；附件05提供边界判例和验收矩阵。缺任一附件，约束桥接、达人单列、再分配演算、KPI判定或验收闭合均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"年度常规传播预算分配报告.xlsx（deliverables/，8个工作表：分配结论总览/渠道约束校验/超限再分配演算/达人专户核算/KPI可达性测算/季度节奏分配/勾稽与判例验证/输入快照，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览汇总预算、判例、达人和KPI关键结果；约束校验表保留初始加权、保底抬升、ROAS压缩、上限截断和桥接；再分配表保留两轮 capped proportional redistribution、触顶溢出和分位残差；达人表单列专户超限、回流和费用拆分；KPI表测算三项年度目标可达性；季度表呈现常规节奏；勾稽表集中验收边界判例；输入快照保存附件01~05只读镜像。该底稿是年度预算审批和执行复盘的依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"品牌营销经理"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="传播渠道预算分配 \\|\\|\\| 保底/上限/ROAS门槛约束校验 \\|\\|\\| 达人合作预算单列核算 \\|\\|\\| 超限再分配算法执行 \\|\\|\\| KPI可达性测算 [5/5]"
task_md=f'''---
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

棉朵BloomBaby {YEAR}年度常规传播预算分配。冻结日为{FREEZE.isoformat()}，年度总预算{fm(TOTAL_BUDGET)}元，覆盖8个渠道。任务链路为初始加权→保底/上限/ROAS门槛校验→达人专户单列→超限再分配→年度季度节奏拆分→KPI可达性测算。

## 与同波 T2 区隔

- 本题是**年度常规节奏分配**：覆盖全年四个季度，使用常规ROAS门槛和年度渠道约束。
- T2是**618大促增量预算短周期冲刺**：关注增量预算、短周期排期、达人集中投放和大促ROAS门槛上浮。
- 本题不计算618专项增量，不做日级投放排期，不适用大促门槛上浮。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一契约；`ability_options` 已剥掉旧 `[5/6]` 后缀，`ability_pick=[0,1,2,3,4]`，构建器合成 `[5/5]`。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 渠道：8个；年度总预算：{fm(TOTAL_BUDGET)}元；最终分配：{fm(FINAL_TOTAL)}元；预算勾稽差：0.00元。
- 基础分配：{fm(BASE_TOTAL)}元；再分配池：{fm(SURPLUS0)}元；一轮{fm(assigned1)}元、二轮{fm(assigned2)}元、残差{fm(RESIDUAL)}元。
- 约束判例：ROAS压线{roas_equal_ids}；上限触顶{cap_ids}；达人超限{infl_ids}；低门槛{roas_fail_ids}；保底抬升{floor_ids}。
- 达人专户：{fm(INFLUENCER_ENVELOPE)}元；成本合计{fm(INFLUENCER_COST_TOTAL)}元；超限释放{fm(INFL['influencer_release'])}元；回流0.00元。
- KPI：GMV {fm(GMV_TOTAL)}元（{pct6(KPI[0]['attainment'])}）；新客{fm(NEW_TOTAL)}人（{pct6(KPI[1]['attainment'])}）；有效触达{fm(REACH_TOTAL)}人次（{pct6(KPI[2]['attainment'])}）。
- 季度：Q1 {fm(QUARTER_TOTALS[0])}元、Q2 {fm(QUARTER_TOTALS[1])}元、Q3 {fm(QUARTER_TOTALS[2])}元、Q4 {fm(QUARTER_TOTALS[3])}元。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_年度预算约束与分配规则.xlsx、附件02_渠道输入与效率基线.xlsx、附件03_达人合作专户台账.xlsx、附件04_年度KPI目标与测算口径.xlsx、附件05_边界判例与验收矩阵.xlsx
- `deliverables/`（1）：年度常规传播预算分配报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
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
| 场景 | {YEAR}年度常规传播预算分配：保底/上限/ROAS门槛+达人专户单列+超限再分配+KPI可达性 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：传播渠道预算分配、保底/上限/ROAS门槛约束校验、达人合作预算单列核算、超限再分配算法执行、KPI可达性测算。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 冻结日：{FREEZE.isoformat()}；规划周期：{YEAR}年度四个季度。
- 输入：8个渠道、年度总预算{fm(TOTAL_BUDGET)}元、达人专户{fm(INFLUENCER_ENVELOPE)}元。
- 算法：初始加权→保底抬升→ROAS门槛压缩→渠道上限截断→达人封存→两轮再分配→分位残差闭环。
- 边界判例：{roas_equal_ids} ROAS压线通过；{cap_ids}上限触顶；{infl_ids}达人专户超限；{roas_fail_ids}低于门槛压保底；{floor_ids}低于保底抬升。
- KPI：增量GMV、新客数、有效触达三项测算；新客缺口必须显性披露。

## 与同波 T2 的实质区隔

本题是年度常规传播预算分配，按全年节奏和常规ROAS门槛进行分配，强调保底/上限治理、达人专户年度单列、四季度节奏拆解与年度KPI可达性。T2是618大促增量预算分配，属于短周期冲刺场景，关注增量预算池、日/周级排期、达人集中投放和大促ROAS门槛上浮。本题不计算618专项增量预算，不做短周期冲刺排期，也不使用大促门槛上浮。

## 关键数字（stats.json实算）

- 预算：初始{fm(INITIAL_TOTAL)}元、基础{fm(BASE_TOTAL)}元、最终{fm(FINAL_TOTAL)}元；闭合差{CLOSURE_DIFFS['final_budget']}元。
- 桥接：保底抬升{fm(FLOOR_UPLIFT_TOTAL)}元、ROAS释放{fm(ROAS_RELEASE_TOTAL)}元、达人释放{fm(INFLUENCER_RELEASE_TOTAL)}元、上限释放{fm(CAP_RELEASE_TOTAL)}元。
- 再分配：池{fm(SURPLUS0)}元；一轮{fm(assigned1)}元、二轮{fm(assigned2)}元、残差{fm(RESIDUAL)}元；残差承接{RESIDUAL_RECIPIENT}。
- 计数：ROAS达标{ROAS_PASS_COUNT}、未达标{ROAS_FAIL_COUNT}；压线{ROAS_EQUAL_COUNT}；上限{CAP_HIT_COUNT}；达人超限{INFLUENCER_OVERRUN_COUNT}；最终触顶{FINAL_CAP_COUNT}。
- 达人：酬劳{fm(CREATOR_SUBTOTAL)}元、授权{fm(USAGE_COST)}元、服务费{fm(SERVICE_COST)}元、激励池{fm(INCENTIVE_POOL)}元；合计{fm(INFLUENCER_COST_TOTAL)}元。
- KPI：GMV {fm(GMV_TOTAL)}元、差额{fm(KPI[0]['gap'])}元；新客{fm(NEW_TOTAL)}人、差额{fm(KPI[1]['gap'])}人；触达{fm(REACH_TOTAL)}人次、差额{fm(KPI[2]['gap'])}人次。
- 季度：Q1 {fm(QUARTER_TOTALS[0])}元、Q2 {fm(QUARTER_TOTALS[1])}元、Q3 {fm(QUARTER_TOTALS[2])}元、Q4 {fm(QUARTER_TOTALS[3])}元。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_年度预算约束与分配规则.xlsx、附件02_渠道输入与效率基线.xlsx、附件03_达人合作专户台账.xlsx、附件04_年度KPI目标与测算口径.xlsx、附件05_边界判例与验收矩阵.xlsx
- deliverables/：年度常规传播预算分配报告.xlsx（{len(wb.sheetnames)}表）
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

stats=dict(stats_core)
stats.update({
 "tid":TID,"generated_date":TODAY,"freeze_date":FREEZE.isoformat(),
 "channel_summary":{ch["id"]:dict(name=ch["name"],weight=float(ch["weight"]),initial=float(ch["initial"]),floor=float(ch["floor"]),cap=float(ch["cap"]),effective_cap=float(ch["effective_cap"]),roas=float(ch["roas"]),threshold=float(ch["threshold"]),roas_pass=ch["roas_pass"],base=float(ch["base"]),round1=float(ch["round1"]),round2=float(ch["round2"]),residual_adjust=float(ch["residual_adjust"]),final=float(ch["final"]),final_share=float(ch["final_share"]),quarter_budgets=[float(x) for x in ch["quarter_budgets"]],gmv=float(ch["gmv"]),new_customers=float(ch["new_customers"]),reach=float(ch["reach"]),constraint_status=ch["constraint_status"],algorithm_status=ch["algorithm_status"]) for ch in CHANNELS},
 "boundary_ids":{"roas_equal":roas_equal_ids,"cap_hit":cap_ids,"influencer_overrun":infl_ids,"roas_fail":roas_fail_ids,"floor_uplift":floor_ids,"final_cap":final_cap_ids},
 "kpi":{x["name"]:dict(actual=float(x["actual"]),target=float(x["target"]),gap=float(x["gap"]),attainment=float(x["attainment"]),reachable=x["reachable"],unit=x["unit"]) for x in KPI},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","final_budget_total":float(FINAL_TOTAL),"redistribution_pool":float(SURPLUS0),"gmv_total":float(GMV_TOTAL),"new_customer_total":float(NEW_TOTAL),"influencer_release_total":float(INFLUENCER_RELEASE_TOTAL)},ensure_ascii=False))
