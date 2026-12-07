#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037436702215990 棉朵BloomBaby 2027年度营销传播目标体系定义。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter, defaultdict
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

TID = "7709037436702215990"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
PLAN_YEAR = 2027
BASE_YEAR = 2026
PLAN_DATE = date(2026, 12, 15)
CAC_REDLINE = Decimal("45.00")
FUNNEL_TOL = Decimal("0.01")
L3_GMV = Decimal("8000000.00")
L2_GMV = Decimal("3000000.00")
L3_CAPACITY_DOWN = Decimal("1000000.00")
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

D = lambda x: Decimal(str(x))
def q2(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def q0(x): return D(x).quantize(Decimal("1"), rounding=ROUND_HALF_UP)
def money(x): return q2(x)
def pct6(x): return f"{float(x)*100:.6f}%"
def fnum(x): return float(x)

# 渠道年度基线：2026 年管理口径，用于增长率与资源倾斜判断。
# channel_id, channel, role, baseline_gmv, baseline_sessions, baseline_cvr, baseline_aov
CHANNEL_ROWS = [
 ("CH01","天猫旗舰店","货架电商主力","36000000.00",4400000,"0.0410","199.50"),
 ("CH02","抖音电商","内容与直播增长引擎","23000000.00",4600000,"0.0380","131.60"),
 ("CH03","京东旗舰店","标品囤货与履约阵地","15500000.00",2450000,"0.0330","191.70"),
 ("CH04","小红书种草转化","种草承接与新客入口","4700000.00",2050000,"0.0205","111.80"),
 ("CH05","私域会员复购","会员复购与生命周期经营","8200000.00",1050000,"0.0610","127.95"),
 ("CH06","线下亲子渠道","亲子场景体验与导购转化","6100000.00",520000,"0.0820","143.00"),
]

# 渠道季度提报：记录、季度、提报GMV、计划会话、CVR、AOV、容量会话上限、拉新费用、新客占比。
# 除 CH03/Q4 外，提报GMV均与漏斗输入一致；CH03/Q4 是刻意设计的漏斗反推不自洽判例。
PLAN_ROWS = [
 ("CH01","Q1","9000000.00",1200000,"0.0400","187.50",1400000,"520000.00","0.30"),
 ("CH01","Q2","8000160.00",1050000,"0.0400","190.48",1300000,"450000.00","0.30"),
 ("CH01","Q3","8596060.00",1100000,"0.0410","190.60",1350000,"500000.00","0.30"),
 ("CH01","Q4","11305560.00",1400000,"0.0430","187.80",1600000,"600000.00","0.28"),
 ("CH02","Q1","4999995.00",1000000,"0.0385","129.87",1200000,"620000.00","0.42"),
 ("CH02","Q2","10000000.00",2000000,"0.0400","125.00",1700000,"980000.00","0.45"),
 ("CH02","Q3","7500000.00",1500000,"0.0400","125.00",1400000,"760000.00","0.43"),
 ("CH02","Q4","9000000.00",1800000,"0.0400","125.00",1900000,"900000.00","0.40"),
 ("CH03","Q1","3999936.00",600000,"0.0320","208.33",700000,"220000.00","0.32"),
 ("CH03","Q2","4302870.00",650000,"0.0330","200.60",750000,"250000.00","0.32"),
 ("CH03","Q3","4700024.00",700000,"0.0340","197.48",800000,"270000.00","0.30"),
 ("CH03","Q4","7100000.00",900000,"0.0360","210.00",1000000,"330000.00","0.30"),
 ("CH04","Q1","1299960.00",500000,"0.0180","144.44",600000,"180000.00","0.55"),
 ("CH04","Q2","1499960.00",550000,"0.0200","136.36",650000,"210000.00","0.56"),
 ("CH04","Q3","1900470.00",650000,"0.0220","132.90",700000,"430000.00","0.57"),
 ("CH04","Q4","2184000.00",700000,"0.0240","130.00",800000,"330000.00","0.54"),
 ("CH05","Q1","2299950.00",250000,"0.0600","153.33",300000,"45000.00","0.16"),
 ("CH05","Q2","2400540.80",280000,"0.0620","138.28",330000,"48000.00","0.15"),
 ("CH05","Q3","2600064.00",300000,"0.0640","135.42",350000,"52000.00","0.15"),
 ("CH05","Q4","3499927.20",420000,"0.0660","126.26",480000,"65000.00","0.15"),
 ("CH06","Q1","1699968.00",120000,"0.0800","177.08",150000,"85000.00","0.30"),
 ("CH06","Q2","1900940.40",135000,"0.0820","171.72",160000,"90000.00","0.30"),
 ("CH06","Q3","2100042.00",150000,"0.0840","166.67",170000,"95000.00","0.30"),
 ("CH06","Q4","2970000.00",200000,"0.0900","165.00",175000,"130000.00","0.30"),
]
CHANNEL_INFO = {r[0]: {"name":r[1],"role":r[2],"baseline_gmv":money(r[3]),"baseline_sessions":r[4],"baseline_cvr":D(r[5]),"baseline_aov":money(r[6])} for r in CHANNEL_ROWS}
QUARTER_THEME = {
 "Q1":"年货节与春季母婴囤货",
 "Q2":"618大促与夏季出行",
 "Q3":"开学季与秋季上新",
 "Q4":"双11双12与年末礼遇",
}

PLANS = []
for idx, (cid, quarter, declared, sessions, cvr, aov, cap_sessions, spend, new_ratio) in enumerate(PLAN_ROWS, 1):
    declared = money(declared); sessions = D(sessions); cvr = D(cvr); aov = money(aov)
    cap_sessions = D(cap_sessions); spend = money(spend); new_ratio = D(new_ratio)
    planned_orders = q0(sessions * cvr)
    funnel_gmv = q2(planned_orders * aov)
    funnel_gap = q2(declared - funnel_gmv)
    funnel_consistent = abs(funnel_gap) <= FUNNEL_TOL
    target_sessions = min(sessions, cap_sessions)
    capacity_lost_sessions = sessions - target_sessions
    final_orders = q0(target_sessions * cvr)
    final_gmv = q2(final_orders * aov)
    capacity_down_gmv = q2(funnel_gmv - final_gmv)
    total_down_gmv = q2(declared - final_gmv)
    final_check_diff = q2(final_gmv - target_sessions * cvr * aov)
    scale_ratio = target_sessions / sessions
    scaled_spend = q2(spend * scale_ratio)
    new_customers = q0(final_orders * new_ratio)
    raw_cac = scaled_spend / new_customers if new_customers else Decimal("0")
    cac_redline_hit = raw_cac > CAC_REDLINE
    final_spend = q2(new_customers * CAC_REDLINE) if cac_redline_hit else scaled_spend
    final_cac = final_spend / new_customers if new_customers else Decimal("0")
    cac_budget_cut = q2(scaled_spend - final_spend)
    capacity_hit = sessions > cap_sessions
    scale_trigger = final_gmv >= L3_GMV
    capacity_trigger = capacity_down_gmv >= L3_CAPACITY_DOWN
    funnel_trigger = not funnel_consistent
    cac_trigger = cac_redline_hit
    if scale_trigger or capacity_trigger or funnel_trigger or cac_trigger:
        approval_level = "L3品牌营销委员会"
        approver = "市场VP+财务负责人"
        sla_days = 10
    elif final_gmv >= L2_GMV or capacity_down_gmv > 0:
        approval_level = "L2市场部经理"
        approver = "市场部经理"
        sla_days = 7
    else:
        approval_level = "L1渠道运营负责人"
        approver = "渠道运营负责人"
        sla_days = 5
    approval_due = PLAN_DATE + timedelta(days=sla_days)
    row = dict(
        idx=idx, record_id=f"R{idx:02d}", channel_id=cid, channel=CHANNEL_INFO[cid]["name"],
        role=CHANNEL_INFO[cid]["role"], quarter=quarter, theme=QUARTER_THEME[quarter],
        declared_gmv=declared, planned_sessions=int(sessions), cvr=cvr, aov=aov,
        capacity_sessions=int(cap_sessions), input_spend=spend, new_ratio=new_ratio,
        planned_orders=int(planned_orders), funnel_gmv=funnel_gmv, funnel_gap=funnel_gap,
        funnel_consistent=funnel_consistent, target_sessions=int(target_sessions),
        capacity_lost_sessions=int(capacity_lost_sessions), final_orders=int(final_orders),
        final_gmv=final_gmv, capacity_down_gmv=capacity_down_gmv, total_down_gmv=total_down_gmv,
        final_check_diff=final_check_diff, scaled_spend=scaled_spend, new_customers=int(new_customers),
        raw_cac=raw_cac, cac_redline_hit=cac_redline_hit, final_spend=final_spend,
        final_cac=final_cac, cac_budget_cut=cac_budget_cut, capacity_hit=capacity_hit,
        scale_trigger=scale_trigger, capacity_trigger=capacity_trigger, funnel_trigger=funnel_trigger,
        cac_trigger=cac_trigger, approval_level=approval_level, approver=approver,
        sla_days=sla_days, approval_due=approval_due,
    )
    PLANS.append(row)

# 核心聚合。所有展示数字均由 PLAN_ROWS 实算。
TOTAL = {
 "declared_gmv": sum((p["declared_gmv"] for p in PLANS), Decimal("0.00")),
 "funnel_gmv": sum((p["funnel_gmv"] for p in PLANS), Decimal("0.00")),
 "final_gmv": sum((p["final_gmv"] for p in PLANS), Decimal("0.00")),
 "funnel_correction": sum((p["funnel_gap"] for p in PLANS), Decimal("0.00")),
 "capacity_down": sum((p["capacity_down_gmv"] for p in PLANS), Decimal("0.00")),
 "total_down": sum((p["total_down_gmv"] for p in PLANS), Decimal("0.00")),
 "planned_sessions": sum(p["planned_sessions"] for p in PLANS),
 "target_sessions": sum(p["target_sessions"] for p in PLANS),
 "capacity_lost_sessions": sum(p["capacity_lost_sessions"] for p in PLANS),
 "planned_orders": sum(p["planned_orders"] for p in PLANS),
 "final_orders": sum(p["final_orders"] for p in PLANS),
 "new_customers": sum(p["new_customers"] for p in PLANS),
 "input_spend": sum((p["input_spend"] for p in PLANS), Decimal("0.00")),
 "scaled_spend": sum((p["scaled_spend"] for p in PLANS), Decimal("0.00")),
 "final_spend": sum((p["final_spend"] for p in PLANS), Decimal("0.00")),
 "cac_budget_cut": sum((p["cac_budget_cut"] for p in PLANS), Decimal("0.00")),
}
BASELINE_GMV = sum((c["baseline_gmv"] for c in CHANNEL_INFO.values()), Decimal("0.00"))
GROWTH_RATE = (TOTAL["final_gmv"] - BASELINE_GMV) / BASELINE_GMV
OVERALL_CVR = D(TOTAL["final_orders"]) / D(TOTAL["target_sessions"])
BLENDED_AOV = TOTAL["final_gmv"] / D(TOTAL["final_orders"])
WEIGHTED_RAW_CAC = TOTAL["scaled_spend"] / D(TOTAL["new_customers"])
WEIGHTED_FINAL_CAC = TOTAL["final_spend"] / D(TOTAL["new_customers"])
CAPACITY_HIT_ROWS = [p for p in PLANS if p["capacity_hit"]]
FORCED_DOWN_ROWS = [p for p in PLANS if p["capacity_down_gmv"] > 0]
MAJOR_DOWN_ROWS = [p for p in PLANS if p["capacity_trigger"]]
FUNNEL_BAD_ROWS = [p for p in PLANS if not p["funnel_consistent"]]
CAC_BAD_ROWS = [p for p in PLANS if p["cac_redline_hit"]]
APPROVAL_CNT = Counter(p["approval_level"] for p in PLANS)
CHANNEL_SUM = defaultdict(lambda: {"declared":Decimal("0.00"),"funnel":Decimal("0.00"),"final":Decimal("0.00"),"capacity_down":Decimal("0.00"),"sessions":0,"orders":0,"new":0,"spend":Decimal("0.00")})
QUARTER_SUM = defaultdict(lambda: {"declared":Decimal("0.00"),"funnel":Decimal("0.00"),"final":Decimal("0.00"),"capacity_down":Decimal("0.00"),"sessions":0,"orders":0,"new":0,"spend":Decimal("0.00")})
for p in PLANS:
    for group, key in ((CHANNEL_SUM,p["channel_id"]),(QUARTER_SUM,p["quarter"])):
        group[key]["declared"] += p["declared_gmv"]
        group[key]["funnel"] += p["funnel_gmv"]
        group[key]["final"] += p["final_gmv"]
        group[key]["capacity_down"] += p["capacity_down_gmv"]
        group[key]["sessions"] += p["target_sessions"]
        group[key]["orders"] += p["final_orders"]
        group[key]["new"] += p["new_customers"]
        group[key]["spend"] += p["final_spend"]

# 计数闭合与勾稽断言。
assert len(PLANS) == 24 and len(CHANNEL_INFO) == 6 and len(QUARTER_THEME) == 4
assert TOTAL["declared_gmv"] - TOTAL["final_gmv"] == TOTAL["total_down"]
assert TOTAL["declared_gmv"] - TOTAL["funnel_gmv"] == TOTAL["funnel_correction"]
assert TOTAL["funnel_gmv"] - TOTAL["final_gmv"] == TOTAL["capacity_down"]
assert TOTAL["funnel_correction"] + TOTAL["capacity_down"] == TOTAL["total_down"]
assert sum(APPROVAL_CNT.values()) == len(PLANS)
assert sum(v["final"] for v in CHANNEL_SUM.values()) == TOTAL["final_gmv"]
assert sum(v["final"] for v in QUARTER_SUM.values()) == TOTAL["final_gmv"]
assert max(abs(p["final_check_diff"]) for p in PLANS) <= FUNNEL_TOL
assert len(CAPACITY_HIT_ROWS) == 3 and len(FUNNEL_BAD_ROWS) == 1 and len(CAC_BAD_ROWS) == 1
assert all(p["final_cac"] <= CAC_REDLINE + Decimal("0.000001") for p in PLANS)
assert TOTAL["input_spend"] - TOTAL["scaled_spend"] + TOTAL["scaled_spend"] - TOTAL["final_spend"] == TOTAL["input_spend"] - TOTAL["final_spend"]

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT = '0.00', '0.000000%', '#,##0'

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
        expected=EXPECT[(sheet,coord)]
        try:
            got=eval_excel_formula(formula,wb,cache,current_sheet=sheet)
        except Exception as e:
            errors.append((sheet,coord,expected,f'EVAL:{type(e).__name__}:{e}',formula))
            continue
        if isinstance(got,str) or isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        if got is None or expected is None:
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-7: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error

# ---------- attachments ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"目标定义任务书",f"{ENTITY} · {PLAN_YEAR}年度营销传播目标定义任务书",["项目","内容"],[
 ["目标主体",f"{COMPANY}（品牌：{ENTITY}）"],["目标年度",f"{PLAN_YEAR}年度"],["基准年",f"{BASE_YEAR}年管理口径"],["审批基准日",PLAN_DATE.isoformat()],
 ["目标链路","GMV自下而上拆解→漏斗KPI反推→容量校验与目标下调→新客与CAC目标设定→审批分级输出"],["交付物","年度营销传播目标体系定义报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[28,108])
sheet_table(wb,"漏斗与CAC口径",f"{ENTITY} · 漏斗KPI与CAC计算口径",["口径项","公式/阈值","执行说明"],[
 ["反推订单","计划会话×CVR","订单目标保留整数"],["漏斗GMV","反推订单×AOV","金额用Decimal+ROUND_HALF_UP保留2位"],["漏斗差异","提报GMV-漏斗GMV","绝对值>0.01元判定为不自洽"],["容量后会话","min(计划会话,容量会话上限)","容量不足时先压降会话"],["最终GMV","容量后会话×CVR×AOV","容量后仍必须与漏斗自洽"],["新客目标","最终订单×新客占比","保留整数"],["CAC","拉新费用/新客目标","红线45.00元/新客"],["容量折算费用","输入拉新费用×目标会话/计划会话","容量不足时费用随流量规模折算"]],[24,58,78])
sheet_table(wb,"审批分级矩阵",f"{ENTITY} · 目标审批分级矩阵",["级别","触发条件","审批人","SLA自然日"],[
 ["L1渠道运营负责人","最终GMV<300万元、无容量下调、无漏斗/CAC触发","渠道运营负责人",5],
 ["L2市场部经理","最终GMV≥300万元或存在一般容量下调，且无L3触发","市场部经理",7],
 ["L3品牌营销委员会","最终GMV≥800万元、容量下调≥100万元、漏斗不自洽或CAC超红线任一命中","市场VP+财务负责人",10],
 ["年度包终审","任一行命中L3或年度GMV规模超过L3阈值","品牌营销委员会",10]],[24,82,26,14])
wb.save(os.path.join(ATT,"附件01_年度目标口径与审批规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"渠道年度基线",f"{ENTITY} · {BASE_YEAR}年渠道经营基线",["渠道ID","渠道","渠道角色","基准GMV","基准会话","基准CVR","基准AOV"],
 [[cid,c["name"],c["role"],float(c["baseline_gmv"]),c["baseline_sessions"],float(c["baseline_cvr"]),float(c["baseline_aov"])] for cid,c in CHANNEL_INFO.items()],
 [12,22,30,16,14,12,12],{4:NUM2,5:INT,6:PCT6,7:NUM2},
 ["基准GMV取年度经营年报管理口径；会话、CVR、AOV为年度均值，允许存在四舍五入尾差。"])
sheet_table(wb,"基线字段口径",f"{ENTITY} · 基线字段口径",["字段","说明"],[
 ["基准GMV",f"{BASE_YEAR}年已确认支付口径GMV，作为{PLAN_YEAR}目标增长率分母"],["基准会话","全年去重前店铺/阵地访问会话"],["基准CVR","支付订单/会话的年度均值"],["基准AOV","支付GMV/支付订单的年度均值"],["渠道角色","用于审批与资源倾斜说明，不参与公式计算"]],[24,104])
wb.save(os.path.join(ATT,"附件02_渠道年度经营基线.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"季度提报拆解",f"{ENTITY} · {PLAN_YEAR}年自下而上GMV提报拆解",["记录ID","渠道ID","渠道","季度","季度战役主题","提报GMV","计划会话","容量会话上限","提报说明"],
 [[p["record_id"],p["channel_id"],p["channel"],p["quarter"],p["theme"],float(p["declared_gmv"]),p["planned_sessions"],p["capacity_sessions"],"渠道团队按战役节奏自下而上提报"] for p in PLANS],
 [12,12,22,10,30,16,14,16,44],{6:NUM2,7:INT,8:INT},
 ["本表只提供提报与输入约束，不预置漏斗复算值、容量下调值或最终目标。"])
sheet_table(wb,"拆解口径",f"{ENTITY} · 自下而上拆解口径",["项目","说明"],[
 ["拆解粒度","6个渠道×4个季度=24条记录；渠道合计、季度合计与年度合计必须闭合"],["提报GMV","渠道团队基于战役资源与历史转化提出的初始目标"],["计划会话","渠道团队预计可获取或可运营的会话规模"],["容量会话上限","媒体库存、直播排期、导购接待或会员触达容量的硬约束"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,102])
wb.save(os.path.join(ATT,"附件03_自下而上GMV拆解底稿.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"漏斗与投放输入",f"{ENTITY} · 漏斗KPI与新客CAC输入台账",["记录ID","渠道ID","渠道","季度","计划会话","CVR","AOV","拉新费用","新客占比","投放属性"],
 [[p["record_id"],p["channel_id"],p["channel"],p["quarter"],p["planned_sessions"],float(p["cvr"]),float(p["aov"]),float(p["input_spend"]),float(p["new_ratio"]),"付费+自有组合"] for p in PLANS],
 [12,12,22,10,14,12,12,16,12,18],{5:INT,6:PCT6,7:NUM2,8:NUM2,9:PCT6},
 ["CVR、AOV、新客占比为渠道提报口径；本表不预置订单、新客数、CAC或最终费用。"])
sheet_table(wb,"输入字段口径",f"{ENTITY} · 漏斗输入字段口径",["字段","说明"],[
 ["计划会话","未做容量裁剪前的流量目标"],["CVR","支付订单/计划会话"],["AOV","漏斗GMV/支付订单"],["拉新费用","为获得新客计划投入的传播与效果费用"],["新客占比","支付订单中首次购买用户订单占比"],["CAC红线","45.00元/新客；超过红线必须压降费用或重设新客目标"]],[24,104])
wb.save(os.path.join(ATT,"附件04_漏斗KPI与新客CAC台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"容量约束输入",f"{ENTITY} · 渠道季度容量约束输入",["记录ID","渠道ID","渠道","季度","计划会话","容量会话上限","容量类型","约束来源"],
 [[p["record_id"],p["channel_id"],p["channel"],p["quarter"],p["planned_sessions"],p["capacity_sessions"],
   "媒体库存" if p["channel_id"] in ("CH02","CH04") else "导购接待" if p["channel_id"]=="CH06" else "运营触达",
   "媒介排期/客服接待/会员触达资源评审"] for p in PLANS],
 [12,12,22,10,14,16,16,46],{5:INT,6:INT},
 ["容量约束只给上限，不给容量校验结果；目标是否下调须由答题者复算。"])
sheet_table(wb,"边界判例设计",f"{ENTITY} · 边界判例输入设计",["判例","覆盖范围","设计意图","不得预设的结论"],[
 ["容量不足","全部24条记录；逐行比较计划会话与容量会话上限","检验容量会话上限是否触发目标被迫下调","不得直接把提报GMV当最终目标"],
 ["CAC超红线","全部24条记录；逐行复算拉新费用/新客目标","检验是否突破45.00元红线并压降","不得保留超红线CAC"],
 ["漏斗不自洽","全部24条记录；逐行复算提报GMV与会话×CVR×AOV","检验提报GMV与漏斗反推值是否一致","不得同时使用两个冲突GMV"],
 ["统计闭合","全部24条记录","检验渠道、季度、漏斗、容量、CAC、审批计数闭合","不得出现勾稽差"]],[22,42,68,56])
sheet_table(wb,"审批与闭合口径",f"{ENTITY} · 审批触发与闭合口径",["项目","口径","闭合要求"],[
 ["审批触发","L3触发优先于L2/L1；触发条件见附件01","24条记录必须互斥落入L1/L2/L3"],["GMV桥","提报GMV-最终GMV=漏斗校正额+容量下调额","勾稽差=0"],["费用桥","输入费用-容量折算费用+容量折算费用-最终费用=输入费用-最终费用","勾稽差=0"],["计数桥","容量不足行、漏斗不自洽行、CAC超红线行均独立计数","行数与明细一致"]],[24,82,44])
wb.save(os.path.join(ATT,"附件05_容量约束与审批判例矩阵.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="目标体系总览"
ws.cell(1,1,f"{ENTITY} · {PLAN_YEAR}年度营销传播目标体系定义报告").font=TF; ws.merge_cells("A1:D1")
base_params=[
 (3,"目标年度",PLAN_YEAR,INT),(4,"审批基准日",PLAN_DATE,"yyyy-mm-dd"),(5,"CAC红线",float(CAC_REDLINE),NUM2),
 (6,"漏斗容差",float(FUNNEL_TOL),NUM2),(7,"L3规模阈值",float(L3_GMV),NUM2),(8,"L3容量下调阈值",float(L3_CAPACITY_DOWN),NUM2),
]
for row,label,val,fmt in base_params:
    put(ws,row,1,label,bold=True); put(ws,row,3,val,fmt=fmt)
for j,h in enumerate(["模块","指标","数值","依据"],1): put(ws,10,j,h,bold=True,fill=HDR)
overview_rows=[
 ("规模","渠道数",("=COUNTA('口径与源数据快照'!A44:A49)",6),"6个渠道"),
 ("规模","拆解记录数",("=COUNTA('GMV拆解'!A4:A27)",24),"6渠道×4季度"),
 ("规模",f"{BASE_YEAR}基准GMV",("=SUM('口径与源数据快照'!D44:D49)",float(BASELINE_GMV)),"附件02"),
 ("GMV","提报GMV合计",("='GMV拆解'!E28",float(TOTAL["declared_gmv"])),"渠道自下而上"),
 ("GMV","漏斗反推GMV",("='GMV拆解'!J28",float(TOTAL["funnel_gmv"])),"会话×CVR×AOV"),
 ("GMV","最终GMV目标",("='GMV拆解'!Q28",float(TOTAL["final_gmv"])),"容量校正后"),
 ("GMV","GMV增长率",("=(C17-C14)/C14",float(GROWTH_RATE)),"最终GMV相对基准GMV"),
 ("GMV","漏斗校正额",("=C15-C16",float(TOTAL["funnel_correction"])),"提报-漏斗反推"),
 ("GMV","容量下调额",("=C16-C17",float(TOTAL["capacity_down"])),"漏斗反推-最终"),
 ("GMV","总下调额",("=C15-C17",float(TOTAL["total_down"])),"提报-最终"),
 ("漏斗","计划会话",("='GMV拆解'!F28",TOTAL["planned_sessions"]),"容量裁剪前"),
 ("漏斗","目标会话",("='GMV拆解'!N28",TOTAL["target_sessions"]),"容量裁剪后"),
 ("漏斗","目标订单",("='GMV拆解'!P28",TOTAL["final_orders"]),"目标会话×CVR"),
 ("漏斗","综合CVR",("=C24/C23",float(OVERALL_CVR)),"目标订单/目标会话"),
 ("漏斗","综合AOV",("=C17/C24",float(BLENDED_AOV)),"最终GMV/目标订单"),
 ("新客CAC","新客目标",("='新客CAC目标'!I28",TOTAL["new_customers"]),"最终订单×新客占比"),
 ("新客CAC","拉新费用-输入",("='新客CAC目标'!J28",float(TOTAL["input_spend"])),"渠道输入"),
 ("新客CAC","拉新费用-容量折算",("='新客CAC目标'!K28",float(TOTAL["scaled_spend"])),"随容量会话折算"),
 ("新客CAC","拉新费用-最终",("='新客CAC目标'!N28",float(TOTAL["final_spend"])),"CAC红线校正后"),
 ("新客CAC","加权CAC",("=C30/C27",float(WEIGHTED_FINAL_CAC)),"最终费用/新客目标"),
 ("新客CAC","CAC预算压降",("=C29-C30",float(TOTAL["cac_budget_cut"])),"容量折算费用-最终费用"),
 ("边界","容量不足行数",('=COUNTIF(\'容量校验下调\'!Q4:Q27,"容量不足")',len(CAPACITY_HIT_ROWS)),"计划会话>容量上限"),
 ("边界","漏斗不自洽行数",('=COUNTIF(\'漏斗KPI反推\'!L4:L27,"不自洽")',len(FUNNEL_BAD_ROWS)),"差异绝对值>0.01"),
 ("边界","CAC超红线行数",('=COUNTIF(\'新客CAC目标\'!Q4:Q27,"超红线")',len(CAC_BAD_ROWS)),"原始CAC>45"),
 ("审批","L1审批行数",('=COUNTIF(\'审批分级输出\'!M4:M27,"L1渠道运营负责人")',APPROVAL_CNT["L1渠道运营负责人"]),"低风险小体量"),
 ("审批","L2审批行数",('=COUNTIF(\'审批分级输出\'!M4:M27,"L2市场部经理")',APPROVAL_CNT["L2市场部经理"]),"中风险或一般容量下调"),
 ("审批","L3审批行数",('=COUNTIF(\'审批分级输出\'!M4:M27,"L3品牌营销委员会")',APPROVAL_CNT["L3品牌营销委员会"]),"规模/容量/漏斗/CAC触发"),
 ("审批","审批行数合计",("=SUM(C36:C38)",len(PLANS)),"必须等于24"),
 ("审批","总体审批级别",('=IF(C38>0,"L3品牌营销委员会",IF(C37>0,"L2市场部经理","L1渠道运营负责人"))',"L3品牌营销委员会"),"年度包按最高级别终审"),
 ("闭合","GMV拆解勾稽差",("=ROUND((C15-C17)-(C19+C20),2)",0),"提报-最终=漏斗校正+容量下调"),
]
for row,(module,metric,val,note) in enumerate(overview_rows,12):
    put(ws,row,1,module); put(ws,row,2,metric)
    fmt=PCT6 if row in (18,25) else NUM2 if row in (14,15,16,17,19,20,21,26,28,29,30,31,32,41) else INT if row in (12,13,22,23,24,27,33,34,35,36,37,38,39) else None
    put(ws,row,3,val,fmt=fmt); put(ws,row,4,note)
autowidth(ws,[18,28,24,58]); wrap_all(ws,1)

# GMV decomposition sheet.
ws=wb.create_sheet("GMV拆解")
gh=["记录ID","渠道ID","渠道","季度","提报GMV","计划会话","CVR","AOV","反推订单","漏斗GMV","漏斗差异","漏斗状态","容量会话上限","目标会话","容量损失会话","目标订单","最终GMV","容量下调GMV","总下调GMV","漏斗复核差","拆解状态"]
ws.cell(1,1,f"{ENTITY} · GMV自下而上拆解与容量校正").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(gh))
for j,h in enumerate(gh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,p in enumerate(PLANS):
    row=idx+4; src=idx+16
    vals=[
      (f"='口径与源数据快照'!A{src}",p["record_id"]),(f"='口径与源数据快照'!B{src}",p["channel_id"]),(f"='口径与源数据快照'!C{src}",p["channel"]),(f"='口径与源数据快照'!D{src}",p["quarter"]),
      (f"='口径与源数据快照'!E{src}",float(p["declared_gmv"])),(f"='口径与源数据快照'!F{src}",p["planned_sessions"]),(f"='口径与源数据快照'!G{src}",float(p["cvr"])),(f"='口径与源数据快照'!H{src}",float(p["aov"])),
      (f"=ROUND(F{row}*G{row},0)",p["planned_orders"]),(f"=ROUND(I{row}*H{row},2)",float(p["funnel_gmv"])),(f"=ROUND(E{row}-J{row},2)",float(p["funnel_gap"])),
      (f'=IF(ABS(K{row})>\'目标体系总览\'!$C$6,"不自洽","自洽")',"自洽" if p["funnel_consistent"] else "不自洽"),
      (f"='口径与源数据快照'!I{src}",p["capacity_sessions"]),(f"=MIN(F{row},M{row})",p["target_sessions"]),(f"=F{row}-N{row}",p["capacity_lost_sessions"]),
      (f"=ROUND(N{row}*G{row},0)",p["final_orders"]),(f"=ROUND(P{row}*H{row},2)",float(p["final_gmv"])),(f"=ROUND(J{row}-Q{row},2)",float(p["capacity_down_gmv"])),
      (f"=ROUND(E{row}-Q{row},2)",float(p["total_down_gmv"])),(f"=ROUND(Q{row}-N{row}*G{row}*H{row},2)",float(p["final_check_diff"])),
      (f'=IF(AND(L{row}="自洽",R{row}=0,T{row}=0),"直接确认",IF(L{row}="不自洽","漏斗校正",IF(R{row}>0,"容量下调","复核")))',
       "漏斗校正" if not p["funnel_consistent"] else "容量下调" if p["capacity_down_gmv"]>0 else "直接确认")]
    fmts={5:NUM2,6:INT,7:PCT6,8:NUM2,9:INT,10:NUM2,11:NUM2,13:INT,14:INT,15:INT,16:INT,17:NUM2,18:NUM2,19:NUM2,20:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,28,1,"合计",bold=True)
for col,val in [(5,float(TOTAL["declared_gmv"])),(6,TOTAL["planned_sessions"]),(9,TOTAL["planned_orders"]),(10,float(TOTAL["funnel_gmv"])),(11,float(TOTAL["funnel_correction"])),(14,TOTAL["target_sessions"]),(15,TOTAL["capacity_lost_sessions"]),(16,TOTAL["final_orders"]),(17,float(TOTAL["final_gmv"])),(18,float(TOTAL["capacity_down"])),(19,float(TOTAL["total_down"])),(20,0.0)]:
    L=get_column_letter(col); put(ws,28,col,(f"=SUM({L}4:{L}27)",val),fmt=NUM2 if col in (5,10,11,17,18,19,20) else INT,bold=True)
put(ws,31,1,"按渠道汇总",bold=True); ws.merge_cells("A31:I31")
chh=["渠道ID","渠道","提报GMV","漏斗GMV","最终GMV","容量下调","总下调","目标会话","目标订单"]
for j,h in enumerate(chh,1): put(ws,32,j,h,bold=True,fill=HDR)
for row,(cid,c) in enumerate(CHANNEL_INFO.items(),33):
    s=CHANNEL_SUM[cid]
    vals=[cid,c["name"],(f'=SUMIF($B$4:$B$27,A{row},$E$4:$E$27)',float(s["declared"])),(f'=SUMIF($B$4:$B$27,A{row},$J$4:$J$27)',float(s["funnel"])),(f'=SUMIF($B$4:$B$27,A{row},$Q$4:$Q$27)',float(s["final"])),(f'=SUMIF($B$4:$B$27,A{row},$R$4:$R$27)',float(s["capacity_down"])),(f'=SUMIF($B$4:$B$27,A{row},$S$4:$S$27)',float(s["declared"]-s["final"])),(f'=SUMIF($B$4:$B$27,A{row},$N$4:$N$27)',s["sessions"]),(f'=SUMIF($B$4:$B$27,A{row},$P$4:$P$27)',s["orders"])]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=NUM2 if j in (3,4,5,6,7) else INT if j in (8,9) else None)
put(ws,40,1,"按季度汇总",bold=True); ws.merge_cells("A40:I40")
for j,h in enumerate(["季度","提报GMV","漏斗GMV","最终GMV","容量下调","总下调","目标会话","目标订单","占比"],1): put(ws,41,j,h,bold=True,fill=HDR)
for row,q in enumerate(["Q1","Q2","Q3","Q4"],42):
    s=QUARTER_SUM[q]
    vals=[q,(f'=SUMIF($D$4:$D$27,A{row},$E$4:$E$27)',float(s["declared"])),(f'=SUMIF($D$4:$D$27,A{row},$J$4:$J$27)',float(s["funnel"])),(f'=SUMIF($D$4:$D$27,A{row},$Q$4:$Q$27)',float(s["final"])),(f'=SUMIF($D$4:$D$27,A{row},$R$4:$R$27)',float(s["capacity_down"])),(f'=SUMIF($D$4:$D$27,A{row},$S$4:$S$27)',float(s["declared"]-s["final"])),(f'=SUMIF($D$4:$D$27,A{row},$N$4:$N$27)',s["sessions"]),(f'=SUMIF($D$4:$D$27,A{row},$P$4:$P$27)',s["orders"]),(f'=D{row}/$Q$28',s["final"]/TOTAL["final_gmv"])]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==9 else NUM2 if j in (2,3,4,5,6) else INT if j in (7,8) else None)
put(ws,48,1,"拆解闭合校验",bold=True); ws.merge_cells("A48:F48")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,49,j,h,bold=True,fill=HDR)
gmv_checks=[
 ("记录数","=COUNTA(A4:A27)",24,"=24",24,"6渠道×4季度"),
 ("漏斗校正桥","=E28-J28",float(TOTAL["funnel_correction"]),"=SUM(K4:K27)",float(TOTAL["funnel_correction"]),"提报-漏斗=漏斗差异合计"),
 ("容量下调桥","=J28-Q28",float(TOTAL["capacity_down"]),"=SUM(R4:R27)",float(TOTAL["capacity_down"]),"漏斗-最终=容量下调合计"),
 ("总下调桥","=E28-Q28",float(TOTAL["total_down"]),"=SUM(S4:S27)",float(TOTAL["total_down"]),"提报-最终=总下调合计"),
 ("分解勾稽","=SUM(K4:K27)+SUM(R4:R27)",float(TOTAL["funnel_correction"]+TOTAL["capacity_down"]),"=SUM(S4:S27)",float(TOTAL["total_down"]),"漏斗校正+容量下调=总下调"),
 ("渠道合计闭合","=SUM(E33:E38)",float(TOTAL["final_gmv"]),"=Q28",float(TOTAL["final_gmv"]),"渠道汇总=年度目标"),
 ("季度合计闭合","=SUM(D42:D45)",float(TOTAL["final_gmv"]),"=Q28",float(TOTAL["final_gmv"]),"季度汇总=年度目标"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(gmv_checks,50):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,12,22,10,16,14,12,12,14,16,14,12,16,14,16,14,16,16,16,14,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# Funnel KPI sheet.
ws=wb.create_sheet("漏斗KPI反推")
fh=["记录ID","渠道ID","渠道","季度","提报GMV","计划会话","CVR","AOV","反推订单","反推GMV","提报-反推差异","一致性状态","按提报隐含会话","隐含会话缺口","按提报隐含订单","校正后基准GMV","校正金额","反推勾稽差","处理动作"]
ws.cell(1,1,f"{ENTITY} · 漏斗KPI反推（AOV/CVR/会话）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(fh))
for j,h in enumerate(fh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,p in enumerate(PLANS):
    row=idx+4; src=idx+16
    implied_sessions = float(p["declared_gmv"] / (p["cvr"] * p["aov"]))
    implied_orders = implied_sessions * float(p["cvr"])
    vals=[
      (f"='GMV拆解'!A{row}",p["record_id"]),(f"='GMV拆解'!B{row}",p["channel_id"]),(f"='GMV拆解'!C{row}",p["channel"]),(f"='GMV拆解'!D{row}",p["quarter"]),
      (f"='GMV拆解'!E{row}",float(p["declared_gmv"])),(f"='GMV拆解'!F{row}",p["planned_sessions"]),(f"='GMV拆解'!G{row}",float(p["cvr"])),(f"='GMV拆解'!H{row}",float(p["aov"])),
      (f"='GMV拆解'!I{row}",p["planned_orders"]),(f"='GMV拆解'!J{row}",float(p["funnel_gmv"])),(f"=ROUND(E{row}-J{row},2)",float(p["funnel_gap"])),
      (f'=IF(ABS(K{row})>\'目标体系总览\'!$C$6,"不自洽","自洽")',"自洽" if p["funnel_consistent"] else "不自洽"),
      (f"=ROUND(E{row}/(G{row}*H{row}),2)",round(implied_sessions,2)),(f"=ROUND(M{row}-F{row},2)",round(implied_sessions-p["planned_sessions"],2)),
      (f"=ROUND(M{row}*G{row},2)",round(implied_orders,2)),(f"=J{row}",float(p["funnel_gmv"])),(f"=ROUND(E{row}-P{row},2)",float(p["funnel_gap"])),
      (f"=ROUND(J{row}-F{row}*G{row}*H{row},2)",0.0),(f'=IF(L{row}="不自洽","以漏斗反推GMV替换提报GMV","保留提报GMV")',"以漏斗反推GMV替换提报GMV" if not p["funnel_consistent"] else "保留提报GMV")]
    fmts={5:NUM2,6:INT,7:PCT6,8:NUM2,9:INT,10:NUM2,11:NUM2,13:NUM2,14:NUM2,15:NUM2,16:NUM2,17:NUM2,18:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,28,1,"合计",bold=True)
for col,val in [(5,float(TOTAL["declared_gmv"])),(6,TOTAL["planned_sessions"]),(9,TOTAL["planned_orders"]),(10,float(TOTAL["funnel_gmv"])),(11,float(TOTAL["funnel_correction"])),(16,float(TOTAL["funnel_gmv"])),(17,float(TOTAL["funnel_correction"])),(18,0.0)]:
    L=get_column_letter(col); put(ws,28,col,(f"=SUM({L}4:{L}27)",val),fmt=NUM2 if col not in (6,9) else INT,bold=True)
put(ws,31,1,"反推核验",bold=True); ws.merge_cells("A31:F31")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,32,j,h,bold=True,fill=HDR)
funnel_checks=[
 ("不自洽行数",'=COUNTIF(L4:L27,"不自洽")',1,"=1",1,"CH03/Q4为设计判例"),
 ("不自洽记录",'=COUNTIFS(B4:B27,"CH03",D4:D27,"Q4",L4:L27,"不自洽")',1,"=1",1,"定位唯一"),
 ("校正金额合计","=SUM(Q4:Q27)",float(TOTAL["funnel_correction"]),"=E28-J28",float(TOTAL["funnel_correction"]),"提报-反推=校正金额"),
 ("反推勾稽","=SUM(R4:R27)",0.0,"=0",0,"每行反推GMV必须等于会话×CVR×AOV"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(funnel_checks,33):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,12,22,10,16,14,12,12,14,16,16,12,16,16,16,16,14,14,34]); wrap_all(ws,1); ws.freeze_panes="A4"

# Capacity verification sheet.
ws=wb.create_sheet("容量校验下调")
chh=["记录ID","渠道ID","渠道","季度","计划会话","容量会话上限","容量损失会话","容量利用率","CVR","AOV","容量前GMV","目标会话","目标订单","最终GMV","容量下调GMV","下调比例","容量状态","处置动作","下调级别"]
ws.cell(1,1,f"{ENTITY} · 容量校验与目标下调").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(chh))
for j,h in enumerate(chh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,p in enumerate(PLANS):
    row=idx+4
    use_ratio=p["target_sessions"]/p["planned_sessions"]
    down_ratio=float(p["capacity_down_gmv"]/p["funnel_gmv"]) if p["funnel_gmv"] else 0.0
    vals=[
      (f"='GMV拆解'!A{row}",p["record_id"]),(f"='GMV拆解'!B{row}",p["channel_id"]),(f"='GMV拆解'!C{row}",p["channel"]),(f"='GMV拆解'!D{row}",p["quarter"]),
      (f"='GMV拆解'!F{row}",p["planned_sessions"]),(f"='GMV拆解'!M{row}",p["capacity_sessions"]),(f"=MAX(E{row}-F{row},0)",p["capacity_lost_sessions"]),
      (f"='GMV拆解'!N{row}/E{row}",use_ratio),(f"='GMV拆解'!G{row}",float(p["cvr"])),(f"='GMV拆解'!H{row}",float(p["aov"])),(f"='GMV拆解'!J{row}",float(p["funnel_gmv"])),
      (f"='GMV拆解'!N{row}",p["target_sessions"]),(f"='GMV拆解'!P{row}",p["final_orders"]),(f"='GMV拆解'!Q{row}",float(p["final_gmv"])),(f"=ROUND(K{row}-N{row},2)",float(p["capacity_down_gmv"])),
      (f"=IF(K{row}=0,0,O{row}/K{row})",down_ratio),(f'=IF(E{row}>F{row},"容量不足","容量充足")',"容量不足" if p["capacity_hit"] else "容量充足"),
      (f'=IF(O{row}>0,"目标被迫下调","维持提报")',"目标被迫下调" if p["capacity_down_gmv"]>0 else "维持提报"),
      (f'=IF(O{row}>=\'目标体系总览\'!$C$8,"重大下调",IF(O{row}>0,"一般下调","无下调"))',"重大下调" if p["capacity_trigger"] else "一般下调" if p["capacity_down_gmv"]>0 else "无下调")]
    fmts={5:INT,6:INT,7:INT,8:PCT6,9:PCT6,10:NUM2,11:NUM2,12:INT,13:INT,14:NUM2,15:NUM2,16:PCT6}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,28,1,"合计",bold=True)
for col,val in [(5,TOTAL["planned_sessions"]),(6,sum(p["capacity_sessions"] for p in PLANS)),(7,TOTAL["capacity_lost_sessions"]),(11,float(TOTAL["funnel_gmv"])),(12,TOTAL["target_sessions"]),(13,TOTAL["final_orders"]),(14,float(TOTAL["final_gmv"])),(15,float(TOTAL["capacity_down"]))]:
    L=get_column_letter(col); put(ws,28,col,(f"=SUM({L}4:{L}27)",val),fmt=NUM2 if col in (11,14,15) else INT,bold=True)
put(ws,31,1,"容量核验",bold=True); ws.merge_cells("A31:F31")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,32,j,h,bold=True,fill=HDR)
cap_checks=[
 ("容量不足行数",'=COUNTIF(Q4:Q27,"容量不足")',len(CAPACITY_HIT_ROWS),"=3",3,"CH02/Q2、CH02/Q3、CH06/Q4"),
 ("被迫下调行数",'=COUNTIF(R4:R27,"目标被迫下调")',len(FORCED_DOWN_ROWS),"=3",3,"容量不足即下调"),
 ("重大下调行数",'=COUNTIF(S4:S27,"重大下调")',len(MAJOR_DOWN_ROWS),"=1",1,"仅CH02/Q2达到100万元阈值"),
 ("容量损失会话","=SUM(G4:G27)",TOTAL["capacity_lost_sessions"],"=E28-L28",TOTAL["capacity_lost_sessions"],"计划会话-目标会话"),
 ("下调GMV闭合","=SUM(O4:O27)",float(TOTAL["capacity_down"]),"=K28-N28",float(TOTAL["capacity_down"]),"容量前GMV-最终GMV"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(cap_checks,33):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,12,22,10,14,16,16,14,12,12,16,14,14,16,16,12,12,16,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# New customer and CAC sheet.
ws=wb.create_sheet("新客CAC目标")
nh=["记录ID","渠道ID","渠道","季度","最终GMV","目标会话","目标订单","新客占比","新客目标","输入拉新费用","容量折算费用","原始CAC","CAC红线","最终拉新费用","最终CAC","CAC预算压降","红线状态","目标设定动作"]
ws.cell(1,1,f"{ENTITY} · 新客与CAC目标设定").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(nh))
for j,h in enumerate(nh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,p in enumerate(PLANS):
    row=idx+4; src=idx+16
    vals=[
      (f"='GMV拆解'!A{row}",p["record_id"]),(f"='GMV拆解'!B{row}",p["channel_id"]),(f"='GMV拆解'!C{row}",p["channel"]),(f"='GMV拆解'!D{row}",p["quarter"]),
      (f"='GMV拆解'!Q{row}",float(p["final_gmv"])),(f"='GMV拆解'!N{row}",p["target_sessions"]),(f"='GMV拆解'!P{row}",p["final_orders"]),(f"='口径与源数据快照'!K{src}",float(p["new_ratio"])),
      (f"=ROUND(G{row}*H{row},0)",p["new_customers"]),(f"='口径与源数据快照'!J{src}",float(p["input_spend"])),(f"=ROUND(J{row}*F{row}/'GMV拆解'!F{row},2)",float(p["scaled_spend"])),
      (f"=K{row}/I{row}",float(p["raw_cac"])),(f"='目标体系总览'!$C$5",float(CAC_REDLINE)),
      (f"=IF(L{row}>M{row},ROUND(I{row}*M{row},2),K{row})",float(p["final_spend"])),(f"=ROUND(N{row}/I{row},2)",float(q2(p["final_cac"]))),
      (f"=ROUND(K{row}-N{row},2)",float(p["cac_budget_cut"])),(f'=IF(L{row}>M{row},"超红线","合规")',"超红线" if p["cac_redline_hit"] else "合规"),
      (f'=IF(Q{row}="超红线","压降拉新费用至红线","维持容量折算费用")',"压降拉新费用至红线" if p["cac_redline_hit"] else "维持容量折算费用")]
    fmts={5:NUM2,6:INT,7:INT,8:PCT6,9:INT,10:NUM2,11:NUM2,12:NUM2,13:NUM2,14:NUM2,15:NUM2,16:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,28,1,"合计",bold=True)
for col,val in [(5,float(TOTAL["final_gmv"])),(6,TOTAL["target_sessions"]),(7,TOTAL["final_orders"]),(9,TOTAL["new_customers"]),(10,float(TOTAL["input_spend"])),(11,float(TOTAL["scaled_spend"])),(14,float(TOTAL["final_spend"])),(16,float(TOTAL["cac_budget_cut"]))]:
    L=get_column_letter(col); put(ws,28,col,(f"=SUM({L}4:{L}27)",val),fmt=NUM2 if col in (5,10,11,14,16) else INT,bold=True)
put(ws,29,12,"加权原始CAC",bold=True); put(ws,29,14,("=K28/I28",float(WEIGHTED_RAW_CAC)),fmt=NUM2,bold=True)
put(ws,30,12,"加权最终CAC",bold=True); put(ws,30,14,("=N28/I28",float(WEIGHTED_FINAL_CAC)),fmt=NUM2,bold=True)
put(ws,33,1,"CAC核验",bold=True); ws.merge_cells("A33:F33")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,34,j,h,bold=True,fill=HDR)
cac_checks=[
 ("超红线行数",'=COUNTIF(Q4:Q27,"超红线")',len(CAC_BAD_ROWS),"=1",1,"仅CH04/Q3"),
 ("预算压降合计","=SUM(P4:P27)",float(TOTAL["cac_budget_cut"]),"=K28-N28",float(TOTAL["cac_budget_cut"]),"容量折算费用-最终费用"),
 ("费用桥","=SUM(J4:J27)-SUM(K4:K27)",float(TOTAL["input_spend"]-TOTAL["scaled_spend"]),"=J28-K28",float(TOTAL["input_spend"]-TOTAL["scaled_spend"]),"容量折算减少"),
 ("新客闭合","=SUM(I4:I27)",TOTAL["new_customers"],"=I28",TOTAL["new_customers"],"明细新客=合计"),
 ("红线收敛",'=COUNTIF(Q4:Q27,"合规")',len(PLANS)-len(CAC_BAD_ROWS),"=23",23,"其余23行原始CAC均合规"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(cac_checks,35):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,12,22,10,16,14,14,12,14,16,16,12,12,16,12,16,12,28]); wrap_all(ws,1); ws.freeze_panes="A4"

# Approval sheet.
ws=wb.create_sheet("审批分级输出")
ah=["记录ID","渠道","季度","最终GMV","容量下调GMV","漏斗差异","原始CAC","规模触发","容量触发","漏斗触发","CAC触发","L3触发数","审批级别","审批人","SLA自然日","审批截止日","输出动作","触发说明"]
ws.cell(1,1,f"{ENTITY} · 审批分级输出").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ah))
for j,h in enumerate(ah,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,p in enumerate(PLANS):
    row=idx+4
    trigger_text="、".join([x for x,ok in [("规模≥800万",p["scale_trigger"]),("容量下调≥100万",p["capacity_trigger"]),("漏斗不自洽",p["funnel_trigger"]),("CAC超红线",p["cac_trigger"])] if ok]) or "无L3触发"
    vals=[
      (f"='GMV拆解'!A{row}",p["record_id"]),(f"='GMV拆解'!C{row}",p["channel"]),(f"='GMV拆解'!D{row}",p["quarter"]),(f"='GMV拆解'!Q{row}",float(p["final_gmv"])),
      (f"='GMV拆解'!R{row}",float(p["capacity_down_gmv"])),(f"='GMV拆解'!K{row}",float(p["funnel_gap"])),(f"='新客CAC目标'!L{row}",float(p["raw_cac"])),
      (f"=IF(D{row}>=\'目标体系总览\'!$C$7,1,0)",1 if p["scale_trigger"] else 0),(f"=IF(E{row}>=\'目标体系总览\'!$C$8,1,0)",1 if p["capacity_trigger"] else 0),
      (f"=IF(ABS(F{row})>\'目标体系总览\'!$C$6,1,0)",1 if p["funnel_trigger"] else 0),(f"=IF(G{row}>\'目标体系总览\'!$C$5,1,0)",1 if p["cac_trigger"] else 0),
      (f"=SUM(H{row}:K{row})",sum([p["scale_trigger"],p["capacity_trigger"],p["funnel_trigger"],p["cac_trigger"]])),
      (f'=IF(L{row}>0,"L3品牌营销委员会",IF(OR(D{row}>=3000000,E{row}>0),"L2市场部经理","L1渠道运营负责人"))',p["approval_level"]),
      (f'=IF(M{row}="L3品牌营销委员会","市场VP+财务负责人",IF(M{row}="L2市场部经理","市场部经理","渠道运营负责人"))',p["approver"]),
      (f'=IF(M{row}="L3品牌营销委员会",10,IF(M{row}="L2市场部经理",7,5))',p["sla_days"]),
      (f"='目标体系总览'!$C$4+O{row}",float(to_excel(p["approval_due"]))),
      (f'=IF(M{row}="L3品牌营销委员会","提交委员会终审并锁定资源",IF(M{row}="L2市场部经理","市场部经理审批","渠道负责人备案"))',
       "提交委员会终审并锁定资源" if p["approval_level"]=="L3品牌营销委员会" else "市场部经理审批" if p["approval_level"]=="L2市场部经理" else "渠道负责人备案"),
      (f'=IF(L{row}>0,"L3触发",IF(M{row}="L2市场部经理","L2规模/容量","L1常规"))',"L3触发" if p["approval_level"]=="L3品牌营销委员会" else "L2规模/容量" if p["approval_level"]=="L2市场部经理" else "L1常规")]
    fmts={4:NUM2,5:NUM2,6:NUM2,7:NUM2,8:INT,9:INT,10:INT,11:INT,12:INT,15:INT,16:"yyyy-mm-dd"}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,31,1,"审批级别分布",bold=True); ws.merge_cells("A31:F31")
for j,h in enumerate(["审批级别","数量","占比","审批人","SLA","说明"],1): put(ws,32,j,h,bold=True,fill=HDR)
approval_rows=["L1渠道运营负责人","L2市场部经理","L3品牌营销委员会"]
approval_meta={"L1渠道运营负责人":("渠道运营负责人",5,"常规小体量目标"),"L2市场部经理":("市场部经理",7,"中体量或一般容量下调"),"L3品牌营销委员会":("市场VP+财务负责人",10,"最高优先级终审")}
for row,lvl in enumerate(approval_rows,33):
    vals=[lvl,(f'=COUNTIF($M$4:$M$27,A{row})',APPROVAL_CNT[lvl]),(f'=B{row}/24',APPROVAL_CNT[lvl]/24),approval_meta[lvl][0],approval_meta[lvl][1],"互斥分级；L3触发优先"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j in (2,5) else None)
put(ws,36,1,"合计",bold=True); put(ws,36,2,("=SUM(B33:B35)",24),fmt=INT,bold=True); put(ws,36,3,("=SUM(C33:C35)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[12,22,10,16,16,14,12,12,12,12,12,12,22,24,12,14,34,18]); wrap_all(ws,1); ws.freeze_panes="A4"

# Boundary cases sheet.
ws=wb.create_sheet("边界判例复核")
bh=["判例ID","边界类型","定位","左侧口径","左侧值","右侧口径","右侧值","勾稽差","复核结果","判例解释"]
ws.cell(1,1,f"{ENTITY} · 容量、CAC与漏斗边界判例复核").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(bh))
for j,h in enumerate(bh,1): put(ws,3,j,h,bold=True,fill=HDR)
cap_case=next(p for p in PLANS if p["channel_id"]=="CH02" and p["quarter"]=="Q2")
cac_case=next(p for p in PLANS if p["channel_id"]=="CH04" and p["quarter"]=="Q3")
fun_case=next(p for p in PLANS if p["channel_id"]=="CH03" and p["quarter"]=="Q4")
boundary_rows=[
 ("CAP-01","容量不足目标被迫下调","CH02/Q2","容量前漏斗GMV",
  ('=SUMIFS(\'GMV拆解\'!$J$4:$J$27,\'GMV拆解\'!$B$4:$B$27,"CH02",\'GMV拆解\'!$D$4:$D$27,"Q2")',float(cap_case["funnel_gmv"])),
  "最终GMV+容量下调GMV",
  ('=SUMIFS(\'GMV拆解\'!$Q$4:$Q$27,\'GMV拆解\'!$B$4:$B$27,"CH02",\'GMV拆解\'!$D$4:$D$27,"Q2")+SUMIFS(\'GMV拆解\'!$R$4:$R$27,\'GMV拆解\'!$B$4:$B$27,"CH02",\'GMV拆解\'!$D$4:$D$27,"Q2")',float(cap_case["final_gmv"]+cap_case["capacity_down_gmv"])),
  "容量上限170万会话使目标由10000000.00元降至8500000.00元"),
 ("CAC-01","CAC超红线","CH04/Q3","容量折算拉新费用",
  ('=SUMIFS(\'新客CAC目标\'!$K$4:$K$27,\'新客CAC目标\'!$B$4:$B$27,"CH04",\'新客CAC目标\'!$D$4:$D$27,"Q3")',float(cac_case["scaled_spend"])),
  "最终拉新费用+CAC预算压降",
  ('=SUMIFS(\'新客CAC目标\'!$N$4:$N$27,\'新客CAC目标\'!$B$4:$B$27,"CH04",\'新客CAC目标\'!$D$4:$D$27,"Q3")+SUMIFS(\'新客CAC目标\'!$P$4:$P$27,\'新客CAC目标\'!$B$4:$B$27,"CH04",\'新客CAC目标\'!$D$4:$D$27,"Q3")',float(cac_case["final_spend"]+cac_case["cac_budget_cut"])),
  f"原始CAC {float(cac_case['raw_cac']):.2f}元超过45.00元，压降{float(cac_case['cac_budget_cut']):.2f}元后收敛"),
 ("FUN-01","漏斗反推不自洽","CH03/Q4","提报GMV",
  ('=SUMIFS(\'漏斗KPI反推\'!$E$4:$E$27,\'漏斗KPI反推\'!$B$4:$B$27,"CH03",\'漏斗KPI反推\'!$D$4:$D$27,"Q4")',float(fun_case["declared_gmv"])),
  "漏斗反推GMV+校正金额",
  ('=SUMIFS(\'漏斗KPI反推\'!$J$4:$J$27,\'漏斗KPI反推\'!$B$4:$B$27,"CH03",\'漏斗KPI反推\'!$D$4:$D$27,"Q4")+SUMIFS(\'漏斗KPI反推\'!$Q$4:$Q$27,\'漏斗KPI反推\'!$B$4:$B$27,"CH03",\'漏斗KPI反推\'!$D$4:$D$27,"Q4")',float(fun_case["funnel_gmv"]+fun_case["funnel_gap"])),
  f"提报{float(fun_case['declared_gmv']):.2f}元，反推{float(fun_case['funnel_gmv']):.2f}元，校正{float(fun_case['funnel_gap']):.2f}元"),
]
for row,(bid,typ,loc,ln,lv,rn,rv,note) in enumerate(boundary_rows,4):
    put(ws,row,1,bid); put(ws,row,2,typ); put(ws,row,3,loc); put(ws,row,4,ln); put(ws,row,5,lv,fmt=NUM2); put(ws,row,6,rn); put(ws,row,7,rv,fmt=NUM2)
    put(ws,row,8,(f"=ROUND(E{row}-G{row},2)",0),fmt=NUM2); put(ws,row,9,(f'=IF(ABS(H{row})<0.005,"通过","失败")',"通过")); put(ws,row,10,note)
put(ws,9,1,"边界触发汇总",bold=True); ws.merge_cells("A9:F9")
for j,h in enumerate(["触发类型","行数","定位","关键数值","复算口径","处置"],1): put(ws,10,j,h,bold=True,fill=HDR)
trig_rows=[
 ("容量不足",len(CAPACITY_HIT_ROWS),"CH02/Q2、CH02/Q3、CH06/Q4",float(TOTAL["capacity_down"]),'=COUNTIF(\'容量校验下调\'!Q4:Q27,"容量不足")',"按容量上限压降目标会话与GMV"),
 ("漏斗不自洽",len(FUNNEL_BAD_ROWS),"CH03/Q4",float(TOTAL["funnel_correction"]),'=COUNTIF(\'漏斗KPI反推\'!L4:L27,"不自洽")',"以漏斗反推GMV替换提报GMV"),
 ("CAC超红线",len(CAC_BAD_ROWS),"CH04/Q3",float(TOTAL["cac_budget_cut"]),'=COUNTIF(\'新客CAC目标\'!Q4:Q27,"超红线")',"压降拉新费用至45.00元/新客"),
]
for row,(typ,cnt,loc,val,cformula,action) in enumerate(trig_rows,11):
    put(ws,row,1,typ); put(ws,row,2,(cformula,cnt),fmt=INT); put(ws,row,3,loc); put(ws,row,4,val,fmt=NUM2); put(ws,row,5,"COUNTIF明细计数与汇总一致"); put(ws,row,6,action)
put(ws,15,1,"总计勾稽",bold=True); put(ws,15,2,("=SUM(B11:B13)",len(CAPACITY_HIT_ROWS)+len(FUNNEL_BAD_ROWS)+len(CAC_BAD_ROWS)),fmt=INT); put(ws,15,3,"三类边界相互独立，允许同一行多触发"); ws.merge_cells("C15:F15")
autowidth(ws,[12,24,24,24,18,28,18,12,12,76]); wrap_all(ws,1)

# Source snapshot sheet. Positions are contractual for formulas above.
ws=wb.create_sheet("口径与源数据快照")
ws.cell(1,1,f"{ENTITY} · 口径说明与源数据快照").font=TF; ws.merge_cells("A1:L1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("目标链路","GMV自下而上拆解→漏斗KPI反推→容量校验与目标下调→新客与CAC目标设定→审批分级输出"),
 ("漏斗公式","订单=会话×CVR；GMV=订单×AOV；金额保留2位"),
 ("漏斗容差","提报GMV与漏斗GMV差异绝对值>0.01元为不自洽"),
 ("容量规则","目标会话=min(计划会话,容量会话上限)；容量不足导致GMV被迫下调"),
 ("CAC规则","CAC=拉新费用/新客目标；红线45.00元/新客，超限费用压降至红线"),
 ("审批规则","L3触发优先；规模、容量、漏斗、CAC任一触发即进品牌营销委员会"),
 ("精度","金额Decimal+ROUND_HALF_UP两位；百分比0.000000%"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(14,1,"渠道季度输入快照（附件03/04/05合并只读镜像）").font=TF; ws.merge_cells("A14:L14")
snap_headers=["记录ID","渠道ID","渠道","季度","提报GMV","计划会话","CVR","AOV","容量会话上限","输入拉新费用","新客占比","输入说明"]
for j,h in enumerate(snap_headers,1): put(ws,15,j,h,bold=True,fill=HDR)
for row,p in enumerate(PLANS,16):
    vals=[p["record_id"],p["channel_id"],p["channel"],p["quarter"],float(p["declared_gmv"]),p["planned_sessions"],float(p["cvr"]),float(p["aov"]),p["capacity_sessions"],float(p["input_spend"]),float(p["new_ratio"]),p["theme"]]
    fmts={5:NUM2,6:INT,7:PCT6,8:NUM2,9:INT,10:NUM2,11:PCT6}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(42,1,f"{BASE_YEAR}年渠道基线快照（附件02只读镜像）").font=TF; ws.merge_cells("A42:G42")
for j,h in enumerate(["渠道ID","渠道","渠道角色","基准GMV","基准会话","基准CVR","基准AOV"],1): put(ws,43,j,h,bold=True,fill=HDR)
for row,(cid,c) in enumerate(CHANNEL_INFO.items(),44):
    vals=[cid,c["name"],c["role"],float(c["baseline_gmv"]),c["baseline_sessions"],float(c["baseline_cvr"]),float(c["baseline_aov"])]
    fmts={4:NUM2,5:INT,6:PCT6,7:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(52,1,"审批矩阵快照（附件01只读镜像）").font=TF; ws.merge_cells("A52:D52")
for j,h in enumerate(["级别","触发条件","审批人","SLA自然日"],1): put(ws,53,j,h,bold=True,fill=HDR)
approval_snap=[
 ["L1渠道运营负责人","最终GMV<300万元、无容量下调、无漏斗/CAC触发","渠道运营负责人",5],
 ["L2市场部经理","最终GMV≥300万元或存在一般容量下调，且无L3触发","市场部经理",7],
 ["L3品牌营销委员会","最终GMV≥800万元、容量下调≥100万元、漏斗不自洽或CAC超红线","市场VP+财务负责人",10],
]
for row,vals in enumerate(approval_snap,54):
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j==4 else None)
autowidth(ws,[18,16,24,12,16,14,12,12,16,16,12,34]); wrap_all(ws,1)

# Save and independent readback validation.
name="年度营销传播目标体系定义报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
# Recompute core bridge from read-back evidence.
assert wv["目标体系总览"]["C41"].value == 0
assert sum(wv["审批分级输出"].cell(r,2).value for r in range(33,36)) == len(PLANS)
assert all(wv["GMV拆解"].cell(r,4).value == 0 for r in range(50,57))
# XML cache presence.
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
TODAY=date.today().isoformat()
def jid_list(rows): return "、".join(p["record_id"] for p in rows)
def channel_key(p): return f"{p['channel_id']}/{p['quarter']}"
CLOSURE_DIFFS={
 "gmv_bridge":float(TOTAL["declared_gmv"]-TOTAL["final_gmv"]-TOTAL["funnel_correction"]-TOTAL["capacity_down"]),
 "declared_funnel":float(TOTAL["declared_gmv"]-TOTAL["funnel_gmv"]-TOTAL["funnel_correction"]),
 "funnel_final":float(TOTAL["funnel_gmv"]-TOTAL["final_gmv"]-TOTAL["capacity_down"]),
 "channel_final":float(sum(v["final"] for v in CHANNEL_SUM.values())-TOTAL["final_gmv"]),
 "quarter_final":float(sum(v["final"] for v in QUARTER_SUM.values())-TOTAL["final_gmv"]),
 "approval_count":sum(APPROVAL_CNT.values())-len(PLANS),
 "spend_bridge":float((TOTAL["input_spend"]-TOTAL["scaled_spend"])+(TOTAL["scaled_spend"]-TOTAL["final_spend"])-(TOTAL["input_spend"]-TOTAL["final_spend"])),
 "funnel_self_check":float(sum(p["final_check_diff"] for p in PLANS)),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS
stats_core={
 "record_count":len(PLANS),"channel_count":len(CHANNEL_INFO),"quarter_count":len(QUARTER_THEME),
 "baseline_gmv_total":float(BASELINE_GMV),"declared_gmv_total":float(TOTAL["declared_gmv"]),"funnel_gmv_total":float(TOTAL["funnel_gmv"]),"final_gmv_total":float(TOTAL["final_gmv"]),
 "gmv_growth_rate":float(GROWTH_RATE),"gmv_growth_pct6":pct6(GROWTH_RATE),
 "funnel_correction_total":float(TOTAL["funnel_correction"]),"capacity_down_total":float(TOTAL["capacity_down"]),"total_target_down":float(TOTAL["total_down"]),
 "planned_sessions_total":TOTAL["planned_sessions"],"target_sessions_total":TOTAL["target_sessions"],"capacity_lost_sessions_total":TOTAL["capacity_lost_sessions"],
 "planned_orders_total":TOTAL["planned_orders"],"final_orders_total":TOTAL["final_orders"],"overall_cvr":float(OVERALL_CVR),"overall_cvr_pct6":pct6(OVERALL_CVR),"blended_aov":float(BLENDED_AOV),
 "new_customers_total":TOTAL["new_customers"],"input_spend_total":float(TOTAL["input_spend"]),"capacity_scaled_spend_total":float(TOTAL["scaled_spend"]),"final_spend_total":float(TOTAL["final_spend"]),
 "capacity_spend_reduction":float(TOTAL["input_spend"]-TOTAL["scaled_spend"]),"cac_budget_cut_total":float(TOTAL["cac_budget_cut"]),
 "weighted_raw_cac":float(WEIGHTED_RAW_CAC),"weighted_final_cac":float(WEIGHTED_FINAL_CAC),
 "capacity_insufficient_rows":len(CAPACITY_HIT_ROWS),"forced_down_rows":len(FORCED_DOWN_ROWS),"major_down_rows":len(MAJOR_DOWN_ROWS),
 "funnel_inconsistent_rows":len(FUNNEL_BAD_ROWS),"cac_redline_rows":len(CAC_BAD_ROWS),
 "approval_counts":{k:APPROVAL_CNT[k] for k in approval_rows},"approval_pct6":{k:pct6(D(APPROVAL_CNT[k])/D(len(PLANS))) for k in approval_rows},
 "channel_final_gmv":{cid:float(CHANNEL_SUM[cid]["final"]) for cid in CHANNEL_INFO},"quarter_final_gmv":{q:float(QUARTER_SUM[q]["final"]) for q in ["Q1","Q2","Q3","Q4"]},
 "channel_baseline_gmv":{cid:float(CHANNEL_INFO[cid]["baseline_gmv"]) for cid in CHANNEL_INFO},
 "channel_growth_rate":{cid:float((CHANNEL_SUM[cid]["final"]-CHANNEL_INFO[cid]["baseline_gmv"])/CHANNEL_INFO[cid]["baseline_gmv"]) for cid in CHANNEL_INFO},
 "channel_growth_pct6":{cid:pct6((CHANNEL_SUM[cid]["final"]-CHANNEL_INFO[cid]["baseline_gmv"])/CHANNEL_INFO[cid]["baseline_gmv"]) for cid in CHANNEL_INFO},
 "quarter_final_share":{q:float(QUARTER_SUM[q]["final"]/TOTAL["final_gmv"]) for q in ["Q1","Q2","Q3","Q4"]},
 "quarter_final_share_pct6":{q:pct6(QUARTER_SUM[q]["final"]/TOTAL["final_gmv"]) for q in ["Q1","Q2","Q3","Q4"]},
 "boundary_cases":{
   "capacity":{ "loc":"CH02/Q2","planned_sessions":cap_case["planned_sessions"],"capacity_sessions":cap_case["capacity_sessions"],"pre_gmv":float(cap_case["funnel_gmv"]),"final_gmv":float(cap_case["final_gmv"]),"down_gmv":float(cap_case["capacity_down_gmv"])},
   "cac":{ "loc":"CH04/Q3","new_customers":cac_case["new_customers"],"scaled_spend":float(cac_case["scaled_spend"]),"raw_cac":float(cac_case["raw_cac"]),"final_spend":float(cac_case["final_spend"]),"final_cac":float(cac_case["final_cac"]),"budget_cut":float(cac_case["cac_budget_cut"])},
   "funnel":{ "loc":"CH03/Q4","declared_gmv":float(fun_case["declared_gmv"]),"funnel_gmv":float(fun_case["funnel_gmv"]),"correction":float(fun_case["funnel_gap"]),"planned_sessions":fun_case["planned_sessions"],"cvr":float(fun_case["cvr"]),"aov":float(fun_case["aov"])}
 },
 "row_summary":{p["record_id"]:dict(channel=p["channel_id"],quarter=p["quarter"],declared_gmv=float(p["declared_gmv"]),funnel_gmv=float(p["funnel_gmv"]),final_gmv=float(p["final_gmv"]),capacity_down=float(p["capacity_down_gmv"]),new_customers=p["new_customers"],raw_cac=float(p["raw_cac"]),final_cac=float(p["final_cac"]),approval_level=p["approval_level"]) for p in PLANS},
}

skill_desc="整合营销传播工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖营销传播目标设定、渠道策略制定、预算分配与约束校验、传播内容一致性核验与效果复盘的全链路管理。"
roles="品牌营销经理、整合营销专员、增长运营经理、市场部经理、渠道运营负责人"
ability_options="营销传播目标体系定义 ||| GMV自下而上拆解 ||| 漏斗KPI反推（AOV/CVR/会话） ||| 容量校验与目标下调 ||| 新客与CAC目标设定 ||| 审批分级输出 [6/6]"
CHANNEL_GMV_TEXT="、".join(f"{CHANNEL_INFO[cid]['name']}={CHANNEL_SUM[cid]['final']:.2f}元" for cid in CHANNEL_INFO)
CHANNEL_GROWTH_TEXT="、".join(f"{CHANNEL_INFO[cid]['name']}={pct6((CHANNEL_SUM[cid]['final']-CHANNEL_INFO[cid]['baseline_gmv'])/CHANNEL_INFO[cid]['baseline_gmv'])}" for cid in CHANNEL_INFO)
QUARTER_GMV_TEXT="、".join(f"{q}={QUARTER_SUM[q]['final']:.2f}元" for q in ["Q1","Q2","Q3","Q4"])
Q4_SHARE=pct6(QUARTER_SUM["Q4"]["final"]/TOTAL["final_gmv"])

prompt=f"""你是{ENTITY}品牌营销经理。公司正在制定{PLAN_YEAR}年度营销传播目标体系，需要把6个渠道、4个季度的自下而上提报转化为可审批、可复算、可执行的年度目标，输出《年度营销传播目标体系定义报告.xlsx》，供品牌营销委员会终审、市场部经理分解和渠道运营负责人执行。

现提供：附件01年度目标口径与审批规则；附件02渠道年度经营基线；附件03自下而上GMV拆解底稿（24条渠道季度提报、计划会话与容量约束）；附件04漏斗KPI与新客CAC台账（CVR、AOV、拉新费用、新客占比）；附件05容量约束与审批判例矩阵。

请完成：①按6渠道×4季度完成GMV自下而上拆解，渠道合计、季度合计、年度合计必须闭合，并输出渠道/季度目标分布与增长解释；②用订单=会话×CVR、GMV=订单×AOV反推漏斗KPI，识别提报GMV与漏斗GMV差异绝对值>0.01元的不自洽记录，并以漏斗反推GMV校正；③按目标会话=min(计划会话,容量会话上限)校验容量，容量不足时目标被迫下调，拆出容量损失会话和容量下调GMV；④按最终订单×新客占比设定新客目标，拉新费用先随容量会话折算，再用CAC=费用/新客目标校验45.00元红线，超红线行压降费用至红线；⑤按L1渠道运营负责人、L2市场部经理、L3品牌营销委员会输出审批分级，规模≥800万元、容量下调≥100万元、漏斗不自洽或CAC超红线任一命中即L3；⑥复核容量不足、CAC超红线、漏斗反推不自洽三个边界判例，并完成GMV、费用、计数、审批分布勾稽。

注意：本题只定义年度营销传播目标体系，不制定内容日历、不分配投放预算、不评估 campaign 增量效果。所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；24条拆解记录、6个渠道、4个季度、三级审批计数必须闭合，GMV拆解勾稽差=0，所有数字须可由附件01~05独立复算。"""

golden=f"""《年度营销传播目标体系定义报告》目标结论
（{ENTITY} · {PLAN_YEAR}年度目标 · 审批基准日{PLAN_DATE.isoformat()}）

一、年度目标总览
6个渠道、4个季度共24条提报记录完成拆解。{BASE_YEAR}年基准GMV为{BASELINE_GMV:.2f}元；{PLAN_YEAR}年渠道提报GMV合计{TOTAL['declared_gmv']:.2f}元，漏斗反推GMV合计{TOTAL['funnel_gmv']:.2f}元，容量校验后的最终GMV目标为{TOTAL['final_gmv']:.2f}元，相对基准增长{pct6(GROWTH_RATE)}。目标会话{TOTAL['target_sessions']:,}，目标订单{TOTAL['final_orders']:,}，综合CVR为{pct6(OVERALL_CVR)}，综合AOV为{BLENDED_AOV:.2f}元。

二、GMV拆解与漏斗反推
提报GMV-最终GMV总下调{TOTAL['total_down']:.2f}元，其中漏斗校正{TOTAL['funnel_correction']:.2f}元、容量下调{TOTAL['capacity_down']:.2f}元，二者合计与总下调勾稽差为0.00。CH03/Q4是唯一漏斗反推不自洽判例：提报{fun_case['declared_gmv']:.2f}元，900000会话×3.600000%CVR×210.00元AOV反推{fun_case['funnel_gmv']:.2f}元，需校正{fun_case['funnel_gap']:.2f}元。其余23条提报与漏斗一致。

三、容量校验与目标下调
计划会话{TOTAL['planned_sessions']:,}，容量校验后目标会话{TOTAL['target_sessions']:,}，容量损失{TOTAL['capacity_lost_sessions']:,}。容量不足3行：CH02/Q2、CH02/Q3、CH06/Q4。CH02/Q2计划会话2000000、容量上限1700000，容量前漏斗GMV为{cap_case['funnel_gmv']:.2f}元，最终目标被迫下调至{cap_case['final_gmv']:.2f}元，下调{cap_case['capacity_down_gmv']:.2f}元，是唯一达到100万元L3阈值的重大下调；另两行为一般下调。

四、新客与CAC目标
最终订单{TOTAL['final_orders']:,}，新客目标{TOTAL['new_customers']:,}。输入拉新费用{TOTAL['input_spend']:.2f}元，容量折算后{TOTAL['scaled_spend']:.2f}元，CAC红线校正后的最终费用{TOTAL['final_spend']:.2f}元，加权CAC为{WEIGHTED_FINAL_CAC:.2f}元/新客。CH04/Q3新客目标{cac_case['new_customers']:,}，容量折算费用{cac_case['scaled_spend']:.2f}元，原始CAC为{float(cac_case['raw_cac']):.2f}元，超过45.00元红线；压降{cac_case['cac_budget_cut']:.2f}元后最终CAC为{float(cac_case['final_cac']):.2f}元。其余23行原始CAC均合规。

五、审批分级输出
24条记录互斥落入三级审批：L1渠道运营负责人{APPROVAL_CNT['L1渠道运营负责人']}行、L2市场部经理{APPROVAL_CNT['L2市场部经理']}行、L3品牌营销委员会{APPROVAL_CNT['L3品牌营销委员会']}行，合计24行。L3触发包括规模≥800万元、容量下调≥100万元、漏斗不自洽、CAC超红线；年度包按最高级别提交品牌营销委员会终审。SLA分别为5/7/10个自然日，截止日由{PLAN_DATE.isoformat()}起算。

六、渠道与季度节奏
渠道最终GMV为{CHANNEL_GMV_TEXT}。相对{BASE_YEAR}年基线的增速为{CHANNEL_GROWTH_TEXT}。季度最终GMV为{QUARTER_GMV_TEXT}；Q4占比{Q4_SHARE}，为全年峰值。抖音与小红书承担内容渠道增长，私域和线下承担复购与场景增长，天猫作为成熟货架渠道保持低增速；抖音Q2/Q3与线下Q4已按容量约束下调。

七、交付要求
交付物须保留24行渠道季度明细、漏斗反推、容量下调、新客CAC、审批级别、审批截止日和三个边界判例复核。校验表须闭合提报GMV{TOTAL['declared_gmv']:.2f}元、漏斗GMV{TOTAL['funnel_gmv']:.2f}元、最终GMV{TOTAL['final_gmv']:.2f}元、费用{TOTAL['final_spend']:.2f}元、新客{TOTAL['new_customers']:,}和审批24行，所有勾稽差为0.00。"""

steps=[
 "锁定口径：确认目标年度、审批基准日、漏斗公式、CAC红线45.00元、容量规则和L1/L2/L3审批阈值。",
 "完成GMV自下而上拆解：按6渠道×4季度整理24条提报，分别汇总渠道、季度与年度GMV，检查合计闭合并解释节奏。",
 "执行漏斗KPI反推：用会话×CVR得到订单，用订单×AOV得到漏斗GMV，计算提报差异并定位CH03/Q4不自洽判例。",
 "执行容量校验：比较计划会话与容量会话上限，裁剪目标会话，重算订单与GMV，拆出容量损失和被迫下调金额。",
 "设定新客与CAC目标：按最终订单×新客占比得到新客，费用随容量折算后计算CAC，超红线行压降费用至45.00元。",
 "输出审批与复核：按规模、容量、漏斗、CAC触发条件分级审批，复核三个边界判例，闭合GMV、费用、计数与审批分布。",
]

rubrics=[
 ["GMV自下而上拆解完整且闭合","必须覆盖6渠道×4季度共24条记录；渠道合计、季度合计和年度合计一致；提报GMV合计114860427.40元，最终GMV目标112193177.40元","年度目标体系首先要保证自下而上拆解粒度完整，否则后续漏斗和审批都失去分母","附件03季度提报拆解、交付物GMV拆解","记录数24、渠道6、季度4；GMV拆解勾稽差=0.00，容差±0","允许调整表结构，但24行、渠道/季度两个维度和年度合计必须可追溯","只给年度总目标、不列渠道季度明细，或渠道合计与季度合和不一致——拆解失败"],
 ["漏斗KPI反推公式正确","必须按订单=会话×CVR、GMV=订单×AOV反推；目标订单706050、目标会话17730000、综合CVR3.982234%、综合AOV158.90元","漏斗反推把GMV目标翻译成可运营的流量、转化和客单目标","附件04漏斗输入、交付物漏斗KPI反推","订单、会话、CVR、AOV须能逐项复算；百分比6位小数，金额2位","允许先算GMV再反推会话，但公式链路和最终数值必须一致","直接把提报GMV除以AOV或把CVR当百分数数值不复原——漏斗反推错误"],
 ["漏斗不自洽判例识别与校正正确","必须定位CH03/Q4：提报7100000.00元，反推6804000.00元，校正296000.00元；其余23行自洽","该判例检验是否能发现目标提报和流量转化假设冲突，不能同时使用两个GMV","附件05边界判例设计、交付物漏斗KPI反推/边界判例复核","不自洽行数=1，差异296000.00元，容差±0.01","允许用隐含会话或隐含订单解释差异，但必须最终采用漏斗反推GMV","漏掉CH03/Q4、把差异当舍入尾差或保留提报GMV——判例失败"],
 ["容量校验与目标被迫下调正确","必须识别CH02/Q2、CH02/Q3、CH06/Q4共3行容量不足；容量损失会话425000，容量下调GMV合计2371250.00元","容量约束决定目标是否可承载，未经容量校验的GMV目标不可审批","附件05容量约束输入、交付物容量校验下调","CH02/Q2下调1500000.00元、CH02/Q3下调500000.00元、CH06/Q4下调371250.00元，容差±0.01","允许补充供给或排期建议，但不得改变容量上限硬约束","只看GMV不看会话容量、漏算任一容量不足行或把下调当主动优化——容量校验失败"],
 ["新客目标设定正确","必须按最终订单×新客占比计算新客目标；全年新客目标241985，且各行新客为整数","新客目标是传播目标体系与增长质量的核心，不应只设GMV","附件04新客占比、交付物新客CAC目标","最终订单706050、新客241985；明细合计=总计，容差±0","允许按渠道分别四舍五入，但必须保持总数闭合","用计划订单而非容量后订单、漏掉新客占比或总数不闭合——新客目标错误"],
 ["CAC红线校验与费用压降正确","必须先按容量折算费用，再计算CAC；CH04/Q3原始CAC52.75元超45.00元红线，压降63205.00元后最终CAC45.00元；全年加权CAC32.58元","CAC红线防止为完成GMV而设定不可持续的拉新目标","附件01口径、附件05判例、交付物新客CAC目标","超红线行数=1；最终费用7882878.33元，预算压降63205.00元，容差±0.01","允许提出提高新客效率的替代方案，但数值口径下必须压降至红线","直接用输入费用、不随容量折算、漏掉超红线行或保留52.75元——CAC错误"],
 ["审批分级输出正确","24行必须互斥落入L1/L2/L3：L1渠道运营负责人9行、L2市场部经理7行、L3品牌营销委员会8行；年度包按L3终审","审批分级把目标风险转化为正确决策链，避免高风险目标只在渠道层备案","附件01审批矩阵、交付物审批分级输出","三级计数9/7/8且合计24；SLA为5/7/10个自然日，容差±0","允许增加审批字段，但L3触发优先级和互斥计数不得改变","把全部行提交同一审批人、漏判CAC/漏斗触发或计数不闭合——审批失败"],
 ["统计闭合、舍入与精度正确","提报-最终=漏斗校正+容量下调；费用桥、计数桥、审批桥均闭合；金额Decimal+ROUND_HALF_UP两位，百分比6位小数","目标体系要供委员会审批，任何勾稽差都会削弱数字可信度","交付物目标体系总览/GMV拆解/边界判例复核","GMV拆解勾稽差=0.00；总下调2667250.00=296000.00+2371250.00；容差±0.01","允许增加更多校验项，但不得改变分母、精度或互斥分类","百分比只保留2位、类别重叠、费用桥不闭合或勾稽差非零——统计错误"],
 ["年度目标体系具备渠道节奏解释力","必须输出渠道和季度目标分布，并解释Q4最高、内容渠道增长、容量受限渠道的调整逻辑","目标定义不仅是算术结果，还要支持年度资源节奏和渠道执行","附件02基线、交付物GMV拆解/目标体系总览","Q1-Q4最终GMV为23299809.00/26604471.20/26896660.00/35392237.20元；渠道合计闭合同一总数","允许使用图表或文字说明，但必须引用实算渠道/季度数字","只罗列总数、不解释渠道季度差异，或编造附件没有的战役事实——解释不足"],
 ["目标治理洞察与边界处置建议（加分项）","提出至少1条基于实算结果的治理建议，如优先解决CH02/Q2容量缺口1500000.00元、复盘CH04/Q3拉新效率、或修正渠道提报模板避免296000.00元漏斗差异","加分项考察把目标底稿转化为容量投资、效率提升和提报治理的能力","交付物边界判例复核、容量校验下调、新客CAC目标","建议必须引用具体渠道、季度、金额或行数，不得为空泛表述","允许其他等价洞察，如Q4资源保障或CAC分渠道阈值管理","只复述结论、无数据支撑，或建议绕开容量/CAC硬约束——不构成加分"],
]

spec={
 "tid":TID,"s2":"整合营销传播工作流","s3":"定义营销传播目标","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4,5],
 "qualification":"8年品牌整合营销、增长运营与年度目标管理经验的专家，主导过母婴品牌年度GMV目标拆解、渠道漏斗KPI反推、媒介容量校验、新客与CAC红线治理和营销委员会审批；熟悉天猫、抖音、京东、小红书、私域与线下亲子渠道的流量转化差异，能够把渠道提报转化为可复算、可审批、可执行的年度营销传播目标体系。",
 "prompt":prompt,
 "attach_list":"附件01_年度目标口径与审批规则.xlsx；附件02_渠道年度经营基线.xlsx；附件03_自下而上GMV拆解底稿.xlsx；附件04_漏斗KPI与新客CAC台账.xlsx；附件05_容量约束与审批判例矩阵.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为年度营销传播目标定义不是单表汇总。附件01固化漏斗、CAC、容量和审批规则；附件02提供2026年渠道基线，支撑增长率判断；附件03提供24条渠道季度自下而上提报与容量约束；附件04提供CVR、AOV、拉新费用和新客占比，决定漏斗反推与CAC；附件05提供容量边界、三类判例和闭合口径。缺任一附件，GMV拆解、漏斗校正、容量下调、CAC压降或审批分级均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"年度营销传播目标体系定义报告.xlsx（deliverables/，8个工作表：目标体系总览/GMV拆解/漏斗KPI反推/容量校验下调/新客CAC目标/审批分级输出/边界判例复核/口径与源数据快照，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出年度GMV、增长、漏斗、新客CAC、边界触发和审批数字；GMV拆解保留24行提报、漏斗、容量与最终目标；漏斗KPI表复核AOV/CVR/会话；容量表拆出损失会话与被迫下调；新客CAC表给出费用桥和红线处置；审批表输出行级级别、审批人、SLA和截止日；边界表复核容量不足、CAC超红线、漏斗不自洽；说明表保存源数据快照。该底稿是品牌营销委员会终审和渠道目标分解的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"品牌营销经理"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="营销传播目标体系定义 \\|\\|\\| GMV自下而上拆解 \\|\\|\\| 漏斗KPI反推（AOV/CVR/会话） \\|\\|\\| 容量校验与目标下调 \\|\\|\\| 新客与CAC目标设定 \\|\\|\\| 审批分级输出 [6/6]"
task_md=f'''---
title: 定义营销传播目标 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 定义营销传播目标 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 整合营销传播工作流 |
| 三级Skill | 定义营销传播目标 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby {PLAN_YEAR}年度营销传播目标体系定义。对象是6个渠道×4个季度共24条自下而上提报。任务链路为GMV拆解→漏斗KPI反推（AOV/CVR/会话）→容量校验与目标下调→新客与CAC目标设定→审批分级输出。

## 与同波其他题区隔

- 本题只做**年度营销传播目标体系定义**，不制定整合传播方案、不分配传播渠道预算、不核验内容一致性，也不评估campaign增量效果。
- 核心证据是24条渠道季度提报、漏斗输入、容量上限、新客占比、CAC红线和审批矩阵。
- 边界判例为容量不足目标被迫下调、CAC超红线、漏斗反推不自洽；三者必须分别复核。
- 场景锚点为年度目标体系，不是618大促增量预算或新品上市传播方案。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组三契约；`ability_pick=[0,1,2,3,4,5]`。能力串保持原文 `[6/6]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 拆解：6渠道×4季度=24条；提报GMV{TOTAL['declared_gmv']:.2f}元、漏斗GMV{TOTAL['funnel_gmv']:.2f}元、最终GMV{TOTAL['final_gmv']:.2f}元。
- 增长：{BASE_YEAR}基准GMV{BASELINE_GMV:.2f}元，最终目标增长{pct6(GROWTH_RATE)}。
- 漏斗：目标会话{TOTAL['target_sessions']:,}、目标订单{TOTAL['final_orders']:,}、综合CVR{pct6(OVERALL_CVR)}、综合AOV{BLENDED_AOV:.2f}元。
- 节奏：{QUARTER_GMV_TEXT}；Q4占比{Q4_SHARE}。
- 下调：总下调{TOTAL['total_down']:.2f}元=漏斗校正{TOTAL['funnel_correction']:.2f}元+容量下调{TOTAL['capacity_down']:.2f}元，勾稽差0.00。
- 边界：容量不足3行；漏斗不自洽1行（CH03/Q4差异296000.00元）；CAC超红线1行（CH04/Q3原始CAC52.75元）。
- 新客CAC：新客{TOTAL['new_customers']:,}；最终拉新费用{TOTAL['final_spend']:.2f}元；加权CAC{WEIGHTED_FINAL_CAC:.2f}元/新客。
- 审批：L1 {APPROVAL_CNT['L1渠道运营负责人']}、L2 {APPROVAL_CNT['L2市场部经理']}、L3 {APPROVAL_CNT['L3品牌营销委员会']}，合计24。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_年度目标口径与审批规则.xlsx、附件02_渠道年度经营基线.xlsx、附件03_自下而上GMV拆解底稿.xlsx、附件04_漏斗KPI与新客CAC台账.xlsx、附件05_容量约束与审批判例矩阵.xlsx
- `deliverables/`（1）：年度营销传播目标体系定义报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 定义营销传播目标 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 定义营销传播目标

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 整合营销传播工作流 |
| 三级Skill | 定义营销传播目标 |
| 场景 | 棉朵BloomBaby {PLAN_YEAR}年度营销传播目标体系：GMV拆解、漏斗反推、容量下调、新客CAC、审批分级 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：营销传播目标体系定义、GMV自下而上拆解、漏斗KPI反推（AOV/CVR/会话）、容量校验与目标下调、新客与CAC目标设定、审批分级输出。
- ability_pick=[0,1,2,3,4,5]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 目标年度：{PLAN_YEAR}；审批基准日：{PLAN_DATE.isoformat()}。
- 拆解粒度：6渠道×4季度=24条记录。
- 漏斗公式：订单=会话×CVR；GMV=订单×AOV；提报与反推差异绝对值>0.01元为不自洽。
- 容量规则：目标会话=min(计划会话,容量会话上限)，容量不足导致目标被迫下调。
- CAC规则：费用先随容量会话折算，再按新客目标计算CAC；红线45.00元/新客。
- 审批规则：最终GMV≥800万元、容量下调≥100万元、漏斗不自洽或CAC超红线任一命中即L3品牌营销委员会。

## 与同波题目的实质区隔

本题是“定义营销传播目标”P1题，不进入传播方案制定、预算分配、内容一致性核验或增量效果评估。与方案题相比，本题只定义目标体系和审批级别；与预算题相比，本题只做拉新费用红线校正，不做渠道预算分配；与一致性题相比，本题不核验内容事实和合规表达。

## 关键数字（stats.json实算）

- GMV：提报{TOTAL['declared_gmv']:.2f}元、漏斗{TOTAL['funnel_gmv']:.2f}元、最终{TOTAL['final_gmv']:.2f}元；总下调{TOTAL['total_down']:.2f}元，拆解勾稽差{CLOSURE_DIFFS['gmv_bridge']:.2f}。
- 增长：基准{BASELINE_GMV:.2f}元，最终目标增长{pct6(GROWTH_RATE)}。
- 漏斗：计划会话{TOTAL['planned_sessions']:,}、目标会话{TOTAL['target_sessions']:,}、目标订单{TOTAL['final_orders']:,}、综合CVR{pct6(OVERALL_CVR)}、综合AOV{BLENDED_AOV:.2f}元。
- 节奏：{QUARTER_GMV_TEXT}；Q4占比{Q4_SHARE}。渠道增速：{CHANNEL_GROWTH_TEXT}。
- 容量：容量不足{len(CAPACITY_HIT_ROWS)}行；损失会话{TOTAL['capacity_lost_sessions']:,}；下调GMV{TOTAL['capacity_down']:.2f}元；重大下调{len(MAJOR_DOWN_ROWS)}行。
- 边界：CH03/Q4漏斗差异{fun_case['funnel_gap']:.2f}元；CH04/Q3原始CAC{float(cac_case['raw_cac']):.2f}元、压降{cac_case['cac_budget_cut']:.2f}元；CH02/Q2容量下调{cap_case['capacity_down_gmv']:.2f}元。
- 新客CAC：新客{TOTAL['new_customers']:,}；输入费用{TOTAL['input_spend']:.2f}元、容量折算{TOTAL['scaled_spend']:.2f}元、最终{TOTAL['final_spend']:.2f}元；加权CAC{WEIGHTED_FINAL_CAC:.2f}元。
- 审批：L1 {APPROVAL_CNT['L1渠道运营负责人']}行、L2 {APPROVAL_CNT['L2市场部经理']}行、L3 {APPROVAL_CNT['L3品牌营销委员会']}行，合计{sum(APPROVAL_CNT.values())}行。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_年度目标口径与审批规则.xlsx、附件02_渠道年度经营基线.xlsx、附件03_自下而上GMV拆解底稿.xlsx、附件04_漏斗KPI与新客CAC台账.xlsx、附件05_容量约束与审批判例矩阵.xlsx
- deliverables/：年度营销传播目标体系定义报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"plan_year":PLAN_YEAR,"base_year":BASE_YEAR,"plan_date":PLAN_DATE.isoformat(),
 "cac_redline":float(CAC_REDLINE),"funnel_tolerance":float(FUNNEL_TOL),"l3_gmv_threshold":float(L3_GMV),"l3_capacity_down_threshold":float(L3_CAPACITY_DOWN),
 "closure_differences":CLOSURE_DIFFS,
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","final_gmv":stats["final_gmv_total"],"capacity_down":stats["capacity_down_total"],"new_customers":stats["new_customers_total"],"weighted_final_cac":stats["weighted_final_cac"],"approval_counts":stats["approval_counts"]},ensure_ascii=False))
