#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037534776430377 成熟期商品年度目标重设（生命周期阶段迁移判定+阶段化目标设定+品类集团校验调平+渠道与Q4分解）。"""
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

TID = "7709037534776430377"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
ASOF = date(2025, 12, 31)          # 阶段迁移判定基准日
FY_BASE = 2025                     # 目标基年（2025实际）
FY_TARGET = 2026                   # 目标年度（2026目标）
MATURE_MONTHS = 12                 # M1 上市满12个月
GROWTH_SLOW = Decimal("0.15")      # M2 近两季同比增速均低于15%
REP_MIN = Decimal("0.25")          # M3 复购率下限25%
MARGIN_MIN = Decimal("0.20")       # M4 毛利率下限20%
G_CLAMP_LO, G_CLAMP_HI = Decimal("-0.03"), Decimal("0.08")   # 成熟期增速钳制[-3%,+8%]
REP_TARGET, RET_TARGET, MARGIN_FLOOR = Decimal("0.30"), Decimal("0.40"), Decimal("0.25")
CAT_BAND = Decimal("0.10")         # 品类/单品调平幅度上限±10%
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"
def pct6d(x): return f"{float(D(x))*100:.6f}%"

# ---------- 基础数据 ----------
CATS = {
 "A1": ("奶粉与辅食", "A"),
 "A2": ("纸尿裤与湿巾", "A"),
 "B1": ("婴童服饰", "B"),
 "B2": ("母婴护理与玩具", "B"),
}
GROUP_NAME = {"A": "喂养与纸品集团", "B": "服饰与护理集团"}
# SKU: id, name, cat, launch, 2025Q1~Q4 GMV, 2024Q3, 2024Q4, 复购率, 保有率, 毛利率, 草稿增速
SKU_ROWS = [
 ("S01","云朵羊奶粉3段·500g","A1",date(2024,6,15), 6200000,6800000,7100000,8600000, 6800000,8200000, 0.33,0.44,0.31,0.09),
 ("S02","暖阳米粉·1段","A1",date(2023,3,10), 4100000,4500000,4700000,5600000, 4500000,5400000, 0.30,0.41,0.29,0.07),
 ("S03","有机燕麦辅食·250g","A1",date(2024,12,15), 2800000,3000000,3200000,3900000, 3000000,3700000, 0.26,0.38,0.27,0.06),
 ("S04","云睡纸尿裤·XL码","A2",date(2023,8,20), 5300000,5600000,5900000,7200000, 5600000,6900000, 0.36,0.46,0.25,0.08),
 ("S05","柔护湿巾·80抽","A2",date(2024,2,14), 3600000,3800000,4000000,4800000, 3800000,4600000, 0.34,0.43,0.24,0.11),
 ("S06","夜用纸尿裤·L码","A2",date(2023,11,30), 4900000,5100000,5400000,5980000, 5200000,5200000, 0.31,0.40,0.26,0.05),
 ("S07","纯棉连体衣·0-3月","B1",date(2024,4,1), 2200000,2500000,2700000,3300000, 2500000,3000000, 0.27,0.33,0.44,0.10),
 ("S08","新生儿包被·纯棉","B1",date(2023,9,15), 1900000,2100000,2300000,2800000, 2200000,2700000, 0.26,0.31,0.42,0.08),
 ("S09","四季婴儿袜·3双装","B1",date(2025,1,20), 1200000,1400000,1500000,1900000, 1400000,1800000, 0.26,0.28,0.46,0.12),
 ("S10","婴儿润肤乳·200ml","B2",date(2024,1,20), 2600000,2800000,3000000,3600000, 2800000,3400000, 0.25,0.36,0.39,0.06),
 ("S11","防胀气奶瓶·240ml","B2",date(2023,6,10), 3400000,3600000,3900000,4700000, 3700000,4500000, 0.29,0.40,0.35,0.13),
 ("S12","积木益智玩具·120粒","B2",date(2024,3,5), 1500000,1700000,1800000,2300000, 1700000,2200000, 0.27,0.37,0.33,0.09),
]
# 品类下达目标（集团/品类管理层下达，元）
CAT_ASSIGNED = {"A1":D("66000000"),"A2":D("48500000"),"B1":D("22000000"),"B2":D("36800000")}
# 渠道权重（按品类）：官方商城/微信小程序/分销团购/直播内容
CH_SHARES = {
 "A1":[D("0.50"),D("0.30"),D("0.15"),D("0.05")],
 "A2":[D("0.45"),D("0.30"),D("0.20"),D("0.05")],
 "B1":[D("0.40"),D("0.25"),D("0.25"),D("0.10")],
 "B2":[D("0.55"),D("0.30"),D("0.10"),D("0.05")],
}
CH_NAMES = ["官方商城","微信小程序","分销团购","直播内容"]
Q_WEIGHTS = [D("0.22"),D("0.24"),D("0.24"),D("0.30")]      # Q1~Q4 季度权重（Q4含双11/双12/年货节）
Q_NAMES = ["Q1","Q2","Q3","Q4"]
Q4_MONTH_W = [D("0.30"),D("0.38"),D("0.32")]               # Q4内10/11/12月权重
Q4_MONTH_NAMES = ["10月","11月","12月"]

def months_listed(launch, asof=ASOF):
    m = (asof.year-launch.year)*12 + (asof.month-launch.month)
    if asof.day < launch.day: m -= 1
    return m

# ---------- SKU 主数据与阶段迁移判定 ----------
SKUS = {}
for row in SKU_ROWS:
    (sid,name,cat,launch,q1,q2,q3,q4,q3p,q4p,rep,ret,mg,dr) = row
    gmv = D(q1)+D(q2)+D(q3)+D(q4)
    yoy3 = D(q3)/D(q3p) - 1
    yoy4 = D(q4)/D(q4p) - 1
    mo = months_listed(launch)
    rep,ret,mg,dr = D(str(rep)),D(str(ret)),D(str(mg)),D(str(dr))
    crit = {
        "M1": mo >= MATURE_MONTHS,
        "M2": yoy3 < GROWTH_SLOW and yoy4 < GROWTH_SLOW,
        "M3": rep >= REP_MIN,
        "M4": mg >= MARGIN_MIN,
    }
    pass_n = sum(1 for v in crit.values() if v)
    stage = "成熟期" if pass_n == 4 else "成长期"
    fails = [k for k,v in crit.items() if not v]
    SKUS[sid] = dict(id=sid,name=name,cat=cat,grp=CATS[cat][1],launch=launch,
        q=[D(q1),D(q2),D(q3),D(q4)],q3p=D(q3p),q4p=D(q4p),yoy3=yoy3,yoy4=yoy4,
        months=mo,rep=rep,ret=ret,margin=mg,draft=dr,gmv=gmv,
        crit=crit,pass_n=pass_n,stage=stage,fails=fails)
MATURE = [s for s in SKUS.values() if s["stage"]=="成熟期"]
GROWING = [s for s in SKUS.values() if s["stage"]=="成长期"]
assert len(SKUS)==12 and len(MATURE)==10 and len(GROWING)==2
assert {s["id"] for s in GROWING} == {"S06","S09"}
# 边界判例断言
assert SKUS["S03"]["months"]==12 and SKUS["S03"]["crit"]["M1"]
assert abs(SKUS["S06"]["yoy4"]-D("0.15"))<D("0.000001") and not SKUS["S06"]["crit"]["M2"]
assert SKUS["S10"]["rep"]==REP_MIN and SKUS["S10"]["crit"]["M3"]
assert SKUS["S09"]["months"]==11 and not SKUS["S09"]["crit"]["M1"]

# ---------- 阶段化目标设定（增速钳制+测算目标） ----------
for s in MATURE:
    s["clamped"] = min(G_CLAMP_HI, max(G_CLAMP_LO, s["draft"]))
    s["clamp_act"] = "上限钳制" if s["draft"]>G_CLAMP_HI else ("下限钳制" if s["draft"]<G_CLAMP_LO else "未钳制")
    s["pre"] = money(s["gmv"]*(1+s["clamped"]))
    s["rep_ok"]=s["rep"]>=REP_TARGET; s["ret_ok"]=s["ret"]>=RET_TARGET
    s["margin_target"]=max(s["margin"],MARGIN_FLOOR); s["margin_ok"]=s["margin"]>=MARGIN_FLOOR
    s["gp_target"]=money(s["pre"]*s["margin_target"])
CLAMPED_N = sum(1 for s in MATURE if s["clamp_act"]!="未钳制")
BOUND_DRAFT = sum(1 for s in MATURE if s["draft"]==G_CLAMP_HI)
assert CLAMPED_N==5 and BOUND_DRAFT==2

# ---------- 品类集团校验调平 ----------
CAT_ORDER = ["A1","A2","B1","B2"]
CAT_MEASURED = {c:sum(s["pre"] for s in MATURE if s["cat"]==c) for c in CAT_ORDER}
CAT_RATE = {c:(CAT_ASSIGNED[c]-CAT_MEASURED[c])/CAT_MEASURED[c] for c in CAT_ORDER}
CAT_FEAS = {c:abs(CAT_RATE[c])<=CAT_BAND for c in CAT_ORDER}
assert CAT_FEAS=={"A1":True,"A2":False,"B1":True,"B2":True}
assert abs(CAT_RATE["A2"]-D("0.1171"))<D("0.001")
# 调平后目标（实算，勾稽闭合）
FINAL = {}
for c in CAT_ORDER:
    members=[s for s in MATURE if s["cat"]==c]
    if not CAT_FEAS[c]:
        for s in members: FINAL[s["id"]]=s["pre"]
        continue
    meas=CAT_MEASURED[c]; ass=CAT_ASSIGNED[c]; delta=ass-meas
    absorber=max(members,key=lambda s:s["pre"])
    for s in members:
        if s["id"]==absorber["id"]: continue
        alloc=money(delta*s["pre"]/meas)
        FINAL[s["id"]]=money(s["pre"]+alloc)
    FINAL[absorber["id"]]=money(ass-sum(FINAL[s["id"]] for s in members if s["id"]!=absorber["id"]))
for s in MATURE: s["final"]=FINAL[s["id"]]
CAT_FINAL = {c:sum(FINAL[s["id"]] for s in MATURE if s["cat"]==c) for c in CAT_ORDER}
assert CAT_FINAL["A1"]==CAT_ASSIGNED["A1"] and CAT_FINAL["B1"]==CAT_ASSIGNED["B1"] and CAT_FINAL["B2"]==CAT_ASSIGNED["B2"]
assert CAT_FINAL["A2"]==CAT_MEASURED["A2"]
GROUPS = {"A":["A1","A2"],"B":["B1","B2"]}
GRP_ASSIGNED={g:sum(CAT_ASSIGNED[c] for c in cs) for g,cs in GROUPS.items()}
GRP_MEASURED={g:sum(CAT_MEASURED[c] for c in cs) for g,cs in GROUPS.items()}
GRP_FINAL={g:sum(CAT_FINAL[c] for c in cs) for g,cs in GROUPS.items()}
COMPANY_ASSIGNED=sum(CAT_ASSIGNED.values()); COMPANY_MEASURED=sum(CAT_MEASURED.values()); COMPANY_FINAL=sum(CAT_FINAL.values())
COMPANY_GAP=COMPANY_ASSIGNED-COMPANY_FINAL
assert COMPANY_FINAL==D("168216000.00") and COMPANY_GAP==D("5084000.00")
for s in MATURE: s["adj"]=s["final"]-s["pre"]; s["adj_rate"]=s["adj"]/s["pre"]

# ---------- 渠道与季度分解 ----------
for s in MATURE:
    cat=s["cat"]; f=s["final"]; sh=CH_SHARES[cat]
    ch=[money(f*x) for x in sh[:3]]; ch.append(money(f-sum(ch)))
    s["ch"]=ch
    q=[money(f*x) for x in Q_WEIGHTS[:3]]; q.append(money(f-sum(q)))
    s["q"]=q
    m=[money(q[3]*x) for x in Q4_MONTH_W[:2]]; m.append(money(q[3]-sum(m)))
    s["q4m"]=m
CH_TOTAL=[sum(s["ch"][i] for s in MATURE) for i in range(4)]
Q_TOTAL=[sum(s["q"][i] for s in MATURE) for i in range(4)]
Q4M_TOTAL=[sum(s["q4m"][i] for s in MATURE) for i in range(3)]
assert sum(CH_TOTAL)==COMPANY_FINAL and sum(Q_TOTAL)==COMPANY_FINAL and sum(Q4M_TOTAL)==Q_TOTAL[3]
for s in MATURE:
    assert sum(s["ch"])==s["final"] and sum(s["q"])==s["final"] and sum(s["q4m"])==s["q"][3]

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
        try:
            got=eval_excel_formula(formula,wb,cache,current_sheet=sheet)
        except Exception as e:
            raise RuntimeError(f"formula eval failed {sheet}!{coord} {formula}: {e}")
        expected=EXPECT[(sheet,coord)]
        if isinstance(got,str) or isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-7: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error

# ---------- attachments（只含输入与规则，不含结果数字） ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"目标重设任务书",f"{ENTITY} · 成熟期商品年度目标重设任务书",["项目","内容"],[
 ["重设主体",f"{COMPANY}（平台品牌：{ENTITY}）"],["目标年度","FY2026（目标基年FY2025实际）"],["判定基准日","2025-12-31"],
 ["对象范围","12个核心爆款SKU；先做生命周期阶段迁移判定，仅成熟期SKU进入目标重设"],["输出","成熟期商品年度目标重设报告.xlsx"],
 ["任务链路","阶段迁移判定→增速钳制→阶段化目标设定→品类集团校验调平→渠道与Q4分解→勾稽闭合"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112])
sheet_table(wb,"迁移判定规则",f"{ENTITY} · 生命周期阶段迁移判定规则",["判据","名称","执行口径"],[
 ["M1","上市月数",f"上市满{MATURE_MONTHS}个月（按判定基准日完整月数，含起算月）"],
 ["M2","增速放缓",f"2025Q3与2025Q4同比增速均低于{pct6d(GROWTH_SLOW)}（严格小于，等于阈值不通过）"],
 ["M3","复购达标",f"复购率≥{pct6d(REP_MIN)}"],
 ["M4","毛利达标",f"毛利率≥{pct6d(MARGIN_MIN)}"],
 ["阶段结论","四判据全过为成熟期","任一未过为成长期，本轮目标重设不覆盖，转入成长阶段目标流程"]],[12,20,100])
sheet_table(wb,"目标设定规则",f"{ENTITY} · 阶段化目标设定规则",["规则","口径","取值"],[
 ["增速钳制","草稿增速超出区间按边界钳制，钳制动作留痕","下限-3.000000%/上限+8.000000%"],
 ["测算目标","2025全年GMV×(1+钳制后增速)","金额Decimal+ROUND_HALF_UP两位"],
 ["复购率目标","成熟期阶段基准",pct6d(REP_TARGET)],
 ["保有率目标","成熟期阶段基准",pct6d(RET_TARGET)],
 ["毛利率下限","结构优化下限，低于下限按下限计目标毛利额",pct6d(MARGIN_FLOOR)],
 ["目标毛利额","测算目标×max(当前毛利率,毛利率下限)","结构优化导向"]],[24,70,30])
sheet_table(wb,"调平与分解规则",f"{ENTITY} · 校验调平与分解规则",["规则","口径","约束"],[
 ["品类调平幅度","|品类下达-品类测算合计|/品类测算合计","≤10.000000%，超出挂起上报集团复核"],
 ["单品调平幅度","|调平后目标-测算目标|/测算目标","≤10.000000%"],
 ["调平分摊","可调平品类内按测算目标占比分摊差额，最大测算目标SKU吸收尾差","品类合计=下达目标，勾稽差0"],
 ["渠道权重","按品类给定四渠道份额","渠道合计=调平后目标"],
 ["季度权重","Q1~Q4为22%/24%/24%/30%，Q4含双11双12年货节","季度合计=调平后目标，不均衡分解"],
 ["Q4月度","Q4内10/11/12月为30%/38%/32%","月度合计=Q4目标"]],[22,80,48])
wb.save(os.path.join(ATT,"附件01_目标重设任务书与规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
hdr=["SKU编号","商品名称","品类","集团","上市日期","2025Q1 GMV","2025Q2 GMV","2025Q3 GMV","2025Q4 GMV","2024Q3 GMV","2024Q4 GMV","复购率","保有率","毛利率","草稿增速"]
rows=[]
for s in SKU_ROWS:
    sid,name,cat,launch,q1,q2,q3,q4,q3p,q4p,rep,ret,mg,dr=s
    rows.append([sid,name,CATS[cat][0],GROUP_NAME[CATS[cat][1]],launch,float(D(q1)),float(D(q2)),float(D(q3)),float(D(q4)),float(D(q3p)),float(D(q4p)),float(D(str(rep))),float(D(str(ret))),float(D(str(mg))),float(D(str(dr)))])
sheet_table(wb,"SKU经营底表",f"{ENTITY} · 12个核心爆款SKU经营底表",hdr,rows,
 [10,26,10,16,12,14,14,14,14,14,14,10,10,10,10],{5:"yyyy-mm-dd",6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:NUM2,11:NUM2,12:PCT6,13:PCT6,14:PCT6,15:PCT6},
 ["GMV单位为元；复购率/保有率/毛利率/草稿增速为小数口径（0.33=33%）；草稿增速为品类运营提交的年度增速草案，待规则钳制。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 字段口径",["字段","说明"],[
 ["上市日期","商品首次上架销售日期，按平台商品主数据取值"],["2025Q1~Q4 GMV","目标基年四个季度实际成交GMV，元"],
 ["2024Q3/Q4 GMV","同比增速计算基期，元"],["复购率","复购客户数/成交客户数，年度口径"],
 ["保有率","期初客户在期末仍活跃占比，年度口径"],["毛利率","(GMV-成本)/GMV，年度口径"],
 ["草稿增速","品类运营提交的FY2026 GMV增速草案，未经规则钳制"]],[20,110])
wb.save(os.path.join(ATT,"附件02_SKU生命周期与经营底表.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"品类目标下达",f"{ENTITY} · FY2026品类目标下达",["品类","品类名称","所属集团","下达目标(GMV,元)","下达依据"],
 [[c,CATS[c][0],GROUP_NAME[CATS[c][1]],float(CAT_ASSIGNED[c]),"集团年度经营计划分解"] for c in CAT_ORDER],
 [8,18,20,20,40],{4:NUM2})
sheet_table(wb,"集团目标下达",f"{ENTITY} · FY2026集团目标下达",["集团","集团名称","下达目标(GMV,元)","下达依据"],
 [[g,GROUP_NAME[g],float(sum(CAT_ASSIGNED[c] for c in cs)),"集团年度经营计划"] for g,cs in GROUPS.items()],
 [8,20,20,50],{3:NUM2},
 ["公司FY2026 GMV目标合计=173300000.00元，由四个品类下达目标加总；集团目标=其下品类之和。"])
wb.save(os.path.join(ATT,"附件03_品类与集团目标下达.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
ch_rows=[]
for c in CAT_ORDER:
    ch_rows.append([CATS[c][0],CATS[c][1]]+[float(x) for x in CH_SHARES[c]])
sheet_table(wb,"渠道权重",f"{ENTITY} · 分品类渠道权重",["品类","渠道"]+CH_NAMES,ch_rows,
 [16,10,14,14,14,14],{3:PCT6,4:PCT6,5:PCT6,6:PCT6},
 ["四渠道权重合计=100%；直播内容含直播带货与短视频种草转化。"])
q_rows=[[CATS[c][0]]+ [float(x) for x in Q_WEIGHTS] for c in CAT_ORDER]
sheet_table(wb,"季度权重",f"{ENTITY} · 季度与Q4月度权重",["口径","Q1","Q2","Q3","Q4"],
 [["全公司统一季节权重"]+[float(x) for x in Q_WEIGHTS],
  ["Q4内月度拆分(10/11/12月)",float(Q4_MONTH_W[0]),float(Q4_MONTH_W[1]),float(Q4_MONTH_W[2]),1.0]],
 [30,12,12,12,12],{2:PCT6,3:PCT6,4:PCT6,5:PCT6},
 ["Q4权重30%为四季度最高，含双11、双12与年货节季节性；Q4月度10/11/12月为30%/38%/32%，11月双11峰值最高。"])
wb.save(os.path.join(ATT,"附件04_渠道与季度权重.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"勾稽口径",f"{ENTITY} · 校验与勾稽口径",["项目","口径","闭合要求"],[
 ["计数闭合","12个SKU全部完成迁移判定","成熟期与成长期户数之和=12"],
 ["判据闭合","每SKU四判据M1~M4","通过项数+未通过项数=4"],
 ["品类调平","可调平品类SKU合计=品类下达目标","各可调平品类勾稽差=0"],
 ["挂起品类","超幅度品类保留测算目标并上报集团复核","复核差额=下达目标-测算合计，须显式列示"],
 ["集团公司","集团=其下品类调平后合计之和","集团/公司勾稽差=0"],
 ["渠道分解","每SKU四渠道合计=调平后目标","渠道勾稽差=0"],
 ["季度分解","每SKU Q1~Q4合计=调平后目标","Q4权重30%不均衡分解"],
 ["Q4月度","每SKU 10/11/12月合计=Q4目标","月度勾稽差=0"],
 ["精度","金额Decimal+ROUND_HALF_UP两位","百分比0.000000%六位小数"]],[22,70,56])
sheet_table(wb,"边界判例口径",f"{ENTITY} · 边界判例处理口径",["判例类型","规则口径","处理方式"],[
 ["阶段迁移临界","上市月数、复购率按≥阈值判定；同比增速按严格小于阈值判定","恰在阈值按规则方向判定并在判定表留痕"],
 ["增速钳制边界","草稿增速恰在钳制区间边界时不触发钳制","钳制动作如实标注：上限钳制/下限钳制/未钳制"],
 ["调平幅度约束","品类与单品调平幅度均以测算合计/测算目标为分母","超±10%挂起不自动调平，上报集团复核"],
 ["Q4分解不均衡","Q4权重高于其他季度，Q4内月度权重不均","一律按权重表分解，不做均分或线性摊销"]],[22,44,72])
wb.save(os.path.join(ATT,"附件05_校验与勾稽口径.xlsx"))

# ---------- deliverable ----------
MORDER = [s for s in MATURE]                      # 成熟期SKU，保持SKU_ROWS顺序
S1ROW = {row[0]: i+4 for i,row in enumerate(SKU_ROWS)}
S234ROW = {s["id"]: i+4 for i,s in enumerate(MORDER)}
CAT_MEMBER_ROWS = {"A1":[4,5,6],"A2":[7,8],"B1":[9,10],"B2":[11,12,13]}
CAT_SUM_ROW = {"A1":17,"A2":18,"B1":19,"B2":20}
ABSORBER = {"A1":4,"B1":9,"B2":12}                # 各可调平品类最大测算目标SKU行（吸收尾差）
GRP_ROW = {"A":24,"B":25}

# Sheet1 阶段迁移判定
wb=openpyxl.Workbook(); ws=wb.active; ws.title="阶段迁移判定"
h1=["SKU编号","商品名称","品类","集团","上市日期","上市月数","2025Q1 GMV","2025Q2 GMV","2025Q3 GMV","2025Q4 GMV","2024Q3 GMV","2024Q4 GMV","Q3同比","Q4同比","复购率","保有率","毛利率","草稿增速","M1上市≥12月","M2增速放缓","M3复购≥25%","M4毛利≥20%","通过项数","阶段结论","未通过判据"]
ws.cell(1,1,f"{ENTITY} · 生命周期阶段迁移判定（基准日{ASOF.isoformat()}）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(h1))
for j,h in enumerate(h1,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
for i,row in enumerate(SKU_ROWS,4):
    sid,name,cat,launch,q1,q2,q3,q4,q3p,q4p,rep,ret,mg,dr=row; s=SKUS[sid]
    yoy3x=xl_round((float(q3)-float(q3p))/float(q3p),6); yoy4x=xl_round((float(q4)-float(q4p))/float(q4p),6)
    vals=[sid,name,CATS[cat][0],GROUP_NAME[CATS[cat][1]],launch,s["months"],
      float(D(q1)),float(D(q2)),float(D(q3)),float(D(q4)),float(D(q3p)),float(D(q4p)),
      (f"=ROUND((I{i}-K{i})/K{i},6)",yoy3x),
      (f"=ROUND((J{i}-L{i})/L{i},6)",yoy4x),
      float(s["rep"]),float(s["ret"]),float(s["margin"]),float(s["draft"]),
      (f'=IF(F{i}>=12,"通过","未通过")',"通过" if s["crit"]["M1"] else "未通过"),
      (f'=IF(AND(M{i}<0.15,N{i}<0.15),"通过","未通过")',"通过" if s["crit"]["M2"] else "未通过"),
      (f'=IF(O{i}>=0.25,"通过","未通过")',"通过" if s["crit"]["M3"] else "未通过"),
      (f'=IF(Q{i}>=0.20,"通过","未通过")',"通过" if s["crit"]["M4"] else "未通过"),
      (f"=COUNTIF(S{i}:V{i},\"通过\")",s["pass_n"]),
      (f'=IF(W{i}=4,"成熟期","成长期")',s["stage"]),
      (f'=IF(W{i}=4,"全部通过","")&IF(S{i}="未通过","M1;","")&IF(T{i}="未通过","M2;","")&IF(U{i}="未通过","M3;","")&IF(V{i}="未通过","M4;","")',
       "全部通过" if not s["fails"] else "".join(f+";" for f in s["fails"]))]
    fmts={5:"yyyy-mm-dd",6:INT,7:NUM2,8:NUM2,9:NUM2,10:NUM2,11:NUM2,12:NUM2,13:PCT6,14:PCT6,15:PCT6,16:PCT6,17:PCT6,18:PCT6,23:INT}
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=fmts.get(j))
autowidth(ws,[10,26,10,16,12,10,14,14,14,14,14,14,10,10,10,10,10,10,12,12,12,12,10,12,16]); wrap_all(ws,1); ws.freeze_panes="A4"

# Sheet2 阶段化目标设定
ws=wb.create_sheet("阶段化目标设定")
h2=["SKU编号","商品名称","品类","集团","2025全年GMV","草稿增速","钳制后增速","钳制动作","测算目标","复购率当前","复购率目标","复购达标","保有率当前","保有率目标","保有达标","毛利率当前","毛利率下限","毛利达标","目标毛利额"]
ws.cell(1,1,f"{ENTITY} · 成熟期阶段化目标设定（增速钳制[-3%,+8%]）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(h2))
for j,h in enumerate(h2,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
for i,s in enumerate(MORDER,4):
    r1=S1ROW[s["id"]]
    vals=[s["id"],s["name"],CATS[s["cat"]][0],GROUP_NAME[s["grp"]],
      (f"=SUM('阶段迁移判定'!G{r1}:J{r1})",float(s["gmv"])),
      float(s["draft"]),
      (f"=MAX(-0.03,MIN(0.08,F{i}))",float(s["clamped"])),
      (f'=IF(F{i}>0.08,"上限钳制",IF(F{i}<-0.03,"下限钳制","未钳制"))',s["clamp_act"]),
      (f"=ROUND(E{i}*(1+G{i}),2)",float(s["pre"])),
      float(s["rep"]),float(REP_TARGET),(f'=IF(J{i}>=K{i},"达标","未达标")',"达标" if s["rep_ok"] else "未达标"),
      float(s["ret"]),float(RET_TARGET),(f'=IF(M{i}>=N{i},"达标","未达标")',"达标" if s["ret_ok"] else "未达标"),
      float(s["margin"]),float(MARGIN_FLOOR),(f'=IF(P{i}>=Q{i},"达标","未达标")',"达标" if s["margin_ok"] else "未达标"),
      (f"=ROUND(I{i}*MAX(P{i},Q{i}),2)",float(s["gp_target"]))]
    fmts={5:NUM2,6:PCT6,7:PCT6,9:NUM2,10:PCT6,11:PCT6,13:PCT6,14:PCT6,16:PCT6,17:PCT6,19:NUM2}
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=fmts.get(j))
put(ws,15,1,"合计",bold=True); put(ws,15,5,("=SUM(E4:E13)",float(sum(s['gmv'] for s in MORDER))),fmt=NUM2,bold=True); put(ws,15,9,("=SUM(I4:I13)",float(sum(s['pre'] for s in MORDER))),fmt=NUM2,bold=True); put(ws,15,19,("=SUM(S4:S13)",float(sum(s['gp_target'] for s in MORDER))),fmt=NUM2,bold=True)
autowidth(ws,[10,26,10,10,16,10,10,10,16,10,10,10,10,10,10,10,10,10,16]); wrap_all(ws,1); ws.freeze_panes="A4"

# Sheet3 品类集团校验调平
ws=wb.create_sheet("品类集团校验调平")
h3=["SKU编号","商品名称","品类","集团","测算目标","调平分摊额","调平后目标","SKU调平幅度","调平状态"]
ws.cell(1,1,f"{ENTITY} · 品类集团校验调平（幅度约束±{pct6d(CAT_BAND)}）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(h3))
for j,h in enumerate(h3,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
for i,s in enumerate(MORDER,4):
    cr=CAT_SUM_ROW[s["cat"]]
    if not CAT_FEAS[s["cat"]]:
        gformula=f"=E{i}"; gexp=float(s["pre"])
    elif i==ABSORBER[s["cat"]]:
        others=[r for r in CAT_MEMBER_ROWS[s["cat"]] if r!=i]
        gformula=f"=D{cr}-" + "-".join(f"G{r}" for r in others); gexp=float(s["final"])
    else:
        gformula=f"=E{i}+ROUND((D{cr}-C{cr})*E{i}/C{cr},2)"; gexp=float(s["final"])
    vals=[s["id"],s["name"],CATS[s["cat"]][0],GROUP_NAME[s["grp"]],
      (f"='阶段化目标设定'!I{i}",float(s["pre"])),
      (f"=G{i}-E{i}",float(s["adj"])),
      (gformula,gexp),
      (f"=(G{i}-E{i})/E{i}",float(s["adj_rate"])),
      (f'=IF(F{cr}="超幅度挂起","挂起保持测算","已调平")',"挂起保持测算" if not CAT_FEAS[s["cat"]] else "已调平")]
    fmts={5:NUM2,6:NUM2,7:NUM2,8:PCT6}
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=fmts.get(j))
put(ws,15,1,"品类汇总",bold=True); ws.merge_cells("A15:H15")
h3b=["品类","所属集团","测算合计","下达目标","调平幅度","调平判定","调平后合计","复核差额"]
for j,h in enumerate(h3b,1): put(ws,16,j,h,bold=True,fill=HDR)
for c in CAT_ORDER:
    cr=CAT_SUM_ROW[c]; rows=CAT_MEMBER_ROWS[c]
    vals=[CATS[c][0],GROUP_NAME[CATS[c][1]],
      (f"=SUM(E{rows[0]}:E{rows[-1]})",float(CAT_MEASURED[c])),
      float(CAT_ASSIGNED[c]),
      (f"=ROUND((D{cr}-C{cr})/C{cr},6)",xl_round(float(CAT_RATE[c]),6)),
      (f'=IF(ABS(E{cr})>{float(CAT_BAND)},"超幅度挂起","可调平")',"超幅度挂起" if not CAT_FEAS[c] else "可调平"),
      (f"=SUM(G{rows[0]}:G{rows[-1]})",float(CAT_FINAL[c])),
      (f"=D{cr}-G{cr}",float(CAT_ASSIGNED[c]-CAT_FINAL[c]))]
    for j,v in enumerate(vals,1): put(ws,cr,j,v,fmt=NUM2 if j in (3,4,7,8) else PCT6 if j==5 else None)
put(ws,22,1,"集团汇总",bold=True); ws.merge_cells("A22:F22")
h3c=["集团","下达目标","测算合计","调平幅度","调平后合计","复核差额"]
for j,h in enumerate(h3c,1): put(ws,23,j,h,bold=True,fill=HDR)
for g,cs in GROUPS.items():
    gr=GRP_ROW[g]; crows=[CAT_SUM_ROW[c] for c in cs]
    vals=[GROUP_NAME[g],
      (f"=SUM(D{crows[0]}:D{crows[-1]})",float(GRP_ASSIGNED[g])),
      (f"=SUM(C{crows[0]}:C{crows[-1]})",float(GRP_MEASURED[g])),
      (f"=ROUND((B{gr}-C{gr})/C{gr},6)",xl_round(float((GRP_ASSIGNED[g]-GRP_MEASURED[g])/GRP_MEASURED[g]),6)),
      (f"=SUM(G{crows[0]}:G{crows[-1]})",float(GRP_FINAL[g])),
      (f"=B{gr}-E{gr}",float(GRP_ASSIGNED[g]-GRP_FINAL[g]))]
    for j,v in enumerate(vals,1): put(ws,gr,j,v,fmt=NUM2 if j in (2,3,5,6) else PCT6 if j==4 else None)
put(ws,27,1,"公司汇总",bold=True); ws.merge_cells("A27:F27")
comp_vals=["公司合计",
  (f"=SUM(B24:B25)",float(COMPANY_ASSIGNED)),
  (f"=SUM(C24:C25)",float(COMPANY_MEASURED)),
  (f"=ROUND((B28-C28)/C28,6)",xl_round(float((COMPANY_ASSIGNED-COMPANY_MEASURED)/COMPANY_MEASURED),6)),
  (f"=SUM(E24:E25)",float(COMPANY_FINAL)),
  (f"=B28-E28",float(COMPANY_GAP))]
for j,v in enumerate(comp_vals,1): put(ws,28,j,v,fmt=NUM2 if j in (2,3,5,6) else PCT6 if j==4 else None,bold=True)
autowidth(ws,[10,26,10,16,16,16,16,14,16]); wrap_all(ws,1); ws.freeze_panes="A4"

# Sheet4 渠道与季度分解
ws=wb.create_sheet("渠道与季度分解")
h4=["SKU编号","商品名称","品类","调平后目标","官方商城","微信小程序","分销团购","直播内容","渠道校验","Q1","Q2","Q3","Q4","季度校验","10月","11月","12月","月度校验"]
ws.cell(1,1,f"{ENTITY} · 目标向渠道与Q4分解").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(h4))
for j,h in enumerate(h4,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
for i,s in enumerate(MORDER,4):
    sh=CH_SHARES[s["cat"]]
    # 列位：D=调平后目标 E/F/G=前三渠道 H=直播(尾差) I=渠道校验 J/K/L=Q1~Q3 M=Q4(尾差) N=季度校验 O/P=10/11月 Q=12月(尾差) R=月度校验
    vals=[s["id"],s["name"],CATS[s["cat"]][0],
      (f"='品类集团校验调平'!G{i}",float(s["final"])),
      (f"=ROUND(D{i}*{float(sh[0])},2)",float(s["ch"][0])),
      (f"=ROUND(D{i}*{float(sh[1])},2)",float(s["ch"][1])),
      (f"=ROUND(D{i}*{float(sh[2])},2)",float(s["ch"][2])),
      (f"=D{i}-(E{i}+F{i}+G{i})",float(s["ch"][3])),
      (f"=ROUND(SUM(E{i}:H{i})-D{i},2)",0.0),
      (f"=ROUND(D{i}*{float(Q_WEIGHTS[0])},2)",float(s["q"][0])),
      (f"=ROUND(D{i}*{float(Q_WEIGHTS[1])},2)",float(s["q"][1])),
      (f"=ROUND(D{i}*{float(Q_WEIGHTS[2])},2)",float(s["q"][2])),
      (f"=D{i}-(J{i}+K{i}+L{i})",float(s["q"][3])),
      (f"=ROUND(SUM(J{i}:M{i})-D{i},2)",0.0),
      (f"=ROUND(M{i}*{float(Q4_MONTH_W[0])},2)",float(s["q4m"][0])),
      (f"=ROUND(M{i}*{float(Q4_MONTH_W[1])},2)",float(s["q4m"][1])),
      (f"=M{i}-(O{i}+P{i})",float(s["q4m"][2])),
      (f"=ROUND(SUM(O{i}:Q{i})-M{i},2)",0.0)]
    fmts={4:NUM2,5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:NUM2,11:NUM2,12:NUM2,13:NUM2,14:NUM2,15:NUM2,16:NUM2,17:NUM2,18:NUM2}
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=fmts.get(j))
put(ws,15,1,"渠道合计",bold=True)
for col,tot in zip("EFGH",CH_TOTAL): put(ws,15,"EFGH".index(col)+5,(f"=SUM({col}4:{col}13)",float(tot)),fmt=NUM2,bold=True)
put(ws,15,9,("=SUM(E15:H15)",float(COMPANY_FINAL)),fmt=NUM2,bold=True)
put(ws,16,1,"季度合计",bold=True)
for col,tot in zip("JKLM",Q_TOTAL): put(ws,16,"JKLM".index(col)+10,(f"=SUM({col}4:{col}13)",float(tot)),fmt=NUM2,bold=True)
put(ws,16,14,("=SUM(J16:M16)",float(COMPANY_FINAL)),fmt=NUM2,bold=True)
put(ws,17,1,"Q4月度合计",bold=True)
for col,tot in zip("OPQ",Q4M_TOTAL): put(ws,17,"OPQ".index(col)+15,(f"=SUM({col}4:{col}13)",float(tot)),fmt=NUM2,bold=True)
put(ws,17,18,("=SUM(O17:Q17)",float(Q_TOTAL[3])),fmt=NUM2,bold=True)
put(ws,19,1,"与公司调平后目标勾稽",bold=True); put(ws,19,5,(f"=ROUND(SUM(E15:H15)-'品类集团校验调平'!E28,2)",0.0),fmt=NUM2,bold=True); put(ws,19,14,(f"=ROUND(SUM(J16:M16)-'品类集团校验调平'!E28,2)",0.0),fmt=NUM2,bold=True)
autowidth(ws,[10,24,10,16,14,14,14,14,12,14,14,14,14,12,12,12,12,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# Sheet5 勾稽校验
ws=wb.create_sheet("勾稽校验")
ws.cell(1,1,f"{ENTITY} · 目标重设勾稽校验").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["校验项","左值","右值","差异","结果","口径说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
S1="'阶段迁移判定'"; S2="'阶段化目标设定'"; S3="'品类集团校验调平'"; S4="'渠道与季度分解'"
def _ck(name,left,right,note):
    # left/right: ('f',formula,expected) 或 ('v',value)
    return (name,left,right,note)
checks=[
 _ck("SKU迁移判定覆盖",("f",f"=COUNTA({S1}!A4:A15)",12.0),("v",12.0),"12个SKU全部完成四判据判定"),
 _ck("成熟期迁移数",("f",f'=COUNTIF({S1}!X4:X15,"成熟期")',10.0),("v",10.0),"四判据全过迁移成熟期"),
 _ck("成长期留观数",("f",f'=COUNTIF({S1}!X4:X15,"成长期")',2.0),("v",2.0),"任一判据未过留观成长期"),
 _ck("判据通过项合计",("f",f"=SUM({S1}!W4:W15)",float(sum(s["pass_n"] for s in SKUS.values()))),("v",float(sum(s["pass_n"] for s in SKUS.values()))),"10家×4+2家×3=46"),
 _ck("判据判定项合计",("f",f'=COUNTIF({S1}!S4:V15,"通过")+COUNTIF({S1}!S4:V15,"未通过")',48.0),("v",48.0),"12家×4判据=48"),
 _ck("测算目标合计",("f",f"=SUM({S3}!C17:C20)",float(COMPANY_MEASURED)),("f",f"={S3}!C28",float(COMPANY_MEASURED)),"四品类测算合计=公司测算合计"),
 _ck("可调平品类调平后合计",("f",f"={S3}!G17+{S3}!G19+{S3}!G20",float(CAT_FINAL["A1"]+CAT_FINAL["B1"]+CAT_FINAL["B2"])),("f",f"={S3}!D17+{S3}!D19+{S3}!D20",float(CAT_ASSIGNED["A1"]+CAT_ASSIGNED["B1"]+CAT_ASSIGNED["B2"])),"A1/B1/B2调平后=各自下达目标"),
 _ck("集团调平后合计",("f",f"=SUM({S3}!E24:E25)",float(COMPANY_FINAL)),("f",f"={S3}!E28",float(COMPANY_FINAL)),"两集团调平后=公司调平后"),
 _ck("渠道分解合计",("f",f"=SUM({S4}!E15:H15)",float(COMPANY_FINAL)),("f",f"={S3}!E28",float(COMPANY_FINAL)),"四渠道合计=公司调平后目标"),
 _ck("季度分解合计",("f",f"=SUM({S4}!J16:M16)",float(COMPANY_FINAL)),("f",f"={S3}!E28",float(COMPANY_FINAL)),"Q1~Q4合计=公司调平后目标"),
 _ck("Q4月度合计",("f",f"=SUM({S4}!O17:Q17)",float(Q_TOTAL[3])),("f",f"={S4}!M16",float(Q_TOTAL[3])),"10/11/12月合计=Q4目标"),
]
for i,(name,left,right,note) in enumerate(checks,4):
    put(ws,i,1,name)
    for col,spec in ((2,left),(3,right)):
        if spec[0]=="f": put(ws,i,col,(spec[1],spec[2]),fmt=NUM2 if abs(float(spec[2]))>=1000 else INT)
        else: put(ws,i,col,spec[1],fmt=NUM2 if abs(float(spec[1]))>=1000 else INT)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0.0),fmt=NUM2)
    put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过"))
    put(ws,i,6,note)
put(ws,16,1,"复核事项（预期非零）",bold=True); ws.merge_cells("A16:F16")
put(ws,17,1,"A2品类复核差额"); put(ws,17,2,(f"={S3}!H18",float(CAT_ASSIGNED["A2"]-CAT_FINAL["A2"])),fmt=NUM2); put(ws,17,3,(f"={S3}!D18-{S3}!C18",float(CAT_ASSIGNED["A2"]-CAT_MEASURED["A2"])),fmt=NUM2)
put(ws,17,4,(f"=ROUND(B17-C17,2)",float(CAT_FINAL["A2"]-CAT_MEASURED["A2"])),fmt=NUM2); put(ws,17,5,"预期",); put(ws,17,6,"A2超幅度挂起，上报集团复核；差额=下达-测算=5084000.00")
put(ws,19,1,"其余勾稽差均为0；金额Decimal+ROUND_HALF_UP两位，百分比0.000000%六位。", ); ws.merge_cells("A19:F19")
autowidth(ws,[20,20,20,14,10,60]); wrap_all(ws,1)

# Sheet6 说明
ws=wb.create_sheet("说明")
ws.cell(1,1,f"{ENTITY} · 目标重设说明与源数据快照").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["项目","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("判定基准",f"阶段迁移判定基准日{ASOF.isoformat()}；目标基年FY{FY_BASE}，目标年度FY{FY_TARGET}"),
 ("迁移判据","M1上市满12个月、M2近两季同比增速均<15%、M3复购率≥25%、M4毛利率≥20%；四项全过迁移成熟期"),
 ("增速钳制","成熟期SKU草稿增速按[-3%,+8%]钳制，钳制动作留痕；恰在边界不触发钳制"),
 ("阶段基准","成熟期复购率目标≥30%、保有率目标≥40%、毛利率下限25%；目标毛利额=测算目标×max(当前毛利率,下限)"),
 ("调平规则","品类调平幅度≤±10%，超出挂起上报集团复核；可调平品类按测算目标占比分摊差额，最大SKU吸收尾差"),
 ("分解规则","渠道按品类权重、季度按22%/24%/24%/30%、Q4内10/11/12月按30%/38%/32%分解，尾差由最大权重项吸收"),
 ("复核事项","A2品类下达目标较测算合计超+10%幅度约束，挂起保留测算目标，上报集团复核，复核差额5084000.00元"),
 ("统计口径","百分比0.000000%六位小数；金额Decimal+ROUND_HALF_UP两位；结构勾稽差均为0"),
 ("平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(14,1,"SKU源数据快照（附件02只读镜像）").font=TF; ws.merge_cells("A14:F14")
snap_h=["SKU编号","商品名称","品类","上市日期","2025全年GMV","草稿增速"]
for j,h in enumerate(snap_h,1): put(ws,15,j,h,bold=True,fill=HDR)
for row,s in enumerate(MORDER,16):
    vals=[s["id"],s["name"],CATS[s["cat"]][0],s["launch"],float(s["gmv"]),float(s["draft"])]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt="yyyy-mm-dd" if j==4 else NUM2 if j==5 else PCT6 if j==6 else None)
ws.cell(27,1,"品类与集团目标快照（附件03只读镜像）").font=TF; ws.merge_cells("A27:F27")
for j,h in enumerate(["品类","所属集团","下达目标","测算合计","调平后合计","调平幅度"],1): put(ws,28,j,h,bold=True,fill=HDR)
for row,c in enumerate(CAT_ORDER,29):
    vals=[CATS[c][0],GROUP_NAME[CATS[c][1]],float(CAT_ASSIGNED[c]),float(CAT_MEASURED[c]),float(CAT_FINAL[c]),float(CAT_RATE[c])]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=NUM2 if j in (3,4,5) else PCT6 if j==6 else None)
ws.cell(34,1,"渠道与季度权重快照（附件04只读镜像）").font=TF; ws.merge_cells("A34:F34")
for j,h in enumerate(["品类","官方商城","微信小程序","分销团购","直播内容","合计"],1): put(ws,35,j,h,bold=True,fill=HDR)
for row,c in enumerate(CAT_ORDER,36):
    sh=CH_SHARES[c]; vals=[CATS[c][0]]+[float(x) for x in sh]+[float(sum(sh))]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j>1 else None)
for row,(lbl,w) in enumerate([("Q1",Q_WEIGHTS[0]),("Q2",Q_WEIGHTS[1]),("Q3",Q_WEIGHTS[2]),("Q4",Q_WEIGHTS[3])],41):
    put(ws,row,1,lbl); put(ws,row,2,float(w),fmt=PCT6)
put(ws,46,1,"Q4月度"); put(ws,46,2,float(Q4_MONTH_W[0]),fmt=PCT6); put(ws,46,3,float(Q4_MONTH_W[1]),fmt=PCT6); put(ws,46,4,float(Q4_MONTH_W[2]),fmt=PCT6)
autowidth(ws,[22,60,16,14,16,14,14,14,14,14]); wrap_all(ws,1)

# Save and independent readback validation.
name="成熟期商品年度目标重设报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
# Recompute final stage and targets from read-back evidence.
d1=wv["阶段迁移判定"]; d3=wv["品类集团校验调平"]; d4=wv["渠道与季度分解"]
for i,s in enumerate(MORDER,4):
    r1=S1ROW[s["id"]]
    assert d1.cell(r1,24).value=="成熟期",(s["id"],d1.cell(r1,24).value)
    assert abs(d3.cell(i,7).value-float(s["final"]))<0.01,(s["id"],d3.cell(i,7).value,s["final"])
    assert abs(d4.cell(i,4).value-float(s["final"]))<0.01
    assert abs(sum(d4.cell(i,c).value for c in range(5,9))-d4.cell(i,4).value)<0.005
    assert abs(sum(d4.cell(i,c).value for c in range(10,14))-d4.cell(i,4).value)<0.005
assert all(d5v==0 for d5v in [wv["勾稽校验"].cell(r,4).value for r in range(4,15)])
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
CRIT_KEYS=["M1","M2","M3","M4"]
CRIT_PASS={k:sum(1 for s in SKUS.values() if s["crit"][k]) for k in CRIT_KEYS}
CRIT_FAIL={k:12-CRIT_PASS[k] for k in CRIT_KEYS}
PASS_N_DIST=Counter(s["pass_n"] for s in SKUS.values())
CRIT_EVALS=len(SKUS)*4; CRIT_PASS_TOT=sum(s["pass_n"] for s in SKUS.values()); CRIT_FAIL_TOT=CRIT_EVALS-CRIT_PASS_TOT
MATURE_IDS="、".join(s["id"] for s in MORDER); GROWING_IDS="、".join(sorted(s["id"] for s in GROWING))
CLAMP_IDS="、".join(s["id"] for s in MORDER if s["clamp_act"]=="上限钳制")
BOUND_IDS="、".join(s["id"] for s in MORDER if s["clamp_act"]=="未钳制" and s["draft"]==G_CLAMP_HI)
FREE_IDS="、".join(s["id"] for s in MORDER if s["clamp_act"]=="未钳制" and s["draft"]!=G_CLAMP_HI)
REP_OK=sum(1 for s in MORDER if s["rep_ok"]); RET_OK=sum(1 for s in MORDER if s["ret_ok"]); MARGIN_OK=sum(1 for s in MORDER if s["margin_ok"])
ADJ_MAX=max(MORDER,key=lambda s:abs(s["adj"])); ADJ_MIN=min(MORDER,key=lambda s:abs(s["adj"]))
CH_STR="/".join(f"{float(x):,.2f}" for x in CH_TOTAL); Q_STR="/".join(f"{float(x):,.2f}" for x in Q_TOTAL); QM_STR="/".join(f"{float(x):,.2f}" for x in Q4M_TOTAL)
FEAS_IDS="、".join(c for c in CAT_ORDER if CAT_FEAS[c]); SUSP_IDS="、".join(c for c in CAT_ORDER if not CAT_FEAS[c])

stats_core={
 "sku_total":len(SKUS),"mature_total":len(MATURE),"growing_total":len(GROWING),
 "growing_ids":sorted(s["id"] for s in GROWING),"mature_ids":[s["id"] for s in MORDER],
 "criterion_eval_total":CRIT_EVALS,"criterion_pass_total":CRIT_PASS_TOT,"criterion_fail_total":CRIT_FAIL_TOT,
 "criterion_pass_counts":CRIT_PASS,"criterion_fail_counts":CRIT_FAIL,"pass_count_distribution":{str(k):PASS_N_DIST[k] for k in sorted(PASS_N_DIST,reverse=True)},
 "mature_clamped_count":CLAMPED_N,"mature_boundary_count":BOUND_DRAFT,"mature_free_count":len(MORDER)-CLAMPED_N-BOUND_DRAFT,
 "clamp_upper_ids":CLAMP_IDS,"clamp_boundary_ids":BOUND_IDS,"clamp_free_ids":FREE_IDS,
 "rep_target_met":REP_OK,"ret_target_met":RET_OK,"margin_floor_met":MARGIN_OK,
 "measured_target_total":float(COMPANY_MEASURED),"assigned_target_total":float(COMPANY_ASSIGNED),
 "final_target_total":float(COMPANY_FINAL),"company_review_gap":float(COMPANY_GAP),
 "category_measured":{c:float(CAT_MEASURED[c]) for c in CAT_ORDER},"category_assigned":{c:float(CAT_ASSIGNED[c]) for c in CAT_ORDER},
 "category_final":{c:float(CAT_FINAL[c]) for c in CAT_ORDER},"category_rate_pct6":{c:pct6(CAT_RATE[c]) for c in CAT_ORDER},
 "category_feasible":{c:CAT_FEAS[c] for c in CAT_ORDER},"feasible_category_ids":FEAS_IDS,"suspended_category_ids":SUSP_IDS,
 "group_measured":{g:float(GRP_MEASURED[g]) for g in GROUPS},"group_assigned":{g:float(GRP_ASSIGNED[g]) for g in GROUPS},
 "group_final":{g:float(GRP_FINAL[g]) for g in GROUPS},
 "channel_totals":{CH_NAMES[i]:float(CH_TOTAL[i]) for i in range(4)},
 "quarter_totals":{Q_NAMES[i]:float(Q_TOTAL[i]) for i in range(4)},
 "q4_month_totals":{"10月":float(Q4M_TOTAL[0]),"11月":float(Q4M_TOTAL[1]),"12月":float(Q4M_TOTAL[2])},
 "max_abs_adjustment":{"sku":ADJ_MAX["id"],"amount":float(abs(ADJ_MAX["adj"])),"rate_pct6":pct6(abs(ADJ_MAX["adj_rate"]))},
 "min_abs_adjustment":{"sku":ADJ_MIN["id"],"amount":float(abs(ADJ_MIN["adj"])),"rate_pct6":pct6(abs(ADJ_MIN["adj_rate"]))},
 "a2_review_gap":float(CAT_ASSIGNED["A2"]-CAT_MEASURED["A2"]),
 "per_sku":[{"id":s["id"],"cat":s["cat"],"gmv":float(s["gmv"]),"draft":float(s["draft"]),
   "clamped":float(s.get("clamped",s["draft"])),"clamp_act":s.get("clamp_act","不适用"),
   "pre":float(s.get("pre",0)),"final":float(s.get("final",0)),"adj":float(s.get("adj",0)),
   "adj_rate_pct6":pct6(s.get("adj_rate",0)) if s["stage"]=="成熟期" else None,
   "stage":s["stage"],"pass_n":s["pass_n"],"fails":s["fails"]} for s in SKUS.values()],
}
CLOSURE_DIFFS={
 "sku_count":len(SKUS)-12,
 "stage_split":len(MATURE)+len(GROWING)-12,
 "criterion_count":CRIT_PASS_TOT+CRIT_FAIL_TOT-CRIT_EVALS,
 "category_measured_sum":float(sum(CAT_MEASURED.values())-COMPANY_MEASURED),
 "company_final_vs_channel":float(sum(CH_TOTAL)-COMPANY_FINAL),
 "company_final_vs_quarter":float(sum(Q_TOTAL)-COMPANY_FINAL),
 "q4_vs_month":float(sum(Q4M_TOTAL)-Q_TOTAL[3]),
 "assigned_vs_final_gap":float(COMPANY_ASSIGNED-COMPANY_FINAL-COMPANY_GAP),
}
assert all(abs(v)<0.005 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

skill_desc="商品生命周期管理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品从导入、成长期、成熟期到衰退/退出的全生命周期阶段判定、目标设定、退出方案制定与归档的全链路管理。"
roles="商品生命周期专员、商品中心经理、品类运营专员、经营分析专员、商品运营专员"
ability_options="商品生命周期阶段判定 ||| 阶段化目标设定 ||| 草稿增速规则钳制 ||| 品类集团校验调平 ||| 目标向渠道与Q4分解"

prompt=f"""你是{ENTITY}商品生命周期运营专家。FY2026年度经营目标重设已启动，需对12个核心爆款SKU做生命周期阶段迁移判定，仅对判定为成熟期的SKU重设FY2026年度GMV目标并完成品类集团校验调平与渠道、Q4分解，输出《成熟期商品年度目标重设报告.xlsx》，供商品中心经理与品类运营专员审批使用。

现提供：附件01目标重设任务书与规则；附件02 SKU生命周期与经营底表（12个SKU的上市日期、2025Q1~Q4与2024Q3/Q4 GMV、复购率、保有率、毛利率、草稿增速）；附件03品类与集团目标下达；附件04渠道与季度权重；附件05校验与勾稽口径。

请完成：①按四判据判定生命周期阶段——M1上市满{MATURE_MONTHS}个月、M2近两季同比增速均低于{pct6d(GROWTH_SLOW)}、M3复购率≥{pct6d(REP_MIN)}、M4毛利率≥{pct6d(MARGIN_MIN)}，四项全过为成熟期；②对成熟期SKU按[-3%,+8%]钳制草稿增速并测算目标=2025全年GMV×(1+钳制后增速)，设定复购率≥{pct6d(REP_TARGET)}、保有率≥{pct6d(RET_TARGET)}、毛利率下限{pct6d(MARGIN_FLOOR)}的阶段化目标；③按品类校验调平幅度≤±{pct6d(CAT_BAND)}，可调平品类按测算目标占比分摊差额、最大SKU吸收尾差，超幅度品类挂起上报集团复核；④按品类渠道权重与22%/24%/24%/30%季度权重（Q4含双11/双12/年货节，Q4内10/11/12月30%/38%/32%）完成渠道与Q4分解；⑤输出逐SKU阶段结论、判据明细、钳制动作、测算/调平后目标、渠道与季度分解，并完成SKU数、判据项、品类/集团/公司、渠道、季度、Q4月度全链路勾稽闭合。

注意：本题为成熟期目标重设，不覆盖成长期SKU（转入成长阶段目标流程）；不计算毛利额以外的利润、不做退出或清仓决策。所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；12个SKU×4判据=48项判定必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《成熟期商品年度目标重设报告》目标结论
（{ENTITY} · FY2026目标重设 · 判定基准日{ASOF.isoformat()}）

一、阶段迁移判定
12个核心SKU完成M1~M4四判据共{CRIT_EVALS}项判定，通过{CRIT_PASS_TOT}项、未通过{CRIT_FAIL_TOT}项。成熟期{len(MATURE)}个SKU（{MATURE_IDS}）进入目标重设；成长期{len(GROWING)}个SKU（{GROWING_IDS}）留观转入成长阶段目标流程。判据通过数：M1上市{CRIT_PASS['M1']}、M2增速{CRIT_PASS['M2']}、M3复购{CRIT_PASS['M3']}、M4毛利{CRIT_PASS['M4']}。

二、阶段化目标设定
{len(MORDER)}个成熟期SKU草稿增速按[-3%,+8%]钳制：{CLAMPED_N}个触发上限钳制（{CLAMP_IDS}），{BOUND_DRAFT}个恰在+8%边界未钳制（{BOUND_IDS}）。测算目标合计{float(COMPANY_MEASURED):,.2f}元。阶段基准达标：复购率≥30%达标{REP_OK}个、保有率≥40%达标{RET_OK}个、毛利率下限25%达标{MARGIN_OK}个。

三、品类集团校验调平
四品类下达目标合计{float(COMPANY_ASSIGNED):,.2f}元。{FEAS_IDS}调平幅度在±10%内，按测算目标占比分摊差额、最大测算目标SKU吸收尾差，调平后合计=下达目标；{SUSP_IDS}下达较测算合计超+10%幅度约束，挂起保留测算目标{float(CAT_MEASURED['A2']):,.2f}元，上报集团复核，复核差额{float(COMPANY_GAP):,.2f}元。公司调平后目标合计{float(COMPANY_FINAL):,.2f}元。

四、渠道与Q4分解
按品类渠道权重分解为官方商城{CH_TOTAL[0]:,.2f}/微信小程序{CH_TOTAL[1]:,.2f}/分销团购{CH_TOTAL[2]:,.2f}/直播内容{CH_TOTAL[3]:,.2f}元；按22%/24%/24%/30%分解为Q1 {Q_TOTAL[0]:,.2f}/Q2 {Q_TOTAL[1]:,.2f}/Q3 {Q_TOTAL[2]:,.2f}/Q4 {Q_TOTAL[3]:,.2f}元；Q4内10/11/12月为{Q4M_TOTAL[0]:,.2f}/{Q4M_TOTAL[1]:,.2f}/{Q4M_TOTAL[2]:,.2f}元。SKU数、判据项、品类/集团/公司、渠道、季度、Q4月度各层勾稽差均为0.00。"""

steps=[
 "锁定口径：以2025-12-31为阶段迁移判定基准日，FY2025为目标基年、FY2026为目标年度；四判据、增速钳制区间、阶段基准与调平幅度约束以附件01为准。",
 "判定生命周期阶段：逐SKU计算上市月数与近两季同比增速，核对复购率、毛利率，按M1~M4判据得出成熟期/成长期结论，成长期SKU不进入目标重设。",
 "设定阶段化目标：对成熟期SKU按[-3%,+8%]钳制草稿增速并留痕钳制动作，测算目标=2025全年GMV×(1+钳制后增速)；设定复购率30%、保有率40%、毛利率下限25%的阶段目标并核算目标毛利额。",
 "品类集团校验调平：计算各品类测算合计与下达目标的调平幅度，≤±10%品类按测算目标占比分摊差额、最大SKU吸收尾差，超幅度品类挂起保留测算目标上报集团复核。",
 "渠道与Q4分解：按品类渠道权重把调平后目标分解为四渠道，按22%/24%/24%/30%分解为Q1~Q4，Q4内按30%/38%/32%分解为10/11/12月，尾差由最大权重项吸收。",
 "编制报告与闭合：输出逐SKU阶段结论、判据明细、钳制动作、测算/调平后目标与渠道季度分解；复核12个SKU、48项判据、四品类、两集团、公司、四渠道、四季度、Q4三个月勾稽差均为0。",
]

rubrics=[
 ["生命周期阶段迁移判定完整且口径正确","12个SKU均须完成M1~M4四判据判定，共48项；通过46项、未通过2项；成熟期10个、成长期2个（S06、S09），不得跳过任一判据或用单一指标替代","阶段迁移决定目标重设覆盖范围，是全链路入口，判据口径错误会污染后续所有目标","附件01迁移判定规则、附件02经营底表、交付物阶段迁移判定","M1通过11、M2通过11、M3通过12、M4通过12，合计46；判定项48，容差±0","允许调整判据列顺序或增设证据列，但每项判据、每户结论和阈值口径必须可追溯","只给成熟期名单、不列四判据明细或把成长期SKU混入目标重设——阶段判定失败"],
 ["边界判例处理正确","S03上市恰满12个月按通过判定、S10复购率恰=25%按通过判定、S06 Q4同比恰=15%按增速未放缓判定未通过、S09上市11个月未满12个月","临界值按规则方向判定是本题区分度核心，等于阈值的处理决定S03/S10归属","附件01判据口径、交付物阶段迁移判定","S03成熟期、S10成熟期、S06成长期、S09成长期；边界方向与规则一致，容差±0","允许用文字说明边界，但判定结果不得改变","把恰=阈值一律判未通过或一律判通过，或漏算S06的15%增速边界——边界判例错误"],
 ["增速钳制规则正确","成熟期SKU草稿增速按[-3%,+8%]钳制；5个触发上限钳制、2个恰在+8%边界未钳制、3个未钳制；钳制动作须留痕","钳制防止草稿增速失真，边界不触发钳制是规则细节","附件01目标设定规则、交付物阶段化目标设定","钳制后增速为上限0.08/下限-0.03或草稿值；钳制计数5/2/3，容差±0","允许调整列顺序，但钳制区间、动作标注和边界处理必须一致","超上限不钳制、把恰=8%也钳制或下限方向写错——钳制规则错误"],
 ["测算目标与阶段化目标正确","测算目标=2025全年GMV×(1+钳制后增速)，Decimal+ROUND_HALF_UP两位；复购率目标30%、保有率目标40%、毛利率下限25%，目标毛利额=测算目标×max(当前毛利率,下限)","阶段化目标把增速约束转化为可下达的年度GMV与结构目标","附件01目标设定规则、附件02经营底表、交付物阶段化目标设定","10个成熟期SKU测算目标合计167145000.00元，金额容差±0.01","允许调整目标表结构，但GMV基数、钳制后增速和毛利下限口径不得改变","用草稿增速直接算目标、漏掉毛利率下限或金额舍入不一致——目标测算错误"],
 ["品类集团校验与调平正确","品类调平幅度=|下达-测算|/测算≤10%；A1/B1/B2可调平按测算目标占比分摊差额、最大测算目标SKU吸收尾差，调平后合计=下达目标；A2超幅度挂起保留测算目标","调平把品类目标落到SKU且保证勾稽闭合，超幅度挂起是风控闸门","附件01调平规则、附件03目标下达、交付物品类集团校验调平","A1调平幅度1.705900%、A2为11.710000%超幅度、B1为2.880700%、B2为-1.740900%；A2复核差额5084000.00元，容差±0.01","允许调整分摊顺序，但幅度分母、尾差吸收SKU和挂起口径必须一致","把A2强行调平凑数、调平后品类合计≠下达目标或漏报复核差额——调平错误"],
 ["渠道分解正确","按品类给定四渠道权重把调平后目标分解为官方商城/微信小程序/分销团购/直播内容，尾差由直播内容吸收；四渠道合计=调平后目标","渠道权重按品类差异化，尾差吸收保证每层勾稽","附件04渠道权重、交付物渠道与季度分解","公司渠道合计81577200.00/49364800.00/27763200.00/9510800.00元，勾稽差0.00，金额容差±0.01","允许调整渠道列顺序，但权重口径和尾差吸收规则不得改变","四渠道合计≠调平后目标、用全公司统一权重或漏掉尾差吸收——渠道分解错误"],
 ["季度与Q4分解正确","按22%/24%/24%/30%分解Q1~Q4（Q4含双11/双12/年货节），Q4内10/11/12月按30%/38%/32%分解，尾差由Q4和12月吸收","季度权重不均衡是本题与T3新品期的关键差异，Q4分解是考点","附件04季度权重、交付物渠道与季度分解","公司季度合计37007519.99/40371839.99/40371839.99/50464800.03元，Q4月度合计15139440.02/19176624.01/16148736.00元，勾稽差0.00","允许调整行列顺序，但季度权重、Q4月度权重和尾差吸收不得改变","把Q4做均分、Q4权重用25%或Q4月度不分解——季度分解错误"],
 ["勾稽闭合与统计正确","SKU数12=成熟期10+成长期2；判据项48=通过46+未通过2；品类/集团/公司、渠道、季度、Q4月度各层合计与下达/调平后目标勾稽差均为0","审计底稿必须可复算，任何一层勾稽差非零即不可信","附件05勾稽口径、交付物勾稽校验","各层勾稽差=0.00；公司调平后目标168216000.00元、复核差额5084000.00元，容差±0.01","允许增加更多校验项，但不得改变分母、精度或互斥分类","只报最终合计不闭合中间层、勾稽差非零或漏掉A2复核事项——勾稽失败"],
 ["精度、舍入与复核事项完整","金额Decimal+ROUND_HALF_UP两位、百分比0.000000%六位；A2超幅度挂起须显式列示复核差额5084000.00元并说明上报集团复核","精度与复核事项决定报告可审计性，挂起品类不能静默吞掉","附件05勾稽口径、交付物勾稽校验/说明","百分比6位小数、金额2位小数；A2复核差额5084000.00元明示，容差±0.01","允许调整说明详略，但舍入规则、精度和复核差额不得省略","用银行家舍入、百分比保留2位或把A2挂起差额并入公司目标——精度与复核错误"],
 ["治理洞察与执行建议（加分项）","提出至少1条基于实算结果的治理建议，如对A2品类启动目标复核、对5个上限钳制SKU复核草稿增速合理性、对成长期S06/S09排期复评，或对Q4高权重做资源倾斜","加分项考察把目标底稿转化为经营决策的能力","交付物说明/勾稽校验、附件05边界判例口径","建议必须引用具体SKU、品类、金额或比例，不得为空泛表述","允许其他等价洞察，如按调平幅度分层或对保有率未达标SKU设保有专项","只复述结论、无数据支撑，或建议绕过调平约束直接下达——不构成加分"],
]

spec={
 "tid":TID,"s2":"商品生命周期管理工作流","s3":"设定商品阶段目标","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"8年母婴电商商品生命周期与经营目标管理经验，主导过爆款SKU年度目标重设与品类集团目标分解；熟悉生命周期阶段迁移判定、增速规则钳制、阶段化目标设定、品类集团校验调平、渠道与季度分解及全链路勾稽；能够把商品级经营底表转化为可审计、可复算、可审批的目标重设报告。",
 "prompt":prompt,
 "attach_list":"附件01_目标重设任务书与规则.xlsx；附件02_SKU生命周期与经营底表.xlsx；附件03_品类与集团目标下达.xlsx；附件04_渠道与季度权重.xlsx；附件05_校验与勾稽口径.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为成熟期目标重设不是单表测算。附件01固化四判据、增速钳制、阶段基准、调平幅度与分解权重；附件02提供12个SKU的上市日期、季度GMV、同比基期、复购/保有/毛利率与草稿增速；附件03提供四品类与两集团下达目标；附件04提供分品类渠道权重与季度/Q4月度权重；附件05提供勾稽闭合与边界判例口径。缺任一附件，阶段判定、钳制、调平或分解均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"成熟期商品年度目标重设报告.xlsx（deliverables/，6个工作表：阶段迁移判定/阶段化目标设定/品类集团校验调平/渠道与季度分解/勾稽校验/说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含6张工作表：阶段迁移判定保留12个SKU×4判据明细与边界判例；阶段化目标设定保留钳制动作、测算目标与三项阶段基准；品类集团校验调平保留SKU调平分摊、品类/集团/公司三级汇总与A2挂起复核差额；渠道与季度分解保留逐SKU四渠道、Q1~Q4与Q4三个月拆分；勾稽校验闭合全链路；说明表保存源数据快照。该底稿是商品中心经理审批FY2026目标的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"商品生命周期运营专家"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="商品生命周期阶段判定 \\|\\|\\| 阶段化目标设定 \\|\\|\\| 草稿增速规则钳制 \\|\\|\\| 品类集团校验调平 \\|\\|\\| 目标向渠道与Q4分解 [5/5]"
task_md=f'''---
title: 设定商品阶段目标 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 设定商品阶段目标 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 商品生命周期管理工作流 |
| 三级Skill | 设定商品阶段目标 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby FY2026年度经营目标重设。判定基准日2025-12-31，对象是12个核心爆款SKU。任务链路为生命周期阶段迁移判定→增速钳制与阶段化目标设定→品类集团校验调平→渠道与Q4分解→全链路勾稽闭合。

## 与同波其他题区隔

- 本题是**成熟期目标重设**（wave_64 T4），与 T3 新品引入期目标设定同属「设定商品阶段目标」P1 组三 meta，但阶段判定输入与目标量级完全不同：本题做成熟期SKU的年度目标迁移重设，T3 做新品引入期目标设定。
- 核心证据是四判据迁移判定、[-3%,+8%]增速钳制、阶段基准、品类±10%调平幅度与渠道/Q4权重分解。
- 与退出方案类题目（T1/T2）不同，本题不做退出、清算或归档决策，只做目标设定与分解。
- 场景锚点为FY2026年度目标重设批次，不是新品期目标、周度动销监控或策略调整。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组三契约；`ability_pick=[0,1,2,3,4]`。能力串构建器合成 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- SKU：12个；阶段：成熟期{len(MATURE)}个、成长期{len(GROWING)}个（{GROWING_IDS}）。
- 判据：{CRIT_EVALS}项判定，通过{CRIT_PASS_TOT}项、未通过{CRIT_FAIL_TOT}项；M1~M4通过数{CRIT_PASS['M1']}/{CRIT_PASS['M2']}/{CRIT_PASS['M3']}/{CRIT_PASS['M4']}。
- 增速钳制：上限钳制{CLAMPED_N}个（{CLAMP_IDS}）、恰边界未钳制{BOUND_DRAFT}个（{BOUND_IDS}）。
- 目标：测算合计{float(COMPANY_MEASURED):,.2f}元、下达合计{float(COMPANY_ASSIGNED):,.2f}元、调平后{float(COMPANY_FINAL):,.2f}元、复核差额{float(COMPANY_GAP):,.2f}元。
- 品类：A2超幅度挂起，复核差额{float(COMPANY_GAP):,.2f}元；A1/B1/B2调平后=下达目标。
- 渠道合计{CH_STR}元；季度合计{Q_STR}元；Q4月度合计{QM_STR}元。
- 阶段基准达标：复购率≥30%达标{REP_OK}个、保有率≥40%达标{RET_OK}个、毛利率下限25%达标{MARGIN_OK}个。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_目标重设任务书与规则.xlsx、附件02_SKU生命周期与经营底表.xlsx、附件03_品类与集团目标下达.xlsx、附件04_渠道与季度权重.xlsx、附件05_校验与勾稽口径.xlsx
- `deliverables/`（1）：成熟期商品年度目标重设报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 设定商品阶段目标 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 设定商品阶段目标

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 商品生命周期管理工作流 |
| 三级Skill | 设定商品阶段目标 |
| 场景 | FY2026成熟期商品年度目标重设：生命周期迁移判定+增速钳制+阶段化目标+品类集团校验调平+渠道与Q4分解 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：商品生命周期阶段判定、阶段化目标设定、草稿增速规则钳制、品类集团校验调平、目标向渠道与Q4分解。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 判定基准日2025-12-31；目标基年FY2025，目标年度FY2026。
- 对象12个核心爆款SKU；先做M1~M4迁移判定，仅成熟期SKU进入目标重设。
- 判据：M1上市满12个月、M2近两季同比增速均<15%、M3复购率≥25%、M4毛利率≥20%。
- 增速钳制[-3%,+8%]；阶段基准复购率30%、保有率40%、毛利率下限25%。
- 品类调平幅度≤±10%，超幅度挂起上报集团复核；渠道按品类权重、季度22/24/24/30、Q4月度30/38/32分解。

## 与同波题目的实质区隔

本题是「设定商品阶段目标」P1题（wave_64 T4），场景为**成熟期目标重设**。与 T3 新品引入期目标设定同 meta 同 s3，但阶段判定输入与目标量级完全不同：本题对存量成熟爆款做年度目标迁移重设，T3 对新品做引入期目标设定。与退出方案类题目（T1/T2）相比，本题不做退出、清算或归档决策。

## 关键数字（stats.json实算）

- SKU：12个；成熟期{len(MATURE)}个、成长期{len(GROWING)}个（{GROWING_IDS}）。
- 判据：{CRIT_EVALS}项，通过{CRIT_PASS_TOT}项、未通过{CRIT_FAIL_TOT}项。
- 增速钳制：上限钳制{CLAMPED_N}个、恰边界{BOUND_DRAFT}个。
- 目标：测算{float(COMPANY_MEASURED):,.2f}、下达{float(COMPANY_ASSIGNED):,.2f}、调平后{float(COMPANY_FINAL):,.2f}、复核差额{float(COMPANY_GAP):,.2f}元。
- A2品类挂起复核，差额{float(COMPANY_GAP):,.2f}元。
- 渠道{CH_STR}元；季度{Q_STR}元；Q4月度{QM_STR}元。
- 阶段基准达标：复购{REP_OK}、保有{RET_OK}、毛利下限{MARGIN_OK}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_目标重设任务书与规则.xlsx、附件02_SKU生命周期与经营底表.xlsx、附件03_品类与集团目标下达.xlsx、附件04_渠道与季度权重.xlsx、附件05_校验与勾稽口径.xlsx
- deliverables/：成熟期商品年度目标重设报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"asof":ASOF.isoformat(),"fy_base":FY_BASE,"fy_target":FY_TARGET,
 "mature_months":MATURE_MONTHS,"growth_slow":float(GROWTH_SLOW),"rep_min":float(REP_MIN),"margin_min":float(MARGIN_MIN),
 "growth_clamp":[float(G_CLAMP_LO),float(G_CLAMP_HI)],"rep_target":float(REP_TARGET),"ret_target":float(RET_TARGET),"margin_floor":float(MARGIN_FLOOR),"cat_band":float(CAT_BAND),
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","mature":len(MATURE),"growing":sorted(s["id"] for s in GROWING),"final_target_total":float(COMPANY_FINAL),"review_gap":float(COMPANY_GAP)},ensure_ascii=False))
