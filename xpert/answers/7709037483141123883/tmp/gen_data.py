#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037483141123883 双11大促前销售运营侧需求上调申请核验与调整依据记录。"""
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

TID = "7709037483141123883"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
FREEZE = date(2026, 10, 25)
FREEZE_TEXT = "2026-10-25 18:00"
RECORD_DATE = date(2026, 10, 26)
W0_TEXT = "2026-11-09~11-15"
D11_TEXT = "2026-11-11"
PEAK_BAND = 1.20
TREND_DIR_LO, TREND_DIR_HI = -0.02, 0.02
TREND_CONFLICT_AMP = 0.05
TYPES = {"大促活动放量": 0.30, "预售爆款导入": 0.35, "渠道铺货上调": 0.20,
         "节日礼赠上调": 0.25, "新品首发放量": 0.40}
GLOBAL_CAP = 0.40
EVIDENCE_DAILY_TOL = 0.5
EVIDENCE_COEF_TOL = 0.005
HIST_YEARS = (2023, 2024, 2025)
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def units(x): return int(D(x).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"

# SKU 主数据：id, name, category, norm_weekly, base_w0, coef23, coef24, coef25,
# peak23, peak24, peak25, trend4w（近4周环比需求变化率，分数）
SKUS = [
 ("NB-DB01","纸尿裤NB码·超薄干爽型","纸尿裤",6000,10200,1.86,1.94,2.02,9800,11200,12600,0.042),
 ("BS-MW01","婴儿湿巾·纯水80抽6包","湿巾",6800,11800,1.88,1.96,2.05,12400,13800,15200,0.015),
 ("FM-02","蒸煮一体辅食机","厨电",1400,2400,1.72,1.81,1.90,2100,2600,3100,0.065),
 ("FB-240","PPSU奶瓶240ml·防胀气","喂养",1900,3400,1.78,1.85,1.92,3900,4200,4500,-0.026),
 ("TY-48","积木益智玩具48粒","玩具",1000,1800,1.65,1.74,1.82,1900,2100,2300,-0.034),
 ("NB-DB02","纸尿裤S码·棉柔透气","纸尿裤",4800,8600,1.84,1.93,2.01,8600,9900,11100,0.028),
 ("SW-01","婴儿睡袋·春秋恒温","寝具",1450,2600,1.70,1.79,1.88,2600,3100,3500,0.052),
 ("CL-01","婴儿连体衣·3件装","服饰",3100,5598,1.76,1.85,1.94,5800,6400,7100,0.009),
 ("NK-01","有机米粉伴侣·0-36月","辅食",2550,4600,1.66,1.75,1.84,3900,4400,5000,0.022),
 ("BB-01","婴儿背带腰凳·多功能","出行",830,1500,1.68,1.77,1.86,1500,1700,1900,-0.019),
 ("FB-110","PPSU奶瓶110ml·新生儿","喂养",1350,2400,1.74,1.83,1.91,4300,4900,5600,0.031),
 ("BS-MW02","婴儿湿巾·便携装30抽10包","湿巾",3900,7000,1.80,1.89,1.97,7200,8100,8900,0.010),
]
# 预售批次：yj_id, sku_id, start, end, daily_avg
PRESALE = [
 ("YJ-001","NB-DB01","2026-10-13","2026-10-24",486),
 ("YJ-002","BS-MW01","2026-10-14","2026-10-23",512),
 ("YJ-003","FM-02","2026-10-10","2026-10-23",188),
 ("YJ-004","FB-240","2026-10-16","2026-10-23",402),
 ("YJ-005","TY-48","2026-10-15","2026-10-23",165),
 ("YJ-006","NB-DB02","2026-10-13","2026-10-23",455),
 ("YJ-007","SW-01","2026-10-11","2026-10-23",210),
 ("YJ-008","CL-01","2026-10-14","2026-10-23",468),
 ("YJ-009","NK-01","2026-10-13","2026-10-24",372),
 ("YJ-010","BB-01","2026-10-17","2026-10-23",128),
 ("YJ-011","FB-110","2026-10-15","2026-10-23",296),
 ("YJ-012","BS-MW02","2026-10-14","2026-10-23",622),
]
# 上调申请：app_id, sku, adjust_type, amplitude, yj_ref, claim_daily, coef_year, claim_coef, submitter, date
APPS = [
 ("UR-001","NB-DB01","大促活动放量",0.28,"YJ-001",486,2025,2.02,"华东大区销售经理","2026-10-21"),
 ("UR-002","BS-MW01","预售爆款导入",0.33,"YJ-002",512,2025,2.05,"渠道运营专员","2026-10-22"),
 ("UR-003","FM-02","大促活动放量",0.30,"YJ-003",188,2025,1.90,"直播电商运营","2026-10-20"),
 ("UR-004","FB-240","渠道铺货上调",0.18,"YJ-004",402,2024,1.85,"华南大区销售经理","2026-10-23"),
 ("UR-005","TY-48","大促活动放量",0.22,"YJ-005",165,2025,1.82,"玩具类目运营","2026-10-22"),
 ("UR-006","NB-DB02","预售爆款导入",0.34,"YJ-006",455,2025,2.01,"北方大区销售经理","2026-10-21"),
 ("UR-007","SW-01","大促活动放量",0.35,"YJ-007",210,2025,1.88,"家居类目运营","2026-10-24"),
 ("UR-008","CL-01","节日礼赠上调",0.25,"YJ-008",468,2025,1.94,"会员运营专员","2026-10-20"),
 ("UR-009","NK-01","新品首发放量",0.38,"YJ-009",372,2025,1.84,"辅食类目运营","2026-10-23"),
 ("UR-010","BB-01","渠道铺货上调",0.155,"YJ-999",128,2026,1.90,"西南大区销售经理","2026-10-24"),
 ("UR-011","FB-110","临时调拨",0.20,"YJ-011",296,2025,1.91,"渠道运营专员","2026-10-22"),
 ("UR-012","BS-MW02","大促活动放量",0.42,"YJ-012",600,2025,1.97,"直播电商运营","2026-10-24"),
]

SKU = {s[0]: dict(id=s[0], name=s[1], cat=s[2], norm=s[3], base=s[4],
                coefs={2023: s[5], 2024: s[6], 2025: s[7]},
                peaks={2023: s[8], 2024: s[9], 2025: s[10]},
                trend4w=s[11]) for s in SKUS}
for s in SKU.values():
    s["hist_max"] = max(s["peaks"].values())
    s["bound"] = s["hist_max"] * PEAK_BAND
    s["peak_coef"] = s["base"] / s["norm"]
    s["trend_dir"] = ("上升" if s["trend4w"] >= TREND_DIR_HI else
                      "下降" if s["trend4w"] <= TREND_DIR_LO else "平稳")
BATCH = {}
for yj, sid, st, en, daily in PRESALE:
    d0, d1 = dt(st), dt(en)
    days = (d1 - d0).days + 1
    BATCH[yj] = dict(id=yj, sku=sid, start=d0, end=d1, days=days,
                     daily=daily, total=daily * days)
assert len(SKU) == 12 and len(PRESALE) == 12 and len(APPS) == 12
assert all(b["sku"] in SKU for b in BATCH.values())
assert len(BATCH) == 12 and all(SKU[b["sku"]]["id"] for b in BATCH.values())

# ---------- 核验计算 ----------
def cap_of(adj_type):
    return TYPES.get(adj_type, GLOBAL_CAP)

def check_app(a):
    (app_id, sid, adj_type, amp, yj_ref, claim_daily, coef_year, claim_coef, submitter, sdate) = a
    sku = SKU[sid]
    batch = BATCH.get(yj_ref)
    a1 = adj_type in TYPES
    a2 = D(0) < D(amp) <= D(str(cap_of(adj_type)))
    a3a = (batch is not None and batch["sku"] == sid and
           abs(D(str(claim_daily)) - D(str(batch["daily"]))) <= D(str(EVIDENCE_DAILY_TOL)))
    hist_coef = sku["coefs"].get(coef_year)
    a3b = (hist_coef is not None and
           abs(D(str(claim_coef)) - D(str(hist_coef))) <= D(str(EVIDENCE_COEF_TOL)))
    a3 = a3a and a3b
    adjusted = units(D(str(sku["base"])) * (D(1) + D(str(amp))))
    a4_dir = not (sku["trend_dir"] == "下降" and D(str(amp)) > D(str(TREND_CONFLICT_AMP)))
    a4_mag = D(adjusted) <= D(str(sku["bound"]))
    a4 = a4_dir and a4_mag
    if not a2:
        verdict = "驳回"
    elif not (a1 and a3):
        verdict = "打回"
    elif not a4:
        verdict = "需复核"
    else:
        verdict = "通过受理"
    return dict(app_id=app_id, sku=sid, name=sku["name"], adj_type=adj_type, amp=amp,
                yj_ref=yj_ref, claim_daily=claim_daily, coef_year=coef_year,
                claim_coef=claim_coef, submitter=submitter, submit_date=dt(sdate),
                a1=a1, a2=a2, a3a=a3a, a3b=a3b, a3=a3, a4_dir=a4_dir, a4_mag=a4_mag,
                a4=a4, adjusted=adjusted, bound=sku["bound"], hist_max=sku["hist_max"],
                trend_dir=sku["trend_dir"], base=sku["base"], verdict=verdict,
                effective=(verdict == "通过受理"),
                failed=[k for k, ok in (("A1", a1), ("A2", a2), ("A3", a3), ("A4", a4)) if not ok])

APPS_C = [check_app(a) for a in APPS]
assert len(APPS_C) == 12
CNT = Counter(a["verdict"] for a in APPS_C)
assert {k: CNT[k] for k in ("通过受理", "驳回", "打回", "需复核")} == \
    {"通过受理": 5, "驳回": 2, "打回": 2, "需复核": 3}, CNT
CHECK_PASS = {
    "A1": sum(1 for a in APPS_C if a["a1"]),
    "A2": sum(1 for a in APPS_C if a["a2"]),
    "A3": sum(1 for a in APPS_C if a["a3"]),
    "A4": sum(1 for a in APPS_C if a["a4"]),
}
assert CHECK_PASS == {"A1": 11, "A2": 10, "A3": 10, "A4": 9}, CHECK_PASS
SUB_PASS = {
    "预售依据": sum(1 for a in APPS_C if a["a3a"]),
    "系数依据": sum(1 for a in APPS_C if a["a3b"]),
    "趋势方向": sum(1 for a in APPS_C if a["a4_dir"]),
    "量级上限": sum(1 for a in APPS_C if a["a4_mag"]),
}
assert SUB_PASS == {"预售依据": 10, "系数依据": 11, "趋势方向": 10, "量级上限": 11}, SUB_PASS
TOTAL_CHECKS = len(APPS_C) * 4
TOTAL_PASS = sum(CHECK_PASS.values())
TOTAL_FAIL = TOTAL_CHECKS - TOTAL_PASS
assert (TOTAL_CHECKS, TOTAL_PASS, TOTAL_FAIL) == (48, 40, 8)
ADJ_ALL = sum(a["adjusted"] for a in APPS_C)
ADJ_EFFECTIVE = sum(a["adjusted"] for a in APPS_C if a["effective"])
ADJ_INEFFECTIVE = ADJ_ALL - ADJ_EFFECTIVE
assert (ADJ_ALL, ADJ_EFFECTIVE, ADJ_INEFFECTIVE) == (81011, 50392, 30619), \
    (ADJ_ALL, ADJ_EFFECTIVE, ADJ_INEFFECTIVE)
TREND_DIST = Counter(s["trend_dir"] for s in SKU.values())
assert TREND_DIST == Counter({"上升": 6, "下降": 2, "平稳": 4}), TREND_DIST
PRESALE_TOTAL = sum(b["total"] for b in BATCH.values())
assert PRESALE_TOTAL == 44944, PRESALE_TOTAL
HIST_ROWS = [(sid, y) for sid in SKU for y in HIST_YEARS]
assert len(HIST_ROWS) == 36

ACTION = {
 "通过受理":"受理并生效，调整后需求纳入双11基线",
 "驳回":"驳回，不予受理，退回销售运营侧重新评估",
 "打回":"打回，补正类型或依据要件后重新提交",
 "需复核":"需复核，提交需求计划经理复核后再定",
}
OWNER = {"通过受理":"需求计划师","驳回":"销售运营侧","打回":"销售运营侧","需复核":"需求计划经理"}

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, PCT3 = '0.00', '0.000000%', '#,##0', '0.000%'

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
        got=eval_excel_formula(formula,wb,cache,current_sheet=sheet); expected=EXPECT[(sheet,coord)]
        if isinstance(got,str) or isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-7: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error

# ---------- attachments ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"调整任务书",f"{ENTITY} · 双11大促前需求上调申请核验任务书",["项目","内容"],[
 ["核验主体",f"{COMPANY}（平台品牌：{ENTITY}）"],["任务名称","双11大促前销售运营侧需求上调申请合规核验与调整依据记录"],
 ["冻结时点",FREEZE_TEXT],["双11峰值周",f"{W0_TEXT}（双11当日{D11_TEXT}）"],
 ["对象","12个重点SKU、12份需求上调申请（销售运营侧提交）"],["输出","《双11大促前需求上调核验与调整依据记录.xlsx》"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112])
sheet_table(wb,"类型与幅度上限",f"{ENTITY} · 调整类型白名单与幅度上限",["调整类型","幅度上限","适用说明"],[
 ["大促活动放量",0.30,"大促节点全店活动放量",],["预售爆款导入",0.35,"预售品爆款导入放量"],
 ["渠道铺货上调",0.20,"新增渠道铺货带来的需求上调"],["节日礼赠上调",0.25,"节日礼盒与礼赠场景上调"],
 ["新品首发放量",0.40,"新品上市首发放量"],["全局上限",0.40,"类型不在白名单时幅度仅按全局上限校验"],
],[18,12,72],{2:PCT3},
 ["上限含边界：幅度恰等于上限视为通过；幅度须大于0。类型不在白名单时A1未通过，A2仍按全局上限40%校验。"])
sheet_table(wb,"核验规则",f"{ENTITY} · 四项合规核验规则",["核验项","名称","执行口径"],[
 ["A1","调整类型合规","调整类型须在白名单五类内，否则未通过"],
 ["A2","幅度合规","0<调整幅度≤该类型上限；类型不在白名单时按全局上限40%校验；上限值本身通过"],
 ["A3a","预售依据","预售批次号在附件04台账存在且属同一SKU；申报日均与台账日均差≤0.5件"],
 ["A3b","系数依据","系数年份有历史记录（2023/2024/2025）；申报系数与台账系数差≤0.005"],
 ["A3","依据完整","A3a且A3b均通过"],
 ["A4a","趋势方向","SKU近4周趋势为下降（≤-2%）且调整幅度>5%→方向冲突"],
 ["A4b","量级上限","调整后需求测算值≤该SKU历史峰值周最大销量×1.20"],
 ["A4","趋势合规","A4a且A4b均通过"],
 ["优先级","判定优先级","驳回（A2未通过）>打回（A1或A3未通过）>需复核（仅A4未通过）>通过受理"],
],[10,18,100])
sheet_table(wb,"判定矩阵",f"{ENTITY} · 最终判定矩阵",["最终判定","触发条件","处置动作","是否生效"],[
 ["通过受理","A1~A4全部通过",ACTION["通过受理"],"是"],
 ["驳回","A2未通过（无论其他项是否通过）",ACTION["驳回"],"否"],
 ["打回","A2通过且A1或A3未通过",ACTION["打回"],"否"],
 ["需复核","A1~A3通过且A4未通过",ACTION["需复核"],"复核前不生效"],
],[14,52,52,16])
sheet_table(wb,"统计口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["申请数","12份上调申请","与附件03清单一致"],
 ["核验项","12申请×4项（A1~A4）=48项","逐项判定记录，不得合并"],
 ["判定分布","通过受理/驳回/打回/需复核互斥","四类合计12"],
 ["要件统计","A1~A4通过+未通过","合计48"],
 ["调整后需求","测算合计与生效合计分别闭合","生效合计=通过受理申请测算值之和"],
 ["精度","调整幅度3位小数、比率6位小数","调整后需求件数ROUND到整数（ROUND_HALF_UP）"],
],[22,62,58])
wb.save(os.path.join(ATT,"附件01_调整核验任务书与规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"SKU基准预测",f"{ENTITY} · 12个SKU基准需求预测台账",
 ["SKU编号","商品名称","品类","常规周基线件数","双11峰值周基准预测件数","峰值周基准系数","近4周趋势","趋势方向"],
 [[s["id"],s["name"],s["cat"],s["norm"],s["base"],round(s["peak_coef"],4),s["trend4w"],s["trend_dir"]] for s in SKU.values()],
 [12,30,10,16,20,14,12,10],{4:INT,5:INT,6:'0.0000',7:PCT6},
 ["常规周基线为非大促常态周需求基线（件/周）；双11峰值周基准预测为模型输出（件），未含销售侧上调。",
  "峰值周基准系数=基准预测/常规周基线；近4周趋势≥+2%为上升、≤-2%为下降、其间为平稳。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 基准预测字段口径",["字段","说明"],[
 ["常规周基线件数","非大促常态周需求基线，用于趋势与系数参照"],
 ["双11峰值周基准预测件数","模型基准预测2026-11-09~11-15峰值周需求，未含上调申请"],
 ["峰值周基准系数","基准预测/常规周基线，反映模型对大促周的预估放大"],
 ["近4周趋势","近4周环比需求变化率，分数表示"],
 ["趋势方向","由近4周趋势派生：≥+2%上升、≤-2%下降、其间平稳"],
],[24,104])
wb.save(os.path.join(ATT,"附件02_SKU基准需求预测台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"上调申请清单",f"{ENTITY} · 双11前需求上调申请清单",
 ["申请编号","SKU编号","商品名称","调整类型","调整幅度","预售批次号","申报预售日均件数","系数年份","申报系数值","提交人","提交日期","申请状态"],
 [[a["app_id"],a["sku"],a["name"],a["adj_type"],a["amp"],a["yj_ref"],a["claim_daily"],a["coef_year"],a["claim_coef"],a["submitter"],a["submit_date"],"待核验"] for a in APPS_C],
 [12,12,30,14,12,12,14,10,12,18,14,10],{5:PCT6,8:INT,11:"yyyy-mm-dd"},
 ["12份申请均由销售运营侧在冻结时点前提交；申报预售日均与系数值须与附件04台账核对（容差见附件01）。"])
sheet_table(wb,"提交口径",f"{ENTITY} · 申请提交口径",["项目","说明"],[
 ["提交方","销售运营侧（大区销售/类目运营/渠道运营/会员运营等）"],
 ["受理窗口","冻结时点2026-10-25 18:00前提交，之后不再受理"],
 ["依据要求","每份申请须同时引用预售批次与历史大促系数记录"],
 ["核验方式","类型/幅度/依据/趋势四项合规核验，见附件01规则"],
],[18,96])
wb.save(os.path.join(ATT,"附件03_需求上调申请清单.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"预售批次台账",f"{ENTITY} · 双11预售批次台账",
 ["批次号","SKU编号","预售开始日","预售结束日","预售天数","日均件数","总量件数"],
 [[b["id"],b["sku"],b["start"],b["end"],b["days"],b["daily"],b["total"]] for b in BATCH.values()],
 [12,12,14,14,10,12,12],{3:"yyyy-mm-dd",4:"yyyy-mm-dd",5:INT,6:INT,7:INT},
 ["日均件数=预售期总量/预售天数；批次号全局唯一，申请按批次号+SKU双条件引用。"])
sheet_table(wb,"历史大促系数台账",f"{ENTITY} · 历史大促系数与峰值台账",
 ["SKU编号","年份","大促系数","峰值周实际销量件数"],
 [[sid,y,SKU[sid]["coefs"][y],SKU[sid]["peaks"][y]] for sid,y in HIST_ROWS],
 [12,10,12,18],{3:'0.00',4:INT},
 ["大促系数=当年双11峰值周销量/常规周基线；年份仅2023/2024/2025有记录，2026年无记录。"])
sheet_table(wb,"口径说明",f"{ENTITY} · 数据口径说明",["项目","口径"],[
 ["预售日均","预售期（开始日~结束日，含首尾）总量/天数，单位件/日"],
 ["历史大促系数","当年双11峰值周实际销量/常规周基线，保留2位小数"],
 ["峰值周销量","当年双11峰值周（11月第二个完整周）实际销量，单位件"],
 ["量级上限","调整后需求≤历史峰值最大值×1.20，由核验规则A4b执行"],
],[20,100])
wb.save(os.path.join(ATT,"附件04_预售与历史大促数据.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"判定矩阵",f"{ENTITY} · 判定优先级矩阵",["优先级","最终判定","触发条件","要件明细","处置动作"],[
 [1,"驳回","A2未通过（无论其他项）","幅度≤0或超类型上限",ACTION["驳回"]],
 [2,"打回","A2通过且A1或A3未通过","类型不在白名单或依据缺失/不符",ACTION["打回"]],
 [3,"需复核","A1~A3通过且A4未通过","趋势方向冲突或量级越界",ACTION["需复核"]],
 [4,"通过受理","A1~A4全部通过","四项核验全过",ACTION["通过受理"]],
],[8,14,44,36,56])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["申请数","12份","与附件03一致"],
 ["核验项","12×4=48项","逐项判定"],
 ["判定分布","四类互斥","合计12"],
 ["要件统计","A1~A4通过+未通过","合计48"],
 ["需求测算","测算合计=全部申请调整后需求之和","与逐项核验一致"],
 ["生效需求","生效合计=通过受理申请调整后需求之和","与逐项核验一致"],
 ["勾稽差","所有合计与分项之差","均为0"],
],[18,56,60])
wb.save(os.path.join(ATT,"附件05_判定矩阵与统计口径.xlsx"))

# ---------- deliverable ----------
DET="申请逐项核验"; CALC="调整后需求计算"; REC="调整依据记录"
DIST="判定分布与勾稽"; EDGE="边界判例复核"; NOTE="核验说明"; OV="结论总览"
SNAP_SKU="'核验说明'!$A$17:$H$28"
SNAP_B_DAILY="'核验说明'!$F$32:$F$43"; SNAP_B_SKU="'核验说明'!$B$32:$B$43"; SNAP_B_ID="'核验说明'!$A$32:$A$43"
SNAP_H_COEF="'核验说明'!$C$47:$C$82"; SNAP_H_SKU="'核验说明'!$A$47:$A$82"; SNAP_H_YEAR="'核验说明'!$B$47:$B$82"
DET_APP=f"'{DET}'!$A$4:$A$15"; DET_VERDICT=f"'{DET}'!$Z$4:$Z$15"
DET_ADJ=f"'{DET}'!$R$4:$R$15"; DET_EFF=f"'{DET}'!$AB$4:$AB$15"
VERDICTS=["通过受理","驳回","打回","需复核"]
V_CNT={v:CNT[v] for v in VERDICTS}
V_IDS={v:"、".join(a["app_id"] for a in APPS_C if a["verdict"]==v) for v in VERDICTS}
V_KIND={"通过受理":"生效","驳回":"不予受理","打回":"退回重报","需复核":"提交复核"}
V_NOTE={"通过受理":"四项核验全部通过，调整后需求纳入双11基线",
        "驳回":"A2幅度未通过即驳回，不进入依据与趋势复核结论",
        "打回":"类型或依据要件未通过，补正后重新提交",
        "需复核":"仅A4趋势合规未通过，提交需求计划经理复核"}
CHECK_COLS=[("A1类型合规","T","A1"),("A2幅度合规","U","A2"),("A3依据完整","V","A3"),("A4趋势合规","W","A4")]

# ===== 结论总览 =====
wb=openpyxl.Workbook(); ws=wb.active; ws.title=OV
ws.cell(1,1,f"{ENTITY} · 双11大促前需求上调核验与调整依据记录").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [
 (3,"冻结时点",FREEZE_TEXT,None),(4,"双11峰值周",W0_TEXT,None),(5,"双11当日",D11_TEXT,None),
 (6,"SKU数",12,INT),(7,"上调申请数",("=COUNTA('申请逐项核验'!$A$4:$A$15)",12),INT),
 (8,"核验项数",("=B7*4",48),INT),(9,"历史峰值上限系数",PEAK_BAND,'0.00'),
 (10,"下降趋势冲突幅度阈值",TREND_CONFLICT_AMP,PCT6),(11,"预售日均容差",EVIDENCE_DAILY_TOL,'0.0'),
 (12,"系数容差",EVIDENCE_COEF_TOL,'0.000')]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,14,j,h,bold=True,fill=HDR)
overview=[
 ["上调申请数",("=B7",12),"附件03销售运营侧提交"],
 ["核验项总数",("=B8",48),"12申请×4项（A1~A4)"],
 ["核验通过数",("='判定分布与勾稽'!B15",40),"A1~A4合计"],
 ["核验未通过数",("='判定分布与勾稽'!C15",8),"A1~A4合计"],
 ["通过受理",(f'=COUNTIF({DET_VERDICT},"通过受理")',5),"四项全过生效"],
 ["驳回",(f'=COUNTIF({DET_VERDICT},"驳回")',2),"A2未通过优先"],
 ["打回",(f'=COUNTIF({DET_VERDICT},"打回")',2),"A1或A3未通过"],
 ["需复核",(f'=COUNTIF({DET_VERDICT},"需复核")',3),"仅A4未通过"],
 ["判定合计",("=SUM(B19:B22)",12),"四类互斥"],
 ["调整后需求测算合计",(f"=SUM({DET_ADJ})",ADJ_ALL),"全部申请测算值"],
 ["生效调整后需求合计",(f"=SUM({DET_EFF})",ADJ_EFFECTIVE),"仅通过受理生效"],
 ["未生效测算合计",("=B24-B25",ADJ_INEFFECTIVE),"驳回/打回/复核不生效"],
]
for i,row in enumerate(overview,15):
    for j,v in enumerate(row,1): put(ws,i,j,v,fmt=INT if j==2 else None)
autowidth(ws,[26,16,56]); wrap_all(ws,1)

# ===== 申请逐项核验 =====
ws=wb.create_sheet(DET)
headers=["申请编号","SKU编号","商品名称","调整类型","调整幅度","预售批次号","声称预售日均","系数年份","声称系数值","提交人","提交日期",
 "预售命中日均","预售依据判定","系数命中值","系数依据判定","基准需求","峰值上限","调整后需求测算","趋势方向",
 "A1类型合规","A2幅度合规","A3依据完整","A4趋势合规","未通过要件数","未通过项","最终判定","处置动作","生效调整后需求"]
ws.cell(1,1,f"{ENTITY} · 12份上调申请四项合规核验").font=TF
ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
CAP_EXPR='IF(D{r}="大促活动放量",0.3,IF(D{r}="预售爆款导入",0.35,IF(D{r}="渠道铺货上调",0.2,IF(D{r}="节日礼赠上调",0.25,IF(D{r}="新品首发放量",0.4,0.4)))))'
for idx,a in enumerate(APPS_C):
    r=idx+4
    p1=f'IF(X{r}=0,"无",IF(T{r}="未通过","A1",""))'
    p2=f'IF(AND(X{r}>0,U{r}="未通过"),IF(T{r}="未通过",",A2","A2"),"")'
    p3=f'IF(AND(X{r}>0,V{r}="未通过"),IF(OR(T{r}="未通过",U{r}="未通过"),",A3","A3"),"")'
    p4=f'IF(AND(X{r}>0,W{r}="未通过"),IF(OR(T{r}="未通过",U{r}="未通过",V{r}="未通过"),",A4","A4"),"")'
    fail_expected=",".join(a["failed"]) if a["failed"] else "无"
    vals=[
      a["app_id"],a["sku"],
      (f"=VLOOKUP(B{r},{SNAP_SKU},2,FALSE)",a["name"]),
      a["adj_type"],a["amp"],a["yj_ref"],a["claim_daily"],a["coef_year"],a["claim_coef"],a["submitter"],a["submit_date"],
      (f"=SUMIFS({SNAP_B_DAILY},{SNAP_B_SKU},B{r},{SNAP_B_ID},F{r})", BATCH[a["yj_ref"]]["daily"] if a["yj_ref"] in BATCH else 0),
      (f'=IF(AND(L{r}>0,ABS(G{r}-L{r})<=0.5),"通过","未通过")', "通过" if a["a3a"] else "未通过"),
      (f"=SUMIFS({SNAP_H_COEF},{SNAP_H_SKU},B{r},{SNAP_H_YEAR},H{r})", SKU[a["sku"]]["coefs"].get(a["coef_year"],0)),
      (f'=IF(AND(N{r}>0,ABS(I{r}-N{r})<=0.005),"通过","未通过")', "通过" if a["a3b"] else "未通过"),
      (f"=VLOOKUP(B{r},{SNAP_SKU},5,FALSE)", a["base"]),
      (f"=VLOOKUP(B{r},{SNAP_SKU},6,FALSE)*{PEAK_BAND}", a["bound"]),
      (f"=ROUND(P{r}*(1+E{r}),0)", a["adjusted"]),
      (f"=VLOOKUP(B{r},{SNAP_SKU},8,FALSE)", a["trend_dir"]),
      (f'=IF(OR(D{r}="大促活动放量",D{r}="预售爆款导入",D{r}="渠道铺货上调",D{r}="节日礼赠上调",D{r}="新品首发放量"),"通过","未通过")', "通过" if a["a1"] else "未通过"),
      (f'=IF(AND(E{r}>0,E{r}<={CAP_EXPR.format(r=r)}),"通过","未通过")', "通过" if a["a2"] else "未通过"),
      (f'=IF(AND(M{r}="通过",O{r}="通过"),"通过","未通过")', "通过" if a["a3"] else "未通过"),
      (f'=IF(AND(OR(S{r}<>"下降",E{r}<={TREND_CONFLICT_AMP}),R{r}<=Q{r}),"通过","未通过")', "通过" if a["a4"] else "未通过"),
      (f'=COUNTIF(T{r}:W{r},"未通过")', len(a["failed"])),
      (f'={p1}&{p2}&{p3}&{p4}', fail_expected),
      (f'=IF(U{r}="未通过","驳回",IF(OR(T{r}="未通过",V{r}="未通过"),"打回",IF(W{r}="未通过","需复核","通过受理")))', a["verdict"]),
      (f'=IF(Z{r}="通过受理","{ACTION["通过受理"]}",IF(Z{r}="驳回","{ACTION["驳回"]}",IF(Z{r}="打回","{ACTION["打回"]}","{ACTION["需复核"]}")))', ACTION[a["verdict"]]),
      (f'=IF(Z{r}="通过受理",R{r},0)', a["adjusted"] if a["effective"] else 0),
    ]
    assert len(vals)==28,(len(vals),a["app_id"])
    fmts={5:PCT6,7:INT,8:INT,9:NUM2,11:"yyyy-mm-dd",12:INT,14:NUM2,16:INT,17:INT,18:INT,24:INT,28:INT}
    for j,val in enumerate(vals,1): put(ws,r,j,val,fmt=fmts.get(j))
put(ws,17,1,"核验口径",bold=True); ws.merge_cells("A17:AB17")
ws.cell(18,1,"A1类型合规：调整类型∈白名单五类；A2幅度合规：0<幅度≤类型上限（无效类型按全局40%），上限含边界；A3依据完整：预售批次+SKU命中且日均差≤0.5件、SKU+年份命中且系数差≤0.005；A4趋势合规：下降趋势(≤-2%)且幅度>5%方向冲突、调整后需求≤历史峰值最大×1.20。判定优先级：驳回>打回>需复核>通过受理。",).font=NF
ws.merge_cells("A18:AB18")
autowidth(ws,[9,9,16,12,10,10,10,9,9,12,11,10,10,10,10,10,10,12,9,10,10,10,10,9,10,22,9,30,11]); wrap_all(ws,1); ws.freeze_panes="A4"

# ===== 调整后需求计算 =====
ws=wb.create_sheet(CALC)
cheaders=["申请编号","SKU编号","商品名称","调整类型","调整幅度","基准需求","调整后需求测算","峰值上限","趋势方向","A4趋势合规","最终判定","处置动作","生效调整后需求"]
ws.cell(1,1,f"{ENTITY} · 调整后需求测算与生效桥接").font=TF
ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(cheaders))
for j,h in enumerate(cheaders,1): put(ws,3,j,h,bold=True,fill=HDR)
calc_map=[("A","A"),("B","B"),("C","C"),("D","D"),("E","E"),("F","P"),("G","R"),("H","Q"),("I","S"),("J","W"),("K","Z"),("L","AA"),("M","AB")]
for idx,a in enumerate(APPS_C):
    r=idx+4
    exp={"A":a["app_id"],"B":a["sku"],"C":a["name"],"D":a["adj_type"],"E":a["amp"],"F":a["base"],
         "G":a["adjusted"],"H":a["bound"],"I":a["trend_dir"],"J":"通过" if a["a4"] else "未通过",
         "K":a["verdict"],"L":ACTION[a["verdict"]],"M":a["adjusted"] if a["effective"] else 0}
    vals=[(f"='{DET}'!{src}{r}",exp[dst]) for dst,src in calc_map]
    fmts={5:PCT6,6:INT,7:INT,8:INT,13:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,16,1,"合计",bold=True)
put(ws,16,6,("=SUM(F4:F15)",sum(a["base"] for a in APPS_C)),fmt=INT,bold=True)
put(ws,16,7,("=SUM(G4:G15)",ADJ_ALL),fmt=INT,bold=True)
put(ws,16,13,("=SUM(M4:M15)",ADJ_EFFECTIVE),fmt=INT,bold=True)
put(ws,17,1,"未生效测算合计",bold=True); put(ws,17,7,("=G16-M16",ADJ_INEFFECTIVE),fmt=INT,bold=True)
for j,h in enumerate(["最终判定","申请数","测算合计","生效合计","占比"],1): put(ws,19,j,h,bold=True,fill=HDR)
for i,v in enumerate(VERDICTS):
    row=20+i
    vals=[v,(f"=COUNTIF({DET_VERDICT},A{row})",V_CNT[v]),
          (f"=SUMIF({DET_VERDICT},A{row},{DET_ADJ})",sum(a["adjusted"] for a in APPS_C if a["verdict"]==v)),
          (f"=SUMIF({DET_VERDICT},A{row},{DET_EFF})",sum(a["adjusted"] for a in APPS_C if a["verdict"]==v and a["effective"])),
          (f"=B{row}/$B$24",V_CNT[v]/12)]
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=PCT6 if j==5 else INT if j in (2,3,4) else None)
put(ws,24,1,"合计",bold=True); put(ws,24,2,("=SUM(B20:B23)",12),fmt=INT,bold=True)
put(ws,24,3,("=SUM(C20:C23)",ADJ_ALL),fmt=INT,bold=True); put(ws,24,4,("=SUM(D20:D23)",ADJ_EFFECTIVE),fmt=INT,bold=True)
put(ws,24,5,("=SUM(E20:E23)",1.0),fmt=PCT6,bold=True)
for j,h in enumerate(["校验项","左值","右值","差异","结果","说明"],1): put(ws,26,j,h,bold=True,fill=HDR)
cchecks=[
 ("申请总数","=COUNTA('申请逐项核验'!$A$4:$A$15)",12,12,"12份上调申请"),
 ("判定合计勾稽","=SUM(B20:B23)",12,"=COUNTA('申请逐项核验'!$A$4:$A$15)","四类判定合计=申请数"),
 ("测算合计勾稽","=G16",ADJ_ALL,f"=SUM({DET_ADJ})","计算表合计=逐项测算合计"),
 ("生效合计勾稽","=M16",ADJ_EFFECTIVE,f"=SUM({DET_EFF})","计算表生效=逐项生效合计"),
 ("未生效勾稽","=G17",ADJ_INEFFECTIVE,"=G16-M16","未生效=测算-生效"),
]
for row,(name,lf,lv,rf,note) in enumerate(cchecks,27):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT)
    put(ws,row,3,(rf,lv) if isinstance(rf,str) and rf.startswith("=") else rf,fmt=INT)
    put(ws,row,4,(f"=B{row}-C{row}",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[9,9,16,12,10,12,12,12,9,10,9,34,12]); wrap_all(ws,1)

# ===== 调整依据记录 =====
ws=wb.create_sheet(REC)
rheaders=["记录编号","申请编号","SKU编号","商品名称","调整类型","调整幅度","预售批次号","台账预售日均","预售依据判定","系数年份","台账系数","系数依据判定","A3依据完整","基准需求","调整后需求测算","生效调整后需求","核验判定","未通过要件","记录人","记录日期"]
ws.cell(1,1,f"{ENTITY} · 需求调整依据记录台账").font=TF
ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(rheaders))
for j,h in enumerate(rheaders,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,a in enumerate(APPS_C):
    r=idx+4; src=r
    daily_hit=BATCH[a["yj_ref"]]["daily"] if a["yj_ref"] in BATCH else "缺失"
    coef_hit=SKU[a["sku"]]["coefs"].get(a["coef_year"],"无记录")
    exp={"A":f"JL-2026-{idx+1:03d}","B":a["app_id"],"C":a["sku"],"D":a["name"],"E":a["adj_type"],"F":a["amp"],
         "G":a["yj_ref"],"H":daily_hit,"I":"通过" if a["a3a"] else "未通过","J":a["coef_year"],"K":coef_hit,
         "L":"通过" if a["a3b"] else "未通过","M":"通过" if a["a3"] else "未通过","N":a["base"],"O":a["adjusted"],
         "P":a["adjusted"] if a["effective"] else 0,"Q":a["verdict"],"R":",".join(a["failed"]) if a["failed"] else "无",
         "S":"需求计划师","T":RECORD_DATE}
    rec_map=[("A",None),("B","A"),("C","B"),("D","C"),("E","D"),("F","E"),("G","F"),("H","L"),("I","M"),("J","H"),
             ("K","N"),("L","O"),("M","V"),("N","P"),("O","R"),("P","AB"),("Q","Z"),("R","Y"),("S",None),("T",None)]
    vals=[]
    for dst,src_col in rec_map:
        if src_col is None:
            vals.append(exp[dst])
        elif dst in ("H","K"):
            miss="缺失" if dst=="H" else "无记录"
            vals.append((f'=IF(\'{DET}\'!{src_col}{src}>0,\'{DET}\'!{src_col}{src},"{miss}")',exp[dst]))
        else:
            vals.append((f"='{DET}'!{src_col}{src}",exp[dst]))
    fmts={6:PCT6,8:INT,10:INT,11:NUM2,14:INT,15:INT,16:INT,20:"yyyy-mm-dd"}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,16,1,"记录闭合",bold=True); ws.merge_cells("A16:T16")
put(ws,17,1,"记录数",bold=True); put(ws,17,2,("=COUNTA(B4:B15)",12),fmt=INT)
put(ws,17,3,"通过受理记录",bold=True); put(ws,17,4,(f'=COUNTIF(Q4:Q15,"通过受理")',5),fmt=INT)
put(ws,17,5,"非通过受理记录",bold=True); put(ws,17,6,("=B17-D17",7),fmt=INT)
put(ws,17,7,"未通过要件合计",bold=True); put(ws,17,8,("=SUM('申请逐项核验'!$X$4:$X$15)",8),fmt=INT)
put(ws,17,9,"差异",bold=True); put(ws,17,10,("=B17-D17-F17",0),fmt=INT)
put(ws,17,11,( '=IF(J17=0,"通过","失败")',"通过"))
autowidth(ws,[9,9,9,16,12,10,10,10,10,9,9,10,10,10,12,12,9,12,10,11]); wrap_all(ws,1); ws.freeze_panes="A4"

# ===== 判定分布与勾稽 =====
ws=wb.create_sheet(DIST)
ws.cell(1,1,f"{ENTITY} · 判定分布与要件统计闭合").font=TF; ws.merge_cells("A1:H1")
for j,h in enumerate(["最终判定","申请数","占比","申请编号","处置类别","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
for i,v in enumerate(VERDICTS):
    row=4+i
    vals=[v,(f"=COUNTIF({DET_VERDICT},A{row})",V_CNT[v]),(f"=B{row}/$B$8",V_CNT[v]/12),V_IDS[v],V_KIND[v],V_NOTE[v]]
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=PCT6 if j==3 else INT if j==2 else None)
put(ws,8,1,"合计",bold=True); put(ws,8,2,("=SUM(B4:B7)",12),fmt=INT,bold=True); put(ws,8,3,("=SUM(C4:C7)",1.0),fmt=PCT6,bold=True)
for j,h in enumerate(["核验项","通过数","未通过数","通过率"],1): put(ws,10,j,h,bold=True,fill=HDR)
for i,(name,col,key) in enumerate(CHECK_COLS):
    row=11+i
    vals=[name,(f"=COUNTIF('{DET}'!${col}$4:${col}$15,\"通过\")",CHECK_PASS[key]),
          (f"=COUNTIF('{DET}'!${col}$4:${col}$15,\"未通过\")",12-CHECK_PASS[key]),
          (f"=B{row}/(B{row}+C{row})",CHECK_PASS[key]/12)]
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=PCT6 if j==4 else INT if j in (2,3) else None)
put(ws,15,1,"合计",bold=True); put(ws,15,2,("=SUM(B11:B14)",40),fmt=INT,bold=True)
put(ws,15,3,("=SUM(C11:C14)",8),fmt=INT,bold=True); put(ws,15,4,("=B15/(B15+C15)",40/48),fmt=PCT6,bold=True)
for j,h in enumerate(["校验项","左值","右值","差异","结果","说明"],1): put(ws,17,j,h,bold=True,fill=HDR)
dchecks=[
 ("申请总数","=COUNTA('申请逐项核验'!$A$4:$A$15)",12,12,"与附件03一致"),
 ("核验项总数","=COUNTA('申请逐项核验'!$A$4:$A$15)*4",48,48,"12申请×4项"),
 ("要件判定合计","=B15+C15",48,"=B19","通过+未通过=48"),
 ("判定分布合计","=SUM(B4:B7)",12,"=COUNTA('申请逐项核验'!$A$4:$A$15)","四类互斥合计=申请数"),
 ("要件未通过合计","=SUM('申请逐项核验'!$X$4:$X$15)",8,"=C15","逐项未通过要件数合计=要件未通过数"),
 ("测算合计勾稽","='调整后需求计算'!G16",ADJ_ALL,f"=SUM({DET_ADJ})","计算表测算合计=逐项测算合计"),
 ("生效合计勾稽","='调整后需求计算'!M16",ADJ_EFFECTIVE,f"=SUM({DET_EFF})","计算表生效合计=逐项生效合计"),
 ("通过受理数勾稽",f'=COUNTIF({DET_VERDICT},"通过受理")',5,"=B4","判定分布=逐项判定"),
]
for row,(name,lf,lv,rf,note) in enumerate(dchecks,18):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT)
    put(ws,row,3,(rf,lv) if isinstance(rf,str) and rf.startswith("=") else rf,fmt=INT)
    put(ws,row,4,(f"=B{row}-C{row}",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[16,10,10,40,12,52,12,12,12,10,10,12,12]); wrap_all(ws,1)

# ===== 边界判例复核 =====
ws=wb.create_sheet(EDGE)
eh=["判例编号","判例场景","关联申请","判定规则","预期结果","实算结果","校验"]
ws.cell(1,1,f"{ENTITY} · 边界判例复核（含边界/超限/缺失/冲突/舍入）").font=TF
ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(eh))
for j,h in enumerate(eh,1): put(ws,3,j,h,bold=True,fill=HDR)
EDGE_CASES=[
 ("BP-01","幅度上限含边界：调整幅度30.00%恰等于大促活动放量上限30%","UR-003","A2上限含边界即通过；四项全过→通过受理","通过受理","Z",6),
 ("BP-02","幅度上限含边界：调整幅度25.00%恰等于节日礼赠上调上限25%","UR-008","A2上限含边界即通过；四项全过→通过受理","通过受理","Z",11),
 ("BP-03","幅度超上限：调整幅度35.00%>大促活动放量上限30%","UR-007","A2未通过→驳回（优先于其他项）","驳回","Z",10),
 ("BP-04","幅度超上限且依据不符：42.00%>30%且预售日均声称600≠台账622","UR-012","A2未通过→驳回，即使A3亦未通过仍判驳回","驳回","Z",15),
 ("BP-05","依据缺失：预售批次YJ-999与系数年份2026均无台账记录","UR-010","A3a/A3b均无命中→A3未通过→打回","打回","Z",13),
 ("BP-06","类型不合规：临时调拨不在调整类型白名单","UR-011","A1未通过→打回；A2按全局上限40%仍通过","打回","Z",14),
 ("BP-07","下降趋势方向冲突：近4周趋势-2.60%下降且上调18%>5%阈值","UR-004","A4a方向冲突→A4未通过→需复核","需复核","Z",7),
 ("BP-08","下降趋势方向冲突：近4周趋势-3.40%下降且上调22%>5%阈值","UR-005","A4a方向冲突→A4未通过→需复核","需复核","Z",8),
 ("BP-09","量级越界：调整后需求6348件>历史峰值最大5000×1.20=6000件","UR-009","A4b量级上限→A4未通过→需复核","需复核","Z",12),
 ("BP-10","舍入进位：5598×(1+25%)=6997.5→ROUND_HALF_UP→6998件","UR-008","调整后需求=ROUND(基准×(1+幅度),0) HALF_UP",6998,"R",11),
 ("BP-11","舍入进位：1500×(1+15.5%)=1732.5→ROUND_HALF_UP→1733件","UR-010","调整后需求=ROUND(基准×(1+幅度),0) HALF_UP",1733,"R",13),
]
EDGE_RESULTS=[]
for i,(bid,scene,app,rule,expected,col,src) in enumerate(EDGE_CASES):
    row=4+i; a=APPS_C[src-4]
    actual=a["verdict"] if col=="Z" else a["adjusted"]
    assert actual==expected,(bid,app,expected,actual)
    EDGE_RESULTS.append({"id":bid,"app":app,"expected":expected,"actual":actual,"ok":True})
    exp_cell=expected
    vals=[bid,scene,app,rule,exp_cell,(f"='{DET}'!{col}{src}",actual),(f'=IF(F{row}=E{row},"通过","失败")',"通过")]
    fmts={5:INT if not isinstance(expected,str) else None,6:INT if not isinstance(expected,str) else None}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,16,1,"校验通过数",bold=True); put(ws,16,7,("=COUNTIF(G4:G14,\"通过\")",11),fmt=INT,bold=True)
autowidth(ws,[8,44,9,44,10,10,8]); wrap_all(ws,1); ws.freeze_panes="A4"

# ===== 核验说明（规则+源数据快照） =====
ws=wb.create_sheet(NOTE)
ws.cell(1,1,f"{ENTITY} · 核验说明与源数据快照").font=TF; ws.merge_cells("A1:K1")
for j,h in enumerate(["项目","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("冻结时点与周期","冻结时点2026-10-25 18:00；双11峰值周2026-11-09~11-15，当日2026-11-11"),
 ("调整类型白名单","大促活动放量/预售爆款导入/渠道铺货上调/节日礼赠上调/新品首发放量"),
 ("幅度上限","大促活动放量30%/预售爆款导入35%/渠道铺货上调20%/节日礼赠上调25%/新品首发放量40%；上限含边界；无效类型按全局40%校验幅度"),
 ("A1类型合规","调整类型∈白名单五类，否则未通过"),
 ("A2幅度合规","0<调整幅度≤类型上限（无效类型按全局40%）；上限值本身通过"),
 ("A3依据完整","预售批次号在台账存在且属同一SKU、申报日均与台账日均差≤0.5件；系数年份有记录（2023/2024/2025）、申报系数与台账系数差≤0.005"),
 ("A4趋势合规","SKU近4周趋势为下降（≤-2%）且调整幅度>5%方向冲突；调整后需求≤该SKU历史峰值周最大销量×1.20"),
 ("判定优先级","驳回（A2未通过）>打回（A1或A3未通过）>需复核（仅A4未通过）>通过受理"),
 ("计算口径","调整后需求=ROUND(基准×(1+幅度),0) ROUND_HALF_UP；仅通过受理生效；幅度3位小数、比率6位小数、需求取整到个位"),
 ("平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(15,1,"SKU主数据快照（附件02只读镜像）").font=TF; ws.merge_cells("A15:H15")
for j,h in enumerate(["SKU编号","商品名称","品类","常规周基线件数","双11峰值周基准预测件数","历史峰值最大值","近4周趋势","趋势方向"],1): put(ws,16,j,h,bold=True,fill=HDR)
for row,s in enumerate(SKU.values(),17):
    vals=[s["id"],s["name"],s["cat"],s["norm"],s["base"],s["hist_max"],s["trend4w"],s["trend_dir"]]
    fmts={4:INT,5:INT,6:INT,7:PCT6}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(30,1,"预售批次快照（附件04只读镜像）").font=TF; ws.merge_cells("A30:G30")
for j,h in enumerate(["批次号","SKU编号","预售开始日","预售结束日","预售天数","日均件数","总量件数"],1): put(ws,31,j,h,bold=True,fill=HDR)
for row,b in enumerate(BATCH.values(),32):
    vals=[b["id"],b["sku"],b["start"],b["end"],b["days"],b["daily"],b["total"]]
    fmts={3:"yyyy-mm-dd",4:"yyyy-mm-dd",5:INT,6:INT,7:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(45,1,"历史大促系数与峰值台账快照（附件04只读镜像）").font=TF; ws.merge_cells("A45:D45")
for j,h in enumerate(["SKU编号","年份","大促系数","峰值周销量件数"],1): put(ws,46,j,h,bold=True,fill=HDR)
for row,(sid,y) in enumerate(HIST_ROWS,47):
    vals=[sid,y,SKU[sid]["coefs"][y],SKU[sid]["peaks"][y]]
    fmts={2:INT,3:NUM2,4:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(84,1,"上调申请快照（附件03只读镜像）").font=TF; ws.merge_cells("A84:K84")
for j,h in enumerate(["申请编号","SKU编号","商品名称","调整类型","调整幅度","预售批次号","声称预售日均","系数年份","声称系数","提交人","提交日期"],1): put(ws,85,j,h,bold=True,fill=HDR)
for row,a in enumerate(APPS_C,86):
    vals=[a["app_id"],a["sku"],a["name"],a["adj_type"],a["amp"],a["yj_ref"],a["claim_daily"],a["coef_year"],a["claim_coef"],a["submitter"],a["submit_date"]]
    fmts={5:PCT6,7:INT,9:NUM2,11:"yyyy-mm-dd"}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
autowidth(ws,[22,28,18,16,16,14,14,14,14,14,14]); wrap_all(ws,1)

# Save and independent readback validation.
BASE_TOTAL_CALC=sum(a["base"] for a in APPS_C)
name="双11大促前需求上调核验与调整依据记录.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
formula_semantics_max_error=validate_formula_semantics(wb)
save_cached(wb,path)
wv=openpyxl.load_workbook(path,data_only=True); wf=openpyxl.load_workbook(path,data_only=False)
actual_formulas=sum(1 for s in wf for row in s for c in row if c.data_type=="f")
assert actual_formulas == formula_count,(actual_formulas,formula_count)
errors=[]
for (s,coord),exp in EXPECT.items():
    got=wv[s][coord].value
    if got is None and isinstance(exp,str): got=""
    if isinstance(got,datetime): got=float(to_excel(got.date()))
    elif isinstance(got,date): got=float(to_excel(got))
    ok=(got == exp) if isinstance(exp,str) else (got is not None and abs(float(got)-float(exp)) < 1e-8)
    if not ok: errors.append((s,coord,exp,got))
assert not errors,errors[:10]
# Recompute verdicts and effective values from read-back check columns.
detail=wv[DET]
for idx,a in enumerate(APPS_C):
    row=idx+4
    u=detail.cell(row,21).value; t=detail.cell(row,20).value; v=detail.cell(row,22).value; w=detail.cell(row,23).value
    z=detail.cell(row,26).value; r=detail.cell(row,18).value; ab=detail.cell(row,28).value
    exp_verdict="驳回" if u=="未通过" else ("打回" if (t=="未通过" or v=="未通过") else ("需复核" if w=="未通过" else "通过受理"))
    assert z==exp_verdict,(row,z,exp_verdict)
    assert ab == (r if exp_verdict=="通过受理" else 0),(row,ab,r)
assert sum(wv[DIST].cell(rr,4).value for rr in range(18,26)) == 0
assert all(wv[DIST].cell(rr,5).value == "通过" for rr in range(18,26))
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
BASE_TOTAL=sum(a["base"] for a in APPS_C)
assert BASE_TOTAL == 61898,BASE_TOTAL
CLOSURE_DIFFS={
 "app_count":len(APPS_C)-12,
 "check_items":(TOTAL_PASS+TOTAL_FAIL)-TOTAL_CHECKS,
 "check_pass_cross":sum(CHECK_PASS.values())-TOTAL_PASS,
 "verdict_sum":CNT["通过受理"]+CNT["驳回"]+CNT["打回"]+CNT["需复核"]-len(APPS_C),
 "demand_split":ADJ_EFFECTIVE+ADJ_INEFFECTIVE-ADJ_ALL,
 "effective_bridge":ADJ_EFFECTIVE-sum(a["adjusted"] for a in APPS_C if a["effective"]),
 "a3_consistency":sum(1 for a in APPS_C if a["a3a"] and a["a3b"])-sum(1 for a in APPS_C if a["a3"]),
 "a4_consistency":sum(1 for a in APPS_C if a["a4_dir"] and a["a4_mag"])-sum(1 for a in APPS_C if a["a4"]),
 "edge_cases":len(EDGE_RESULTS)-len(EDGE_CASES),
 "presale_split":len(BATCH)-len(PRESALE),
 "hist_rows":len(HIST_ROWS)-36,
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

stats_core={
 "sku_total":12,"app_total":12,"check_total":TOTAL_CHECKS,
 "check_pass_total":TOTAL_PASS,"check_fail_total":TOTAL_FAIL,
 "check_pass_by_item":{k:CHECK_PASS[k] for k in ("A1","A2","A3","A4")},
 "sub_check_pass":dict(SUB_PASS),
 "verdict_counts":{v:CNT[v] for v in VERDICTS},
 "verdict_ids":{v:V_IDS[v].split("、") for v in VERDICTS},
 "verdict_pct6":{v:pct6(D(CNT[v])/D(12)) for v in VERDICTS},
 "base_total":BASE_TOTAL,"adjusted_total":ADJ_ALL,"effective_total":ADJ_EFFECTIVE,"ineffective_total":ADJ_INEFFECTIVE,
 "presale_batch_total":len(BATCH),"presale_total":PRESALE_TOTAL,
 "trend_dist":{"上升":TREND_DIST["上升"],"下降":TREND_DIST["下降"],"平稳":TREND_DIST["平稳"]},
 "edge_case_total":len(EDGE_CASES),"edge_case_pass":sum(1 for c in EDGE_RESULTS if c["ok"]),
 "type_cap":{k:float(v) for k,v in TYPES.items()},"global_cap":GLOBAL_CAP,"peak_band":PEAK_BAND,
 "tolerance":{"daily":EVIDENCE_DAILY_TOL,"coef":EVIDENCE_COEF_TOL,"trend_dir":TREND_DIR_LO,"trend_conflict_amp":TREND_CONFLICT_AMP},
 "freeze_text":FREEZE_TEXT,"w0_text":W0_TEXT,"d11_text":D11_TEXT,
}
TODAY=date.today().isoformat()

skill_desc="需求预测工作流是“需求计划、库存与补货”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“滚动计划周期或需求事件到达”启动，编排原子Skill并交付“形成可解释需求预测基线与调整值”。"
roles="需求计划师、供应计划师、商品计划师、销售与运营计划经理、库存计划师、首席供应链官、需求预测分析师、S&OP计划经理"
ability_options="记录需求调整依据 ||| 调整商品需求预测 ||| 识别商品需求异常 ||| 构建商品需求预测 ||| 评估需求预测误差"

prompt=f"""你是{ENTITY}需求计划师。双11大促前（冻结时点2026-10-25 18:00，峰值周2026-11-09~11-15，当日2026-11-11），销售运营侧对12个重点SKU提交了12份需求上调申请，需逐份执行类型/幅度/依据/趋势四项合规核验并记录调整依据，输出《双11大促前需求上调核验与调整依据记录.xlsx》，供双11基线冻结、补货排产与销售运营复核使用。

现提供：附件01调整核验任务书与规则（类型白名单与幅度上限、四项核验口径、判定优先级与统计闭合口径）；附件02 SKU基准需求预测台账（12个SKU的品类、常规周基线、双11峰值周基准预测、近4周趋势与历史峰值）；附件03需求上调申请清单（12份，含调整类型、幅度、预售批次引用、申报预售日均、系数年份与申报系数）；附件04预售与历史大促数据（12条预售批次、36条历史大促系数与峰值台账）；附件05判定矩阵与统计口径。

请完成：①按四项核验逐份判定：A1调整类型合规（白名单五类）、A2幅度合规（0<幅度≤类型上限，无效类型按全局40%）、A3依据完整（预售批次存在且属同SKU、申报日均与台账差≤0.5件；系数年份有记录、申报系数与台账差≤0.005）、A4趋势合规（下降趋势≤-2%且幅度>5%方向冲突、调整后需求≤历史峰值最大×1.20）；②按优先级判定最终结论：驳回（A2未通过）>打回（A1或A3未通过）>需复核（仅A4未通过）>通过受理；③计算调整后需求=ROUND(基准×(1+幅度),0) ROUND_HALF_UP，仅通过受理生效；④输出逐项核验、调整后需求计算、调整依据记录、判定分布与勾稽、边界判例复核与核验说明，完成12申请、48核验项、四类判定与需求合计闭合。

注意：本题做销售侧上调申请的合规核验与依据记录，不做异常识别扫描（与同波T3「识别商品需求异常」区隔）、不做常规滚动周期受理判定与审批分级（与同波T2「记录需求调整依据」变体B区隔）、不执行预测调整计算（与同波T4「调整商品需求预测」区隔）。幅度3位小数、比率6位小数、调整后需求取整到个位；所有数字须可由附件01~05独立复算。"""

golden=f"""《双11大促前需求上调核验与调整依据记录》目标结论
（{ENTITY} · 双11大促前 · 冻结时点2026-10-25 18:00 · 峰值周2026-11-09~11-15）

一、总体结论
12份上调申请完成A1~A4四项核验共48项，通过40项、未通过8项。最终判定为通过受理5份、驳回2份、打回2份、需复核3份，合计12份。调整后需求测算合计{ADJ_ALL}件，其中通过受理生效{ADJ_EFFECTIVE}件、驳回/打回/需复核不生效{ADJ_INEFFECTIVE}件。

二、四项核验结果
A1类型合规通过{CHECK_PASS["A1"]}份，仅UR-011「临时调拨」不在白名单未通过；A2幅度合规通过{CHECK_PASS["A2"]}份，UR-007（35.00%>30%）与UR-012（42.00%>30%）超上限未通过；A3依据完整通过{CHECK_PASS["A3"]}份，UR-010（批次YJ-999与系数年份2026均无记录）与UR-012（申报日均600≠台账622）未通过；A4趋势合规通过{CHECK_PASS["A4"]}份，UR-004/UR-005下降趋势方向冲突与UR-009量级越界未通过。

三、判定优先级判例
驳回优先：UR-012幅度超限与依据不符并存仍判驳回；UR-007幅度35.00%超大促活动放量上限30%驳回。打回：UR-010依据缺失、UR-011类型不合规。需复核：UR-004（-2.60%趋势+18%上调）、UR-005（-3.40%趋势+22%上调）方向冲突，UR-009调整后6348件超上限6000件量级越界。通过受理：UR-001/UR-002/UR-003/UR-006/UR-008。

四、边界判例
UR-003幅度30.00%恰等于大促活动放量上限、UR-008幅度25.00%恰等于节日礼赠上调上限，均按上限含边界通过受理。舍入判例：UR-008测算6997.5→6998件、UR-010测算1732.5→1733件，均按ROUND_HALF_UP进位。

五、交付要求
交付物须保留12份申请逐项四核验、判定优先级、调整后需求测算与生效值、依据台账命中值与勾稽差；校验表须闭合12申请、48核验项、四类判定12份、测算{ADJ_ALL}件、生效{ADJ_EFFECTIVE}件，所有勾稽差为0。"""

steps=[
 "锁定口径：以2026-10-25 18:00为冻结时点，双11峰值周2026-11-09~11-15（当日2026-11-11）；对象=附件03全部12份上调申请；类型白名单、幅度上限与判定优先级以附件01为准。",
 "核验调整类型与幅度：A1校验调整类型∈白名单五类；A2校验0<幅度≤类型上限（无效类型按全局40%），上限值本身通过。",
 "核验调整依据：A3a按预售批次号+SKU双条件命中台账日均，申报日均差≤0.5件；A3b按SKU+系数年份命中台账系数，申报系数差≤0.005；A3为两者合取。",
 "核验趋势合规：A4a下降趋势（≤-2%）且幅度>5%方向冲突；A4b调整后需求≤历史峰值最大×1.20；A4为两者合取。",
 "判定最终结论与计算需求：按驳回>打回>需复核>通过受理优先级判定；调整后需求=ROUND(基准×(1+幅度),0) ROUND_HALF_UP，仅通过受理生效。",
 "编制记录与闭合：输出逐项核验、需求计算、依据记录、判定分布、边界判例与勾稽；复核12申请、48核验项、四类判定与需求合计勾稽差为0。",
]

rubrics=[
 ["四项合规核验完整且口径正确","12份申请均须完成A1~A4判定，共48项；通过40项、未通过8项；不得跳过任一核验或用总评替代逐项判定","上调申请核验是多门禁组合，逐项判定决定驳回/打回/复核/受理","附件01核验规则、交付物申请逐项核验/判定分布与勾稽","A1~A4通过数为11/10/10/9，合计40；判定项48，容差±0","允许调整列顺序，但每项核验、每份申请结果和依据字段必须可追溯","只给最终判定不列四项核验、或合并A3a/A3b与A4a/A4b——核验失败"],
 ["调整类型合规与幅度上限边界正确","UR-003幅度30.00%恰等于大促活动放量上限、UR-008幅度25.00%恰等于节日礼赠上调上限均应通过受理；UR-007 35.00%、UR-012 42.00%超各自上限驳回","幅度上限含边界，恰等于上限视为通过；超上限一票驳回","附件01类型与幅度上限、交付物申请逐项核验/边界判例复核","边界通过2份（UR-003/UR-008）、超限驳回2份（UR-007/UR-012），容差±0","允许用MIN/IF表达上限判断，但边界包含与超限判定必须一致","把30.00%/25.00%误判超限、或让42.00%通过——边界错误"],
 ["无效类型幅度校验口径正确","类型不在白名单时A1未通过，但A2仍按全局上限40%校验：UR-011临时调拨幅度20.00%≤40%幅度合规通过","无效类型不豁免幅度校验，避免类型错误掩盖幅度风险","附件01核验规则、交付物申请逐项核验","UR-011 A1未通过、A2通过；全局上限40%，容差±0.000001","允许把无效类型幅度上限标注为全局40%或单列说明，但判定结果不得改变","对无效类型跳过幅度校验或误用其名义上限——口径错误"],
 ["预售与系数依据核验正确","UR-010预售批次YJ-999与系数年份2026均无台账记录→A3未通过打回；UR-012申报日均600件与台账622件差22件>0.5件→A3未通过","依据须双源命中且容差内，缺批次/缺年份/数值不符均判未通过","附件04预售与历史大促台账、交付物申请逐项核验/调整依据记录","预售日均容差0.5件、系数容差0.005；UR-010/UR-012 A3未通过，容差±0","允许另设证据矩阵，但批次+SKU与SKU+年份双条件及容差不得改变","只核批次号不核SKU归属、容差用错或漏判UR-012日均差——依据核验失败"],
 ["下降趋势方向冲突判定正确","FB-240近4周趋势-2.60%、TY-48 -3.40%为下降趋势（≤-2%），正向上调18%/22%均>5%阈值→A4未通过需复核","下降趋势中的大幅正向上调信号矛盾，须人工复核而非直接受理","附件02趋势方向、交付物申请逐项核验/边界判例复核","下降趋势阈值-2%、幅度冲突阈值5%；UR-004/UR-005需复核，容差±0","允许把平稳趋势（如-1.9%）与下降趋势区分，但阈值与方向不得改变","把下降趋势上调当正常受理、或漏掉5%幅度阈值——方向冲突漏判"],
 ["调整后需求量级上限核验正确","NK-01调整后需求6348件>历史峰值最大5000×1.20=6000件→A4b未通过需复核；其余申请均在量级带内","历史峰值×1.20是防超卖的量级护栏，越界须复核","附件02历史峰值、交付物申请逐项核验/边界判例复核","量级上限系数1.20；UR-009测算6348>上限6000需复核，容差±0件","允许把上限系数参数化，但1.20口径与越界判定不得改变","不核量级上限、或把6348误判为通过——量级核验失败"],
 ["调整后需求计算与舍入正确","调整后需求=ROUND(基准×(1+幅度),0) ROUND_HALF_UP；UR-008 6997.5→6998、UR-010 1732.5→1733进位；仅通过受理生效","计算口径决定双11基线取值，舍入方向影响件数","交付物调整后需求计算/申请逐项核验","测算合计81011件、生效合计50392件、未生效30619件，容差±0件","允许先乘后舍入或分步计算，但ROUND_HALF_UP与生效口径不得改变","用银行家舍入、把驳回/打回/复核值计入生效——计算错误"],
 ["判定优先级与互斥分类正确","驳回（A2未通过）>打回（A1或A3未通过）>需复核（仅A4未通过）>通过受理；UR-012幅度超限与依据不符并存仍判驳回；四类合计12","优先级保证硬错误（幅度）先于补正类错误（类型/依据）与复核类错误","附件01判定矩阵、交付物判定分布与勾稽","判定分布通过受理5/驳回2/打回2/需复核3，合计12，容差±0","允许调整判定标签文案，但四类互斥、优先级顺序与计数不得改变","颠倒优先级、让UR-012判打回、或四类合计不闭合——判定错误"],
 ["统计闭合、舍入与精度正确","12申请、48核验项、判定5/2/2/3合计12；测算81011件、生效50392件、未生效30619件勾稽差0；幅度3位小数、比率6位小数","审计底稿必须可复算，勾稽差与精度直接影响双11基线可信度","附件05统计闭合口径、交付物判定分布与勾稽/调整后需求计算","占比41.666667%/16.666667%/16.666667%/25.000000%；测算-生效-未生效=0，容差±0","允许增加更多校验项，但不得改变分母、精度或互斥分类","百分比只留2位、用银行家舍入、类别重叠或勾稽差非零——统计错误"],
 ["双11需求治理洞察与执行建议（加分项）","提出至少1条基于实算结果的治理建议，如3份需复核申请提交S&OP前复核、2份驳回退回销售运营重报、NK-01基准预测偏激进需回看模型、下降趋势SKU上调集中在FB-240/TY-48建议复核大促备货节奏","加分项考察把核验底稿转化为大促治理和S&OP决策的能力","交付物结论总览/判定分布与勾稽/边界判例复核","建议必须引用具体申请编号、SKU、幅度或需求量，不得为空泛表述","允许其他等价洞察，如按驳回类型优化申请模板或按量级越界设置预警","只复述结论、无数据支撑，或建议绕过核验规则直接上调——不构成加分"],
]

spec={
 "tid":TID,"s2":"需求预测工作流","s3":"记录需求调整依据","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"8年母婴零售需求计划与预测经验，主导大促滚动计划与销售侧需求调整治理；熟悉需求上调申请受理、调整类型/幅度/依据/趋势四项合规核验、预售与历史大促系数取证、调整后需求测算与依据记录编制；能够把销售运营侧申请转化为可审计、可复算、可追责的调整依据记录。",
 "prompt":prompt,
 "attach_list":"附件01_调整核验任务书与规则.xlsx；附件02_SKU基准需求预测台账.xlsx；附件03_需求上调申请清单.xlsx；附件04_预售与历史大促数据.xlsx；附件05_判定矩阵与统计口径.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为上调申请核验不是单表判定。附件01固化类型白名单、幅度上限、四项核验口径、判定优先级与统计闭合口径；附件02提供12个SKU的基准预测、历史峰值与趋势方向；附件03提供12份申请的类型/幅度/依据引用/申报值；附件04提供12条预售批次与36条历史大促系数台账；附件05提供判定矩阵与勾稽口径。缺任一附件，类型/幅度/依据/趋势核验或需求合计均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"双11大促前需求上调核验与调整依据记录.xlsx（deliverables/，7个工作表：结论总览/申请逐项核验/调整后需求计算/调整依据记录/判定分布与勾稽/边界判例复核/核验说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含7张工作表：总览给出冻结时点、阈值、判定分布与需求合计；申请逐项核验保留12行×28列全管线（命中值→四项核验→优先级判定→生效值）；调整后需求计算桥接测算/生效/未生效合计；调整依据记录保留台账命中值与判定依据；判定分布与勾稽闭合48核验项与四类判定；边界判例复核11条含边界/舍入判例；说明表保存规则快照与源数据镜像。该底稿是双11基线冻结与补货排产的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"需求计划师"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="记录需求调整依据 \\|\\|\\| 调整商品需求预测 \\|\\|\\| 识别商品需求异常 \\|\\|\\| 构建商品需求预测 \\|\\|\\| 评估需求预测误差 [5/5]"
task_md=f'''---
title: 记录需求调整依据 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 记录需求调整依据 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 需求预测工作流 |
| 三级Skill | 记录需求调整依据 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 双11大促前销售运营侧需求上调申请核验。冻结时点2026-10-25 18:00，峰值周2026-11-09~11-15（当日2026-11-11）。销售运营侧对12个重点SKU提交12份上调申请，本题逐份执行类型/幅度/依据/趋势四项合规核验，按驳回>打回>需复核>通过受理优先级判定，计算调整后需求并输出调整依据记录。

## 与同波其他题区隔

- 本题是「记录需求调整依据」P1题（组一变体A meta，域名「需求计划、库存与补货」），做**上调申请合规核验+依据记录+调整后需求值**。
- 与T2「记录需求调整依据」同s3但不同meta变体：T2为组二变体B（域名「需求计划与预测」），场景是常规滚动周期调整申请受理判定+审批分级；本题是大促脉冲上调核验，不做审批分级。
- 与T3「识别商品需求异常」、T4「调整商品需求预测」不同：本题不做异常识别扫描、不执行预测调整计算，只做申请核验与依据记录。
- 场景锚点是双11大促前销售侧上调，不是常规滚动周期、异常扫描或误差评估。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一变体A契约；`ability_pick=[0,1,2,3,4]`，构建器合成 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 申请：{stats_core["app_total"]}份；核验项：{TOTAL_CHECKS}项（A1~A4），通过{TOTAL_PASS}、未通过{TOTAL_FAIL}。
- 四项核验通过数：A1 {CHECK_PASS["A1"]}、A2 {CHECK_PASS["A2"]}、A3 {CHECK_PASS["A3"]}、A4 {CHECK_PASS["A4"]}。
- 判定：通过受理{CNT["通过受理"]}、驳回{CNT["驳回"]}、打回{CNT["打回"]}、需复核{CNT["需复核"]}，合计{sum(CNT.values())}。
- 需求：基数{BASE_TOTAL}件、测算{ADJ_ALL}件、生效{ADJ_EFFECTIVE}件、未生效{ADJ_INEFFECTIVE}件。
- 判例：边界通过UR-003/UR-008、超限驳回UR-007/UR-012、依据缺失打回UR-010、类型不合规打回UR-011、趋势冲突需复核UR-004/UR-005、量级越界需复核UR-009、舍入UR-008/UR-010。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_调整核验任务书与规则.xlsx、附件02_SKU基准需求预测台账.xlsx、附件03_需求上调申请清单.xlsx、附件04_预售与历史大促数据.xlsx、附件05_判定矩阵与统计口径.xlsx
- `deliverables/`（1）：双11大促前需求上调核验与调整依据记录.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 记录需求调整依据 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 记录需求调整依据

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 需求预测工作流 |
| 三级Skill | 记录需求调整依据 |
| 场景 | 双11大促前销售侧上调申请：12个SKU、12份申请、四项合规核验、判定优先级、调整后需求与依据记录 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：记录需求调整依据、调整商品需求预测、识别商品需求异常、构建商品需求预测、评估需求预测误差。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 冻结时点：2026-10-25 18:00；双11峰值周2026-11-09~11-15，当日2026-11-11。
- 对象：12个SKU（附件02）、12份上调申请（附件03）、12条预售批次与36条历史大促系数（附件04）。
- 核验：A1类型合规、A2幅度合规、A3依据完整、A4趋势合规，共48项。
- 判定优先级：驳回（A2未通过）>打回（A1或A3未通过）>需复核（仅A4未通过）>通过受理。
- 计算：调整后需求=ROUND(基准×(1+幅度),0) ROUND_HALF_UP，仅通过受理生效。
- 判例：幅度上限含边界（UR-003/UR-008）、超限驳回（UR-007/UR-012）、依据缺失打回（UR-010）、类型不合规打回（UR-011）、趋势方向冲突需复核（UR-004/UR-005）、量级越界需复核（UR-009）、舍入进位（UR-008/UR-010）。

## 与同波题目的实质区隔

本题是「记录需求调整依据」P1题（组一变体A meta）。与T2同s3但不同meta变体：T2=组二变体B（域名「需求计划与预测」）常规滚动周期受理判定+审批分级，本题=组一变体A（域名「需求计划、库存与补货」）大促脉冲上调核验+依据记录。与T3「识别商品需求异常」不同：本题不做异常识别扫描；与T4「调整商品需求预测」不同：本题不执行预测调整计算，只做申请核验与依据记录输出。

## 关键数字（stats.json实算）

- 规模：SKU{stats_core["sku_total"]}、申请{stats_core["app_total"]}、核验项{TOTAL_CHECKS}、预售批次{stats_core["presale_batch_total"]}、历史系数{len(HIST_ROWS)}。
- 核验：通过{TOTAL_PASS}、未通过{TOTAL_FAIL}；A1~A4通过数{CHECK_PASS["A1"]}/{CHECK_PASS["A2"]}/{CHECK_PASS["A3"]}/{CHECK_PASS["A4"]}。
- 判定：通过受理{CNT["通过受理"]}（{V_IDS["通过受理"]}）、驳回{CNT["驳回"]}（{V_IDS["驳回"]}）、打回{CNT["打回"]}（{V_IDS["打回"]}）、需复核{CNT["需复核"]}（{V_IDS["需复核"]}）；合计{sum(CNT.values())}，闭合差{CLOSURE_DIFFS["verdict_sum"]}。
- 需求：基数{BASE_TOTAL}件、测算{ADJ_ALL}件、生效{ADJ_EFFECTIVE}件、未生效{ADJ_INEFFECTIVE}件；闭合差{CLOSURE_DIFFS["demand_split"]}。
- 趋势分布：上升{TREND_DIST["上升"]}、下降{TREND_DIST["下降"]}、平稳{TREND_DIST["平稳"]}。
- 边界判例：{len(EDGE_CASES)}条全部通过（含边界2、超限2、缺失1、类型1、冲突2、量级1、舍入2）。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_调整核验任务书与规则.xlsx、附件02_SKU基准需求预测台账.xlsx、附件03_需求上调申请清单.xlsx、附件04_预售与历史大促数据.xlsx、附件05_判定矩阵与统计口径.xlsx
- deliverables/：双11大促前需求上调核验与调整依据记录.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"freeze_date":FREEZE.isoformat(),"freeze_text":FREEZE_TEXT,
 "w0_text":W0_TEXT,"d11_text":D11_TEXT,"record_date":RECORD_DATE.isoformat(),
 "type_cap":{k:float(v) for k,v in TYPES.items()},"global_cap":GLOBAL_CAP,"peak_band":PEAK_BAND,
 "tolerance":{"daily":EVIDENCE_DAILY_TOL,"coef":EVIDENCE_COEF_TOL,"trend_dir":TREND_DIR_LO,"trend_conflict_amp":TREND_CONFLICT_AMP},
 "sku_summary":{s["id"]:dict(name=s["name"],cat=s["cat"],norm=s["norm"],base=s["base"],hist_max=s["hist_max"],bound=s["bound"],trend4w=s["trend4w"],trend_dir=s["trend_dir"],peak_coef=round(s["peak_coef"],4)) for s in SKU.values()},
 "app_summary":{a["app_id"]:dict(sku=a["sku"],name=a["name"],adj_type=a["adj_type"],amp=a["amp"],yj_ref=a["yj_ref"],claim_daily=a["claim_daily"],coef_year=a["coef_year"],claim_coef=a["claim_coef"],submitter=a["submitter"],submit_date=a["submit_date"].isoformat(),a1=a["a1"],a2=a["a2"],a3a=a["a3a"],a3b=a["a3b"],a3=a["a3"],a4_dir=a["a4_dir"],a4_mag=a["a4_mag"],a4=a["a4"],failed=a["failed"],adjusted=a["adjusted"],bound=a["bound"],verdict=a["verdict"],effective=a["effective"]) for a in APPS_C},
 "presale_ledger":{b["id"]:dict(sku=b["sku"],start=b["start"].isoformat(),end=b["end"].isoformat(),days=b["days"],daily=b["daily"],total=b["total"]) for b in BATCH.values()},
 "edge_cases":EDGE_RESULTS,
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"demand_rounding":"ROUND_HALF_UP到个位","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","verdicts":stats["verdict_counts"],"check_pass_total":TOTAL_PASS,"adjusted_total":ADJ_ALL,"effective_total":ADJ_EFFECTIVE},ensure_ascii=False))
