#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037483141304107 门店客流转化周度监控。"""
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

TID = "7709037483141304107"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
WEEK_START, WEEK_END = date(2026, 11, 16), date(2026, 11, 22)
LW_START, LW_END = date(2026, 11, 9), date(2026, 11, 15)
LY_START, LY_END = date(2025, 11, 17), date(2025, 11, 23)
DAYS = [WEEK_START + timedelta(days=i) for i in range(7)]
WDAY = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"

# 类型基准：门店类型 -> (基准转化率, 基准会员渗透率)
BENCH = {"旗舰店": (0.18, 0.50), "标准店": (0.15, 0.45), "社区店": (0.12, 0.40)}

# 门店主数据：id, 名称, 大区, 类型, 开业日期, 周转面积,
# 上周客流/成交/金额, 去年同期客流/成交/金额,
# 本周有效口径目标 foot/ord/gmv/mem/mvg（缺陷处理后）
STORES = [
 ("S01","棉朵BloomBaby上海徐汇旗舰店","华东","旗舰店","2019-06-18",680,2050,389,128370,1900,356,117500,(2200,420,138600,215,74175)),
 ("S02","棉朵BloomBaby杭州西湖标准店","华东","标准店","2020-06-20",420,1580,224,70560,1750,240,75600,(1600,228,71820,108,36720)),
 ("S03","棉朵BloomBaby南京新街口社区店","华东","社区店","2021-09-11",260,1350,133,39235,1400,136,40230,(1150,120,35400,46,14260)),
 ("S04","棉朵BloomBaby广州天河旗舰店","华南","旗舰店","2019-11-02",720,1980,368,125120,1850,348,118400,(2050,390,132600,198,68310)),
 ("S05","棉朵BloomBaby深圳南山社区店","华南","社区店","2022-04-18",240,1350,116,34800,1500,127,38000,(1050,95,28500,33,10890)),
 ("S06","棉朵BloomBaby珠海情侣路标准店","华南","标准店","2021-01-25",380,1600,196,62720,1700,205,65450,(1450,180,57600,74,24790)),
 ("S07","棉朵BloomBaby北京朝阳旗舰店","华北","旗舰店","2018-12-08",750,1740,253,82225,1900,277,90080,(1750,255,82875,118,40120)),
 ("S08","棉朵BloomBaby天津滨江标准店","华北","标准店","2020-10-30",400,1620,257,86095,1550,239,80110,(1700,275,92125,130,44200)),
 ("S09","棉朵BloomBaby石家庄长安社区店","华北","社区店","2022-08-14",230,1150,123,37515,1700,135,41060,(1200,105,32025,40,13200)),
 ("S10","棉朵BloomBaby成都春熙路旗舰店","西南","旗舰店","2019-05-19",700,2150,413,142485,1950,375,129380,(2300,450,155250,230,79350)),
 ("S11","棉朵BloomBaby重庆观音桥标准店","西南","标准店","2021-07-04",390,1500,202,66660,1600,211,69670,(1400,190,62700,62,21080)),
 ("S12","棉朵BloomBaby昆明南屏社区店","西南","社区店","2023-02-11",250,1100,124,37200,1180,116,34860,(1080,122,36600,52,17680)),
]
FIELDS = ["foot","ord","gmv","mem","mvg"]

# 数据质量缺陷台账：id, 门店, 日期, 类型, 涉及字段, 原始值说明, 处理方式,
# 调整客流/成交/金额/会员单数/会员金额, 复核状态, 备注
DEFECTS = [
 ("QC-01","S05","2026-11-18","客流缺失","客流","当日客流计数为0但当日POS成交单数大于0，疑似客流计数器未上报","回补",180,0,0,0,0,"已闭环","POS客流计数器故障，按近4周周三均值回补180人次"),
 ("QC-02","S09","2026-11-20","重复上报","客流","当日客流700人次显著高于该店其他营业日，门店日报重复提交","剔除多报部分",-350,0,0,0,0,"已闭环","剔除重复上报的350人次，保留真实350人次"),
 ("QC-03","S09","2026-11-19","记录缺失","全部字段","当日门店未上报任何客流成交数据","回补",160,14,4300,6,1900,"已闭环","按近4周周四均值回补客流160人次、成交14笔、金额4300元、会员6笔/1900元"),
 ("QC-04","S11","2026-11-21","会员口径冲突","会员单数/会员金额","当日会员单数22笔大于POS成交单数14笔，会员系统口径冲突","剔除该日会员口径",0,0,0,-22,-7040,"已闭环","会员系统重复计入该日会员订单，剔除该日会员口径22笔/7040元"),
 ("QC-05","S03","2026-11-22","客流异常值","全部字段","当日客流计数为-28人次（负值异常），整日数据不可用","剔除该日",28,-17,-5200,-6,-1900,"已闭环","客流计数异常产生负值，剔除当日全部字段并按规则回补"),
 ("QC-06","S12","2026-11-22","会员金额缺失","会员金额","当日会员单数9笔但会员金额为0元，金额回传缺失","待复核",0,0,0,0,0,"待复核","会员金额同步延迟，待门店与会员系统核对后定稿"),
 ("QC-07","S01","2026-11-16","客流激增确认","客流","当日客流486人次高于门店日均约55%，系周一会员日活动","确认原值有效",0,0,0,0,0,"已闭环","周一会员日活动带来真实客流，人工复核确认无误"),
]
# 日明细覆盖缺口：S09 周四(2026-11-19)整日无记录
MISSING_DAYS = {"S09": {3}}
# 日明细行内覆写值（缺陷当日的原始上报值）
DAY_OVERRIDES = {
 "S01": {0: {"foot": 486}},
 "S03": {6: {"foot": -28, "ord": 17, "gmv": 5200, "mem": 6, "mvg": 1900}},
 "S05": {2: {"foot": 0}},
 "S09": {4: {"foot": 700}},
 "S11": {5: {"ord": 14, "mem": 22, "mvg": 7040}},
 "S12": {6: {"mvg": 0}},
}

# 干预规则：等级 -> (干预动作, 责任岗位, SLA天数, 优先级)
GRADE_RULES = [
 ("A健康","维持正常运营；记录转化与会员打法，纳入区域标杆复盘","店长",7,4),
 ("B关注","店长周度复盘环比与转化漏斗；排查客流-成交断点，提交1条改善动作","区域运营负责人",7,3),
 ("C预警","48小时内提交改善计划；区域运营介入诊断，排查活动执行与数据质量","区域运营负责人",3,2),
 ("D高危","24小时应急响应；暂停非必要投入排查根因，总部资源支持并每日数据日报","区域运营经理",1,1),
]
GRADE_ORDER = ["D高危","C预警","B关注","A健康"]

# ---------- 生成日明细与有效指标 ----------
WD_W = [0.125, 0.115, 0.115, 0.13, 0.15, 0.175, 0.19]  # 周一~周日权重，合计1.0

def dist(total, days, fixed):
    """把 total 按星期权重分摊到 days，fixed={day_idx:value} 先扣除。"""
    rem_days = [d for d in days if d not in fixed]
    rem_total = total - sum(fixed.values())
    wsum = sum(WD_W[d] for d in rem_days)
    vals, acc = {}, 0
    for i, d in enumerate(rem_days):
        if i == len(rem_days) - 1:
            vals[d] = rem_total - acc
        else:
            v = int(rem_total * WD_W[d] / wsum)
            vals[d] = v
            acc += v
    vals.update(fixed)
    return vals

def field_adj(sid, field):
    return sum(a for d in DEFECTS if d[1] == sid and d[12] == "已闭环"
               for a in [dict(zip(FIELDS, d[7:12]))[field]])

DAILY = []  # (sid, date, weekday, foot, ord, gmv, mem, mvg)
for s in STORES:
    sid = s[0]
    eff = dict(zip(FIELDS, s[12]))
    days = [i for i in range(7) if i not in MISSING_DAYS.get(sid, set())]
    ovr = DAY_OVERRIDES.get(sid, {})
    per_field = {}
    for f in FIELDS:
        raw_total = eff[f] - field_adj(sid, f)
        fixed = {di: ovr[di][f] for di in ovr if f in ovr[di]}
        per_field[f] = dist(raw_total, days, fixed)
        assert sum(v for k, v in per_field[f].items() if k in days) == raw_total, (sid, f)
    for di in days:
        DAILY.append((sid, DAYS[di], WDAY[di],
                      per_field["foot"][di], per_field["ord"][di], per_field["gmv"][di],
                      per_field["mem"][di], per_field["mvg"][di]))
assert len(DAILY) == 83, len(DAILY)

# 有效指标（= 原始周合计 + 已闭环调整合计）
def eff_metric(sid, field):
    raw = sum(r[3 + FIELDS.index(field)] for r in DAILY if r[0] == sid)
    return raw + field_adj(sid, field)

ST = {}
for s in STORES:
    sid = s[0]
    st = dict(id=sid, name=s[1], region=s[2], stype=s[3], open_date=dt(s[4]), area=s[5],
              lw_foot=s[6], lw_ord=s[7], lw_gmv=s[8], ly_foot=s[9], ly_ord=s[10], ly_gmv=s[11])
    for i, f in enumerate(FIELDS):
        st[f] = eff_metric(sid, f)
        st["raw_" + f] = sum(r[3 + i] for r in DAILY if r[0] == sid)
        st["adj_" + f] = field_adj(sid, f)
    st["conv"] = st["ord"] / st["foot"]
    st["aov"] = st["gmv"] / st["ord"]
    st["memp"] = st["mem"] / st["ord"]
    st["lw_conv"] = st["lw_ord"] / st["lw_foot"]
    st["foot_mom"] = (st["foot"] - st["lw_foot"]) / st["lw_foot"]
    st["ord_mom"] = (st["ord"] - st["lw_ord"]) / st["lw_ord"]
    st["gmv_mom"] = (st["gmv"] - st["lw_gmv"]) / st["lw_gmv"]
    st["foot_yoy"] = (st["foot"] - st["ly_foot"]) / st["ly_foot"]
    st["ord_yoy"] = (st["ord"] - st["ly_ord"]) / st["ly_ord"]
    st["gmv_yoy"] = (st["gmv"] - st["ly_gmv"]) / st["ly_gmv"]
    st["conv_mom"] = (st["conv"] - st["lw_conv"]) / st["lw_conv"]
    bc, bm = BENCH[s[3]]
    st["bench_conv"], st["bench_mem"] = bc, bm
    st["conv_hit"] = st["conv"] / bc
    st["memp_hit"] = st["memp"] / bm
    # 健康度得分（与工作表 IF 阶梯一致）
    st["s_conv"] = 40 if st["conv_hit"] >= 1 else 32 if st["conv_hit"] >= 0.9 else 24 if st["conv_hit"] >= 0.8 else 12
    st["s_mom"] = 20 if st["ord_mom"] >= 0.05 else 15 if st["ord_mom"] >= 0 else 10 if st["ord_mom"] >= -0.1 else 5
    st["s_yoy"] = 20 if st["gmv_yoy"] >= 0.1 else 15 if st["gmv_yoy"] >= 0 else 10 if st["gmv_yoy"] >= -0.15 else 5
    st["s_mem"] = 20 if st["memp_hit"] >= 1 else 16 if st["memp_hit"] >= 0.9 else 10 if st["memp_hit"] >= 0.8 else 4
    st["score"] = st["s_conv"] + st["s_mom"] + st["s_yoy"] + st["s_mem"]
    st["grade"] = "A健康" if st["score"] >= 80 else "B关注" if st["score"] >= 65 else "C预警" if st["score"] >= 50 else "D高危"
    # 异常标记 N1~N6
    st["anom"] = {
        "N1": 1 if st["foot_mom"] < -0.2 else 0,
        "N2": 1 if st["ord_mom"] < -0.15 else 0,
        "N3": 1 if st["conv_mom"] < -0.15 else 0,
        "N4": 1 if st["foot_yoy"] < -0.25 else 0,
        "N5": 1 if st["gmv_yoy"] < -0.2 else 0,
        "N6": 1 if sum(1 for d in DEFECTS if d[1] == sid and d[12] == "待复核") > 0 else 0,
    }
    st["anom_cnt"] = sum(st["anom"].values())
    st["anom_tag"] = "多指标异常" if st["anom_cnt"] >= 3 else "单项异常" if st["anom_cnt"] >= 1 else "无异常"
    st["def_cnt"] = sum(1 for d in DEFECTS if d[1] == sid)
    st["def_open"] = sum(1 for d in DEFECTS if d[1] == sid and d[12] == "待复核")
    st["def_closed"] = st["def_cnt"] - st["def_open"]
    ST[sid] = st

MVALUES = [ST[s[0]] for s in STORES]
GRADE_CNT = Counter(m["grade"] for m in MVALUES)
ANOM_TAG_CNT = Counter(m["anom_tag"] for m in MVALUES)
ANOM_RULE_CNT = {k: sum(m["anom"][k] for m in MVALUES) for k in ("N1","N2","N3","N4","N5","N6")}
TOTALS = dict(
    foot=sum(m["foot"] for m in MVALUES), ord=sum(m["ord"] for m in MVALUES),
    gmv=sum(m["gmv"] for m in MVALUES), mem=sum(m["mem"] for m in MVALUES),
    mvg=sum(m["mvg"] for m in MVALUES))
assert {s: GRADE_CNT[s] for s in GRADE_ORDER} == {"D高危": 2, "C预警": 3, "B关注": 3, "A健康": 4}
assert ANOM_TAG_CNT == Counter({"无异常": 9, "单项异常": 1, "多指标异常": 2})
assert ANOM_RULE_CNT == {"N1": 1, "N2": 1, "N3": 1, "N4": 2, "N5": 2, "N6": 1}
assert sum(ANOM_RULE_CNT.values()) == 8
assert sum(m["def_cnt"] for m in MVALUES) == 7 and sum(m["def_open"] for m in MVALUES) == 1
for m in MVALUES:
    assert m["foot"] == m["raw_foot"] + m["adj_foot"]
    for f in FIELDS:
        assert m[f] == m["raw_" + f] + m["adj_" + f]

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
sheet_table(wb,"监控任务书",f"{ENTITY} · 门店客流转化周度监控任务书",["项目","内容"],[
 ["监控主体",f"{COMPANY}（品牌：{ENTITY}）"],["监控周期","2026-W47（2026-11-16至2026-11-22）"],
 ["环比基线","上周2026-11-09至2026-11-15合计"],["同比基线","去年同期2025-11-17至2025-11-23合计"],
 ["门店对象","12家门店（华东3/华南3/华北3/西南3，含旗舰/标准/社区三类）"],
 ["数据源","POS成交、客流计数器、会员系统三路上报；数据质量缺陷以缺陷台账为准"],
 ["输出","门店客流转化周度监控报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[30,110])
sheet_table(wb,"指标口径",f"{ENTITY} · 客流转化指标口径",["指标","公式","口径说明"],[
 ["客流量（人次）","Σ当日进店客流计数","缺陷处理后取有效值；回补/剔除/确认以缺陷台账为准"],
 ["成交单数（笔）","Σ当日POS成交笔数","缺陷处理后取有效值"],
 ["成交金额（元）","Σ当日POS成交金额","缺陷处理后取有效值；金额Decimal+ROUND_HALF_UP保留2位"],
 ["转化率","成交单数÷客流量","分母为0按1处理（MAX守卫）；保留6位小数百分比"],
 ["客单价（元/笔）","成交金额÷成交单数","分母为0按1处理"],
 ["会员单数（笔）","Σ当日会员成交笔数","口径冲突缺陷剔除该日会员口径后取有效值"],
 ["会员渗透率","会员单数÷成交单数","分母为0按1处理"],
 ["环比变化率","（本周有效值-上周值）÷上周值","基于缺陷处理后有效指标"],
 ["同比变化率","（本周有效值-去年同期值）÷去年同期值","基于缺陷处理后有效指标"],
 ["有效指标","原始周合计+已闭环缺陷调整","待复核缺陷不调整并触发数据质量异常"]],[22,44,92])
sheet_table(wb,"数据质量处理规则",f"{ENTITY} · 数据质量缺陷处理规则",["规则","口径"],[
 ["缺陷优先级","数据质量复核先于指标核算；未闭环缺陷门店标记数据质量异常"],
 ["回补","客流计数器故障、整日缺报按近4周同星期均值回补，调整值计入有效指标"],
 ["剔除","重复上报剔除多报部分；异常值（负值）剔除当日全部字段；剔除以负调整表达"],
 ["口径冲突","会员单数大于当日成交单数时剔除该日会员口径，不改POS成交"],
 ["确认原值","经人工复核确认的真实波动（如会员日活动）不调整，标记已闭环"],
 ["待复核","金额回传缺失等未定稿缺陷不调整有效指标，触发N6异常并列入干预"]],[22,96])
wb.save(os.path.join(ATT,"附件01_监控任务书与指标口径.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
snap_rows=[[s[0],s[1],s[2],s[3],dt(s[4]),s[5],s[6],s[7],s[8],s[9],s[10],s[11],"是"] for s in STORES]
sheet_table(wb,"门店主数据",f"{ENTITY} · 12家门店主数据与基线台账",
 ["门店ID","门店名称","大区","门店类型","开业日期","周转面积㎡","上周客流","上周成交单数","上周成交金额","去年同期客流","去年同期成交单数","去年同期成交金额","本周纳入"],
 snap_rows,[12,30,10,12,14,12,12,14,16,14,16,16,10],
 {2:"yyyy-mm-dd",6:INT,7:INT,8:NUM2,9:INT,10:INT,11:NUM2},
 ["上周=2026-11-09至11-15合计；去年同期=2025-11-17至11-23合计；金额单位人民币元。"])
sheet_table(wb,"基线口径",f"{ENTITY} · 基线与基准口径",["项目","口径"],[
 ["环比基线","上周（2026-11-09至2026-11-15）客流/成交/金额合计，按门店汇总"],
 ["同比基线","去年同期（2025-11-17至2025-11-23）客流/成交/金额合计，与本周同星期对齐"],
 ["类型基准","旗舰店转化18%/会员渗透50%；标准店15%/45%；社区店12%/40%"],
 ["周转面积","门店可售卖场面积，用于门店画像，不参与指标计算"]],[22,100])
wb.save(os.path.join(ATT,"附件02_门店主数据与基线台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
daily_rows=[[r[0],r[1],r[2],r[3],r[4],r[5],r[6],r[7]] for r in DAILY]
sheet_table(wb,"客流成交日明细",f"{ENTITY} · 2026-W47客流成交日明细（83行）",
 ["门店ID","日期","星期","客流（人次）","成交单数（笔）","成交金额（元）","会员单数（笔）","会员金额（元）"],
 daily_rows,[12,14,10,12,12,14,12,14],{2:"yyyy-mm-dd",4:INT,5:INT,6:NUM2,7:INT,8:NUM2},
 ["数据为门店原始上报值，含待处理缺陷；缺陷识别与调整以附件04缺陷台账为准。",
  "S09门店2026-11-19当日无上报记录（共83行=12店×7天-1缺报）。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 日明细字段口径",["字段","说明"],[
 ["客流","当日进店客流计数器计数，单位人次"],["成交单数","POS成交笔数，不含退货冲正"],
 ["成交金额","POS成交金额合计，单位人民币元"],["会员单数","会员系统认定的当日会员成交笔数"],
 ["会员金额","会员系统认定的当日会员成交金额"],["星期","按营业日自然周标注，用于缺报定位"]],[16,96])
wb.save(os.path.join(ATT,"附件03_本周客流成交明细.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
df_rows=[[d[0],d[1],dt(d[2]),d[3],d[4],d[5],d[6],d[7],d[8],d[9],d[10],d[11],d[12]] for d in DEFECTS]
sheet_table(wb,"数据质量缺陷台账",f"{ENTITY} · 数据质量缺陷台账（7条）",
 ["缺陷ID","门店ID","日期","缺陷类型","涉及字段","原始值说明","处理方式","调整客流","调整成交单数","调整成交金额","调整会员单数","调整会员金额","复核状态"],
 df_rows,[10,10,14,16,18,56,14,10,12,14,14,14,10],
 {3:"yyyy-mm-dd",8:INT,9:INT,10:NUM2,11:INT,12:NUM2},
 ["调整列为带符号调整值：回补为正、剔除为负、确认/待复核为0；仅已闭环缺陷的调整计入有效指标。"])
sheet_table(wb,"处理规则",f"{ENTITY} · 缺陷处理与复核规则",["项目","口径"],[
 ["缺陷类型","客流缺失/重复上报/记录缺失/会员口径冲突/客流异常值/会员金额缺失/客流激增确认"],
 ["处理方式","回补/剔除多报部分/剔除该日/剔除该日会员口径/确认原值有效/待复核"],
 ["复核状态","已闭环=调整计入有效指标；待复核=不调整且触发N6数据质量异常"],
 ["机检条件","每条缺陷给出可复算的客观条件（如客流=0且成交>0、会员单数>成交单数、整日无记录）"]],[16,100])
wb.save(os.path.join(ATT,"附件04_数据质量缺陷台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"健康度分级规则",f"{ENTITY} · 健康度评分与分级规则",["得分项","权重","分档规则"],[
 ["转化率达成",40,"达成率=本周转化率÷类型基准转化率；≥100%得40，90~99%得32，80~89%得24，<80%得12"],
 ["环比成交",20,"环比成交单数变化率≥5%得20，0~4.99%得15，-10~-0.01%得10，<-10%得5"],
 ["同比成交金额",20,"同比成交金额变化率≥10%得20，0~9.99%得15，-15~-0.01%得10，<-15%得5"],
 ["会员渗透达成",20,"渗透达成率=本周会员渗透率÷类型基准渗透率；≥100%得20，90~99%得16，80~89%得10，<80%得4"],
 ["健康度等级","合计100分","≥80分A健康，65~79分B关注，50~64分C预警，<50分D高危"]],[18,14,100])
sheet_table(wb,"异常标记规则",f"{ENTITY} · 环比同比异常标记规则",["规则","指标","阈值","触发含义"],[
 ["N1","环比客流变化率","<-20%","客流环比显著下滑"],
 ["N2","环比成交单数变化率","<-15%","成交环比显著下滑"],
 ["N3","转化率环比相对变化","<-15%","转化能力环比恶化"],
 ["N4","同比客流变化率","<-25%","客流同比深度下滑"],
 ["N5","同比成交金额变化率","<-20%","销售同比显著下滑"],
 ["N6","待复核缺陷数",">0","存在未定稿数据质量缺陷，先复核再归因"]],[10,26,14,60])
sheet_table(wb,"干预建议矩阵",f"{ENTITY} · 分级干预建议矩阵",["健康度等级","干预动作","责任岗位","SLA天数","优先级"],
 [list(x) for x in GRADE_RULES],[12,72,18,10,10])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["门店覆盖","12家门店全覆盖","门店数=12"],
 ["日明细","83行=12店×7天-1缺报","行数=83"],
 ["缺陷台账","7条=已闭环6+待复核1","闭环+待复核=7"],
 ["有效指标","原始周合计+已闭环调整","分项桥接差=0"],
 ["健康度分级","A/B/C/D互斥分档","四档合计=12"],
 ["百分比","数量/12或比率指标","0.000000%；金额2位小数Decimal+ROUND_HALF_UP"]],[18,52,60])
wb.save(os.path.join(ATT,"附件05_健康度分级与干预规则.xlsx"))
print("attachments done")

# ---------- deliverable ----------
SNAP="'监控说明'!$A$14:$M$25"
DS="'监控说明'!$A$29:$A$111"; DB="'监控说明'!$B$29:$B$111"
DF="'监控说明'!$D$29:$D$111"; DO="'监控说明'!$E$29:$E$111"; DG="'监控说明'!$F$29:$F$111"
DM="'监控说明'!$G$29:$G$111"; DV="'监控说明'!$H$29:$H$111"
DFS="'监控说明'!$B$115:$B$121"; DFD="'监控说明'!$C$115:$C$121"; DFM="'监控说明'!$M$115:$M$121"
ADJF="'监控说明'!$H$115:$H$121"; ADJO="'监控说明'!$I$115:$I$121"; ADJG="'监控说明'!$J$115:$J$121"
ADJM="'监控说明'!$K$115:$K$121"; ADJV="'监控说明'!$L$115:$L$121"
RULES="'监控说明'!$A$125:$E$128"; BENCHS="'监控说明'!$A$132:$C$134"

wb=openpyxl.Workbook(); ws=wb.active; ws.title="监控结论总览"
ws.cell(1,1,f"{ENTITY} · 门店客流转化周度监控报告").font=TF; ws.merge_cells("A1:C1")
for row,label,val,fmt in [
 (3,"本周起",WEEK_START,"yyyy-mm-dd"),(4,"本周止",WEEK_END,"yyyy-mm-dd"),
 (5,"环比基线起",LW_START,"yyyy-mm-dd"),(6,"同比基线起",LY_START,"yyyy-mm-dd"),
 (7,"监控门店数",("=COUNTA('指标口径核算'!A4:A15)",12),INT),
 (8,"A健康分数线",80,INT),(9,"D高危分数线上限",50,INT)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,11,j,h,bold=True,fill=HDR)
overview=[
 ("覆盖门店数",("=COUNTA('指标口径核算'!A4:A15)",12),INT,"12家门店全覆盖"),
 ("日明细记录数",("=COUNTA('监控说明'!B29:B111)",83),INT,"12店×7天-1缺报"),
 ("缺陷台账条数",("=COUNTA('监控说明'!A115:A121)",7),INT,"附件04台账"),
 ("已闭环缺陷",("=COUNTIF('监控说明'!M115:M121,\"已闭环\")",6),INT,"调整计入有效指标"),
 ("待复核缺陷",("=COUNTIF('监控说明'!M115:M121,\"待复核\")",1),INT,"S12会员金额缺失"),
 ("全门店有效客流",("=SUM('指标口径核算'!H4:H15)",TOTALS["foot"]),INT,"缺陷处理后"),
 ("全门店有效成交单数",("=SUM('指标口径核算'!K4:K15)",TOTALS["ord"]),INT,"缺陷处理后"),
 ("全门店有效成交金额",("=SUM('指标口径核算'!N4:N15)",float(TOTALS["gmv"])),NUM2,"元"),
 ("全门店会员单数",("=SUM('指标口径核算'!Q4:Q15)",TOTALS["mem"]),INT,"缺陷处理后"),
 ("全门店转化率",("='指标口径核算'!U16",TOTALS["ord"]/TOTALS["foot"]),PCT6,"成交÷客流"),
 ("全门店客单价",("='指标口径核算'!V16",TOTALS["gmv"]/TOTALS["ord"]),NUM2,"元/笔"),
 ("全门店会员渗透率",("='指标口径核算'!W16",TOTALS["mem"]/TOTALS["ord"]),PCT6,"会员单数÷成交"),
 ("A健康门店",("=COUNTIF('健康度分级'!S4:S15,\"A健康\")",GRADE_CNT["A健康"]),INT,"≥80分"),
 ("B关注门店",("=COUNTIF('健康度分级'!S4:S15,\"B关注\")",GRADE_CNT["B关注"]),INT,"65~79分"),
 ("C预警门店",("=COUNTIF('健康度分级'!S4:S15,\"C预警\")",GRADE_CNT["C预警"]),INT,"50~64分"),
 ("D高危门店",("=COUNTIF('健康度分级'!S4:S15,\"D高危\")",GRADE_CNT["D高危"]),INT,"<50分"),
 ("分级门店合计",("=SUM(B24:B27)",12),INT,"A+B+C+D"),
 ("异常门店数",("=12-COUNTIF('异常标记'!S4:S15,0)",3),INT,"异常数>0的门店"),
 ("异常标记总数",("=SUM('异常标记'!S4:S15)",8),INT,"N1~N6合计"),
 ("数据质量异常门店",("=COUNTIF('指标口径核算'!AN4:AN15,1)",1),INT,"存在待复核缺陷"),
 ("多指标异常门店",("=COUNTIF('异常标记'!T4:T15,\"多指标异常\")",ANOM_TAG_CNT["多指标异常"]),INT,"异常数≥3"),
 ("单项异常门店",("=COUNTIF('异常标记'!T4:T15,\"单项异常\")",ANOM_TAG_CNT["单项异常"]),INT,"异常数1~2"),
 ("无异常门店",("=COUNTIF('异常标记'!T4:T15,\"无异常\")",ANOM_TAG_CNT["无异常"]),INT,"异常数=0"),
]
for i,(label,val,fmt,note) in enumerate(overview,12):
    put(ws,i,1,label,bold=True); put(ws,i,2,val,fmt=fmt); put(ws,i,3,note)
autowidth(ws,[24,16,56]); wrap_all(ws,1)

# 指标口径核算
ws=wb.create_sheet("指标口径核算")
heads=["门店ID","门店名称","门店类型","大区","周转面积㎡","本周客流原始","调整客流","有效客流",
 "本周成交单数原始","调整成交单数","有效成交单数","本周成交金额原始","调整成交金额","有效成交金额",
 "本周会员单数原始","调整会员单数","有效会员单数","本周会员金额原始","调整会员金额","有效会员金额",
 "转化率","客单价","会员渗透率","上周客流","上周成交单数","上周成交金额",
 "去年同期客流","去年同期成交单数","去年同期成交金额","环比客流变化率","环比成交单数变化率",
 "环比成交金额变化率","同比客流变化率","同比成交单数变化率","同比成交金额变化率","上周转化率",
 "转化率环比变化率","数据质量缺陷数","未闭环缺陷数","数据质量标记","会员渗透越界标记"]
ws.cell(1,1,f"{ENTITY} · 客流转化指标口径核算（有效值=原始+已闭环调整）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(heads))
for j,h in enumerate(heads,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=40
im_fmts={5:INT,6:INT,7:INT,8:INT,9:INT,10:INT,11:INT,12:NUM2,13:NUM2,14:NUM2,15:INT,16:INT,17:INT,
 18:NUM2,19:NUM2,20:NUM2,21:PCT6,22:NUM2,23:PCT6,24:INT,25:INT,26:NUM2,27:INT,28:INT,29:NUM2,
 30:PCT6,31:PCT6,32:PCT6,33:PCT6,34:PCT6,35:PCT6,36:PCT6,37:PCT6,38:INT,39:INT,40:INT,41:INT}
for idx,m in enumerate(MVALUES):
    r=idx+4
    vals=[m["id"],
      (f"=IFERROR(VLOOKUP(A{r},{SNAP},2,FALSE),\"\")",m["name"]),
      (f"=IFERROR(VLOOKUP(A{r},{SNAP},4,FALSE),\"\")",m["stype"]),
      (f"=IFERROR(VLOOKUP(A{r},{SNAP},3,FALSE),\"\")",m["region"]),
      (f"=IFERROR(VLOOKUP(A{r},{SNAP},6,FALSE),0)",m["area"]),
      (f"=SUMIFS({DF},{DS},$A{r})",m["raw_foot"]),
      (f'=SUMIFS({ADJF},{DFS},$A{r},{DFM},"已闭环")',m["adj_foot"]),
      (f"=F{r}+G{r}",m["foot"]),
      (f"=SUMIFS({DO},{DS},$A{r})",m["raw_ord"]),
      (f'=SUMIFS({ADJO},{DFS},$A{r},{DFM},"已闭环")',m["adj_ord"]),
      (f"=I{r}+J{r}",m["ord"]),
      (f"=SUMIFS({DG},{DS},$A{r})",m["raw_gmv"]),
      (f'=SUMIFS({ADJG},{DFS},$A{r},{DFM},"已闭环")',m["adj_gmv"]),
      (f"=L{r}+M{r}",m["gmv"]),
      (f"=SUMIFS({DM},{DS},$A{r})",m["raw_mem"]),
      (f'=SUMIFS({ADJM},{DFS},$A{r},{DFM},"已闭环")',m["adj_mem"]),
      (f"=O{r}+P{r}",m["mem"]),
      (f"=SUMIFS({DV},{DS},$A{r})",m["raw_mvg"]),
      (f'=SUMIFS({ADJV},{DFS},$A{r},{DFM},"已闭环")',m["adj_mvg"]),
      (f"=R{r}+S{r}",m["mvg"]),
      (f"=K{r}/MAX(H{r},1)",m["conv"]),
      (f"=N{r}/MAX(K{r},1)",m["aov"]),
      (f"=Q{r}/MAX(K{r},1)",m["memp"]),
      (f"=VLOOKUP(A{r},{SNAP},7,FALSE)",m["lw_foot"]),
      (f"=VLOOKUP(A{r},{SNAP},8,FALSE)",m["lw_ord"]),
      (f"=VLOOKUP(A{r},{SNAP},9,FALSE)",m["lw_gmv"]),
      (f"=VLOOKUP(A{r},{SNAP},10,FALSE)",m["ly_foot"]),
      (f"=VLOOKUP(A{r},{SNAP},11,FALSE)",m["ly_ord"]),
      (f"=VLOOKUP(A{r},{SNAP},12,FALSE)",m["ly_gmv"]),
      (f"=(H{r}-X{r})/MAX(X{r},1)",m["foot_mom"]),
      (f"=(K{r}-Y{r})/MAX(Y{r},1)",m["ord_mom"]),
      (f"=(N{r}-Z{r})/MAX(Z{r},1)",m["gmv_mom"]),
      (f"=(H{r}-AA{r})/MAX(AA{r},1)",m["foot_yoy"]),
      (f"=(K{r}-AB{r})/MAX(AB{r},1)",m["ord_yoy"]),
      (f"=(N{r}-AC{r})/MAX(AC{r},1)",m["gmv_yoy"]),
      (f"=Y{r}/MAX(X{r},1)",m["lw_conv"]),
      (f"=IF(AJ{r}>0,(U{r}-AJ{r})/AJ{r},0)",m["conv_mom"]),
      (f"=COUNTIFS({DFS},$A{r})",m["def_cnt"]),
      (f'=COUNTIFS({DFS},$A{r},{DFM},"待复核")',m["def_open"]),
      (f"=IF(AM{r}>0,1,0)",1 if m["def_open"]>0 else 0),
      (f"=IF(Q{r}>K{r},1,0)",1 if m["mem"]>m["ord"] else 0)]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=im_fmts.get(j))
# 合计行
put(ws,16,1,"合计",bold=True)
tot_f=[("=SUM(F4:F15)",sum(m["raw_foot"] for m in MVALUES)),("=SUM(G4:G15)",sum(m["adj_foot"] for m in MVALUES)),
 ("=SUM(H4:H15)",TOTALS["foot"]),("=SUM(I4:I15)",sum(m["raw_ord"] for m in MVALUES)),
 ("=SUM(J4:J15)",sum(m["adj_ord"] for m in MVALUES)),("=SUM(K4:K15)",TOTALS["ord"]),
 ("=SUM(L4:L15)",sum(m["raw_gmv"] for m in MVALUES)),("=SUM(M4:M15)",sum(m["adj_gmv"] for m in MVALUES)),
 ("=SUM(N4:N15)",TOTALS["gmv"]),("=SUM(O4:O15)",sum(m["raw_mem"] for m in MVALUES)),
 ("=SUM(P4:P15)",sum(m["adj_mem"] for m in MVALUES)),("=SUM(Q4:Q15)",TOTALS["mem"]),
 ("=SUM(R4:R15)",sum(m["raw_mvg"] for m in MVALUES)),("=SUM(S4:S15)",sum(m["adj_mvg"] for m in MVALUES)),
 ("=SUM(T4:T15)",TOTALS["mvg"]),
 ("=K16/MAX(H16,1)",TOTALS["ord"]/TOTALS["foot"]),("=N16/MAX(K16,1)",TOTALS["gmv"]/TOTALS["ord"]),
 ("=Q16/MAX(K16,1)",TOTALS["mem"]/TOTALS["ord"]),
 ("=SUM(X4:X15)",sum(m["lw_foot"] for m in MVALUES)),("=SUM(Y4:Y15)",sum(m["lw_ord"] for m in MVALUES)),
 ("=SUM(Z4:Z15)",float(sum(m["lw_gmv"] for m in MVALUES))),("=SUM(AA4:AA15)",sum(m["ly_foot"] for m in MVALUES)),
 ("=SUM(AB4:AB15)",sum(m["ly_ord"] for m in MVALUES)),("=SUM(AC4:AC15)",float(sum(m["ly_gmv"] for m in MVALUES))),
 ("=(H16-X16)/MAX(X16,1)",(TOTALS["foot"]-sum(m["lw_foot"] for m in MVALUES))/sum(m["lw_foot"] for m in MVALUES)),
 ("=(K16-Y16)/MAX(Y16,1)",(TOTALS["ord"]-sum(m["lw_ord"] for m in MVALUES))/sum(m["lw_ord"] for m in MVALUES)),
 ("=(N16-Z16)/MAX(Z16,1)",(TOTALS["gmv"]-sum(m["lw_gmv"] for m in MVALUES))/sum(m["lw_gmv"] for m in MVALUES)),
 ("=(H16-AA16)/MAX(AA16,1)",(TOTALS["foot"]-sum(m["ly_foot"] for m in MVALUES))/sum(m["ly_foot"] for m in MVALUES)),
 ("=(K16-AB16)/MAX(AB16,1)",(TOTALS["ord"]-sum(m["ly_ord"] for m in MVALUES))/sum(m["ly_ord"] for m in MVALUES)),
 ("=(N16-AC16)/MAX(AC16,1)",(TOTALS["gmv"]-sum(m["ly_gmv"] for m in MVALUES))/sum(m["ly_gmv"] for m in MVALUES)),
 ("=Y16/MAX(X16,1)",sum(m["lw_ord"] for m in MVALUES)/sum(m["lw_foot"] for m in MVALUES)),
 ("=IF(AJ16>0,(U16-AJ16)/AJ16,0)",((TOTALS["ord"]/TOTALS["foot"])-(sum(m["lw_ord"] for m in MVALUES)/sum(m["lw_foot"] for m in MVALUES)))/(sum(m["lw_ord"] for m in MVALUES)/sum(m["lw_foot"] for m in MVALUES))),
 ("=SUM(AL4:AL15)",7),("=SUM(AM4:AM15)",1),("=SUM(AN4:AN15)",1),("=SUM(AO4:AO15)",0)]
for j,(f,ev) in enumerate(tot_f,6):
    put(ws,16,j,(f,ev),fmt=im_fmts.get(j),bold=True)
autowidth(ws,[11,30,12,10,12,13,11,12,15,13,13,15,14,14,15,14,14,15,14,14,10,10,11,11,12,14,13,14,14,12,13,13,12,12,13,11,12,12,11,11,11,12,15]); wrap_all(ws,1); ws.freeze_panes="A4"

# 数据质量复算
ws=wb.create_sheet("数据质量复算")
qh=["缺陷ID","门店ID","日期","缺陷类型","涉及字段","原始值说明","处理方式","调整客流","调整成交单数","调整成交金额","调整会员单数","调整会员金额","复核状态","应用标记","机检结果"]
ws.cell(1,1,f"{ENTITY} · 数据质量缺陷识别与处理复算").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(qh))
for j,h in enumerate(qh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
# 机检公式（按缺陷类型定制）
def qc_formula(i,r,d):
    typ=d[3]
    if typ=="客流缺失":
        return (f'=IF(AND(SUMIFS({DF},{DS},B{r},{DB},C{r})=0,SUMIFS({DO},{DS},B{r},{DB},C{r})>0),"命中","未命中")',"命中")
    if typ=="重复上报":
        return (f'=IF(SUMIFS({DF},{DS},B{r},{DB},C{r})>SUMIFS({DF},{DS},B{r})/COUNTIFS({DS},B{r})*2,"命中","未命中")',"命中")
    if typ=="记录缺失":
        return (f'=IF(COUNTIFS({DS},B{r},{DB},C{r})=0,"命中","未命中")',"命中")
    if typ=="会员口径冲突":
        return (f'=IF(SUMIFS({DM},{DS},B{r},{DB},C{r})>SUMIFS({DO},{DS},B{r},{DB},C{r}),"命中","未命中")',"命中")
    if typ=="客流异常值":
        return (f'=IF(SUMIFS({DF},{DS},B{r},{DB},C{r})<0,"命中","未命中")',"命中")
    if typ=="会员金额缺失":
        return (f'=IF(AND(SUMIFS({DM},{DS},B{r},{DB},C{r})>0,SUMIFS({DV},{DS},B{r},{DB},C{r})=0),"命中","未命中")',"命中")
    if typ=="客流激增确认":
        return (f'=IF(SUMIFS({DF},{DS},B{r},{DB},C{r})>SUMIFS({DF},{DS},B{r})/COUNTIFS({DS},B{r})*1.3,"命中","未命中")',"命中")
    raise ValueError(typ)
for i,d in enumerate(DEFECTS):
    r=i+4
    vals=[d[0],d[1],dt(d[2]),d[3],d[4],d[5],d[6],d[7],d[8],d[9],d[10],d[11],d[12],
          (f'=IF(M{r}="已闭环",1,0)',1 if d[12]=="已闭环" else 0),qc_formula(i,r,d)]
    fmts={3:"yyyy-mm-dd",8:INT,9:INT,10:NUM2,11:INT,12:NUM2,14:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,12,1,"按门店汇总",bold=True); ws.merge_cells("A12:J12")
sh=["门店ID","缺陷总数","已闭环数","待复核数","已应用调整客流","已应用调整成交","已应用调整金额","已应用调整会员单数","已应用调整会员金额","缺陷门店标记"]
for j,h in enumerate(sh,1): put(ws,13,j,h,bold=True,fill=HDR)
for idx,m in enumerate(MVALUES):
    r=idx+14
    vals=[m["id"],
      (f"=COUNTIFS({DFS},$A{r})",m["def_cnt"]),
      (f'=COUNTIFS({DFS},$A{r},{DFM},"已闭环")',m["def_closed"]),
      (f'=COUNTIFS({DFS},$A{r},{DFM},"待复核")',m["def_open"]),
      (f'=SUMIFS({ADJF},{DFS},$A{r},{DFM},"已闭环")',m["adj_foot"]),
      (f'=SUMIFS({ADJO},{DFS},$A{r},{DFM},"已闭环")',m["adj_ord"]),
      (f'=SUMIFS({ADJG},{DFS},$A{r},{DFM},"已闭环")',m["adj_gmv"]),
      (f'=SUMIFS({ADJM},{DFS},$A{r},{DFM},"已闭环")',m["adj_mem"]),
      (f'=SUMIFS({ADJV},{DFS},$A{r},{DFM},"已闭环")',m["adj_mvg"]),
      (f"=IF(B{r}>0,1,0)",1 if m["def_cnt"]>0 else 0)]
    fmts={5:INT,6:INT,7:NUM2,8:INT,9:NUM2,10:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,27,1,"缺陷闭合校验",bold=True); ws.merge_cells("A27:F27")
for j,h in enumerate(["校验项","左值","右值","差异","结果","说明"],1): put(ws,28,j,h,bold=True,fill=HDR)
vchecks=[
 ("缺陷台账行数","=COUNTA(A4:A10)",7,"=7",7,"附件04台账行数"),
 ("已闭环+待复核","=COUNTIF(M4:M10,\"已闭环\")+COUNTIF(M4:M10,\"待复核\")",7,"=7",7,"状态闭合"),
 ("机检命中数","=COUNTIF(O4:O10,\"命中\")",7,"=7",7,"全部机检条件成立"),
 ("应用标记合计","=SUM(N4:N10)",6,"=6",6,"已闭环缺陷数"),
 ("受影响门店数","=SUM(J14:J25)",6,"=6",6,"有缺陷的门店"),
 ("已应用客流调整","=SUM(E14:E25)",sum(m["adj_foot"] for m in MVALUES),"='指标口径核算'!G16",sum(m["adj_foot"] for m in MVALUES),"门店汇总=指标核算"),
 ("已应用成交调整","=SUM(F14:F25)",sum(m["adj_ord"] for m in MVALUES),"='指标口径核算'!J16",sum(m["adj_ord"] for m in MVALUES),"门店汇总=指标核算"),
 ("已应用金额调整","=SUM(G14:G25)",sum(m["adj_gmv"] for m in MVALUES),"='指标口径核算'!M16",sum(m["adj_gmv"] for m in MVALUES),"门店汇总=指标核算"),
 ("已应用会员单数调整","=SUM(H14:H25)",sum(m["adj_mem"] for m in MVALUES),"='指标口径核算'!P16",sum(m["adj_mem"] for m in MVALUES),"门店汇总=指标核算"),
 ("已应用会员金额调整","=SUM(I14:I25)",sum(m["adj_mvg"] for m in MVALUES),"='指标口径核算'!S16",sum(m["adj_mvg"] for m in MVALUES),"门店汇总=指标核算"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(vchecks,29):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[11,10,13,15,18,52,14,11,13,16,13,14,11,10,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# 健康度分级
ws=wb.create_sheet("健康度分级")
hh=["门店ID","门店名称","门店类型","有效客流","有效成交单数","转化率","基准转化率","转化达成率","转化得分",
 "环比成交单数变化率","环比得分","同比成交金额变化率","同比得分","会员渗透率","基准会员渗透率","渗透达成率",
 "渗透得分","健康度总分","健康度等级","优先级","责任岗位","干预动作","SLA天数"]
ws.cell(1,1,f"{ENTITY} · 门店健康度分级（总分=转化40+环比20+同比20+渗透20）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(hh))
for j,h in enumerate(hh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=40
hf={4:INT,5:INT,6:PCT6,7:PCT6,8:PCT6,9:INT,10:PCT6,11:INT,12:PCT6,13:INT,14:PCT6,15:PCT6,16:PCT6,17:INT,18:INT,19:None,20:INT,21:None,22:None,23:INT}
for idx,m in enumerate(MVALUES):
    r=idx+4
    vals=[m["id"],
      (f"=IFERROR(VLOOKUP($A{r},{SNAP},2,FALSE),\"\")",m["name"]),
      (f"=IFERROR(VLOOKUP($A{r},{SNAP},4,FALSE),\"\")",m["stype"]),
      (f"='指标口径核算'!H{r}",m["foot"]),(f"='指标口径核算'!K{r}",m["ord"]),(f"='指标口径核算'!U{r}",m["conv"]),
      (f"=IFERROR(VLOOKUP(C{r},{BENCHS},2,FALSE),0)",m["bench_conv"]),
      (f"=IF(G{r}>0,F{r}/G{r},0)",m["conv_hit"]),
      (f"=IF(H{r}>=1,40,IF(H{r}>=0.9,32,IF(H{r}>=0.8,24,12)))",m["s_conv"]),
      (f"='指标口径核算'!AE{r}",m["ord_mom"]),
      (f"=IF(J{r}>=0.05,20,IF(J{r}>=0,15,IF(J{r}>=-0.1,10,5)))",m["s_mom"]),
      (f"='指标口径核算'!AI{r}",m["gmv_yoy"]),
      (f"=IF(L{r}>=0.1,20,IF(L{r}>=0,15,IF(L{r}>=-0.15,10,5)))",m["s_yoy"]),
      (f"='指标口径核算'!W{r}",m["memp"]),
      (f"=IFERROR(VLOOKUP(C{r},{BENCHS},3,FALSE),0)",m["bench_mem"]),
      (f"=IF(O{r}>0,N{r}/O{r},0)",m["memp_hit"]),
      (f"=IF(P{r}>=1,20,IF(P{r}>=0.9,16,IF(P{r}>=0.8,10,4)))",m["s_mem"]),
      (f"=I{r}+K{r}+M{r}+Q{r}",m["score"]),
      (f'=IF(R{r}>=80,"A健康",IF(R{r}>=65,"B关注",IF(R{r}>=50,"C预警","D高危")))',m["grade"]),
      (f'=IF(S{r}="D高危",1,IF(S{r}="C预警",2,IF(S{r}="B关注",3,4)))',{"A健康":4,"B关注":3,"C预警":2,"D高危":1}[m["grade"]]),
      (f"=IFERROR(VLOOKUP(S{r},{RULES},3,FALSE),\"\")",GRADE_RULES[[g[0] for g in GRADE_RULES].index(m["grade"])][2]),
      (f"=IFERROR(VLOOKUP(S{r},{RULES},2,FALSE),\"\")",GRADE_RULES[[g[0] for g in GRADE_RULES].index(m["grade"])][1]),
      (f"=IFERROR(VLOOKUP(S{r},{RULES},4,FALSE),0)",GRADE_RULES[[g[0] for g in GRADE_RULES].index(m["grade"])][3])]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=hf.get(j))
put(ws,16,1,"合计",bold=True); put(ws,16,18,("=SUM(R4:R15)",sum(m["score"] for m in MVALUES)),fmt=INT,bold=True)
put(ws,18,1,"健康度分布",bold=True); ws.merge_cells("A18:D18")
for j,h in enumerate(["健康度等级","家数","占比","说明"],1): put(ws,19,j,h,bold=True,fill=HDR)
for i,g in enumerate(["A健康","B关注","C预警","D高危"]):
    r=20+i
    put(ws,r,1,g); put(ws,r,2,(f'=COUNTIF($S$4:$S$15,A{r})',GRADE_CNT[g]),fmt=INT); put(ws,r,3,(f"=B{r}/12",GRADE_CNT[g]/12),fmt=PCT6)
    put(ws,r,4,{"A健康":"≥80分","B关注":"65~79分","C预警":"50~64分","D高危":"<50分"}[g])
put(ws,24,1,"合计",bold=True); put(ws,24,2,("=SUM(B20:B23)",12),fmt=INT,bold=True); put(ws,24,3,("=SUM(C20:C23)",1.0),fmt=PCT6,bold=True)
put(ws,26,1,"健康度总分统计",bold=True); ws.merge_cells("A26:D26")
scores=[m["score"] for m in MVALUES]; smean=sum(scores)/len(scores)
sstdev=(sum((x-smean)**2 for x in scores)/(len(scores)-1))**0.5
for row,label,val,fmt in [(27,"平均分",("=AVERAGE(R4:R15)",smean),'0.00'),(28,"最高分",("=MAX(R4:R15)",max(scores)),INT),(29,"最低分",("=MIN(R4:R15)",min(scores)),INT),(30,"样本标准差",("=_xlfn.STDEV.S(R4:R15)",sstdev),'0.00')]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
autowidth(ws,[11,30,12,12,13,10,10,10,9,13,9,13,9,11,12,10,9,10,12,9,14,60,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# 异常标记
ws=wb.create_sheet("异常标记")
eh=["门店ID","门店名称","有效客流","有效成交单数","转化率","会员渗透率","环比客流变化率","环比成交单数变化率",
 "转化率环比变化率","同比客流变化率","同比成交金额变化率","未闭环缺陷数","N1客流环比","N2成交环比","N3转化环比",
 "N4同比客流","N5同比金额","N6数据质量","异常数","异常标记","首要触发异常"]
ws.cell(1,1,f"{ENTITY} · 环比同比异常标记（N1~N6）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(eh))
for j,h in enumerate(eh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=40
ef={3:INT,4:INT,5:PCT6,6:PCT6,7:PCT6,8:PCT6,9:PCT6,10:PCT6,11:PCT6,12:INT,13:INT,14:INT,15:INT,16:INT,17:INT,18:INT,19:INT}
RULE_LABEL={"N1":"N1客流环比<-20%","N2":"N2成交环比<-15%","N3":"N3转化环比<-15%","N4":"N4同比客流<-25%","N5":"N5同比金额<-20%","N6":"N6待复核缺陷>0"}
for idx,m in enumerate(MVALUES):
    r=idx+4
    a=m["anom"]
    first=("同比成交金额下滑" if a["N5"] else "同比客流下滑" if a["N4"] else "转化率环比下滑" if a["N3"]
           else "成交环比下滑" if a["N2"] else "客流环比下滑" if a["N1"] else "数据质量待复核" if a["N6"] else "—")
    vals=[m["id"],
      (f"=IFERROR(VLOOKUP($A{r},{SNAP},2,FALSE),\"\")",m["name"]),
      (f"='指标口径核算'!H{r}",m["foot"]),(f"='指标口径核算'!K{r}",m["ord"]),(f"='指标口径核算'!U{r}",m["conv"]),
      (f"='指标口径核算'!W{r}",m["memp"]),
      (f"='指标口径核算'!AD{r}",m["foot_mom"]),(f"='指标口径核算'!AE{r}",m["ord_mom"]),(f"='指标口径核算'!AK{r}",m["conv_mom"]),
      (f"='指标口径核算'!AG{r}",m["foot_yoy"]),(f"='指标口径核算'!AI{r}",m["gmv_yoy"]),
      (f"='指标口径核算'!AM{r}",m["def_open"]),
      (f"=IF(G{r}<-0.2,1,0)",a["N1"]),(f"=IF(H{r}<-0.15,1,0)",a["N2"]),(f"=IF(I{r}<-0.15,1,0)",a["N3"]),
      (f"=IF(J{r}<-0.25,1,0)",a["N4"]),(f"=IF(K{r}<-0.2,1,0)",a["N5"]),(f"=IF(L{r}>0,1,0)",a["N6"]),
      (f"=SUM(M{r}:R{r})",m["anom_cnt"]),
      (f'=IF(S{r}>=3,"多指标异常",IF(S{r}>=1,"单项异常","无异常"))',m["anom_tag"]),
      (f'=IF(Q{r}=1,"同比成交金额下滑",IF(P{r}=1,"同比客流下滑",IF(O{r}=1,"转化率环比下滑",IF(N{r}=1,"成交环比下滑",IF(M{r}=1,"客流环比下滑",IF(R{r}=1,"数据质量待复核","—"))))))',first)]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=ef.get(j))
put(ws,16,1,"合计",bold=True)
for col,letter in [(19,"S"),(13,"M"),(14,"N"),(15,"O"),(16,"P"),(17,"Q"),(18,"R")]:
    put(ws,16,col,(f"=SUM({letter}4:{letter}15)",8 if col==19 else ANOM_RULE_CNT["N"+str(col-12)]),fmt=INT,bold=True)
put(ws,18,1,"异常标记分布",bold=True); ws.merge_cells("A18:D18")
for j,h in enumerate(["异常标记","门店数","占比","说明"],1): put(ws,19,j,h,bold=True,fill=HDR)
for i,tag in enumerate(["无异常","单项异常","多指标异常"]):
    r=20+i
    put(ws,r,1,tag); put(ws,r,2,(f'=COUNTIF($T$4:$T$15,A{r})',ANOM_TAG_CNT[tag]),fmt=INT); put(ws,r,3,(f"=B{r}/12",ANOM_TAG_CNT[tag]/12),fmt=PCT6)
put(ws,23,1,"合计",bold=True); put(ws,23,2,("=SUM(B20:B22)",12),fmt=INT,bold=True); put(ws,23,3,("=SUM(C20:C22)",1.0),fmt=PCT6,bold=True)
put(ws,25,1,"异常规则触发汇总",bold=True); ws.merge_cells("A25:F25")
for j,h in enumerate(["规则","阈值口径","触发门店数","触发门店","占比","说明"],1): put(ws,26,j,h,bold=True,fill=HDR)
anom_ids={k:"、".join(m["id"] for m in MVALUES if m["anom"][k]) or "无" for k in ("N1","N2","N3","N4","N5","N6")}
for i,k in enumerate(["N1","N2","N3","N4","N5","N6"]):
    r=27+i; col=13+i
    put(ws,r,1,RULE_LABEL[k]); put(ws,r,2,{"N1":"环比客流<-20%","N2":"环比成交<-15%","N3":"转化环比<-15%","N4":"同比客流<-25%","N5":"同比金额<-20%","N6":"待复核缺陷>0"}[k])
    put(ws,r,3,(f"=SUM({get_column_letter(col)}4:{get_column_letter(col)}15)",ANOM_RULE_CNT[k]),fmt=INT)
    put(ws,r,4,anom_ids[k]); put(ws,r,5,(f"=C{r}/12",ANOM_RULE_CNT[k]/12),fmt=PCT6); put(ws,r,6,"环比/同比基于缺陷处理后有效指标")
autowidth(ws,[11,28,11,13,10,11,12,14,13,12,13,12,10,10,10,10,10,12,9,12,22]); wrap_all(ws,1); ws.freeze_panes="A4"

# 干预建议（执行队列：优先级升序，同级按健康度总分升序）
QUEUE=["S05","S09","S11","S03","S06","S07","S02","S12","S01","S04","S08","S10"]
ws=wb.create_sheet("干预建议")
qh=["序号","门店ID","门店名称","健康度总分","健康度等级","异常数","优先级","责任岗位","SLA天数","干预动作","数据质量提示"]
ws.cell(1,1,f"{ENTITY} · 分级干预建议执行队列").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(qh))
for j,h in enumerate(qh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
for qi,sid in enumerate(QUEUE):
    q=qi+4; src=MVALUES.index(ST[sid])+4
    m=ST[sid]
    vals=[qi+1,sid,
      (f"=IFERROR(VLOOKUP($B{q},{SNAP},2,FALSE),\"\")",m["name"]),
      (f"='健康度分级'!R{src}",m["score"]),(f"='健康度分级'!S{src}",m["grade"]),(f"='异常标记'!S{src}",m["anom_cnt"]),
      (f"='健康度分级'!T{src}",{"A健康":4,"B关注":3,"C预警":2,"D高危":1}[m["grade"]]),
      (f"=IFERROR(VLOOKUP(E{q},{RULES},3,FALSE),\"\")",GRADE_RULES[[g[0] for g in GRADE_RULES].index(m["grade"])][2]),
      (f"=IFERROR(VLOOKUP(E{q},{RULES},4,FALSE),0)",GRADE_RULES[[g[0] for g in GRADE_RULES].index(m["grade"])][3]),
      (f"=IFERROR(VLOOKUP(E{q},{RULES},2,FALSE),\"\")",GRADE_RULES[[g[0] for g in GRADE_RULES].index(m["grade"])][1]),
      (f"=IF('指标口径核算'!AM{src}>0,\"存在待复核数据缺陷，先完成数据复核再归因\",\"无待复核缺陷\")","存在待复核数据缺陷，先完成数据复核再归因" if m["def_open"]>0 else "无待复核缺陷")]
    fmts={1:INT,4:INT,6:INT,7:INT,9:INT}
    for j,v in enumerate(vals,1): put(ws,q,j,v,fmt=fmts.get(j))
put(ws,17,1,"队列闭合校验",bold=True); ws.merge_cells("A17:D17")
for j,h in enumerate(["校验项","左值","右值","差异"],1): put(ws,18,j,h,bold=True,fill=HDR)
qchecks=[
 ("门店覆盖","=COUNTA(B4:B15)",12),("D高危家数",'=COUNTIF(E4:E15,"D高危")',GRADE_CNT["D高危"]),
 ("C预警家数",'=COUNTIF(E4:E15,"C预警")',GRADE_CNT["C预警"]),("B关注家数",'=COUNTIF(E4:E15,"B关注")',GRADE_CNT["B关注"]),
 ("A健康家数",'=COUNTIF(E4:E15,"A健康")',GRADE_CNT["A健康"]),
 ("分级合计",'=COUNTIF(E4:E15,"A健康")+COUNTIF(E4:E15,"B关注")+COUNTIF(E4:E15,"C预警")+COUNTIF(E4:E15,"D高危")',12),
 ("异常门店数","=12-COUNTIF(F4:F15,0)",3),("最短SLA天数","=MIN(I4:I15)",1),
]
for i,(name,lf,lv) in enumerate(qchecks,19):
    put(ws,i,1,name); put(ws,i,2,(lf,lv),fmt=INT); put(ws,i,3,lv,fmt=INT)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0),fmt=INT)
    put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过"))
autowidth(ws,[6,10,30,12,11,9,9,16,10,64,30]); wrap_all(ws,1); ws.freeze_panes="A4"

# 勾稽校验
ws=wb.create_sheet("勾稽校验")
ws.cell(1,1,f"{ENTITY} · 门店客流转化周度监控 · 勾稽校验").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["校验项","左值","右值","差异","结果","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
bridge=lambda col: f"'指标口径核算'!{col}16"
gc=[
 ("门店覆盖数","=COUNTA('指标口径核算'!A4:A15)",12,12,"12家门店全覆盖"),
 ("日明细行数","=COUNTA('监控说明'!B29:B111)",83,83,"12店×7天-1缺报"),
 ("缺陷台账行数","=COUNTA('监控说明'!A115:A121)",7,7,"台账条数"),
 ("有效客流桥接",f"{bridge('F')}+{bridge('G')}-{bridge('H')}",0,0,"原始+调整-有效=0"),
 ("有效成交桥接",f"{bridge('I')}+{bridge('J')}-{bridge('K')}",0,0,"原始+调整-有效=0"),
 ("有效金额桥接",f"{bridge('L')}+{bridge('M')}-{bridge('N')}",0,0,"原始+调整-有效=0"),
 ("有效会员单数桥接",f"{bridge('O')}+{bridge('P')}-{bridge('Q')}",0,0,"原始+调整-有效=0"),
 ("有效会员金额桥接",f"{bridge('R')}+{bridge('S')}-{bridge('T')}",0,0,"原始+调整-有效=0"),
 ("A健康门店数",'=COUNTIF(\'健康度分级\'!S4:S15,"A健康")',GRADE_CNT["A健康"],GRADE_CNT["A健康"],"≥80分"),
 ("B关注门店数",'=COUNTIF(\'健康度分级\'!S4:S15,"B关注")',GRADE_CNT["B关注"],GRADE_CNT["B关注"],"65~79分"),
 ("C预警门店数",'=COUNTIF(\'健康度分级\'!S4:S15,"C预警")',GRADE_CNT["C预警"],GRADE_CNT["C预警"],"50~64分"),
 ("D高危门店数",'=COUNTIF(\'健康度分级\'!S4:S15,"D高危")',GRADE_CNT["D高危"],GRADE_CNT["D高危"],"<50分"),
 ("分级合计",'=COUNTIF(\'健康度分级\'!S4:S15,"A健康")+COUNTIF(\'健康度分级\'!S4:S15,"B关注")+COUNTIF(\'健康度分级\'!S4:S15,"C预警")+COUNTIF(\'健康度分级\'!S4:S15,"D高危")',12,12,"四档互斥"),
 ("异常门店数","=12-COUNTIF('异常标记'!S4:S15,0)",3,3,"异常数>0的门店"),
 ("异常标记合计","=SUM('异常标记'!S4:S15)",8,8,"N1~N6触发合计"),
 ("数据质量异常门店","=COUNTIF('指标口径核算'!AN4:AN15,1)",1,1,"存在待复核缺陷"),
 ("会员渗透越界","=COUNTIF('指标口径核算'!AO4:AO15,1)",0,0,"会员单数>成交单数"),
 ("机检命中数",'=COUNTIF(\'数据质量复算\'!O4:O10,"命中")',7,7,"缺陷机检条件"),
 ("全门店有效客流","=SUM('指标口径核算'!H4:H15)",TOTALS["foot"],TOTALS["foot"],"与结论总览一致"),
 ("全门店有效成交","=SUM('指标口径核算'!K4:K15)",TOTALS["ord"],TOTALS["ord"],"与结论总览一致"),
 ("健康度总分范围","=IF(AND(MIN('健康度分级'!R4:R15)>=0,MAX('健康度分级'!R4:R15)<=100),1,0)",1,1,"总分0~100"),
]
for i,(name,lf,lv,rv,note) in enumerate(gc,4):
    put(ws,i,1,name); put(ws,i,2,("="+lf if not lf.startswith("=") else lf,lv),fmt=NUM2); put(ws,i,3,rv,fmt=NUM2)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0),fmt=NUM2); put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过")); put(ws,i,6,note)
autowidth(ws,[24,16,14,10,8,44]); wrap_all(ws,1); ws.freeze_panes="A4"

# 监控说明（源数据快照，只读镜像）
ws=wb.create_sheet("监控说明")
ws.cell(1,1,f"{ENTITY} · 门店客流转化周度监控 · 数据口径与快照说明").font=TF; ws.merge_cells("A1:P1")
notes=[("数据口径","本周=2026-11-16至2026-11-22；环比基线=上周2026-11-09至11-15；同比基线=去年同期2025-11-17至11-23"),
 ("有效指标","有效值=原始周合计+已闭环缺陷调整；待复核缺陷不调整并触发N6异常"),
 ("客流量","门店客流计数器当日进店人次，单位人次"),
 ("成交口径","POS成交笔数与金额，不含退货冲正；金额单位人民币元"),
 ("转化率","成交单数÷客流量；分母为0按MAX(分母,1)守卫"),
 ("会员渗透率","会员单数÷成交单数；分母为0按MAX(分母,1)守卫"),
 ("健康度","总分=转化达成40+环比成交20+同比金额20+渗透达成20；≥80 A健康，65~79 B关注，50~64 C预警，<50 D高危"),
 ("异常标记","N1环比客流<-20%、N2环比成交<-15%、N3转化环比<-15%、N4同比客流<-25%、N5同比金额<-20%、N6待复核缺陷>0；异常数≥3为多指标异常")]
for i,(a,b) in enumerate(notes,3):
    put(ws,i,1,a,bold=True); put(ws,i,2,b); ws.merge_cells(start_row=i,start_column=2,end_row=i,end_column=12)
put(ws,12,1,"门店主数据快照（附件02只读镜像）",bold=True); ws.merge_cells("A12:M12")
sh=["门店ID","门店名称","大区","门店类型","开业日期","周转面积","上周客流","上周成交单数","上周成交金额","去年同期客流","去年同期成交单数","去年同期成交金额","本周纳入"]
for j,h in enumerate(sh,1): put(ws,13,j,h,bold=True,fill=HDR)
sfm={5:"yyyy-mm-dd",6:INT,7:INT,8:INT,9:NUM2,10:INT,11:INT,12:NUM2}
for i,s in enumerate(STORES):
    r=14+i
    row=[s[0],s[1],s[2],s[3],dt(s[4]),s[5],s[6],s[7],s[8],s[9],s[10],s[11],"是"]
    for j,v in enumerate(row,1): put(ws,r,j,v,fmt=sfm.get(j))
put(ws,27,1,"日明细快照（附件03只读镜像，83行）",bold=True); ws.merge_cells("A27:H27")
for j,h in enumerate(["门店ID","日期","星期","客流","成交单数","成交金额","会员单数","会员金额"],1): put(ws,28,j,h,bold=True,fill=HDR)
dfm={2:"yyyy-mm-dd",4:INT,5:INT,6:NUM2,7:INT,8:NUM2}
for i,r0 in enumerate(DAILY):
    r=29+i
    for j,v in enumerate([r0[0],r0[1],r0[2],r0[3],r0[4],r0[5],r0[6],r0[7]],1): put(ws,r,j,v,fmt=dfm.get(j))
put(ws,113,1,"缺陷台账快照（附件04只读镜像）",bold=True); ws.merge_cells("A113:M113")
for j,h in enumerate(["缺陷ID","门店ID","日期","缺陷类型","涉及字段","原始值说明","处理方式","调整客流","调整成交单数","调整成交金额","调整会员单数","调整会员金额","复核状态"],1): put(ws,114,j,h,bold=True,fill=HDR)
ffm={3:"yyyy-mm-dd",8:INT,9:INT,10:NUM2,11:INT,12:NUM2}
for i,d in enumerate(DEFECTS):
    r=115+i
    row=[d[0],d[1],dt(d[2]),d[3],d[4],d[5],d[6],d[7],d[8],d[9],d[10],d[11],d[12]]
    for j,v in enumerate(row,1): put(ws,r,j,v,fmt=ffm.get(j))
put(ws,123,1,"干预规则快照（附件05只读镜像）",bold=True); ws.merge_cells("A123:E123")
for j,h in enumerate(["健康度等级","干预动作","责任岗位","SLA天数","优先级"],1): put(ws,124,j,h,bold=True,fill=HDR)
for i,g in enumerate(GRADE_RULES):
    r=125+i
    for j,v in enumerate([g[0],g[1],g[2],g[3],g[4]],1): put(ws,r,j,v,fmt=INT if j in (4,5) else None)
put(ws,130,1,"类型基准快照",bold=True); ws.merge_cells("A130:C130")
for j,h in enumerate(["门店类型","基准转化率","基准会员渗透率"],1): put(ws,131,j,h,bold=True,fill=HDR)
for i,t in enumerate(["旗舰店","标准店","社区店"]):
    r=132+i; bc,bm=BENCH[t]
    put(ws,r,1,t); put(ws,r,2,bc,fmt=PCT6); put(ws,r,3,bm,fmt=PCT6)
autowidth(ws,[14,52,10,14,13,30,34,11,12,14,12,14,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---------- save and independent readback validation ----------
name="门店客流转化周度监控报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
# Recompute readback evidence: grade/flag consistency from cached values.
gsheet=wv["健康度分级"]; asheet=wv["异常标记"]; isheet=wv["指标口径核算"]
for idx,m in enumerate(MVALUES):
    r=idx+4
    assert gsheet.cell(r,19).value == m["grade"],(r,gsheet.cell(r,19).value,m["grade"])
    assert gsheet.cell(r,18).value == m["score"],(r,gsheet.cell(r,18).value,m["score"])
    assert asheet.cell(r,20).value == m["anom_tag"],(r,asheet.cell(r,20).value,m["anom_tag"])
    assert asheet.cell(r,19).value == m["anom_cnt"],(r,asheet.cell(r,19).value,m["anom_cnt"])
    assert isheet.cell(r,8).value == m["foot"],(r,isheet.cell(r,8).value,m["foot"])
    assert isheet.cell(r,11).value == m["ord"],(r,isheet.cell(r,11).value,m["ord"])
    assert isheet.cell(r,14).value == m["gmv"],(r,isheet.cell(r,14).value,m["gmv"])
assert all(wv["勾稽校验"].cell(r,5).value == "通过" for r in range(4,25))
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
scores=[m["score"] for m in MVALUES]; smean=sum(scores)/len(scores)
sstdev=(sum((x-smean)**2 for x in scores)/(len(scores)-1))**0.5
anom_tag_ids={t:[m["id"] for m in MVALUES if m["anom_tag"]==t] for t in ("无异常","单项异常","多指标异常")}
anom_rule_ids={k:[m["id"] for m in MVALUES if m["anom"][k]] for k in ("N1","N2","N3","N4","N5","N6")}
GRADE_IDS={g:[m["id"] for m in MVALUES if m["grade"]==g] for g in GRADE_ORDER}
ADJ_TOTALS={f:sum(m["adj_"+f] for m in MVALUES) for f in FIELDS}
RAW_TOTALS={f:sum(m["raw_"+f] for m in MVALUES) for f in FIELDS}
stats_core={
 "store_total":len(MVALUES),"daily_row_total":len(DAILY),"defect_total":len(DEFECTS),
 "defect_closed":sum(1 for d in DEFECTS if d[12]=="已闭环"),"defect_pending":sum(1 for d in DEFECTS if d[12]=="待复核"),
 "week_start":WEEK_START.isoformat(),"week_end":WEEK_END.isoformat(),
 "lw_start":LW_START.isoformat(),"lw_end":LW_END.isoformat(),"ly_start":LY_START.isoformat(),"ly_end":LY_END.isoformat(),
 "metric_totals":{"foot":TOTALS["foot"],"ord":TOTALS["ord"],"gmv":float(TOTALS["gmv"]),"mem":TOTALS["mem"],"mvg":float(TOTALS["mvg"])},
 "raw_totals":{k:float(v) for k,v in RAW_TOTALS.items()},"adjustment_totals":{k:float(v) for k,v in ADJ_TOTALS.items()},
 "conversion_rate_total":TOTALS["ord"]/TOTALS["foot"],"aov_total":float(TOTALS["gmv"]/TOTALS["ord"]),"member_penetration_total":TOTALS["mem"]/TOTALS["ord"],
 "grade_counts":{g:GRADE_CNT[g] for g in GRADE_ORDER},"grade_ids":GRADE_IDS,
 "score_min":min(scores),"score_max":max(scores),"score_avg":smean,"score_stdev":sstdev,
 "anomaly_tag_counts":{t:ANOM_TAG_CNT[t] for t in ("无异常","单项异常","多指标异常")},"anomaly_tag_ids":anom_tag_ids,
 "anomaly_rule_counts":ANOM_RULE_CNT,"anomaly_rule_ids":anom_rule_ids,"anomaly_flag_total":sum(ANOM_RULE_CNT.values()),
 "data_quality_flag_stores":[m["id"] for m in MVALUES if m["def_open"]>0],
 "penetration_over_stores":[m["id"] for m in MVALUES if m["mem"]>m["ord"]],
 "store_metrics":{m["id"]:dict(name=m["name"],region=m["region"],stype=m["stype"],foot=m["foot"],ord=m["ord"],gmv=float(m["gmv"]),mem=m["mem"],mvg=float(m["mvg"]),conv=m["conv"],aov=float(m["aov"]),memp=m["memp"],foot_mom=m["foot_mom"],ord_mom=m["ord_mom"],gmv_mom=m["gmv_mom"],foot_yoy=m["foot_yoy"],ord_yoy=m["ord_yoy"],gmv_yoy=m["gmv_yoy"],conv_mom=m["conv_mom"],score=m["score"],grade=m["grade"],anom_cnt=m["anom_cnt"],anom_tag=m["anom_tag"],def_cnt=m["def_cnt"],def_open=m["def_open"],priority={"A健康":4,"B关注":3,"C预警":2,"D高危":1}[m["grade"]],owner=GRADE_RULES[[g[0] for g in GRADE_RULES].index(m["grade"])][2],sla_days=GRADE_RULES[[g[0] for g in GRADE_RULES].index(m["grade"])][3],action=GRADE_RULES[[g[0] for g in GRADE_RULES].index(m["grade"])][1]) for m in MVALUES},
}
CLOSURE_DIFFS={
 "store_count":len(MVALUES)-12,
 "daily_rows":len(DAILY)-83,
 "defect_split":stats_core["defect_closed"]+stats_core["defect_pending"]-len(DEFECTS),
 "grade_sum":sum(GRADE_CNT.values())-12,
 "anomaly_tag_sum":sum(ANOM_TAG_CNT.values())-12,
 "anomaly_rule_vs_flags":sum(ANOM_RULE_CNT.values())-sum(m["anom_cnt"] for m in MVALUES),
 "bridge_foot":sum(m["raw_foot"]+m["adj_foot"]-m["foot"] for m in MVALUES),
 "bridge_ord":sum(m["raw_ord"]+m["adj_ord"]-m["ord"] for m in MVALUES),
 "bridge_gmv":float(sum(m["raw_gmv"]+m["adj_gmv"]-m["gmv"] for m in MVALUES)),
 "bridge_mem":sum(m["raw_mem"]+m["adj_mem"]-m["mem"] for m in MVALUES),
 "bridge_mvg":float(sum(m["raw_mvg"]+m["adj_mvg"]-m["mvg"] for m in MVALUES)),
 "raw_plus_adj_vs_eff":float(sum((m["raw_"+f]+m["adj_"+f])-m[f] for m in MVALUES for f in FIELDS)),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

skill_desc="门店日常经营工作流是「门店运营」域下实体零售门店的日常经营监控工作流，覆盖客流统计、成交转化、会员渗透、异常预警与干预建议的周度闭环管理。"
roles="门店运营经理、零售数据分析师、区域运营负责人、店长、商品运营专员"
ability="客流转化指标口径核算 ||| 数据质量缺陷识别与处理 ||| 健康度分级判定 ||| 环比同比异常标记 ||| 会员渗透分析 ||| 分级干预建议输出 [5/6]"

prompt=f"""你是{ENTITY}门店运营经理。2026-W47（2026-11-16至2026-11-22）门店客流转化周度监控已结束，需对12家门店完成周度监控并输出《门店客流转化周度监控报告.xlsx》，供区域运营周会、门店干预排期和总部经营复盘使用。

现提供：附件01监控任务书与指标口径；附件02门店主数据与基线台账（12家门店，含上周与去年同期基线）；附件03本周客流成交日明细（83行原始上报，含缺陷）；附件04数据质量缺陷台账（7条）；附件05健康度分级与干预规则。

请完成：①按口径核算每店本周客流量、成交单数、成交金额、会员单数、会员金额的原始周合计，并按缺陷台账中已闭环缺陷的调整值得到有效指标；转化率=有效成交单数÷有效客流量、客单价=有效成交金额÷有效成交单数、会员渗透率=有效会员单数÷有效成交单数，分母为0按1处理；②对7条数据质量缺陷逐条机检复核并说明处理方式（回补/剔除/确认/待复核），仅已闭环缺陷调整计入有效指标，待复核缺陷触发数据质量异常；③按附件05规则计算健康度总分（转化达成40+环比成交20+同比金额20+渗透达成20）并分级A健康/B关注/C预警/D高危；④对环比客流<-20%、环比成交<-15%、转化率环比<-15%、同比客流<-25%、同比成交金额<-20%、存在待复核缺陷6条规则逐店标记N1~N6并汇总异常数；⑤按健康度等级输出分级干预建议（动作/责任岗位/SLA），按优先级编制执行队列；⑥完成门店数、日明细行数、缺陷条数、分级分布、异常标记合计与有效指标桥接勾稽。

注意：本题只做周度监控与干预建议输出，不执行补货、调价或人员调整。所有金额用Decimal与ROUND_HALF_UP保留2位小数，百分比保留6位小数；12家门店、83行日明细、7条缺陷、四档分级与六类异常标记必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《门店客流转化周度监控报告》目标结论
（{ENTITY} · 2026-W47 · 2026-11-16至2026-11-22）

一、监控覆盖与数据质量
12家门店全覆盖，日明细83行（12店×7天-1缺报）。数据质量缺陷台账7条：已闭环6条、待复核1条（S12会员金额缺失）。已闭环调整合计：客流+18人次、成交单数-3笔、成交金额-900.00元、会员单数-22笔、会员金额-7040.00元；全部7条缺陷机检条件命中。

二、全门店有效指标
全门店有效客流{TOTALS["foot"]}人次、有效成交单数{TOTALS["ord"]}笔、有效成交金额{TOTALS["gmv"]:.2f}元、会员单数{TOTALS["mem"]}笔、会员金额{TOTALS["mvg"]:.2f}元。全门店转化率{TOTALS["ord"]/TOTALS["foot"]*100:.6f}%、客单价{float(TOTALS["gmv"]/TOTALS["ord"]):.2f}元/笔、会员渗透率{TOTALS["mem"]/TOTALS["ord"]*100:.6f}%。

三、健康度分级
健康度总分=转化达成40+环比成交20+同比金额20+渗透达成20，满分100分。分级结果：A健康{GRADE_CNT["A健康"]}家（{"、".join(GRADE_IDS["A健康"])}）、B关注{GRADE_CNT["B关注"]}家（{"、".join(GRADE_IDS["B关注"])}）、C预警{GRADE_CNT["C预警"]}家（{"、".join(GRADE_IDS["C预警"])}）、D高危{GRADE_CNT["D高危"]}家（{"、".join(GRADE_IDS["D高危"])}），合计12家；总分最小{min(scores)}分、最大{max(scores)}分、均值{smean:.2f}分、样本标准差{sstdev:.2f}分。

四、异常标记
六条规则触发合计{sum(ANOM_RULE_CNT.values())}个标记，覆盖{sum(1 for m in MVALUES if m["anom_cnt"]>0)}家门店：N1客流环比{ANOM_RULE_CNT["N1"]}家、N2成交环比{ANOM_RULE_CNT["N2"]}家、N3转化环比{ANOM_RULE_CNT["N3"]}家、N4同比客流{ANOM_RULE_CNT["N4"]}家、N5同比金额{ANOM_RULE_CNT["N5"]}家、N6数据质量{ANOM_RULE_CNT["N6"]}家。多指标异常{ANOM_TAG_CNT["多指标异常"]}家（{"、".join(anom_tag_ids["多指标异常"])}）、单项异常{ANOM_TAG_CNT["单项异常"]}家（{"、".join(anom_tag_ids["单项异常"])}）、无异常{ANOM_TAG_CNT["无异常"]}家。

五、分级干预
D高危{GRADE_CNT["D高危"]}家（{"、".join(GRADE_IDS["D高危"])}，最低分{min(m["score"] for m in MVALUES if m["grade"]=="D高危")}分）24小时应急响应、区域运营经理每日数据日报；C预警{GRADE_CNT["C预警"]}家（{"、".join(GRADE_IDS["C预警"])}）48小时内提交改善计划；B关注{GRADE_CNT["B关注"]}家（{"、".join(GRADE_IDS["B关注"])}）店长周度复盘；A健康{GRADE_CNT["A健康"]}家（{"、".join(GRADE_IDS["A健康"])}）维持正常运营并纳入区域标杆复盘。数据质量异常门店{"、".join(m["id"] for m in MVALUES if m["def_open"]>0)}须先完成数据复核再归因。

六、交付要求
交付物须保留12家门店×41列指标口径核算、7条缺陷机检与门店汇总、健康度评分分级、六类异常标记、按优先级排序的干预执行队列及勾稽校验。校验表须闭合12家门店、83行日明细、7条缺陷、四档分级12家、异常标记8个、五组有效指标桥接差均为0；金额2位小数、百分比6位小数。"""

steps=[
 "锁定口径：本周2026-11-16至11-22，环比上周11-09至11-15，同比去年同期2025-11-17至11-23；指标与阈值以附件01/05为准。",
 "识别并处理数据质量缺陷：对7条缺陷逐条按客观条件机检（客流=0且成交>0、整日无记录、会员单数>成交单数、负值、金额缺失、异常激增），区分已闭环调整与待复核。",
 "核算有效指标：日明细按门店汇总原始值，叠加已闭环缺陷调整得到有效客流/成交/金额/会员指标；转化率、客单价、会员渗透率按MAX分母守卫计算。",
 "复算环比同比：有效指标对上周与去年同期基线计算客流/成交/金额变化率及转化率环比相对变化。",
 "健康度分级：按类型基准计算转化达成率与渗透达成率，四项得分合计后按80/65/50分档判定A/B/C/D。",
 "异常标记与干预：按N1~N6阈值逐店标记并汇总异常数；按等级匹配干预动作、责任岗位与SLA，编制优先级执行队列并完成勾稽。",
]

rubrics=[
 ["指标口径核算完整且有效值正确","12家门店须完成客流/成交单数/成交金额/会员单数/会员金额5项原始合计与有效值，以及转化率、客单价、会员渗透率；有效值=原始周合计+已闭环缺陷调整","客流转化监控的核心是先保证指标口径再谈分级，原始与调整必须分列","附件01指标口径、附件03日明细、附件04缺陷台账、交付物指标口径核算","全门店有效客流18930人次、成交2830笔、金额926095.00元、会员1306笔/444775.00元；容差±0","允许调整列顺序或拆分原始/调整页，但每店每指标必须可由日明细与台账独立复算","只给有效值不列原始与调整、或把待复核缺陷也计入调整——口径核算失败"],
 ["数据质量缺陷识别与处理正确","7条缺陷须逐条机检并说明处理方式；已闭环6条调整计入有效指标，待复核1条（S12会员金额）不调整并触发N6","缺陷处理先于指标核算，处理口径错误会传导到全部下游指标","附件04缺陷台账、交付物数据质量复算","已闭环调整合计客流+18、成交-3、金额-900.00、会员单数-22、会员金额-7040.00；机检命中7/7；容差±0","允许调整机检公式写法，但每条缺陷必须有可复算的客观触发条件","漏掉S09整日缺报、把QC-07会员日活动当异常剔除、或待复核缺陷计入有效值——缺陷处理失败"],
 ["环比同比变化率核算正确","每店须计算环比客流/成交/金额变化率、同比客流/成交/金额变化率及转化率环比相对变化率，基于缺陷处理后有效指标","环比同比是异常标记与健康度得分的输入，基线选错则全盘失真","附件02基线台账、交付物指标口径核算/异常标记","上周基线为2026-11-09至11-15、同比为2025-11-17至11-23；变化率保留6位小数；容差±0.000001","允许用指数或图表示意，但分子分母必须与口径一致","用原始值代替有效值算环比同比、或基线周选错——变化率错误"],
 ["健康度评分与分级判定正确","每店按转化达成40+环比成交20+同比金额20+渗透达成20计分，总分≥80为A健康、65~79为B关注、50~64为C预警、<50为D高危","分级是干预资源分配的依据，得分项权重与档位必须按附件05执行","附件05健康度规则、附件02类型基准、交付物健康度分级","A4/B3/C3/D2各档家数；总分最小32分、最大100分、均值72.083333分、样本标准差24.373825分；容差±0.01分","允许合并展示得分项，但四项得分与档位必须可复算","只用转化率单指标分级、或档位阈值写错（如90分为A）——分级判定失败"],
 ["环比同比异常标记正确","N1~N6六条规则逐店判定：环比客流<-20%、环比成交<-15%、转化环比<-15%、同比客流<-25%、同比金额<-20%、待复核缺陷>0；异常数≥3为多指标异常","异常标记决定干预优先级，阈值与方向（下滑）必须严格按规则","附件05异常标记规则、交付物异常标记","触发合计8个：N1=1、N2=1、N3=1、N4=2、N5=2、N6=1；多指标异常2家（S05/S09）、单项1家（S12）、无异常9家；容差±0","允许增加异常说明列，但六条规则的触发条件不得改动","漏标S12的N6、把S07同比-8%误判为N5（阈值-20%）、或异常数汇总不闭合——标记失败"],
 ["会员渗透分析正确","会员渗透率=有效会员单数÷有效成交单数；按门店类型基准（旗舰50%/标准45%/社区40%）计算渗透达成率并计入健康度渗透得分","会员渗透是母婴零售复购核心指标，须区分会员口径冲突剔除与真实渗透","附件01指标口径、附件05分级规则、交付物指标口径核算/健康度分级","全门店会员渗透46.148410%；会员单数>成交单数的门店数=0；渗透达成率按类型基准复算","允许增加会员客单对比分析，但渗透率分母必须为有效成交单数","用会员金额代替会员单数、或把QC-04剔除日仍计入渗透——渗透分析错误"],
 ["分级干预建议输出正确","按健康度等级匹配干预动作/责任岗位/SLA（A店长7天/B区域运营负责人7天/C区域运营负责人3天/D区域运营经理1天），输出按优先级排序的执行队列","干预建议必须可执行到人到时限，队列顺序与分级一一对应","附件05干预建议矩阵、交付物干预建议","D高危2家SLA=1天、C预警3家SLA=3天、B关注3家SLA=7天、A健康4家SLA=7天；队列首位S05（32分）；容差±0","允许调整队列内排序说明，但等级-动作-岗位-SLA映射不得改变","所有门店给同一建议、漏掉S12数据质量提示、或SLA与等级不匹配——干预输出失败"],
 ["统计闭合、勾稽与精度正确","门店12家、日明细83行、缺陷7条（闭环6+待复核1）、分级四档合计12、异常标记8个、五组指标桥接差均为0；金额2位小数Decimal+ROUND_HALF_UP、百分比6位小数","监控报告必须可复算，勾稽差和精度直接影响经营决策可信度","附件05统计闭合口径、交付物勾稽校验/各表合计行","占比类按12家分母；金额926095.00/444775.00；桥接差0；容差±0.01","允许增加更多校验项，但不得改变分母、精度或互斥分类","百分比只留2位、用银行家舍入、有效指标桥接差非零——统计错误"],
 ["报告结构完整与证据可追溯","交付物须含监控结论总览、指标口径核算、数据质量复算、健康度分级、异常标记、干预建议、勾稽校验、监控说明8表；每店结论可回溯到日明细与缺陷台账","周度监控是决策底稿，结构完整和证据链缺一不可","交付物全簿、附件01~05","8个工作表、真实公式含OOXML缓存、回读零误差；容差：表缺失即失败","允许调整列顺序或合并说明页，但每店指标/分级/异常/干预四要素必须齐全","只输出结论名单、无指标核算过程、或缺陷调整无台账支撑——结构失败"],
 ["门店客流转化治理洞察与执行建议（加分项）","提出至少1条基于实算结果的治理建议，如针对S05/S09双指标异常的社区店模型复盘、S12数据质量待复核闭环时限、或会员渗透分层运营策略","加分项考察把监控底稿转化为经营决策的能力","交付物监控结论总览/干预建议/异常标记","建议必须引用具体门店、分数、标记数或金额，不得为空泛表述","允许其他等价洞察，如按大区排布巡店或复盘会员日活动S01的转化漏斗","只复述结论无数据支撑、或建议绕过数据质量复核直接归因——不构成加分"],
]

spec={
 "tid":TID,"s2":"门店日常经营工作流","s3":"监控门店客流转化","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability":ability,
 "qualification":"8年实体零售门店运营与客流分析经验，主导过连锁母婴零售门店周度经营监控；熟悉POS成交、客流计数器、会员系统三路数据口径，能独立完成转化率/客单价/会员渗透率核算、数据质量缺陷机检处理、健康度分级与环比同比异常预警；能够把门店级日明细转化为可审计、可复算、可执行的周度监控报告与分级干预队列。",
 "prompt":prompt,
 "attach_list":"附件01_监控任务书与指标口径.xlsx；附件02_门店主数据与基线台账.xlsx；附件03_本周客流成交明细.xlsx；附件04_数据质量缺陷台账.xlsx；附件05_健康度分级与干预规则.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为客流转化周度监控不是单表统计。附件01固化指标口径与MAX分母守卫；附件02提供12家门店主数据与上周/去年同期基线；附件03提供83行日明细原始上报（含缺报与异常值）；附件04提供7条数据质量缺陷及调整值；附件05提供健康度评分权重、六条异常阈值、分级干预矩阵和统计闭合口径。缺任一附件，缺陷处理、基线对齐、分级或干预映射均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"门店客流转化周度监控报告.xlsx（deliverables/，8个工作表：监控结论总览/指标口径核算/数据质量复算/健康度分级/异常标记/干预建议/勾稽校验/监控说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出周期、覆盖与核心结论数字；指标核算保留12店×41列原始/调整/有效/基线/变化率全链路；数据质量复算保留7条缺陷机检与按店汇总；健康度分级保留四项得分与档位；异常标记保留N1~N6逐店判定；干预建议给出等级-动作-岗位-SLA队列；勾稽校验闭合计数与桥接；说明表保存五路源数据快照。该底稿是区域周会、门店干预和总部复盘的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"门店运营经理"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="客流转化指标口径核算 \\|\\|\\| 数据质量缺陷识别与处理 \\|\\|\\| 健康度分级判定 \\|\\|\\| 环比同比异常标记 \\|\\|\\| 会员渗透分析 \\|\\|\\| 分级干预建议输出 [5/6]"
task_md=f'''---
title: 监控门店客流转化 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 监控门店客流转化 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 门店日常经营工作流 |
| 三级Skill | 监控门店客流转化 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 2026-W47 门店客流转化周度监控。监控周期2026-11-16至11-22，对象为12家门店（华东/华南/华北/西南各3家，含旗舰/标准/社区三类）。任务链路为指标口径核算→数据质量缺陷处理→有效指标与环比同比→健康度分级→N1~N6异常标记→分级干预队列→勾稽闭合。

## 与同波其他题区隔

- 本题只做**客流转化周度监控与干预建议**，不做商品可售率监控、运营任务调整、销售目标达成分析或经营异常处置计划。
- 核心证据是客流/成交/转化率/客单价/会员渗透五指标、7条数据质量缺陷、健康度四档分级与六条异常阈值。
- 场景锚点为周度客流转化闭环管理，不是大促专项或单次异常处置。

## meta 说明

`skill_desc`、`roles` 逐字采用权威 brief 的 P1 组二契约；ability 为**异常形态 verbatim**（6项但后缀 `[5/6]`，项数≠N），spec.json 只写 `ability` 字段不写 ability_options/ability_pick，compose_ability 原样透传，answer.json 能力串 `[5/6]` 恰出现1次。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 门店：{len(MVALUES)}家；日明细：{len(DAILY)}行；缺陷：{len(DEFECTS)}条（已闭环{stats_core["defect_closed"]}+待复核{stats_core["defect_pending"]}）。
- 全门店有效指标：客流{TOTALS["foot"]}人次、成交{TOTALS["ord"]}笔、金额{TOTALS["gmv"]:.2f}元、会员{TOTALS["mem"]}笔/{TOTALS["mvg"]:.2f}元；转化率{TOTALS["ord"]/TOTALS["foot"]*100:.6f}%、客单价{float(TOTALS["gmv"]/TOTALS["ord"]):.2f}元、渗透率{TOTALS["mem"]/TOTALS["ord"]*100:.6f}%。
- 健康度：A{GRADE_CNT["A健康"]}/B{GRADE_CNT["B关注"]}/C{GRADE_CNT["C预警"]}/D{GRADE_CNT["D高危"]}；总分{min(scores)}~{max(scores)}分，均值{smean:.2f}、标准差{sstdev:.2f}。
- 异常：标记合计{sum(ANOM_RULE_CNT.values())}个（N1~N6={{{",".join(f"{k}:{ANOM_RULE_CNT[k]}" for k in ("N1","N2","N3","N4","N5","N6"))}}}）；多指标异常{ANOM_TAG_CNT["多指标异常"]}家、单项{ANOM_TAG_CNT["单项异常"]}家、无异常{ANOM_TAG_CNT["无异常"]}家。
- 调整合计：客流{ADJ_TOTALS["foot"]:+d}、成交{ADJ_TOTALS["ord"]:+d}、金额{float(ADJ_TOTALS["gmv"]):+.2f}、会员单数{ADJ_TOTALS["mem"]:+d}、会员金额{float(ADJ_TOTALS["mvg"]):+.2f}。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_监控任务书与指标口径.xlsx、附件02_门店主数据与基线台账.xlsx、附件03_本周客流成交明细.xlsx、附件04_数据质量缺陷台账.xlsx、附件05_健康度分级与干预规则.xlsx
- `deliverables/`（1）：门店客流转化周度监控报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 监控门店客流转化 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 监控门店客流转化

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 门店日常经营工作流 |
| 三级Skill | 监控门店客流转化 |
| 场景 | 门店客流转化周度监控：五指标口径核算、数据质量缺陷处理、健康度分级、环比同比异常标记、分级干预建议 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：客流转化指标口径核算、数据质量缺陷识别与处理、健康度分级判定、环比同比异常标记、会员渗透分析、分级干预建议输出（ability verbatim，后缀 [5/6] 项数≠N 异常形态）。
- meta_hit=true；difficulty=high；online=false。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 监控周期：2026-W47（2026-11-16至11-22）；环比基线上周11-09至11-15；同比基线2025-11-17至11-23。
- 对象：12家门店（华东/华南/华北/西南各3家；旗舰/标准/社区三类）。
- 指标：客流、成交单数、成交金额、会员单数、会员金额；有效值=原始周合计+已闭环缺陷调整。
- 比率：转化率=成交÷客流、客单价=金额÷成交、会员渗透率=会员单数÷成交，分母MAX(,1)守卫。
- 缺陷：7条（回补/剔除/口径冲突/确认/待复核）；待复核不调整并触发N6。
- 健康度：转化达成40+环比成交20+同比金额20+渗透达成20；≥80 A、65~79 B、50~64 C、<50 D。
- 异常：N1环比客流<-20%、N2环比成交<-15%、N3转化环比<-15%、N4同比客流<-25%、N5同比金额<-20%、N6待复核>0；异常数≥3为多指标异常。
- 干预：A店长7天/B区域运营负责人7天/C区域运营负责人3天/D区域运营经理1天。

## 与同波题目的实质区隔

本题是「监控门店客流转化」P1题，只做客流转化周度监控闭环：指标核算→缺陷处理→分级→异常标记→干预建议。不做商品可售率监控（组一）、运营任务调整（组三）、销售目标达成分析（组四）和经营异常处置计划（组五）。与组五异常识别题相比，本题异常标记服务于健康度分级与干预排期，且包含数据质量缺陷机检与会员渗透分析两个独有能力。

## 关键数字（stats.json实算）

- 覆盖：12家门店、83行日明细、7条缺陷（闭环{stats_core["defect_closed"]}/待复核{stats_core["defect_pending"]}）；闭合差全部为0。
- 有效指标：客流{TOTALS["foot"]}、成交{TOTALS["ord"]}、金额{TOTALS["gmv"]:.2f}、会员{TOTALS["mem"]}/{TOTALS["mvg"]:.2f}；转化率{TOTALS["ord"]/TOTALS["foot"]*100:.6f}%、客单价{float(TOTALS["gmv"]/TOTALS["ord"]):.2f}、渗透率{TOTALS["mem"]/TOTALS["ord"]*100:.6f}%。
- 分级：A{GRADE_CNT["A健康"]}（{"、".join(GRADE_IDS["A健康"])}）、B{GRADE_CNT["B关注"]}（{"、".join(GRADE_IDS["B关注"])}）、C{GRADE_CNT["C预警"]}（{"、".join(GRADE_IDS["C预警"])}）、D{GRADE_CNT["D高危"]}（{"、".join(GRADE_IDS["D高危"])}）；均值{smean:.2f}、标准差{sstdev:.2f}。
- 异常：{sum(ANOM_RULE_CNT.values())}个标记；规则分布N1~N6={{{",".join(f"{k}:{ANOM_RULE_CNT[k]}" for k in ("N1","N2","N3","N4","N5","N6"))}}}；多指标异常{ANOM_TAG_CNT["多指标异常"]}家。
- 调整：客流{ADJ_TOTALS["foot"]:+d}、成交{ADJ_TOTALS["ord"]:+d}、金额{float(ADJ_TOTALS["gmv"]):+.2f}、会员单数{ADJ_TOTALS["mem"]:+d}、会员金额{float(ADJ_TOTALS["mvg"]):+.2f}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_监控任务书与指标口径.xlsx、附件02_门店主数据与基线台账.xlsx、附件03_本周客流成交明细.xlsx、附件04_数据质量缺陷台账.xlsx、附件05_健康度分级与干预规则.xlsx
- deliverables/：门店客流转化周度监控报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","stores":len(MVALUES),"daily_rows":len(DAILY),"defects":len(DEFECTS),"grades":dict(GRADE_CNT),"anomaly_flags":sum(ANOM_RULE_CNT.values()),"foot_total":TOTALS["foot"],"ord_total":TOTALS["ord"],"gmv_total":float(TOTALS["gmv"])},ensure_ascii=False))
