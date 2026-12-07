#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037476782772004 识别订单履约延误（棉朵BloomBaby全渠道90天订单履约台账·常规延误识别）。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
import random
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

TID = "7709037476782772004"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
REPORT_DATE = date(2026, 11, 20)          # 判定基准日：全部订单承诺送达日已过、实际送达已闭合
WIN_START, WIN_END = date(2026, 8, 1), date(2026, 10, 29)   # 订单台账期间：90天
WIN_DAYS = (WIN_END - WIN_START).days + 1                      # =90
N_ORDERS = 420
DELAY_P = 0.17                              # 延误基础概率（再经基准日余量截断）
BUCKETS = [("1-3天", 1, 3), ("4-7天", 4, 7), ("8-14天", 8, 14), ("15天及以上", 15, 21)]
BUCKET_W = [0.55, 0.30, 0.12, 0.03]
FAMILIES = ["仓内延误", "干线延误", "末端延误", "异常件延误"]
PRIORITIES = ["紧急", "高", "中", "低"]
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"
def f2(x): return float(money(x))

# 渠道：代码, 全称, 仓内时效天数(下单审核+拣货打包), 占比权重
CHANNELS = [
 ("天猫", "天猫旗舰店", 2, 0.24),
 ("京东", "京东自营旗舰店", 2, 0.16),
 ("抖音", "抖音商城", 1, 0.20),
 ("拼多多", "拼多多百亿补贴", 3, 0.14),
 ("小红书", "小红书商城", 1, 0.08),
 ("私域", "会员小程序商城", 2, 0.10),
 ("企业团购", "企业团购/批发业务", 4, 0.08),
]
# 收货区域：区域, 发货仓, 干线时效天数, 末端时效天数, 权重
REGIONS = [
 ("上海", "华东仓（嘉兴）", 1, 1, 0.19),
 ("江苏", "华东仓（嘉兴）", 1, 1, 0.13),
 ("浙江", "华东仓（嘉兴）", 1, 1, 0.10),
 ("广东", "华南仓（东莞）", 2, 1, 0.13),
 ("福建", "华南仓（东莞）", 2, 1, 0.04),
 ("北京", "华北仓（廊坊）", 2, 1, 0.10),
 ("山东", "华北仓（廊坊）", 2, 2, 0.07),
 ("湖北", "华东仓（嘉兴）", 3, 2, 0.09),
 ("四川", "华东仓（嘉兴）", 3, 3, 0.09),
 ("重庆", "华东仓（嘉兴）", 3, 3, 0.06),
]
WAREHOUSES = ["华东仓（嘉兴）", "华南仓（东莞）", "华北仓（廊坊）"]
# 实付金额价格点（母婴快消客单）
PRICE_POINTS = [(59, 10), (89, 14), (99, 10), (129, 14), (159, 10), (199, 12),
                (259, 8), (299, 8), (399, 6), (459, 4), (599, 3), (899, 0.5), (1299, 0.2)]
CH_NAME = {c[0]: c[1] for c in CHANNELS}
CH_INNER = {c[0]: c[2] for c in CHANNELS}
RG_WARE = {r[0]: r[1] for r in REGIONS}
RG_TRUNK = {r[0]: r[2] for r in REGIONS}
RG_LAST = {r[0]: r[3] for r in REGIONS}
SLA = {(c[0], r[0]): c[2] + r[2] + r[3] for c in CHANNELS for r in REGIONS}
assert len(SLA) == 70 and min(SLA.values()) >= 3 and max(SLA.values()) <= 10

# 原因明细 -> 原因家族（18行映射，含"—"->"—"；交付物VLOOKUP唯一事实源在监控说明）
FAMILY_REASONS = {
 "仓内延误": ["拣货波次积压", "盘点冻结下架", "缺货临时调拨", "打包复核延迟"],
 "干线延误": ["干线运输延误", "分拨中心积压", "干线爆仓绕行", "线路管制停运"],
 "末端延误": ["末端网点积压", "派送失败重派", "偏远地区时效不足", "末端承运商延误"],
 "异常件延误": ["包裹破损换件", "地址异常改派", "拒收退回重发", "丢件核查补发", "客服改址二次派送"],
}
REASON2FAMILY = {"—": "—"}
for fam, rs in FAMILY_REASONS.items():
    for r in rs:
        REASON2FAMILY[r] = fam
assert len(REASON2FAMILY) == 18
FAMILY_W = [0.30, 0.25, 0.30, 0.15]          # 无致延误异常时的家族权重
EXC_CAUSAL_REASON = {"地址异常": "地址异常改派", "拒收退回": "拒收退回重发",
                     "包裹破损": "包裹破损换件", "丢件核查": "丢件核查补发", "客服改址": "客服改址二次派送"}
CAUSAL_EXC = set(EXC_CAUSAL_REASON)
NON_CAUSAL_EXC = ["签收争议"]
ALL_EXC_TYPES = ["地址异常", "拒收退回", "包裹破损", "丢件核查", "客服改址", "签收争议"]
EXC_STATUS = ["已办结", "处理中", "已赔付"]

# ---------- 订单池生成（确定性随机，seed固定可复算） ----------
rng = random.Random(20260801)
_chs = [c[0] for c in CHANNELS]; _chw = [c[3] for c in CHANNELS]
_rgs = [r[0] for r in REGIONS]; _rgw = [r[4] for r in REGIONS]
_pas = [p[0] for p in PRICE_POINTS]; _paw = [p[1] for p in PRICE_POINTS]
ORDERS = []
for i in range(N_ORDERS):
    ch = rng.choices(_chs, _chw)[0]
    rg = rng.choices(_rgs, _rgw)[0]
    amt = D(rng.choices(_pas, _paw)[0])
    odate = WIN_START + timedelta(days=rng.randint(0, WIN_DAYS - 1))
    pd_days = SLA[(ch, rg)]
    pdate = odate + timedelta(days=pd_days)
    slack = (REPORT_DATE - pdate).days            # 基准日可见的最大延误天数
    delayed = slack >= 1 and rng.random() < DELAY_P
    dd = 0
    if delayed:
        b = rng.choices(range(4), BUCKET_W)[0]
        lo, hi = BUCKETS[b][1], BUCKETS[b][2]
        dd = min(rng.randint(lo, hi), slack)
        if dd < 1:
            delayed, dd = False, 0
    if delayed:
        adate = pdate + timedelta(days=dd)
    else:
        adate = pdate - timedelta(days=rng.randint(0, 2))   # 准时/提前0-2天
    ORDERS.append(dict(seq=i, id=None, od=odate, ch=ch, rg=rg, wh=RG_WARE[rg],
                       amt=amt, pd=pd_days, pdate=pdate, dd=dd, delayed=delayed,
                       ad=adate, reason="—", exc=[], exc_flag=0, exc_type="—", pri="—"))
ORDERS.sort(key=lambda o: (o["od"], o["seq"]))
for k, o in enumerate(ORDERS):
    o["id"] = f"SO-2026-{k + 1:04d}"
    o["row"] = 4 + k                                # 交付物「订单判定明细」行位

# ---------- 异常事件：12延误单+12准时单，各1~2事件 ----------
_dl = [o for o in ORDERS if o["delayed"]]
_tm = [o for o in ORDERS if not o["delayed"]]
EXC_ORDERS = rng.sample(_dl, 12) + rng.sample(_tm, 12)
EVENTS = []
eid_n = 0
for o in EXC_ORDERS:
    n_ev = 1 + (1 if rng.random() < 0.30 else 0)
    types = []
    # 延误异常单偏向致延误类型；准时异常单偏向不必然致延误类型
    pool = ([t for t in ALL_EXC_TYPES if t in CAUSAL_EXC] * 3 + NON_CAUSAL_EXC) if o["delayed"] \
        else ([t for t in ALL_EXC_TYPES if t not in CAUSAL_EXC] * 2 + list(CAUSAL_EXC))
    for _ in range(n_ev):
        t = rng.choice(pool)
        types.append(t)
    o["exc"] = types
    o["exc_flag"] = 1
    o["exc_type"] = types[0]
    for t in types:
        eid_n += 1
        span = max(0, (min(o["ad"], REPORT_DATE) - o["od"]).days)
        ed = o["od"] + timedelta(days=rng.randint(0, span))
        EVENTS.append(dict(id=f"EX-2026-{eid_n:03d}", oid=o["id"], o=o, etype=t, ed=ed,
                           estate=rng.choice(EXC_STATUS)))
EVENTS.sort(key=lambda e: (e["ed"], e["id"]))
for k, e in enumerate(EVENTS):
    e["id"] = f"EX-2026-{k + 1:03d}"

# ---------- 延误原因明细与家族 ----------
for o in ORDERS:
    if not o["delayed"]:
        continue
    causal = [t for t in o["exc"] if t in CAUSAL_EXC]
    if causal and rng.random() < 0.65:
        o["reason"] = EXC_CAUSAL_REASON[causal[0]]
    else:
        fam = rng.choices(FAMILIES, FAMILY_W)[0]
        o["reason"] = rng.choice(FAMILY_REASONS[fam])
    assert REASON2FAMILY[o["reason"]] in FAMILIES
for o in ORDERS:
    o["family"] = REASON2FAMILY[o["reason"]]

# ---------- 分级优先级（与交付物公式同规则） ----------
def priority_of(dd, amt):
    if dd == 0:
        return "—"
    if dd >= 8 or (amt >= 800 and dd >= 4):
        return "紧急"
    if dd >= 4 or (amt >= 500 and dd >= 2):
        return "高"
    if dd >= 2 or amt >= 300:
        return "中"
    return "低"
for o in ORDERS:
    o["pri"] = priority_of(o["dd"], float(o["amt"]))

# ---------- 汇总与断言 ----------
DELAYED = [o for o in ORDERS if o["delayed"]]
CNT_BUCKET = Counter()
for o in DELAYED:
    for name, lo, hi in BUCKETS:
        if lo <= o["dd"] <= hi:
            CNT_BUCKET[name] += 1
            break
CNT_FAMILY = Counter(o["family"] for o in DELAYED)
CNT_PRI = Counter(o["pri"] for o in DELAYED)
CNT_CH = Counter((o["ch"], o["delayed"]) for o in ORDERS)
EXC_ORD_CNT = sum(1 for o in ORDERS if o["exc_flag"] == 1)
assert len(ORDERS) == N_ORDERS == 420
assert 60 <= len(DELAYED) <= 90, len(DELAYED)
assert sum(CNT_BUCKET.values()) == len(DELAYED)
assert all(CNT_BUCKET[b[0]] >= 2 for b in BUCKETS), dict(CNT_BUCKET)
assert sum(CNT_FAMILY.values()) == len(DELAYED)
assert all(CNT_FAMILY[f] >= 6 for f in FAMILIES), dict(CNT_FAMILY)
assert sum(CNT_PRI.values()) == len(DELAYED)
assert all(CNT_PRI[p] >= 5 for p in PRIORITIES), dict(CNT_PRI)
assert len(EVENTS) >= 25 and EXC_ORD_CNT == 24
assert all(o["ad"] <= REPORT_DATE for o in ORDERS)
assert all(o["pdate"] <= REPORT_DATE for o in ORDERS)
# 金额勾稽：分档/家族/优先级/渠道四个维度的延误金额合计必须相等
TOT_DELAY_AMT = sum((o["amt"] for o in DELAYED), D("0.00"))
BUCKET_AMT = {b[0]: sum((o["amt"] for o in DELAYED
                        if next(x for x in BUCKETS if x[1] <= o["dd"] <= x[2])[0] == b[0]),
                    D("0.00")) for b in BUCKETS}
FAMILY_AMT = {f: sum((o["amt"] for o in DELAYED if o["family"] == f), D("0.00")) for f in FAMILIES}
PRI_AMT = {p: sum((o["amt"] for o in DELAYED if o["pri"] == p), D("0.00")) for p in PRIORITIES}
for grp in (BUCKET_AMT, FAMILY_AMT, PRI_AMT):
    assert sum(grp.values(), D("0.00")) == TOT_DELAY_AMT, grp
CH_DELAY_AMT = {}
for c in _chs:
    CH_DELAY_AMT[c] = sum((o["amt"] for o in DELAYED if o["ch"] == c), D("0.00"))
assert sum(CH_DELAY_AMT.values(), D("0.00")) == TOT_DELAY_AMT
TOT_AMT = sum((o["amt"] for o in ORDERS), D("0.00"))
print("orders=420 delayed=", len(DELAYED), f"rate={len(DELAYED)/N_ORDERS:.6f}")
print("buckets:", dict(CNT_BUCKET), "families:", dict(CNT_FAMILY), "prio:", dict(CNT_PRI))
print("events=", len(EVENTS), "exc_orders=", EXC_ORD_CNT,
      "delay_amt=", TOT_DELAY_AMT, "total_amt=", TOT_AMT)

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, INTG = '0.00', '0.000000%', '#,##0', '0.000000'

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
        got=eval_excel_formula(formula,wb,cache,current_sheet=sheet); expected=EXPECT[(sheet,coord)]
        if isinstance(got,str) or isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-7: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error

# ---------- attachments ----------
# 附件01：延误识别任务书与口径规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"监控任务书",f"{ENTITY} · 全渠道订单履约延误识别任务书",["项目","内容"],[
 ["监控主体",f"{COMPANY}（品牌：{ENTITY}）全渠道履约团队"],
 ["监控对象","90天全渠道订单履约台账全量订单池（天猫/京东/抖音/拼多多/小红书/私域/企业团购7渠道）"],
 ["监控期间","2026-08-01至2026-10-29共90天，首尾日均计入"],
 ["判定基准日",REPORT_DATE.isoformat()+"（全部订单承诺送达日已过、实际送达已闭合）"],
 ["延误判定","实际送达日晚于承诺送达日即为延误；延误天数=实际送达日-承诺送达日"],
 ["输出","订单履约延误识别与归因报告.xlsx"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[30,110])
sheet_table(wb,"口径规则",f"{ENTITY} · 延误识别口径规则",["口径项","规则","说明"],[
 ["承诺时效计算","承诺时效天数=渠道仓内时效+区域干线时效+区域末端时效","三要素分别查附件02渠道表/区域表，时效键=渠道+收货区域"],
 ["承诺送达日","承诺送达日=下单日+承诺时效天数","自然日口径，含周末与节假日"],
 ["延误判定","实际送达日>承诺送达日→延误；≤承诺送达日→准时","提前送达不计负延误，延误天数下限为0"],
 ["延误天数","延误天数=实际送达日-承诺送达日（取整天）","基准日2026-11-20可见的最大延误天数受承诺送达日余量截断"],
 ["延误天数分档","1-3天/4-7天/8-14天/15天及以上四档","分档互斥，覆盖全部延误单"],
 ["原因家族","仓内延误/干线延误/末端延误/异常件延误四族互斥","原因明细→家族映射见附件05归因矩阵，准时单为—"],
 ["分级优先级","紧急/高/中/低四级，按延误天数与实付金额级联判定","判定矩阵见附件05，仅对延误单适用"],
 ["异常覆盖","异常事件台账订单须全部落在本期订单池并完成延误判定与归因","覆盖率=台账内异常订单/异常事件涉及订单，要求100%"],
 ["金额精度","Decimal+ROUND_HALF_UP保留2位","百分比保留6位小数"],
 ["勾稽要求","分档/家族/优先级/渠道四维延误金额合计=延误金额总计","所有勾稽差必须为0"]],
 [16,52,72])
sheet_table(wb,"分档与优先级标准",f"{ENTITY} · 延误分档与优先级判定标准",["项目","标准","判定规则"],[
 ["分档-1-3天","延误天数1~3天","轻微延误"],
 ["分档-4-7天","延误天数4~7天","一般延误"],
 ["分档-8-14天","延误天数8~14天","较严重延误"],
 ["分档-15天及以上","延误天数≥15天","严重延误"],
 ["优先级-紧急","延误天数≥8天；或实付金额≥800元且延误天数≥4天","最高处置优先级"],
 ["优先级-高","延误天数4~7天；或实付金额≥500元且延误天数≥2天","高处置优先级"],
 ["优先级-中","延误天数≥2天；或实付金额≥300元","中处置优先级"],
 ["优先级-低","延误天数=1天且实付金额<300元","低处置优先级"],
 ["判定顺序","紧急→高→中→低级联，先命中先判定","四级互斥，覆盖全部延误单"],
 ["准时单","延误天数=0","不参与分档与优先级，标记—"]],
 [20,52,60])
wb.save(os.path.join(ATT,"附件01_延误识别任务书与口径规则.xlsx"))

# 附件02：渠道仓配与承诺时效台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"渠道履约时效",f"{ENTITY} · 渠道仓内履约时效表",
 ["渠道","渠道全称","仓内时效天数","履约说明"],
 [[c[0],c[1],c[2],"下单审核+拣货打包+发货交接"] for c in CHANNELS],
 [12,24,14,40],{3:INT},
 ["仓内时效=下单审核、拣货、打包、发货交接的承诺天数；企业团购含分拣复核环节故时效最长。"])
sheet_table(wb,"区域时效与发货仓",f"{ENTITY} · 收货区域干线末端时效与发货仓",
 ["收货区域","发货仓","干线时效天数","末端时效天数","区域说明"],
 [[r[0],r[1],r[2],r[3],{"上海":"长三角核心区","江苏":"长三角核心区","浙江":"长三角核心区",
   "广东":"华南核心区","福建":"华南次核心区","北京":"华北核心区","山东":"华北次核心区",
   "湖北":"华中区","四川":"西南偏远区","重庆":"西南偏远区"}[r[0]]] for r in REGIONS],
 [12,18,14,14,24],{3:INT,4:INT},
 ["干线时效=发货仓到区域分拨中心的干线运输承诺天数；末端时效=分拨中心到消费者签收的派送承诺天数。"])
mx=[]
for c in CHANNELS:
    for r in REGIONS:
        mx.append([f"{c[0]}|{r[0]}",c[0],r[0],SLA[(c[0],r[0])]])
sheet_table(wb,"承诺时效矩阵",f"{ENTITY} · 承诺时效矩阵（渠道×区域=7×10=70行）",
 ["时效键","渠道","收货区域","承诺时效天数"],mx,[18,12,12,14],{4:INT},
 ["承诺时效天数=渠道仓内时效+区域干线时效+区域末端时效；本矩阵为复核基准，三要素明细见上两表。"])
sheet_table(wb,"口径说明",f"{ENTITY} · 承诺时效口径",["字段","说明"],[
 ["承诺时效天数","渠道仓内时效+区域干线时效+区域末端时效之和，自然日"],
 ["承诺送达日","下单日+承诺时效天数；下单日计入时效第1天起算"],
 ["发货仓","按收货区域就近匹配：华东仓（嘉兴）覆盖沪苏浙鄂川渝，华南仓（东莞）覆盖粤闽，华北仓（廊坊）覆盖京鲁"],
 ["时效键","渠道|收货区域 组合键，与订单台账渠道、收货区域字段一一对应"],
 ["矩阵闭合","70行=7渠道×10区域，每格承诺时效=三要素之和，复核差异=0"]],
 [18,110])
wb.save(os.path.join(ATT,"附件02_渠道仓配与承诺时效台账.xlsx"))

# 附件03：订单履约明细台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
ord_rows=[[o["id"],o["od"],o["ch"],o["rg"],o["wh"],f2(o["amt"]),o["ad"],
           o["reason"],o["exc_flag"],o["exc_type"],"已签收"]
          for o in ORDERS]
sheet_table(wb,"订单明细",f"{ENTITY} · 90天全渠道订单履约明细台账（{N_ORDERS}单全量）",
 ["订单ID","下单日期","渠道","收货区域","发货仓","实付金额","实际送达日","原因明细","异常标记","异常类型","订单状态"],
 ord_rows,[14,12,10,10,16,12,12,16,10,12,10],
 {2:"yyyy-mm-dd",6:NUM2,7:"yyyy-mm-dd",9:INT},
 ["原因明细为延误单记录的直接原因文本（准时单为—）；异常标记=1表示该单发生过异常事件（类型见附件04）；"
  "本表不含承诺时效与延误判定结果，须按附件01/02口径自行计算。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 订单台账字段口径",["字段","口径","说明"],[
 ["订单ID","SO-2026-XXXX流水号","按下单日期排序编排"],
 ["下单日期","2026-08-01至2026-10-29","90天窗口，首尾日计入"],
 ["渠道","天猫/京东/抖音/拼多多/小红书/私域/企业团购","与附件02渠道表一致"],
 ["收货区域","10个省级区域","与附件02区域表一致"],
 ["发货仓","华东仓（嘉兴）/华南仓（东莞）/华北仓（廊坊）","按区域就近匹配"],
 ["实付金额","订单实付金额（元）","延误优先级判定的金额依据"],
 ["实际送达日","签收日期","判定基准日2026-11-20前全部闭合"],
 ["原因明细","延误单的直接原因文本","准时单为—；家族归属按附件05映射"],
 ["异常标记/异常类型","1=该单发生过异常事件","明细见附件04异常事件台账"],
 ["订单状态","已签收","本期台账全部闭合，无在途单"]],
 [16,30,66])
wb.save(os.path.join(ATT,"附件03_订单履约明细台账.xlsx"))

# 附件04：异常事件台账
EXC_NOTE = {"地址异常":"收货地址不详或错误，需核实后改派或联系客户确认",
            "拒收退回":"首次派送被拒收，退回仓库后安排二次派送",
            "包裹破损":"运输途中破损，需换件补发",
            "丢件核查":"疑似丢件，核查期间暂停赔付判定",
            "客服改址":"客户经客服申请改址，原包裹退回后重新派送",
            "签收争议":"签收信息存在争议，核查签收凭证与派送记录"}
wb=openpyxl.Workbook(); wb.remove(wb.active)
ev_rows=[[e["id"],e["oid"],e["etype"],e["ed"],e["estate"],EXC_NOTE[e["etype"]]] for e in EVENTS]
sheet_table(wb,"异常事件明细",f"{ENTITY} · 异常事件台账（{len(EVENTS)}条）",
 ["事件ID","订单ID","异常类型","发生日期","处置状态","影响说明"],ev_rows,
 [14,14,12,12,10,60],{4:"yyyy-mm-dd"},
 ["一单可发生多起异常事件；异常订单必须全部落在附件03订单池内，覆盖核查口径见下表。"])
sheet_table(wb,"异常类型口径",f"{ENTITY} · 异常类型口径",["异常类型","口径","是否必然致延误"],[
 ["地址异常","收货地址不详/错误/缺号，需核实或改派","可能致延误"],
 ["拒收退回","末端派送被收件人拒收，退回后二次派送","可能致延误"],
 ["包裹破损","干线或末端运输破损，换件补发","可能致延误"],
 ["丢件核查","疑似丢件进入核查流程，核查完成前补发或赔付","可能致延误"],
 ["客服改址","客户经客服申请变更收货地址，重新派送","可能致延误"],
 ["签收争议","签收信息（签收人/时间/地点）争议，核查凭证","不必然致延误，多为签收后核查"]],
 [12,60,16])
sheet_table(wb,"覆盖核查口径",f"{ENTITY} · 异常单覆盖核查口径",["核查项","口径","闭合要求"],[
 ["事件-订单映射","每条异常事件的订单ID必须存在于附件03订单池","缺失订单=覆盖缺口，须补录或剔除说明"],
 ["台账标记一致","附件03异常标记=1的订单集合=本表事件涉及订单集合","双向一致，标记多余或缺失均判失败"],
 ["判定覆盖","异常订单全部完成延误判定（准时/延误）","异常订单覆盖率=100%"],
 ["归因覆盖","延误异常单的原因明细不得为空且能映射到原因家族","延误异常单归因覆盖率=100%"],
 ["事件计数","事件数、涉及订单数、台账异常订单数三者可复算勾稽","计数闭合差=0"]],
 [16,64,40])
wb.save(os.path.join(ATT,"附件04_异常事件台账.xlsx"))

# 附件05：分级优先级与核查规则矩阵
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"优先级判定矩阵",f"{ENTITY} · 分级优先级判定矩阵（级联，先命中先判定）",
 ["优先级","判定规则","处置建议"],[
 ["紧急","延误天数≥8天；或实付金额≥800元且延误天数≥4天","2小时内客服介入，履约专员升级跟进，优先改派/赔付"],
 ["高","延误天数4~7天；或实付金额≥500元且延误天数≥2天","当日跟进，48小时内给出处置方案"],
 ["中","延误天数≥2天；或实付金额≥300元","3个工作日内跟进反馈"],
 ["低","延误天数=1天且实付金额<300元","常规跟进，纳入周度延误复盘"]],
 [10,60,52])
sheet_table(wb,"延误天数分档标准",f"{ENTITY} · 延误天数分档标准",["分档","天数区间","含义"],[
 ["1-3天","1~3天","轻微延误"],
 ["4-7天","4~7天","一般延误"],
 ["8-14天","8~14天","较严重延误"],
 ["15天及以上","≥15天","严重延误"]],
 [16,16,40])
map_rows=[[r,"—"] for r in ["—"]] + [[r, REASON2FAMILY[r]] for r in REASON2FAMILY if r != "—"]
sheet_table(wb,"原因家族映射矩阵",f"{ENTITY} · 原因明细→原因家族映射（{len(map_rows)}行）",
 ["原因明细","原因家族"],map_rows,[24,14],None,
 ["四族互斥：仓内延误/干线延误/末端延误/异常件延误；准时单原因明细为—，家族为—。"])
sheet_table(wb,"覆盖核查规则",f"{ENTITY} · 异常单覆盖核查规则",["核查项","判定口径","闭合要求"],[
 ["异常事件完整性","附件04每条事件订单ID∈附件03订单池","事件涉及订单⊆订单池"],
 ["台账标记一致","订单池异常标记=1集合=事件涉及订单集合","双向一致"],
 ["判定覆盖","异常订单全部完成延误判定","覆盖率=100%"],
 ["归因覆盖","延误异常单原因家族非空","归因覆盖率=100%"]],
 [16,52,40])
sheet_table(wb,"统计口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["订单总数","附件03订单明细全量订单","渠道订单数合计=订单总数"],
 ["延误判定","延误单+准时单=订单总数","两分类互斥且完备"],
 ["天数分档","四档合计=延误单数","分档互斥覆盖全部延误单"],
 ["原因家族","四族合计=延误单数","家族互斥，准时单不计入"],
 ["优先级","四级合计=延误单数","级联互斥，准时单不计入"],
 ["渠道复算","7渠道×指标","各渠道订单/延误/金额合计与总计一致"],
 ["金额勾稽","四维延误金额合计=延误金额总计","差异=0.00"],
 ["异常覆盖","事件数/订单数/标记数三方勾稽","计数闭合差=0"]],
 [16,52,44])
wb.save(os.path.join(ATT,"附件05_分级优先级与核查规则矩阵.xlsx"))

# ---------- deliverable ----------
DET = "'订单判定明细'"
A_C=f"{DET}!$C$4:$C$423"; A_F=f"{DET}!$F$4:$F$423"; A_J=f"{DET}!$J$4:$J$423"
A_K=f"{DET}!$K$4:$K$423"; A_L=f"{DET}!$L$4:$L$423"; A_N=f"{DET}!$N$4:$N$423"
A_O=f"{DET}!$O$4:$O$423"; A_P=f"{DET}!$P$4:$P$423"; A_Q=f"{DET}!$Q$4:$Q$423"
N_ORD = len(ORDERS); LAST_ROW = 3 + N_ORD          # 423
assert LAST_ROW == 423
EV0, EV_LAST = 15, 14 + len(EVENTS)                # 异常覆盖核查事件明细行区间

def bucket_of(dd):
    if dd == 0: return "—"
    for name, lo, hi in BUCKETS:
        if lo <= dd <= hi: return name
    raise ValueError(dd)

# 监控结论总览
wb=openpyxl.Workbook(); ws=wb.active; ws.title="监控结论总览"
ws.cell(1,1,f"{ENTITY} · 全渠道订单履约延误识别与归因报告").font=TF; ws.merge_cells("A1:C1")
params=[
 (3,"报告基准日",REPORT_DATE,"yyyy-mm-dd"),(4,"订单窗口天数",WIN_DAYS,INT),(5,"订单总数",N_ORDERS,INT),
 (6,"销售渠道数",len(CHANNELS),INT),(7,"收货区域数",len(REGIONS),INT),
 (8,"承诺时效构成","仓内时效+干线时效+末端时效"),(9,"延误判定口径","实际送达日>承诺送达日"),
 (10,"分档界-1-3天上限",3,INT),(11,"分档界-4-7天上限",7,INT),(12,"分档界-8-14天上限",14,INT),
 (13,"优先级-紧急天数界",8,INT),(14,"优先级-高天数界",4,INT),(15,"优先级-金额界800",800,NUM2),
 (16,"优先级-金额界500",500,NUM2),(17,"优先级-金额界300",300,NUM2),(18,"异常覆盖率要求",1.0,PCT6),
]
for t in params:
    row,label,val=t[0],t[1],t[2]; fmt=t[3] if len(t)>3 else None
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,21,j,h,bold=True,fill=HDR)
KPI0=22
kpi=[]
def kpi_add(name,fml,exp,fmt,note):
    kpi.append((name,(fml,exp),fmt,note))
kpi_add("订单总数",f"=COUNTA({DET}!$A$4:$A${LAST_ROW})",N_ORDERS,INT,"全量订单池")
kpi_add("准时订单数",f'=COUNTIF({A_K},"准时")',N_ORDERS-len(DELAYED),INT,"实际送达日≤承诺送达日")
kpi_add("延误订单数",f'=COUNTIF({A_K},"延误")',len(DELAYED),INT,"实际送达日>承诺送达日")
kpi_add("延误率",f"=B{KPI0+2}/MAX(B{KPI0},1)",len(DELAYED)/N_ORDERS,PCT6,"延误单/订单总数")
kpi_add("延误金额合计",f'=SUMIFS({A_F},{A_K},"延误")',float(TOT_DELAY_AMT),NUM2,"延误单实付金额合计")
kpi_add("全池金额合计",f"=SUM({A_F})",float(TOT_AMT),NUM2,"全部订单实付金额")
kpi_add("延误金额占比",f"=B{KPI0+4}/MAX(B{KPI0+5},1)",float(TOT_DELAY_AMT/TOT_AMT),PCT6,"延误金额/全池金额")
TD_DAYS = sum((o["dd"] for o in DELAYED), 0)
kpi_add("平均延误天数",f"=SUMIFS({A_J},{A_K},\"延误\")/MAX(B{KPI0+2},1)",TD_DAYS/len(DELAYED),NUM2,"延误天数均值")
kpi_add("最大延误天数",f"=MAX({A_J})",max(o["dd"] for o in DELAYED),INT,"含准时单0值")
for i,(name,_,_) in enumerate(BUCKETS):
    kpi_add(f"分档-{name}",f'=COUNTIF({A_L},"{name}")',CNT_BUCKET[name],INT,"延误天数分档")
for f in FAMILIES:
    kpi_add(f"家族-{f}",f'=COUNTIF({A_N},"{f}")',CNT_FAMILY[f],INT,"原因家族归因")
for p in PRIORITIES:
    kpi_add(f"优先级-{p}",f'=COUNTIF({A_O},"{p}")',CNT_PRI[p],INT,"分级优先级")
kpi_add("异常事件总数",f"=COUNTA('异常覆盖核查'!$A${EV0}:$A${EV_LAST})",len(EVENTS),INT,"附件04事件数")
kpi_add("涉及异常订单数",f"=SUM('异常覆盖核查'!$F${EV0}:$F${EV_LAST})",EXC_ORD_CNT,INT,"首见标记合计")
kpi_add("台账异常订单数",f"=COUNTIFS({A_P},1)",EXC_ORD_CNT,INT,"订单池异常标记=1")
kpi_add("订单池覆盖率",f"=B{KPI0+23}/MAX(B{KPI0+22},1)",1.0,PCT6,"台账异常订单/涉及订单")
kpi_add("覆盖结论","='异常覆盖核查'!B12","覆盖完整",None,"核查判定文本")
for i,(name,(fml,exp),fmt,note) in enumerate(kpi):
    put(ws,KPI0+i,1,name,bold=True)
    put(ws,KPI0+i,2,(fml,exp),fmt=fmt)
    put(ws,KPI0+i,3,note)
autowidth(ws,[26,20,56]); wrap_all(ws,1)

# 订单判定明细（全量420单：属性字面量+承诺/延误/归因/优先级公式）
ws=wb.create_sheet("订单判定明细")
dh=["订单ID","下单日期","渠道","收货区域","发货仓","实付金额","承诺时效天数","承诺送达日","实际送达日",
    "延误天数","延误判定","延误分档","原因明细","原因家族","优先级","异常标记","异常类型"]
ws.cell(1,1,f"{ENTITY} · 全量订单延误判定明细（{N_ORDERS}单，承诺时效=仓内+干线+末端）").font=TF
ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(dh))
for j,h in enumerate(dh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
CH_TBL="'监控说明'!$A$7:$C$13"; RG_TBL="'监控说明'!$A$17:$D$26"; MAP_TBL="'监控说明'!$A$103:$B$120"
for o in ORDERS:
    r=o["row"]
    vals=[o["id"],o["od"],o["ch"],o["rg"],o["wh"],f2(o["amt"]),
      (f'=VLOOKUP(C{r},{CH_TBL},3,FALSE)+VLOOKUP(D{r},{RG_TBL},3,FALSE)+VLOOKUP(D{r},{RG_TBL},4,FALSE)',o["pd"]),
      (f"=B{r}+G{r}",float(to_excel(o["pdate"]))),
      o["ad"],
      (f"=MAX(0,I{r}-H{r})",float(o["dd"])),
      (f'=IF(J{r}>0,"延误","准时")',"延误" if o["delayed"] else "准时"),
      (f'=IF(J{r}=0,"—",IF(J{r}<=3,"1-3天",IF(J{r}<=7,"4-7天",IF(J{r}<=14,"8-14天","15天及以上"))))',bucket_of(o["dd"])),
      o["reason"],
      (f'=VLOOKUP(M{r},{MAP_TBL},2,FALSE)',o["family"]),
      (f'=IF(J{r}=0,"—",IF(OR(J{r}>=8,AND(F{r}>=800,J{r}>=4)),"紧急",IF(OR(J{r}>=4,AND(F{r}>=500,J{r}>=2)),"高",IF(OR(J{r}>=2,F{r}>=300),"中","低"))))',o["pri"]),
      o["exc_flag"],o["exc_type"]]
    fmts={2:"yyyy-mm-dd",6:NUM2,7:INT,8:"yyyy-mm-dd",9:"yyyy-mm-dd",10:INT,16:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,LAST_ROW+1,1,"口径：承诺时效=渠道仓内时效+区域干线时效+区域末端时效（监控说明快照）；"
    "承诺送达日=下单日+承诺时效天数；延误天数=max(0,实际送达日-承诺送达日)；"
    "分档仅对延误单适用，准时单分档/家族/优先级均为—。",bold=False)
ws.merge_cells(start_row=LAST_ROW+1,start_column=1,end_row=LAST_ROW+1,end_column=10)
autowidth(ws,[14,12,10,10,16,12,12,12,12,10,10,12,16,12,10,10,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# 渠道延误复算
ws=wb.create_sheet("渠道延误复算")
ch_h=["渠道","订单数","准时数","延误数","延误率","延误金额合计","平均延误天数","1-3天数","4-7天数","8-14天数","15天及以上数"]
ws.cell(1,1,f"{ENTITY} · 渠道维度延误复算（7渠道）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ch_h))
for j,h in enumerate(ch_h,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
CH_CN=[c[0] for c in CHANNELS]
for i,cname in enumerate(CH_CN):
    row=4+i; ch_orders=[o for o in ORDERS if o["ch"]==cname]
    ch_delayed=[o for o in ch_orders if o["delayed"]]
    ch_ontime=len(ch_orders)-len(ch_delayed)
    ch_amt=sum((o["amt"] for o in ch_delayed),D("0.00"))
    ch_days=sum((o["dd"] for o in ch_delayed),0)
    vals=[cname,
      (f"=COUNTIFS({A_C},$A{row})",len(ch_orders)),
      (f'=COUNTIFS({A_C},$A{row},{A_K},"准时")',ch_ontime),
      (f'=COUNTIFS({A_C},$A{row},{A_K},"延误")',len(ch_delayed)),
      (f"=D{row}/MAX(B{row},1)",len(ch_delayed)/len(ch_orders) if ch_orders else 0),
      (f'=SUMIFS({A_F},{A_C},$A{row},{A_K},"延误")',f2(ch_amt)),
      (f'=SUMIFS({A_J},{A_C},$A{row},{A_K},"延误")/MAX(D{row},1)',ch_days/len(ch_delayed) if ch_delayed else 0),
    ]
    for bi,(bname,_,_) in enumerate(BUCKETS):
        vals.append((f'=COUNTIFS({A_C},$A{row},{A_L},"{bname}")',CNT_BUCKET and sum(1 for o in ch_delayed if bucket_of(o["dd"])==bname)))
    fmts={2:INT,3:INT,4:INT,5:PCT6,6:NUM2,7:NUM2,8:INT,9:INT,10:INT,11:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
# 合计行
row=11
ch_tot_orders=len(ORDERS); ch_tot_delayed=len(DELAYED); ch_tot_days=TD_DAYS
vals=["合计",
  ("=SUM(B4:B10)",ch_tot_orders),("=SUM(C4:C10)",ch_tot_orders-len(DELAYED)),
  ("=SUM(D4:D10)",len(DELAYED)),
  ("=D11/MAX(B11,1)",len(DELAYED)/ch_tot_orders),
  ("=SUM(F4:F10)",f2(TOT_DELAY_AMT)),
  (f"=SUMIFS({A_J},{A_K},\"延误\")/MAX(D11,1)",TD_DAYS/len(DELAYED)),
  ("=SUM(H4:H10)",CNT_BUCKET["1-3天"]),("=SUM(I4:I10)",CNT_BUCKET["4-7天"]),
  ("=SUM(J4:J10)",CNT_BUCKET["8-14天"]),("=SUM(K4:K10)",CNT_BUCKET["15天及以上"])]
for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j),bold=True)
# 延误天数分布块
put(ws,13,1,"延误天数分布汇总",bold=True); ws.merge_cells("A13:E13")
for j,h in enumerate(["延误天数分档","延误单数","延误金额合计","占延误单比","占延误金额比"],1): put(ws,14,j,h,bold=True,fill=HDR)
for i,(bname,_,_) in enumerate(BUCKETS):
    row=15+i
    b_amt=BUCKET_AMT[bname]
    vals=[bname,
      (f'=COUNTIF({A_L},"{bname}")',CNT_BUCKET[bname]),
      (f'=SUMIFS({A_F},{A_L},"{bname}")',f2(b_amt)),
      (f"=B{row}/MAX($B$19,1)",CNT_BUCKET[bname]/len(DELAYED)),
      (f"=C{row}/MAX($C$19,1)",float(b_amt/TOT_DELAY_AMT))]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j==2 else NUM2 if j==3 else PCT6 if j in (4,5) else None)
put(ws,19,1,"合计",bold=True)
put(ws,19,2,("=SUM(B15:B18)",len(DELAYED)),fmt=INT,bold=True)
put(ws,19,3,("=SUM(C15:C18)",f2(TOT_DELAY_AMT)),fmt=NUM2,bold=True)
put(ws,19,4,("=B19/MAX(B19,1)",1.0),fmt=PCT6,bold=True)
put(ws,19,5,("=C19/MAX(C19,1)",1.0),fmt=PCT6,bold=True)
# 校验区
put(ws,21,1,"台账闭合校验",bold=True); ws.merge_cells("A21:K21")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,22,j,h,bold=True,fill=HDR)
vchecks=[
 ("渠道行数","=COUNTA(A4:A10)",7,"=7",7,INT,"7渠道全覆盖"),
 ("渠道订单合计","=B11",N_ORDERS,f"=COUNTA({DET}!$A$4:$A${LAST_ROW})",N_ORDERS,INT,"渠道合计=订单总数"),
 ("渠道延误合计","=D11",len(DELAYED),f'=COUNTIF({A_K},"延误")',len(DELAYED),INT,"渠道延误合计=延误单数"),
 ("分档合计","=SUM(H11:K11)",sum(CNT_BUCKET.values()),f'=COUNTIF({A_K},"延误")',len(DELAYED),INT,"四档合计=延误单数"),
 ("分布块单数合计","=B19",len(DELAYED),"=D11",len(DELAYED),INT,"分布块=渠道延误合计"),
 ("延误金额勾稽","=F11",f2(TOT_DELAY_AMT),f'=SUMIFS({A_F},{A_K},"延误")',f2(TOT_DELAY_AMT),NUM2,"渠道金额=判定明细金额"),
 ("分布块金额合计","=C19",f2(TOT_DELAY_AMT),"=F11",f2(TOT_DELAY_AMT),NUM2,"分布块金额=渠道金额"),
]
for row,(name,lf,lv,rf,rv,fmt,note) in enumerate(vchecks,23):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=fmt); put(ws,row,3,(rf,rv),fmt=fmt)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,10,10,10,10,16,14,10,10,10,14,60]); wrap_all(ws,1); ws.freeze_panes="A4"

# 原因家族归因
ws=wb.create_sheet("原因家族归因")
fa_h=["原因家族","延误单数","延误金额合计","平均延误天数","占延误单比"]
ws.cell(1,1,f"{ENTITY} · 延误原因家族归因（仓内/干线/末端/异常件四族）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(fa_h))
for j,h in enumerate(fa_h,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,fam in enumerate(FAMILIES):
    row=4+i; fam_orders=[o for o in DELAYED if o["family"]==fam]
    fam_amt=sum((o["amt"] for o in fam_orders),D("0.00")); fam_days=sum((o["dd"] for o in fam_orders),0)
    vals=[fam,
      (f'=COUNTIF({A_N},"{fam}")',CNT_FAMILY[fam]),
      (f'=SUMIFS({A_F},{A_N},"{fam}")',f2(fam_amt)),
      (f'=SUMIFS({A_J},{A_N},"{fam}")/MAX(B{row},1)',fam_days/len(fam_orders) if fam_orders else 0),
      (f"=B{row}/MAX($B$8,1)",CNT_FAMILY[fam]/len(DELAYED))]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j==2 else NUM2 if j in (3,4) else PCT6 if j==5 else None)
# 合计行8
fam_tot_amt=sum(FAMILY_AMT.values(),D("0.00"))
vals=["合计",
  ("=SUM(B4:B7)",len(DELAYED)),("=SUM(C4:C7)",f2(fam_tot_amt)),
  (f"=SUMIFS({A_J},{A_K},\"延误\")/MAX(B8,1)",TD_DAYS/len(DELAYED)),
  ("=B8/MAX(B8,1)",1.0)]
for j,v in enumerate(vals,1): put(ws,8,j,v,fmt=INT if j==2 else NUM2 if j in (3,4) else PCT6 if j==5 else None,bold=True)
# 家族×渠道矩阵
put(ws,10,1,"原因家族×渠道延误单数矩阵",bold=True); ws.merge_cells("A10:I10")
mat_h=["原因家族"]+CH_CN+["合计"]
for j,h in enumerate(mat_h,1): put(ws,11,j,h,bold=True,fill=HDR)
for i,fam in enumerate(FAMILIES):
    row=12+i
    vals=[fam]
    for k,cname in enumerate(CH_CN):
        cnt=sum(1 for o in DELAYED if o["family"]==fam and o["ch"]==cname)
        vals.append((f"=COUNTIFS({A_N},$A{row},{A_C},{get_column_letter(2+k)}$11)",cnt))
    vals.append((f"=SUM(B{row}:H{row})",CNT_FAMILY[fam]))
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j>1 else None)
vals=["合计"]
for k in range(8):
    col=get_column_letter(2+k)
    tot=sum(CNT_FAMILY[f] for f in FAMILIES) if k==7 else sum(1 for o in DELAYED if o["ch"]==CH_CN[k] and True)
    # k<7: per-channel delayed count; k==7: grand total delayed
    if k<7:
        exp=sum(1 for o in DELAYED if o["ch"]==CH_CN[k])
    else:
        exp=len(DELAYED)
    vals.append((f"=SUM({col}12:{col}15)",exp))
for j,v in enumerate(vals,1): put(ws,16,j,v,fmt=INT if j>1 else None,bold=True)
# 校验
put(ws,18,1,"归因勾稽",bold=True); ws.merge_cells("A18:E18")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果"],1): put(ws,19,j,h,bold=True,fill=HDR)
fchecks=[
 ("家族合计","=B8",len(DELAYED),f'=COUNTIF({A_K},"延误")',len(DELAYED),INT),
 ("矩阵行合计","=I12",CNT_FAMILY["仓内延误"],"=B4",CNT_FAMILY["仓内延误"],INT),
 ("矩阵列合计","=B16",sum(1 for o in DELAYED if o["ch"]=="天猫"),"=COUNTIFS("+A_C+',"天猫",'+A_K+',"延误")',sum(1 for o in DELAYED if o["ch"]=="天猫"),INT),
 ("家族金额合计","=C8",f2(fam_tot_amt),f'=SUMIFS({A_F},{A_K},"延误")',f2(fam_tot_amt),NUM2),
]
for row,(name,lf,lv,rf,rv,fmt) in enumerate(fchecks,20):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=fmt); put(ws,row,3,(rf,rv),fmt=fmt)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过"))
autowidth(ws,[14,10,16,14,12,14,14,14,14,12,60]); wrap_all(ws,1); ws.freeze_panes="A4"

# 分级优先级判定
ws=wb.create_sheet("分级优先级判定")
pr_h=["优先级","延误单数","延误金额合计","占延误单比","平均延误天数","处置时限"]
ws.cell(1,1,f"{ENTITY} · 延误订单分级优先级判定（紧急/高/中/低四级）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(pr_h))
for j,h in enumerate(pr_h,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
PRI_DEADLINE={"紧急":"2小时内","高":"当日","中":"3个工作日","低":"周度复盘"}
for i,pri in enumerate(PRIORITIES):
    row=4+i; pri_orders=[o for o in DELAYED if o["pri"]==pri]
    pri_amt=sum((o["amt"] for o in pri_orders),D("0.00")); pri_days=sum((o["dd"] for o in pri_orders),0)
    vals=[pri,
      (f'=COUNTIF({A_O},"{pri}")',CNT_PRI[pri]),
      (f'=SUMIFS({A_F},{A_O},"{pri}")',f2(pri_amt)),
      (f"=B{row}/MAX($B$8,1)",CNT_PRI[pri]/len(DELAYED)),
      (f'=SUMIFS({A_J},{A_O},"{pri}")/MAX(B{row},1)',pri_days/len(pri_orders) if pri_orders else 0),
      PRI_DEADLINE[pri]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j==2 else NUM2 if j in (3,5) else PCT6 if j==4 else None)
vals=["合计",
  ("=SUM(B4:B7)",len(DELAYED)),("=SUM(C4:C7)",f2(TOT_DELAY_AMT)),
  ("=B8/MAX(B8,1)",1.0),
  (f"=SUMIFS({A_J},{A_K},\"延误\")/MAX(B8,1)",TD_DAYS/len(DELAYED)),""]
for j,v in enumerate(vals,1): put(ws,8,j,v,fmt=INT if j==2 else NUM2 if j in (3,5) else PCT6 if j==4 else None,bold=True)
# 紧急订单清单
URGENT=[o for o in ORDERS if o["pri"]=="紧急"]
put(ws,10,1,f"紧急优先级订单清单（{len(URGENT)}单，须2小时内介入）",bold=True); ws.merge_cells(start_row=10,start_column=1,end_row=10,end_column=10)
urg_h=["订单ID","渠道","收货区域","下单日期","承诺送达日","实际送达日","延误天数","实付金额","原因家族","优先级"]
for j,h in enumerate(urg_h,1): put(ws,11,j,h,bold=True,fill=HDR)
for i,o in enumerate(URGENT):
    row=12+i; r=o["row"]
    vals=[(f"={DET}!A{r}",o["id"]),(f"={DET}!C{r}",o["ch"]),(f"={DET}!D{r}",o["rg"]),
          (f"={DET}!B{r}",float(to_excel(o["od"]))),(f"={DET}!H{r}",float(to_excel(o["pdate"]))),
          (f"={DET}!I{r}",float(to_excel(o["ad"]))),(f"={DET}!J{r}",float(o["dd"])),
          (f"={DET}!F{r}",f2(o["amt"])),(f"={DET}!N{r}",o["family"]),(f"={DET}!O{r}",o["pri"])]
    fmts={4:"yyyy-mm-dd",5:"yyyy-mm-dd",6:"yyyy-mm-dd",7:INT,8:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
# 校验
put(ws,12+len(URGENT)+1,1,"优先级勾稽",bold=True); ws.merge_cells(start_row=12+len(URGENT)+1,start_column=1,end_row=12+len(URGENT)+1,end_column=6)
pchecks=[
 ("优先级合计","=B8",len(DELAYED),f'=COUNTIF({A_K},"延误")',len(DELAYED),INT),
 ("紧急清单数",f"=COUNTA(A12:A{11+len(URGENT)})",len(URGENT),f'=COUNTIF({A_O},"紧急")',CNT_PRI["紧急"],INT),
 ("紧急金额勾稽",f"=SUM(H12:H{11+len(URGENT)})",f2(sum((o["amt"] for o in URGENT),D('0.00'))),f'=SUMIFS({A_F},{A_O},"紧急")',f2(sum((o["amt"] for o in URGENT),D('0.00'))),NUM2),
]
for row,(name,lf,lv,rf,rv,fmt) in enumerate(pchecks,14+len(URGENT)):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=fmt); put(ws,row,3,(rf,rv),fmt=fmt)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过"))
autowidth(ws,[10,10,16,12,14,14,14,14,14,60]); wrap_all(ws,1); ws.freeze_panes="A4"

# 异常覆盖核查
ws=wb.create_sheet("异常覆盖核查")
ws.cell(1,1,f"{ENTITY} · 异常单覆盖核查（{len(EVENTS)}事件/{EXC_ORD_CNT}订单）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=10)
for j,h in enumerate(["核查项","数值","口径说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=24
exc_delayed=sum(1 for o in ORDERS if o["exc_flag"]==1 and o["delayed"])
exc_ontime=EXC_ORD_CNT-exc_delayed
exc_derived=sum(1 for o in ORDERS if o["exc_flag"]==1 and o["delayed"] and o["family"]!="—")
metrics=[
 ("异常事件总数",len(EVENTS),"附件04异常事件台账全量"),
 ("涉及异常订单数",EXC_ORD_CNT,"事件涉及的去重订单数（首见标记合计）"),
 ("台账内异常订单数",EXC_ORD_CNT,"订单判定明细异常标记=1的订单数"),
 ("订单池覆盖率",1.0,"台账内异常订单/涉及异常订单，要求100%"),
 ("延误异常订单数",exc_delayed,"异常且判定延误的订单数"),
 ("准时异常订单数",exc_ontime,"异常但判定准时的订单数"),
 ("已归因延误异常单数",exc_derived,"延误异常单原因家族非—的订单数"),
]
metric_fml={
 "异常事件总数":(f"=COUNTA($A${EV0}:$A${EV_LAST})",len(EVENTS)),
 "涉及异常订单数":(f"=SUM($F${EV0}:$F${EV_LAST})",EXC_ORD_CNT),
 "台账内异常订单数":(f"=COUNTIFS({A_P},1)",EXC_ORD_CNT),
 "订单池覆盖率":(f"=B6/MAX(B5,1)",1.0),
 "延误异常订单数":(f'=COUNTIFS({A_P},1,{A_K},"延误")',exc_delayed),
 "准时异常订单数":(f'=COUNTIFS({A_P},1,{A_K},"准时")',exc_ontime),
 "已归因延误异常单数":(f"=B8-COUNTIFS({A_P},1,{A_K},\"延误\",{A_N},\"—\")",exc_derived),
}
for i,(name,exp,note) in enumerate(metrics):
    row=4+i; put(ws,row,1,name,bold=True)
    put(ws,row,2,metric_fml[name],fmt=PCT6 if name=="订单池覆盖率" else INT)
    put(ws,row,3,note)
put(ws,12,1,"覆盖结论",bold=True)
put(ws,12,2,(f'=IF(AND(B7=1,B10=B8),"覆盖完整","存在缺口")',"覆盖完整"))
put(ws,12,3,"订单池覆盖率=100%且延误异常单全部归因")
# 事件明细表（行15起）
for j,h in enumerate(["事件ID","订单ID","异常类型","发生日期","处置状态","首见标记","台账判定","延误天数","原因家族","覆盖状态"],1):
    put(ws,14,j,h,bold=True,fill=HDR)
ws.row_dimensions[14].height=28
oid_seen=set()
for i,e in enumerate(EVENTS):
    row=EV0+i; o=e["o"]; first=e["oid"] not in oid_seen; oid_seen.add(e["oid"])
    cov="已归因覆盖" if o["delayed"] else "准时已覆盖"
    vals=[e["id"],e["oid"],e["etype"],e["ed"],e["estate"],
      (f"=IF(COUNTIF($B${EV0}:B{row},B{row})=1,1,0)",1 if first else 0),
      (f"=VLOOKUP(B{row},{DET}!$A$4:$K${LAST_ROW},11,FALSE)","延误" if o["delayed"] else "准时"),
      (f"=VLOOKUP(B{row},{DET}!$A$4:$J${LAST_ROW},10,FALSE)",float(o["dd"])),
      (f"=VLOOKUP(B{row},{DET}!$A$4:$N${LAST_ROW},14,FALSE)",o["family"]),
      (f'=IF(G{row}="延误",IF(I{row}<>"—","已归因覆盖","未归因"),"准时已覆盖")',cov)]
    fmts={4:"yyyy-mm-dd",6:INT,8:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,EV_LAST+2,1,"核查口径",bold=True); ws.merge_cells(start_row=EV_LAST+2,start_column=1,end_row=EV_LAST+2,end_column=10)
notes=["首见标记=1的事件代表该订单首次出现，用于去重计数涉及订单数。",
 "台账判定/延误天数/原因家族经VLOOKUP回查订单判定明细，覆盖状态按判定与归因结果判定。",
 "覆盖完整要求：订单池覆盖率=100%且延误异常单全部完成原因家族归因。"]
for k,n in enumerate(notes,EV_LAST+3):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=10)
autowidth(ws,[16,14,12,12,10,10,10,10,12,14,60]); wrap_all(ws,1); ws.freeze_panes="A4"

# 监控说明（公式底稿快照：SLA三表+时效矩阵+归因映射）
ws=wb.create_sheet("监控说明")
ws.cell(1,1,f"{ENTITY} · 延误识别计算底稿快照").font=TF; ws.merge_cells("A1:D1")
ws.cell(3,1,"本表为复算公式唯一规则源：渠道仓内时效（行7-13）、区域干线末端时效（行17-26）、"
              "承诺时效矩阵（行30-99，70格）、原因明细→家族映射（行103-120，18条）。"
              "快照取自附件02/05，口径见附件01。").font=NF
ws.merge_cells("A3:D3"); ws.row_dimensions[3].height=30
put(ws,5,1,"一、渠道履约时效（仓内时效天数）",bold=True); ws.merge_cells("A5:D5")
for j,h in enumerate(["渠道","渠道全称","仓内时效天数","履约说明"],1): put(ws,6,j,h,bold=True,fill=HDR)
for i,c in enumerate(CHANNELS):
    row=7+i
    for j,v in enumerate([c[0],c[1],c[2],"下单审核+拣货打包+发货交接"],1):
        put(ws,row,j,v,fmt=INT if j==3 else None)
put(ws,15,1,"二、收货区域干线末端时效与发货仓",bold=True); ws.merge_cells("A15:D15")
for j,h in enumerate(["收货区域","发货仓","干线时效天数","末端时效天数"],1): put(ws,16,j,h,bold=True,fill=HDR)
for i,r in enumerate(REGIONS):
    row=17+i
    for j,v in enumerate([r[0],r[1],r[2],r[3]],1):
        put(ws,row,j,v,fmt=INT if j in (3,4) else None)
put(ws,28,1,"三、承诺时效矩阵（渠道×区域，承诺时效=仓内+干线+末端）",bold=True); ws.merge_cells("A28:D28")
for j,h in enumerate(["时效键","渠道","收货区域","承诺时效天数"],1): put(ws,29,j,h,bold=True,fill=HDR)
ri=30
for c in CHANNELS:
    for r in REGIONS:
        put(ws,ri,1,f"{c[0]}|{r[0]}"); put(ws,ri,2,c[0]); put(ws,ri,3,r[0])
        put(ws,ri,4,SLA[(c[0],r[0])],fmt=INT); ri+=1
put(ws,101,1,"四、原因明细→原因家族映射（四族互斥）",bold=True); ws.merge_cells("A101:B101")
for j,h in enumerate(["原因明细","原因家族"],1): put(ws,102,j,h,bold=True,fill=HDR)
map_rows=[["—","—"]]+[[r,REASON2FAMILY[r]] for r in REASON2FAMILY if r!="—"]
for i,mr in enumerate(map_rows):
    put(ws,103+i,1,mr[0]); put(ws,103+i,2,mr[1])
for k,n in enumerate(["口径：承诺时效天数=渠道仓内时效+区域干线时效+区域末端时效，单位自然日。",
 "口径：承诺送达日=下单日+承诺时效天数；延误天数=max(0,实际送达日-承诺送达日)。",
 "口径：延误判定=实际送达日>承诺送达日；分档1-3/4-7/8-14/15+天；家族四族互斥。",
 "口径：优先级紧急(≥8天或≥800元且≥4天)/高(≥4天或≥500元且≥2天)/中(≥2天或≥300元)/低(其余)。",
 "口径：异常覆盖=附件04事件订单全部落入订单池且延误异常单完成归因，覆盖率要求100%。"],122):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=4)
autowidth(ws,[24,30,14,14]); wrap_all(ws,1); ws.freeze_panes="A6"

# 统计与核验
ws=wb.create_sheet("统计与核验")
ws.cell(1,1,f"{ENTITY} · 统计闭合与核验说明").font=TF; ws.merge_cells("A1:D1")
for j,h in enumerate(["核验项","公式结果","期望值","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
SN="'监控说明'"
stats_rows=[
 ("订单总数",("=COUNTA('订单判定明细'!$A$4:$A$423)",N_ORDERS),N_ORDERS,"全量订单池"),
 ("判定闭合",(f'=COUNTIF({A_K},"准时")+COUNTIF({A_K},"延误")',N_ORDERS),N_ORDERS,"准时+延误=订单总数"),
 ("延误分档合计",(f'=COUNTIF({A_L},"1-3天")+COUNTIF({A_L},"4-7天")+COUNTIF({A_L},"8-14天")+COUNTIF({A_L},"15天及以上")',len(DELAYED)),len(DELAYED),"四档合计=延误单数"),
 ("原因家族合计",(f'=COUNTIF({A_N},"仓内延误")+COUNTIF({A_N},"干线延误")+COUNTIF({A_N},"末端延误")+COUNTIF({A_N},"异常件延误")',len(DELAYED)),len(DELAYED),"四族合计=延误单数"),
 ("优先级合计",(f'=COUNTIF({A_O},"紧急")+COUNTIF({A_O},"高")+COUNTIF({A_O},"中")+COUNTIF({A_O},"低")',len(DELAYED)),len(DELAYED),"四级合计=延误单数"),
 ("渠道订单合计",("='渠道延误复算'!B11",N_ORDERS),N_ORDERS,"7渠道合计=订单总数"),
 ("延误金额勾稽",(f'=SUMIFS({A_F},{A_K},"延误")',f2(TOT_DELAY_AMT)),f2(TOT_DELAY_AMT),"判定明细延误金额=总计"),
 ("承诺时效矩阵行数",(f"=COUNTA({SN}!$A$30:$A$99)",70),70,"7渠道×10区域"),
 ("归因映射行数",(f"=COUNTA({SN}!$A$103:$A$120)",18),18,"17原因+准时占位"),
 ("异常事件总数",(f"=COUNTA('异常覆盖核查'!$A${EV0}:$A${EV_LAST})",len(EVENTS)),len(EVENTS),"附件04事件数"),
 ("涉及异常订单数",(f"=SUM('异常覆盖核查'!$F${EV0}:$F${EV_LAST})",EXC_ORD_CNT),EXC_ORD_CNT,"首见标记合计"),
 ("台账异常订单数",(f"=COUNTIFS({A_P},1)",EXC_ORD_CNT),EXC_ORD_CNT,"订单池异常标记=1"),
 ("承诺时效下限",(f"=MIN({DET}!$G$4:$G${LAST_ROW})",3),3,"承诺时效天数最小值"),
 ("承诺时效上限",(f"=MAX({DET}!$G$4:$G${LAST_ROW})",10),10,"承诺时效天数最大值"),
]
for i,(name,(fml,exp),expv,note) in enumerate(stats_rows,4):
    put(ws,i,1,name); put(ws,i,2,(fml,exp)); put(ws,i,3,expv); put(ws,i,4,note)
notes=["勾稽要求：分档/家族/优先级/渠道四维延误金额合计=延误金额总计，差异=0。",
 "覆盖要求：异常事件订单全部落入订单池、延误异常单全部完成归因，覆盖率=100%。",
 "判定基准日2026-11-20，订单窗口2026-08-01至2026-10-29共90天，首尾日计入。",
 "本报告为常规全渠道延误识别；与同波T3大促峰值+跨境线路延误专项题场景不同。"]
for k,n in enumerate(notes,20):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=4)
autowidth(ws,[22,16,14,60]); wrap_all(ws,1); ws.freeze_panes="A4"

err=validate_formula_semantics(wb)
print("formula_semantics_max_error=",err)
out=os.path.join(DEL,"订单履约延误识别与归因报告.xlsx")
save_cached(wb,out)
print("saved",out)

# ---------- stats.json ----------
TD_DAYS_ALL=sum((o["dd"] for o in DELAYED),0)
stats={
 "tid":TID,"entity":ENTITY,"company":COMPANY,"report_date":REPORT_DATE.isoformat(),
 "win_start":WIN_START.isoformat(),"win_end":WIN_END.isoformat(),"win_days":WIN_DAYS,
 "orders":N_ORDERS,"delayed":len(DELAYED),"ontime":N_ORDERS-len(DELAYED),
 "delay_rate":len(DELAYED)/N_ORDERS,
 "buckets":{k:CNT_BUCKET[k] for k,_l,_h in BUCKETS},
 "bucket_amounts":{k:float(BUCKET_AMT[k]) for k,_l,_h in BUCKETS},
 "families":{k:CNT_FAMILY[k] for k in FAMILIES},
 "family_amounts":{k:float(FAMILY_AMT[k]) for k in FAMILIES},
 "priorities":{k:CNT_PRI[k] for k in PRIORITIES},
 "priority_amounts":{k:float(PRI_AMT[k]) for k in PRIORITIES},
 "urgent_amount":float(PRI_AMT["紧急"]),
 "delay_amount":float(TOT_DELAY_AMT),"total_amount":float(TOT_AMT),
 "delay_amount_share":float(TOT_DELAY_AMT/TOT_AMT),
 "avg_delay_days":TD_DAYS_ALL/len(DELAYED),"max_delay_days":max(o["dd"] for o in DELAYED),
 "total_delay_days":TD_DAYS_ALL,
 "channels":[c[0] for c in CHANNELS],"regions":[r[0] for r in REGIONS],
 "sla_min":min(SLA.values()),"sla_max":max(SLA.values()),"sla_rows":len(SLA),
 "mapping_rows":len(REASON2FAMILY),
 "events":len(EVENTS),"exc_orders":EXC_ORD_CNT,
 "exc_delayed":sum(1 for o in ORDERS if o["exc_flag"]==1 and o["delayed"]),
 "exc_ontime":sum(1 for o in ORDERS if o["exc_flag"]==1 and not o["delayed"]),
 "urgent_orders":CNT_PRI["紧急"],
 "per_channel":[{"ch":c["ch"],"orders":sum(1 for o in ORDERS if o["ch"]==c["ch"]),
   "delayed":sum(1 for o in DELAYED if o["ch"]==c["ch"]),
   "delay_amount":float(sum((o["amt"] for o in DELAYED if o["ch"]==c["ch"]),D("0.00")))} for c in
   [{"ch":c[0]} for c in CHANNELS]],
 "attachments":["附件01_延误识别任务书与口径规则.xlsx","附件02_渠道仓配与承诺时效台账.xlsx",
   "附件03_订单履约明细台账.xlsx","附件04_异常事件台账.xlsx","附件05_分级优先级与核查规则矩阵.xlsx"],
 "deliverable":"订单履约延误识别与归因报告.xlsx",
 "formula_semantics_max_error":err,
}
with open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8") as fo:
    json.dump(stats,fo,ensure_ascii=False,indent=1)
print("stats.json written")






