#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037514233597737 长尾滞销SKU季末退出评审（P1 组一变体A）。"""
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

TID = "7709037514233597737"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
REVIEW = date(2026, 12, 31)
WINDOW_DAYS = 90
SUBMIT = date(2027, 2, 15)
APPROVE_CUTOFF = date(2027, 3, 10)
EXEC_DEADLINE = date(2027, 3, 31)
AGED_RATIO_MIN = 0.5
DEP_TRIGGER_DAYS = 180
DEP_BAND_EDGES = [(90, "自然去化"), (180, "促销去化"), (365, "主动处置")]
DEP_BAND_LAST = "无法自然去化"
CLEAR_RATE = 0.4
REFURB_RATE = 0.6
SHARE_DOMINANT = 0.6
APPR_L1, APPR_L2 = 50000, 200000
SLA_DAYS = {"L1": 10, "L2": 20, "L3": 30}
ZERO_DEP = 99999
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def xlround2(x): return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"
def dep_band(d):
    for edge, lab in DEP_BAND_EDGES:
        if d <= edge: return lab
    return DEP_BAND_LAST

# SKU主数据：id,name,cat,listed,last_sale,q90,sellable,in_transit,cost,price,
#            u90,b2(91-180),b3(181-270),b4(271-360),gt360(>360超龄),
#            ret_cap,ref_cap,clr_cap,ret_window,data_gap
SKU_ROWS = [
 ("S-01","纸尿裤-棉朵小森林日用型","纸尿裤","2024-03-15","2026-12-20",450,400,30,32,68,200,120,50,20,10,370,0,400,"有效",""),
 ("S-02","湿巾-纯净棉柔巾","湿巾","2024-06-01","2026-12-18",300,500,40,18,39,260,140,60,25,15,460,0,500,"有效",""),
 ("S-03","奶粉-卓越幼儿配方","奶粉","2023-11-20","2026-12-25",220,360,20,210,398,190,100,45,13,12,335,0,360,"有效",""),
 ("S-04","奶瓶-防胀气宽口径","奶瓶","2024-01-10","2026-12-22",180,280,15,45,89,150,80,30,11,9,260,0,280,"有效",""),
 ("S-05","辅食-有机米粉","辅食","2024-04-05","2026-12-28",160,320,25,38,76,170,90,40,9,11,300,0,320,"有效",""),
 ("S-06","寝具-婴儿纱布巾","寝具","2023-09-15","2026-12-19",170,260,10,25,52,140,70,30,12,8,240,0,260,"有效",""),
 ("S-07","服饰-连体衣","服饰","2024-08-20","2026-12-24",200,240,12,55,119,130,65,25,13,7,220,0,240,"有效",""),
 ("S-08","洗护-婴儿沐浴露","洗护","2024-02-28","2026-10-03",140,200,8,48,98,110,55,20,9,6,185,0,200,"有效",""),
 ("S-09","纸尿裤-夜用加大码","纸尿裤","2023-05-10","2026-11-30",150,600,60,120,240,300,180,60,20,40,560,0,60,"有效",""),
 ("S-10","湿巾-婴儿手口专用","湿巾","2023-07-22","2026-12-10",100,450,35,80,159,200,140,70,30,10,430,0,40,"有效",""),
 ("S-11","奶瓶-玻璃耐高温","奶瓶","2023-04-18","2026-11-15",90,380,20,60,119,150,120,60,30,20,350,0,50,"有效",""),
 ("S-12","牙胶-水晶磨牙棒","牙胶","2022-12-01","2026-08-15",0,500,0,25,49,60,80,60,50,250,0,0,30,"已关闭",""),
 ("S-13","安抚巾-有机棉安抚巾","安抚巾","2023-03-25","2026-10-30",20,400,15,90,179,40,60,50,50,200,100,0,40,"有效",""),
 ("S-14","奶粉-较大婴儿段","奶粉","2023-08-08","2026-12-05",60,450,30,150,299,100,120,80,60,90,150,20,280,"有效",""),
 ("S-15","纸尿裤-学步裤","纸尿裤","2023-06-30","2026-11-20",80,520,45,200,399,150,150,90,60,70,0,0,340,"已关闭",""),
 ("S-16","奶瓶-硅胶奶嘴","奶瓶","2024-05-12","2026-12-15",50,300,10,175,349,80,90,50,30,50,120,0,180,"有效",""),
 ("S-17","辅食-果泥吸吸果","辅食","2023-10-11","2026-12-08",70,380,25,520,999,120,100,60,40,60,140,10,230,"有效",""),
 ("S-18","睡袋-分腿恒温睡袋","寝具","2022-09-20","2026-11-25",180,350,20,320,649,60,50,30,30,180,100,30,120,"有效",""),
 ("S-19","鞋袜-防滑学步袜","鞋袜","2023-02-14","2026-12-12",30,420,30,500,999,70,90,70,50,140,150,0,150,"有效",""),
 ("S-20","毯子-竹纤维盖毯","毯子","2023-12-05","2026-12-20",25,330,15,110,219,60,70,50,40,110,0,20,100,"待确认","退货窗口状态待确认"),
]

RESULT_ORDER = ["继续销售","退出-退货处置","退出-清仓处置","退出-报废处置","退出-混合处置","退出-翻新处置","数据补全-暂缓"]
EXIT_RESULTS = {"退出-退货处置","退出-清仓处置","退出-报废处置","退出-混合处置","退出-翻新处置"}
ACTION = {
 "继续销售":"保持在售；纳入月度动销监控，去化周期恶化再评审",
 "退出-退货处置":"发起供应商退货申请；退货入库并冲减库存账面",
 "退出-清仓处置":"开启清仓折扣与渠道清库；执行截止日前完成出清",
 "退出-报废处置":"走报损审批与出库报废；登记损失台账",
 "退出-混合处置":"按退货/翻新/清仓/报废四渠道分别执行并跟踪回收",
 "退出-翻新处置":"送翻新产线改制；按残值率确认回收",
 "数据补全-暂缓":"补全退货窗口状态与成本资料后重新评审",
}
OWNER = {"L1-商品部经理":"商品运营专员","L2-品类总监会签":"品类运营经理","L3-商品委员会":"商品委员会秘书"}
PRIORITY = {"退出-报废处置":1,"退出-混合处置":2,"数据补全-暂缓":3,"退出-清仓处置":4,"退出-退货处置":5,"退出-翻新处置":6,"继续销售":7}
RESULT_KIND = {"继续销售":"继续销售","退出-退货处置":"退出处置","退出-清仓处置":"退出处置","退出-报废处置":"退出处置","退出-混合处置":"退出处置","退出-翻新处置":"退出处置","数据补全-暂缓":"暂缓"}
APPROVAL_NOTE = {"L1-商品部经理":"账面成本≤50000元","L2-品类总监会签":"账面成本≤200000元","L3-商品委员会":"账面成本>200000元","不适用":"未触发退出评审","待补全":"触发但数据缺口待补全"}

SKUS = {}
for t in SKU_ROWS:
    (sid,name,cat,ls,ms,q90,sellable,intransit,cost,price,u90,b2,b3,b4,gt360,
     retcap,refcap,clrcap,rwin,dgap) = t
    listed_d, last_d = dt(ls), dt(ms)
    pool = u90 + b2 + b3
    daily = q90 / WINDOW_DAYS
    dep = ZERO_DEP if q90 == 0 else sellable * WINDOW_DAYS / q90
    band = dep_band(dep)
    aged_ratio = gt360 / sellable
    f1 = aged_ratio >= AGED_RATIO_MIN
    f2 = q90 == 0
    f3 = dep > DEP_TRIGGER_DAYS
    trig = f1 or f2 or f3
    tricount = int(f1) + int(f2) + int(f3)
    ret = min(retcap, pool) if rwin == "有效" else 0
    ref = min(refcap, gt360)
    clr = min(clrcap, sellable - ret - ref)
    scr = sellable - ret - ref - clr
    assert ret + ref + clr + scr == sellable, sid
    ret_amt = money(ret * cost)
    ref_amt = xlround2(ref * cost * REFURB_RATE)
    clr_amt = xlround2(clr * price * CLEAR_RATE)
    scr_loss = money(scr * cost)
    rec = xlround2(float(ret_amt) + ref_amt + clr_amt)
    book = money(sellable * cost)
    net = xlround2(rec - float(book))
    aged_cost = money(gt360 * cost)
    def dom(s):
        if ret >= SHARE_DOMINANT * s: return "退货"
        if clr >= SHARE_DOMINANT * s: return "清仓"
        if scr >= SHARE_DOMINANT * s: return "报废"
        if ref >= SHARE_DOMINANT * s: return "翻新"
        return "混合"
    channel = dom(sellable)
    if not trig:
        result = "继续销售"
    elif dgap:
        result = "数据补全-暂缓"
    else:
        result = "退出-混合处置" if channel == "混合" else f"退出-{channel}处置"
    if result == "继续销售":
        level, sla, due = "不适用", 0, None
    elif result == "数据补全-暂缓":
        level, sla, due = "待补全", 0, None
    else:
        if book <= APPR_L1: level = "L1-商品部经理"
        elif book <= APPR_L2: level = "L2-品类总监会签"
        else: level = "L3-商品委员会"
        sla = SLA_DAYS[level.split("-")[0]]
        due = SUBMIT + timedelta(days=sla)
    SKUS[sid] = dict(id=sid,name=name,cat=cat,listed=listed_d,last_sale=last_d,q90=q90,
        sellable=sellable,in_transit=intransit,cost=cost,price=price,u90=u90,b2=b2,b3=b3,b4=b4,
        gt360=gt360,pool=pool,daily=daily,dep=dep,band=band,aged_ratio=aged_ratio,
        ret_cap=retcap,ref_cap=refcap,clr_cap=clrcap,rwin=rwin,datagap=dgap,
        f1=int(f1),f2=int(f2),f3=int(f3),trig=trig,tricount=tricount,
        ret=ret,ref=ref,clr=clr,scr=scr,ret_amt=float(ret_amt),ref_amt=ref_amt,clr_amt=clr_amt,
        scr_loss=float(scr_loss),rec=rec,book=float(book),net=net,aged_cost=float(aged_cost),
        channel=channel,result=result,level=level,sla=sla,due=due,
        tflag=(1 if (due and due > APPROVE_CUTOFF) else 0) if sla else 0,
        exec_flag=1 if result in EXIT_RESULTS else 0,
        owner=OWNER.get(level,"—"),action=ACTION[result],priority=PRIORITY[result],
        listed_days=(REVIEW-listed_d).days,idle_days=(REVIEW-last_d).days)
SVALUES = [SKUS[t[0]] for t in SKU_ROWS]

CNT = Counter(s["result"] for s in SVALUES)
TRIG_LIST = [s for s in SVALUES if s["trig"]]
TRIG_N = len(TRIG_LIST)
F1N = sum(s["f1"] for s in SVALUES); F2N = sum(s["f2"] for s in SVALUES); F3N = sum(s["f3"] for s in SVALUES)
BAND_CNT = Counter(s["band"] for s in SVALUES)
APPR_CNT = Counter(s["level"] for s in SVALUES)
EXE_N = sum(s["exec_flag"] for s in SVALUES)
FLAG_N = sum(s["tflag"] for s in SVALUES)
assert len(SVALUES) == 20 and TRIG_N == 12 and EXE_N == 11 and FLAG_N == 1
assert {s:CNT[s] for s in RESULT_ORDER} == {"继续销售":8,"退出-退货处置":3,"退出-清仓处置":4,"退出-报废处置":2,"退出-混合处置":2,"退出-翻新处置":0,"数据补全-暂缓":1}
assert (F1N,F2N,F3N) == (3,1,11)
assert BAND_CNT == Counter({"自然去化":1,"促销去化":8,"主动处置":1,"无法自然去化":10})
assert APPR_CNT == Counter({"不适用":8,"待补全":1,"L1-商品部经理":4,"L2-品类总监会签":6,"L3-商品委员会":1})
assert SKUS["S-05"]["dep"] == 180.0 and SKUS["S-12"]["aged_ratio"] == 0.5 and SKUS["S-13"]["aged_ratio"] == 0.5
assert SKUS["S-16"]["clr"] / SKUS["S-16"]["sellable"] == 0.6
assert SKUS["S-16"]["book"] > APPR_L1 and SKUS["S-17"]["book"] < APPR_L2 and SKUS["S-19"]["book"] > APPR_L2
assert SKUS["S-19"]["due"] == date(2027,3,17) and SKUS["S-19"]["due"] > APPROVE_CUTOFF
assert all(abs(s["u90"]+s["b2"]+s["b3"]+s["b4"]+s["gt360"]-s["sellable"])==0 for s in SVALUES)

def scope_sum(key, pred):
    return sum(s[key] for s in SVALUES if pred(s))
SELL_ALL = sum(s["sellable"] for s in SVALUES)
SELL_T = scope_sum("sellable", lambda s: s["trig"]); SELL_X = scope_sum("sellable", lambda s: s["exec_flag"])
CH_T = {k:scope_sum(k, lambda s: s["trig"]) for k in ("ret","ref","clr","scr")}
CH_X = {k:scope_sum(k, lambda s: s["exec_flag"]) for k in ("ret","ref","clr","scr")}
REC_T = scope_sum("rec", lambda s: s["trig"]); BOOK_T = scope_sum("book", lambda s: s["trig"])
NET_T = scope_sum("net", lambda s: s["trig"]); SCR_T = scope_sum("scr_loss", lambda s: s["trig"])
AGED_T = scope_sum("aged_cost", lambda s: s["trig"]); AGEDQ_T = scope_sum("gt360", lambda s: s["trig"])
REC_X = scope_sum("rec", lambda s: s["exec_flag"]); BOOK_X = scope_sum("book", lambda s: s["exec_flag"])
NET_X = scope_sum("net", lambda s: s["exec_flag"]); SCR_X = scope_sum("scr_loss", lambda s: s["exec_flag"])
AGED_X = scope_sum("aged_cost", lambda s: s["exec_flag"]); AGEDQ_X = scope_sum("gt360", lambda s: s["exec_flag"])
REC_ALL = scope_sum("rec", lambda s: True); BOOK_ALL = scope_sum("book", lambda s: True)
NET_ALL = scope_sum("net", lambda s: True); SCR_ALL = scope_sum("scr_loss", lambda s: True)
AGED_ALL = scope_sum("aged_cost", lambda s: True)
assert CH_T["ret"]+CH_T["ref"]+CH_T["clr"]+CH_T["scr"] == SELL_T == 5080
assert CH_X["ret"]+CH_X["ref"]+CH_X["clr"]+CH_X["scr"] == SELL_X == 4750
assert abs((REC_T-BOOK_T)-NET_T) < 0.005 and abs((REC_X-BOOK_X)-NET_X) < 0.005
DEP_TRIG = [s["dep"] for s in TRIG_LIST if s["dep"] < ZERO_DEP]
DEP_MIN_T, DEP_MAX_T = min(DEP_TRIG), max(DEP_TRIG)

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

def detail_sheet(wb,name,title,headers,rows,widths=None,fmts=None):
    ws = wb.create_sheet(name)
    ws.cell(1,1,title).font = TF
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
    for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
    ws.row_dimensions[3].height = 32
    for i,row in enumerate(rows,4):
        for j,v in enumerate(row,1): put(ws,i,j,v,fmt=(fmts or {}).get(j))
    if widths: autowidth(ws,widths)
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
sheet_table(wb,"评审任务书",f"{ENTITY} · 2026年末长尾滞销SKU退出评审任务书",["项目","内容"],[
 ["评审主体",f"{COMPANY}（品牌：{ENTITY}）"],["评审批次","2026年末长尾滞销SKU批量退出评审"],["评审基准日","2026-12-31"],
 ["动销统计窗口","近90天（2026-10-03至2026-12-31），首尾日均计入"],["对象","20个SKU；逐SKU判定触发、去化、拆分、审批与时间表"],
 ["输出","长尾滞销SKU退出评审报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112])
sheet_table(wb,"触发与去化规则",f"{ENTITY} · 退出触发条件与去化测算规则",["规则","口径","阈值/边界"],[
 ["F1超龄占比命中","库龄>360天超龄库存量÷可售库存","≥50%触发；恰50%为临界命中"],
 ["F2零动销命中","近90天销量=0","命中即触发；去化周期记无法自然去化"],
 ["F3去化超限命中","去化周期=可售库存÷（近90天销量÷90）",">180天触发；恰180天为临界不触发"],
 ["触发判定","F1/F2/F3任一成立即触发退出评审","三条件互斥命中项分别计数"],
 ["去化档位","≤90天自然去化；(90,180]天促销去化；(180,365]天主动处置；>365天无法自然去化","档位按去化周期划分，与触发判定独立"],
 ["在途口径","在途库存不计入可售库存与去化测算","仅作补货参考"]],[20,72,44])
sheet_table(wb,"超龄拆分规则",f"{ENTITY} · 超龄库存拆分处置规则",["环节","规则","口径"],[
 ["超龄界定","库龄>360天的库存为超龄库存","五段库龄：≤90/91-180/181-270/271-360/>360天"],
 ["处置顺序","退货→翻新→清仓→报废，逐级分配可售库存","处置量合计必须=可售库存，闭合差=0"],
 ["退货","限库龄≤270天部分且退货窗口有效，量≤供应商可退上限","按单位成本价回收"],
 ["翻新","量≤翻新产能上限，仅作用于超龄库存","回收=翻新量×成本价×60%"],
 ["清仓","量≤清仓渠道容量，覆盖其余可处置库存","回收=清仓量×现售价×40%"],
 ["报废","顺序分配后剩余全部报废","损失=报废量×成本价，全额计损"],
 ["处置判定","单一渠道处置量≥可售库存60%判该渠道处置，否则判混合处置","恰60%为临界判该渠道"]],[16,52,72])
sheet_table(wb,"审批与时间表规则",f"{ENTITY} · 审批层级与执行时间表规则",["规则","口径","数值"],[
 ["审批基数","可售库存×单位成本价（账面成本）","元，Decimal两位"],
 ["L1层级","账面成本≤50000元","商品部经理审批，SLA 10天"],
 ["L2层级","50000元<账面成本≤200000元","品类总监会签，SLA 20天"],
 ["L3层级","账面成本>200000元","商品委员会审批，SLA 30天"],
 ["压线判例","基数恰在阈值上下沿须按≤/＞严格归属","50000/200000元为临界"],
 ["时间表","方案提交2027-02-15；审批完成须不晚于2027-03-10；执行截止2027-03-31","审批完成日晚于截止日标记时间表压线"],
 ["暂缓与不适用","未触发判继续销售不适用审批；触发但数据缺口判补全暂缓","补全后重新评审定级"]],[16,72,44])
sheet_table(wb,"统计口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["SKU覆盖","全部20个SKU逐项评审","结论分布合计=20"],
 ["触发统计","触发+未触发","两类合计=20；F1/F2/F3命中项分别计数"],
 ["处置量","退货+翻新+清仓+报废","处置量合计=可售库存合计"],
 ["金额勾稽","回收合计-账面成本=净损益","分项与合计差=0；报废损失单列"],
 ["精度","金额Decimal+ROUND_HALF_UP两位","百分比0.000000%"]],[20,60,64])
wb.save(os.path.join(ATT,"附件01_退出评审任务书与规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"SKU动销台账",f"{ENTITY} · 20个SKU主数据与动销台账",["SKU编号","SKU名称","品类","首次上架日","最近动销日","近90天销量","可售库存","在途库存"],
 [[s["id"],s["name"],s["cat"],s["listed"],s["last_sale"],s["q90"],s["sellable"],s["in_transit"]] for s in SVALUES],
 [10,26,10,13,13,12,12,12],{4:"yyyy-mm-dd",5:"yyyy-mm-dd",6:INT,7:INT,8:INT},
 ["最近动销日为窗口内最后一次动销日期；近90天销量为2026-10-03至2026-12-31销量合计；在途库存不计入可售与去化测算。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 动销台账字段口径",["字段","说明"],[
 ["首次上架日","SKU首次上架销售日期，用于计算上架天数与新品保护判断"],["最近动销日","评审基准日前最后一次产生销量的日期"],
 ["近90天销量","动销统计窗口内销量合计；为0时判零动销且去化周期记无法自然去化"],["可售库存","当前可售库存合计，为五段库龄之和"],
 ["在途库存","已下单未到货数量，仅作补货参考，不参与处置测算"]],[20,110])
wb.save(os.path.join(ATT,"附件02_SKU主数据与动销台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"库存库龄台账",f"{ENTITY} · 库存库龄与成本台账",["SKU编号","库龄≤90天","库龄91-180天","库龄181-270天","库龄271-360天","库龄>360天","库龄合计","可售库存","合计校验差","单位成本价","现售价"],
 [[s["id"],s["u90"],s["b2"],s["b3"],s["b4"],s["gt360"],s["u90"]+s["b2"]+s["b3"]+s["b4"]+s["gt360"],s["sellable"],0,s["cost"],s["price"]] for s in SVALUES],
 [10,12,12,12,12,14,12,12,12,12,10],{2:INT,3:INT,4:INT,5:INT,6:INT,7:INT,8:INT,9:INT,10:NUM2,11:NUM2},
 ["五段库龄合计须等于可售库存；库龄>360天为超龄库存；成本价与现售价单位均为人民币元。"])
sheet_table(wb,"库龄口径",f"{ENTITY} · 库龄分段口径",["字段","说明"],[
 ["库龄分段","以评审基准日2026-12-31为基准，按入库批次库龄天数分五段"],["超龄库存","库龄>360天部分，为超龄拆分处置对象"],
 ["可退池","库龄≤270天部分（≤90+91-180+181-270），为供应商退货候选池"],["退货窗口","供应商对超龄/常规库存的退货时效状态，有效/已关闭/待确认"]],[20,110])
wb.save(os.path.join(ATT,"附件03_库存库龄与成本台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"渠道能力台账",f"{ENTITY} · 退货/翻新/清仓渠道能力与退货窗口台账",["SKU编号","供应商可退上限","翻新产能上限","清仓渠道容量","退货窗口状态","数据缺口标记"],
 [[s["id"],s["ret_cap"],s["ref_cap"],s["clr_cap"],s["rwin"],s["datagap"]] for s in SVALUES],
 [10,14,14,14,14,26],{2:INT,3:INT,4:INT},
 ["可退/翻新/清仓上限均为件数；退货窗口状态为有效/已关闭/待确认；数据缺口标记非空时触发补全暂缓。"])
sheet_table(wb,"渠道口径",f"{ENTITY} · 渠道能力口径",["字段","说明"],[
 ["供应商可退上限","供应商合同约定的可退货数量上限，且仅适用于库龄≤270天部分"],["翻新产能上限","翻新改制产线可承接的超龄库存数量上限"],
 ["清仓渠道容量","清仓折扣与渠道清库可消化的数量上限"],["退货窗口状态","有效=可退；已关闭=不可退；待确认=状态未确认须补全"],
 ["数据缺口标记","记录待补全的数据项，触发评审时判数据补全-暂缓"]],[20,110])
wb.save(os.path.join(ATT,"附件04_渠道能力与退货窗口台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"边界判例规则",f"{ENTITY} · 评审边界判例规则（规则口径，非结果）",["判例","规则口径","边界处理"],[
 ["去化周期临界","去化周期>180天触发F3","恰180.00天为临界不触发；>180天触发"],
 ["超龄占比临界","超龄占比≥50%触发F1","恰50.000000%为临界命中"],
 ["处置主导临界","单一渠道处置量≥可售库存60%判该渠道","恰60.000000%为临界判该渠道"],
 ["审批基数临界","≤50000元L1、≤200000元L2、>200000元L3","恰50000/200000元按≤归属低一档"],
 ["时间表压线","审批完成日晚于2027-03-10标记压线","执行截止2027-03-31，预留21天执行期"]],[16,44,72])
sheet_table(wb,"审批层级矩阵",f"{ENTITY} · 审批层级矩阵",["层级","审批基数区间","审批人","SLA天数","适用情形"],[
 ["L1-商品部经理","账面成本≤50000元","商品运营专员","10","小额退出处置"],
 ["L2-品类总监会签","50000元<账面成本≤200000元","品类运营经理","20","中额退出处置"],
 ["L3-商品委员会","账面成本>200000元","商品委员会秘书","30","大额退出处置"],
 ["不适用","未触发退出评审","—","0","继续销售"],
 ["待补全","触发但数据缺口","—","0","补全后重新评审"]],[14,44,16,10,40])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["结论分布","继续销售/退货/清仓/报废/混合/翻新/暂缓互斥","七类合计20"],
 ["触发统计","触发+未触发","合计20；F1/F2/F3命中项分别计数"],
 ["处置量","退货+翻新+清仓+报废","处置量合计=可售库存合计"],
 ["金额勾稽","回收合计-账面成本=净损益","分项与合计差=0"],
 ["精度","金额Decimal+ROUND_HALF_UP两位","百分比0.000000%"]],[20,60,64])
wb.save(os.path.join(ATT,"附件05_评审边界判例与统计口径.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="评审结论总览"
ws.cell(1,1,f"{ENTITY} · 2026年末长尾滞销SKU退出评审报告").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [
 (3,"评审基准日",REVIEW,"yyyy-mm-dd"),(4,"方案提交日",SUBMIT,"yyyy-mm-dd"),(5,"审批完成截止日",APPROVE_CUTOFF,"yyyy-mm-dd"),
 (6,"执行截止日",EXEC_DEADLINE,"yyyy-mm-dd"),(7,"动销统计窗口天数",WINDOW_DAYS,INT),(8,"超龄库存界定天数",360,INT),
 (9,"清仓回收折扣率",CLEAR_RATE,'0.00'),(10,"翻新残值回收率",REFURB_RATE,'0.00'),
 (11,"审批L1基数上限（元）",APPR_L1,NUM2),(12,"审批L2基数上限（元）",APPR_L2,NUM2),
 (13,"去化周期触发阈值（天）",DEP_TRIGGER_DAYS,INT),(14,"超龄占比触发阈值",AGED_RATIO_MIN,'0.00'),
 (15,"处置主导占比阈值",SHARE_DOMINANT,'0.00')]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,17,j,h,bold=True,fill=HDR)
overview=[
 ["评审SKU数",("=COUNTA('SKU逐项评审'!A4:A23)",20),"全部SKU逐项评审"],
 ["触发SKU数",('=COUNTIF(\'动销与触发复算\'!$T$4:$T$23,"触发")',TRIG_N),"F1/F2/F3任一命中"],
 ["未触发SKU数",('=COUNTIF(\'动销与触发复算\'!$T$4:$T$23,"未触发")',20-TRIG_N),"继续销售"],
 ["退出-退货处置",('=COUNTIF(\'SKU逐项评审\'!$AK$4:$AK$23,"退出-退货处置")',CNT["退出-退货处置"]),"单一渠道≥60%"],
 ["退出-清仓处置",('=COUNTIF(\'SKU逐项评审\'!$AK$4:$AK$23,"退出-清仓处置")',CNT["退出-清仓处置"]),"单一渠道≥60%"],
 ["退出-报废处置",('=COUNTIF(\'SKU逐项评审\'!$AK$4:$AK$23,"退出-报废处置")',CNT["退出-报废处置"]),"单一渠道≥60%"],
 ["退出-混合处置",('=COUNTIF(\'SKU逐项评审\'!$AK$4:$AK$23,"退出-混合处置")',CNT["退出-混合处置"]),"无单一渠道≥60%"],
 ["退出-翻新处置",('=COUNTIF(\'SKU逐项评审\'!$AK$4:$AK$23,"退出-翻新处置")',0),"翻新主导（本批无）"],
 ["数据补全-暂缓",('=COUNTIF(\'SKU逐项评审\'!$AK$4:$AK$23,"数据补全-暂缓")',CNT["数据补全-暂缓"]),"触发但数据缺口"],
 ["继续销售",('=COUNTIF(\'SKU逐项评审\'!$AK$4:$AK$23,"继续销售")',CNT["继续销售"]),"未触发"],
 ["可执行退出SKU数",("=SUM('SKU逐项评审'!$AU$4:$AU$23)",EXE_N),"剔除补全暂缓"],
 ["触发预案回收合计",("=SUMIFS('SKU逐项评审'!$AF$4:$AF$23,'动销与触发复算'!$T$4:$T$23,\"触发\")",REC_T),"元"],
 ["触发预案账面成本",("=SUMIFS('SKU逐项评审'!$AG$4:$AG$23,'动销与触发复算'!$T$4:$T$23,\"触发\")",BOOK_T),"元"],
 ["触发预案净损益",("=SUMIFS('SKU逐项评审'!$AH$4:$AH$23,'动销与触发复算'!$T$4:$T$23,\"触发\")",NET_T),"元"],
 ["触发预案报废损失",("=SUMIFS('SKU逐项评审'!$AE$4:$AE$23,'动销与触发复算'!$T$4:$T$23,\"触发\")",SCR_T),"元"],
 ["超龄库存成本（触发）",("=SUMIFS('SKU逐项评审'!$AS$4:$AS$23,'动销与触发复算'!$T$4:$T$23,\"触发\")",AGED_T),"元"],
 ["L3审批SKU数",('=COUNTIF(\'SKU逐项评审\'!$AL$4:$AL$23,"L3-商品委员会")',APPR_CNT["L3-商品委员会"]),"大额退出"],
 ["时间表压线SKU数",("=SUM('SKU逐项评审'!$AO$4:$AO$23)",FLAG_N),"审批完成日晚于2027-03-10"],
 ["金额勾稽差",("='批次汇总'!D73",0.0),"回收-成本-净损益校验差"],
]
for i,row in enumerate(overview,18):
    for j,v in enumerate(row,1): put(ws,i,j,v,fmt=NUM2 if j==2 and i>=31 else INT if j==2 and i in (18,19,20,29,30) else None)
autowidth(ws,[26,32,58]); wrap_all(ws,1)

# Sheet 2: 动销与触发复算
TH=["SKU编号","SKU名称","品类","首次上架日","最近动销日","近90天销量","可售库存","在途库存","上架天数","零动销天数","日均动销","去化周期天数","去化档位","超龄库存量","超龄占比","F1超龄占比命中","F2零动销命中","F3去化超限命中","触发命中项数","触发判定"]
TR=[]
SNAP="'评审说明'!$A$17:$T$36"
TR=[]
for idx,s in enumerate(SVALUES):
    r=idx+4
    TR.append([s["id"],
      (f'=IFERROR(VLOOKUP($A{r},{SNAP},2,FALSE),"")',s["name"]),
      (f'=IFERROR(VLOOKUP($A{r},{SNAP},3,FALSE),"")',s["cat"]),
      (f'=IFERROR(VLOOKUP($A{r},{SNAP},4,FALSE),"")',to_excel(s["listed"])),
      (f'=IFERROR(VLOOKUP($A{r},{SNAP},5,FALSE),"")',to_excel(s["last_sale"])),
      (f'=IFERROR(VLOOKUP($A{r},{SNAP},6,FALSE),0)',s["q90"]),
      (f'=IFERROR(VLOOKUP($A{r},{SNAP},7,FALSE),0)',s["sellable"]),
      (f'=IFERROR(VLOOKUP($A{r},{SNAP},8,FALSE),0)',s["in_transit"]),
      (f"='评审结论总览'!$B$3-D{r}",float(s["listed_days"])),
      (f"='评审结论总览'!$B$3-E{r}",float(s["idle_days"])),
      (f"=F{r}/'评审结论总览'!$B$7",s["daily"]),
      (f"=IF(F{r}=0,{ZERO_DEP},G{r}*'评审结论总览'!$B$7/MAX(F{r},1))",s["dep"] if s["dep"]<ZERO_DEP else ZERO_DEP),
      (f'=IF(L{r}<=90,"自然去化",IF(L{r}<=180,"促销去化",IF(L{r}<=365,"主动处置","无法自然去化")))',s["band"]),
      (f'=IFERROR(VLOOKUP($A{r},{SNAP},15,FALSE),0)',s["gt360"]),
      (f'=N{r}/G{r}',s["aged_ratio"]),
      (f"=IF(O{r}>='评审结论总览'!$B$14,1,0)",s["f1"]),
      (f"=IF(F{r}=0,1,0)",s["f2"]),
      (f"=IF(L{r}>'评审结论总览'!$B$13,1,0)",s["f3"]),
      (f"=P{r}+Q{r}+R{r}",s["tricount"]),
      (f'=IF(S{r}>0,"触发","未触发")',"触发" if s["trig"] else "未触发")])
ws=detail_sheet(wb,"动销与触发复算",f"{ENTITY} · 动销测算与退出触发复算",TH,TR,
 widths=[10,26,10,13,13,12,12,12,11,11,10,14,13,12,11,13,12,12,12,10],
 fmts={4:"yyyy-mm-dd",5:"yyyy-mm-dd",6:INT,7:INT,8:INT,9:INT,10:INT,11:NUM2,12:NUM2,15:PCT6,16:INT,17:INT,18:INT,19:INT})
ws.cell(35,1,"复算口径").font=NF; ws.merge_cells("A35:T35")
ws.cell(36,1,f"日均动销=近90天销量÷{WINDOW_DAYS}；去化周期=可售库存÷日均动销，零动销记{ZERO_DEP}天表示无法自然去化；F1超龄占比≥{AGED_RATIO_MIN}、F2零动销、F3去化周期>{DEP_TRIGGER_DAYS}天，任一命中即触发。").font=NF
ws.merge_cells("A36:T36")

# Sheet 3: SKU逐项评审（hub）
HH=["SKU编号","SKU名称","品类","首次上架日","最近动销日","近90天销量","可售库存","在途库存","单位成本价","现售价",
 "库龄≤90天","库龄91-180天","库龄181-270天","库龄271-360天","库龄>360天超龄",
 "供应商可退上限","翻新产能上限","清仓渠道容量","退货窗口状态","数据缺口标记",
 "库龄合计校验差","可退池(≤270天)","退货处置量","翻新处置量","清仓处置量","报废处置量","处置量闭合差",
 "退货回收金额","翻新回收金额","清仓回收金额","报废损失金额","回收合计","账面成本","净损益",
 "超龄占比","主导处置渠道","最终结论","审批层级","审批SLA天数","审批完成日","时间表压线","执行截止日","处置优先级","主责岗位","超龄库存成本","执行动作","退出执行标记"]
HR=[]
for idx,s in enumerate(SVALUES):
    r=idx+4
    vcols=list(range(2,21))
    row=[s["id"]]
    for ci in vcols:
        row.append((f'=IFERROR(VLOOKUP($A{r},{SNAP},{ci},FALSE),"")',
                    {2:s["name"],3:s["cat"],4:to_excel(s["listed"]),5:to_excel(s["last_sale"]),6:s["q90"],7:s["sellable"],8:s["in_transit"],9:s["cost"],10:s["price"],11:s["u90"],12:s["b2"],13:s["b3"],14:s["b4"],15:s["gt360"],16:s["ret_cap"],17:s["ref_cap"],18:s["clr_cap"],19:s["rwin"],20:s["datagap"]}[ci]))
    row += [
      (f"=SUM(K{r}:O{r})-G{r}",0),
      (f"=K{r}+L{r}+M{r}",s["pool"]),
      (f'=IF(S{r}="有效",MIN(P{r},V{r}),0)',s["ret"]),
      (f"=MIN(Q{r},O{r})",s["ref"]),
      (f"=MIN(R{r},G{r}-W{r}-X{r})",s["clr"]),
      (f"=G{r}-W{r}-X{r}-Y{r}",s["scr"]),
      (f"=W{r}+X{r}+Y{r}+Z{r}-G{r}",0),
      (f"=W{r}*I{r}",s["ret_amt"]),
      (f"=ROUND(X{r}*I{r}*'评审结论总览'!$B$10,2)",s["ref_amt"]),
      (f"=ROUND(Y{r}*J{r}*'评审结论总览'!$B$9,2)",s["clr_amt"]),
      (f"=Z{r}*I{r}",s["scr_loss"]),
      (f"=ROUND(AB{r}+AC{r}+AD{r},2)",s["rec"]),
      (f"=G{r}*I{r}",s["book"]),
      (f"=ROUND(AF{r}-AG{r},2)",s["net"]),
      (f"=O{r}/G{r}",s["aged_ratio"]),
      (f"=IF(W{r}>='评审结论总览'!$B$15*G{r},\"退货\",IF(Y{r}>='评审结论总览'!$B$15*G{r},\"清仓\",IF(Z{r}>='评审结论总览'!$B$15*G{r},\"报废\",IF(X{r}>='评审结论总览'!$B$15*G{r},\"翻新\",\"混合\"))))",s["channel"]),
      (f'=IF(\'动销与触发复算\'!T{r}="未触发","继续销售",IF(T{r}<>"","数据补全-暂缓",IF(AJ{r}="退货","退出-退货处置",IF(AJ{r}="清仓","退出-清仓处置",IF(AJ{r}="报废","退出-报废处置",IF(AJ{r}="翻新","退出-翻新处置","退出-混合处置"))))))',s["result"]),
      (f'=IF(AK{r}="继续销售","不适用",IF(AK{r}="数据补全-暂缓","待补全",IF(AG{r}<=\'评审结论总览\'!$B$11,"L1-商品部经理",IF(AG{r}<=\'评审结论总览\'!$B$12,"L2-品类总监会签","L3-商品委员会"))))',s["level"]),
      (f'=IF(AL{r}="L1-商品部经理",10,IF(AL{r}="L2-品类总监会签",20,IF(AL{r}="L3-商品委员会",30,0)))',s["sla"]),
      (f'=IF(AM{r}=0,"",\'评审结论总览\'!$B$4+AM{r})',to_excel(s["due"]) if s["due"] else ""),
      (f"=IF(AM{r}>0,IF('评审结论总览'!$B$4+AM{r}>'评审结论总览'!$B$5,1,0),0)",s["tflag"]),
      (f'=IF(AM{r}=0,"",\'评审结论总览\'!$B$6)',to_excel(EXEC_DEADLINE) if s["sla"] else ""),
      (f'=IF(AK{r}="退出-报废处置",1,IF(AK{r}="退出-混合处置",2,IF(AK{r}="数据补全-暂缓",3,IF(AK{r}="退出-清仓处置",4,IF(AK{r}="退出-退货处置",5,IF(AK{r}="退出-翻新处置",6,7))))))',s["priority"]),
      (f'=IF(AL{r}="L1-商品部经理","商品运营专员",IF(AL{r}="L2-品类总监会签","品类运营经理",IF(AL{r}="L3-商品委员会","商品委员会秘书","—")))',s["owner"]),
      (f"=O{r}*I{r}",s["aged_cost"]),
      (f'=IF(AK{r}="继续销售","保持在售；纳入月度动销监控，去化周期恶化再评审",IF(AK{r}="退出-退货处置","发起供应商退货申请；退货入库并冲减库存账面",IF(AK{r}="退出-清仓处置","开启清仓折扣与渠道清库；执行截止日前完成出清",IF(AK{r}="退出-报废处置","走报损审批与出库报废；登记损失台账",IF(AK{r}="退出-混合处置","按退货/翻新/清仓/报废四渠道分别执行并跟踪回收",IF(AK{r}="退出-翻新处置","送翻新产线改制；按残值率确认回收","补全退货窗口状态与成本资料后重新评审"))))))',s["action"]),
      (f'=IF(OR(AK{r}="退出-退货处置",AK{r}="退出-清仓处置",AK{r}="退出-报废处置",AK{r}="退出-混合处置",AK{r}="退出-翻新处置"),1,0)',s["exec_flag"])]
    HR.append(row)
hub_widths=[10,26,10,13,13,12,12,12,12,10,11,11,11,11,14,13,12,12,12,20,12,13,11,11,11,11,12,13,13,13,13,12,12,12,11,13,13,10,11,12,10,12,12,12,14,12,12]
hub_fmts={4:"yyyy-mm-dd",5:"yyyy-mm-dd",6:INT,7:INT,8:INT,9:NUM2,10:NUM2,11:INT,12:INT,13:INT,14:INT,15:INT,16:INT,17:INT,18:INT,19:INT,20:INT,21:INT,22:INT,23:INT,24:INT,25:INT,26:INT,27:INT,28:NUM2,29:NUM2,30:NUM2,31:NUM2,32:NUM2,33:NUM2,34:NUM2,35:PCT6,39:INT,40:"yyyy-mm-dd",41:INT,42:"yyyy-mm-dd",43:INT,45:NUM2,47:INT}
ws=detail_sheet(wb,"SKU逐项评审",f"{ENTITY} · 20个SKU退出评审逐项判定",HH,HR,widths=hub_widths,fmts=hub_fmts)
ws.cell(35,1,"判定口径").font=NF; ws.merge_cells("A35:AU35")
ws.cell(36,1,"处置顺序=退货→翻新→清仓→报废；退货限库龄≤270天且窗口有效；翻新回收=成本×60%；清仓回收=现售价×40%；报废按成本全额损失；单一渠道量≥可售库存60%判该渠道处置；审批基数=可售库存×成本价。").font=NF
ws.merge_cells("A36:AU36")

# Sheet 4: 处置拆分勾稽
BH=["SKU编号","可售库存","退货处置量","翻新处置量","清仓处置量","报废处置量","处置闭合差","退货回收","翻新回收","清仓回收","报废损失","回收合计","账面成本","净损益","超龄成本","最终结论","触发判定"]
BR=[]
for idx,s in enumerate(SVALUES):
    r=idx+4
    BR.append([s["id"],
      (f"='SKU逐项评审'!G{r}",s["sellable"]),
      (f"='SKU逐项评审'!W{r}",s["ret"]),
      (f"='SKU逐项评审'!X{r}",s["ref"]),
      (f"='SKU逐项评审'!Y{r}",s["clr"]),
      (f"='SKU逐项评审'!Z{r}",s["scr"]),
      (f"='SKU逐项评审'!AA{r}",0),
      (f"='SKU逐项评审'!AB{r}",s["ret_amt"]),
      (f"='SKU逐项评审'!AC{r}",s["ref_amt"]),
      (f"='SKU逐项评审'!AD{r}",s["clr_amt"]),
      (f"='SKU逐项评审'!AE{r}",s["scr_loss"]),
      (f"='SKU逐项评审'!AF{r}",s["rec"]),
      (f"='SKU逐项评审'!AG{r}",s["book"]),
      (f"='SKU逐项评审'!AH{r}",s["net"]),
      (f"='SKU逐项评审'!AS{r}",s["aged_cost"]),
      (f"='SKU逐项评审'!AK{r}",s["result"]),
      (f"='动销与触发复算'!T{r}","触发" if s["trig"] else "未触发")])
ws=detail_sheet(wb,"处置拆分勾稽",f"{ENTITY} · 处置量与金额勾稽",BH,BR,
 widths=[10,12,12,12,12,12,12,14,14,14,14,14,14,14,14,16,10],
 fmts={2:INT,3:INT,4:INT,5:INT,6:INT,7:INT,8:NUM2,9:NUM2,10:NUM2,11:NUM2,12:NUM2,13:NUM2,14:NUM2,15:NUM2})
# 合计行：B=可售合计，C:F=四渠道合计（全量口径），H:J=三项回收合计，K=报废损失，L=回收合计，M=账面成本，N=净损益，O=超龄成本
tot_row=24
put(ws,tot_row,1,"合计",bold=True)
tot_specs=[(2,SELL_ALL),(3,scope_sum("ret",lambda s:True)),(4,scope_sum("ref",lambda s:True)),(5,scope_sum("clr",lambda s:True)),(6,scope_sum("scr",lambda s:True)),
 (8,scope_sum("ret_amt",lambda s:True)),(9,scope_sum("ref_amt",lambda s:True)),(10,scope_sum("clr_amt",lambda s:True)),(11,SCR_ALL),(12,REC_ALL),(13,BOOK_ALL),(14,NET_ALL),(15,AGED_ALL)]
for col,exp in tot_specs:
    L=get_column_letter(col)
    put(ws,tot_row,col,(f"=SUM({L}4:{L}23)",exp),fmt=NUM2 if col in (8,9,10,11,12,13,14,15) else INT,bold=True)
put(ws,tot_row,7,("=SUM(G4:G23)",0),fmt=INT,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,27,j,h,bold=True,fill=HDR)
def check2(ws,row,name,lf,lv,right,note):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2)
    if isinstance(right,tuple): put(ws,row,3,right,fmt=NUM2)
    else: put(ws,row,3,right,fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2)
    put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过"))
    put(ws,row,6,note)
check2(ws,28,"处置量闭合-全量","=SUM(C4:F23)",SELL_ALL,("=SUM(B4:B23)",SELL_ALL),"四渠道量合计=可售库存合计")
check2(ws,29,"处置量闭合-触发口径","=SUMIFS(C4:C23,'动销与触发复算'!$T$4:$T$23,\"触发\")+SUMIFS(D4:D23,'动销与触发复算'!$T$4:$T$23,\"触发\")+SUMIFS(E4:E23,'动销与触发复算'!$T$4:$T$23,\"触发\")+SUMIFS(F4:F23,'动销与触发复算'!$T$4:$T$23,\"触发\")",SELL_T,("=SUMIFS(B4:B23,'动销与触发复算'!$T$4:$T$23,\"触发\")",SELL_T),"触发SKU四渠道=触发可售库存")
check2(ws,30,"回收合计闭合","=SUM(H4:J23)",REC_ALL,("=SUM(L4:L23)",REC_ALL),"三项回收分项合计=回收合计")
check2(ws,31,"净损益勾稽","=SUM(L4:L23)-SUM(M4:M23)",NET_ALL,("=SUM(N4:N23)",NET_ALL),"回收合计-账面成本=净损益")
check2(ws,32,"报废损失合计","=SUM(K4:K23)",SCR_ALL,SCR_ALL,"报废量×成本价合计")
check2(ws,33,"超龄成本合计","=SUM(O4:O23)",AGED_ALL,AGED_ALL,"超龄库存量×成本价合计")
check2(ws,34,"覆盖SKU数","=COUNTA(A4:A23)",20,20,"20个SKU全覆盖")
ws.cell(36,1,"勾稽说明").font=NF; ws.merge_cells("A36:Q36")
ws.cell(37,1,"金额单位均为人民币元；回收=退货(成本价)+翻新(成本×60%)+清仓(现售价×40%)；净损益=回收合计-账面成本；报废损失=报废量×成本价。").font=NF
ws.merge_cells("A37:Q37")

# Sheet 5: 审批与时间表
QH=["SKU编号","SKU名称","最终结论","审批层级","SLA天数","方案提交日","审批完成日","执行截止日","时间表压线","主责岗位","执行动作","处置优先级"]
QR=[]
for idx,s in enumerate(SVALUES):
    r=idx+4
    QR.append([s["id"],
      (f"='SKU逐项评审'!B{r}",s["name"]),
      (f"='SKU逐项评审'!AK{r}",s["result"]),
      (f"='SKU逐项评审'!AL{r}",s["level"]),
      (f"='SKU逐项评审'!AM{r}",s["sla"]),
      ("='评审结论总览'!$B$4",to_excel(SUBMIT)),
      (f"='SKU逐项评审'!AN{r}",to_excel(s["due"]) if s["due"] else ""),
      (f"='SKU逐项评审'!AP{r}",to_excel(EXEC_DEADLINE) if s["sla"] else ""),
      (f"='SKU逐项评审'!AO{r}",s["tflag"]),
      (f"='SKU逐项评审'!AR{r}",s["owner"]),
      (f"='SKU逐项评审'!AT{r}",s["action"]),
      (f"='SKU逐项评审'!AQ{r}",s["priority"])])
ws=detail_sheet(wb,"审批与时间表",f"{ENTITY} · 审批层级与执行时间表",QH,QR,
 widths=[10,26,16,18,10,13,13,13,12,16,52,10],
 fmts={2:"",5:INT,6:"yyyy-mm-dd",7:"yyyy-mm-dd",8:"yyyy-mm-dd",9:INT,12:INT})
put(ws,25,1,"批次时间表",bold=True); ws.merge_cells("A25:L25")
for row,(lab,val,exp) in enumerate([("评审基准日","='评审结论总览'!$B$3",to_excel(REVIEW)),("方案提交日","='评审结论总览'!$B$4",to_excel(SUBMIT)),("审批完成截止日","='评审结论总览'!$B$5",to_excel(APPROVE_CUTOFF)),("执行截止日","='评审结论总览'!$B$6",to_excel(EXEC_DEADLINE))],26):
    put(ws,row,1,lab,bold=True)
    put(ws,row,2,(val,exp),fmt="yyyy-mm-dd")
put(ws,31,1,"时间表压线SKU数",bold=True); put(ws,31,2,("=COUNTIF($I$4:$I$23,1)",FLAG_N),fmt=INT)
put(ws,31,3,"压线判定：审批完成日晚于2027-03-10；压线SKU：" + "、".join(s["id"] for s in SVALUES if s["tflag"]))
ws.merge_cells("C31:L31")
put(ws,32,1,"审批SLA分布",bold=True)
for row,(lab,crit,exp) in enumerate([("L1-商品部经理（10天）","L1-商品部经理",4),("L2-品类总监会签（20天）","L2-品类总监会签",6),("L3-商品委员会（30天）","L3-商品委员会",1),("不适用/待补全（0天）",None,9)],33):
    put(ws,row,1,lab)
    if crit:
        put(ws,row,2,(f'=COUNTIF($D$4:$D$23,"{crit}")',exp),fmt=INT)
    else:
        put(ws,row,2,("=COUNTIF($E$4:$E$23,0)",9),fmt=INT)
put(ws,38,1,"说明：审批基数=可售库存×成本价；L1≤50000元、L2≤200000元、L3>200000元；SLA自方案提交日起算；审批完成日晚于2027-03-10标记时间表压线，执行截止2027-03-31。")
ws.merge_cells("A38:L38"); ws.cell(38,1).font=NF

# Sheet 6: 批次汇总
ws=wb.create_sheet("批次汇总")
ws.cell(1,1,f"{ENTITY} · 退出评审批次汇总与勾稽").font=TF; ws.merge_cells("A1:H1")
put(ws,3,1,"一、最终结论分布",bold=True); ws.merge_cells("A3:E3")
for j,h in enumerate(["最终结论","数量","占全体SKU占比","处置属性","判定说明"],1): put(ws,4,j,h,bold=True,fill=HDR)
ids_by_result={s:"、".join(x["id"] for x in SVALUES if x["result"]==s) for s in RESULT_ORDER}
for i,res in enumerate(RESULT_ORDER,5):
    put(ws,i,1,res)
    put(ws,i,2,(f"=COUNTIF('SKU逐项评审'!$AK$4:$AK$23,A{i})",CNT[res]),fmt=INT)
    put(ws,i,3,(f"=B{i}/20",CNT[res]/20),fmt=PCT6)
    put(ws,i,4,RESULT_KIND[res]); put(ws,i,5,ids_by_result[res] or "—")
put(ws,12,1,"合计",bold=True); put(ws,12,2,("=SUM(B5:B11)",20),fmt=INT,bold=True); put(ws,12,3,("=SUM(C5:C11)",1.0),fmt=PCT6,bold=True)
put(ws,14,1,"二、触发条件与去化档位",bold=True); ws.merge_cells("A14:D14")
for j,h in enumerate(["统计项","数量","占比","说明"],1): put(ws,15,j,h,bold=True,fill=HDR)
trig_rows=[("触发SKU数",'触发',"=COUNTIF('动销与触发复算'!$T$4:$T$23,\"触发\")",TRIG_N,"F1/F2/F3任一命中"),
 ("未触发SKU数",'未触发',"=COUNTIF('动销与触发复算'!$T$4:$T$23,\"未触发\")",20-TRIG_N,"继续销售"),
 ("F1超龄占比命中","F1","=SUM('动销与触发复算'!$P$4:$P$23)",F1N,"超龄占比≥50%"),
 ("F2零动销命中","F2","=SUM('动销与触发复算'!$Q$4:$Q$23)",F2N,"近90天销量=0"),
 ("F3去化超限命中","F3","=SUM('动销与触发复算'!$R$4:$R$23)",F3N,"去化周期>180天"),
 ("去化档位-自然去化","自然去化","=COUNTIF('动销与触发复算'!$M$4:$M$23,\"自然去化\")",BAND_CNT["自然去化"],"≤90天"),
 ("去化档位-促销去化","促销去化","=COUNTIF('动销与触发复算'!$M$4:$M$23,\"促销去化\")",BAND_CNT["促销去化"],"(90,180]天"),
 ("去化档位-主动处置","主动处置","=COUNTIF('动销与触发复算'!$M$4:$M$23,\"主动处置\")",BAND_CNT["主动处置"],"(180,365]天"),
 ("去化档位-无法自然去化","无法自然去化","=COUNTIF('动销与触发复算'!$M$4:$M$23,\"无法自然去化\")",BAND_CNT["无法自然去化"],">365天或零动销")]
for i,(lab,crit,fxp,exp,note) in enumerate(trig_rows,16):
    put(ws,i,1,lab); put(ws,i,2,(fxp,exp),fmt=INT); put(ws,i,3,(f"=B{i}/20",exp/20 if exp<=20 else 0),fmt=PCT6); put(ws,i,4,note)
put(ws,26,1,"三、审批层级分布",bold=True); ws.merge_cells("A26:D26")
for j,h in enumerate(["审批层级","SKU数","占比","说明"],1): put(ws,27,j,h,bold=True,fill=HDR)
appr_rows=[("L1-商品部经理","L1-商品部经理",APPR_CNT["L1-商品部经理"],APPROVAL_NOTE["L1-商品部经理"]),
 ("L2-品类总监会签","L2-品类总监会签",APPR_CNT["L2-品类总监会签"],APPROVAL_NOTE["L2-品类总监会签"]),
 ("L3-商品委员会","L3-商品委员会",APPR_CNT["L3-商品委员会"],APPROVAL_NOTE["L3-商品委员会"]),
 ("不适用","不适用",APPR_CNT["不适用"],APPROVAL_NOTE["不适用"]),
 ("待补全","待补全",APPR_CNT["待补全"],APPROVAL_NOTE["待补全"])]
for i,(lab,crit,exp,note) in enumerate(appr_rows,28):
    put(ws,i,1,lab); put(ws,i,2,(f"=COUNTIF('SKU逐项评审'!$AL$4:$AL$23,\"{crit}\")",exp),fmt=INT); put(ws,i,3,(f"=B{i}/20",exp/20),fmt=PCT6); put(ws,i,4,note)
put(ws,33,1,"合计",bold=True); put(ws,33,2,("=SUM(B28:B32)",20),fmt=INT,bold=True); put(ws,33,3,("=SUM(C28:C32)",1.0),fmt=PCT6,bold=True)
put(ws,34,1,"时间表压线SKU数",bold=True); put(ws,34,2,("=SUM('SKU逐项评审'!$AO$4:$AO$23)",FLAG_N),fmt=INT); put(ws,34,4,"压线SKU：" + "、".join(s["id"] for s in SVALUES if s["tflag"]))
put(ws,36,1,"四、处置金额汇总",bold=True); ws.merge_cells("A36:C36")
put(ws,37,1,"口径A：触发预案（12个SKU，含暂缓测算）",bold=True); ws.merge_cells("A37:C37")
for j,h in enumerate(["指标","金额/数量","说明"],1): put(ws,38,j,h,bold=True,fill=HDR)
sumA=[("退货处置量","W",CH_T["ret"],"件"),("翻新处置量","X",CH_T["ref"],"件"),("清仓处置量","Y",CH_T["clr"],"件"),("报废处置量","Z",CH_T["scr"],"件")]
for i,(lab,col,exp,unit) in enumerate(sumA,39):
    put(ws,i,1,lab); put(ws,i,2,(f"=SUMIFS('SKU逐项评审'!${col}$4:${col}$23,'动销与触发复算'!$T$4:$T$23,\"触发\")",exp),fmt=INT); put(ws,i,3,unit)
put(ws,43,1,"处置量合计",bold=True); put(ws,43,2,("=SUM(B39:B42)",SELL_T),fmt=INT,bold=True); put(ws,43,3,"件")
put(ws,44,1,"处置对象可售库存",bold=True); put(ws,44,2,("=SUMIFS('SKU逐项评审'!$G$4:$G$23,'动销与触发复算'!$T$4:$T$23,\"触发\")",SELL_T),fmt=INT,bold=True); put(ws,44,3,"件")
sumA2=[("回收合计","AF",REC_T,"元"),("账面成本合计","AG",BOOK_T,"元"),("净损益","AH",NET_T,"元"),("报废损失","AE",SCR_T,"元"),("超龄库存成本","AS",AGED_T,"元")]
for i,(lab,col,exp,unit) in enumerate(sumA2,45):
    put(ws,i,1,lab); put(ws,i,2,(f"=SUMIFS('SKU逐项评审'!${col}$4:${col}$23,'动销与触发复算'!$T$4:$T$23,\"触发\")",exp),fmt=NUM2); put(ws,i,3,unit)
put(ws,51,1,"口径B：可执行退出（11个SKU，剔除补全暂缓）",bold=True); ws.merge_cells("A51:C51")
for j,h in enumerate(["指标","金额/数量","说明"],1): put(ws,52,j,h,bold=True,fill=HDR)
put(ws,53,1,"可执行SKU数",bold=True); put(ws,53,2,("=SUM('SKU逐项评审'!$AU$4:$AU$23)",EXE_N),fmt=INT); put(ws,53,3,"件")
sumB=[("退货处置量","W",CH_X["ret"],"件"),("翻新处置量","X",CH_X["ref"],"件"),("清仓处置量","Y",CH_X["clr"],"件"),("报废处置量","Z",CH_X["scr"],"件")]
for i,(lab,col,exp,unit) in enumerate(sumB,54):
    put(ws,i,1,lab); put(ws,i,2,(f"=SUMIFS('SKU逐项评审'!${col}$4:${col}$23,'SKU逐项评审'!$AU$4:$AU$23,1)",exp),fmt=INT); put(ws,i,3,unit)
put(ws,58,1,"处置量合计",bold=True); put(ws,58,2,("=SUM(B54:B57)",SELL_X),fmt=INT,bold=True); put(ws,58,3,"件")
put(ws,59,1,"处置对象可售库存",bold=True); put(ws,59,2,("=SUMIFS('SKU逐项评审'!$G$4:$G$23,'SKU逐项评审'!$AU$4:$AU$23,1)",SELL_X),fmt=INT,bold=True); put(ws,59,3,"件")
sumB2=[("回收合计","AF",REC_X,"元"),("账面成本合计","AG",BOOK_X,"元"),("净损益","AH",NET_X,"元"),("报废损失","AE",SCR_X,"元"),("超龄库存成本","AS",AGED_X,"元")]
for i,(lab,col,exp,unit) in enumerate(sumB2,60):
    put(ws,i,1,lab); put(ws,i,2,(f"=SUMIFS('SKU逐项评审'!${col}$4:${col}$23,'SKU逐项评审'!$AU$4:$AU$23,1)",exp),fmt=NUM2); put(ws,i,3,unit)
put(ws,66,1,"五、勾稽校验",bold=True); ws.merge_cells("A66:F66")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,67,j,h,bold=True,fill=HDR)
checks=[
 ("结论分布合计","=SUM(B5:B11)",20,20,"七类结论合计=20"),
 ("触发+未触发合计","=B16+B17",20,20,"触发12+未触发8=20"),
 ("去化档位合计","=SUM(B21:B24)",20,20,"四档合计=20"),
 ("审批层级合计","=SUM(B28:B32)",20,20,"五层级合计=20"),
 ("处置量=可售库存（触发）","=B43",SELL_T,("=B44",SELL_T),"四渠道量合计=处置对象可售库存"),
 ("回收-成本=净损益（触发）","=ROUND(B45-B46,2)",NET_T,("=B47",NET_T),"金额勾稽"),
 ("处置量=可售库存（可执行）","=B58",SELL_X,("=B59",SELL_X),"四渠道量合计=处置对象可售库存"),
 ("回收-成本=净损益（可执行）","=ROUND(B60-B61,2)",NET_X,("=B62",NET_X),"金额勾稽"),
 ("报废损失合计（触发）","=B48",SCR_T,SCR_T,"报废量×成本价"),
 ("超龄成本合计（触发）","=B49",AGED_T,AGED_T,"超龄量×成本价"),
 ("净损益合计（触发）","=B47",NET_T,NET_T,"回收-成本"),
 ("时间表压线数","=B34",FLAG_N,FLAG_N,"审批完成日晚于截止日"),
]
for i,(name,lf,lv,right,note) in enumerate(checks,68):
    put(ws,i,1,name); put(ws,i,2,(lf,lv),fmt=NUM2); put(ws,i,3,right,fmt=NUM2)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0),fmt=NUM2)
    put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过"))
    put(ws,i,6,note)
ws.cell(81,1,"勾稽说明").font=NF; ws.merge_cells("A81:F81")
ws.cell(82,1,"口径A覆盖全部触发SKU（含补全暂缓的预案测算）；口径B仅覆盖可执行退出SKU；金额单位人民币元，勾稽差=0。")
ws.merge_cells("A82:F82"); ws.cell(82,1).font=NF
autowidth(ws,[30,14,14,44,14,60]); wrap_all(ws,1)

# Sheet 7: 评审说明（规则 + 源数据快照）
ws=wb.create_sheet("评审说明")
ws.cell(1,1,f"{ENTITY} · 评审说明与源数据快照").font=TF; ws.merge_cells("A1:T1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("评审基准日","2026-12-31；动销统计窗口90天=2026-10-03至2026-12-31，首尾日均计入"),
 ("触发条件","F1超龄占比≥50%、F2近90天零动销、F3去化周期>180天，任一成立即触发"),
 ("去化周期","测算口径：可售库存÷（近90天销量÷90）；零动销记99999天表示无法自然去化"),
 ("去化档位","≤90天自然去化；(90,180]天促销去化；(180,365]天主动处置；>365天无法自然去化"),
 ("超龄口径","库龄>360天为超龄库存；处置顺序退货→翻新→清仓→报废"),
 ("渠道费率","退货按成本价回收；翻新回收=成本×60%；清仓回收=现售价×40%；报废按成本全额损失"),
 ("处置判定","单一渠道处置量≥可售库存60%判该渠道处置，否则判混合处置"),
 ("审批基数","可售库存×成本价；≤50000元L1、≤200000元L2、>200000元L3"),
 ("时间表","提交2027-02-15；SLA L1=10/L2=20/L3=30天；审批须于2027-03-10前完成；执行截止2027-03-31"),
 ("统计","百分比格式0.000000%；所有计数与金额勾稽差为0"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(15,1,"SKU源数据快照（附件02/03/04合并只读镜像）").font=TF; ws.merge_cells("A15:T15")
snap_headers=["SKU编号","SKU名称","品类","首次上架日","最近动销日","近90天销量","可售库存","在途库存","单位成本价","现售价","库龄≤90天","库龄91-180天","库龄181-270天","库龄271-360天","库龄>360天","供应商可退上限","翻新产能上限","清仓渠道容量","退货窗口状态","数据缺口标记"]
for j,h in enumerate(snap_headers,1): put(ws,16,j,h,bold=True,fill=HDR)
snap_fmts={4:"yyyy-mm-dd",5:"yyyy-mm-dd",6:INT,7:INT,8:INT,9:NUM2,10:NUM2,11:INT,12:INT,13:INT,14:INT,15:INT,16:INT,17:INT,18:INT}
for idx,s in enumerate(SVALUES):
    row=idx+17
    vals=[s["id"],s["name"],s["cat"],s["listed"],s["last_sale"],s["q90"],s["sellable"],s["in_transit"],s["cost"],s["price"],s["u90"],s["b2"],s["b3"],s["b4"],s["gt360"],s["ret_cap"],s["ref_cap"],s["clr_cap"],s["rwin"],s["datagap"]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=snap_fmts.get(j))
ws.cell(38,1,"渠道费率与审批阈值快照").font=TF; ws.merge_cells("A38:F38")
for j,h in enumerate(["参数","数值","口径"],1): put(ws,39,j,h,bold=True,fill=HDR)
for i,(a,b,c) in enumerate([("清仓回收折扣率",CLEAR_RATE,"清仓回收=清仓量×现售价×40%"),("翻新残值回收率",REFURB_RATE,"翻新回收=翻新量×成本×60%"),("处置主导占比阈值",SHARE_DOMINANT,"单一渠道量≥可售库存60%判该渠道"),("审批L1基数上限",APPR_L1,"≤50000元"),("审批L2基数上限",APPR_L2,"≤200000元"),("去化周期触发阈值",DEP_TRIGGER_DAYS,"去化周期>180天触发F3"),("超龄占比触发阈值",AGED_RATIO_MIN,"超龄占比≥50%触发F1")],40):
    put(ws,i,1,a); put(ws,i,2,b,fmt='0.00' if isinstance(b,float) and b<1 else INT); put(ws,i,3,c)
autowidth(ws,[22,64,12,13,13,12,12,12,12,10,11,11,11,11,13,13,12,12,12,20]); wrap_all(ws,1)

# Save and independent readback validation.
name="长尾滞销SKU退出评审报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
    if got is None and isinstance(exp,str): got=""
    ok=(got == exp) if isinstance(exp,str) else (got is not None and abs(float(got)-float(exp)) < 1e-8)
    if not ok: errors.append((s,coord,exp,got))
assert not errors,errors[:10]
# Recompute final results from read-back fields.
detail=wv["SKU逐项评审"]
for idx,s in enumerate(SVALUES,4):
    trig=wv["动销与触发复算"].cell(idx,20).value
    dgap=detail.cell(idx,20).value
    channel=detail.cell(idx,36).value
    expected="继续销售" if trig=="未触发" else "数据补全-暂缓" if dgap else ("退出-混合处置" if channel=="混合" else f"退出-{channel}处置")
    assert expected == detail.cell(idx,37).value,(idx,expected,detail.cell(idx,37).value)
assert sum(wv["批次汇总"].cell(r,2).value for r in range(5,12)) == 20
assert all(wv["处置拆分勾稽"].cell(r,7).value == 0 for r in range(4,24))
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
ids_text={s:"、".join(x["id"] for x in SVALUES if x["result"]==s) for s in RESULT_ORDER}
TRIG_IDS="、".join(s["id"] for s in TRIG_LIST)
DEP_MIN_EXC = min(s["dep"] for s in TRIG_LIST if s["dep"]<ZERO_DEP)
DEP_MAX_EXC = max(s["dep"] for s in TRIG_LIST if s["dep"]<ZERO_DEP)
RESULT_PCT={s:pct6(D(CNT[s])/D(len(SVALUES))) for s in RESULT_ORDER}
SCR_SKUS="、".join(s["id"] for s in SVALUES if s["result"]=="退出-报废处置")
TODAY=date.today().isoformat()

stats_core={
 "sku_total":len(SVALUES),"window_days":WINDOW_DAYS,"review_date":REVIEW.isoformat(),
 "submit_date":SUBMIT.isoformat(),"approve_cutoff":APPROVE_CUTOFF.isoformat(),"exec_deadline":EXEC_DEADLINE.isoformat(),
 "trigger_count":TRIG_N,"non_trigger_count":len(SVALUES)-TRIG_N,"trigger_ids":TRIG_IDS.split("、"),
 "f1_hit_count":F1N,"f2_hit_count":F2N,"f3_hit_count":F3N,"trigger_hit_total":F1N+F2N+F3N,
 "trigger_hit_count_dist":{str(k):sum(1 for s in SVALUES if s["tricount"]==k) for k in sorted(set(s["tricount"] for s in SVALUES),reverse=True)},
 "dep_band_counts":{k:BAND_CNT[k] for k in ("自然去化","促销去化","主动处置","无法自然去化")},
 "dep_min_triggered":DEP_MIN_EXC,"dep_max_triggered":DEP_MAX_EXC,"dep_sentinel_zero_sales":ZERO_DEP,
 "result_counts":{s:CNT[s] for s in RESULT_ORDER},"result_ids":{s:ids_text[s].split("、") if ids_text[s] else [] for s in RESULT_ORDER},
 "result_pct6":RESULT_PCT,"executable_exit_count":EXE_N,"timetable_flag_count":FLAG_N,
 "timetable_flag_ids":[s["id"] for s in SVALUES if s["tflag"]],
 "approval_counts":{k:APPR_CNT[k] for k in ("L1-商品部经理","L2-品类总监会签","L3-商品委员会","不适用","待补全")},
 "sellable_total":SELL_ALL,"sellable_triggered_total":SELL_T,"sellable_executable_total":SELL_X,
 "channel_qty_triggered":CH_T,"channel_qty_executable":CH_X,
 "recovery_total_triggered":REC_T,"book_cost_total_triggered":BOOK_T,"net_pnl_total_triggered":NET_T,
 "scrap_loss_total_triggered":SCR_T,"aged_cost_total_triggered":AGED_T,"aged_qty_total_triggered":AGEDQ_T,
 "recovery_total_executable":REC_X,"book_cost_total_executable":BOOK_X,"net_pnl_total_executable":NET_X,
 "scrap_loss_total_executable":SCR_X,"aged_cost_total_executable":AGED_X,"aged_qty_total_executable":AGEDQ_X,
 "recovery_total_all":REC_ALL,"book_cost_total_all":BOOK_ALL,"net_pnl_total_all":NET_ALL,
 "scrap_loss_total_all":SCR_ALL,"aged_cost_total_all":AGED_ALL,
 "aged_ratio_boundary":["S-12","S-13"],"clr_share_boundary":["S-16"],"dep_boundary":["S-05"],
 "approval_boundary":["S-16","S-17","S-19"],
}
CLOSURE_DIFFS={
 "result_count":sum(CNT.values())-len(SVALUES),
 "trigger_split":TRIG_N+(len(SVALUES)-TRIG_N)-len(SVALUES),
 "aging_sum":sum(abs(s["u90"]+s["b2"]+s["b3"]+s["b4"]+s["gt360"]-s["sellable"]) for s in SVALUES),
 "channel_closure_triggered":CH_T["ret"]+CH_T["ref"]+CH_T["clr"]+CH_T["scr"]-SELL_T,
 "channel_closure_executable":CH_X["ret"]+CH_X["ref"]+CH_X["clr"]+CH_X["scr"]-SELL_X,
 "money_bridge_triggered":float(REC_T-BOOK_T-NET_T),
 "money_bridge_executable":float(REC_X-BOOK_X-NET_X),
 "band_distribution":sum(BAND_CNT.values())-len(SVALUES),
 "approval_distribution":sum(APPR_CNT.values())-len(SVALUES),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

skill_desc="商品生命周期管理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品引入、成长、成熟、衰退与退出各阶段的评估、监控与处置决策。"
roles="商品经理、生命周期运营专员、商品委员会成员、供应链计划专员、库存运营专员、财务BP"
ability_options="退出触发条件识别 ||| 去化周期测算与处置判定 ||| 超龄库存拆分处置 ||| 审批层级与时间表输出"

prompt=f"""你是{ENTITY}商品经理。2026年末季末长尾滞销SKU退出评审，评审基准日为2026-12-31，需对20个SKU完成退出触发识别、去化周期测算、超龄库存拆分处置判定、审批层级与执行时间表输出，形成《长尾滞销SKU退出评审报告.xlsx》，供商品委员会、品类运营与供应链计划会签使用。

现提供：附件01退出评审任务书与规则；附件02 SKU主数据与动销台账（20个SKU，含上架日、最近动销日、近90天销量、可售/在途库存）；附件03库存库龄与成本台账（五段库龄、成本价、现售价）；附件04渠道能力与退货窗口台账（退货/翻新/清仓能力上限、退货窗口状态、数据缺口标记）；附件05评审边界判例与统计口径。

请完成：①按三条触发条件识别退出评审对象：F1超龄占比≥50%、F2近90天零动销、F3去化周期>180天，任一成立即触发；②按可售库存÷（近90天销量÷90）测算去化周期并划分自然去化/促销去化/主动处置/无法自然去化四档；③对可售库存按退货→翻新→清仓→报废顺序拆分处置，退货限库龄≤270天且窗口有效，翻新回收=成本×60%，清仓回收=现售价×40%，报废按成本全额损失，处置量必须与可售库存闭合；④按单一渠道处置量≥可售库存60%判定处置类型，否则判混合处置，数据缺口判补全暂缓；⑤按可售库存×成本价确定审批层级（≤50000元L1、≤200000元L2、>200000元L3），输出SLA、审批完成日、执行截止日与时间表压线标记；⑥输出逐SKU结论、触发命中项、去化周期、四渠道量与金额、审批层级、时间表，并完成计数、库存量、金额与结论分布勾稽。

注意：本题只做长尾滞销SKU退出评审与处置预案，不执行实际退货、清仓或报废操作，也不做渠道清库排期与退出归档（属同波其他题范围）。所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；20个SKU、处置量合计=可售库存合计、所有勾稽差必须为0，所有数字须可由附件01~05独立复算。"""

golden=f"""《长尾滞销SKU退出评审报告》目标结论
（{ENTITY} · 2026年末长尾滞销SKU退出评审 · 基准日2026-12-31）

一、总体结论
20个SKU完成评审，触发退出评审{TRIG_N}个、未触发继续销售{20-TRIG_N}个。最终结论为退出-退货处置{CNT["退出-退货处置"]}个、退出-清仓处置{CNT["退出-清仓处置"]}个、退出-报废处置{CNT["退出-报废处置"]}个、退出-混合处置{CNT["退出-混合处置"]}个、数据补全-暂缓{CNT["数据补全-暂缓"]}个、继续销售{CNT["继续销售"]}个；可执行退出{EXE_N}个。

二、触发条件识别
F1超龄占比≥50%命中{F1N}个（S-12/S-13/S-18，其中S-12、S-13恰为50.000000%临界）；F2零动销命中{F2N}个（S-12）；F3去化周期>180天命中{F3N}个。S-05去化周期恰为180.00天为临界不触发；S-18仅凭F1超龄占比51.428571%触发，为唯一非去化触发案例。

三、去化周期测算
日均动销=近90天销量÷90；去化周期=可售库存÷日均动销，零动销记99999天表示无法自然去化。档位分布：自然去化{BAND_CNT["自然去化"]}个、促销去化{BAND_CNT["促销去化"]}个、主动处置{BAND_CNT["主动处置"]}个、无法自然去化{BAND_CNT["无法自然去化"]}个。触发侧去化周期最小{DEP_MIN_T:.2f}天（S-18）、最大99999.00天（S-12零动销）。

四、超龄库存拆分处置
处置顺序为退货→翻新→清仓→报废。触发预案口径：退货{CH_T["ret"]}件、翻新{CH_T["ref"]}件、清仓{CH_T["clr"]}件、报废{CH_T["scr"]}件，处置量合计{SELL_T}件=触发可售库存，闭合差0；可执行口径合计{SELL_X}件。S-16清仓占比恰为60.000000%为临界判清仓处置。

五、金额与审批
触发预案口径：回收合计{REC_T:.2f}元、账面成本{BOOK_T:.2f}元、净损益{NET_T:.2f}元、报废损失{SCR_T:.2f}元、超龄库存成本{AGED_T:.2f}元，勾稽差0；可执行口径净损益{NET_X:.2f}元。审批分布：L1×{APPR_CNT["L1-商品部经理"]}、L2×{APPR_CNT["L2-品类总监会签"]}、L3×{APPR_CNT["L3-商品委员会"]}、不适用{APPR_CNT["不适用"]}、待补全{APPR_CNT["待补全"]}。S-16账面成本52500.00元压线入L2、S-17为197600.00元贴线L2、S-19为210000.00元越线入L3且时间表压线（审批完成日2027-03-17晚于截止2027-03-10）。

六、交付要求
交付物须保留20个SKU的触发命中、去化周期、四渠道量与金额、最终结论、审批层级、时间表与压线标记，以及源数据快照；校验表须闭合20个SKU、处置量=可售库存、金额勾稽差与结论分布，所有勾稽差为0。"""

steps=[
 "锁定口径：评审基准日2026-12-31，动销窗口90天；触发条件、去化档位、拆分顺序、费率、审批阈值与时间表SLA以附件01为准。",
 "复算动销与触发：计算上架天数、零动销天数、日均动销与去化周期；逐项判定F1超龄占比、F2零动销、F3去化超限并汇总触发项数。",
 "拆分超龄与处置：按退货→翻新→清仓→报废顺序分配可售库存，核对处置量闭合；测算退货/翻新/清仓回收与报废损失。",
 "判定处置类型：单一渠道量≥可售库存60%判该渠道，否则混合；数据缺口判补全暂缓，未触发判继续销售。",
 "定审批与时间表：按账面成本分L1/L2/L3，匹配SLA与审批完成日，标记时间表压线。",
 "编制报告与闭合：输出逐SKU全字段与批次汇总；复核20个SKU、处置量=可售库存、金额勾稽差与结论分布均闭合。",
]

rubrics=[
 ["退出触发条件识别完整且临界判例正确",f"20个SKU均须判定F1超龄占比≥50%、F2近90天零动销、F3去化周期>180天；触发{TRIG_N}个、未触发{20-TRIG_N}个；S-05去化周期恰180.00天为临界不触发，S-12零动销且超龄占比恰50%双命中，S-18仅凭F1触发","触发识别是退出评审入口，漏判或误判会改变后续处置与审批范围","附件01触发规则、附件05边界判例、交付物动销与触发复算/SKU逐项评审",f"F1命中{F1N}、F2命中{F2N}、F3命中{F3N}；触发{TRIG_N}个，容差±0","允许调整判定列顺序或合并命中项展示，但三条件、命中数与临界判例不得改变","只按库龄或只按销量单条件筛选、把S-05临界值判触发或漏算S-18的F1命中——触发识别错误"],
 ["去化周期测算口径与四档划分正确",f"日均动销=近90天销量÷90；去化周期=可售库存÷日均动销，零动销记99999天表示无法自然去化；档位≤90天自然去化、(90,180]天促销去化、(180,365]天主动处置、>365天无法自然去化；分布自然{BAND_CNT['自然去化']}/促销{BAND_CNT['促销去化']}/主动{BAND_CNT['主动处置']}/无法{BAND_CNT['无法自然去化']}","去化周期决定SKU能否自然去化，是处置判定的核心测算","附件01去化规则、交付物动销与触发复算",f"自然去化{BAND_CNT['自然去化']}、促销去化{BAND_CNT['促销去化']}、主动处置{BAND_CNT['主动处置']}、无法自然去化{BAND_CNT['无法自然去化']}；S-09为360.00天属主动处置档，容差±0.01天","允许保留2位小数展示，但计算口径与档位边界不得改变","用月度销量折算、把零动销当0天或档位边界含混——测算错误"],
 ["超龄库存四渠道拆分顺序与量闭合正确",f"超龄库存=库龄>360天；处置顺序退货（库龄≤270天且窗口有效，量≤可退上限）→翻新（≤翻新上限，回收成本×60%）→清仓（≤清仓容量，回收=现售价×40%）→报废（剩余按成本损失）；处置量合计=可售库存{SELL_ALL}，闭合差0","拆分顺序决定回收与损失归属，顺序颠倒会改变报废损失与审批基数","附件03库龄台账、附件04渠道能力、交付物SKU逐项评审/处置拆分勾稽",f"触发口径退货{CH_T['ret']}/翻新{CH_T['ref']}/清仓{CH_T['clr']}/报废{CH_T['scr']}件，合计{SELL_T}件=可售库存{SELL_T}件，容差±0","允许调整列顺序，但四渠道定义、顺序与闭合要求不得改变","跳过退货直接报废、清仓量超过渠道容量或处置量不等于可售库存——拆分错误"],
 ["处置判定与最终结论分布互斥闭合",f"未触发=继续销售；触发且数据缺口=数据补全-暂缓；否则按单一渠道处置量≥可售库存60%判该渠道处置、否则混合处置；分布：继续销售{CNT['继续销售']}、退货{CNT['退出-退货处置']}、清仓{CNT['退出-清仓处置']}、报废{CNT['退出-报废处置']}、混合{CNT['退出-混合处置']}、翻新{CNT['退出-翻新处置']}、暂缓{CNT['数据补全-暂缓']}，合计20","结论分布是评审输出的核心结论，必须互斥且可追溯到判定规则","附件01处置判定规则、交付物SKU逐项评审/批次汇总",f"S-16清仓占比恰60%临界判清仓处置；S-20数据缺口判补全暂缓；合计20，容差±0","允许合并展示处置类，但每个SKU的结论与判定路径必须可追溯","按主观印象定结论、混合处置占比判错或把暂缓计入可执行——判定错误"],
 ["处置金额测算与勾稽闭合正确",f"退货回收=退货量×成本价；翻新回收=翻新量×成本×60%；清仓回收=清仓量×现售价×40%；报废损失=报废量×成本价；账面成本=可售库存×成本价；净损益=回收合计-账面成本；触发口径回收{REC_T:.2f}元、成本{BOOK_T:.2f}元、净损益{NET_T:.2f}元、报废损失{SCR_T:.2f}元，勾稽差0","金额直接影响报废损失与财务审批，必须Decimal两位小数且勾稽闭合","附件03成本售价、附件04费率、交付物处置拆分勾稽/批次汇总",f"金额容差±0.01元；回收-成本-净损益=0；可执行口径净损益{NET_X:.2f}元","允许增列账龄或渠道维度分析，但金额口径与勾稽关系不得改变","清仓按成本价回收、翻新按全额回收或勾稽差非零——金额错误"],
 ["审批层级按账面成本阈值判定且压线判例正确",f"审批基数=可售库存×成本价；≤{APPR_L1}元L1商品部经理、≤{APPR_L2}元L2品类总监会签、>{APPR_L2}元L3商品委员会；S-16基数52500.00元压线入L2、S-17为197600.00元贴线L2、S-19为210000.00元越线入L3；分布L1×{APPR_CNT['L1-商品部经理']}/L2×{APPR_CNT['L2-品类总监会签']}/L3×{APPR_CNT['L3-商品委员会']}/不适用{APPR_CNT['不适用']}/待补全{APPR_CNT['待补全']}","审批层级决定签批链与时限，压线判例是评审难点","附件01审批规则、交付物SKU逐项评审/审批与时间表",f"L1={APPR_CNT['L1-商品部经理']}、L2={APPR_CNT['L2-品类总监会签']}、L3={APPR_CNT['L3-商品委员会']}，容差±0","允许以金额区间表述层级，但阈值与归属不得改变","按结论类型而非金额定级、把S-19判L2或漏掉待补全单列——层级错误"],
 ["审批时间表SLA与压线标记正确",f"方案提交日2027-02-15；SLA：L1=10天、L2=20天、L3=30天；审批完成须不晚于2027-03-10，执行截止2027-03-31；S-19审批完成日2027-03-17压线标记=1，其余为0","时间表把审批层级转化为可执行排期，压线标记提示需加急","附件01时间表规则、交付物审批与时间表/SKU逐项评审",f"压线SKU数={FLAG_N}（S-19）；审批完成日与截止日计算容差±0天","允许调整排期展示形式，但提交日、SLA、截止日与压线判定不得改变","用工作日口径、漏算SLA或不标记压线——时间表错误"],
 ["统计闭合、舍入与精度正确",f"20个SKU结论分布合计20；触发{TRIG_N}+未触发{20-TRIG_N}=20；处置量合计=可售库存{SELL_ALL}；金额勾稽差=0；金额Decimal+ROUND_HALF_UP两位、百分比0.000000%","审计底稿必须可复算，勾稽差与精度直接影响可信度","附件05统计口径、交付物批次汇总/处置拆分勾稽",f"占比合计100.000000%；净损益{NET_T:.2f}元、报废损失{SCR_T:.2f}元，勾稽差0.00","允许增加校验项，但不得改变分母、精度或互斥分类","百分比2位小数、银行家舍入、类别重叠或勾稽差非零——统计错误"],
 ["报告可追溯性与边界判例说明完整","交付物须含逐SKU触发命中、去化周期、四渠道量与金额、最终结论、审批层级、时间表与压线标记，以及源数据快照；S-05去化临界、S-12/S-13超龄50%临界、S-16清仓60%临界、S-16/S-17/S-19审批压线四类判例须有明确记录","可追溯性是专家级交付底稿的基本要求","交付物全部工作表、附件01~05","四类判例各至少1处明确记录，容差±0","允许调整工作表结构，但每个结论须能回溯到附件输入","只有汇总无明细、判例无说明或数字无法由附件复算——追溯失败"],
 ["长尾SKU退出治理洞察与执行建议（加分项）",f"提出至少1条基于实算结果的治理建议，如优先处置报废损失{SCR_T:.2f}元的{SCR_SKUS}等SKU、为S-19配置L3加急通道、将超龄占比临界SKU纳入下批预警、或复盘零动销SKU的引入评审机制","加分项考察把评审底稿转化为治理决策的能力","交付物批次汇总、审批与时间表、评审结论总览","建议必须引用具体SKU、件数、金额或比例，不得为空泛表述","允许其他等价洞察，如按优先级分层推进或复盘退货窗口管理","只复述结论、无数据支撑，或建议绕过审批直接报废——不构成加分"],
]

spec={
 "tid":TID,"s2":"商品生命周期管理工作流","s3":"制定商品退出方案","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3],
 "qualification":"8年母婴商品生命周期管理与库存运营经验，主导过长尾SKU退出评审与超龄库存处置；熟悉退出触发条件识别、去化周期测算、库龄拆分处置（退货/翻新/清仓/报废）、分级审批与执行时间表编排；能够把SKU级动销、库龄与渠道能力台账转化为可审计、可复算、可执行的退出评审报告。",
 "prompt":prompt,
 "attach_list":"附件01_退出评审任务书与规则.xlsx；附件02_SKU主数据与动销台账.xlsx；附件03_库存库龄与成本台账.xlsx；附件04_渠道能力与退货窗口台账.xlsx；附件05_评审边界判例与统计口径.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为长尾SKU退出评审不是单表状态检查。附件01固化触发条件、去化档位、拆分顺序、费率、审批阈值与时间表SLA；附件02提供20个SKU的上架日、最近动销日、近90天销量与可售/在途库存；附件03提供五段库龄、成本价与现售价；附件04提供退货/翻新/清仓能力上限、退货窗口状态与数据缺口标记；附件05提供边界判例规则与统计闭合口径。缺任一附件，触发判定、去化测算、四渠道拆分、审批定级或金额勾稽均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"长尾滞销SKU退出评审报告.xlsx（deliverables/，7个工作表：评审结论总览/动销与触发复算/SKU逐项评审/处置拆分勾稽/审批与时间表/批次汇总/评审说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含7张工作表：总览给出基准日、阈值、结论与金额风险数字；动销与触发复算保留20个SKU的上架/零动销天数、去化周期、档位与F1/F2/F3命中；SKU逐项评审保留20个SKU×全字段判定、四渠道量与金额、最终结论、审批层级与时间表；处置拆分勾稽桥接分项、合计与净损益；审批与时间表给出SLA、完成日与压线标记；批次汇总闭合结论分布、触发统计、审批分布与两种口径金额；说明表保存源数据快照与规则。该底稿是商品委员会审批与执行排期的依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"商品经理"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="退出触发条件识别 \\|\\|\\| 去化周期测算与处置判定 \\|\\|\\| 超龄库存拆分处置 \\|\\|\\| 审批层级与时间表输出 [4/4]"
task_md=f'''---
title: 制定商品退出方案 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 制定商品退出方案 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 商品生命周期管理工作流 |
| 三级Skill | 制定商品退出方案 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 2026年末长尾滞销SKU批量退出评审。评审基准日为2026-12-31，对象是20个SKU。任务链路为三条件触发识别→去化周期测算与四档划分→超龄库存四渠道拆分处置→处置类型判定→分级审批与时间表输出→批次汇总与勾稽闭合。

## 与同波其他题区隔

- 本题是**长尾滞销单品退出评审**（P1 组一变体A，4项能力：触发识别/去化测算/超龄拆分/审批时间表），与同 s3 的 T2 季末批量评审题（变体B，5项能力含渠道清库安排与退出归档）在 meta 与场景双重区隔。
- 本题只做**退出评审与处置预案**：不执行实际退货、清仓、报废操作，不做渠道清库排期，不做退出归档与风险预案（属变体B范围）。
- 核心证据是三条触发条件、90天动销窗口、五段库龄、四渠道拆分费率、审批金额阈值与时间表SLA。
- 结论分布为继续销售/退货/清仓/报废/混合/翻新/补全暂缓七类互斥分类。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一契约（变体A，原参考包曾带 `[5/5]` 异常后缀，现按 4 项实际能力归一为 `[4/4]`）；`ability_pick=[0,1,2,3]`（4项全选）。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- SKU：20个；触发{TRIG_N}个、未触发{20-TRIG_N}个；可执行退出{EXE_N}个。
- 触发命中：F1超龄占比{F1N}、F2零动销{F2N}、F3去化超限{F3N}；S-05去化恰180.00天临界不触发，S-12/S-13超龄占比恰50%临界命中，S-18仅凭F1触发。
- 去化档位：自然{BAND_CNT["自然去化"]}、促销{BAND_CNT["促销去化"]}、主动{BAND_CNT["主动处置"]}、无法{BAND_CNT["无法自然去化"]}；触发侧去化周期最小{DEP_MIN_EXC:.2f}天。
- 处置量（触发口径）：退货{CH_T["ret"]}/翻新{CH_T["ref"]}/清仓{CH_T["clr"]}/报废{CH_T["scr"]}件，合计{SELL_T}件=可售库存，闭合差0。
- 金额（触发口径）：回收{REC_T:.2f}元、账面成本{BOOK_T:.2f}元、净损益{NET_T:.2f}元、报废损失{SCR_T:.2f}元、超龄成本{AGED_T:.2f}元。
- 结论分布：继续{CNT["继续销售"]}、退货{CNT["退出-退货处置"]}、清仓{CNT["退出-清仓处置"]}、报废{CNT["退出-报废处置"]}、混合{CNT["退出-混合处置"]}、暂缓{CNT["数据补全-暂缓"]}，合计{sum(CNT.values())}。
- 审批：L1×{APPR_CNT["L1-商品部经理"]}、L2×{APPR_CNT["L2-品类总监会签"]}、L3×{APPR_CNT["L3-商品委员会"]}、不适用{APPR_CNT["不适用"]}、待补全{APPR_CNT["待补全"]}；S-19压线（完成日2027-03-17>截止2027-03-10）。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_退出评审任务书与规则.xlsx、附件02_SKU主数据与动销台账.xlsx、附件03_库存库龄与成本台账.xlsx、附件04_渠道能力与退货窗口台账.xlsx、附件05_评审边界判例与统计口径.xlsx
- `deliverables/`（1）：长尾滞销SKU退出评审报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 制定商品退出方案 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 制定商品退出方案

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 商品生命周期管理工作流 |
| 三级Skill | 制定商品退出方案 |
| 场景 | 长尾滞销SKU季末退出评审：触发识别+去化测算+超龄拆分+审批时间表 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：退出触发条件识别、去化周期测算与处置判定、超龄库存拆分处置、审批层级与时间表输出（P1 组一变体A，原参考包曾带 `[5/5]` 后缀，现按 4 项实际能力归一为 `[4/4]`，平台领取时选项为准）。
- ability_pick=[0,1,2,3]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 评审基准日：2026-12-31；动销窗口：近90天（2026-10-03至2026-12-31）。
- 对象：20个SKU；触发条件F1超龄占比≥50%、F2零动销、F3去化周期>180天。
- 去化周期=可售库存÷（近90天销量÷90）；零动销记99999天；档位≤90/≤180/≤365/>365。
- 处置顺序：退货（库龄≤270且窗口有效）→翻新（成本×60%）→清仓（现售价×40%）→报废（成本全损）。
- 处置判定：单一渠道量≥可售库存60%判该渠道，否则混合；数据缺口判补全暂缓。
- 审批：基数=可售库存×成本价；≤50000元L1、≤200000元L2、>200000元L3；SLA 10/20/30天。
- 时间表：提交2027-02-15；审批完成截止2027-03-10；执行截止2027-03-31；压线标记。

## 与同波题目的实质区隔

本题是「制定商品退出方案」P1 组一变体A（4项能力），场景为长尾滞销单品退出评审。与同 s3 的 T2 季末批量评审题（变体B，5项能力含渠道清库安排与退出归档）在 meta 组与场景双重区隔：本题能力面止于触发识别、去化测算、超龄拆分与审批时间表，不含渠道清库排期与退出归档；T2 则覆盖季末批量评审的阶段判定、清算测算、渠道清库与归档风险预案。与设定商品阶段目标组（T3/T4）能力面完全不同。

## 关键数字（stats.json实算）

- 结论：继续销售{CNT["继续销售"]}、退出-退货处置{CNT["退出-退货处置"]}、退出-清仓处置{CNT["退出-清仓处置"]}、退出-报废处置{CNT["退出-报废处置"]}、退出-混合处置{CNT["退出-混合处置"]}、退出-翻新处置{CNT["退出-翻新处置"]}、数据补全-暂缓{CNT["数据补全-暂缓"]}；合计{sum(CNT.values())}，闭合差{CLOSURE_DIFFS["result_count"]}。
- 判例：继续={ids_text["继续销售"]}；退货={ids_text["退出-退货处置"]}；清仓={ids_text["退出-清仓处置"]}；报废={ids_text["退出-报废处置"]}；混合={ids_text["退出-混合处置"]}；暂缓={ids_text["数据补全-暂缓"]}。
- 触发：{TRIG_N}个触发、{20-TRIG_N}个未触发；F1={F1N}、F2={F2N}、F3={F3N}；S-05去化恰180.00天临界不触发，S-12/S-13超龄占比恰50%临界命中，S-18仅凭F1触发。
- 去化档位：自然{BAND_CNT["自然去化"]}、促销{BAND_CNT["促销去化"]}、主动{BAND_CNT["主动处置"]}、无法{BAND_CNT["无法自然去化"]}；触发侧去化周期最小{DEP_MIN_EXC:.2f}天、最大99999.00天（S-12零动销）。
- 处置量：触发口径退货{CH_T["ret"]}/翻新{CH_T["ref"]}/清仓{CH_T["clr"]}/报废{CH_T["scr"]}件，合计{SELL_T}件=可售库存{SELL_T}件；可执行口径合计{SELL_X}件。
- 金额：触发口径回收{REC_T:.2f}元、账面成本{BOOK_T:.2f}元、净损益{NET_T:.2f}元、报废损失{SCR_T:.2f}元、超龄成本{AGED_T:.2f}元；可执行口径净损益{NET_X:.2f}元、报废损失{SCR_X:.2f}元。
- 审批：L1={APPR_CNT["L1-商品部经理"]}、L2={APPR_CNT["L2-品类总监会签"]}、L3={APPR_CNT["L3-商品委员会"]}、不适用{APPR_CNT["不适用"]}、待补全{APPR_CNT["待补全"]}；S-16基数52500.00元、S-17为197600.00元、S-19为210000.00元；压线SKU={"、".join(s["id"] for s in SVALUES if s["tflag"])}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_退出评审任务书与规则.xlsx、附件02_SKU主数据与动销台账.xlsx、附件03_库存库龄与成本台账.xlsx、附件04_渠道能力与退货窗口台账.xlsx、附件05_评审边界判例与统计口径.xlsx
- deliverables/：长尾滞销SKU退出评审报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"review_date":REVIEW.isoformat(),"window_days":WINDOW_DAYS,
 "submit_date":SUBMIT.isoformat(),"approve_cutoff":APPROVE_CUTOFF.isoformat(),"exec_deadline":EXEC_DEADLINE.isoformat(),
 "aged_ratio_threshold":AGED_RATIO_MIN,"dep_trigger_days":DEP_TRIGGER_DAYS,"dep_band_edges":DEP_BAND_EDGES,
 "clear_rate":CLEAR_RATE,"refurb_rate":REFURB_RATE,"share_dominant":SHARE_DOMINANT,
 "approval_l1":APPR_L1,"approval_l2":APPR_L2,"sla_days":SLA_DAYS,
 "sku_summary":{s["id"]:dict(name=s["name"],cat=s["cat"],q90=s["q90"],sellable=s["sellable"],dep=round(s["dep"],4),band=s["band"],f1=s["f1"],f2=s["f2"],f3=s["f3"],tricount=s["tricount"],ret=s["ret"],ref=s["ref"],clr=s["clr"],scr=s["scr"],channel=s["channel"],result=s["result"],book=s["book"],net=s["net"],level=s["level"],sla=s["sla"],due=s["due"].isoformat() if s["due"] else None,tflag=s["tflag"]) for s in SVALUES},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","results":stats["result_counts"],"trigger_count":TRIG_N,"net_pnl_triggered":stats["net_pnl_total_triggered"],"scrap_loss_triggered":stats["scrap_loss_total_triggered"]},ensure_ascii=False))
