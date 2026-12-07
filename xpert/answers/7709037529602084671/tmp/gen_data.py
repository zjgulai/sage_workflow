#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037529602084671 Q4季末衰退期SKU批量退出评审。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP, ROUND_FLOOR
import math
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037529602084671"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
REVIEW = date(2026, 12, 26)
CLEAR_DEADLINE = date(2027, 1, 15)
ARCHIVE_DUE = date(2027, 1, 31)
EXIT_EFFECTIVE = date(2027, 2, 1)
CLEAR_DAYS = 20
ACCEL = Decimal("1.5")
Q4_DAYS = 87
AGE_NEW = 90
QOQ_GROWTH = Decimal("0.25")
QOQ_DECLINE = Decimal("-0.30")
INV_DAYS_DECLINE = Decimal("300")
RET_MIN = Decimal("0.60")
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"

# 渠道：code,name,日清能力(件/天),清库截止日,综合佣金率
CHANNELS = [
    ("ZINY","自营商城",8,"2027-01-10",D("0.03")),
    ("TM","天猫旗舰",14,"2027-01-15",D("0.08")),
    ("JD","京东自营",10,"2027-01-12",D("0.06")),
    ("DY","抖音直播",18,"2027-01-08",D("0.10")),
    ("LINE","线下门店",5,"2027-01-05",D("0.02")),
    ("FP","尾货分销",25,"2027-01-31",D("0.25")),
]
CHAN_ORDER = [c[0] for c in CHANNELS]
CHAN_NAME = {c[0]: c[1] for c in CHANNELS}
CHAN_CAP = {c[0]: c[2] for c in CHANNELS}
CHAN_DL = {c[0]: dt(c[3]) for c in CHANNELS}
CHAN_FEE = {c[0]: c[4] for c in CHANNELS}
CHAN_WIN = {c[0]: (CHAN_DL[c[0]] - REVIEW).days for c in CHANNELS}

# 渠道份额组合：profile -> {channel: share}
PROF = {
 "A":{"ZINY":D("0.25"),"TM":D("0.25"),"JD":D("0.20"),"DY":D("0.15"),"LINE":D("0.10"),"FP":D("0.05")},
 "B":{"ZINY":D("0.20"),"TM":D("0.30"),"JD":D("0.15"),"DY":D("0.20"),"LINE":D("0.10"),"FP":D("0.05")},
 "C":{"ZINY":D("0.15"),"TM":D("0.20"),"JD":D("0.15"),"DY":D("0.25"),"LINE":D("0.10"),"FP":D("0.15")},
 "D":{"ZINY":D("0.30"),"TM":D("0.20"),"JD":D("0.15"),"DY":D("0.10"),"LINE":D("0.15"),"FP":D("0.10")},
 "E":{"ZINY":D("0.10"),"TM":D("0.15"),"JD":D("0.10"),"DY":D("0.30"),"LINE":D("0.15"),"FP":D("0.20")},
}
def fee_rate(prof):
    return sum(PROF[prof][c] * CHAN_FEE[c] for c in CHAN_ORDER)
for p in PROF:
    assert sum(PROF[p].values()) == Decimal("1.00"), p

DOCS = ["A","B","C","D","E","F","G"]
DOC_NAME = {"A":"评审纪要","B":"库存盘点单","C":"清算方案书","D":"渠道通知回执",
            "E":"结算凭证","F":"数据快照","G":"风险预案"}
STAGE_ORDER = ["导入期","成长期","成熟期","衰退期"]
PLAN_ORDER = ["直接退出","限时清仓","工厂退货","残值清仓"]
FINAL_ORDER = ["退出执行","退出挂起","维持不退出"]

# SKU：id,name,cat,launch,q3,q4,stock,cost,list,price,ret,disc,prof
# ret=供应商退货比例, disc=清算折扣率(对标准售价)
SKUS = [
 ("SKU-2601","天丝棉安抚巾S码","安抚用品","2024-05-10",380,160,620,"16.80","36.80","33.80","0.85","0.50","B"),
 ("SKU-2602","纯棉连体衣初生款","连体衣","2024-08-22",290,88,480,"42.00","89.00","79.00","0.70","0.55","A"),
 ("SKU-2603","婴儿口水巾五联装","口水巾","2025-01-15",510,140,380,"9.90","24.90","22.90","0.40","0.45","C"),
 ("SKU-2604","有机棉袜子三双装","袜子","2023-11-02",650,210,60,"12.50","29.90","26.90","0.30","0.60","A"),
 ("SKU-2605","婴儿连体爬服加厚款","连体衣","2024-02-14",240,60,720,"38.00","79.00","69.00","0.90","0.40","D"),
 ("SKU-2606","婴儿摇铃布书套装","玩具","2023-06-18",180,45,540,"22.00","49.90","44.90","0.20","0.35","E"),
 ("SKU-2607","竹纤维口水巾加厚款","口水巾","2024-12-01",320,95,500,"8.50","19.90","17.90","0.50","0.66","B"),
 ("SKU-2608","婴儿学步鞋软底款","出行","2024-10-11",95,22,0,"55.00","129.00","119.00","1.00","0.70","A"),
 ("SKU-2609","婴儿爬行垫加厚款","家居","2024-06-05",280,70,480,"68.00","159.00","139.00","0.75","0.45","C"),
 ("SKU-2610","婴儿湿巾纯水款","湿巾","2025-05-12",890,260,340,"14.20","32.90","29.90","0.35","0.55","B"),
 ("SKU-2611","婴儿安抚巾云朵款","安抚用品","2024-09-08",200,140,610,"19.90","45.90","41.90","0.55","0.40","C"),
 ("SKU-2612","云朵绒连体衣新生款","连体衣","2026-10-05",0,35,400,"45.00","99.00","89.00","0.80","0.50","A"),
 ("SKU-2613","婴儿磨牙棒原味","喂养","2026-09-10",60,95,300,"6.50","15.90","14.90","0.90","0.60","B"),
 ("SKU-2614","婴儿背带裤薄款","服饰","2026-08-15",140,210,520,"33.00","69.00","62.00","0.85","0.55","C"),
 ("SKU-2615","婴儿袜子纯棉款","袜子","2025-10-20",480,500,800,"9.80","24.90","22.90","0.70","0.60","D"),
 ("SKU-2616","婴儿浴巾加大款","家居","2025-06-01",360,330,700,"28.00","59.00","52.00","0.75","0.55","A"),
 ("SKU-2617","婴儿围嘴防水款","喂养","2025-04-10",410,390,650,"11.50","26.90","24.90","0.65","0.58","B"),
 ("SKU-2619","婴儿纸尿裤M码","纸尿裤","2024-11-05",1200,980,1500,"18.50","45.90","42.90","0.75","0.65","C"),
 ("SKU-2620","婴儿湿巾旅行装","湿巾","2025-08-18",300,213,480,"16.50","36.90","33.90","0.68","0.55","D"),
 ("SKU-2621","婴儿安抚巾大码","安抚用品","2024-07-20",260,150,40,"20.00","35.90","33.90","0.45","0.60","A"),
]
SKU_IDS = [s[0] for s in SKUS]
assert len(SKUS) == 20 and len(set(SKU_IDS)) == 20

# 归档材料状态：默认衰退期=已提交，非衰退期=不适用；覆盖项为缺口判例
ARCHIVE_OVERRIDE = {"SKU-2603":{"D":"待补"}, "SKU-2610":{"C":"缺失"}, "SKU-2605":{"G":"待补"}}
# 风险事件：event,sku,type,level,plan_status,note
RISK_EVENTS = [
 ("R-01","SKU-2605","供应商拒收退货","高","缺失","退货申请遭供应商口头拒绝，书面确认未出"),
 ("R-02","SKU-2601","渠道清库与退货衔接","中","已备案","清库与退货并行排期已确认"),
 ("R-03","SKU-2606","残值报废审批周期","中","已备案","报废审批走月度例会"),
 ("R-04","SKU-2609","退货物流时效","中","已备案","退货物流商已锁定"),
 ("R-05","SKU-2602","清仓价投诉风险","低","已备案","价保投诉预案已备案"),
 ("R-06","SKU-2607","深折影响品牌价盘","中","已备案","深折品类隔离陈列"),
 ("R-07","SKU-2621","清算微利复核","低","已备案","净收益临界项财务复核"),
]

# ---------- model ----------
def stage_of(s):
    _id,name,cat,launch,q3,q4,stock,cost,listp,price,ret,disc,prof = s
    age = (REVIEW - dt(launch)).days
    if age <= AGE_NEW: return "导入期", age, None, None
    qoq = D(q4)/D(q3) - 1 if q3 > 0 else None
    if qoq is not None and qoq >= QOQ_GROWTH: return "成长期", age, qoq, None
    d = D(q4)/D(Q4_DAYS)
    inv = D(stock)/d if d > 0 else D("9999")
    if (qoq is not None and qoq <= QOQ_DECLINE) or inv >= INV_DAYS_DECLINE:
        return "衰退期", age, qoq, inv
    return "成熟期", age, qoq, inv

def liquidation(s):
    _id,name,cat,launch,q3,q4,stock,cost,listp,price,ret,disc,prof = s
    stock_,cost_,listp_,disc_ = D(stock),D(cost),D(listp),D(disc)
    d_base = D(q4)/D(Q4_DAYS)
    cap = int((d_base*D(CLEAR_DAYS)*ACCEL).to_integral_value(rounding=ROUND_FLOOR))
    q_clear = min(stock_, D(cap)); residual = stock_ - q_clear
    p_clear = money(listp_*disc_)
    rev = money(q_clear*p_clear); cogs = money(q_clear*cost_); fee = money(rev*fee_rate(prof))
    net = money(rev-cogs-fee)
    return dict(d_base=d_base,demand_cap=cap,q_clear=q_clear,residual=residual,p_clear=p_clear,
                rev=rev,cogs=cogs,fee=fee,net=net,book=money(stock_*cost_))

def plan_of(s, liq):
    _id,name,cat,launch,q3,q4,stock,cost,listp,price,ret,disc,prof = s
    if D(stock) == 0: return "直接退出"
    if liq["residual"] == 0:
        return "限时清仓" if liq["net"] >= 0 else "残值清仓"
    return "工厂退货" if D(ret) >= RET_MIN else "残值清仓"

def channel_load(s, pl, liq):
    _id,name,cat,launch,q3,q4,stock,cost,listp,price,ret,disc,prof = s
    if pl == "直接退出": return D(0)
    if pl == "工厂退货": return liq["q_clear"]
    return D(stock)

def chan_rows(s, pl, liq):
    """返回该SKU的渠道核验行列表 (channel_code, alloc, capqty, verdict)"""
    load = channel_load(s, pl, liq)
    prof = s[12]
    rows = []
    for code in CHAN_ORDER:
        alloc = load * PROF[prof][code]
        capqty = CHAN_CAP[code] * CHAN_WIN[code]
        verdict = "可行" if alloc < capqty else ("临界" if alloc == capqty else "不可行")
        rows.append((code, alloc, capqty, verdict))
    return rows

def archive_map(s, stage):
    if stage != "衰退期":
        return {d: "不适用" for d in DOCS}
    m = {d: "已提交" for d in DOCS}
    m.update(ARCHIVE_OVERRIDE.get(s[0], {}))
    return m

def risk_events_for(sid):
    return [r for r in RISK_EVENTS if r[1] == sid]

def risk_block(sid):
    return any(r[1] == sid and r[3] == "高" and r[4] != "已备案" for r in RISK_EVENTS)

# ---------- compute all ----------
M = {}
for s in SKUS:
    st, age, qoq, inv = stage_of(s)
    m = dict(s=s, stage=st, age=age, qoq=qoq, inv_days=inv)
    if st == "衰退期":
        liq = liquidation(s); pl = plan_of(s, liq)
        crows = chan_rows(s, pl, liq)
        arch = archive_map(s, st)
        n_sub = sum(1 for v in arch.values() if v == "已提交")
        rb = risk_block(s[0])
        chan_fail = any(r[3] == "不可行" for r in crows)
        chan_crit = any(r[3] == "临界" for r in crows)
        gaps = []
        if chan_fail: gaps.append("渠道时效不足")
        if n_sub < 7: gaps.append("归档材料缺口")
        if rb: gaps.append("风险预案缺失")
        final = "退出挂起" if gaps else "退出执行"
        m.update(liq=liq, plan=pl, chan_rows=crows, arch=arch, arch_sub=n_sub,
                 chan_fail=chan_fail, chan_crit=chan_crit, chan_verdict=("时效不足" if chan_fail else ("时效临界" if chan_crit else "时效可行")),
                 arch_verdict=("完整" if n_sub == 7 else "缺口"), risk_verdict=("风险阻断" if rb else "无阻断"),
                 gaps=gaps, final=final, chan_load=channel_load(s, pl, liq))
    else:
        m.update(liq=None, plan="维持不退出", chan_rows=[], arch=archive_map(s, st), arch_sub=0,
                 chan_fail=False, chan_crit=False, chan_verdict="不适用", arch_verdict="不适用",
                 risk_verdict="不适用", gaps=[], final="维持不退出", chan_load=D(0))
    M[s[0]] = m

assert len(M) == 20
STAGE_CNT = Counter(m["stage"] for m in M.values())
assert STAGE_CNT == Counter({"衰退期":12,"成熟期":5,"成长期":2,"导入期":1}), STAGE_CNT
EXIT_IDS = [sid for sid in SKU_IDS if M[sid]["stage"] == "衰退期"]
assert len(EXIT_IDS) == 12
PLAN_CNT = Counter(M[sid]["plan"] for sid in EXIT_IDS)
assert PLAN_CNT == Counter({"工厂退货":4,"残值清仓":5,"限时清仓":2,"直接退出":1}), PLAN_CNT
FINAL_CNT = Counter(m["final"] for m in M.values())
assert FINAL_CNT == Counter({"退出执行":7,"退出挂起":5,"维持不退出":8}), FINAL_CNT
GAP_SKUS = {sid: M[sid]["gaps"] for sid in EXIT_IDS if M[sid]["gaps"]}
assert set(GAP_SKUS) == {"SKU-2603","SKU-2605","SKU-2606","SKU-2610","SKU-2611"}
assert GAP_SKUS["SKU-2605"] == ["归档材料缺口","风险预案缺失"]

# channel rows for deliverable/attachments: exiting SKUs with load>0
CHAN_ROWS = []
for sid in EXIT_IDS:
    m = M[sid]
    if m["chan_load"] > 0:
        for code, alloc, capqty, verdict in m["chan_rows"]:
            CHAN_ROWS.append(dict(sku=sid, code=code, name=CHAN_NAME[code], share=PROF[m["s"][12]][code],
                                  alloc=alloc, cap=CHAN_CAP[code], win=CHAN_WIN[code], capqty=capqty, verdict=verdict))
assert len(CHAN_ROWS) == 11 * 6 == 66
CHAN_VERD_CNT = Counter(r["verdict"] for r in CHAN_ROWS)
assert CHAN_VERD_CNT == Counter({"可行":63,"临界":1,"不可行":2}), CHAN_VERD_CNT

# liquidation totals over exiting SKUs
LIQ_TOT = dict(rev=D(0),cogs=D(0),fee=D(0),net=D(0),resid=D(0),book=D(0),qclear=D(0))
for sid in EXIT_IDS:
    L = M[sid]["liq"]
    LIQ_TOT["rev"] += L["rev"]; LIQ_TOT["cogs"] += L["cogs"]; LIQ_TOT["fee"] += L["fee"]
    LIQ_TOT["net"] += L["net"]; LIQ_TOT["resid"] += L["residual"]; LIQ_TOT["book"] += L["book"]
    LIQ_TOT["qclear"] += L["q_clear"]
LIQ_TOT = {k: money(v) for k, v in LIQ_TOT.items()}
assert money(LIQ_TOT["rev"] - LIQ_TOT["cogs"] - LIQ_TOT["fee"]) == LIQ_TOT["net"]

ARCH_SUB_TOTAL = sum(M[sid]["arch_sub"] for sid in EXIT_IDS)
ARCH_DOC_TOTAL = len(EXIT_IDS) * 7
assert ARCH_SUB_TOTAL + sum(1 for sid in EXIT_IDS for v in M[sid]["arch"].values() if v != "已提交") == ARCH_DOC_TOTAL
RISK_HIGH_BLOCK = sum(1 for sid in EXIT_IDS if M[sid]["risk_verdict"] == "风险阻断")
assert RISK_HIGH_BLOCK == 1

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT = '0.00', '0.000000%', '#,##0'
PCT2 = '0.00%'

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
    if wb.sheetnames == ["Sheet"]:
        ws = wb.active; ws.title = name
    else:
        ws = wb.create_sheet(name)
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
         'ABS':abs,'VLOOKUP':xvlookup,'LEN':lambda value: len(excel_text(value)),
         'INT':lambda value: float(math.floor(float(value)))}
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

# ================= attachments =================
def build_attachments():
    # ---------- 附件01 任务书与规则 ----------
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "评审任务书"
    ws.cell(1,1,"Q4季末衰退期SKU批量退出评审任务书").font = TF
    ws.merge_cells("A1:B1")
    pairs = [
        ("评审主体","棉朵（上海）母婴科技有限公司 / 棉朵BloomBaby"),
        ("评审批次","Q4季末衰退期SKU批量退出评审"),
        ("评审冻结时点","2026-12-26"),
        ("评审对象","系统标记的20个SKU生命周期候选（SKU-2601~2621，序列缺2618）"),
        ("清库截止日","2027-01-15"),
        ("归档材料截止日","2027-01-31"),
        ("退出生效日","2027-02-01"),
        ("输出物","《Q4季末衰退期SKU批量退出评审报告.xlsx》"),
        ("参与岗位","商品生命周期专员、商品中心经理、品类运营专员、供应链计划专员、商品运营专员"),
        ("Q4统计区间","2026-10-01至2026-12-26，共87天"),
        ("范围边界","本评审仅做阶段判定、退出方案制定、清算测算、渠道清库核验、归档与风险核验及结论输出；不执行实际下架、退货发起、资金结算或系统变更"),
        ("判定顺序","阶段判定→退出方案→清算测算→渠道时效→归档完整性→风险预案→最终结论"),
    ]
    put(ws,3,1,"评审要素",bold=True,fill=HDR); put(ws,3,2,"内容",bold=True,fill=HDR)
    for i,(a,b) in enumerate(pairs,4):
        put(ws,i,1,a,bold=True); put(ws,i,2,b)
    autowidth(ws,{1:16,2:80}); wrap_all(ws,1)

    ws = wb.create_sheet("阶段判定规则")
    ws.cell(1,1,"生命周期阶段判定规则").font = TF; ws.merge_cells("A1:C1")
    hdr = ["判定项","规则","阈值/口径"]
    for j,h in enumerate(hdr,1): put(ws,3,j,h,bold=True,fill=HDR)
    rules = [
        ("上市天数","评审冻结日 - 上市日期 ≤ 阈值天数 → 导入期","≤ 90 天"),
        ("销量环比","Q4销量 ÷ Q3销量 - 1 ≥ 阈值 → 成长期","≥ +25%（Q3销量>0时适用）"),
        ("销量环比","销量环比 ≤ 阈值 → 衰退期","≤ -30%"),
        ("库存周转天数","可售库存 ÷ (Q4销量 ÷ 87) ≥ 阈值 → 衰退期","≥ 300 天"),
        ("兜底","未命中导入期/成长期/衰退期 → 成熟期","其余情形"),
        ("判定顺序","先判导入期，再判成长期，再判衰退期，最后成熟期","自上而下首个命中"),
        ("临界口径","阈值含边界：指标等于阈值判成立","环比=-30.000000%判衰退期"),
        ("周转天数口径","可售库存为评审冻结时点良品可售库存，不含在途与残次","周转天数 = 可售库存 × 87 ÷ Q4销量"),
        ("Q3=0口径","上市>90天且Q3销量=0时，环比视为无穷大按成长期候选处理","本批仅SKU-2612上市≤90天，判导入期"),
    ]
    for i,(a,b,c) in enumerate(rules,4):
        put(ws,i,1,a,bold=True); put(ws,i,2,b); put(ws,i,3,c)
    autowidth(ws,{1:14,2:56,3:34}); wrap_all(ws,1)

    ws = wb.create_sheet("退出方案与清算口径")
    ws.cell(1,1,"退出方案判定树与清算测算口径").font = TF; ws.merge_cells("A1:C1")
    for j,h in enumerate(["项目","口径/公式","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
    plan_rows = [
        ("方案-直接退出","可售库存 = 0","无库存可处置，仅做退出归档"),
        ("方案-限时清仓","残余库存 = 0 且 清算净收益 ≥ 0","清算期内可清完且不亏损"),
        ("方案-残值清仓","残余库存 = 0 且 清算净收益 < 0","清得完但清算亏损，深折出清"),
        ("方案-工厂退货","残余库存 > 0 且 供应商退货比例 ≥ 60%","残余退回供应商，售出部分照常结算"),
        ("方案-残值清仓","残余库存 > 0 且 供应商退货比例 < 60%","无法退货，深折出清并处置残值"),
        ("清算期可售量","MIN(可售库存, INT(Q4销量 × 清算窗口天数 × 加速系数 ÷ Q4统计天数))","= MIN(库存, INT(Q4销量×20×1.5÷87))"),
        ("残余库存","可售库存 - 清算期可售量","清算期内预计卖不完的部分"),
        ("清算单价","ROUND(标准售价 × 清算折扣率, 2)","Decimal ROUND_HALF_UP"),
        ("清算收入","清算期可售量 × 清算单价","仅清算期可售部分"),
        ("清算成本","清算期可售量 × 平均成本","不含退货/报废部分"),
        ("渠道费用","ROUND(清算收入 × 渠道综合费率, 2)","渠道综合费率按渠道份额加权"),
        ("清算净收益","清算收入 - 清算成本 - 渠道费用","残余退货/报废不计入净收益"),
        ("账面成本","可售库存 × 平均成本","退出SKU库存账面价值"),
        ("渠道清库量口径","限时清仓/残值清仓=可售库存全额从严；工厂退货=清算期可售量；直接退出=0","退货部分不占用渠道清库时效"),
        ("测算参数","清算窗口=20天，加速系数=1.5，Q4统计天数=87天","见附件03清算参数"),
    ]
    for i,(a,b,c) in enumerate(plan_rows,4):
        put(ws,i,1,a,bold=True); put(ws,i,2,b); put(ws,i,3,c)
    autowidth(ws,{1:18,2:56,3:40}); wrap_all(ws,1)

    ws = wb.create_sheet("渠道清库与归档规则")
    ws.cell(1,1,"渠道清库时效、归档完整性与风险预案规则").font = TF; ws.merge_cells("A1:C1")
    for j,h in enumerate(["项目","规则","口径"],1): put(ws,3,j,h,bold=True,fill=HDR)
    misc = [
        ("渠道分配量","渠道清库量 × 渠道份额","份额组合A-E见附件03"),
        ("渠道判定","分配量 < 日清能力×可用天数 → 可行；分配量 = 容量 → 临界（按可行处理）；分配量 > 容量 → 不可行","可用天数=清库截止日-评审冻结日"),
        ("渠道时效结论","任一渠道不可行 → 时效不足；无不可行但有临界 → 时效临界；否则时效可行","仅对进入退出评审的SKU核验"),
        ("归档文档","A评审纪要/B库存盘点单/C清算方案书/D渠道通知回执/E结算凭证/F数据快照/G风险预案 共7类","状态∈{已提交,待补,缺失,不适用}"),
        ("归档完整性","7类文档全部已提交 → 归档完整；任一待补/缺失 → 归档缺口；非评审对象 → 不适用","已提交数=7判完整"),
        ("风险预案","高风险事件且预案状态≠已备案 → 风险阻断；中/低风险或已备案 → 无阻断","本批判例：高风险事件预案缺失"),
        ("最终结论","非衰退期 → 维持不退出；存在时效不足/归档缺口/风险阻断任一 → 退出挂起；否则退出执行","挂起项补正后复审"),
        ("统计口径","阶段/方案/结论计数须闭合；金额勾稽差=0","详见附件05统计闭合口径"),
    ]
    for i,(a,b,c) in enumerate(misc,4):
        put(ws,i,1,a,bold=True); put(ws,i,2,b); put(ws,i,3,c)
    autowidth(ws,{1:16,2:56,3:40}); wrap_all(ws,1)
    save_cached(wb, os.path.join(ATT,"附件01_Q4季末退出评审任务书与规则.xlsx"))

    # ---------- 附件02 SKU指标台账 ----------
    wb = openpyxl.Workbook()
    headers = ["SKU ID","商品名称","品类","上市日期","Q3销量","Q4销量","可售库存",
               "平均成本","标准售价","当前售价","供应商退货比例","清算折扣率","渠道份额组合"]
    rows = []
    for s in SKUS:
        _id,name,cat,launch,q3,q4,stock,cost,listp,price,ret,disc,prof = s
        rows.append([_id,name,cat,dt(launch),q3,q4,stock,float(cost),float(listp),float(price),float(D(ret)),float(D(disc)),prof])
    fmts = {4:"yyyy-mm-dd",11:PCT2,12:PCT2}
    sheet_table(wb,"SKU指标台账","Q4季末SKU生命周期指标台账（评审冻结时点2026-12-26）",headers,rows,
                {1:11,2:22,3:10,4:12,5:9,6:9,7:9,8:10,9:10,10:10,11:14,12:12,13:14},fmts,
                ["Q3销量=2026-07-01~09-30区间销量；Q4销量=2026-10-01~12-26区间销量（87天）。",
                 "可售库存=冻结时点良品可售库存（件），不含在途与残次。",
                 "平均成本=加权平均单位成本（元）；标准售价/当前售价=含税售价（元）。",
                 "供应商退货比例=合同约定可退比例；清算折扣率=清算期拟执行折扣（对标准售价）。",
                 "渠道份额组合=A~E五档预设组合，明细见附件03。"])
    ws2 = wb.create_sheet("口径说明")
    ws2.cell(1,1,"指标口径说明").font = TF; ws2.merge_cells("A1:B1")
    notes = [
        ("评审冻结时点","2026-12-26"),
        ("Q3统计区间","2026-07-01至2026-09-30"),
        ("Q4统计区间","2026-10-01至2026-12-26，共87天"),
        ("可售库存","冻结时点良品可售库存（件），不含在途、残次与已售未结算"),
        ("退货比例","供应商合同约定的可退货比例上限"),
        ("清算折扣率","清算期拟对标准售价执行的折扣率"),
        ("渠道份额组合","A~E五档渠道分布预设，见附件03渠道份额组合表"),
        ("数据边界","本台账仅含输入指标，不含阶段判定、退出方案与测算结果"),
    ]
    for i,(a,b) in enumerate(notes,4):
        put(ws2,i,1,a,bold=True); put(ws2,i,2,b)
    autowidth(ws2,{1:18,2:70}); wrap_all(ws2,1)
    save_cached(wb, os.path.join(ATT,"附件02_Q4季末SKU生命周期指标台账.xlsx"))

    # ---------- 附件03 渠道能力与折扣参数 ----------
    wb = openpyxl.Workbook()
    headers = ["渠道代码","渠道名称","日清能力（件/天）","清库截止日","可用天数","综合佣金率","容量上限（件）"]
    crows = []
    for code,nm,cap,dl,fee in CHANNELS:
        win = CHAN_WIN[code]; capqty = cap*win
        crows.append([code,nm,cap,dt(dl),win,float(fee),capqty])
    fmts = {4:"yyyy-mm-dd",6:PCT2}
    sheet_table(wb,"渠道能力台账","渠道清库能力台账（评审冻结日2026-12-26）",headers,crows,
                {1:10,2:12,3:14,4:12,5:10,6:12,7:14},fmts,
                ["可用天数=清库截止日-评审冻结日；容量上限=日清能力×可用天数。",
                 "综合佣金率=该渠道订单的渠道侧综合费率，用于清算测算渠道费用。"])
    ws2 = wb.create_sheet("渠道份额组合")
    ws2.cell(1,1,"渠道份额组合与综合费率").font = TF; ws2.merge_cells("A1:I1")
    ph = ["渠道份额组合"]+[CHAN_NAME[c] for c in CHAN_ORDER]+["份额合计","综合费率"]
    for j,h in enumerate(ph,1): put(ws2,3,j,h,bold=True,fill=HDR)
    for i,p in enumerate(["A","B","C","D","E"],4):
        shares=[float(PROF[p][c]) for c in CHAN_ORDER]
        put(ws2,i,1,p,bold=True)
        for j,v in enumerate(shares,2): put(ws2,i,j,v,fmt=PCT2)
        put(ws2,i,8,1.00,fmt=PCT2)
        put(ws2,i,9,float(fee_rate(p)),fmt=PCT2)
    autowidth(ws2,{1:14},); wrap_all(ws2,1)
    ws3 = wb.create_sheet("清算参数")
    ws3.cell(1,1,"清算测算参数").font = TF; ws3.merge_cells("A1:C1")
    for j,h in enumerate(["参数","取值","说明"],1): put(ws3,3,j,h,bold=True,fill=HDR)
    params = [
        ("清算窗口天数","20","清算期自评审冻结日起可执行天数"),
        ("清仓加速系数","1.5","清算期需求相对Q4日均的放大系数"),
        ("Q4统计天数","87","2026-10-01至2026-12-26天数"),
        ("供应商退货比例阈值","60%","残余库存可退比例≥阈值时优先工厂退货"),
        ("清算折扣率","见附件02各SKU","对标准售价的清算折扣"),
        ("金额精度","Decimal ROUND_HALF_UP 保留2位","渠道费用单独ROUND"),
        ("百分比精度","保留6位小数","占比/费率类指标"),
    ]
    for i,(a,b,c) in enumerate(params,4):
        put(ws3,i,1,a,bold=True); put(ws3,i,2,b); put(ws3,i,3,c)
    autowidth(ws3,{1:20,2:16,3:50}); wrap_all(ws3,1)
    save_cached(wb, os.path.join(ATT,"附件03_渠道清库能力与折扣参数.xlsx"))

    # ---------- 附件04 归档与风险台账 ----------
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "归档材料核验矩阵"
    ws.cell(1,1,"归档材料核验矩阵（7类文档×20个SKU）").font = TF; ws.merge_cells("A1:I1")
    ah = ["SKU ID"]+[DOC_NAME[d] for d in DOCS]
    for j,h in enumerate(ah,1): put(ws,3,j,h,bold=True,fill=HDR)
    for i,s in enumerate(SKUS,4):
        sid=s[0]; st=M[sid]["stage"]
        put(ws,i,1,sid,bold=True)
        for j,d in enumerate(DOCS,2):
            put(ws,i,j,M[sid]["arch"][d])
    autowidth(ws,{1:11},); wrap_all(ws,1)
    ws.freeze_panes="A4"

    ws2 = wb.create_sheet("风险预案事件台账")
    ws2.cell(1,1,"退出风险预案事件台账").font = TF; ws2.merge_cells("A1:G1")
    rh = ["事件ID","SKU ID","风险类型","风险级别","预案状态","阻断标记","备注"]
    for j,h in enumerate(rh,1): put(ws2,3,j,h,bold=True,fill=HDR)
    for i,r in enumerate(RISK_EVENTS,4):
        eid,sid,rtype,level,stat,note = r
        blk = 1 if (level=="高" and stat!="已备案") else 0
        put(ws2,i,1,eid); put(ws2,i,2,sid); put(ws2,i,3,rtype); put(ws2,i,4,level)
        put(ws2,i,5,stat); put(ws2,i,6,blk,fmt=INT); put(ws2,i,7,note)
    autowidth(ws2,{1:9,2:11,3:20,4:9,5:10,6:10,7:44}); wrap_all(ws2,1)

    ws3 = wb.create_sheet("归档与风险口径")
    ws3.cell(1,1,"归档完整性与风险预案核验口径").font = TF; ws3.merge_cells("A1:B1")
    notes = [
        ("归档文档","A评审纪要/B库存盘点单/C清算方案书/D渠道通知回执/E结算凭证/F数据快照/G风险预案，共7类"),
        ("文档状态","已提交/待补/缺失/不适用；非退出评审对象记不适用"),
        ("归档完整","7类文档全部已提交；任一待补或缺失即归档缺口"),
        ("风险事件","按SKU登记退出相关风险事件，含风险类型、级别与预案状态"),
        ("风险阻断","高风险事件且预案状态≠已备案 → 风险阻断；中/低风险或已备案不阻断"),
        ("阻断标记","阻断标记=1表示该事件构成阻断（高风险且预案未备案）"),
        ("核验顺序","先归档完整性，再风险预案；两者独立判定、共同影响最终结论"),
    ]
    for i,(a,b) in enumerate(notes,4):
        put(ws3,i,1,a,bold=True); put(ws3,i,2,b)
    autowidth(ws3,{1:14,2:70}); wrap_all(ws3,1)
    save_cached(wb, os.path.join(ATT,"附件04_归档材料与风险预案台账.xlsx"))

    # ---------- 附件05 判例边界与统计口径 ----------
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "判例边界规则"
    ws.cell(1,1,"判例边界规则（清算临界/时效约束/归档核验）").font = TF; ws.merge_cells("A1:C1")
    for j,h in enumerate(["判例类型","边界规则","判定口径"],1): put(ws,3,j,h,bold=True,fill=HDR)
    cases = [
        ("阶段判定临界","环比=-30.000000% → 衰退期；环比=-29.999999% → 继续判周转天数","阈值含边界，等于判成立"),
        ("周转天数临界","周转天数=300.0天 → 衰退期","≥300判衰退"),
        ("清算测算临界","清算净收益≈0（绝对值<5元）→ 按≥0判限时清仓","净收益符号决定限时/残值"),
        ("清得完临界","残余库存=0 → 方案在限时清仓/残值清仓间按净收益符号判定","残余=0为边界"),
        ("渠道时效临界","渠道分配量=日清能力×可用天数 → 临界，按可行处理","等于容量不判不可行"),
        ("渠道时效约束","分配量>容量 → 不可行，该SKU渠道时效不足→退出挂起","从严口径：清仓类按可售库存全额"),
        ("退货口径","工厂退货SKU渠道清库量=清算期可售量（非全额库存）","退货部分不占渠道时效"),
        ("归档完整性","7类文档缺任一（待补/缺失）→ 归档缺口→退出挂起","已提交数<7即缺口"),
        ("风险预案","高风险事件预案≠已备案 → 风险阻断→退出挂起","中/低风险不阻断"),
        ("最终结论","存在时效不足/归档缺口/风险阻断任一 → 退出挂起；否则退出执行","三类缺口独立判定"),
    ]
    for i,(a,b,c) in enumerate(cases,4):
        put(ws,i,1,a,bold=True); put(ws,i,2,b); put(ws,i,3,c)
    autowidth(ws,{1:16,2:52,3:40}); wrap_all(ws,1)

    ws2 = wb.create_sheet("统计闭合口径")
    ws2.cell(1,1,"统计闭合口径").font = TF; ws2.merge_cells("A1:B1")
    notes = [
        ("SKU总数","20个；阶段计数（导入+成长+成熟+衰退）必须=20"),
        ("退出评审对象","衰退期SKU=12个；方案计数（直接+限时+退货+残值）必须=12"),
        ("最终结论","退出执行+退出挂起+维持不退出必须=20"),
        ("渠道核验","核验行数=进入渠道清库的SKU数×6渠道；可行+临界+不可行=总行数"),
        ("归档核验","归档完整+归档缺口+不适用=20；缺口SKU数=挂起原因之一"),
        ("金额勾稽","清算净收益合计 = 收入合计 - 成本合计 - 费用合计，勾稽差=0"),
        ("占比口径","阶段/方案/结论占比=计数÷对应基数，保留6位小数"),
        ("挂起原因","时效不足/归档缺口/风险阻断可并存，按SKU去重计数"),
    ]
    for i,(a,b) in enumerate(notes,4):
        put(ws2,i,1,a,bold=True); put(ws2,i,2,b)
    autowidth(ws2,{1:16,2:70}); wrap_all(ws2,1)
    save_cached(wb, os.path.join(ATT,"附件05_判例边界与统计口径.xlsx"))

# ================= deliverable =================
S1,S2,S3,S4,S5,S6,S7 = "评审结论总览","阶段判定复算","SKU逐项评审","渠道清库核验","归档与风险核验","执行队列","评审说明"
# param cells on S1: B4=评审日 B5=清库截止 B6=窗口 B7=加速 B8=Q4天数 B9=新品 B10=成长 B11=衰退环比 B12=衰退周转 B13=退货阈值
def build_deliverable():
    wb = openpyxl.Workbook()

    # ---------- S1 评审结论总览 ----------
    ws = wb.active; ws.title = S1
    ws.cell(1,1,"Q4季末衰退期SKU批量退出评审结论总览").font = TF
    ws.merge_cells("A1:C1")
    put(ws,2,1,"评审冻结日2026-12-26 · 清库截止2027-01-15 · 输出供商品委员会退出决策",)
    params = [
        ("评审冻结日",REVIEW,"yyyy-mm-dd"),("清库截止日",CLEAR_DEADLINE,"yyyy-mm-dd"),
        ("清算窗口天数",CLEAR_DAYS,INT),("清仓加速系数",float(ACCEL),"0.0"),
        ("Q4统计天数",Q4_DAYS,INT),("新品判定天数",AGE_NEW,INT),
        ("成长期环比阈值",float(QOQ_GROWTH),"0.00"),("衰退期环比阈值",float(QOQ_DECLINE),"0.00"),
        ("衰退期周转天数阈值",float(INV_DAYS_DECLINE),INT),("退货比例阈值",float(RET_MIN),PCT2),
    ]
    put(ws,4,1,"评审参数",bold=True,fill=HDR); put(ws,4,2,"取值",bold=True,fill=HDR); put(ws,4,3,"口径",bold=True,fill=HDR)
    for i,(lab,val,fmt) in enumerate(params,5):
        put(ws,i,1,lab,bold=True); put(ws,i,2,val,fmt=fmt)
    # B5=评审日? wait rows: i starts 5 -> 评审冻结日 at row5. Need B4? fix below
    # Actually params occupy rows5-14; 评审冻结日=B5, 清库截止=B6, 窗口=B7, 加速=B8, Q4天数=B9, 新品=B10, 成长=B11, 衰退环比=B12, 衰退周转=B13, 退货=B14
    # We'll reference accordingly: REVIEW=B5, CLEAR_DEADLINE=B6, CLEAR_DAYS=B7, ACCEL=B8, Q4_DAYS=B9,
    #   AGE_NEW=B10, QOQ_GROWTH=B11, QOQ_DECLINE=B12, INV_DAYS=B13, RET_MIN=B14
    put(ws,5,3,"评审冻结时点"); put(ws,6,3,"各渠道清库最晚截止取最早者2027-01-05，统一清库截止日2027-01-15")
    put(ws,7,3,"清算期可执行天数"); put(ws,8,3,"清算期需求放大系数"); put(ws,9,3,"Q4区间天数")
    put(ws,10,3,"上市至评审≤此天数判导入期"); put(ws,11,3,"环比≥此值判成长期")
    put(ws,12,3,"环比≤此值判衰退期"); put(ws,13,3,"周转天数≥此值判衰退期"); put(ws,14,3,"残余可退比例≥此值优先工厂退货")

    # summary section
    put(ws,16,1,"评审结果汇总",bold=True); ws.merge_cells("A16:B16"); put(ws,16,3,"数量/金额",bold=True,fill=HDR)
    sumrows = []
    def srow(label, formula, fmt=None):
        r = 17 + len(sumrows)
        put(ws,r,1,label,bold=True); put(ws,r,3,formula,fmt=fmt)
        sumrows.append((label,r))
        return r
    def ssep(label):
        r = 17 + len(sumrows)
        put(ws,r,1,label,bold=True)
        sumrows.append((label,r))
        return r
    # track key cells
    cells = {}
    cells['sku_total'] = srow("SKU总数",f"=COUNTA('{S2}'!$A$4:$A$23)",INT)
    ssep("—— 阶段分布 ——")
    for st in STAGE_ORDER:
        cells[f'stage_{st}'] = srow(st,f"=COUNTIF('{S2}'!$J$4:$J$23,\"{st}\")",INT)
    ssep("—— 退出方案分布（仅衰退期生效） ——")
    for pl in PLAN_ORDER+["维持不退出"]:
        cells[f'plan_{pl}'] = srow(pl,f"=COUNTIF('{S3}'!$X$4:$X$23,\"{pl}\")",INT)
    ssep("—— 最终结论 ——")
    for fn in FINAL_ORDER:
        cells[f'final_{fn}'] = srow(fn,f"=COUNTIF('{S3}'!$AC$4:$AC$23,\"{fn}\")",INT)
    ssep("—— 清算测算合计（衰退期SKU） ——")
    cells['liq_qclear'] = srow("清算期可售量合计(件)",f"=SUMIF('{S3}'!$P$4:$P$23,\"衰退期\",'{S3}'!$Q$4:$Q$23)",INT)
    cells['liq_resid']  = srow("残余库存合计(件)",f"=SUMIF('{S3}'!$P$4:$P$23,\"衰退期\",'{S3}'!$R$4:$R$23)",INT)
    cells['liq_rev']    = srow("清算收入合计(元)",f"=SUMIF('{S3}'!$P$4:$P$23,\"衰退期\",'{S3}'!$T$4:$T$23)",NUM2)
    cells['liq_cogs']   = srow("清算成本合计(元)",f"=SUMIF('{S3}'!$P$4:$P$23,\"衰退期\",'{S3}'!$U$4:$U$23)",NUM2)
    cells['liq_fee']    = srow("渠道费用合计(元)",f"=SUMIF('{S3}'!$P$4:$P$23,\"衰退期\",'{S3}'!$V$4:$V$23)",NUM2)
    cells['liq_net']    = srow("清算净收益合计(元)",f"=SUMIF('{S3}'!$P$4:$P$23,\"衰退期\",'{S3}'!$W$4:$W$23)",NUM2)
    cells['liq_book']   = srow("退出SKU账面成本合计(元)",f"=SUMIF('{S3}'!$P$4:$P$23,\"衰退期\",'{S3}'!$AE$4:$AE$23)",NUM2)
    ssep("—— 渠道清库核验 ——")
    cells['chan_rows'] = srow("渠道分配核验行数",f"=COUNTA('{S4}'!$A$4:$A$69)",INT)
    cells['chan_ok']   = srow("可行判定数",f"=COUNTIF('{S4}'!$J$4:$J$69,\"可行\")",INT)
    cells['chan_crit'] = srow("临界判定数（按可行）",f"=COUNTIF('{S4}'!$J$4:$J$69,\"临界\")",INT)
    cells['chan_bad']  = srow("不可行判定数",f"=COUNTIF('{S4}'!$J$4:$J$69,\"不可行\")",INT)
    cells['chan_sku_bad'] = srow("时效不足SKU数",f"=COUNTIF('{S3}'!$Z$4:$Z$23,\"时效不足\")",INT)
    cells['chan_sku_crit'] = srow("时效临界SKU数",f"=COUNTIF('{S3}'!$Z$4:$Z$23,\"时效临界\")",INT)
    ssep("—— 归档核验 ——")
    cells['arch_full'] = srow("归档完整SKU数",f"=COUNTIF('{S5}'!$J$4:$J$23,\"完整\")",INT)
    cells['arch_gap']  = srow("归档缺口SKU数",f"=COUNTIF('{S5}'!$J$4:$J$23,\"缺口\")",INT)
    cells['arch_na']   = srow("归档不适用SKU数",f"=COUNTIF('{S5}'!$J$4:$J$23,\"不适用\")",INT)
    ssep("—— 风险核验 ——")
    cells['risk_events'] = srow("风险事件总数",f"=COUNTA('{S5}'!$A$28:$A$34)",INT)
    cells['risk_high']   = srow("高风险事件数",f"=COUNTIF('{S5}'!$D$28:$D$34,\"高\")",INT)
    cells['risk_block']  = srow("风险阻断SKU数",f"=COUNTIF('{S3}'!$AB$4:$AB$23,\"风险阻断\")",INT)
    ssep("—— 统计闭合校验 ——")
    # closure rows reference recorded cells
    def cref(key): return f"'{S1}'!$C${cells[key]}"
    stage_sum = "+".join(cref(f'stage_{st}') for st in STAGE_ORDER)
    plan_sum = "+".join(cref(f'plan_{p}') for p in PLAN_ORDER)
    final_sum = "+".join(cref(f'final_{f}') for f in FINAL_ORDER)
    arch_sum = "+".join(cref(k) for k in ('arch_full','arch_gap','arch_na'))
    chk_stage = srow("阶段计数合计(应=SKU总数)",f"={stage_sum}",INT)
    chk_plan  = srow("方案计数合计(应=衰退期数)",f"={plan_sum}",INT)
    chk_final = srow("最终结论计数合计(应=SKU总数)",f"={final_sum}",INT)
    chk_arch  = srow("归档判定计数合计(应=SKU总数)",f"={arch_sum}",INT)
    chk_net   = srow("清算净收益勾稽差(应=0)",f"={cref('liq_net')}-({cref('liq_rev')}-{cref('liq_cogs')}-{cref('liq_fee')})",NUM2)
    # EXPECT for S1 summary formulas (col C)
    exp_sum = {
        'sku_total':20,
        'stage_导入期':1,'stage_成长期':2,'stage_成熟期':5,'stage_衰退期':12,
        'plan_直接退出':1,'plan_限时清仓':2,'plan_工厂退货':4,'plan_残值清仓':5,'plan_维持不退出':8,
        'final_退出执行':7,'final_退出挂起':5,'final_维持不退出':8,
        'liq_qclear':int(LIQ_TOT['qclear']),'liq_resid':int(LIQ_TOT['resid']),
        'liq_rev':float(LIQ_TOT['rev']),'liq_cogs':float(LIQ_TOT['cogs']),'liq_fee':float(LIQ_TOT['fee']),
        'liq_net':float(LIQ_TOT['net']),'liq_book':float(LIQ_TOT['book']),
        'chan_rows':66,'chan_ok':63,'chan_crit':1,'chan_bad':2,'chan_sku_bad':2,'chan_sku_crit':1,
        'arch_full':9,'arch_gap':3,'arch_na':8,
        'risk_events':7,'risk_high':1,'risk_block':1,
    }
    for k,row in cells.items():
        if k in exp_sum: EXPECT[(S1,f"C{row}")]=exp_sum[k]
    EXPECT[(S1,f"C{chk_stage}")]=20; EXPECT[(S1,f"C{chk_plan}")]=12
    EXPECT[(S1,f"C{chk_final}")]=20; EXPECT[(S1,f"C{chk_arch}")]=20; EXPECT[(S1,f"C{chk_net}")]=0.0
    autowidth(ws,{1:30,2:44,3:16}); wrap_all(ws,1)

    # ---------- S2 阶段判定复算 ----------
    ws = sheet_table(wb,S2,"生命周期阶段判定复算（评审冻结日2026-12-26）",
        ["SKU ID","商品名称","上市日期","Q3销量","Q4销量","可售库存","年龄天数","销量环比","库存周转天数","判定阶段"],
        [],{1:11,2:22,3:12,4:9,5:9,6:9,7:10,8:12,9:13,10:10},{4:"yyyy-mm-dd",7:INT,8:PCT6,9:"0.0"})
    for i,s in enumerate(SKUS,4):
        _id,name,cat,launch,q3,q4,stock,cost,listp,price,ret,disc,prof = s
        put(ws,i,1,_id,bold=True); put(ws,i,2,name); put(ws,i,3,dt(launch))
        put(ws,i,4,q3,fmt=INT); put(ws,i,5,q4,fmt=INT); put(ws,i,6,stock,fmt=INT)
        put(ws,i,7,(f"='{S1}'!$B$5-{get_column_letter(3)}{i}"),fmt=INT)
        put(ws,i,8,(f'=IF(D{i}=0,"新增",(E{i}-D{i})/IF(D{i}=0,1,D{i}))'),fmt=PCT6)
        put(ws,i,9,(f"=IF(E{i}=0,9999,F{i}*'{S1}'!$B$9/E{i})"),fmt="0.0")
        put(ws,i,10,(f"=IF(G{i}<='{S1}'!$B$10,\"导入期\",IF((E{i}-D{i})/IF(D{i}=0,1,D{i})>='{S1}'!$B$11,\"成长期\",IF(OR((E{i}-D{i})/IF(D{i}=0,1,D{i})<='{S1}'!$B$12,I{i}>='{S1}'!$B$13),\"衰退期\",\"成熟期\")))"))
    # EXPECTs for S2
    for i,s in enumerate(SKUS,4):
        st,age,qoq,inv = stage_of(s)
        EXPECT[(S2,f"G{i}")] = float(age)
        EXPECT[(S2,f"H{i}")] = "新增" if s[4]==0 else float(D(s[5])/D(s[4])-1)
        EXPECT[(S2,f"I{i}")] = 9999.0 if s[5]==0 else float(D(s[6])*D(87)/D(s[5]))
        EXPECT[(S2,f"J{i}")] = st

    # ---------- S3 SKU逐项评审 ----------
    headers3 = ["SKU ID","商品名称","品类","上市日期","年龄天数","Q3销量","Q4销量","销量环比","可售库存",
                "平均成本","标准售价","当前售价","供应商退货比例","清算折扣率","渠道份额组合","判定阶段",
                "清算期可售量","残余库存","清算单价","清算收入","清算成本","渠道费用","清算净收益","退出方案",
                "渠道清库量","渠道时效","归档判定","风险判定","最终结论","缺口说明","账面成本"]
    ws = sheet_table(wb,S3,"SKU逐项评审逐项判定（衰退期进入退出评审，余者维持不退出）",headers3,[],
        {1:11,2:20,3:10,4:12,5:9,6:9,7:9,8:11,9:9,10:10,11:10,12:10,13:12,14:11,15:11,16:10,
         17:12,18:10,19:10,20:11,21:11,22:11,23:12,24:11,25:11,26:10,27:10,28:10,29:11,30:26,31:13},
        {4:"yyyy-mm-dd",5:INT,8:PCT6,13:PCT2,14:PCT2,17:INT,18:INT,19:NUM2,20:NUM2,21:NUM2,22:NUM2,23:NUM2,25:INT,31:NUM2})
    for i,s in enumerate(SKUS,4):
        _id,name,cat,launch,q3,q4,stock,cost,listp,price,ret,disc,prof = s
        m = M[_id]; L = m["liq"] if m["liq"] else None
        put(ws,i,1,_id,bold=True); put(ws,i,2,name); put(ws,i,3,cat); put(ws,i,4,dt(launch))
        put(ws,i,5,f"='{S2}'!G{i}",fmt=INT)
        put(ws,i,6,q3,fmt=INT); put(ws,i,7,q4,fmt=INT); put(ws,i,8,f"='{S2}'!H{i}",fmt=PCT6)
        put(ws,i,9,stock,fmt=INT); put(ws,i,10,float(cost),fmt=NUM2); put(ws,i,11,float(listp),fmt=NUM2)
        put(ws,i,12,float(price),fmt=NUM2); put(ws,i,13,float(D(ret)),fmt=PCT2); put(ws,i,14,float(D(disc)),fmt=PCT2)
        put(ws,i,15,prof); put(ws,i,16,f"='{S2}'!J{i}")
        # Q-R-S-T-U-V-W liquidation (0 for non-exiting)
        put(ws,i,17,f"=IF(P{i}<>\"衰退期\",0,MIN(I{i},INT(G{i}*'{S1}'!$B$7*'{S1}'!$B$8/'{S1}'!$B$9)))",fmt=INT)
        put(ws,i,18,f"=IF(P{i}<>\"衰退期\",0,I{i}-Q{i})",fmt=INT)
        put(ws,i,19,f"=IF(P{i}<>\"衰退期\",0,ROUND(K{i}*N{i},2))",fmt=NUM2)
        put(ws,i,20,f"=IF(P{i}<>\"衰退期\",0,Q{i}*S{i})",fmt=NUM2)
        put(ws,i,21,f"=IF(P{i}<>\"衰退期\",0,Q{i}*J{i})",fmt=NUM2)
        put(ws,i,22,f"=IF(P{i}<>\"衰退期\",0,ROUND(T{i}*VLOOKUP(O{i},'{S7}'!$A$17:$I$21,9,FALSE),2))",fmt=NUM2)
        put(ws,i,23,f"=IF(P{i}<>\"衰退期\",0,T{i}-U{i}-V{i})",fmt=NUM2)
        put(ws,i,24,f"=IF(P{i}<>\"衰退期\",\"维持不退出\",IF(I{i}=0,\"直接退出\",IF(R{i}=0,IF(W{i}>=0,\"限时清仓\",\"残值清仓\"),IF(M{i}>='{S1}'!$B$14,\"工厂退货\",\"残值清仓\"))))")
        put(ws,i,25,f"=IF(P{i}<>\"衰退期\",0,IF(X{i}=\"工厂退货\",Q{i},IF(X{i}=\"直接退出\",0,I{i})))",fmt=INT)
        put(ws,i,26,f"=IF(P{i}<>\"衰退期\",\"不适用\",IF(X{i}=\"直接退出\",\"不适用\",IF(COUNTIFS('{S4}'!$A$4:$A$69,A{i},'{S4}'!$J$4:$J$69,\"不可行\")>0,\"时效不足\",IF(COUNTIFS('{S4}'!$A$4:$A$69,A{i},'{S4}'!$J$4:$J$69,\"临界\")>0,\"时效临界\",\"时效可行\"))))")
        put(ws,i,27,f"=IF(P{i}<>\"衰退期\",\"不适用\",IF('{S5}'!I{i}=7,\"完整\",\"缺口\"))")
        put(ws,i,28,f"=IF(P{i}<>\"衰退期\",\"不适用\",IF(SUMIF('{S5}'!$B$28:$B$34,A{i},'{S5}'!$F$28:$F$34)>0,\"风险阻断\",\"无阻断\"))")
        put(ws,i,29,f"=IF(P{i}<>\"衰退期\",\"维持不退出\",IF(OR(Z{i}=\"时效不足\",AA{i}=\"缺口\",AB{i}=\"风险阻断\"),\"退出挂起\",\"退出执行\"))")
        # 缺口说明为派生标注文本，由 Z/AA/AB 判定列公式驱动，此处落字面量避免嵌套&拼接
        reason = "—" if m["stage"] != "衰退期" else ("无缺口" if not m["gaps"] else "、".join(m["gaps"]))
        put(ws,i,30,reason)
        put(ws,i,31,f"=IF(P{i}<>\"衰退期\",0,I{i}*J{i})",fmt=NUM2)
    # EXPECTs for S3
    for i,s in enumerate(SKUS,4):
        _id,name,cat,launch,q3,q4,stock,cost,listp,price,ret,disc,prof = s
        m=M[_id]; st=m["stage"]
        EXPECT[(S3,f"E{i}")]=float(m["age"])
        EXPECT[(S3,f"H{i}")]= "新增" if s[4]==0 else float(D(s[5])/D(s[4])-1)
        EXPECT[(S3,f"P{i}")]=st
        if st=="衰退期":
            L=m["liq"]
            expQ,expR,expS,expT,expU,expV,expW = int(L["q_clear"]),int(L["residual"]),float(L["p_clear"]),float(L["rev"]),float(L["cogs"]),float(L["fee"]),float(L["net"])
            expX,expY = m["plan"], int(m["chan_load"])
            # 直接退出无渠道清库行，Z 判定列公式对其返回"不适用"而非 chan_verdict
            expZ = "不适用" if m["plan"] == "直接退出" else m["chan_verdict"]
            expAA,expAB,expAC,expAD = m["arch_verdict"], m["risk_verdict"], m["final"], ("无缺口" if not m["gaps"] else "、".join(m["gaps"]))
            expAE = float(money(D(stock)*D(cost)))
        else:
            expQ=expR=expS=expT=expU=expV=expW=expY=expAE=0
            expX="维持不退出"; expZ=expAA=expAB="不适用"; expAC="维持不退出"; expAD="—"
        EXPECT[(S3,f"Q{i}")]=expQ; EXPECT[(S3,f"R{i}")]=expR; EXPECT[(S3,f"S{i}")]=expS
        EXPECT[(S3,f"T{i}")]=expT; EXPECT[(S3,f"U{i}")]=expU; EXPECT[(S3,f"V{i}")]=expV; EXPECT[(S3,f"W{i}")]=expW
        EXPECT[(S3,f"X{i}")]=expX; EXPECT[(S3,f"Y{i}")]=expY; EXPECT[(S3,f"Z{i}")]=expZ
        EXPECT[(S3,f"AA{i}")]=expAA; EXPECT[(S3,f"AB{i}")]=expAB; EXPECT[(S3,f"AC{i}")]=expAC
        EXPECT[(S3,f"AE{i}")]=expAE

    # ---------- S4 渠道清库核验 ----------
    ws = sheet_table(wb,S4,"渠道清库时效核验（分配量 vs 日清能力×可用天数）",
        ["SKU ID","渠道代码","渠道名称","清库份额","渠道清库量","日清能力","清库截止日","可用天数","容量上限","分配判定","备注"],
        [],{1:11,2:10,3:12,4:10,5:12,6:10,7:12,8:10,9:12,10:10,11:26},
        {4:PCT2,5:INT,6:INT,7:"yyyy-mm-dd",8:INT,9:INT})
    r=4
    for cr in CHAN_ROWS:
        put(ws,r,1,cr["sku"],bold=(cr["code"]==CHAN_ORDER[0])); put(ws,r,2,cr["code"]); put(ws,r,3,cr["name"])
        put(ws,r,4,float(cr["share"]),fmt=PCT2)
        put(ws,r,5,f"=ROUND(VLOOKUP(A{r},'{S3}'!$A$4:$Y$23,25,FALSE)*D{r},4)",fmt="0.0")
        put(ws,r,6,cr["cap"],fmt=INT); put(ws,r,7,dt(CHAN_DL[cr["code"]].isoformat()),)
        put(ws,r,8,f"=G{r}-'{S1}'!$B$5",fmt=INT)
        put(ws,r,9,f"=F{r}*H{r}",fmt=INT)
        put(ws,r,10,f"=IF(E{r}<=I{r},IF(E{r}=I{r},\"临界\",\"可行\"),\"不可行\")")
        note = "分配量=容量上限，按临界可行判定" if cr["verdict"]=="临界" else ""
        if note: put(ws,r,11,note)
        EXPECT[(S4,f"E{r}")]=float(cr["alloc"]); EXPECT[(S4,f"H{r}")]=float(cr["win"]); EXPECT[(S4,f"I{r}")]=float(cr["capqty"]); EXPECT[(S4,f"J{r}")]=cr["verdict"]
        r+=1
    assert r-4==66
    # summary rows
    put(ws,r+1,1,"核验汇总",bold=True,fill=HDR)
    put(ws,r+2,1,"渠道分配核验行数",bold=True); put(ws,r+2,2,f"=COUNTA($A$4:$A${r-1})",fmt=INT)
    put(ws,r+3,1,"可行判定数",bold=True); put(ws,r+3,2,f"=COUNTIF($J$4:$J${r-1},\"可行\")",fmt=INT)
    put(ws,r+4,1,"临界判定数（按可行）",bold=True); put(ws,r+4,2,f"=COUNTIF($J$4:$J${r-1},\"临界\")",fmt=INT)
    put(ws,r+5,1,"不可行判定数",bold=True); put(ws,r+5,2,f"=COUNTIF($J$4:$J${r-1},\"不可行\")",fmt=INT)
    EXPECT[(S4,f"B{r+2}")]=66; EXPECT[(S4,f"B{r+3}")]=63; EXPECT[(S4,f"B{r+4}")]=1; EXPECT[(S4,f"B{r+5}")]=2

    # ---------- S5 归档与风险核验 ----------
    ws = sheet_table(wb,S5,"归档材料完整性与风险预案核验",
        ["SKU ID","A评审纪要","B库存盘点单","C清算方案书","D渠道通知回执","E结算凭证","F数据快照","G风险预案","已提交数","归档判定"],
        [],{1:11,2:10,3:11,4:12,5:13,6:11,7:10,8:11,9:10,10:10},{9:INT})
    for i,s in enumerate(SKUS,4):
        _id=s[0]; arch=M[_id]["arch"]
        put(ws,i,1,_id,bold=True)
        for j,d in enumerate(DOCS,2): put(ws,i,j,arch[d])
        put(ws,i,9,f"=COUNTIF(B{i}:H{i},\"已提交\")",fmt=INT)
        put(ws,i,10,f"=IF(I{i}=7,\"完整\",IF(I{i}=0,\"不适用\",\"缺口\"))")
        EXPECT[(S5,f"I{i}")]=M[_id]["arch_sub"]; EXPECT[(S5,f"J{i}")]=M[_id]["arch_verdict"]
    # risk events section
    put(ws,26,1,"风险预案事件台账",bold=True,fill=HDR); ws.merge_cells("A26:G26")
    for j,h in enumerate(["事件ID","SKU ID","风险类型","风险级别","预案状态","阻断标记","备注"],1):
        put(ws,27,j,h,bold=True,fill=HDR)
    for k,r in enumerate(RISK_EVENTS):
        i=28+k; eid,sid,rtype,level,stat,note=r
        blk = 1 if (level=="高" and stat!="已备案") else 0
        put(ws,i,1,eid); put(ws,i,2,sid); put(ws,i,3,rtype); put(ws,i,4,level); put(ws,i,5,stat)
        put(ws,i,6,f"=IF(AND(D{i}=\"高\",E{i}<>\"已备案\"),1,0)",fmt=INT)
        put(ws,i,7,note)
        EXPECT[(S5,f"F{i}")]=blk
    put(ws,36,1,"风险事件汇总",bold=True,fill=HDR)
    put(ws,37,1,"风险事件总数",bold=True); put(ws,37,2,f"=COUNTA($A$28:$A$34)",fmt=INT); EXPECT[(S5,"B37")]=7
    put(ws,38,1,"高风险事件数",bold=True); put(ws,38,2,f"=COUNTIF($D$28:$D$34,\"高\")",fmt=INT); EXPECT[(S5,"B38")]=1
    put(ws,39,1,"风险阻断事件数",bold=True); put(ws,39,2,f"=SUM($F$28:$F$34)",fmt=INT); EXPECT[(S5,"B39")]=1

    # ---------- S6 执行队列 ----------
    ws = sheet_table(wb,S6,"退出执行队列（结论→SLA→主责→动作）",
        ["SKU ID","商品名称","最终结论","退出方案","渠道时效","归档判定","风险判定","缺口说明","SLA天数","处理截止日","主责岗位","优先级","执行动作"],
        [],{1:11,2:20,3:11,4:11,5:10,6:10,7:10,8:26,9:9,10:12,11:14,12:9,13:34},
        {9:INT,10:"yyyy-mm-dd",12:INT})
    for i,s in enumerate(SKUS,4):
        _id,name=s[0],s[1]; m=M[_id]
        put(ws,i,1,_id,bold=True); put(ws,i,2,name)
        put(ws,i,3,f"='{S3}'!AC{i}"); put(ws,i,4,f"='{S3}'!X{i}"); put(ws,i,5,f"='{S3}'!Z{i}")
        put(ws,i,6,f"='{S3}'!AA{i}"); put(ws,i,7,f"='{S3}'!AB{i}"); put(ws,i,8,f"='{S3}'!AD{i}")
        put(ws,i,9,f"=IF(C{i}=\"退出执行\",10,IF(C{i}=\"退出挂起\",5,0))",fmt=INT)
        put(ws,i,10,f"=IF(I{i}=0,\"—\",'{S1}'!$B$5+I{i})",fmt="yyyy-mm-dd")
        put(ws,i,11,f"=IF(C{i}=\"退出执行\",\"商品生命周期专员\",IF(C{i}=\"退出挂起\",\"品类运营专员\",\"商品运营专员\"))")
        put(ws,i,12,f"=IF(C{i}=\"退出挂起\",1,IF(C{i}=\"退出执行\",2,3))",fmt=INT)
        put(ws,i,13,f"=IF(C{i}=\"退出挂起\",\"补正缺口（时效/归档/风险）后复审\",IF(C{i}=\"维持不退出\",\"继续经营观察，纳入下季复评\",IF(D{i}=\"直接退出\",\"完成退出归档并停止补货\",IF(D{i}=\"限时清仓\",\"按清算价限时清仓至清库截止日\",IF(D{i}=\"工厂退货\",\"发起供应商退货并结算售出部分\",IF(D{i}=\"残值清仓\",\"深折出清并处置残值\",\"—\"))))))")
        # EXPECTs
        fin=m["final"]
        EXPECT[(S6,f"C{i}")]=fin; EXPECT[(S6,f"D{i}")]=m["plan"]; EXPECT[(S6,f"E{i}")]=("不适用" if m["plan"]=="直接退出" else m["chan_verdict"])
        EXPECT[(S6,f"F{i}")]=m["arch_verdict"]; EXPECT[(S6,f"G{i}")]=m["risk_verdict"]; EXPECT[(S6,f"H{i}")]=("无缺口" if not m["gaps"] else "、".join(m["gaps"])) if m["stage"]=="衰退期" else "—"
        sla = 10 if fin=="退出执行" else (5 if fin=="退出挂起" else 0)
        EXPECT[(S6,f"I{i}")]=sla
        EXPECT[(S6,f"J{i}")]= "—" if sla==0 else float(to_excel(REVIEW+timedelta(days=sla)))
        EXPECT[(S6,f"K{i}")]= "商品生命周期专员" if fin=="退出执行" else ("品类运营专员" if fin=="退出挂起" else "商品运营专员")
        EXPECT[(S6,f"L{i}")]= 1 if fin=="退出挂起" else (2 if fin=="退出执行" else 3)
        if fin=="退出挂起": act="补正缺口（时效/归档/风险）后复审"
        elif fin=="维持不退出": act="继续经营观察，纳入下季复评"
        else:
            pl=m["plan"]
            act={"直接退出":"完成退出归档并停止补货","限时清仓":"按清算价限时清仓至清库截止日","工厂退货":"发起供应商退货并结算售出部分","残值清仓":"深折出清并处置残值"}[pl]
        EXPECT[(S6,f"M{i}")]=act
    # queue closure
    put(ws,26,1,"队列汇总",bold=True,fill=HDR)
    put(ws,27,1,"退出执行数",bold=True); put(ws,27,2,f"=COUNTIF($C$4:$C$23,\"退出执行\")",fmt=INT); EXPECT[(S6,"B27")]=7
    put(ws,28,1,"退出挂起数",bold=True); put(ws,28,2,f"=COUNTIF($C$4:$C$23,\"退出挂起\")",fmt=INT); EXPECT[(S6,"B28")]=5
    put(ws,29,1,"维持不退出数",bold=True); put(ws,29,2,f"=COUNTIF($C$4:$C$23,\"维持不退出\")",fmt=INT); EXPECT[(S6,"B29")]=8
    put(ws,30,1,"队列总数校验(应=20)",bold=True); put(ws,30,2,f"=SUM($B$27:$B$29)",fmt=INT); EXPECT[(S6,"B30")]=20

    # ---------- S7 评审说明 ----------
    ws = sheet_table(wb,S7,"评审说明与参数快照",
        ["项目","内容"],[],{1:20,2:80})
    notes7 = [
        ("评审范围","Q4季末衰退期SKU批量退出评审；仅评审不执行下架/退货/结算"),
        ("判定优先级","阶段判定→退出方案→清算测算→渠道时效→归档完整性→风险预案→最终结论"),
        ("阶段规则","导入期≤90天；成长期环比≥+25%；衰退期环比≤-30%或周转≥300天；其余成熟期"),
        ("方案规则","库存=0直接退出；残余=0按净收益分限时/残值清仓；残余>0按退货比例分退货/残值"),
        ("清算口径","可售量=MIN(库存,INT(Q4×20×1.5÷87))；单价=ROUND(标价×折扣,2)；费用=ROUND(收入×费率,2)"),
        ("渠道口径","清库量：清仓类=库存全额、退货=可售量、直接退出=0；分配=清库量×份额；=容量判临界可行"),
        ("归档口径","7类文档全已提交=完整；缺任一=缺口；非评审对象=不适用"),
        ("风险口径","高风险事件预案≠已备案→风险阻断；中/低风险不阻断"),
        ("结论口径","非衰退期=维持不退出；存在时效不足/归档缺口/风险阻断任一=退出挂起；否则退出执行"),
        ("精度口径","金额Decimal ROUND_HALF_UP 2位；百分比6位；日期缓存转Excel序列值"),
        ("复算口径","全部结论可由附件01~05独立复算；平台能力选项数量/顺序以领取时为准"),
    ]
    for i,(a,b) in enumerate(notes7,4):
        put(ws,i,1,a,bold=True); put(ws,i,2,b)
    # profile + fee table at A17:H21 (contractual for S3 VLOOKUP)
    put(ws,15,1,"渠道份额组合与综合费率（供清算费用VLOOKUP）",bold=True)
    ws.merge_cells("A15:H15")
    ph=["渠道份额组合"]+[CHAN_NAME[c] for c in CHAN_ORDER]+["份额合计","综合费率"]
    for j,h in enumerate(ph,1): put(ws,16,j,h,bold=True,fill=HDR)
    for i,p in enumerate(["A","B","C","D","E"],17):
        put(ws,i,1,p,bold=True)
        for j,c in enumerate(CHAN_ORDER,2): put(ws,i,j,float(PROF[p][c]),fmt=PCT2)
        put(ws,i,8,1.00,fmt=PCT2); put(ws,i,9,float(fee_rate(p)),fmt=PCT2)
    # SKU master snapshot
    put(ws,23,1,"SKU主数据快照（与附件02一致）",bold=True); ws.merge_cells("A23:M23")
    mh=["SKU ID","商品名称","品类","上市日期","Q3销量","Q4销量","可售库存","平均成本","标准售价","当前售价","退货比例","清算折扣率","渠道份额组合"]
    for j,h in enumerate(mh,1): put(ws,24,j,h,bold=True,fill=HDR)
    for i,s in enumerate(SKUS,25):
        _id,name,cat,launch,q3,q4,stock,cost,listp,price,ret,disc,prof=s
        put(ws,i,1,_id); put(ws,i,2,name); put(ws,i,3,cat); put(ws,i,4,dt(launch))
        put(ws,i,5,q3,fmt=INT); put(ws,i,6,q4,fmt=INT); put(ws,i,7,stock,fmt=INT)
        put(ws,i,8,float(cost),fmt=NUM2); put(ws,i,9,float(listp),fmt=NUM2); put(ws,i,10,float(price),fmt=NUM2)
        put(ws,i,11,float(D(ret)),fmt=PCT2); put(ws,i,12,float(D(disc)),fmt=PCT2); put(ws,i,13,prof)
    # channel snapshot
    put(ws,46,1,"渠道参数快照（与附件03一致）",bold=True); ws.merge_cells("A46:G46")
    ch=["渠道代码","渠道名称","日清能力","清库截止日","可用天数","综合佣金率","容量上限"]
    for j,h in enumerate(ch,1): put(ws,47,j,h,bold=True,fill=HDR)
    for i,(code,nm,cap,dl,fee) in enumerate(CHANNELS,48):
        put(ws,i,1,code); put(ws,i,2,nm); put(ws,i,3,cap,fmt=INT); put(ws,i,4,dt(dl),)
        put(ws,i,5,CHAN_WIN[code],fmt=INT); put(ws,i,6,float(fee),fmt=PCT2); put(ws,i,7,CHAN_CAP[code]*CHAN_WIN[code],fmt=INT)
    wrap_all(ws,1)

    # every formula cell must carry an OOXML cached value: EXPECT doubles as the cache source
    CACHE.update(EXPECT)
    save_cached(wb, os.path.join(DEL,"Q4季末衰退期SKU批量退出评审报告.xlsx"))
    return wb

# ================= main =================
if __name__ == "__main__":
    build_attachments()
    wb = build_deliverable()
    DL_NAME = "Q4季末衰退期SKU批量退出评审报告.xlsx"
    dpath = os.path.join(DEL, DL_NAME)

    # ---------- readback validation ----------
    formula_count = len(EXPECT)
    formula_semantics_max_error = validate_formula_semantics(wb)
    wv = openpyxl.load_workbook(dpath, data_only=True)
    wf = openpyxl.load_workbook(dpath, data_only=False)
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
    # spot re-verify: final conclusions recomputed from read-back stage/plan/gap fields
    det = wv[S3]
    for i, s in enumerate(SKUS, 4):
        m = M[s[0]]
        assert det.cell(i, 16).value == m["stage"], (s[0], det.cell(i, 16).value)
        assert det.cell(i, 24).value == m["plan"], (s[0], det.cell(i, 24).value)
        assert det.cell(i, 29).value == m["final"], (s[0], det.cell(i, 29).value)
    # XML cache presence: every formula cell must carry <v>
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    cached = 0
    with zipfile.ZipFile(dpath) as z:
        for fn in z.namelist():
            if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
                root = ET.fromstring(z.read(fn))
                for c in root.iter(f"{{{ns}}}c"):
                    if c.find(f"{{{ns}}}f") is not None:
                        assert c.find(f"{{{ns}}}v") is not None, (fn, c.attrib)
                        cached += 1
    assert cached == formula_count, (cached, formula_count)

    # ---------- stats ----------
    TODAY = date.today().isoformat()
    ids_by_final = {f: [sid for sid in SKU_IDS if M[sid]["final"] == f] for f in FINAL_ORDER}
    ids_by_stage = {st: [sid for sid in SKU_IDS if M[sid]["stage"] == st] for st in STAGE_ORDER}
    ids_by_plan = {p: [sid for sid in EXIT_IDS if M[sid]["plan"] == p] for p in PLAN_ORDER}
    pct = lambda n, d: f"{float(D(n)/D(d)*100):.6f}%"
    CLOSURE_DIFFS = {
        "stage_count": sum(STAGE_CNT.values()) - 20,
        "plan_count": sum(PLAN_CNT.values()) - len(EXIT_IDS),
        "final_count": sum(FINAL_CNT.values()) - 20,
        "archive_count": 9 + 3 + 8 - 20,
        "channel_rows": CHAN_VERD_CNT["可行"] + CHAN_VERD_CNT["临界"] + CHAN_VERD_CNT["不可行"] - len(CHAN_ROWS),
        "net_bridge": float(LIQ_TOT["rev"] - LIQ_TOT["cogs"] - LIQ_TOT["fee"] - LIQ_TOT["net"]),
        "sku_unique": len(set(SKU_IDS)) - 20,
    }
    assert all(v == 0 for v in CLOSURE_DIFFS.values()), CLOSURE_DIFFS

    stats_core = {
        "sku_total": 20, "stage_counts": {k: int(v) for k, v in STAGE_CNT.items()},
        "stage_ids": ids_by_stage, "exiting_sku_total": len(EXIT_IDS),
        "plan_counts": {k: int(v) for k, v in PLAN_CNT.items()}, "plan_ids": ids_by_plan,
        "final_counts": {k: int(v) for k, v in FINAL_CNT.items()}, "final_ids": ids_by_final,
        "suspended": {sid: M[sid]["gaps"] for sid in EXIT_IDS if M[sid]["gaps"]},
        "liquidation": {"q_clear_total": int(LIQ_TOT["qclear"]), "residual_total": int(LIQ_TOT["resid"]),
                        "book_cost_total": float(LIQ_TOT["book"]),
                        "rev_total": float(LIQ_TOT["rev"]), "cogs_total": float(LIQ_TOT["cogs"]),
                        "fee_total": float(LIQ_TOT["fee"]), "net_total": float(LIQ_TOT["net"])},
        "channel": {"rows": len(CHAN_ROWS), "verdicts": {k: int(v) for k, v in CHAN_VERD_CNT.items()},
                    "infeasible_skus": ["SKU-2606", "SKU-2611"], "critical_skus": ["SKU-2607"]},
        "archive": {"complete": 9, "gap": 3, "na": 8,
                    "gap_details": {"SKU-2603": "D渠道通知回执待补", "SKU-2610": "C清算方案书缺失", "SKU-2605": "G风险预案待补"}},
        "risk": {"events": len(RISK_EVENTS), "high_blocked_skus": ["SKU-2605"]},
        "boundary_cases": {
            "stage_qoq": "SKU-2611环比-30.000000%判衰退期；SKU-2620环比-29.000000%判成熟期",
            "clear_net": "SKU-2621清算净收益+2.15元判限时清仓（净收益临界）",
            "channel_timing": "SKU-2607线下分配50件=容量50件判临界可行；SKU-2606/2611超容量判不可行",
            "archive": "SKU-2603/2610/2605归档缺口判挂起",
        },
    }

    # ---------- spec ----------
    skill_desc = "商品生命周期管理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品从导入、成长期、成熟期到衰退/退出的全生命周期阶段判定、目标设定、退出方案制定与归档的全链路管理。"
    roles = "商品生命周期专员、商品中心经理、品类运营专员、供应链计划专员、商品运营专员"
    ability_options = "商品生命周期阶段判定 ||| 商品退出方案制定 ||| 库存清算测算 ||| 渠道清库安排 ||| 退出归档与风险预案"

    prompt = f"""你是{ENTITY}商品生命周期专员。2026-12-26为Q4季末商品委员会评审冻结时点，需对系统标记的20个衰退风险候选SKU执行生命周期阶段复核与批量退出评审，输出《Q4季末衰退期SKU批量退出评审报告.xlsx》，供退出执行、挂起补正、维持经营三类处置使用。

现提供：附件01季末退出评审任务书与规则；附件02 SKU生命周期指标台账（20个SKU的上市日期、Q3/Q4销量、可售库存、成本、售价、退货比例、折扣率与渠道组合）；附件03渠道清库能力与折扣参数（6渠道日清能力/截止日/佣金率、5种渠道份额组合、清算参数）；附件04归档材料与风险预案台账（20SKU×7类归档文档状态、7条风险事件）；附件05判例边界与统计口径。

请完成：①按阶段判定规则复核每个SKU生命周期阶段（导入/成长/成熟/衰退），仅衰退期进入退出评审；②对衰退期SKU制定退出方案（直接退出/限时清仓/工厂退货/残值清仓）；③按清算测算口径计算清算期可售量、清算单价、收入、成本、渠道费用与净收益，识别清算临界；④按渠道份额核验各渠道清库时效（分配量≤日能力×可用天数，临界=相等判可行）；⑤核验归档材料完整性（7类文档全已提交）与风险预案（高风险事件预案已备案）；⑥输出逐SKU阶段、方案、测算、时效、归档、风险与最终结论（退出执行/退出挂起/维持经营），并完成计数、金额与占比勾稽。

注意：本题执行批量退出评审与方案制定，不执行实际下架、退货发起或资金结算。所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；20个SKU的阶段、方案、结论计数必须闭合，所有数字须可由附件01~05独立复算。"""

    golden = f"""《Q4季末衰退期SKU批量退出评审报告》目标结论
（{ENTITY} · Q4季末商品委员会 · 评审冻结日2026-12-26）

一、总体结论
20个SKU完成生命周期阶段复核：导入期1个、成长期2个、成熟期5个、衰退期12个。衰退期12个进入退出评审，退出方案分布为工厂退货4个、残值清仓5个、限时清仓2个、直接退出1个。最终结论为退出执行7个、退出挂起5个、维持不退出8个，三类合计20个。

二、阶段判定
衰退期12个：SKU-2601~2611及SKU-2621。SKU-2611销量环比-30.000000%触及衰退阈值判衰退期，SKU-2620环比-29.000000%未触及判成熟期；SKU-2612上市82天判导入期。

三、退出方案与清算测算
12个评审对象清算期可售量合计461件、残余库存合计4309件。清算收入合计10480.17元、成本9422.20元、渠道费用826.30元、净收益231.67元；退出SKU账面成本合计128985.00元。清算临界判例：SKU-2621清算净收益+2.15元判限时清仓。

四、渠道清库时效
66行渠道分配核验中可行63行、临界1行、不可行2行。SKU-2607线下门店分配50件=容量50件判临界可行；SKU-2606线下81件>50件、SKU-2611线下61件>50件判不可行，时效不足。

五、归档与风险
归档完整9个、缺口3个、不适用8个。归档缺口为SKU-2603渠道通知回执待补、SKU-2610清算方案书缺失、SKU-2605风险预案待补。风险事件7条，高风险1条：SKU-2605供应商拒收退货预案缺失构成风险阻断。

六、挂起与执行
退出挂起5个：SKU-2603归档缺口、SKU-2605归档缺口+风险阻断、SKU-2606时效不足、SKU-2610归档缺口、SKU-2611时效不足。退出执行7个：SKU-2601、SKU-2602、SKU-2604、SKU-2607、SKU-2608、SKU-2609、SKU-2621。维持不退出8个：SKU-2612、SKU-2613、SKU-2614、SKU-2615、SKU-2616、SKU-2617、SKU-2619、SKU-2620。

七、交付要求
交付物含7张工作表，保留20个SKU逐项阶段/方案/测算/时效/归档/风险/结论；执行队列给出SLA、截止日、主责岗位与动作。校验表闭合20个SKU、12个评审对象、66行渠道核验、归档判定20个，金额勾稽差0.00。"""

    steps = [
        "锁定口径：以2026-12-26为评审冻结时点，清库截止2027-01-15，清算窗口20天、加速系数1.5、Q4统计87天；阶段/方案/时效/归档/风险规则以附件01为准。",
        "复算生命周期阶段：逐SKU计算年龄天数、销量环比与库存周转天数，按导入≤90天→成长期环比≥+25%→衰退期环比≤-30%或周转≥300天→成熟期的顺序判定，锁定12个衰退期评审对象。",
        "制定退出方案：按可售库存、残余库存、清算净收益与退货比例判定直接退出/限时清仓/工厂退货/残值清仓；同步计算清算期可售量、清算单价、收入、成本、渠道费用与净收益。",
        "核验渠道清库时效：按方案确定渠道清库量（清仓类=库存全额、退货=可售量、直接退出=0），乘渠道份额得分配量，与日清能力×可用天数比较，临界=相等判可行。",
        "核验归档与风险：检查7类归档文档提交状态与高风险事件预案备案情况，归档缺口或风险阻断即构成挂起缺口。",
        "编制报告与闭合：输出逐SKU阶段、方案、测算、时效、归档、风险与最终结论，执行队列给出SLA/截止日/主责/动作；复核20个SKU、12个评审对象、66行渠道核验、归档判定20个及金额勾稽差均为0。",
    ]

    rubrics = [
        ["生命周期阶段判定完整且口径正确", "20个SKU均须完成阶段判定，共20项；导入期1、成长期2、成熟期5、衰退期12；不得跳过任一SKU或用总分替代逐项判定", "生命周期阶段是退出评审的入口门禁，判定错误会导致错误SKU进入或漏出评审", "附件01阶段判定规则、附件02指标台账、交付物阶段判定复算/SKU逐项评审", "阶段计数1/2/5/12合计20，容差±0", "允许调整列顺序，但每个SKU的年龄天数、环比、周转天数与阶段必须可追溯", "只给衰退期名单、不列其余阶段判定，或阶段计数不闭合——阶段判定失败"],
        ["阶段临界判例判定正确", "SKU-2611销量环比-30.000000%判衰退期；SKU-2620环比-29.000000%判成熟期；SKU-2612上市82天判导入期；周转天数≥300天判衰退", "临界判例检验阈值边界处理，等于阈值判成立是硬口径", "附件01阶段判定规则、附件05判例边界规则、交付物阶段判定复算", "环比-30%判衰退、-29%判成熟；年龄82天判导入；周转300天阈值，容差±0", "允许文字说明边界，但环比符号、阈值方向与判定结果不得改变", "把-30%判成熟、把-29%判衰退或漏掉周转天数条件——临界判定错误"],
        ["退出方案制定正确", "12个衰退期SKU均须完成方案判定：工厂退货4、残值清仓5、限时清仓2、直接退出1；按库存/残余/净收益/退货比例决策树判定", "退出方案决定后续清算、退货、清库与归档路径，是评审核心产出", "附件01退出方案与清算口径、交付物SKU逐项评审", "方案计数4/5/2/1合计12，容差±0", "允许调整方案名称表述，但四类方案定义与判定条件必须一致", "方案与库存/残余/净收益/退货比例矛盾，或只给方案不给判定依据——方案错误"],
        ["库存清算测算正确", "清算期可售量=MIN(库存,INT(Q4销量×20×1.5÷87))；清算单价=ROUND(标价×折扣,2)；收入/成本/费用/净收益逐项计算；合计可售量461件、残余4309件、收入10480.17元、成本9422.20元、费用826.30元、净收益231.67元", "清算测算是方案与时效核验的量化基础，INT取整与ROUND_HALF_UP是硬口径", "附件01清算口径、附件03清算参数、交付物SKU逐项评审/评审结论总览", "合计净收益=收入-成本-费用勾稽差0；金额容差±0.01", "允许增加账龄或损耗分析，但可售量取整、单价舍入与费用口径不得改变", "可售量不取整、费用漏乘渠道费率或净收益勾稽差非零——测算错误"],
        ["清算临界判定正确", "SKU-2621清算净收益+2.15元判限时清仓；残余库存=0为清得完边界；净收益符号决定限时清仓与残值清仓", "净收益临界判例检验对零值附近结果的稳健判定，不能四舍五入抹掉符号", "附件05判例边界规则、交付物SKU逐项评审", "SKU-2621净收益+2.15元、方案限时清仓；残余=0判清得完，容差±0.01", "允许临界带说明，但净收益符号与方案判定必须一致", "把+2.15元判残值清仓、或把残余>0误判为清得完——临界判定错误"],
        ["渠道清库时效核验正确", "66行渠道分配核验：清库量按方案取值（清仓类=库存全额、退货=可售量、直接退出=0）×渠道份额；分配量<容量可行、=容量临界可行、>容量不可行；可行63、临界1、不可行2", "渠道时效是退出能否按期完成的硬约束，从严口径避免清库排期失真", "附件03渠道能力台账、附件05判例边界规则、交付物渠道清库核验", "核验行数66、可行63、临界1、不可行2；SKU-2607线下50=50判临界、SKU-2606/2611超容量判不可行", "允许调整份额口径说明，但清库量来源、容量比较与临界=可行不得改变", "按全额库存核验退货SKU、漏掉临界=可行或把超容量判可行——时效核验错误"],
        ["归档完整性核验正确", "7类文档（A评审纪要/B库存盘点单/C清算方案书/D渠道通知回执/E结算凭证/F数据快照/G风险预案）全已提交判完整；SKU-2603渠道通知回执待补、SKU-2610清算方案书缺失、SKU-2605风险预案待补判缺口；归档完整9、缺口3、不适用8", "归档完整性是退出合规的前置条件，缺任一文档即构成缺口", "附件04归档材料核验矩阵、附件05判例边界规则、交付物归档与风险核验", "归档判定完整9+缺口3+不适用8=20；缺口SKU为2603/2610/2605，容差±0", "允许调整文档命名，但7类文档与已提交/待补/缺失状态口径必须一致", "把待补当已提交、漏掉缺失文档或把非评审对象计入缺口——归档核验错误"],
        ["风险预案核验正确", "高风险事件且预案状态≠已备案判风险阻断；SKU-2605供应商拒收退货预案缺失构成阻断；风险事件7条、高风险1条；中/低风险不阻断", "高风险未备案预案是退出挂起的独立缺口，与归档、时效并列", "附件04风险预案事件台账、交付物归档与风险核验/SKU逐项评审", "阻断SKU=SKU-2605；事件总数7、高风险1、中低6不阻断，容差±0", "允许把中风险列为提示项，但高风险预案缺失必须阻断", "只看风险类型不看预案状态、或把已备案预案误判为缺失——风险核验错误"],
        ["最终结论与统计闭合正确", "最终结论退出执行7、退出挂起5、维持不退出8合计20；挂起5个为SKU-2603/2605/2606/2610/2611；阶段/方案/结论/归档计数闭合，金额勾稽差=0", "最终结论是评审产出，统计闭合保证可复算与可审计", "附件05统计闭合口径、交付物评审结论总览/执行队列", "结论7/5/8合计20；挂起SKU集合{2603,2605,2606,2610,2611}；净收益勾稽差0.00", "允许调整列顺序，但三类结论互斥且计数、金额勾稽必须闭合", "结论重叠或漏项、挂起原因与缺口不符、勾稽差非零——结论错误"],
        ["退出治理洞察与执行建议（加分项）", "提出至少1条基于实算结果的治理建议，如优先补正SKU-2603/2610归档缺口、协调SKU-2606/2611渠道时效、为SKU-2605高风险预案备案，或将SKU-2621清算微利复核纳入财务例会", "加分项考察把评审底稿转化为退出治理和排期决策的能力", "交付物评审结论总览、执行队列、归档与风险核验", "建议必须引用具体SKU、缺口类型、金额或比例，不得为空泛表述", "允许其他等价洞察，如按SLA分层推进挂起项或复盘清算临界SKU", "只复述结论、无数据支撑，或建议绕过时效/归档/风险缺口直接退出——不构成加分"],
    ]

    attach_list = "附件01_Q4季末退出评审任务书与规则.xlsx；附件02_Q4季末SKU生命周期指标台账.xlsx；附件03_渠道清库能力与折扣参数.xlsx；附件04_归档材料与风险预案台账.xlsx；附件05_判例边界与统计口径.xlsx（5份）"
    long_attach1 = "本题需要5份附件，因为批量退出评审不是单表状态检查。附件01固化阶段判定规则、退出方案决策树、清算测算口径、渠道时效规则、归档完整性与风险预案规则及最终结论优先级；附件02提供20个SKU的上市日期、Q3/Q4销量、可售库存、成本、售价、退货比例、折扣率与渠道组合；附件03提供6渠道日清能力/截止日/佣金率、5种渠道份额组合与清算参数；附件04提供20SKU×7类归档文档状态与7条风险事件；附件05提供判例边界规则与统计闭合口径。缺任一附件，阶段判定、清算测算、渠道时效、归档核验或统计闭合均不能唯一复算。"
    deliverable = f"{DL_NAME}（deliverables/，7个工作表：评审结论总览/阶段判定复算/SKU逐项评审/渠道清库核验/归档与风险核验/执行队列/评审说明，真实公式含OOXML缓存）"
    long_attach2 = "交付物含7张工作表：总览给出评审参数、阶段/方案/结论分布、清算合计、渠道核验、归档与风险汇总及统计闭合校验；阶段判定复算保留20个SKU的年龄天数、销量环比、库存周转天数与阶段公式；SKU逐项评审保留20个SKU×31列的判定、测算、时效、归档、风险与最终结论；渠道清库核验保留66行分配量与容量比较；归档与风险核验保留20个SKU的7类文档状态与7条风险事件；执行队列给出结论、SLA、截止日、主责岗位与动作；说明表保存规则与源数据快照。该底稿是商品委员会退出决策、挂起补正与下架排期的执行依据，压缩会丢失证据链。"
    qualification = "5年以上母婴快消商品生命周期管理经验，主导过季末批量退出评审与长尾SKU清库项目；熟悉导入/成长/成熟/衰退四阶段判定、清算测算、渠道清库时效约束、归档完整性核验与风险预案管理；能够把SKU级指标台账、渠道能力参数与归档风险台账转化为可审计、可复算、可执行的退出评审报告。"

    spec = {
        "tid": TID, "s2": "商品生命周期管理工作流", "s3": "制定商品退出方案", "industry": "零售电商", "meta_hit": True,
        "skill_desc": skill_desc, "roles": roles, "ability_options": ability_options, "ability_pick": [0, 1, 2, 3, 4],
        "qualification": qualification, "prompt": prompt, "attach_list": attach_list,
        "long_attach1": long_attach1, "steps": steps, "golden": golden, "deliverable": deliverable,
        "long_attach2": long_attach2, "rubrics": rubrics,
        "online": False, "difficulty": "high", "position": "商品生命周期专员",
    }
    json.dump(spec, open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

    # ---------- TASK.md ----------
    ability_text = "商品生命周期阶段判定 \\|\\|\\| 商品退出方案制定 \\|\\|\\| 库存清算测算 \\|\\|\\| 渠道清库安排 \\|\\|\\| 退出归档与风险预案 [5/5]"
    task_md = f'''---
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
| 对应岗位 | 商品生命周期专员、商品中心经理、品类运营专员、供应链计划专员、商品运营专员 |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby Q4季末商品委员会批量退出评审。评审冻结时点为2026-12-26，对象是系统标记的20个SKU生命周期候选（SKU-2601~2621，序列缺2618）。任务链路为生命周期阶段判定→退出方案制定→库存清算测算→渠道清库时效核验→归档完整性与风险预案核验→最终结论与统计闭合。

## 与同波其他题区隔

- 本题是 P1 meta 组二变体B（季末批量退出评审），与 T1（7709037514233597737，长尾单品退出变体A）在 meta 契约与场景上双重区隔：本题为20个SKU的批量评审与三类结论分流，T1为单一长尾单品的退出方案。
- 本题覆盖商品从导入、成长期、成熟期到衰退/退出的全生命周期阶段判定、目标设定、退出方案制定与归档的全链路管理。
- 核心证据是20个SKU的生命周期指标、6渠道清库能力与份额组合、20SKU×7类归档文档状态和7条风险事件。
- 结论为退出执行/退出挂起/维持经营三分支；挂起由时效不足、归档缺口、风险阻断任一触发。
- 场景锚点为Q4季末商品委员会批量评审，不是单一SKU退出、商品上新或库存补货决策。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组二变体B契约；`ability_pick=[0,1,2,3,4]`。能力串由构建器合成 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- SKU：20个；阶段：导入1、成长2、成熟5、衰退12；评审对象12个。
- 退出方案：工厂退货4、残值清仓5、限时清仓2、直接退出1，合计12。
- 最终结论：退出执行7、退出挂起5、维持不退出8，合计20。
- 清算：可售量461件、残余4309件、账面成本128985.00元；收入10480.17元、成本9422.20元、费用826.30元、净收益231.67元。
- 渠道：66行核验，可行63、临界1、不可行2；SKU-2607线下50=50临界、SKU-2606/2611超容量。
- 归档：完整9、缺口3（SKU-2603/2610/2605）、不适用8；风险阻断SKU-2605。
- 挂起：SKU-2603归档、SKU-2605归档+风险、SKU-2606时效、SKU-2610归档、SKU-2611时效。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_Q4季末退出评审任务书与规则.xlsx、附件02_Q4季末SKU生命周期指标台账.xlsx、附件03_渠道清库能力与折扣参数.xlsx、附件04_归档材料与风险预案台账.xlsx、附件05_判例边界与统计口径.xlsx
- `deliverables/`（1）：{DL_NAME}（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
    open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

    # ---------- docs/tasks/<tid>.md ----------
    doc_md = f'''---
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
| 场景 | Q4季末商品委员会批量退出评审：20个SKU生命周期阶段判定、退出方案、清算测算、渠道时效、归档与风险核验 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：商品生命周期阶段判定、商品退出方案制定、库存清算测算、渠道清库安排、退出归档与风险预案。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 评审冻结时点：2026-12-26；清库截止日：2027-01-15；归档截止日：2027-01-31；退出生效日：2027-02-01。
- 对象：20个SKU（SKU-2601~2621，序列缺2618）；评审对象=衰退期12个。
- 判定优先级：阶段判定→退出方案→清算测算→渠道时效→归档完整性→风险预案→最终结论。
- 阶段规则：导入期≤90天；成长期环比≥+25%；衰退期环比≤-30%或周转≥300天；其余成熟期。
- 方案规则：库存=0直接退出；残余=0按净收益分限时/残值清仓；残余>0按退货比例≥60%分退货/残值。
- 清算口径：可售量=MIN(库存,INT(Q4×20×1.5÷87))；单价=ROUND(标价×折扣,2)；费用=ROUND(收入×费率,2)。
- 渠道口径：清库量清仓类=库存全额、退货=可售量、直接退出=0；分配=清库量×份额；=容量判临界可行。
- 归档口径：7类文档全已提交=完整；缺任一=缺口；非评审对象=不适用。
- 风险口径：高风险事件预案≠已备案→风险阻断；中/低风险不阻断。
- 结论口径：非衰退期=维持不退出；存在时效不足/归档缺口/风险阻断任一=退出挂起；否则退出执行。

## 与同波题目的实质区隔

本题是“制定商品退出方案”P1 meta 组二变体B（季末批量退出评审）题，不进入实际下架执行、退货发起、资金结算或系统变更。与 T1（7709037514233597737，长尾单品退出变体A）相比，本题为20个SKU的批量评审与三类结论分流，覆盖全生命周期阶段判定、清算测算、渠道清库时效、归档完整性与风险预案核验；T1为单一长尾单品的退出方案制定。meta 契约（skill_desc/roles/ability_options）与场景均不同。

## 关键数字（stats.json实算）

- 阶段：导入{STAGE_CNT["导入期"]}、成长{STAGE_CNT["成长期"]}、成熟{STAGE_CNT["成熟期"]}、衰退{STAGE_CNT["衰退期"]}；合计20。
- 方案：工厂退货{PLAN_CNT["工厂退货"]}、残值清仓{PLAN_CNT["残值清仓"]}、限时清仓{PLAN_CNT["限时清仓"]}、直接退出{PLAN_CNT["直接退出"]}；合计12。
- 结论：退出执行{FINAL_CNT["退出执行"]}、退出挂起{FINAL_CNT["退出挂起"]}、维持不退出{FINAL_CNT["维持不退出"]}；合计20。
- 清算：可售量{int(LIQ_TOT["qclear"])}件、残余{int(LIQ_TOT["resid"])}件、账面{float(LIQ_TOT["book"]):.2f}元；收入{float(LIQ_TOT["rev"]):.2f}元、成本{float(LIQ_TOT["cogs"]):.2f}元、费用{float(LIQ_TOT["fee"]):.2f}元、净收益{float(LIQ_TOT["net"]):.2f}元。
- 渠道：{len(CHAN_ROWS)}行核验，可行{CHAN_VERD_CNT["可行"]}、临界{CHAN_VERD_CNT["临界"]}、不可行{CHAN_VERD_CNT["不可行"]}。
- 归档：完整9、缺口3、不适用8；缺口SKU-2603/2610/2605。
- 风险：事件{len(RISK_EVENTS)}条、高风险阻断SKU-2605。
- 挂起：SKU-2603归档、SKU-2605归档+风险、SKU-2606时效、SKU-2610归档、SKU-2611时效。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_Q4季末退出评审任务书与规则.xlsx、附件02_Q4季末SKU生命周期指标台账.xlsx、附件03_渠道清库能力与折扣参数.xlsx、附件04_归档材料与风险预案台账.xlsx、附件05_判例边界与统计口径.xlsx
- deliverables/：{DL_NAME}（{len(wb.sheetnames)}表）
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

    # ---------- stats.json ----------
    stats = dict(stats_core)
    stats.update({
        "tid": TID, "generated_date": TODAY, "review_date": REVIEW.isoformat(),
        "clear_deadline": CLEAR_DEADLINE.isoformat(), "archive_due": ARCHIVE_DUE.isoformat(),
        "sku_summary": {sid: dict(stage=M[sid]["stage"], plan=M[sid]["plan"], final=M[sid]["final"],
                                  net=float(M[sid]["liq"]["net"]) if M[sid]["liq"] else None,
                                  gaps=M[sid]["gaps"]) for sid in SKU_IDS},
        "closure_differences": {k: float(v) for k, v in CLOSURE_DIFFS.items()},
        "formula_count": formula_count, "formula_cached_count": cached, "formula_readback_errors": 0,
        "formula_semantics_max_error": formula_semantics_max_error, "formula_semantics_errors": 0,
        "deliverable_sheet_count": len(wb.sheetnames), "deliverable_sheets": wb.sheetnames,
        "percentage_precision": 6, "money_rounding": "Decimal+ROUND_HALF_UP, 2dp",
        "brand_scan_hits": [],
    })
    json.dump(stats, open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)

    # ---------- forbidden-brand scan ----------
    BANNED = ["朵" + "芽", "Do" + "oya", "do" + "oya", "乐" + "购" + "优" + "品"]
    def scan_forbidden():
        hits = []; paths = []
        for base, dirs, files in os.walk(PKG):
            dirs[:] = [d for d in dirs if d != "__pycache__"]
            for fn in files: paths.append(os.path.join(base, fn))
        if os.path.exists(doc_path): paths.append(doc_path)
        for p in dict.fromkeys(paths):
            if p.endswith(".xlsx"):
                with zipfile.ZipFile(p) as z:
                    text = "\n".join(z.read(n).decode("utf-8", "ignore") for n in z.namelist() if n.endswith(".xml"))
            else:
                text = open(p, encoding="utf-8", errors="ignore").read()
            for word in BANNED:
                if word in text: hits.append((os.path.relpath(p, PKG), word))
        return hits
    brand_hits = scan_forbidden()
    stats["brand_scan_hits"] = brand_hits
    json.dump(stats, open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
    assert not brand_hits, brand_hits

    print(json.dumps({
        "formulas": formula_count, "cached": cached, "readback_errors": 0,
        "formula_semantics_errors": 0, "stats": "tmp/stats.json",
        "stage": {k: int(v) for k, v in STAGE_CNT.items()},
        "plan": {k: int(v) for k, v in PLAN_CNT.items()},
        "final": {k: int(v) for k, v in FINAL_CNT.items()},
        "net_total": float(LIQ_TOT["net"]),
    }, ensure_ascii=False))
