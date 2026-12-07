#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037523146460964 大促冲刺周门店运营任务动态调整。"""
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

TID = "7709037523146460964"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
BASE_DATE = date(2026, 6, 15)          # 调整基准日（周一，大促冲刺周首日）
PERIOD_START, PERIOD_END = date(2026, 6, 8), date(2026, 6, 14)   # 例行任务执行数据周期（上周）
PROMO_START, PROMO_END = date(2026, 6, 16), date(2026, 6, 20)    # 618大促冲刺期
PLAN_TOTAL = 40                        # 每店每周计划执行次数
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def hr(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)   # 人时2位
def pct6(x): return f"{float(x)*100:.6f}%"

# ---------- 例行任务目录：id, 名称, 优先级, 频次口径, 计划次数/周, 单次人时(h) ----------
TASKS = [
 ("T01","早班开门准备与设备点检","P1核心","每日",7,1.0),
 ("T02","晚班闭店检查与日结对账","P1核心","每日",7,1.6),
 ("T03","日常补货上架执行","P1核心","每日",7,3.0),
 ("T04","门店卫生清洁标准检查","P2一般","每日",7,1.2),
 ("T05","价签与价格核对","P2一般","每周2次",2,2.0),
 ("T06","库存盘点与差异处理","P2一般","每周1次",1,6.0),
 ("T07","会员维护与触达执行","P2一般","每周3次",3,1.6),
 ("T08","设备巡检与保养","P3可缓","每周2次",2,1.4),
 ("T09","活动物料布置与撤场","P3可缓","每周2次",2,2.4),
 ("T10","陈列标准巡检与整改","P3可缓","每周2次",2,1.8),
]
TASK_MAP = {t[0]: t for t in TASKS}
PLAN_HOURS = {p: hr(sum(t[5]*t[4] for t in TASKS if t[2]==p)) for p in ("P1核心","P2一般","P3可缓")}
ROUTINE_HOURS = hr(sum(PLAN_HOURS.values()))          # 73.60
assert PLAN_HOURS == {"P1核心":hr("39.20"),"P2一般":hr("23.20"),"P3可缓":hr("11.20")}
assert ROUTINE_HOURS == hr("73.60") and PLAN_TOTAL == sum(t[4] for t in TASKS)

# ---------- 大促任务包：id, 名称, 属性, 计划次数, 单次人时(h) ----------
PROMO_TASKS = [
 ("P-01","大促陈列标准执行","核心",5,2.0),
 ("P-02","大促库存前置与分仓核对","非核心",3,4.0),
 ("P-03","大促价签切换与核验","核心",5,1.0),
 ("P-04","会员加密触达与答疑","非核心",5,1.6),
 ("P-05","高峰时段客诉应急值守","核心",5,3.0),
 ("P-06","大促日报与数据复盘","非核心",5,1.2),
]
PROMO_HOURS = {t[0]: hr(t[3]*t[4]) for t in PROMO_TASKS}
PKG_STANDARD = hr(sum(PROMO_HOURS.values()))                                   # 56.00
PKG_CORE = hr(sum(PROMO_HOURS[t[0]] for t in PROMO_TASKS if t[2]=="核心"))     # 30.00
PKG_NONCORE = hr(PKG_STANDARD - PKG_CORE)                                       # 26.00
PKG_REMEDIED = hr(PKG_CORE + PKG_NONCORE/2)                                     # 43.00
PKG_SLIM = PKG_CORE                                                             # 30.00
assert (PKG_STANDARD,PKG_CORE,PKG_NONCORE,PKG_REMEDIED,PKG_SLIM) == (hr("56.00"),hr("30.00"),hr("26.00"),hr("43.00"),hr("30.00"))

# ---------- 门店：id, 店名, 区域, 运营任务周人时预算(h), 编制(人), 上周实际运营人时(h) ----------
STORES = [
 ("S01","棉朵BloomBaby 静安寺店","华东一区",140.0,12,126.0),
 ("S02","棉朵BloomBaby 徐家汇店","华东一区",128.0,11,115.0),
 ("S03","棉朵BloomBaby 五角场店","华东一区",125.0,11,112.0),
 ("S04","棉朵BloomBaby 浦东世纪店","华东二区",135.0,13,121.0),
 ("S05","棉朵BloomBaby 张江店","华东二区",124.0,10,111.0),
 ("S06","棉朵BloomBaby 杨浦店","华东二区",120.0,10,108.0),
 ("S07","棉朵BloomBaby 普陀店","华东三区",110.0,9,99.0),
 ("S08","棉朵BloomBaby 长宁店","华东三区",108.0,9,97.0),
 ("S09","棉朵BloomBaby 虹口店","华东三区",90.0,8,81.0),
 ("S10","棉朵BloomBaby 嘉定店","华东四区",85.0,8,76.0),
 ("S11","棉朵BloomBaby 松江店","华东四区",110.0,9,99.0),
 ("S12","棉朵BloomBaby 青浦店","华东四区",100.0,8,90.0),
]
STORE_MAP = {s[0]: s for s in STORES}

# ---------- 例行任务执行台账：store -> {task_id: (按时完成, 逾期完成)}，缺省=计划全按时 ----------
PERF_OVERRIDES = {
 "S01":{"T10":(1,0)},
 "S02":{"T05":(1,1),"T10":(1,0)},
 "S03":{},
 "S04":{"T07":(2,0),"T08":(1,0),"T09":(1,1),"T10":(1,0)},
 "S05":{"T04":(6,0),"T05":(1,1),"T06":(0,0),"T08":(1,0),"T09":(1,0)},
 "S06":{"T04":(6,1),"T05":(1,0),"T06":(0,0),"T07":(2,0),"T08":(1,0),"T10":(1,0)},
 "S07":{"T05":(1,0),"T06":(0,0),"T07":(1,0),"T08":(0,0),"T09":(1,1),"T10":(1,0)},
 "S08":{"T05":(1,0),"T06":(0,0),"T07":(1,0),"T08":(0,0),"T09":(0,0),"T10":(0,1)},
 "S09":{"T04":(5,0),"T05":(1,0),"T06":(0,0),"T07":(1,0),"T08":(0,0),"T09":(0,0),"T10":(0,0)},
 "S10":{"T04":(6,0),"T05":(1,1),"T06":(0,0),"T07":(2,0),"T08":(1,0),"T09":(1,0),"T10":(1,0)},
 "S11":{"T04":(5,0),"T05":(0,0),"T06":(0,0),"T07":(0,0),"T08":(0,0),"T09":(0,0),"T10":(0,0)},
 "S12":{"T01":(5,0),"T04":(5,0),"T05":(0,0),"T06":(0,0),"T07":(0,0),"T08":(0,0),"T09":(0,0),"T10":(0,0)},
}

# ---------- 分级与TASK规则 ----------
GRADE_RULES = [
 ("优秀","执行率≥95%","例行任务全频次维持；启用标准大促包","TASK-A1","P1/P2/P3全部按计划频次执行"),
 ("良好","85%≤执行率<95%","P3可缓例行任务频次减半；启用标准大促包","TASK-A2","P3可缓任务频次×0.5；P1/P2维持"),
 ("预警","70%≤执行率<85%","P3例行任务暂停、P2一般任务频次减半；启用标准大促包；纳入次日复查","TASK-A3","P3可缓任务暂停；P2一般任务频次×0.5；P1维持"),
 ("落后","执行率<70%","全部例行任务暂停；仅启用精简大促包（核心3项）；纳入区域重点督导与整改闭环","TASK-A4","P1/P2/P3全部暂停；仅保留精简大促包核心3项"),
]
# grade -> (P1系数,P2系数,P3系数,例行基准人时,二级整改例行人时,大促包)
def grade_of(rate):
    if rate >= 0.95: return "优秀"
    if rate >= 0.85: return "良好"
    if rate >= 0.70: return "预警"
    return "落后"
GRADE_PARAMS = {
 "优秀":(hr("1"),hr("1"),hr("1"),ROUTINE_HOURS,hr("62.00"),"标准大促包"),
 "良好":(hr("1"),hr("1"),hr("0.5"),hr("68.00"),hr("56.40"),"标准大促包"),
 "预警":(hr("1"),hr("0.5"),hr("0"),hr("50.80"),hr("45.00"),"标准大促包"),
 "落后":(hr("0"),hr("0"),hr("0"),hr("0"),hr("0"),"精简大促包"),
}
for g,(c1,c2,c3,rh,rh2,pkg) in GRADE_PARAMS.items():
    assert rh == hr(PLAN_HOURS["P1核心"]*c1 + PLAN_HOURS["P2一般"]*c2 + PLAN_HOURS["P3可缓"]*c3)
    assert rh2 == hr(PLAN_HOURS["P1核心"]*c1 + PLAN_HOURS["P2一般"]*c2/2 + PLAN_HOURS["P3可缓"]*c3)
PKG_HOURS_TABLE = {"标准大促包":PKG_STANDARD,"精简大促包":PKG_SLIM}

# ---------- 台账与门店汇总 ----------
LEDGER = []   # (store_id, task_id, priority, plan, on_time, overdue, missed)
for sid, name, region, budget, staff, actual in STORES:
    for tid_, tname, prio, freq, plan, hours in TASKS:
        ot, od = PERF_OVERRIDES.get(sid, {}).get(tid_, (plan, 0))
        assert 0 <= ot and ot + od <= plan, (sid, tid_, ot, od, plan)
        LEDGER.append(dict(store=sid, task=tid_, name=tname, prio=prio, plan=plan,
                           on_time=ot, overdue=od, missed=plan-ot-od))
assert len(LEDGER) == 120

STORES_OUT = {}
for sid, name, region, budget, staff, actual in STORES:
    rows = [r for r in LEDGER if r["store"] == sid]
    plan_t = sum(r["plan"] for r in rows)
    ot_t = sum(r["on_time"] for r in rows)
    od_t = sum(r["overdue"] for r in rows)
    ms_t = sum(r["missed"] for r in rows)
    assert plan_t == PLAN_TOTAL == 40
    rate = ot_t / plan_t
    grade = grade_of(rate)
    c1,c2,c3,rh,rh2,pkg = GRADE_PARAMS[grade]
    pkg_base = PKG_HOURS_TABLE[pkg]
    pkg_remedied = PKG_REMEDIED if pkg == "标准大促包" else PKG_SLIM
    h0 = hr(rh + pkg_base)          # 一级前需求
    h1 = hr(rh + pkg_remedied)      # 一级整改后（大促非核心减半）
    h2 = hr(rh2 + pkg_remedied)     # 二级整改后（例行P2再减半）
    budget_d = hr(budget)
    if h0 <= budget_d: stage = 0
    elif h1 <= budget_d: stage = 1
    elif h2 <= budget_d: stage = 2
    else: stage = 3
    routine_eff = rh2 if stage >= 2 else rh
    pkg_eff = pkg_remedied if stage >= 1 else pkg_base
    final_h = hr(routine_eff + pkg_eff)
    assert final_h == (h0 if stage==0 else h1 if stage==1 else h2)
    gap = hr(max(final_h - budget_d, D("0")))
    if grade == "落后":
        closed, closed_text = "闭环", "闭环"
    elif stage == 3:
        closed, closed_text = "未闭环", "未闭环"
    elif stage == 0:
        closed, closed_text = "不适用", "无需整改"
    else:
        closed, closed_text = "闭环", "闭环"
    remedy = ("例行任务全暂停、启用精简大促包（核心3项）；纳入区域运营经理次周重点督导，店长提交整改台账" if grade=="落后"
              else "—" if stage==0
              else "大促包非核心任务（库存前置/会员加密/数据复盘）执行频次减半" if stage==1
              else "在一级整改基础上，例行P2一般任务频次再减半" if stage==2
              else "一级、二级整改后仍超支，提交区域运营总监审批追加人时预算")
    owner = ("区域运营总监" if stage==3 else "区域运营经理" if grade=="落后"
             else "门店店长（区域运营经理复核）" if stage>=1 else "门店店长")
    sla = 3 if grade == "落后" else 1
    due = BASE_DATE + timedelta(days=sla)
    freq_coef = {"P1核心":c1,"P2一般":c2 if stage<2 else hr(c2/2),"P3可缓":c3}
    STORES_OUT[sid] = dict(id=sid,name=name,region=region,budget=budget_d,staff=staff,actual_h=hr(actual),
        plan_total=plan_t,on_time=ot_t,overdue=od_t,missed=ms_t,rate=rate,grade=grade,
        routine_base=rh,routine_eff=routine_eff,pkg_name=pkg,pkg_base=pkg_base,pkg_eff=pkg_eff,
        h0=h0,h1=h1,h2=h2,stage=stage,final_h=final_h,gap=gap,closed=closed_text,remedy=remedy,
        owner=owner,sla=sla,due=due,freq_coef=freq_coef)

CNT = Counter(s["grade"] for s in STORES_OUT.values())
STAGE_CNT = Counter(s["stage"] for s in STORES_OUT.values())
CLOSED_CNT = Counter(s["closed"] for s in STORES_OUT.values())
assert {g:CNT[g] for g in ("优秀","良好","预警","落后")} == {"优秀":3,"良好":3,"预警":4,"落后":2}
assert len(LEDGER)==120 and sum(s["plan_total"] for s in STORES_OUT.values())==480
TOT = dict(plan=sum(s["plan_total"] for s in STORES_OUT.values()),
           on_time=sum(s["on_time"] for s in STORES_OUT.values()),
           overdue=sum(s["overdue"] for s in STORES_OUT.values()),
           missed=sum(s["missed"] for s in STORES_OUT.values()))
assert (TOT["plan"],TOT["on_time"],TOT["overdue"],TOT["missed"]) == (480,395,7,78)
assert TOT["on_time"]+TOT["overdue"]+TOT["missed"] == TOT["plan"]
BUDGET_TOT = hr(sum(s["budget"] for s in STORES_OUT.values()))
H0_TOT = hr(sum(s["h0"] for s in STORES_OUT.values()))
FINAL_TOT = hr(sum(s["final_h"] for s in STORES_OUT.values()))
OVER_STORES = [s for s in STORES_OUT.values() if s["h0"] > s["budget"]]
OVER_AMT = hr(sum(s["h0"]-s["budget"] for s in OVER_STORES))
UNClosed = [s for s in STORES_OUT.values() if s["closed"]=="未闭环"]
assert (BUDGET_TOT,H0_TOT,FINAL_TOT) == (hr("1375.00"),hr("1248.00"),hr("1171.40"))
assert len(OVER_STORES)==5 and OVER_AMT==hr("48.80")
assert len(UNClosed)==1 and UNClosed[0]["id"]=="S10" and UNClosed[0]["gap"]==hr("3.00")
assert {s["closed"] for s in STORES_OUT.values()} <= {"闭环","无需整改","未闭环"}
assert CLOSED_CNT == Counter({"闭环":6,"无需整改":5,"未闭环":1})
assert STAGE_CNT == Counter({0:7,1:3,2:1,3:1})
REMEDY_STORES = [s for s in STORES_OUT.values() if s["stage"]>=1 or s["grade"]=="落后"]
assert len(REMEDY_STORES)==7
assert hr(H0_TOT-FINAL_TOT)==hr("76.60")
OVERALL_RATE = TOT["on_time"]/TOT["plan"]
assert abs(OVERALL_RATE - 395/480) < 1e-12
rate_values=[s["rate"] for s in STORES_OUT.values()]
rate_mean=sum(rate_values)/len(rate_values)
rate_stdev=(sum((x-rate_mean)**2 for x in rate_values)/(len(rate_values)-1))**0.5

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

def sheet_table(wb,name,title,headers,rows,widths=None,fmts=None,notes=None,start_row=3):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1,1,title).font = TF
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
    hr_ = start_row
    for j,h in enumerate(headers,1): put(ws,hr_,j,h,bold=True,fill=HDR)
    ws.row_dimensions[hr_].height = 32
    for i,row in enumerate(rows,start_row+1):
        for j,v in enumerate(row,1): put(ws,i,j,v,fmt=(fmts or {}).get(j))
    if widths: autowidth(ws,widths)
    if notes:
        for k,n in enumerate(notes,start_row+1+len(rows)):
            ws.cell(k,1,n).font = NF
            ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=len(headers))
    wrap_all(ws,1)
    ws.freeze_panes = f"A{start_row+1}"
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

# ================= attachments =================
# 附件01 任务调整任务书与规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"任务书",f"{ENTITY} · 大促冲刺周门店运营任务调整任务书",["项目","内容"],[
 ["任务名称","618大促冲刺周门店运营任务动态调整"],["责任主体",f"{COMPANY}（品牌：{ENTITY}）"],
 ["数据周期","2026-06-08至2026-06-14（例行任务执行统计周）"],["调整基准日","2026-06-15（周一）"],
 ["大促冲刺期","2026-06-16至2026-06-20"],["调整对象","华东区12家门店×10项例行任务=120个任务实例"],
 ["输出交付物","门店运营任务动态调整报告.xlsx"],["统计口径","按时完成/计划次数=任务执行率；逾期完成不计入按时口径；人时单位为小时"]],
 [22,110])
sheet_table(wb,"分级与TASK规则",f"{ENTITY} · 执行率分级与TASK规则",["分级","执行率阈值","TASK规则编号","调整动作摘要"],[
 [r[0],r[1],r[3],r[2]] for r in GRADE_RULES],
 [10,22,12,80])
sheet_table(wb,"人时预算规则",f"{ENTITY} · 人时预算与整改阶梯",["规则","口径","闭环判定"],[
 ["TASK-B1 人时预算校验","调整后人时需求=例行任务调整后人时+大促包人时；与门店运营任务周人时预算比对","需求≤预算则通过"],
 ["TASK-B2 一级整改","大促包非核心任务（库存前置/会员加密/数据复盘）执行频次减半","整改后≤预算即闭环"],
 ["TASK-B3 二级整改","例行P2一般任务频次在等级基础上再减半","整改后≤预算即闭环"],
 ["TASK-B4 三级未闭环","一级、二级整改后仍超支","提交区域运营总监审批追加人时预算"],
 ["落后门店整改","例行任务全暂停、仅启用精简大促包、纳入区域重点督导","措施登记+人时校验通过即闭环"]],
 [16,80,60])
save_cached(wb,os.path.join(ATT,"附件01_任务调整任务书与规则.xlsx"))

# 附件02 门店例行任务执行台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
rows=[[r["store"],STORE_MAP[r["store"]][1],r["task"],r["name"],r["prio"],r["plan"],r["on_time"],r["overdue"],r["missed"],"门店任务系统自动采集"] for r in LEDGER]
sheet_table(wb,"任务执行明细",f"{ENTITY} · 例行任务执行台账（{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}）",
 ["门店ID","店名","任务ID","任务名称","优先级","计划次数","按时完成","逾期完成","未完成次数","数据来源"],rows,
 [10,26,10,24,10,10,10,10,12,22],{6:INT,7:INT,8:INT,9:INT},
 ["计划次数为任务目录周计划口径；按时完成=计划期内按时办结次数；逾期完成=计划期内办结但超时；未完成=计划-按时-逾期。"],start_row=3)
sheet_table(wb,"任务目录",f"{ENTITY} · 例行任务目录（10项）",
 ["任务ID","任务名称","优先级","频次口径","计划次数/周","单次人时(h)","周计划人时(h)"],
 [[t[0],t[1],t[2],t[3],t[4],t[5],(f"=E{i+4}*F{i+4}",float(hr(t[4]*t[5])))] for i,t in enumerate(TASKS)],
 [10,26,10,12,12,12,14],{5:INT,6:NUM2,7:NUM2},
 ["周计划人时=计划次数×单次人时；P1核心/P2一般/P3可缓三档决定频次调整系数。"],start_row=3)
save_cached(wb,os.path.join(ATT,"附件02_门店例行任务执行台账.xlsx"))

# 附件03 大促任务包与启用规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"大促任务包",f"{ENTITY} · 618大促任务包明细（{PROMO_START.isoformat()}至{PROMO_END.isoformat()}）",
 ["任务ID","任务名称","属性","计划次数","单次人时(h)","周人时(h)"],
 [[t[0],t[1],t[2],t[3],t[4],(f"=D{i+4}*E{i+4}",float(hr(t[3]*t[4])))] for i,t in enumerate(PROMO_TASKS)],
 [10,30,10,10,12,12],{4:INT,5:NUM2,6:NUM2},
 ["核心3项=P-01/P-03/P-05；非核心3项=P-02/P-04/P-06；一级整改将非核心频次减半。"],start_row=3)
sheet_table(wb,"启用规则",f"{ENTITY} · 大促包启用与人时口径",["包类型","启用条件","包含任务","周人时(h)"],[
 ["标准大促包","执行率≥70%（优秀/良好/预警）门店启用","全部6项大促任务",float(PKG_STANDARD)],
 ["精简大促包","执行率<70%（落后）门店启用","仅核心3项：陈列/价签/客诉值守",float(PKG_SLIM)],
 ["标准大促包·一级整改","标准包门店人时超支时启用","非核心3项频次减半",float(PKG_REMEDIED)],
 ["精简大促包·一级整改","精简包门店人时超支时启用","同精简包，无进一步压缩",float(PKG_SLIM)]],
 [22,44,52,12],{4:NUM2},
 ["大促包启用与例行任务处理互斥联动：落后门店例行任务全暂停，仅保留精简大促包。"],start_row=3)
save_cached(wb,os.path.join(ATT,"附件03_大促任务包与启用规则.xlsx"))

# 附件04 门店人时预算与编制台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"门店预算台账",f"{ENTITY} · 门店运营任务人时预算台账",
 ["门店ID","店名","区域","运营任务周人时预算(h)","班次编制(人)","上周实际运营人时(h)","备注"],
 [[s[0],s[1],s[2],s[3],s[4],s[5],"大促周预算含加班上限内口径"] for s in STORES],
 [10,28,10,18,12,16,30],{4:NUM2,5:INT,6:NUM2},
 ["预算为运营任务口径（例行任务+大促任务包），非门店全员排班总工时；超支须按整改阶梯闭环。"],start_row=3)
sheet_table(wb,"编制说明",f"{ENTITY} · 门店编制与区域分布",["区域","门店数","编制合计(人)","预算合计(h)"],[
 ["华东一区",3,34,393.0],["华东二区",3,33,379.0],["华东三区",3,26,308.0],["华东四区",3,25,295.0]],
 [12,10,14,12],{3:INT,4:NUM2},
 ["华东四区含嘉定/松江/青浦3家，预算相对紧张，是本次人时校验重点区域。"],start_row=3)
save_cached(wb,os.path.join(ATT,"附件04_门店人时预算与编制台账.xlsx"))

# 附件05 调整动作库与整改闭环规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"动作库",f"{ENTITY} · 调整动作库（TASK规则）",["编号","名称","触发条件","调整动作","SLA","责任人"],[
 ["TASK-A1","优秀门店维持","执行率≥95%","例行全频次维持+标准大促包",1,"门店店长"],
 ["TASK-A2","良好门店降频","85%≤执行率<95%","P3可缓例行任务频次×0.5+标准大促包",1,"门店店长"],
 ["TASK-A3","预警门店压缩","70%≤执行率<85%","P3例行暂停、P2例行×0.5+标准大促包+次日复查",1,"门店店长（区域复核）"],
 ["TASK-A4","落后门店整改","执行率<70%","例行全暂停+精简大促包+区域重点督导",3,"区域运营经理"],
 ["TASK-B1","人时预算校验","调整后需求>门店预算","进入整改阶梯",1,"门店店长"],
 ["TASK-B2","一级整改","一级前超支","大促包非核心任务频次减半",1,"门店店长"],
 ["TASK-B3","二级整改","一级后仍超支","例行P2任务频次再减半",1,"门店店长"],
 ["TASK-B4","三级未闭环","二级后仍超支","提交区域运营总监审批追加人时预算",1,"区域运营总监"]],
 [12,16,30,60,8,20],{5:INT},start_row=3)
sheet_table(wb,"整改闭环规则",f"{ENTITY} · 整改闭环判定口径",["项目","口径","闭环要求"],[
 ["整改触发","执行率<70%（落后）或一级前人时需求>预算","两类触发均须登记整改台账"],
 ["闭环判定","落后门店：措施登记+人时校验通过；超支门店：整改后人时≤预算","未闭环须给出追加预算缺口"],
 ["追加预算","三级未闭环门店提交区域运营总监审批，缺口=整改后人时-预算","审批通过前任务按二级整改口径执行"],
 ["复查要求","落后门店SLA 3天复查执行率；其余整改SLA 1天","复查结果纳入下周执行率分级"]],
 [14,56,64],start_row=3)
save_cached(wb,os.path.join(ATT,"附件05_调整动作库与整改闭环规则.xlsx"))

# ================= deliverable =================
EXPECT.clear()  # 交付物校验只跟踪本工作簿公式
DET="门店任务执行明细"; JD="门店逐项判定"; OV="调整结论总览"; RL="任务目录与规则"
wb=openpyxl.Workbook(); wb.remove(wb.active)

# ---- 任务目录与规则（规则查表区，供VLOOKUP）----
ws=wb.create_sheet(RL)
ws.cell(1,1,f"{ENTITY} · 例行任务目录与分级规则").font=TF; ws.merge_cells("A1:K1")
for j,h in enumerate(["任务ID","任务名称","优先级","频次口径","计划次数/周","单次人时(h)","周计划人时(h)"],1): put(ws,3,j,h,bold=True,fill=HDR)
for i,t in enumerate(TASKS,4):
    put(ws,i,1,t[0]); put(ws,i,2,t[1]); put(ws,i,3,t[2]); put(ws,i,4,t[3]); put(ws,i,5,t[4],fmt=INT); put(ws,i,6,t[5],fmt=NUM2)
    put(ws,i,7,(f"=E{i}*F{i}",float(hr(t[4]*t[5]))),fmt=NUM2)
put(ws,15,1,"分级阈值与TASK规则（VLOOKUP查表）",bold=True); ws.merge_cells("A15:K15")
gh=["分级","执行率下限","执行率上限","P1系数","P2系数","P3系数","例行周人时(h)","二级整改例行人时(h)","大促任务包","TASK调整动作","例行任务处理"]
for j,h in enumerate(gh,1): put(ws,16,j,h,bold=True,fill=HDR)
grade_rows={"优秀":4,"良好":5,"预警":6,"落后":7}   # relative to header row16 -> data rows 17-20
GRADES=["优秀","良好","预警","落后"]
for i,g in enumerate(GRADES):
    r=17+i; thr=GRADE_RULES[i]; prm=GRADE_PARAMS[g]
    put(ws,r,1,g); put(ws,r,2,{"优秀":0.95,"良好":0.85,"预警":0.70,"落后":0.0}[g])
    put(ws,r,3,{"优秀":1.00,"良好":0.95,"预警":0.85,"落后":0.70}[g])
    put(ws,r,4,float(prm[0])); put(ws,r,5,float(prm[1])); put(ws,r,6,float(prm[2]))
    put(ws,r,7,float(prm[3]),fmt=NUM2); put(ws,r,8,float(prm[4]),fmt=NUM2)
    put(ws,r,9,prm[5]); put(ws,r,10,thr[3]); put(ws,r,11,thr[4])
put(ws,22,1,"大促包人时汇总（VLOOKUP查表）",bold=True); ws.merge_cells("A22:C22")
for j,h in enumerate(["包名称","基准周人时(h)","一级整改周人时(h)"],1): put(ws,23,j,h,bold=True,fill=HDR)
for i,(pkg,b,rmd) in enumerate([("标准大促包",PKG_STANDARD,PKG_REMEDIED),("精简大促包",PKG_SLIM,PKG_SLIM)],24):
    put(ws,i,1,pkg); put(ws,i,2,float(b),fmt=NUM2); put(ws,i,3,float(rmd),fmt=NUM2)
GRADE_RANGE=f"'{RL}'!$A$17:$K$20"; PKG_RANGE=f"'{RL}'!$A$24:$C$25"
put(ws,27,1,"人时预算与整改阶梯（规则）",bold=True); ws.merge_cells("A27:K27")
for k,(a,b) in enumerate([("校验口径","调整后人时需求=例行调整后人时+大促包生效人时；与门店运营任务周人时预算比对"),
 ("一级整改","大促包非核心任务（P-02/P-04/P-06）执行频次减半：标准包56.00→43.00h"),
 ("二级整改","例行P2一般任务频次在等级基础上再减半"),
 ("三级未闭环","一级、二级整改后仍超支：提交区域运营总监审批追加人时预算，缺口=整改后人时-预算"),
 ("落后门店","例行任务全暂停、仅启用精简大促包、纳入区域运营经理次周重点督导")],28):
    put(ws,k,1,a); put(ws,k,2,b); ws.merge_cells(start_row=k,start_column=2,end_row=k,end_column=11)
autowidth(ws,[14,26,10,12,12,12,14,16,12,34,40]); wrap_all(ws,1)

# ---- 门店任务执行明细 ----
ws=wb.create_sheet(DET)
ws.cell(1,1,f"{ENTITY} · 例行任务执行明细（{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}）").font=TF; ws.merge_cells("A1:J1")
dh=["门店ID","店名","任务ID","任务名称","优先级","计划次数","按时完成","逾期完成","未完成次数","任务执行率"]
for j,h in enumerate(dh,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,r in enumerate(LEDGER):
    row=i+4; sid=r["store"]
    put(ws,row,1,sid); put(ws,row,2,STORE_MAP[sid][1]); put(ws,row,3,r["task"]); put(ws,row,4,r["name"]); put(ws,row,5,r["prio"])
    put(ws,row,6,r["plan"],fmt=INT); put(ws,row,7,r["on_time"],fmt=INT); put(ws,row,8,r["overdue"],fmt=INT)
    put(ws,row,9,(f"=F{row}-G{row}-H{row}",r["missed"]),fmt=INT)
    put(ws,row,10,(f"=G{row}/MAX(F{row},1)",r["on_time"]/r["plan"] if r["plan"] else 0),fmt=PCT6)
put(ws,125,1,"门店汇总",bold=True); ws.merge_cells("A125:J125")
sh=["门店ID","计划合计","按时合计","逾期合计","未完成合计","按时执行率"]
for j,h in enumerate(sh,1): put(ws,126,j,h,bold=True,fill=HDR)
for i,s in enumerate(STORES_OUT.values()):
    row=127+i; sid=s["id"]
    put(ws,row,1,sid)
    put(ws,row,2,(f"=SUMIF($A$4:$A$123,A{row},$F$4:$F$123)",s["plan_total"]),fmt=INT)
    put(ws,row,3,(f"=SUMIF($A$4:$A$123,A{row},$G$4:$G$123)",s["on_time"]),fmt=INT)
    put(ws,row,4,(f"=SUMIF($A$4:$A$123,A{row},$H$4:$H$123)",s["overdue"]),fmt=INT)
    put(ws,row,5,(f"=SUMIF($A$4:$A$123,A{row},$I$4:$I$123)",s["missed"]),fmt=INT)
    put(ws,row,6,(f"=C{row}/B{row}",s["rate"]),fmt=PCT6)
put(ws,139,1,"合计",bold=True)
for col,letter in [(2,"B"),(3,"C"),(4,"D"),(5,"E")]:
    put(ws,139,col,(f"=SUM({letter}127:{letter}138)",TOT[{"B":"plan","C":"on_time","D":"overdue","E":"missed"}[letter]]),fmt=INT,bold=True)
put(ws,139,6,("=C139/B139",TOT["on_time"]/TOT["plan"]),fmt=PCT6,bold=True)
put(ws,141,1,"台账闭合校验",bold=True); ws.merge_cells("A141:F141")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,142,j,h,bold=True,fill=HDR)
dchecks=[
 ("任务实例总数","=COUNTA(A4:A123)",120,"=120",120,"12家×10项例行任务"),
 ("计划执行合计","=SUM(F4:F123)",480,"=B139",480,"每店40次×12家"),
 ("按时+逾期+未完成","=SUM(G4:G123)+SUM(H4:H123)+SUM(I4:I123)",480,"=SUM(F4:F123)",480,"三态闭合"),
 ("门店数","=COUNTA(A127:A138)",12,"=12",12,"汇总覆盖全部门店"),
 ("各店计划次数","=IF(AND(MIN(B127:B138)=40,MAX(B127:B138)=40),40,0)",40,"=40",40,"每店周计划均为40次"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(dchecks,143):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[10,26,10,24,10,10,10,10,12,12,10,10,10,10,12,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 门店逐项判定 ----
ws=wb.create_sheet(JD)
jh=["门店ID","店名","区域","计划执行总数","按时完成合计","逾期完成合计","未完成合计","门店执行率","分级","TASK调整动作","例行任务处理","大促任务包","例行基准人时(h)","大促包基准人时(h)","人时预算(h)","一级前需求H0","一级前校验","一级整改后H1","二级整改后H2","采用整改阶段","例行生效人时","大促生效人时","整改后人时合计","闭环状态","预算缺口","整改措施","责任人","SLA天数","整改截止日"]
ws.cell(1,1,f"{ENTITY} · 12家门店逐项判定（{BASE_DATE.isoformat()}基准）").font=TF; ws.merge_cells("A1:AC1")
for j,h in enumerate(jh,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,s in enumerate(STORES_OUT.values()):
    row=i+4; sid=s["id"]
    vals=[sid,s["name"],s["region"],
      (f"=SUMIF('{DET}'!$A$4:$A$123,A{row},'{DET}'!$F$4:$F$123)",s["plan_total"]),
      (f"=SUMIF('{DET}'!$A$4:$A$123,A{row},'{DET}'!$G$4:$G$123)",s["on_time"]),
      (f"=SUMIF('{DET}'!$A$4:$A$123,A{row},'{DET}'!$H$4:$H$123)",s["overdue"]),
      (f"=SUMIF('{DET}'!$A$4:$A$123,A{row},'{DET}'!$I$4:$I$123)",s["missed"]),
      (f"=E{row}/D{row}",s["rate"]),
      (f'=IF(H{row}>=0.95,"优秀",IF(H{row}>=0.85,"良好",IF(H{row}>=0.70,"预警","落后")))',s["grade"]),
      (f"=VLOOKUP(I{row},{GRADE_RANGE},10,FALSE)",next(r[3] for r in GRADE_RULES if r[0]==s["grade"])),
      (f"=VLOOKUP(I{row},{GRADE_RANGE},11,FALSE)",next(r[4] for r in GRADE_RULES if r[0]==s["grade"])),
      (f"=VLOOKUP(I{row},{GRADE_RANGE},9,FALSE)",s["pkg_name"]),
      (f"=VLOOKUP(I{row},{GRADE_RANGE},7,FALSE)",float(s["routine_base"])),
      (f"=VLOOKUP(L{row},{PKG_RANGE},2,FALSE)",float(s["pkg_base"])),
      float(s["budget"]),
      (f"=M{row}+N{row}",float(s["h0"])),
      (f'=IF(P{row}<=O{row},"通过","超支")',"通过" if s["h0"]<=s["budget"] else "超支"),
      (f"=M{row}+VLOOKUP(L{row},{PKG_RANGE},3,FALSE)",float(s["h1"])),
      (f"=VLOOKUP(I{row},{GRADE_RANGE},8,FALSE)+VLOOKUP(L{row},{PKG_RANGE},3,FALSE)",float(s["h2"])),
      (f"=IF(P{row}<=O{row},0,IF(R{row}<=O{row},1,IF(S{row}<=O{row},2,3)))",s["stage"]),
      (f"=IF(T{row}>=2,VLOOKUP(I{row},{GRADE_RANGE},8,FALSE),M{row})",float(s["routine_eff"])),
      (f"=IF(T{row}=0,N{row},VLOOKUP(L{row},{PKG_RANGE},3,FALSE))",float(s["pkg_eff"])),
      (f"=U{row}+V{row}",float(s["final_h"])),
      (f'=IF(I{row}="落后","闭环",IF(T{row}=3,"未闭环",IF(T{row}=0,"无需整改","闭环")))',s["closed"]),
      (f"=MAX(W{row}-O{row},0)",float(s["gap"])),
      (f'=IF(I{row}="落后","例行任务全暂停、启用精简大促包（核心3项）；纳入区域运营经理次周重点督导，店长提交整改台账",IF(T{row}=0,"—",IF(T{row}=1,"大促包非核心任务（库存前置/会员加密/数据复盘）执行频次减半",IF(T{row}=2,"在一级整改基础上，例行P2一般任务频次再减半","一级、二级整改后仍超支，提交区域运营总监审批追加人时预算"))))',s["remedy"]),
      (f'=IF(T{row}=3,"区域运营总监",IF(I{row}="落后","区域运营经理",IF(T{row}>=1,"门店店长（区域运营经理复核）","门店店长")))',s["owner"]),
      3 if s["grade"]=="落后" else 1,
      (f"='调整结论总览'!$B$3+AB{row}",to_excel(s["due"]))]
    fmts={4:INT,5:INT,6:INT,7:INT,8:PCT6,13:NUM2,14:NUM2,15:NUM2,16:NUM2,18:NUM2,19:NUM2,20:INT,21:NUM2,22:NUM2,23:NUM2,25:NUM2,28:INT,29:"yyyy-mm-dd"}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,16,1,"合计",bold=True)
for col,letter,exp,fmt in [(4,"D",TOT["plan"],INT),(5,"E",TOT["on_time"],INT),(6,"F",TOT["overdue"],INT),(7,"G",TOT["missed"],INT)]:
    put(ws,16,col,(f"=SUM({letter}4:{letter}15)",exp),fmt=fmt,bold=True)
put(ws,16,8,("=E16/D16",OVERALL_RATE),fmt=PCT6,bold=True)
put(ws,16,13,("=SUM(M4:M15)",628.0),fmt=NUM2,bold=True); put(ws,16,14,("=SUM(N4:N15)",620.0),fmt=NUM2,bold=True)
put(ws,16,15,("=SUM(O4:O15)",1375.0),fmt=NUM2,bold=True); put(ws,16,16,("=SUM(P4:P15)",1248.0),fmt=NUM2,bold=True)
put(ws,16,22,("=SUM(W4:W15)",1171.4),fmt=NUM2,bold=True); put(ws,16,25,("=SUM(Y4:Y15)",3.0),fmt=NUM2,bold=True)
put(ws,18,1,"判定闭合校验",bold=True); ws.merge_cells("A18:F18")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,19,j,h,bold=True,fill=HDR)
jchecks=[
 ("门店数","=COUNTA(A4:A15)",12,"=12",12,"12家全覆盖"),
 ("分级分布合计",'=COUNTIF(I4:I15,"优秀")+COUNTIF(I4:I15,"良好")+COUNTIF(I4:I15,"预警")+COUNTIF(I4:I15,"落后")',12,"=12",12,"3+3+4+2=12"),
 ("一级前超支门店",'=COUNTIF(Q4:Q15,"超支")',5,"=5",5,"S02/S03/S06/S09/S10"),
 ("闭环状态合计",'=COUNTIF(X4:X15,"闭环")+COUNTIF(X4:X15,"无需整改")+COUNTIF(X4:X15,"未闭环")',12,"=12",12,"6+5+1=12"),
 ("整改后人时=例行+大促",'=SUM(W4:W15)-SUM(U4:U15)-SUM(V4:V15)',0,"=0",0,"逐店勾稽差=0"),
 ("一级前需求=例行+大促",'=SUM(P4:P15)-SUM(M4:M15)-SUM(N4:N15)',0,"=0",0,"H0=例行基准+大促基准"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(jchecks,20):
    put(ws,row,1,name); put(ws,row,2,(lf,lv if lv<10 else lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[10,26,10,12,12,12,12,12,10,30,34,12,14,14,12,14,12,14,14,10,12,12,14,12,12,60,18,10,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 人时预算勾稽 ----
ws=wb.create_sheet("人时预算勾稽")
fh=["门店ID","店名","分级","例行基准人时","大促包基准人时","一级前需求H0","一级整改后H1","二级整改后H2","人时预算","一级前超支","一级后超支","二级后超支","采用阶段","整改后人时","预算余量/缺口","闭环状态","小时校验","说明"]
ws.cell(1,1,f"{ENTITY} · 人时预算三级整改勾稽").font=TF; ws.merge_cells("A1:R1")
for j,h in enumerate(fh,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,s in enumerate(STORES_OUT.values()):
    row=i+4; sid=s["id"]; src=i+4
    vals=[sid,s["name"],
      (f"='{JD}'!I{src}",s["grade"]),
      (f"='{JD}'!M{src}",float(s["routine_base"])),
      (f"='{JD}'!N{src}",float(s["pkg_base"])),
      (f"='{JD}'!P{src}",float(s["h0"])),
      (f"='{JD}'!R{src}",float(s["h1"])),
      (f"='{JD}'!S{src}",float(s["h2"])),
      (f"='{JD}'!O{src}",float(s["budget"])),
      (f"=MAX(F{row}-I{row},0)",float(max(s["h0"]-s["budget"],D("0")))),
      (f"=MAX(G{row}-I{row},0)",float(max(s["h1"]-s["budget"],D("0")))),
      (f"=MAX(H{row}-I{row},0)",float(max(s["h2"]-s["budget"],D("0")))),
      (f"='{JD}'!T{src}",s["stage"]),
      (f"='{JD}'!W{src}",float(s["final_h"])),
      (f"=I{row}-N{row}",float(s["budget"]-s["final_h"])),
      (f"='{JD}'!X{src}",s["closed"]),
      (f'=IF(N{row}<=I{row},"通过","未闭环")',"通过" if s["final_h"]<=s["budget"] else "未闭环"),
      ("三级未闭环" if s["stage"]==3 else "一级整改闭环" if s["stage"]==1 else "二级整改闭环" if s["stage"]==2 else ("落后执行整改" if s["grade"]=="落后" else "无需整改"))]
    fmts={4:NUM2,5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:NUM2,11:NUM2,12:NUM2,13:INT,14:NUM2,15:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,16,1,"合计",bold=True)
for col,letter,exp in [(6,"F",1248.0),(7,"G",1118.0),(8,"H",1025.2),(9,"I",1375.0),(14,"N",1171.4)]:
    put(ws,16,col,(f"=SUM({letter}4:{letter}15)",exp),fmt=NUM2,bold=True)
put(ws,16,10,("=SUM(J4:J15)",48.8),fmt=NUM2,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,18,j,h,bold=True,fill=HDR)
hchecks=[
 ("H0=例行基准+大促基准","=SUM(F4:F15)-SUM(D4:D15)-SUM(E4:E15)",0,"=0",0,"逐店与合计均勾稽"),
 ("一级后超支≤一级前","=IF(SUM(K4:K15)<=SUM(J4:J15),1,0)",1,"=1",1,"整改单调不增"),
 ("整改节省合计","=SUM(F4:F15)-SUM(N4:N15)",76.6,"=76.6",76.6,"1248.00-1171.40"),
 ("未闭环缺口","=SUMIF(M4:M15,3,N4:N15)-SUMIF(M4:M15,3,I4:I15)",3.0,"=3.0",3.0,"S10需追加3.00h"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(hchecks,19):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[10,26,10,14,14,14,14,14,12,12,12,12,10,14,14,12,12,44]); wrap_all(ws,1)

# ---- 频次调整明细 ----
ws=wb.create_sheet("频次调整明细")
fh2=["门店ID","店名","优先级","基准周人时(h)","频次系数","调整后人时(h)","分级","采用阶段","说明"]
ws.cell(1,1,f"{ENTITY} · 例行任务频次调整明细（按优先级×门店）").font=TF; ws.merge_cells("A1:I1")
for j,h in enumerate(fh2,1): put(ws,3,j,h,bold=True,fill=HDR)
prios=[("P1核心",39.2),("P2一般",23.2),("P3可缓",11.2)]
ri=4
for i,s in enumerate(STORES_OUT.values()):
    src=i+4
    for prio,bh in prios:
        put(ws,ri,1,s["id"]); put(ws,ri,2,s["name"]); put(ws,ri,3,prio)
        put(ws,ri,4,bh,fmt=NUM2)
        coef_formula=(f"=IF(C{ri}=\"P1核心\",VLOOKUP('{JD}'!I{src},{GRADE_RANGE},4,FALSE),IF(C{ri}=\"P2一般\",VLOOKUP('{JD}'!I{src},{GRADE_RANGE},5,FALSE),VLOOKUP('{JD}'!I{src},{GRADE_RANGE},6,FALSE)))*IF(AND(C{ri}=\"P2一般\",'{JD}'!T{src}>=2),0.5,1)")
        coef_val=s["freq_coef"][prio]
        put(ws,ri,5,(coef_formula,float(coef_val)))
        put(ws,ri,6,(f"=D{ri}*E{ri}",float(hr(bh*float(coef_val)))),fmt=NUM2)
        put(ws,ri,7,(f"='{JD}'!I{src}",s["grade"]))
        put(ws,ri,8,(f"='{JD}'!T{src}",s["stage"]),fmt=INT)
        note={"P1核心":"核心任务","P2一般":"一般任务（预警减半/二级再减半）","P3可缓":"可缓任务（良好减半/预警暂停）"}[prio]
        put(ws,ri,9,note)
        ri+=1
put(ws,ri+1,1,"合计",bold=True)
put(ws,ri+1,4,("=SUM(D4:D39)",883.2),fmt=NUM2,bold=True); put(ws,ri+1,6,("=SUM(F4:F39)",616.4),fmt=NUM2,bold=True)
autowidth(ws,[10,26,10,14,10,14,10,10,40]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 整改闭环台账 ----
ws=wb.create_sheet("整改闭环台账")
kh=["门店ID","店名","触发类型","采用阶段","整改措施","调整后人时需求","整改闭环人时","人时预算","整改后缺口","闭环状态","责任人","截止日","复核要求"]
ws.cell(1,1,f"{ENTITY} · 整改闭环台账（{len(REMEDY_STORES)}家）").font=TF; ws.merge_cells("A1:M1")
for j,h in enumerate(kh,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,s in enumerate(REMEDY_STORES):
    row=i+4; src=STORES_OUT and [k for k,v in STORES_OUT.items()].index(s["id"])+4
    vals=[s["id"],s["name"],
      (f"=IF('{JD}'!I{src}=\"落后\",\"执行落后整改\",\"人时超支整改\")","执行落后整改" if s["grade"]=="落后" else "人时超支整改"),
      (f"=IF('{JD}'!I{src}=\"落后\",\"落后执行整改\",IF('{JD}'!T{src}=1,\"一级整改\",IF('{JD}'!T{src}=2,\"二级整改\",\"三级未闭环\")))","落后执行整改" if s["grade"]=="落后" else {1:"一级整改",2:"二级整改",3:"三级未闭环"}[s["stage"]]),
      (f"='{JD}'!Z{src}",s["remedy"]),
      (f"='{JD}'!P{src}",float(s["h0"])),
      (f"='{JD}'!W{src}",float(s["final_h"])),
      (f"='{JD}'!O{src}",float(s["budget"])),
      (f"='{JD}'!Y{src}",float(s["gap"])),
      (f"='{JD}'!X{src}",s["closed"]),
      (f"='{JD}'!AA{src}",s["owner"]),
      (f"='{JD}'!AC{src}",to_excel(s["due"])),
      "落后门店次周复查执行率；超支门店闭环后复核人时台账" if s["grade"]!="落后" else "次周复查例行任务恢复与执行率分级"]
    fmts={6:NUM2,7:NUM2,8:NUM2,9:NUM2,12:"yyyy-mm-dd"}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,12,1,"未闭环缺口合计",bold=True); put(ws,12,9,("=SUM(I4:I10)",3.0),fmt=NUM2,bold=True)
autowidth(ws,[10,26,14,12,60,14,14,12,12,10,20,12,40]); wrap_all(ws,1)

# ---- 调整执行队列 ----
ws=wb.create_sheet("调整执行队列")
qh=["门店ID","店名","分级","门店执行率","TASK调整动作","例行任务处理","大促任务包","例行生效人时","大促生效人时","人时需求","预算","校验","闭环状态","责任人","SLA天数","截止日","优先级"]
ws.cell(1,1,f"{ENTITY} · 大促冲刺周任务调整执行队列").font=TF; ws.merge_cells("A1:Q1")
for j,h in enumerate(qh,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,s in enumerate(STORES_OUT.values()):
    row=i+4; src=i+4
    vals=[s["id"],s["name"],
      (f"='{JD}'!I{src}",s["grade"]),(f"='{JD}'!H{src}",s["rate"]),
      (f"='{JD}'!J{src}",next(r[3] for r in GRADE_RULES if r[0]==s["grade"])),
      (f"='{JD}'!K{src}",next(r[4] for r in GRADE_RULES if r[0]==s["grade"])),
      (f"='{JD}'!L{src}",s["pkg_name"]),
      (f"='{JD}'!U{src}",float(s["routine_eff"])),(f"='{JD}'!V{src}",float(s["pkg_eff"])),
      (f"='{JD}'!W{src}",float(s["final_h"])),(f"='{JD}'!O{src}",float(s["budget"])),
      (f'=IF(J{row}<=K{row},"通过","超支")',"通过" if s["final_h"]<=s["budget"] else "超支"),
      (f"='{JD}'!X{src}",s["closed"]),(f"='{JD}'!AA{src}",s["owner"]),
      (f"='{JD}'!AB{src}",s["sla"]),(f"='{JD}'!AC{src}",to_excel(s["due"])),
      (f"=IF(C{row}=\"落后\",1,IF('{JD}'!T{src}=3,2,IF('{JD}'!T{src}>=1,3,IF(C{row}=\"预警\",4,5))))",
       1 if s["grade"]=="落后" else 2 if s["stage"]==3 else 3 if s["stage"]>=1 else 4 if s["grade"]=="预警" else 5)]
    fmts={4:PCT6,8:NUM2,9:NUM2,10:NUM2,11:NUM2,15:INT,16:"yyyy-mm-dd",17:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,16,1,"优先级分布",bold=True); ws.merge_cells("A16:Q16")
prio_dist=Counter(1 if s["grade"]=="落后" else 2 if s["stage"]==3 else 3 if s["stage"]>=1 else 4 if s["grade"]=="预警" else 5 for s in STORES_OUT.values())
for k,p in enumerate([1,2,3,4,5],17):
    put(ws,k,1,f"优先级{p}"); put(ws,k,2,(f'=COUNTIF($Q$4:$Q$15,{p})',prio_dist[p]),fmt=INT)
put(ws,22,1,"合计",bold=True); put(ws,22,2,("=SUM(B17:B21)",12),fmt=INT)
autowidth(ws,[10,26,10,12,30,34,12,12,12,12,10,10,10,20,10,12,8]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 调整结论总览 ----
ws=wb.create_sheet(OV)
ws.cell(1,1,f"{ENTITY} · 大促冲刺周门店运营任务动态调整报告").font=TF; ws.merge_cells("A1:G1")
for row,label,val,fmt in [
 (3,"调整基准日",BASE_DATE,"yyyy-mm-dd"),(4,"例行任务数据周期起",PERIOD_START,"yyyy-mm-dd"),(5,"例行任务数据周期止",PERIOD_END,"yyyy-mm-dd"),
 (6,"大促冲刺期起",PROMO_START,"yyyy-mm-dd"),(7,"大促冲刺期止",PROMO_END,"yyyy-mm-dd"),
 (8,"执行率口径","按时完成/计划次数；逾期完成不计入按时",None),(9,"分级阈值","优秀≥95%/良好≥85%/预警≥70%/落后<70%",None),
 (10,"每店周计划执行",PLAN_TOTAL,INT),(11,"人时预算口径","运营任务周人时预算，含加班上限",None)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,13,j,h,bold=True,fill=HDR)
overview=[
 ["门店数",("=COUNTA('"+JD+"'!A4:A15)",12),"华东区12家"],
 ["例行任务实例",("=COUNTA('"+DET+"'!A4:A123)",120),"12家×10项"],
 ["计划执行总次数",("=SUM('"+DET+"'!F4:F123)",480),"每店40次"],
 ["按时完成次数",("=SUM('"+DET+"'!G4:G123)",395),"逾期不计入按时"],
 ["逾期完成次数",("=SUM('"+DET+"'!H4:H123)",7),"办结但超时"],
 ["未完成次数",("=SUM('"+DET+"'!I4:I123)",78),"计划-按时-逾期"],
 ["整体按时执行率",("=SUM('"+DET+"'!G4:G123)/SUM('"+DET+"'!F4:F123)",OVERALL_RATE),"395/480"],
 ["优秀门店数",('=COUNTIF(\''+JD+'\'!I4:I15,"优秀")',3),"TASK-A1"],
 ["良好门店数",('=COUNTIF(\''+JD+'\'!I4:I15,"良好")',3),"TASK-A2"],
 ["预警门店数",('=COUNTIF(\''+JD+'\'!I4:I15,"预警")',4),"TASK-A3"],
 ["落后门店数",('=COUNTIF(\''+JD+'\'!I4:I15,"落后")',2),"TASK-A4"],
 ["标准大促包门店",('=COUNTIF(\''+JD+'\'!L4:L15,"标准大促包")',10),"优秀+良好+预警"],
 ["精简大促包门店",('=COUNTIF(\''+JD+'\'!L4:L15,"精简大促包")',2),"落后门店"],
 ["一级前人时需求合计",("=SUM('"+JD+"'!P4:P15)",1248.0),"例行+大促基准"],
 ["人时预算合计",("=SUM('"+JD+"'!O4:O15)",1375.0),"12家预算"],
 ["一级前超支门店",('=COUNTIF(\''+JD+'\'!Q4:Q15,"超支")',5),"S02/S03/S06/S09/S10"],
 ["一级前超支人时",("='人时预算勾稽'!J16",48.8),"五级阶梯起点"],
 ["整改后人时需求合计",("=SUM('"+JD+"'!W4:W15)",1171.4),"三级阶梯终点"],
 ["人时压缩节省",("='人时预算勾稽'!F16-'人时预算勾稽'!N16",76.6),"1248.00-1171.40"],
 ["整改闭环门店",('=COUNTIF(\''+JD+'\'!X4:X15,"闭环")',6),"含落后2家"],
 ["无需整改门店",('=COUNTIF(\''+JD+'\'!X4:X15,"无需整改")',5),"一级前即达标"],
 ["未闭环门店",('=COUNTIF(\''+JD+'\'!X4:X15,"未闭环")',1),"S10需追加3.00h"],
 ["追加人时预算需求",("=SUM('"+JD+"'!Y4:Y15)",3.0),"提交区域总监审批"],
]
for i,row in enumerate(overview,14):
    for j,v in enumerate(row,1):
        if j == 2:
            exp = v[1]
            fmt = PCT6 if isinstance(exp,float) and exp < 1 else (NUM2 if isinstance(exp,float) else INT)
            put(ws,i,j,v,fmt=fmt)
        else:
            put(ws,i,j,v)
put(ws,36,1,"门店执行率样本标准差",bold=True); put(ws,36,2,("=_xlfn.STDEV.S('"+JD+"'!H4:H15)",rate_stdev),fmt=PCT6)
put(ws,37,1,"分级分布",bold=True); ws.merge_cells("A37:G37")
for j,h in enumerate(["分级","门店数","占比","例行处理","大促包","整改阶段分布","说明"],1): put(ws,38,j,h,bold=True,fill=HDR)
for k,g in enumerate(GRADES,39):
    sids="、".join(s["id"] for s in STORES_OUT.values() if s["grade"]==g)
    stt=Counter(s["stage"] for s in STORES_OUT.values() if s["grade"]==g)
    stage_txt="、".join(f"{k2}家阶段{k1}" for k1,k2 in sorted(stt.items())) or "—"
    prm=GRADE_PARAMS[g]
    put(ws,k,1,g); put(ws,k,2,(f"=COUNTIF('{JD}'!I4:I15,A{k})",CNT[g]),fmt=INT); put(ws,k,3,(f"=B{k}/12",CNT[g]/12),fmt=PCT6)
    put(ws,k,4,GRADE_RULES[GRADES.index(g)][4]); put(ws,k,5,prm[5]); put(ws,k,6,stage_txt); put(ws,k,7,sids)
put(ws,43,1,"合计",bold=True); put(ws,43,2,("=SUM(B39:B42)",12),fmt=INT,bold=True); put(ws,43,3,("=SUM(C39:C42)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[26,44,60]); wrap_all(ws,1)

# ---- 说明与快照 ----
ws=wb.create_sheet("说明与快照")
ws.cell(1,1,f"{ENTITY} · 调整说明与源数据快照").font=TF; ws.merge_cells("A1:G1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("执行率口径","任务执行率=按时完成次数/计划次数；逾期完成不计入按时口径，未完成=计划-按时-逾期"),
 ("分级阈值","优秀≥95%、良好[85%,95%)、预警[70%,85%)、落后<70%；边界值按≥归入上级"),
 ("TASK规则","TASK-A1~A4按分级驱动例行处理与大促包；TASK-B1~B4驱动人时预算三级整改阶梯"),
 ("频次系数","P1核心恒1；P2一般：良好1/预警0.5/落后0；P3可缓：优秀1/良好0.5/预警0/落后0；二级整改将P2再减半"),
 ("人时口径","例行周人时=Σ优先级基准人时×频次系数；大促包=标准56.00/精简30.00/一级整改43.00h"),
 ("整改阶梯","一级=大促非核心减半；二级=例行P2再减半；三级=未闭环提交区域总监审批追加预算"),
 ("闭环判定","落后门店：措施登记+人时校验通过；超支门店：整改后人时≤预算；S10缺口3.00h未闭环"),
 ("数据周期",f"例行任务统计{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}；调整基准{BASE_DATE.isoformat()}；大促期{PROMO_START.isoformat()}至{PROMO_END.isoformat()}"),
 ("平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b); ws.merge_cells(start_row=row,start_column=2,end_row=row,end_column=7)
ws.cell(14,1,"门店主数据快照").font=TF; ws.merge_cells("A14:G14")
for j,h in enumerate(["门店ID","店名","区域","运营任务周人时预算(h)","班次编制(人)","上周实际运营人时(h)","分级"],1): put(ws,15,j,h,bold=True,fill=HDR)
for i,s in enumerate(STORES,16):
    vals=[s[0],s[1],s[2],s[3],s[4],s[5],STORES_OUT[s[0]]["grade"]]
    fmts={4:NUM2,5:INT,6:NUM2}
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=fmts.get(j))
ws.cell(29,1,"例行任务目录快照").font=TF; ws.merge_cells("A29:G29")
for j,h in enumerate(["任务ID","任务名称","优先级","频次口径","计划次数/周","单次人时(h)","周计划人时(h)"],1): put(ws,30,j,h,bold=True,fill=HDR)
for i,t in enumerate(TASKS,31):
    vals=[t[0],t[1],t[2],t[3],t[4],t[5],hr(t[4]*t[5])]
    fmts={5:INT,6:NUM2,7:NUM2}
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=fmts.get(j))
ws.cell(42,1,"大促任务包快照").font=TF; ws.merge_cells("A42:G42")
for j,h in enumerate(["任务ID","任务名称","属性","计划次数","单次人时(h)","周人时(h)","是否核心"],1): put(ws,43,j,h,bold=True,fill=HDR)
for i,t in enumerate(PROMO_TASKS,44):
    vals=[t[0],t[1],t[2],t[3],t[4],hr(t[3]*t[4]),"是" if t[2]=="核心" else "否"]
    fmts={4:INT,5:NUM2,6:NUM2}
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=fmts.get(j))
autowidth(ws,[22,30,16,18,14,20,14]); wrap_all(ws,1)

# ---- save & validate ----
name="门店运营任务动态调整报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
# Recompute final decisions from read-back evidence.
det=wv[DET]; jd=wv[JD]
for i,s in enumerate(STORES_OUT.values()):
    row=i+4
    rate=jd.cell(row,8).value; grade=jd.cell(row,9).value
    exp_grade=grade_of(rate)
    assert exp_grade==grade,(s["id"],rate,grade,exp_grade)
    stage=jd.cell(row,20).value
    h0,h1,h2,bud=[jd.cell(row,c).value for c in (16,18,19,15)]
    exp_stage=0 if h0<=bud else 1 if h1<=bud else 2 if h2<=bud else 3
    assert stage==exp_stage,(s["id"],stage,exp_stage)
assert sum(jd.cell(r,4).value for r in range(4,16)) == 480
assert sum(1 for r in range(4,16) if jd.cell(r,9).value in ("优秀","良好","预警","落后")) == 12
assert all(wv["人时预算勾稽"].cell(r,17).value == "通过" or wv["人时预算勾稽"].cell(r,17).value=="未闭环" for r in range(4,16))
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
ids_text={g:"、".join(s["id"] for s in STORES_OUT.values() if s["grade"]==g) for g in ("优秀","良好","预警","落后")}
stage_text={k:"、".join(s["id"] for s in STORES_OUT.values() if s["stage"]==k) for k in (0,1,2,3)}
CLOSURE_DIFFS={
 "store_count":sum(CNT.values())-12,
 "ledger_rows":len(LEDGER)-120,
 "plan_total":TOT["plan"]-480,
 "exec_closure":TOT["on_time"]+TOT["overdue"]+TOT["missed"]-TOT["plan"],
 "budget_bridge":float(H0_TOT-FINAL_TOT-hr("76.60")),
 "final_vs_budget_neg":float(max(FINAL_TOT-BUDGET_TOT,D("0"))),
 "remedy_stores":len(REMEDY_STORES)-7,
 "closed_total":sum(CLOSED_CNT.values())-12,
}
assert all(v==0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

TODAY=date.today().isoformat()
stats_core={
 "store_total":12,"routine_task_count":10,"task_instance_total":120,"plan_execution_total":TOT["plan"],
 "on_time_total":TOT["on_time"],"overdue_total":TOT["overdue"],"missed_total":TOT["missed"],
 "overall_on_time_rate":OVERALL_RATE,"rate_stdev_sample":rate_stdev,
 "grade_counts":{g:CNT[g] for g in ("优秀","良好","预警","落后")},"grade_ids":ids_text,
 "grade_pct6":{g:pct6(D(CNT[g])/D(12)) for g in ("优秀","良好","预警","落后")},
 "stage_counts":{str(k):STAGE_CNT[k] for k in sorted(STAGE_CNT)},"stage_ids":{str(k):stage_text[k].split("、") for k in sorted(stage_text)},
 "closed_counts":{k:CLOSED_CNT[k] for k in ("闭环","无需整改","未闭环")},
 "remedy_store_total":len(REMEDY_STORES),
 "promo_standard_stores":CNT["优秀"]+CNT["良好"]+CNT["预警"],"promo_slim_stores":CNT["落后"],
 "budget_total":float(BUDGET_TOT),"h0_demand_total":float(H0_TOT),"final_demand_total":float(FINAL_TOT),
 "over_budget_stores":len(OVER_STORES),"over_budget_amount":float(OVER_AMT),
 "hour_saved_total":float(hr(H0_TOT-FINAL_TOT)),"unclosed_stores":len(UNClosed),
 "unclosed_gap":float(UNClosed[0]["gap"]),
 "routine_hours_base":float(ROUTINE_HOURS),"promo_standard_hours":float(PKG_STANDARD),
 "promo_remedied_hours":float(PKG_REMEDIED),"promo_slim_hours":float(PKG_SLIM),
 "priority_hours":{"P1核心":float(PLAN_HOURS["P1核心"]),"P2一般":float(PLAN_HOURS["P2一般"]),"P3可缓":float(PLAN_HOURS["P3可缓"])},
}
CLOSURE={k:float(v) for k,v in CLOSURE_DIFFS.items()}
stats=dict(stats_core)
stats.update({
 "tid":TID,"generated_date":TODAY,"base_date":BASE_DATE.isoformat(),"period_start":PERIOD_START.isoformat(),
 "period_end":PERIOD_END.isoformat(),"promo_start":PROMO_START.isoformat(),"promo_end":PROMO_END.isoformat(),
 "store_summary":{s["id"]:dict(name=s["name"],region=s["region"],budget=float(s["budget"]),staff=s["staff"],
   plan_total=s["plan_total"],on_time=s["on_time"],overdue=s["overdue"],missed=s["missed"],rate=round(s["rate"],6),
   grade=s["grade"],h0=float(s["h0"]),h1=float(s["h1"]),h2=float(s["h2"]),stage=s["stage"],
   final_h=float(s["final_h"]),gap=float(s["gap"]),closed=s["closed"],remedy=s["remedy"],owner=s["owner"],
   sla_days=s["sla"],due_date=s["due"].isoformat()) for s in STORES_OUT.values()},
 "closure_differences":CLOSURE,
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"hours_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":[]})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)

skill_desc="门店日常经营工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店商品可售率监控、销售目标达成、运营任务调整、经营异常识别与整改的全周期经营管理。"
roles="门店运营经理、门店店长、零售运营专员、区域运营经理、门店数据分析师"
ability_options="任务执行率分级判定 ||| TASK规则驱动的调整动作 ||| 大促任务包启用 ||| 例行任务暂停与频次调整判定 ||| 人时预算校验与整改闭环输出"

prompt=f"""你是{ENTITY}门店运营经理，负责华东区12家门店的618大促冲刺周运营任务动态调整。2026-06-15为调整基准日（周一），大促冲刺期为2026-06-16至2026-06-20；例行任务执行数据周期为2026-06-08至2026-06-14。需输出《门店运营任务动态调整报告.xlsx》，供大促冲刺期任务调整、例行任务暂停/降频与人时预算整改闭环使用。

现提供：附件01任务调整任务书与规则（执行率分级阈值、TASK-A/B规则、人时预算与整改阶梯）；附件02门店例行任务执行台账（12家×10项例行任务=120个任务实例，含计划次数、按时完成、逾期完成、未完成）；附件03大促任务包与启用规则（6项大促任务、标准包/精简包口径与人时）；附件04门店人时预算与编制台账（12家运营任务周人时预算与班次编制）；附件05调整动作库与整改闭环规则（动作、SLA、责任人与闭环判定）。

请完成：①按"按时完成/计划次数"口径逐店复算任务执行率（逾期完成不计入按时口径），按95%/85%/70%阈值分为优秀/良好/预警/落后四级；②按TASK-A1~A4规则输出各店调整动作：优秀例行全频次维持、良好P3可缓任务频次减半、预警P3暂停且P2减半、落后全部例行任务暂停；③判定大促任务包启用：优秀/良好/预警启用标准大促包，落后仅启用精简大促包（核心3项）；④按等级与整改阶段逐店核算例行任务频次调整后人时与大促包人时，汇总人时需求并与门店运营任务周人时预算校验；⑤对超支门店执行整改阶梯：一级整改（大促包非核心任务频次减半）→二级整改（例行P2任务频次再减半）→仍超支则三级未闭环并提交区域追加预算；对落后门店输出执行整改闭环；⑥输出逐店判定、频次调整明细、人时勾稽、整改闭环台账、调整执行队列（责任人/SLA/截止日），并完成计数、执行率、分级分布、人时与闭环勾稽。

注意：本题只做大促冲刺周的任务动态调整与人时预算校验，不考核销售业绩、不调整班次排班表、不执行任务系统操作。所有人时用Decimal与ROUND_HALF_UP保留2位，执行率百分比保留6位小数；12家×10项=120个任务实例、每店40次计划执行、480次计划总执行必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《门店运营任务动态调整报告》目标结论
（{ENTITY} · 华东区12家门店 · 618大促冲刺周 · 调整基准日2026-06-15）

一、总体结论
12家门店×10项例行任务共120个任务实例、480次计划执行，按时完成395次、逾期完成7次、未完成78次，整体按时执行率82.291667%。分级结果为优秀3家、良好3家、预警4家、落后2家；标准大促包启用10家、精简大促包启用2家。

二、执行率分级
优秀（≥95%）：S01静安寺店97.500000%、S02徐家汇店95.000000%（边界）、S03五角场店100.000000%；良好（85%~95%）：S04浦东世纪店90.000000%、S05张江店87.500000%、S06杨浦店85.000000%（边界）；预警（70%~85%）：S07普陀店80.000000%、S08长宁店75.000000%、S09虹口店70.000000%（边界）、S10嘉定店82.500000%；落后（<70%）：S11松江店65.000000%、S12青浦店60.000000%。

三、TASK规则调整动作
优秀门店例行任务全频次维持；良好门店P3可缓任务（设备巡检/物料布置/陈列巡检）频次×0.5；预警门店P3任务暂停、P2一般任务频次×0.5；落后门店全部例行任务暂停，仅保留精简大促包核心3项（陈列/价签/客诉值守）。

四、人时预算校验
例行任务基准人时73.60h/店（P1核心39.20+P2一般23.20+P3可缓11.20），按等级频次系数调整后：优秀73.60h、良好68.00h、预警50.80h、落后0h。大促包基准：标准56.00h、精简30.00h。一级前人时需求合计1248.00h，人时预算合计1375.00h；S02/S03/S06/S09/S10五家一级前超支，超支额合计48.80h（S10超支21.80h最大、S09超支16.80h次之）。

五、整改闭环
整改阶梯执行：S02/S03/S06一级整改闭环（大促非核心减半后116.60/116.60/111.00h≤预算）；S09二级整改闭环（例行P2再减半后88.00h≤90.00h预算）；S10三级未闭环，二级整改后88.00h仍超85.00h预算，需追加3.00h提交区域运营总监审批；S11/S12落后门店执行整改闭环（例行全暂停+精简包30.00h+区域督导）。整改后人时需求合计1171.40h，压缩节省76.60h；闭环6家、无需整改5家、未闭环1家。

六、交付要求
交付物须保留120个任务实例的计划/按时/逾期/未完成与执行率、12家逐店分级与TASK动作、频次调整明细（优先级×门店）、人时三级勾稽、整改闭环台账与执行队列（责任人/SLA/截止日）。校验表须闭合120实例、480计划执行、395按时、分级3/3/4/2、人时1248.00→1171.40h、闭环6+无需整改5+未闭环1=12家，所有勾稽差为0。"""

steps=[
 "锁定口径：以2026-06-15为调整基准日，数据周期2026-06-08至06-14，大促期2026-06-16至06-20；执行率=按时完成/计划次数（逾期不计入），分级阈值95%/85%/70%与TASK规则以附件01为准。",
 "复算执行率：逐店汇总10项例行任务的计划/按时/逾期/未完成，按时合计÷计划合计得门店执行率，按阈值分为优秀/良好/预警/落后四级。",
 "判定调整动作与大促包：按TASK-A1~A4确定例行处理（维持/P3减半/P3暂停+P2减半/全暂停）与大促包（标准/精简）。",
 "核算人时需求：例行基准人时×频次系数+大促包人时=一级前需求；与门店运营任务周人时预算逐店校验，识别超支门店。",
 "执行整改阶梯：一级整改（大促包非核心频次减半）→二级整改（例行P2再减半）→三级未闭环提交区域总监审批；落后门店输出执行整改闭环；登记责任人、SLA与截止日。",
 "编制报告与闭合：输出逐店判定、频次调整明细、人时勾稽、整改闭环台账与执行队列；复核120实例、480计划、395按时、7逾期、78未完成、分级3/3/4/2、人时1248.00→1171.40h、闭环6+无需整改5+未闭环1，勾稽差均为0。",
]

rubrics=[
 ["任务执行率分级判定完整且口径正确","12家均须完成执行率复算与四级分级，共120个任务实例；按时完成395、逾期7、未完成78，整体执行率82.291667%；分级为优秀3/良好3/预警4/落后2","执行率口径决定分级边界，逾期是否计入按时直接影响结论","附件01分级阈值、附件02执行台账、交付物门店逐项判定/调整结论总览","S02=95.000000%、S06=85.000000%、S09=70.000000%三个边界值归属上级；分级合计12家，容差±0","允许调整明细列顺序，但每店执行率、分级与证据字段必须可追溯","把逾期计入按时、用完成率替代按时率或分级边界用错——分级判定失败"],
 ["TASK规则驱动调整动作正确","按TASK-A1~A4输出逐店调整动作：优秀维持全频次、良好P3×0.5、预警P3暂停+P2×0.5、落后例行全暂停；不得跳过规则或自创动作","调整动作是分级的直接映射，错配会导致频次与人时全部错误","附件01/05规则库、交付物门店逐项判定/任务目录与规则","动作与分级一一对应：3家维持、3家P3减半、4家P3暂停+P2减半、2家全暂停，容差±0","允许合并表述动作，但每店例行处理与大促包必须明确","把落后门店仍按预警处理、或让优秀门店降频——动作映射错误"],
 ["大促任务包启用判定正确","优秀/良好/预警10家启用标准大促包（56.00h），落后2家仅启用精简大促包核心3项（30.00h）；启用条件与分级绑定","大促包启用是大促周核心动作，包类型决定人时基数","附件03启用规则、交付物门店逐项判定/调整执行队列","标准10家、精简2家；精简包仅含P-01/P-03/P-05，容差±0","允许调整包内任务排序，但核心/非核心属性与启用条件不得改变","落后门店启用标准包、或达标门店误用精简包——启用判定错误"],
 ["例行任务暂停与频次调整判定正确","频次系数按优先级执行：P1恒1；P2良好1/预警0.5/落后0；P3优秀1/良好0.5/预警0/落后0；二级整改将P2再减半","频次调整是例行人时的唯一变量，系数错则人时全错","附件01分级规则、交付物频次调整明细","36个门店×优先级组合全部覆盖；S09为唯一二级整改门店（P2系数0.25），容差±0","允许调整列顺序，但每店每优先级系数与调整后人时必须可复算","P3预警仍给频次、P2二级整改未减半或落后门店例行人时非零——频次判定错误"],
 ["人时预算校验正确","一级前需求=例行基准+大促基准：优秀129.60/良好124.00/预警106.80/落后30.00h；与预算比对，S02/S03/S06/S09/S10五家超支合计48.80h","人时校验是整改触发前提，超支识别漏判会导致整改闭环断裂","附件04预算台账、交付物人时预算勾稽/门店逐项判定","S05预算124.00=需求124.00边界通过；S10超支21.80h最大；分项与合计差=0，容差±0.01h","允许增加余量分析列，但需求、预算与超支口径不得改变","只算例行不算大促、用全员排班替代任务预算或边界值判错——校验错误"],
 ["整改闭环阶梯与输出正确","整改阶梯三级执行：S02/S03/S06一级闭环、S09二级闭环、S10三级未闭环需追加3.00h；落后S11/S12执行整改闭环；整改后合计1171.40h","整改闭环把超支结论转化为可执行措施与审批路径","附件05整改规则、交付物整改闭环台账/人时预算勾稽","闭环6家、无需整改5家、未闭环1家；节省76.60h；S10缺口3.00h，容差±0.01h","允许调整措施描述详略，但阶梯顺序、闭环判定与追加缺口必须准确","跳过一级直接二级、把未闭环写成闭环或缺口金额错误——闭环失败"],
 ["执行率复算与明细完整性","120个任务实例逐行保留计划/按时/逾期/未完成/任务执行率；480=395+7+78闭合；逾期7处判例（S02/S04/S05/S06/S07/S08/S10各1次）","明细是所有结论的证据底座，缺行或口径混用会污染下游","附件02执行台账、交付物门店任务执行明细","实例120、计划480、按时395、逾期7、未完成78；三态闭合差=0，容差±0","允许增加完成率列，但按时/逾期/未完成三态不得重复计数","未完成=计划-按时-逾期口径错误、实例数不符或逾期计入按时——复算失败"],
 ["统计闭合、舍入与精度正确","分级3/3/4/2合计12；标准包10+精简包2=12；人时1248.00→1171.40h；百分比6位小数、人时2位小数Decimal+ROUND_HALF_UP","审计报告必须可复算，勾稽差和精度影响可信度","交付物调整结论总览/各勾稽表","占比25.000000%/25.000000%/33.333333%/16.666667%；人时合计与差额容差±0.01","允许增加更多校验项，但不得改变分母、精度或互斥分类","百分比保留2位、用银行家舍入、类别重叠或勾稽差非零——统计错误"],
 ["调整方案可执行性与队列完整","执行队列覆盖12家，给出分级、动作、例行处理、大促包、生效人时、预算、校验、闭环、责任人、SLA、截止日、优先级","队列是方案落地载体，缺责任人或时限则无法执行","交付物调整执行队列/整改闭环台账","优先级分布：落后2家P1、未闭环1家P2、整改4家P3、预警无整改2家P4、其余3家P5；SLA落后3天/其余1天，容差±0","允许调整队列排序，但每店责任人与截止日必须完整","只有结论没有责任人/SLA、或队列漏店——可执行性失败"],
 ["大促周运营治理洞察与执行建议（加分项）","提出至少1条基于实算结果的治理建议，如S10追加3.00h预算审批、S11/S12落后门店次周执行率复查、S09二级整改后88.00h贴近90.00h预算的余量预警","加分项考察把调整底稿转化为大促周治理决策的能力","交付物调整结论总览、整改闭环台账、调整执行队列","建议必须引用具体门店、人数、小时或比例，不得为空泛表述","允许其他等价洞察，如按区域批量复核华东四区预算或预警任务逾期7次的时段分布","只复述结论、无数据支撑，或建议绕过整改阶梯直接追加预算——不构成加分"],
]

spec={
 "tid":TID,"s2":"门店日常经营工作流","s3":"调整门店运营任务","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"8年零售门店运营与区域管理经验，主导过618/双11大促周门店任务动态调整与人时预算管理；熟悉例行任务SOP执行率分级、TASK规则驱动调整、大促任务包启用/例行任务暂停、频次调整与人时预算三级整改闭环；能够把门店级任务台账转化为可审计、可复算、可执行的大促周任务调整方案。",
 "prompt":prompt,
 "attach_list":"附件01_任务调整任务书与规则.xlsx；附件02_门店例行任务执行台账.xlsx；附件03_大促任务包与启用规则.xlsx；附件04_门店人时预算与编制台账.xlsx；附件05_调整动作库与整改闭环规则.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为大促周任务调整不是单表状态检查。附件01固化分级阈值、TASK-A/B规则与人时整改阶梯；附件02提供12家×10项=120个任务实例的计划/按时/逾期/未完成执行台账，是执行率复算的唯一证据源；附件03定义6项大促任务、标准包/精简包口径与人时测算；附件04提供12家运营任务周人时预算与班次编制，是预算校验基准；附件05固化动作库、SLA、责任人与闭环判定。缺任一附件，分级、频次调整、人时勾稽或整改闭环均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"门店运营任务动态调整报告.xlsx（deliverables/，9个工作表：调整结论总览/任务目录与规则/门店任务执行明细/门店逐项判定/人时预算勾稽/频次调整明细/整改闭环台账/调整执行队列/说明与快照，真实公式含OOXML缓存）",
 "long_attach2":"交付物含9张工作表：总览给出基准日、大促期、阈值与全部关键结果；任务目录与规则保存例行任务目录、分级查表与大促包人时汇总；执行明细保留120个任务实例的三态执行与门店汇总；逐项判定保留12家执行率、分级、TASK动作、大促包、三级人时与闭环状态；人时勾稽展示H0/H1/H2三级整改桥接；频次明细覆盖36个门店×优先级组合；整改台账登记7家整改与缺口；执行队列给出责任人、SLA、截止日与优先级；说明快照保存源数据。该底稿是大促冲刺周任务调整与预算审批的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"门店运营经理"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="任务执行率分级判定 \\|\\|\\| TASK规则驱动的调整动作 \\|\\|\\| 大促任务包启用 \\|\\|\\| 例行任务暂停与频次调整判定 \\|\\|\\| 人时预算校验与整改闭环输出 [5/5]"
task_md=f'''---
title: 调整门店运营任务 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 调整门店运营任务 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 门店日常经营工作流 |
| 三级Skill | 调整门店运营任务 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 华东区12家门店618大促冲刺周（2026-06-16至06-20）运营任务动态调整。调整基准日2026-06-15，例行任务数据周期2026-06-08至06-14。任务链路为执行率复算→四级分级→TASK规则动作→大促包启用→频次调整→人时预算三级整改→整改闭环与执行队列。

## 与同波其他题区隔

- 本题只做**大促冲刺周任务动态调整与人时预算校验**，不做可售率监控、客流转化、销售目标分析或经营异常识别（同波其他题）。
- 核心证据是120个任务实例执行台账、TASK-A/B规则、大促包启用规则与12家人时预算。
- 结论为四级分级3/3/4/2、标准包10家/精简包2家、人时三级整改阶梯与闭环6+无需整改5+未闭环1。
- 场景锚点为大促冲刺周调度，不是日常排班、活动策划或库存盘点。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组三契约；`ability_pick=[0,1,2,3,4]`。能力串合成 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 门店：12家；例行任务：10项；任务实例：120个；计划执行：480次。
- 执行：按时{TOT["on_time"]}、逾期{TOT["overdue"]}、未完成{TOT["missed"]}；整体按时执行率{pct6(OVERALL_RATE)}。
- 分级：优秀{CNT["优秀"]}、良好{CNT["良好"]}、预警{CNT["预警"]}、落后{CNT["落后"]}；判例：S02=95%/S06=85%/S09=70%边界。
- 大促包：标准{CNT["优秀"]+CNT["良好"]+CNT["预警"]}家、精简{CNT["落后"]}家；标准56.00h/精简30.00h/一级整改43.00h。
- 人时：例行基准73.60h/店；一级前需求{float(H0_TOT):.2f}h vs 预算{float(BUDGET_TOT):.2f}h；超支5家合计{float(OVER_AMT):.2f}h。
- 整改：阶段分布0/{STAGE_CNT[0]}、1/{STAGE_CNT[1]}、2/{STAGE_CNT[2]}、3/{STAGE_CNT[3]}；闭环{CLOSED_CNT["闭环"]}、无需整改{CLOSED_CNT["无需整改"]}、未闭环{CLOSED_CNT["未闭环"]}（S10缺口3.00h）。
- 整改后人时{float(FINAL_TOT):.2f}h，压缩节省{float(hr(H0_TOT-FINAL_TOT)):.2f}h。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_任务调整任务书与规则.xlsx、附件02_门店例行任务执行台账.xlsx、附件03_大促任务包与启用规则.xlsx、附件04_门店人时预算与编制台账.xlsx、附件05_调整动作库与整改闭环规则.xlsx
- `deliverables/`（1）：门店运营任务动态调整报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 调整门店运营任务 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 调整门店运营任务

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 门店日常经营工作流 |
| 三级Skill | 调整门店运营任务 |
| 场景 | 棉朵BloomBaby华东区12家门店618大促冲刺周（2026-06-16至06-20）运营任务动态调整与人时预算整改 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：任务执行率分级判定、TASK规则驱动的调整动作、大促任务包启用、例行任务暂停与频次调整判定、人时预算校验与整改闭环输出。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 基准日2026-06-15；例行任务数据周期2026-06-08至06-14；大促期2026-06-16至06-20。
- 对象：12家门店×10项例行任务=120实例、每店40次计划、480次总计划。
- 执行率口径：按时完成/计划次数；逾期完成不计入按时。
- 分级：优秀≥95%、良好[85%,95%)、预警[70%,85%)、落后<70%。
- TASK-A1~A4：维持/P3减半/P3暂停+P2减半/例行全暂停；TASK-B1~B4：人时三级整改阶梯。
- 大促包：标准56.00h（优秀/良好/预警）、精简30.00h（落后）；一级整改非核心减半→43.00h。
- 整改闭环：超支门店三级阶梯，落后门店执行整改；S10未闭环缺口3.00h。

## 与同波题目的实质区隔

本题是「门店日常经营工作流/调整门店运营任务」P1题，只做大促冲刺周任务动态调整与人时预算校验。不做可售率监控（组一）、客流转化（组二）、销售目标分析（组四）、经营异常识别（组五）。与常规排班不同，本题核心是执行率分级→TASK规则动作→大促包启用→频次调整→人时预算三级整改闭环的完整链路。

## 关键数字（stats.json实算）

- 执行：计划480=按时{TOT["on_time"]}+逾期{TOT["overdue"]}+未完成{TOT["missed"]}；整体按时执行率{pct6(OVERALL_RATE)}。
- 分级：优秀{CNT["优秀"]}（{ids_text["优秀"]}）、良好{CNT["良好"]}（{ids_text["良好"]}）、预警{CNT["预警"]}（{ids_text["预警"]}）、落后{CNT["落后"]}（{ids_text["落后"]}）。
- 人时：例行基准73.60h/店；一级前需求{float(H0_TOT):.2f}h、预算{float(BUDGET_TOT):.2f}h、超支{len(OVER_STORES)}家合计{float(OVER_AMT):.2f}h。
- 整改：阶段{ {k:STAGE_CNT[k] for k in sorted(STAGE_CNT)} }；闭环{CLOSED_CNT["闭环"]}/无需整改{CLOSED_CNT["无需整改"]}/未闭环{CLOSED_CNT["未闭环"]}；整改后{float(FINAL_TOT):.2f}h，节省{float(hr(H0_TOT-FINAL_TOT)):.2f}h。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_任务调整任务书与规则.xlsx、附件02_门店例行任务执行台账.xlsx、附件03_大促任务包与启用规则.xlsx、附件04_门店人时预算与编制台账.xlsx、附件05_调整动作库与整改闭环规则.xlsx
- deliverables/：门店运营任务动态调整报告.xlsx（{len(wb.sheetnames)}表）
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
stats["brand_scan_hits"]=brand_hits
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","grades":stats["grade_counts"],"closed":stats["closed_counts"],"h0":stats["h0_demand_total"],"final":stats["final_demand_total"],"budget":stats["budget_total"]},ensure_ascii=False))
