#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037531723239222 提交门店开业审批（老店搬迁改造场景）。"""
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

TID = "7709037531723239222"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
BASE_DATE = date(2026, 12, 5)
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"

# 审批门槛常量（附件01规则固化，全部实算引用）
SHUT_MAX, DUAL_MAX, RATE_MIN, OFFSET_MIN, WINDOW_MAX, PAYBACK_MAX = 14, 30, 0.85, 15, 7, 60
MAT_REQUIRED, LINK_REQUIRED = 8, 4
INVEST_L3, MEMBER_L3 = D("150.00"), 10000
INVEST_L2, MEMBER_L2 = D("50.00"), 6000

# 项目主数据：pid, 名称, 老址, 新址, 搬迁类型, 行政区变更, 商圈变更, 改造等级,
# 改造开办投资(装修/设备/系统/营销 万元), 会员数, 停业天数, 双轨天数, 切换窗口天数,
# 迁移率承诺, 迁移截止距开业天数, 开业日, 迁移方案状态, 安抚预案状态, 权益延续状态, 回退演练状态,
# 停业日成本, 安抚费, 日均营业额, 线上补偿率, 新址日成本, 双轨营销费,
# 现状月净利, 改造后月净利, 爬坡月数, 爬坡月均亏损
PROJECT_SRC = [
 ("P-01","棉朵之家·徐汇滨江店","上海市徐汇区漕溪北路88号棉朵之家徐汇老店","上海市徐汇区龙腾大道2555号滨江天地B1棉朵之家徐汇滨江店",
  "整体搬迁","同区","跨商圈","标准改造",
  ("68.00","12.50","3.20","2.80"),8620,10,21,5,0.88,20,"2027-01-20",
  "已批准","已制定","已出具","已演练",
  "1.95","3.00","2.60","0.25","2.05","5.00","6.40","9.30",3,"1.60"),
 ("P-02","棉朵之家·静安愚园店","上海市静安区南京西路1266号棉朵之家静安老店","上海市静安区愚园路1107号棉朵之家静安愚园店",
  "整体搬迁","同区","同商圈","轻改造",
  ("28.00","6.50","2.00","1.30"),5340,7,14,6,0.82,18,"2027-02-10",
  "已批准","已制定","已出具","已演练",
  "1.46","2.00","1.90","0.30","1.52","3.00","4.10","5.60",2,"1.10"),
 ("P-03","棉朵之家·浦东金桥店","上海市浦东新区张江路1200号棉朵之家浦东张江店","上海市浦东新区金桥路1398号棉朵之家浦东金桥店",
  "分步搬迁","同区","跨商圈","旗舰改造",
  ("120.00","28.00","6.50","13.50"),12800,15,35,9,0.90,22,"2027-03-01",
  "已批准","已制定","已出具","未演练",
  "3.12","5.00","3.40","0.20","3.35","8.00","8.60","10.80",4,"2.40"),
]

# 审批材料清单：8项必备材料；status ∈ 有效/待补正/未提交/已过期
MATERIAL_DEFS = [
 ("W-01","搬迁改造申请表"),("W-02","新址租赁合同及产权证明"),("W-03","改造预算与工程报价"),
 ("W-04","客户迁移方案"),("W-05","系统切换方案"),("W-06","停业窗口期计划"),
 ("W-07","双轨运营测算表"),("W-08","投资回收测算表")]
MAT_STATUS = {}
for r in PROJECT_SRC:
    MAT_STATUS[r[0]] = {w:"有效" for w,_n in MATERIAL_DEFS}
MAT_STATUS["P-02"]["W-02"] = "待补正"
MAT_STATUS["P-03"]["W-06"] = "待补正"
MAT_STATUS["P-03"]["W-08"] = "未提交"
MAT_REMARK = {}
for pid in MAT_STATUS:
    for w,_n in MATERIAL_DEFS:
        MAT_REMARK[(pid,w)] = ""
MAT_REMARK[("P-02","W-02")] = "合同续租条款待法务补充后复核"
MAT_REMARK[("P-03","W-06")] = "停业窗口排期与物业确认中，待补正"
MAT_REMARK[("P-03","W-08")] = "投资回收测算表未提交，需按模板补齐"

# 系统切换链路：4链路×3项目
LINK_NAMES = ["POS收银系统","库存管理系统","会员管理系统","支付结算系统"]
LINK_STATUS = {
 "P-01":["已通过","已通过","已通过","已通过"],
 "P-02":["已通过","已通过","已通过","已通过"],
 "P-03":["已通过","已通过","未通过","已通过"]}
LINK_WINDOW = {"P-01":5,"P-02":6,"P-03":9}
LINK_FALLBACK = {"P-01":"已演练","P-02":"已演练","P-03":"未演练"}
LINK_REMARK = {("P-03","会员管理系统"):"会员数据迁移未完成，联调未通过"}

# 客户迁移台账：pid, 会员总数, 已触达, 已确认迁移, 承诺迁移率, 迁移截止日, 未迁移处置
MIG_ROWS = [
 ("P-01",8620,8350,7580,0.88,"2026-12-31","权益延续+积分补偿"),
 ("P-02",5340,5100,4380,0.82,"2027-01-23","积分折算"),
 ("P-03",12800,12100,11520,0.90,"2027-02-07","权益延续+专属顾问")]

# 阻断项事件：event, pid, type, status, date, evidence；活跃=进行中/处理中/未补齐
BLOCKER_ROWS = [
 ("X-01","P-03","新址消防验收未取得","进行中","2026-11-20","新址消防验收报告未取得，须于开业前完成备案"),
 ("X-02","P-03","会员数据迁移安全评估未通过","未补齐","2026-11-28","会员数据迁移安全评估未通过，需重新评估并补齐报告"),
 ("X-03","P-02","物业交接清单未签署","已解除","2026-10-15","已于2026-11-02完成签署，不再构成阻断")]
BLOCKER_ACTIVE = {"进行中","处理中","未补齐"}
BLOCKER_TYPES = ["新址消防验收未取得","会员数据迁移安全评估未通过","物业交接清单未签署"]

CRITERIA = [
 ("K1","审批材料齐套","8项必备材料审核状态均为有效"),
 ("K2","门槛指标达标","停业≤14天、双轨≤30天、迁移率承诺≥85%、迁移截止距开业≥15天、切换窗口≤7天五项全过"),
 ("K3","客户迁移方案完整","迁移方案已批准、未迁移安抚预案已制定、权益延续承诺已出具"),
 ("K4","系统切换可行","四链路全部联调通过、切换窗口≤7天、回退预案全部已演练"),
 ("K5","停业与双轨成本可控","停业窗口成本+双轨期成本≤改造开办投资"),
 ("K6","投资回收达标","项目总投资÷月均净增≤60个月"),
]
RESULT_ORDER = ["可提交审批","补正后提交","暂缓提交"]
LEVEL_ORDER = ["门店级审批","区域级审批","总部级审批"]
ACTION = {
 "可提交审批":"按审批层级提交；冻结材料版本并通知对应层级审批岗",
 "补正后提交":"退回补正清单；补齐有效材料后重新核验再提交",
 "暂缓提交":"暂停提交；阻断项解除并完成证据复核后再走审批",
}
OWNER = {
 "可提交审批":"区域运营经理",
 "补正后提交":"门店筹备经理",
 "暂缓提交":"合规专员",
}
SLA = {"可提交审批":5,"补正后提交":10,"暂缓提交":3}
PRIORITY = {"暂缓提交":1,"补正后提交":2,"可提交审批":3}

# ---------- 实算 ----------
def level_of(invest_open, members, reno, region, circle):
    if invest_open>=INVEST_L3 or members>=MEMBER_L3 or reno=="旗舰改造" or region=="跨区":
        return "总部级审批"
    if invest_open>=INVEST_L2 or members>=MEMBER_L2 or reno=="标准改造" or circle=="跨商圈":
        return "区域级审批"
    return "门店级审批"

PROJECTS = {}
for row in PROJECT_SRC:
    (pid,name,old,new,move,region,circle,reno,
     inv,members,shutdown,dual,window,rate,offset,open_day,
     mig_plan,comfort,equity,fallback,
     shut_daily,comfort_fee,daily_rev,online,newsite_daily,dual_mkt,
     cur_net,new_net,ramp_months,ramp_loss_m) = row
    inv_parts = [D(x) for x in inv]
    invest_open = money(sum(inv_parts))
    shut_daily,comfort_fee,daily_rev,online = D(shut_daily),D(comfort_fee),D(daily_rev),D(online)
    newsite_daily,dual_mkt = D(newsite_daily),D(dual_mkt)
    cur_net,new_net,ramp_loss_m = D(cur_net),D(new_net),D(ramp_loss_m)
    window_cost = money(D(shutdown)*shut_daily + comfort_fee)
    revenue_loss = money(D(daily_rev)*D(shutdown)*(D("1")-online))
    dual_cost = money(D(dual)*newsite_daily + dual_mkt)
    move_cost = money(window_cost + dual_cost)
    ramp_loss = money(D(ramp_months)*ramp_loss_m)
    total_invest = money(invest_open + move_cost)
    monthly_delta = money(new_net - cur_net)
    payback = money(total_invest / monthly_delta) if monthly_delta > 0 else D("9999.99")
    cum60 = money(monthly_delta*D(60) - total_invest - ramp_loss)
    cost_ratio = move_cost / invest_open
    mat_ok = sum(1 for w,_n in MATERIAL_DEFS if MAT_STATUS[pid][w]=="有效")
    mat_fail = [w for w,_n in MATERIAL_DEFS if MAT_STATUS[pid][w]!="有效"]
    link_pass = sum(1 for s in LINK_STATUS[pid] if s=="已通过")
    link_fail = [n for n,s in zip(LINK_NAMES,LINK_STATUS[pid]) if s!="已通过"]
    link_unfallback = sum(1 for s in LINK_STATUS[pid] if LINK_FALLBACK[pid]!="已演练")
    gate = {
     "停业天数": shutdown <= SHUT_MAX,
     "双轨天数": dual <= DUAL_MAX,
     "迁移率承诺": D(str(rate)) >= D(str(RATE_MIN)),
     "迁移截止距开业天数": offset >= OFFSET_MIN,
     "切换窗口天数": window <= WINDOW_MAX,
    }
    blockers = [b for b in BLOCKER_ROWS if b[1]==pid and b[3] in BLOCKER_ACTIVE]
    p = dict(pid=pid,name=name,old=old,new=new,move=move,region=region,circle=circle,reno=reno,
             inv_parts=inv_parts,invest_open=invest_open,members=members,shutdown=shutdown,dual=dual,
             window=window,rate=D(str(rate)),offset=offset,open_date=dt(open_day),
             mig_plan=mig_plan,comfort_plan=comfort,equity=equity,fallback=fallback,
             shut_daily=shut_daily,comfort_fee=comfort_fee,daily_rev=daily_rev,online=online,
             newsite_daily=newsite_daily,dual_mkt=dual_mkt,cur_net=cur_net,new_net=new_net,
             ramp_months=ramp_months,ramp_loss_m=ramp_loss_m,
             window_cost=window_cost,revenue_loss=revenue_loss,dual_cost=dual_cost,
             move_cost=move_cost,ramp_loss=ramp_loss,total_invest=total_invest,
             monthly_delta=monthly_delta,payback=payback,cum60=cum60,cost_ratio=cost_ratio,
             mat_ok=mat_ok,mat_total=len(MATERIAL_DEFS),mat_fail=mat_fail,
             link_pass=link_pass,link_total=len(LINK_NAMES),link_fail=link_fail,
             link_unfallback=link_unfallback,gate=gate,gate_fail=[k for k,v in gate.items() if not v],
             blocker_count=len(blockers),blocker_types=[b[2] for b in blockers])
    crit = {
     "K1": mat_ok == MAT_REQUIRED,
     "K2": all(gate.values()),
     "K3": mig_plan=="已批准" and comfort=="已制定" and equity=="已出具",
     "K4": link_pass==LINK_REQUIRED and window<=WINDOW_MAX and link_unfallback==0,
     "K5": move_cost <= invest_open,
     "K6": payback <= D(str(PAYBACK_MAX)),
    }
    p["criteria"] = crit
    p["criteria_pass_count"] = sum(1 for ok in crit.values() if ok)
    p["failed_criteria"] = [k for k,ok in crit.items() if not ok]
    if p["blocker_count"] > 0:
        result = "暂缓提交"
    elif p["criteria_pass_count"] < len(CRITERIA):
        result = "补正后提交"
    else:
        result = "可提交审批"
    p["level"] = level_of(invest_open, members, reno, region, circle)
    p["result"] = result
    p["action"] = ACTION[result]
    p["owner"] = OWNER[result]
    p["sla_days"] = SLA[result]
    p["due_date"] = BASE_DATE + timedelta(days=SLA[result])
    p["priority"] = PRIORITY[result]
    p["blocker_override"] = "无阻断" if p["blocker_count"]==0 else "覆盖"
    PROJECTS[pid] = p

PVALUES = [PROJECTS[r[0]] for r in PROJECT_SRC]
CNT = Counter(p["result"] for p in PVALUES)
LCNT = Counter(p["level"] for p in PVALUES)
CRIT_PASS = {k:sum(1 for p in PVALUES if p["criteria"][k]) for k,_n,_d in CRITERIA}
CRIT_FAIL = {k:len(PVALUES)-CRIT_PASS[k] for k,_n,_d in CRITERIA}
TOTAL_CRIT = len(PVALUES)*len(CRITERIA)
TOTAL_PASS = sum(p["criteria_pass_count"] for p in PVALUES)
TOTAL_FAIL = TOTAL_CRIT-TOTAL_PASS
PASS_DIST = Counter(p["criteria_pass_count"] for p in PVALUES)
assert len(PVALUES)==3 and len(MATERIAL_DEFS)==8 and len(LINK_NAMES)==4
assert {s:CNT[s] for s in RESULT_ORDER} == {"可提交审批":1,"补正后提交":1,"暂缓提交":1}
assert {s:LCNT[s] for s in LEVEL_ORDER} == {"门店级审批":1,"区域级审批":1,"总部级审批":1}
assert CRIT_PASS == {"K1":1,"K2":1,"K3":3,"K4":2,"K5":2,"K6":2}
assert TOTAL_CRIT==18 and TOTAL_PASS==11 and TOTAL_FAIL==7
assert PASS_DIST == Counter({6:1,4:1,1:1})
assert sum(p["mat_ok"] for p in PVALUES)==21 and sum(p["link_pass"] for p in PVALUES)==11
assert sum(p["blocker_count"] for p in PVALUES)==2

MAT_STATUS_CNT = Counter(MAT_STATUS[p["pid"]][w] for p in PVALUES for w,_n in MATERIAL_DEFS)
assert MAT_STATUS_CNT == Counter({"有效":21,"待补正":2,"未提交":1})
LINK_STATUS_CNT = Counter(s for p in PVALUES for s in LINK_STATUS[p["pid"]])
assert LINK_STATUS_CNT == Counter({"已通过":11,"未通过":1})
BLOCKER_ACTIVE_CNT = sum(1 for b in BLOCKER_ROWS if b[3] in BLOCKER_ACTIVE)
assert BLOCKER_ACTIVE_CNT == 2 and len(BLOCKER_ROWS)==3

INVEST_OPEN_T = money(sum((p["invest_open"] for p in PVALUES), D("0")))
WINDOW_T = money(sum((p["window_cost"] for p in PVALUES), D("0")))
REVLSS_T = money(sum((p["revenue_loss"] for p in PVALUES), D("0")))
DUAL_T = money(sum((p["dual_cost"] for p in PVALUES), D("0")))
MOVEC_T = money(sum((p["move_cost"] for p in PVALUES), D("0")))
RAMP_T = money(sum((p["ramp_loss"] for p in PVALUES), D("0")))
TOTAL_INV_T = money(sum((p["total_invest"] for p in PVALUES), D("0")))
DELTA_T = money(sum((p["monthly_delta"] for p in PVALUES), D("0")))
CUM60_T = money(sum((p["cum60"] for p in PVALUES), D("0")))
assert (INVEST_OPEN_T,WINDOW_T,REVLSS_T,DUAL_T,MOVEC_T,RAMP_T,TOTAL_INV_T) == \
       (D("292.30"),D("86.52"),D("69.61"),D("197.58"),D("284.10"),D("16.60"),D("576.40"))
assert TOTAL_INV_T == money(INVEST_OPEN_T + MOVEC_T)
assert (DELTA_T,CUM60_T) == (D("6.60"),D("-197.00"))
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
        try:
            got=eval_excel_formula(formula,wb,cache,current_sheet=sheet)
        except Exception as e:
            errors.append((sheet,coord,expected,f"EVAL_FAIL:{e}",formula)); continue
        expected=EXPECT[(sheet,coord)]
        if isinstance(got,str) or isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        if got is None:
            errors.append((sheet,coord,expected,got,formula)); continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-7: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error

# ---------- attachments ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"搬迁审批任务书",f"{ENTITY} · 老店搬迁改造开业审批任务书",["项目","内容"],[
 ["审批主体",f"{COMPANY}（门店品牌：{ENTITY}「棉朵之家」）"],["审批批次","2026年老店搬迁改造开业审批批次"],["审批基准时点","2026-12-05 18:00"],
 ["对象","3个老店搬迁改造项目：整体搬迁2个、分步搬迁1个；含1个原址标准改造与1个旗舰改造"],
 ["输出","老店搬迁改造开业审批报告.xlsx"],["审批层级","门店级/区域级/总部级三级路由；阻断项一票暂缓"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112])
sheet_table(wb,"审批规则",f"{ENTITY} · 开业审批六要件规则",["要件","名称","执行口径"],[list(x) for x in CRITERIA],[8,22,100])
sheet_table(wb,"层级与门槛",f"{ENTITY} · 审批层级与门槛规则",["规则","口径","数值/阈值"],[
 ["K2门槛-停业天数","计划停业天数","≤14天"],["K2门槛-双轨天数","新旧店并行双轨天数","≤30天"],
 ["K2门槛-迁移率","会员迁移率承诺","≥85%"],["K2门槛-迁移截止","迁移截止距开业日","≥15天"],
 ["K2门槛-切换窗口","系统切换窗口","≤7天"],["K4链路","POS/库存/会员/支付四链路","全部联调通过+回退已演练"],
 ["K5成本占比","(停业窗口成本+双轨期成本)÷改造开办投资","≤100%"],["K6回收期","项目总投资÷月均净增","≤60个月"],
 ["L3总部级","改造开办投资≥150万 或 会员≥10000 或 旗舰改造 或 跨区搬迁","任一命中"],
 ["L2区域级","改造开办投资≥50万 或 会员≥6000 或 标准改造 或 跨商圈搬迁","任一命中（未达L3时）"],
 ["L1门店级","以上均不命中","默认"],
 ["阻断项","新址消防验收未取得/会员数据迁移安全评估未通过/物业交接清单未签署","进行中、处理中、未补齐状态一票暂缓；已解除不计"],
 ["结论优先级","阻断项→要件完整性→可提交/补正/暂缓","暂缓>补正>可提交"]],[18,96,30])
wb.save(os.path.join(ATT,"附件01_搬迁审批任务书与规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
proj_rows=[[p["pid"],p["name"],p["old"],p["new"],p["move"],p["region"],p["circle"],p["reno"],
            float(p["invest_open"]),p["members"],p["shutdown"],p["dual"],p["window"],
            float(p["rate"]),p["offset"],p["open_date"].isoformat()] for p in PVALUES]
sheet_table(wb,"项目主数据",f"{ENTITY} · 3个老店搬迁改造项目清单",["项目ID","项目名称","老址","新址","搬迁类型","行政区变更","商圈变更","改造等级","改造开办投资(万元)","会员总数","计划停业天数","双轨天数","切换窗口天数","迁移率承诺","迁移截止距开业天数","计划开业日"],
 proj_rows,[10,20,34,40,12,10,10,10,16,10,12,10,12,12,16,12],{9:NUM2,11:INT,12:INT,13:INT,14:PCT6,15:INT})
sheet_table(wb,"字段口径",f"{ENTITY} · 项目清单字段口径",["字段","说明"],[
 ["搬迁类型","整体搬迁=老店关闭后新址开业；分步搬迁=新址先开业、老店延时关闭形成双轨期"],
 ["行政区/商圈变更","行政区变更影响审批层级；商圈变更指是否跨商圈迁移"],
 ["改造开办投资","装修+设备+系统切换+搬迁营销四项合计，不含停业窗口与双轨期一次性成本"],
 ["迁移率承诺","会员迁移方案承诺的迁移覆盖率门槛，须≥85%；实际迁移率见附件03台账"],
 ["迁移截止距开业天数","计划开业日-会员迁移截止日，须≥15天，保证未迁移客户安抚完成"],
 ["计划开业日","新址正式营业日；停业窗口与双轨期均以该日倒排"]],[22,104])
wb.save(os.path.join(ATT,"附件02_门店搬迁项目清单.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
mat_rows=[]
for p in PVALUES:
    for w,name in MATERIAL_DEFS:
        mat_rows.append([p["pid"],w,name,MAT_STATUS[p["pid"]][w],MAT_REMARK.get((p["pid"],w),"")])
sheet_table(wb,"审批材料台账",f"{ENTITY} · 审批材料提交与审核台账",["项目ID","材料编号","材料名称","审核状态","复核备注"],
 mat_rows,[10,10,24,12,44],None,
 ["审核状态口径：有效=已提交且复核通过；待补正=材料存在但需修改；未提交=未提供；已过期=超过有效期。K1要求8项全部为有效。"])
mig_rows=[[r[0],r[1],r[2],r[3],r[4],(r[3]/r[1]),r[5],r[6]] for r in MIG_ROWS]
sheet_table(wb,"客户迁移台账",f"{ENTITY} · 存量客户迁移台账",["项目ID","会员总数","已触达数","已确认迁移数","承诺迁移率","实际迁移率","迁移截止日","未迁移客户处置"],
 mig_rows,[10,10,10,14,12,12,14,20],{5:PCT6,6:PCT6,7:"yyyy-mm-dd"},
 ["实际迁移率=已确认迁移数÷会员总数；承诺迁移率为方案承诺门槛（≥85%）；迁移截止日须距开业≥15天。"])
wb.save(os.path.join(ATT,"附件03_审批材料与客户迁移台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
link_rows=[]
for p in PVALUES:
    for n,s in zip(LINK_NAMES,LINK_STATUS[p["pid"]]):
        link_rows.append([p["pid"],n,s,LINK_WINDOW[p["pid"]],LINK_FALLBACK[p["pid"]],LINK_REMARK.get((p["pid"],n),"")])
sheet_table(wb,"系统切换台账",f"{ENTITY} · 新址系统切换联调台账",["项目ID","链路名称","联调状态","计划切换窗口(天)","回退预案演练","复核备注"],
 link_rows,[10,16,10,16,14,40],{4:INT},
 ["四链路=POS收银/库存管理/会员管理/支付结算；K4要求全部联调通过、窗口≤7天、回退预案全部已演练。"])
cost_rows=[]
for p in PVALUES:
    cost_rows.append([p["pid"],p["shutdown"],float(p["shut_daily"]),float(p["comfort_fee"]),float(p["window_cost"]),
                      float(p["daily_rev"]),float(p["online"]),float(p["revenue_loss"]),
                      p["dual"],float(p["newsite_daily"]),float(p["dual_mkt"]),float(p["dual_cost"]),
                      p["ramp_months"],float(p["ramp_loss_m"]),float(p["ramp_loss"])])
sheet_table(wb,"停业与双轨成本台账",f"{ENTITY} · 停业窗口与双轨期成本台账",["项目ID","停业天数","停业日成本(万/天)","安抚营销费(万)","窗口期成本(万)","日均营业额(万)","线上补偿率","营收损失(万)","双轨天数","新址日均固定成本(万/天)","双轨营销费(万)","双轨期成本(万)","爬坡月数","爬坡月均亏损(万)","爬坡期损失(万)"],
 cost_rows,[10,10,16,14,14,14,12,12,10,18,14,14,10,16,14],
 {2:NUM2,3:NUM2,4:NUM2,5:NUM2,6:PCT6,7:NUM2,9:NUM2,10:NUM2,11:NUM2,13:INT,14:NUM2,15:NUM2},
 ["窗口期成本=停业天数×停业日成本+安抚营销费；营收损失=日均营业额×停业天数×(1-线上补偿率)；双轨期成本=双轨天数×新址日均固定成本+双轨营销费；爬坡期损失=爬坡月数×月均亏损。金额单位万元。"])
wb.save(os.path.join(ATT,"附件04_系统切换与停业双轨台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
inv_rows=[]
for p in PVALUES:
    inv_rows.append([p["pid"],*[float(x) for x in p["inv_parts"]],float(p["invest_open"]),
                     float(p["window_cost"]),float(p["dual_cost"]),float(p["total_invest"]),
                     float(p["cur_net"]),float(p["new_net"]),float(p["monthly_delta"]),
                     float(p["payback"]),float(p["cum60"]),float(p["cost_ratio"])])
sheet_table(wb,"投资测算台账",f"{ENTITY} · 投资回收测算台账",["项目ID","装修投资(万)","设备投资(万)","系统切换投资(万)","搬迁营销投资(万)","改造开办投资(万)","窗口期成本(万)","双轨期成本(万)","项目总投资(万)","现状月净利(万)","改造后月净利(万)","月均净增(万)","投资回收期(月)","60月累计净现金流(万)","搬迁成本占比"],
 inv_rows,[10,14,14,16,16,16,14,14,16,14,16,14,16,20,12],
 {2:NUM2,3:NUM2,4:NUM2,5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:NUM2,11:NUM2,12:NUM2,13:NUM2,14:NUM2,15:PCT6},
 ["项目总投资=改造开办投资+窗口期成本+双轨期成本；月均净增=改造后月净利-现状月净利；投资回收期=项目总投资÷月均净增；60月累计净现金流=月均净增×60-项目总投资-爬坡期损失；搬迁成本占比=(窗口+双轨)÷改造开办投资。"])
sheet_table(wb,"审批层级矩阵",f"{ENTITY} · 审批层级与结论判定矩阵",["层级/结论","适用规则","排除/优先条件","路由岗位","SLA天数"],[
 ["总部级审批","改造开办投资≥150万 或 会员≥10000 或 旗舰改造 或 跨区搬迁","须6要件全过且无阻断才可提交","总部运营审批会","5"],
 ["区域级审批","改造开办投资≥50万 或 会员≥6000 或 标准改造 或 跨商圈搬迁（未达总部级）","须6要件全过且无阻断才可提交","区域运营经理","5"],
 ["门店级审批","以上均不命中","须6要件全过且无阻断才可提交","门店店长+区域运营经理","5"],
 ["补正后提交","6要件未全部通过 且 无阻断项","列明未通过要件与补正要求","门店筹备经理","10"],
 ["暂缓提交","任一阻断项处于进行中/处理中/未补齐","解除并复核前不得进入审批","合规专员","3"]],[18,72,44,24,10])
sheet_table(wb,"阻断项事件台账",f"{ENTITY} · 开业审批阻断项事件台账",["事件ID","项目ID","阻断类型","状态","登记日期","证据摘要"],
 [list(b) for b in BLOCKER_ROWS],[10,10,26,10,12,64],{5:"yyyy-mm-dd"},
 ["阻断项一票暂缓：新址消防验收未取得、会员数据迁移安全评估未通过、物业交接清单未签署；状态为进行中/处理中/未补齐时命中，已解除不计。"])
wb.save(os.path.join(ATT,"附件05_投资测算与审批层级矩阵.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="审批结论总览"
ws.cell(1,1,f"{ENTITY} · 老店搬迁改造开业审批报告").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [
 (3,"审批基准时点",BASE_DATE,"yyyy-mm-dd"),(4,"项目总数",("=COUNTA('门店逐项核验'!A4:A6)",3),INT),
 (5,"材料应齐数",MAT_REQUIRED,INT),(6,"链路总数",LINK_REQUIRED,INT),
 (7,"停业门槛天数",SHUT_MAX,INT),(8,"双轨门槛天数",DUAL_MAX,INT),(9,"迁移率门槛",RATE_MIN,PCT6),
 (10,"迁移截止门槛天数",OFFSET_MIN,INT),(11,"切换窗口门槛天数",WINDOW_MAX,INT),
 (12,"投资回收期门槛（月）",PAYBACK_MAX,INT),(13,"成本占比门槛",1.0,PCT6),
 (14,"总部级投资门槛（万）",float(INVEST_L3),NUM2),(15,"总部级会员门槛",MEMBER_L3,INT),
 (16,"区域级投资门槛（万）",float(INVEST_L2),NUM2),(17,"区域级会员门槛",MEMBER_L2,INT)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
put(ws,20,1,"核验结果总览",bold=True); ws.merge_cells("A20:F20")
for j,h in enumerate(["模块","结果","依据"],1): put(ws,21,j,h,bold=True,fill=HDR)
overview=[
 ["项目总数",("=B4",3),"老店搬迁改造项目"],
 ["要件判定项",("=B22*6",18),"3家×6要件"],
 ["要件通过数",("=SUM('门店逐项核验'!AK4:AK6)",TOTAL_PASS),"逐项判定合计"],
 ["可提交审批",('=COUNTIF(\'门店逐项核验\'!AL4:AL6,"可提交审批")',1),"六要件全过且无阻断"],
 ["补正后提交",('=COUNTIF(\'门店逐项核验\'!AL4:AL6,"补正后提交")',1),"要件未全过、无阻断"],
 ["暂缓提交",('=COUNTIF(\'门店逐项核验\'!AL4:AL6,"暂缓提交")',1),"阻断项一票暂缓"],
 ["提交状态合计",("=SUM(B25:B27)",3),"三类互斥"],
 ["门店级审批",('=COUNTIF(\'门店逐项核验\'!AJ4:AJ6,"门店级审批")',1),"层级路由"],
 ["区域级审批",('=COUNTIF(\'门店逐项核验\'!AJ4:AJ6,"区域级审批")',1),"层级路由"],
 ["总部级审批",('=COUNTIF(\'门店逐项核验\'!AJ4:AJ6,"总部级审批")',1),"层级路由"],
 ["审批层级合计",("=SUM(B29:B31)",3),"三级互斥"],
 ["阻断项命中",("=SUM('门店逐项核验'!AH4:AH6)",2),"活跃阻断事件"],
 ["受影响项目数",("=SUM('阻断项核验'!E10:E12)",1),"任一阻断命中即受影响"],
 ["改造开办投资合计(万)",("='成本投资勾稽'!P7",float(INVEST_OPEN_T)),"装修+设备+系统+营销"],
 ["项目总投资合计(万)",("='成本投资勾稽'!R7",float(TOTAL_INV_T)),"含窗口与双轨成本"],
 ["窗口期成本合计(万)",("='成本投资勾稽'!E7",float(WINDOW_T)),"停业窗口成本"],
 ["双轨期成本合计(万)",("='成本投资勾稽'!L7",float(DUAL_T)),"双轨运营成本"],
 ["投资回收期最大值(月)",("=MAX('成本投资勾稽'!V4:V6)",float(PVALUES[2]["payback"])),"P-03超标"],
]
for i,row in enumerate(overview,22):
    for j,v in enumerate(row,1): put(ws,i,j,v,fmt=NUM2 if i in (35,36,37,38,39) and j==2 else INT if j==2 else None)
autowidth(ws,[26,32,58]); wrap_all(ws,1)

# 门店逐项核验
ws=wb.create_sheet("门店逐项核验")
headers=["项目ID","项目名称","搬迁类型","行政区变更","商圈变更","改造等级","改造开办投资(万)","会员总数","计划停业天数","双轨天数","切换窗口天数","迁移率承诺","迁移截止距开业天数","计划开业日","迁移方案状态","安抚预案状态","权益延续状态","回退演练状态","材料齐套数","材料应齐数","链路联调通过数","链路总数","停业门槛","双轨门槛","迁移率门槛","截止门槛","窗口门槛","K1材料齐套","K2门槛指标","K3客户迁移","K4系统切换","K5成本可控","K6投资回收","阻断命中数","阻断覆盖","审批层级","通过要件数","最终结论","执行动作","主责岗位","SLA天数","处理截止日","优先级"]
ws.cell(1,1,f"{ENTITY} · 3个搬迁改造项目六要件逐项核验").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
SNAP="'审批说明'!$A$20:$R$22"
GATE_PASS="通过"; GATE_FAIL="未通过"
for idx,p in enumerate(PVALUES):
    row=idx+4
    def vl(col,exp): return (f'=IFERROR(VLOOKUP($A{row},{SNAP},{col},FALSE),"")',exp)
    vals=[
      p["pid"],
      vl(2,p["name"]),vl(3,p["move"]),vl(4,p["region"]),vl(5,p["circle"]),vl(6,p["reno"]),
      vl(7,float(p["invest_open"])),vl(8,p["members"]),vl(9,p["shutdown"]),vl(10,p["dual"]),
      vl(11,p["window"]),vl(12,float(p["rate"])),vl(13,p["offset"]),vl(14,to_excel(p["open_date"])),
      vl(15,p["mig_plan"]),vl(16,p["comfort_plan"]),vl(17,p["equity"]),vl(18,p["fallback"]),
      (f'=COUNTIFS(\'材料链路核验\'!$B$5:$B$28,$A{row},\'材料链路核验\'!$E$5:$E$28,"有效")',p["mat_ok"]),
      ("='审批结论总览'!$B$5",MAT_REQUIRED),
      (f'=COUNTIFS(\'材料链路核验\'!$B$32:$B$43,$A{row},\'材料链路核验\'!$D$32:$D$43,"已通过")',p["link_pass"]),
      ("='审批结论总览'!$B$6",LINK_REQUIRED),
      (f'=IF(I{row}<\'审批结论总览\'!$B$7,"{GATE_PASS}","{GATE_FAIL}")',GATE_PASS if p["gate"]["停业天数"] else GATE_FAIL),
      (f'=IF(J{row}<\'审批结论总览\'!$B$8,"{GATE_PASS}","{GATE_FAIL}")',GATE_PASS if p["gate"]["双轨天数"] else GATE_FAIL),
      (f'=IF(L{row}>=\'审批结论总览\'!$B$9,"{GATE_PASS}","{GATE_FAIL}")',GATE_PASS if p["gate"]["迁移率承诺"] else GATE_FAIL),
      (f'=IF(M{row}>=\'审批结论总览\'!$B$10,"{GATE_PASS}","{GATE_FAIL}")',GATE_PASS if p["gate"]["迁移截止距开业天数"] else GATE_FAIL),
      (f'=IF(K{row}<=\'审批结论总览\'!$B$11,"{GATE_PASS}","{GATE_FAIL}")',GATE_PASS if p["gate"]["切换窗口天数"] else GATE_FAIL),
      (f'=IF(S{row}>=T{row},"{GATE_PASS}","{GATE_FAIL}")',GATE_PASS if p["criteria"]["K1"] else GATE_FAIL),
      (f'=IF(COUNTIF(W{row}:AA{row},"{GATE_PASS}")=5,"{GATE_PASS}","{GATE_FAIL}")',GATE_PASS if p["criteria"]["K2"] else GATE_FAIL),
      (f'=IF(AND(O{row}="已批准",P{row}="已制定",Q{row}="已出具"),"{GATE_PASS}","{GATE_FAIL}")',GATE_PASS if p["criteria"]["K3"] else GATE_FAIL),
      (f'=IF(AND(U{row}=V{row},K{row}<=\'审批结论总览\'!$B$11,COUNTIFS(\'材料链路核验\'!$B$32:$B$43,$A{row},\'材料链路核验\'!$F$32:$F$43,"未演练")=0),"{GATE_PASS}","{GATE_FAIL}")',GATE_PASS if p["criteria"]["K4"] else GATE_FAIL),
      (f"='成本投资勾稽'!Y{row}",GATE_PASS if p["criteria"]["K5"] else GATE_FAIL),
      (f"='成本投资勾稽'!Z{row}",GATE_PASS if p["criteria"]["K6"] else GATE_FAIL),
      (f'=COUNTIFS(\'阻断项核验\'!$B$4:$B$6,$A{row},\'阻断项核验\'!$G$4:$G$6,1)',p["blocker_count"]),
      (f'=IF(AH{row}>0,"覆盖","无阻断")',p["blocker_override"]),
      (f'=IF(OR(G{row}>=\'审批结论总览\'!$B$14,H{row}>=\'审批结论总览\'!$B$15,F{row}="旗舰改造",D{row}="跨区"),"总部级审批",IF(OR(G{row}>=\'审批结论总览\'!$B$16,H{row}>=\'审批结论总览\'!$B$17,F{row}="标准改造",E{row}="跨商圈"),"区域级审批","门店级审批"))',p["level"]),
      (f'=COUNTIF(AB{row}:AG{row},"{GATE_PASS}")',p["criteria_pass_count"]),
      (f'=IF(AH{row}>0,"暂缓提交",IF(AK{row}<6,"补正后提交","可提交审批"))',p["result"]),
      (f'=IF(AL{row}="可提交审批","{ACTION["可提交审批"]}",IF(AL{row}="补正后提交","{ACTION["补正后提交"]}","{ACTION["暂缓提交"]}"))',p["action"]),
      (f'=IF(AL{row}="可提交审批","{OWNER["可提交审批"]}",IF(AL{row}="补正后提交","{OWNER["补正后提交"]}","{OWNER["暂缓提交"]}"))',p["owner"]),
      (f'=IF(AL{row}="可提交审批",5,IF(AL{row}="补正后提交",10,3))',p["sla_days"]),
      (f"='审批结论总览'!$B$3+AO{row}",to_excel(p["due_date"])),
      (f'=IF(AL{row}="暂缓提交",1,IF(AL{row}="补正后提交",2,3))',p["priority"]),
    ]
    fmts={7:NUM2,8:INT,9:INT,10:INT,11:INT,12:PCT6,13:INT,14:"yyyy-mm-dd",19:INT,20:INT,21:INT,22:INT,
          37:INT,41:INT,42:"yyyy-mm-dd",43:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
autowidth(ws,[10,20,12,10,10,10,14,10,12,10,12,10,14,12,12,12,12,12,10,10,12,10,10,10,10,10,10,12,12,12,12,12,12,10,12,12,10,14,64,14,10,12,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# 要件统计与层级
ws=wb.create_sheet("要件统计与层级")
ch=["要件","名称","通过数","未通过数","通过率","未通过项目","证据来源","补正要求"]
ws.cell(1,1,f"{ENTITY} · 六要件统计与审批层级分布").font=TF; ws.merge_cells("A1:H1")
for j,h in enumerate(ch,1): put(ws,3,j,h,bold=True,fill=HDR)
crit_col={"K1":"AB","K2":"AC","K3":"AD","K4":"AE","K5":"AF","K6":"AG"}
crit_desc={"K1":"8项必备材料全部有效","K2":"停业/双轨/迁移率/截止/窗口五项门槛","K3":"迁移方案+安抚预案+权益延续","K4":"四链路联调+窗口+回退演练","K5":"窗口+双轨成本≤改造开办投资","K6":"总投资÷月净增≤60个月"}
crit_fail_ids={k:"、".join(p["pid"] for p in PVALUES if not p["criteria"][k]) or "无" for k,_n,_d in CRITERIA}
crit_source={"K1":"附件03材料台账、材料链路核验","K2":"附件01门槛规则、门店逐项核验","K3":"附件03迁移台账、项目主数据","K4":"附件04系统切换台账、材料链路核验","K5":"附件04成本台账、成本投资勾稽","K6":"附件05投资测算台账、成本投资勾稽"}
crit_fix={"K1":"补交或修订未通过材料，复核后更新状态","K2":"调整停业/双轨排期或补齐迁移与切换方案","K3":"补齐迁移方案批准、安抚预案与权益延续文件","K4":"完成未通过链路联调并演练回退预案","K5":"压缩窗口/双轨成本或重估改造投资口径","K6":"重做投资回收测算，压降总投资或提升月净增假设"}
for row,(cid,name,desc) in enumerate(CRITERIA,4):
    vals=[cid,name,(f'=COUNTIF(\'门店逐项核验\'!${crit_col[cid]}$4:${crit_col[cid]}$6,"通过")',CRIT_PASS[cid]),
          (f'=3-C{row}',CRIT_FAIL[cid]),(f'=C{row}/3',CRIT_PASS[cid]/3),crit_fail_ids[cid],crit_source[cid],crit_fix[cid]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==5 else INT if j in (3,4) else None)
put(ws,11,1,"合计",bold=True); put(ws,11,2,"六要件判定项",bold=True)
put(ws,11,3,("=SUM(C4:C9)",TOTAL_PASS),fmt=INT,bold=True); put(ws,11,4,("=SUM(D4:D9)",TOTAL_FAIL),fmt=INT,bold=True)
put(ws,11,5,("=C11/18",TOTAL_PASS/TOTAL_CRIT),fmt=PCT6,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,13,j,h,bold=True,fill=HDR)
closure_rows=[
 ("要件通过总数","=C11",TOTAL_PASS,"=SUM('门店逐项核验'!AK4:AK6)",TOTAL_PASS,"六要件分布=门店逐项合计"),
 ("要件判定项","=3*6",TOTAL_CRIT,"=C11+D11",TOTAL_CRIT,"通过+未通过=18"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(closure_rows,14):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
put(ws,17,1,"提交结论分布",bold=True); ws.merge_cells("A17:H17")
for j,h in enumerate(["最终结论","数量","占比","结论属性","项目ID","主责岗位","SLA天数","说明"],1): put(ws,18,j,h,bold=True,fill=HDR)
ids_by_result={s:"、".join(p["pid"] for p in PVALUES if p["result"]==s) for s in RESULT_ORDER}
result_kind={"可提交审批":"可提交","补正后提交":"补正","暂缓提交":"阻断暂缓"}
for row,s in enumerate(RESULT_ORDER,19):
    vals=[s,(f'=COUNTIF(\'门店逐项核验\'!$AL$4:$AL$6,A{row})',CNT[s]),(f'=B{row}/3',CNT[s]/3),result_kind[s],ids_by_result[s],OWNER[s],SLA[s],"互斥分类；阻断优先"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j in (2,7) else None)
put(ws,23,1,"合计",bold=True); put(ws,23,2,("=SUM(B19:B21)",3),fmt=INT,bold=True); put(ws,23,3,("=SUM(C19:C21)",1.0),fmt=PCT6,bold=True)
put(ws,25,1,"审批层级分布",bold=True); ws.merge_cells("A25:H25")
for j,h in enumerate(["审批层级","数量","占比","路由对象","项目ID","触发规则","说明",""],1): put(ws,26,j,h,bold=True,fill=HDR)
level_rule={"门店级审批":"投资<50万且会员<6000且轻改造且同商圈","区域级审批":"投资50-150万或会员6000-9999或标准改造或跨商圈","总部级审批":"投资≥150万或会员≥10000或旗舰改造或跨区"}
ids_by_level={s:"、".join(p["pid"] for p in PVALUES if p["level"]==s) for s in LEVEL_ORDER}
for row,s in enumerate(LEVEL_ORDER,27):
    vals=[s,(f'=COUNTIF(\'门店逐项核验\'!$AJ$4:$AJ$6,A{row})',LCNT[s]),(f'=B{row}/3',LCNT[s]/3),"总部运营审批会" if s=="总部级审批" else ("区域运营经理" if s=="区域级审批" else "门店店长+区域运营经理"),ids_by_level[s],level_rule[s],"层级按项目属性路由，与提交结论独立","—"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j in (2,7) else None)
put(ws,31,1,"合计",bold=True); put(ws,31,2,("=SUM(B27:B29)",3),fmt=INT,bold=True); put(ws,31,3,("=SUM(C27:C29)",1.0),fmt=PCT6,bold=True)
put(ws,33,1,"通过要件数分布",bold=True); ws.merge_cells("A33:D33")
for row,(pc,label) in enumerate([(6,"6项通过"),(4,"4项通过"),(1,"1项通过")],34):
    put(ws,row,1,label); put(ws,row,2,(f'=COUNTIF(\'门店逐项核验\'!$AK$4:$AK$6,{pc})',PASS_DIST[pc]),fmt=INT); put(ws,row,3,(f'=B{row}/3',PASS_DIST[pc]/3),fmt=PCT6)
put(ws,38,1,"合计",bold=True); put(ws,38,2,("=SUM(B34:B36)",3),fmt=INT,bold=True)
ratio_values=[CRIT_PASS[k]/3 for k,_n,_d in CRITERIA]
ratio_mean=sum(ratio_values)/len(ratio_values)
ratio_stdev=(sum((x-ratio_mean)**2 for x in ratio_values)/(len(ratio_values)-1))**0.5
put(ws,40,1,"要件通过率样本标准差",bold=True); put(ws,40,2,("=_xlfn.STDEV.S(E4:E9)",ratio_stdev),fmt=PCT6)
autowidth(ws,[18,24,12,12,14,30,40,60]); wrap_all(ws,1)

# 成本投资勾稽
ws=wb.create_sheet("成本投资勾稽")
fh=["项目ID","停业天数","停业日成本(万/天)","安抚营销费(万)","窗口期成本(万)","日均营业额(万)","线上补偿率","营收损失(万)","双轨天数","新址日均固定成本(万/天)","双轨营销费(万)","双轨期成本(万)","爬坡月数","爬坡月均亏损(万)","爬坡期损失(万)","改造开办投资(万)","搬迁成本小计(万)","项目总投资(万)","现状月净利(万)","改造后月净利(万)","月均净增(万)","投资回收期(月)","60月累计净现金流(万)","成本占比","K5成本可控","K6投资回收"]
ws.cell(1,1,f"{ENTITY} · 停业窗口、双轨期与投资回收勾稽").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(fh))
for j,h in enumerate(fh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,p in enumerate(PVALUES):
    row=idx+4; src=idx+4
    vals=[
      (f"='门店逐项核验'!A{src}",p["pid"]),
      (f"='门店逐项核验'!I{src}",p["shutdown"]),
      float(p["shut_daily"]),float(p["comfort_fee"]),
      (f"=ROUND(B{row}*C{row}+D{row},2)",float(p["window_cost"])),
      float(p["daily_rev"]),float(p["online"]),
      (f"=ROUND(F{row}*B{row}*(1-G{row}),2)",float(p["revenue_loss"])),
      (f"='门店逐项核验'!J{src}",p["dual"]),
      float(p["newsite_daily"]),float(p["dual_mkt"]),
      (f"=ROUND(I{row}*J{row}+K{row},2)",float(p["dual_cost"])),
      p["ramp_months"],float(p["ramp_loss_m"]),
      (f"=ROUND(M{row}*N{row},2)",float(p["ramp_loss"])),
      (f"='门店逐项核验'!G{src}",float(p["invest_open"])),
      (f"=ROUND(E{row}+L{row},2)",float(p["move_cost"])),
      (f"=ROUND(P{row}+Q{row},2)",float(p["total_invest"])),
      float(p["cur_net"]),float(p["new_net"]),
      (f"=ROUND(T{row}-S{row},2)",float(p["monthly_delta"])),
      (f"=ROUND(R{row}/MAX(U{row},0.01),2)",float(p["payback"])),
      (f"=ROUND(U{row}*60-R{row}-O{row},2)",float(p["cum60"])),
      (f"=ROUND(Q{row}/P{row},6)",round(float(p["cost_ratio"]),6)),
      (f'=IF(Q{row}<=P{row},"通过","未通过")',"通过" if p["criteria"]["K5"] else "未通过"),
      (f"=IF(V{row}<='审批结论总览'!$B$12,\"通过\",\"未通过\")","通过" if p["criteria"]["K6"] else "未通过")]
    fmts={2:INT,3:NUM2,4:NUM2,5:NUM2,6:NUM2,7:PCT6,8:NUM2,9:INT,10:NUM2,11:NUM2,12:NUM2,13:INT,14:NUM2,15:NUM2,16:NUM2,17:NUM2,18:NUM2,19:NUM2,20:NUM2,21:NUM2,22:NUM2,23:NUM2,24:PCT6}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,7,1,"合计",bold=True)
for col,val in [(5,float(WINDOW_T)),(8,float(REVLSS_T)),(12,float(DUAL_T)),(15,float(RAMP_T)),(16,float(INVEST_OPEN_T)),(17,float(MOVEC_T)),(18,float(TOTAL_INV_T)),(23,float(CUM60_T))]:
    L=get_column_letter(col); put(ws,7,col,(f"=SUM({L}4:{L}6)",val),fmt=NUM2,bold=True)
put(ws,7,24,("=ROUND(Q7/P7,6)",round(float(MOVEC_T/INVEST_OPEN_T),6)),fmt=PCT6,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,10,j,h,bold=True,fill=HDR)
fchecks=[
 ("搬迁成本小计闭合","=E7+L7",float(MOVEC_T),"=Q7",float(MOVEC_T),"窗口+双轨=搬迁成本小计"),
 ("项目总投资桥接","=P7+Q7",float(TOTAL_INV_T),"=R7",float(TOTAL_INV_T),"改造开办+搬迁成本=总投资"),
 ("投资回收期上限","=MAX(V4:V6)",float(max(p["payback"] for p in PVALUES)),f"={float(max(p['payback'] for p in PVALUES))}",float(max(p["payback"] for p in PVALUES)),"最大回收期P-03超60月门槛"),
 ("K5通过数",'=COUNTIF(Y4:Y6,"通过")',2,"=2",2,"窗口+双轨≤改造开办投资"),
 ("K6通过数",'=COUNTIF(Z4:Z6,"通过")',2,"=2",2,"回收期≤60个月"),
 ("覆盖项目数","=COUNTA(A4:A6)",3,"=3",3,"3家全覆盖"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(fchecks,11):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[10,10,14,14,14,14,12,14,10,16,14,14,10,14,14,14,14,14,14,14,14,14,18,12,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# 材料链路核验
ws=wb.create_sheet("材料链路核验")
ws.cell(1,1,f"{ENTITY} · 审批材料与系统链路明细核验").font=TF; ws.merge_cells("A1:H1")
put(ws,3,1,"审批材料明细（24项）",bold=True); ws.merge_cells("A3:H3")
mh=["序号","项目ID","材料编号","材料名称","审核状态","有效标记","复核备注"]
for j,h in enumerate(mh,1): put(ws,4,j,h,bold=True,fill=HDR)
mi=0
for p in PVALUES:
    for w,name in MATERIAL_DEFS:
        mi+=1; row=mi+4
        vals=[mi,p["pid"],w,name,MAT_STATUS[p["pid"]][w],
              (f'=IF(E{row}="有效",1,0)',1 if MAT_STATUS[p["pid"]][w]=="有效" else 0),MAT_REMARK.get((p["pid"],w),"")]
        for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j in (1,6) else None)
put(ws,30,1,"系统切换链路明细（12条）",bold=True); ws.merge_cells("A30:H30")
lh=["序号","项目ID","链路名称","联调状态","切换窗口(天)","回退演练","复核备注"]
for j,h in enumerate(lh,1): put(ws,31,j,h,bold=True,fill=HDR)
li=0
for p in PVALUES:
    for n,s in zip(LINK_NAMES,LINK_STATUS[p["pid"]]):
        li+=1; row=li+31
        vals=[li,p["pid"],n,s,LINK_WINDOW[p["pid"]],LINK_FALLBACK[p["pid"]],LINK_REMARK.get((p["pid"],n),"")]
        for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j in (1,5) else None)
put(ws,45,1,"分项目汇总",bold=True); ws.merge_cells("A45:F45")
sh=["项目ID","材料齐套数","材料应齐数","链路联调通过数","链路总数","回退未演练数"]
for j,h in enumerate(sh,1): put(ws,46,j,h,bold=True,fill=HDR)
for idx,p in enumerate(PVALUES):
    row=idx+47
    vals=[p["pid"],
      (f'=COUNTIFS($B$5:$B$28,$A{row},$E$5:$E$28,"有效")',p["mat_ok"]),
      ("='审批结论总览'!$B$5",MAT_REQUIRED),
      (f'=COUNTIFS($B$32:$B$43,$A{row},$D$32:$D$43,"已通过")',p["link_pass"]),
      ("='审批结论总览'!$B$6",LINK_REQUIRED),
      (f'=COUNTIFS($B$32:$B$43,$A{row},$F$32:$F$43,"未演练")',p["link_unfallback"])]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j>1 else None)
put(ws,51,1,"闭合校验",bold=True); ws.merge_cells("A51:F51")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,52,j,h,bold=True,fill=HDR)
mchecks=[
 ("材料总数","=COUNTA(B5:B28)",24,"=24",24,"8项×3项目"),
 ("材料有效数","=SUM(F5:F28)",21,"=21",21,"有效+待补正+未提交=24"),
 ("分项目齐套合计","=SUM(B47:B49)",21,"=SUM(F5:F28)",21,"汇总=明细有效标记"),
 ("链路总数","=COUNTA(B32:B43)",12,"=12",12,"4链路×3项目"),
 ("链路已通过数",'=COUNTIF(D32:D43,"已通过")',11,"=11",11,"P-03会员链路未通过"),
 ("回退未演练数",'=COUNTIF(F32:F43,"未演练")',4,"=4",4,"P-03四条链路均未演练"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(mchecks,53):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[8,10,10,22,12,10,44]); wrap_all(ws,1); ws.freeze_panes="A4"

# 阻断项核验
ws=wb.create_sheet("阻断项核验")
eh=["事件ID","项目ID","阻断类型","状态","登记日期","证据摘要","活跃标记"]
ws.cell(1,1,f"{ENTITY} · 开业审批阻断项事件核验").font=TF; ws.merge_cells("A1:G1")
for j,h in enumerate(eh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,b in enumerate(BLOCKER_ROWS):
    row=idx+4
    vals=[b[0],b[1],b[2],b[3],dt(b[4]),b[5],
          (f'=IF(OR(D{row}="进行中",D{row}="处理中",D{row}="未补齐"),1,0)',1 if b[3] in BLOCKER_ACTIVE else 0)]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt="yyyy-mm-dd" if j==5 else INT if j==7 else None)
put(ws,8,1,"按项目汇总",bold=True); ws.merge_cells("A8:G8")
mh=["项目ID","活跃阻断数","阻断类型明细","覆盖结论","受影响标记"]
for j,h in enumerate(mh,1): put(ws,9,j,h,bold=True,fill=HDR)
for idx,p in enumerate(PVALUES):
    row=idx+10
    types="、".join(p["blocker_types"]) or "无"
    vals=[p["pid"],
      (f'=COUNTIFS($B$4:$B$6,$A{row},$G$4:$G$6,1)',p["blocker_count"]),types,
      (f'=IF(B{row}>0,"覆盖","无阻断")',p["blocker_override"]),
      (f'=IF(B{row}>0,1,0)',1 if p["blocker_count"]>0 else 0)]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j in (2,5) else None)
put(ws,14,1,"阻断类型汇总",bold=True); ws.merge_cells("A14:D14")
for j,h in enumerate(["阻断类型","事件数","活跃数","已解除数"],1): put(ws,15,j,h,bold=True,fill=HDR)
for row,typ in enumerate(BLOCKER_TYPES,16):
    total=sum(1 for b in BLOCKER_ROWS if b[2]==typ)
    active=sum(1 for b in BLOCKER_ROWS if b[2]==typ and b[3] in BLOCKER_ACTIVE)
    vals=[typ,(f'=COUNTIF($C$4:$C$6,A{row})',total),(f'=COUNTIFS($C$4:$C$6,A{row},$G$4:$G$6,1)',active),(f'=B{row}-C{row}',total-active)]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j>1 else None)
put(ws,20,1,"合计",bold=True); put(ws,20,2,("=SUM(B16:B18)",3),fmt=INT,bold=True); put(ws,20,3,("=SUM(C16:C18)",2),fmt=INT,bold=True); put(ws,20,4,("=SUM(D16:D18)",1),fmt=INT,bold=True)
put(ws,22,1,"事件闭合",bold=True); put(ws,22,2,("=SUM(G4:G6)",2),fmt=INT); put(ws,22,3,("=C20",2),fmt=INT); put(ws,22,4,("=ROUND(B22-C22,2)",0),fmt=INT); put(ws,22,5,(f'=IF(ABS(D22)<0.005,"通过","失败")',"通过"))
autowidth(ws,[10,10,26,10,14,64,10,10,26,44,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# 审批路由队列
ws=wb.create_sheet("审批路由队列")
qh=["项目ID","项目名称","审批层级","最终结论","通过要件数","阻断命中","主责岗位","SLA天数","处理截止日","执行动作","优先级","补正要件"]
ws.cell(1,1,f"{ENTITY} · 开业审批路由执行队列").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(qh))
for j,h in enumerate(qh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,p in enumerate(PVALUES):
    row=idx+4; src=idx+4
    fail_txt="、".join(p["failed_criteria"]+[f"{k}门槛" for k in p["gate_fail"]]) or "无"
    vals=[
      (f"='门店逐项核验'!A{src}",p["pid"]),(f"='门店逐项核验'!B{src}",p["name"]),
      (f"='门店逐项核验'!AJ{src}",p["level"]),(f"='门店逐项核验'!AL{src}",p["result"]),
      (f"='门店逐项核验'!AK{src}",p["criteria_pass_count"]),(f"='门店逐项核验'!AH{src}",p["blocker_count"]),
      (f"='门店逐项核验'!AN{src}",p["owner"]),(f"='门店逐项核验'!AO{src}",p["sla_days"]),
      (f"='门店逐项核验'!AP{src}",to_excel(p["due_date"])),
      (f"='门店逐项核验'!AM{src}",p["action"]),(f"='门店逐项核验'!AQ{src}",p["priority"]),fail_txt]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt="yyyy-mm-dd" if j==9 else INT if j in (5,6,8,11) else None)
put(ws,8,1,"队列闭合",bold=True); ws.merge_cells("A8:D8")
for row,s in enumerate(RESULT_ORDER,9):
    put(ws,row,1,s); put(ws,row,2,(f'=COUNTIF($D$4:$D$6,A{row})',CNT[s]),fmt=INT); put(ws,row,3,(f'=B{row}/3',CNT[s]/3),fmt=PCT6)
put(ws,13,1,"合计",bold=True); put(ws,13,2,("=SUM(B9:B11)",3),fmt=INT,bold=True); put(ws,13,3,("=SUM(C9:C11)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[10,20,12,12,12,10,14,10,14,60,10,30]); wrap_all(ws,1)

# 审批说明与源数据快照
ws=wb.create_sheet("审批说明")
ws.cell(1,1,f"{ENTITY} · 审批说明与源数据快照").font=TF; ws.merge_cells("A1:R1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("优先级","阻断项→要件完整性→可提交/补正/暂缓；层级按项目属性独立路由"),
 ("审批基准时点",f"{BASE_DATE.isoformat()} 18:00；开业目标日以各项目计划开业日为准"),
 ("K1材料齐套","8项必备材料审核状态均为「有效」；待补正/未提交/已过期均不计"),
 ("K2门槛指标","停业≤14天、双轨≤30天、迁移率承诺≥85%、迁移截止距开业≥15天、切换窗口≤7天，五项全过"),
 ("K3迁移方案","迁移方案已批准、未迁移安抚预案已制定、权益延续承诺已出具，三项同时成立"),
 ("K4系统切换","POS/库存/会员/支付四链路全部联调通过、切换窗口≤7天、回退预案全部已演练"),
 ("K5成本可控","(停业窗口成本+双轨期成本)÷改造开办投资≤100%；成本按附件04台账实测口径复算"),
 ("K6投资回收","项目总投资÷月均净增≤60个月；月均净增=改造后月净利-现状月净利；除零以MAX(月净增,0.01)守卫"),
 ("审批层级","L3总部：投资≥150万或会员≥10000或旗舰改造或跨区；L2区域：投资≥50万或会员≥6000或标准改造或跨商圈；L1门店：其余"),
 ("阻断项","新址消防验收未取得/会员数据迁移安全评估未通过/物业交接清单未签署；状态进行中/处理中/未补齐一票暂缓，已解除不计"),
 ("统计口径","百分比格式0.000000%；金额万元Decimal+ROUND_HALF_UP两位；所有计数与金额勾稽差为0"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(18,1,"项目主数据快照（附件02只读镜像）").font=TF; ws.merge_cells("A18:R18")
snap_headers=["项目ID","项目名称","搬迁类型","行政区变更","商圈变更","改造等级","改造开办投资(万)","会员总数","计划停业天数","双轨天数","切换窗口天数","迁移率承诺","迁移截止距开业天数","计划开业日","迁移方案状态","安抚预案状态","权益延续状态","回退演练状态"]
for j,h in enumerate(snap_headers,1): put(ws,19,j,h,bold=True,fill=HDR)
for idx,p in enumerate(PVALUES):
    row=idx+20
    vals=[p["pid"],p["name"],p["move"],p["region"],p["circle"],p["reno"],float(p["invest_open"]),p["members"],
          p["shutdown"],p["dual"],p["window"],float(p["rate"]),p["offset"],p["open_date"],
          p["mig_plan"],p["comfort_plan"],p["equity"],p["fallback"]]
    fmts={7:NUM2,8:INT,9:INT,10:INT,11:INT,12:PCT6,13:INT,14:"yyyy-mm-dd"}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(24,1,"审批层级规则快照").font=TF; ws.merge_cells("A24:D24")
for j,h in enumerate(["层级","适用规则","路由对象","优先级"],1): put(ws,25,j,h,bold=True,fill=HDR)
for row,(lv,rule,owner_,pri) in enumerate([("总部级审批","投资≥150万或会员≥10000或旗舰改造或跨区","总部运营审批会",1),("区域级审批","投资≥50万或会员≥6000或标准改造或跨商圈（未达总部）","区域运营经理",2),("门店级审批","以上均不命中","门店店长+区域运营经理",3)],26):
    for j,v in enumerate([lv,rule,owner_,pri],1): put(ws,row,j,v,fmt=INT if j==4 else None)
autowidth(ws,[22,28,18,16,16,14,14,14,14,14,14,14,14,14,14,14,14,14]); wrap_all(ws,1)

# Save and independent readback validation.
name="老店搬迁改造开业审批报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
# Recompute final decisions from read-back evidence fields.
detail=wv["门店逐项核验"]
for idx,p in enumerate(PVALUES,4):
    blocker=detail.cell(idx,34).value
    pass_count=detail.cell(idx,37).value
    expected="暂缓提交" if blocker>0 else "补正后提交" if pass_count<6 else "可提交审批"
    assert expected == detail.cell(idx,38).value,(idx,expected,detail.cell(idx,38).value)
    assert detail.cell(idx,36).value == p["level"],(idx,detail.cell(idx,36).value,p["level"])
assert sum(wv["要件统计与层级"].cell(r,3).value for r in range(4,10)) == TOTAL_PASS
assert all(wv["成本投资勾稽"].cell(r,5).value == "通过" for r in range(11,17))
assert all(wv["材料链路核验"].cell(r,5).value == "通过" for r in range(53,59))
assert wv["阻断项核验"].cell(22,5).value == "通过"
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
ids_text={s:"、".join(p["pid"] for p in PVALUES if p["result"]==s) for s in RESULT_ORDER}
ids_level={s:"、".join(p["pid"] for p in PVALUES if p["level"]==s) for s in LEVEL_ORDER}
crit_ids={k:"、".join(p["pid"] for p in PVALUES if not p["criteria"][k]) or "无" for k,_n,_d in CRITERIA}
RESULT_PCT={s:pct6(D(CNT[s])/D(len(PVALUES))) for s in RESULT_ORDER}
LEVEL_PCT={s:pct6(D(LCNT[s])/D(len(PVALUES))) for s in LEVEL_ORDER}
CRIT_PCT={k:pct6(D(CRIT_PASS[k])/D(len(PVALUES))) for k,_n,_d in CRITERIA}
MEMBER_TOTAL=sum(r[1] for r in MIG_ROWS); CONFIRM_TOTAL=sum(r[3] for r in MIG_ROWS); REACH_TOTAL=sum(r[2] for r in MIG_ROWS)
ACTUAL_RATE=[D(r[3])/D(r[1]) for r in MIG_ROWS]
TODAY=date.today().isoformat()

stats_core={
 "project_total":len(PVALUES),"criterion_count":len(CRITERIA),"criterion_evaluations":TOTAL_CRIT,
 "criterion_pass_total":TOTAL_PASS,"criterion_fail_total":TOTAL_FAIL,
 "result_counts":{s:CNT[s] for s in RESULT_ORDER},"result_ids":{s:ids_text[s].split("、") if ids_text[s] else [] for s in RESULT_ORDER},
 "result_pct6":RESULT_PCT,"level_counts":{s:LCNT[s] for s in LEVEL_ORDER},"level_pct6":LEVEL_PCT,
 "level_ids":{s:ids_level[s].split("、") for s in LEVEL_ORDER},
 "criteria_pass_counts":CRIT_PASS,"criteria_fail_counts":CRIT_FAIL,"criteria_pass_pct6":CRIT_PCT,"criteria_fail_ids":crit_ids,
 "pass_count_distribution":{str(k):PASS_DIST[k] for k in sorted(PASS_DIST,reverse=True)},
 "material_item_total":len(PVALUES)*len(MATERIAL_DEFS),"material_valid":sum(p["mat_ok"] for p in PVALUES),
 "material_pending":MAT_STATUS_CNT["待补正"],"material_missing":MAT_STATUS_CNT["未提交"],"material_expired":MAT_STATUS_CNT["已过期"],
 "link_total":len(PVALUES)*len(LINK_NAMES),"link_passed":sum(p["link_pass"] for p in PVALUES),
 "link_failed":LINK_STATUS_CNT["未通过"],"link_unfallback":sum(p["link_unfallback"] for p in PVALUES),
 "migration_members_total":MEMBER_TOTAL,"migration_reached_total":REACH_TOTAL,"migration_confirmed_total":CONFIRM_TOTAL,
 "migration_actual_rate_pct6":[pct6(x) for x in ACTUAL_RATE],
 "blocker_event_total":len(BLOCKER_ROWS),"blocker_active":BLOCKER_ACTIVE_CNT,"blocker_resolved":len(BLOCKER_ROWS)-BLOCKER_ACTIVE_CNT,
 "blocker_affected_projects":sum(1 for p in PVALUES if p["blocker_count"]>0),"blocker_hit_total":sum(p["blocker_count"] for p in PVALUES),
 "invest_open_total":float(INVEST_OPEN_T),"window_cost_total":float(WINDOW_T),"revenue_loss_total":float(REVLSS_T),
 "dual_cost_total":float(DUAL_T),"move_cost_total":float(MOVEC_T),"ramp_loss_total":float(RAMP_T),
 "total_invest_total":float(TOTAL_INV_T),"monthly_delta_total":float(DELTA_T),"cum60_total":float(CUM60_T),
 "payback_months":{p["pid"]:float(p["payback"]) for p in PVALUES},
 "cost_ratio_pct6":{p["pid"]:pct6(p["cost_ratio"]) for p in PVALUES},
 "gate_fail_detail":{p["pid"]:p["gate_fail"] for p in PVALUES},
}
CLOSURE_DIFFS={
 "project_count":sum(CNT.values())-len(PVALUES),
 "level_count":sum(LCNT.values())-len(PVALUES),
 "criterion_count":(TOTAL_PASS+TOTAL_FAIL)-TOTAL_CRIT,
 "criterion_pass_cross":sum(CRIT_PASS.values())-TOTAL_PASS,
 "material_items":sum(p["mat_ok"]+len(p["mat_fail"]) for p in PVALUES)-len(PVALUES)*len(MATERIAL_DEFS),
 "material_status":MAT_STATUS_CNT["有效"]+MAT_STATUS_CNT["待补正"]+MAT_STATUS_CNT["未提交"]+MAT_STATUS_CNT["已过期"]-len(PVALUES)*len(MATERIAL_DEFS),
 "link_items":sum(p["link_pass"]+len(p["link_fail"]) for p in PVALUES)-len(PVALUES)*len(LINK_NAMES),
 "move_cost_bridge":float(INVEST_OPEN_T+MOVEC_T-TOTAL_INV_T),
 "cum60_bridge":float(DELTA_T*D(60)-TOTAL_INV_T-RAMP_T-CUM60_T),
 "pass_count_distribution":sum(PASS_DIST.values())-len(PVALUES),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

skill_desc="门店开业筹备工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新店选址评估、投资预算测算、证照办理、里程碑排期、审批材料编制与开业筹备的全链路管理。"
roles="门店开发专员、区域运营经理、门店筹备经理、零售运营专员、加盟管理专员"
ability_options="开业审批规则执行 ||| 投资回收测算计算 ||| 门槛指标逐项核对 ||| 审批材料齐套性检查 ||| 审批建议与层级判定"

prompt=f"""你是{COMPANY}门店筹备经理。2026-12-05 18:00为2026年老店搬迁改造开业审批批次基准时点，需对棉朵BloomBaby「棉朵之家」3个老店搬迁改造项目逐项核验开业审批要件并判定审批层级，输出《老店搬迁改造开业审批报告.xlsx》，供门店级/区域级/总部级审批提交使用。

现提供：附件01搬迁审批任务书与规则（六要件K1~K6、门槛阈值、三级审批层级、阻断项口径）；附件02门店搬迁项目清单（3个项目主数据：老址/新址/搬迁类型/改造等级/投资/会员/停业与双轨排期）；附件03审批材料与客户迁移台账（24项材料审核记录+3条会员迁移记录）；附件04系统切换与停业双轨台账（12条链路联调记录+3条成本台账）；附件05投资测算与审批层级矩阵（投资测算台账+层级判定矩阵+阻断项事件台账）。

请完成：①按K1~K6六要件逐项目核验——K1审批材料齐套（8项必备材料全部有效）、K2门槛指标逐项核对（停业≤14天、双轨≤30天、迁移率承诺≥85%、迁移截止距开业≥15天、切换窗口≤7天五项全过）、K3客户迁移方案完整（方案已批准+安抚预案已制定+权益延续已出具）、K4系统切换可行（POS/库存/会员/支付四链路全部联调通过+窗口≤7天+回退全部已演练）、K5停业与双轨成本可控（窗口成本+双轨成本≤改造开办投资）、K6投资回收达标（项目总投资÷月均净增≤60个月）；②多源交叉复算停业窗口成本、双轨期成本、营收损失、爬坡损失与项目总投资，金额勾稽差须为0；③阻断项一票暂缓——新址消防验收未取得、会员数据迁移安全评估未通过、物业交接清单未签署处于进行中/处理中/未补齐状态即命中，已解除不计；④按项目属性判定审批层级——总部级（投资≥150万或会员≥10000或旗舰改造或跨区）、区域级（投资≥50万或会员≥6000或标准改造或跨商圈）、门店级（其余），层级与提交结论独立判定；⑤输出逐项目结论（可提交审批/补正后提交/暂缓提交）、未通过要件与门槛、阻断覆盖、审批层级、执行动作、主责岗位、SLA与截止日，并完成计数、成本、投资与层级分布勾稽。

注意：本题为老店搬迁改造场景（存量门店迁移/停业窗口/双轨期），与新建直营批量开业、加盟店开业审批场景不同；不计算开业后经营预测，不执行装修施工或系统切换操作。所有金额用Decimal与ROUND_HALF_UP保留2位（万元），百分比保留6位小数；3家×6要件=18项判定必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《老店搬迁改造开业审批报告》目标结论
（{COMPANY} · 老店搬迁改造开业审批批次 · 基准时点2026-12-05 18:00）

一、总体结论
3个搬迁改造项目完成6要件共18项核验，通过11项、未通过7项。最终结论为可提交审批1个（P-01）、补正后提交1个（P-02）、暂缓提交1个（P-03）；审批层级为门店级1个、区域级1个、总部级1个，三类结论与三级层级各合计3个，占比均为33.333333%。

二、六要件核验
K1材料齐套通过1个（仅P-01），P-02缺W-02租赁合同待补正、P-03缺W-06停业计划待补正+W-08投资测算未提交；K2门槛指标通过1个（仅P-01），P-02迁移率承诺82%低于85%门槛、P-03停业15天>14天、双轨35天>30天、切换窗口9天>7天三项超标；K3迁移方案三项要件全部通过；K4系统切换通过2个，P-03会员管理系统联调未通过且四条链路回退预案均未演练；K5成本可控通过2个，P-03窗口+双轨成本177.05万超过改造开办投资168.00万（占比105.386905%）；K6投资回收通过2个，P-03回收期156.84月超过60月门槛。

三、成本与投资测算
改造开办投资合计292.30万；停业窗口成本合计86.52万（22.50/12.22/51.80）、营收损失合计69.61万、双轨期成本合计197.58万（48.05/24.28/125.25）、搬迁成本小计284.10万、爬坡期损失16.60万；项目总投资合计576.40万。月均净增合计6.60万，60月累计净现金流合计-197.00万。投资回收期P-01为54.16月、P-02为49.53月、P-03为156.84月。

四、阻断与层级判例
阻断项3起事件中2起活跃、均命中P-03：新址消防验收未取得（进行中）、会员数据迁移安全评估未通过（未补齐）；P-02物业交接清单已于2026-11-02解除不计。P-01区域级审批可提交，P-02门店级审批补正后提交（材料齐套+迁移率两项未过），P-03总部级审批暂缓（1/6要件通过+2起阻断）。

五、交付要求
交付物须保留3项目逐项六要件、5项门槛子核对、24项材料状态、12条链路联调、3起阻断事件、成本分项勾稽、投资回收测算、审批层级与执行队列；校验表须闭合3家、18项要件、24项材料、12条链路、3起阻断事件、576.40万总投资，所有勾稽差为0.00。"""

steps=[
 "锁定口径：以2026-12-05 18:00为审批基准时点；六要件、门槛阈值、三级层级规则与阻断项口径以附件01为准。",
 "核验材料与门槛：逐项目核对8项必备材料审核状态得出K1；对停业天数、双轨天数、迁移率承诺、迁移截止距开业、切换窗口五项门槛逐项判定得出K2。",
 "核验迁移与切换：按迁移方案/安抚预案/权益延续三要件判定K3；按四链路联调状态、切换窗口与回退演练判定K4。",
 "复算成本与投资：按附件04台账口径复算窗口成本、营收损失、双轨成本、爬坡损失与项目总投资；判定K5成本占比与K6回收期。",
 "执行阻断优先与层级判定：归集进行中/处理中/未补齐阻断事件一票暂缓；按投资/会员/改造等级/行政区/商圈属性判定门店/区域/总部层级。",
 "编制报告与闭合：输出逐项目结论、未通过要件与门槛、阻断覆盖、层级、动作、岗位、SLA与截止日；复核3家、18项要件、24项材料、12条链路、3起阻断、576.40万投资勾稽差均为0。",
]

rubrics=[
 ["六要件逐项核验完整且口径正确","3个搬迁改造项目均须完成K1~K6判定，共18项；通过11项、未通过7项；不得跳过任一要件或用总分替代逐项判定","开业审批是多门禁组合，逐项核验决定补正路径与提交状态","附件01六要件规则、交付物门店逐项核验/要件统计与层级","K1~K6通过数为1/1/3/2/2/2，合计11；判定项18，容差±0","允许调整列顺序，但每项要件、每项目结果和证据字段必须可追溯","只给最终审批结论、不列六要件或把三项目合一平均——要件核验失败"],
 ["门槛指标逐项核对正确","5项门槛×3项目=15项子核对全部列出；P-02仅迁移率承诺82%<85%未过，P-03停业15>14天、双轨35>30天、窗口9>7天三项未过","门槛逐项核对是K2的证据基础，漏项会导致补正清单不可执行","附件01门槛规则、交付物门店逐项核验W~AA列","15项子核对中12项通过、3项未通过；P-01五项全过，容差±0","允许把五项门槛合并为一行展示，但每项数值与判定必须可见","只报K2结论不列门槛明细、或把P-02迁移率判为通过——门槛核对失败"],
 ["审批材料齐套性检查正确","24项材料（8项×3项目）逐项核对；有效21项、待补正2项、未提交1项；P-01为8/8、P-02为7/8（W-02待补正）、P-03为6/8（W-06待补正+W-08未提交）","材料齐套性是K1硬条件，状态口径必须区分有效/待补正/未提交/已过期","附件03材料台账、交付物材料链路核验","K1通过数=1；有效21+待补正2+未提交1=24，容差±0","允许增加材料版本或复核人字段，但8项清单与状态口径不得改变","把待补正当有效、漏算P-03两项缺口或材料数不闭合——齐套检查失败"],
 ["系统切换链路核验正确","12条链路（4链路×3项目）逐项核对；已通过11条、未通过1条（P-03会员管理系统）；回退未演练4条均属P-03","四链路联调+窗口+回退演练共同构成K4，单链路失败即整项未过","附件04系统切换台账、交付物材料链路核验","K4通过数=2；已通过11+未通过1=12，未演练4条，容差±0","允许按链路分组展示，但联调状态、窗口天数与演练状态必须逐条保留","只看链路数量不看状态、漏掉P-03会员链路未通过或回退未演练——切换核验失败"],
 ["停业窗口与双轨期成本测算正确","窗口期成本合计86.52万=22.50+12.22+51.80；双轨期成本合计197.58万=48.05+24.28+125.25；营收损失69.61万、爬坡损失16.60万；分项与合计勾稽差=0","停业窗口与双轨期是搬迁特有成本，口径错误会污染K5与总投资","附件04成本台账、交付物成本投资勾稽","窗口86.52+双轨197.58=搬迁小计284.10；总投资576.40=改造292.30+284.10，容差±0.01万","允许增列房租分摊或促销费用明细，但五项成本口径不得改变","漏算安抚费/双轨营销费、双轨天数用错或勾稽差非零——成本测算失败"],
 ["投资回收测算计算正确","项目总投资=改造开办投资+窗口成本+双轨成本；月均净增=改造后月净利-现状月净利；回收期=总投资÷月净增，P-01为54.16月、P-02为49.53月、P-03为156.84月","回收期≤60个月为K6门槛，除零须以MAX(月净增,0.01)守卫","附件05投资测算台账、交付物成本投资勾稽V列","回收期54.16/49.53/156.84月；K6通过2家；60月累计净现金流合计-197.00万，容差±0.01","允许补充IRR或敏感性分析，但回收期口径与60月门槛不得改变","用改造投资代替总投资、净增方向算反或回收期超标判通过——回收测算失败"],
 ["阻断项判定与优先级正确","阻断事件3起：P-03新址消防验收未取得（进行中）+会员数据迁移安全评估未通过（未补齐）2起活跃，P-02物业交接清单已解除不计；任一活跃命中即暂缓提交","阻断项一票暂缓优先于要件判定，已解除事件不得计入","附件05阻断项台账、交付物阻断项核验","活跃2起+已解除1起=3起；P-03命中2、P-01/P-02命中0；暂缓提交1家，容差±0","允许把已解除事件列入历史记录，但不得计入活跃命中","先判可提交再附带提阻断、或把已解除事件计为命中——优先级错误"],
 ["审批层级判定与结论分布正确","层级按项目属性独立路由：P-01区域级（投资86.50万+会员8620+标准改造+跨商圈）、P-02门店级（投资37.80万+会员5340+轻改造+同商圈）、P-03总部级（投资168.00万+会员12800+旗舰改造）；结论为可提交1/补正1/暂缓1","层级决定审批路由、结论决定当前能否提交，二者必须分开判定且互斥","附件01层级矩阵、交付物门店逐项核验AJ/AL列","层级门店1/区域1/总部1；结论可提交1/补正1/暂缓1；SLA为5/10/3天，容差±0","允许在层级判定中附加风险提示，但L1/L2/L3触发规则不得改变","用结论反推层级、把P-03判为区域级或三家结论相同——层级判定失败"],
 ["统计闭合、舍入与精度正确","3家×6要件=18项（通过11+未通过7）；结论与层级各3类合计3；24项材料、12条链路、3起阻断全部闭合；金额万元Decimal+ROUND_HALF_UP两位，百分比6位小数","审计报告必须可复算，勾稽差和精度直接影响审批可信度","附件05统计口径、交付物要件统计与层级/成本投资勾稽","占比33.333333%×3；总投资576.40万、搬迁成本284.10万，勾稽差0.00","允许增加更多校验项，但不得改变分母、精度或互斥分类","百分比只保留2位、用银行家舍入、类别重叠或勾稽差非零——统计错误"],
 ["老店搬迁治理洞察与执行建议（加分项）","提出至少1条基于实算结果的治理建议，如优先推动P-03消防验收与数据迁移评估解除阻断、P-02补交租赁合同并重报迁移率方案、将P-01区域级审批作为搬迁改造标准模板、或针对双轨期成本占比96.56%~105.39%建立成本预警","加分项考察把审批底稿转化为搬迁治理与排期决策的能力","交付物审批结论总览、审批路由队列、阻断项核验","建议必须引用具体项目、要件、金额或比例，不得为空泛表述","允许其他等价洞察，如按SLA分层推进或复盘停业窗口排期","只复述结论、无数据支撑，或建议绕过阻断项直接提交——不构成加分"],
]

spec={
 "tid":TID,"s2":"门店开业筹备工作流","s3":"提交门店开业审批","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"8年零售连锁门店开发与搬迁改造管理经验，主导过棉朵BloomBaby「棉朵之家」多店搬迁改造项目；熟悉开业审批规则执行、投资回收测算（项目总投资÷月均净增≤60个月）、门槛指标逐项核对（停业≤14天/双轨≤30天/迁移率承诺≥85%/迁移截止距开业≥15天/切换窗口≤7天）、审批材料齐套性检查（8项必备材料）、系统切换四链路联调与回退演练、停业窗口与双轨期成本测算、存量客户迁移方案核验及门店/区域/总部三级审批层级判定；能够把多源台账转化为可审计、可复算的开业审批报告。",
 "prompt":prompt,
 "attach_list":"附件01_搬迁审批任务书与规则.xlsx；附件02_门店搬迁项目清单.xlsx；附件03_审批材料与客户迁移台账.xlsx；附件04_系统切换与停业双轨台账.xlsx；附件05_投资测算与审批层级矩阵.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为老店搬迁改造开业审批不是单表状态检查。附件01固化六要件、门槛阈值、三级审批层级与阻断项口径；附件02提供3个项目的老址/新址/搬迁类型/改造等级/投资/会员与停业双轨排期；附件03提供24项材料审核状态与3条会员迁移记录；附件04提供12条系统链路联调记录与3条停业/双轨成本台账；附件05提供投资测算台账、审批层级矩阵与3起阻断事件。缺任一附件，材料齐套、链路联调、成本勾稽、投资回收或层级判定均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"老店搬迁改造开业审批报告.xlsx（deliverables/，8个工作表：审批结论总览/门店逐项核验/要件统计与层级/成本投资勾稽/材料链路核验/阻断项核验/审批路由队列/审批说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出基准时点、门槛参数、结论与层级分布及关键合计；门店逐项核验保留3项目×6要件、5项门槛子核对、24项材料计数、12条链路计数、阻断命中、审批层级与最终结论；要件统计闭合18项判定与结论/层级分布；成本投资勾稽桥接窗口、双轨、搬迁小计、总投资与回收期；材料链路核验保留24+12条明细与分项目汇总；阻断项核验核对3起事件活跃状态；路由队列给出岗位、SLA与截止日；说明表保存项目快照与层级规则。该底稿是门店/区域/总部三级审批提交的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"门店筹备经理"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="开业审批规则执行 \\|\\|\\| 投资回收测算计算 \\|\\|\\| 门槛指标逐项核对 \\|\\|\\| 审批材料齐套性检查 \\|\\|\\| 审批建议与层级判定 [5/5]"
task_md=f'''---
title: 提交门店开业审批 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 提交门店开业审批 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 门店开业筹备工作流 |
| 三级Skill | 提交门店开业审批 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵（上海）母婴科技有限公司「棉朵之家」2026年老店搬迁改造开业审批批次。基准时点为2026-12-05 18:00，对象是3个老店搬迁改造项目（整体搬迁2个、分步搬迁1个）。任务链路为六要件逐项核验→门槛指标逐项核对→材料齐套与链路联调复算→停业窗口/双轨期/投资回收测算→阻断项一票暂缓→门店/区域/总部三级审批层级判定→执行队列与勾稽闭合。

## 与同波其他题区隔

- 本题为**老店搬迁改造**场景（存量门店迁移、停业窗口期成本、双轨运营期测算），与同 s3 的新建直营批量开业审批、加盟店开业审批题目完全不同：审批要素、责任链与判例类型均不同。
- 核心证据是六要件K1~K6、5项门槛子核对、24项材料状态、12条系统链路联调、3起阻断事件与三级审批层级规则。
- 结论为可提交审批/补正后提交/暂缓提交三类；层级为门店级/区域级/总部级三级，二者独立判定。
- 本题只做搬迁改造开业审批核验与层级判定，不做新店选址评估、加盟招商审核或开业后经营预测。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组契约；`ability_pick=[0,1,2,3,4]`，构建器合成 `[5/5]`。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 项目：3个；要件：6项/项目；判定项：18项，通过{TOTAL_PASS}项、未通过{TOTAL_FAIL}项。
- 最终结论：可提交{CNT["可提交审批"]}（{ids_text["可提交审批"]}）、补正{CNT["补正后提交"]}（{ids_text["补正后提交"]}）、暂缓{CNT["暂缓提交"]}（{ids_text["暂缓提交"]}），合计{sum(CNT.values())}。
- 审批层级：门店级{LCNT["门店级审批"]}（{ids_level["门店级审批"]}）、区域级{LCNT["区域级审批"]}（{ids_level["区域级审批"]}）、总部级{LCNT["总部级审批"]}（{ids_level["总部级审批"]}）。
- 六要件通过数：K1 {CRIT_PASS["K1"]}、K2 {CRIT_PASS["K2"]}、K3 {CRIT_PASS["K3"]}、K4 {CRIT_PASS["K4"]}、K5 {CRIT_PASS["K5"]}、K6 {CRIT_PASS["K6"]}。
- 材料：24项；有效{sum(p["mat_ok"] for p in PVALUES)}、待补正{MAT_STATUS_CNT["待补正"]}、未提交{MAT_STATUS_CNT["未提交"]}。
- 链路：12条；已通过{sum(p["link_pass"] for p in PVALUES)}、未通过{LINK_STATUS_CNT["未通过"]}；回退未演练{sum(p["link_unfallback"] for p in PVALUES)}条。
- 成本：改造开办投资{INVEST_OPEN_T:.2f}万、窗口{WINDOW_T:.2f}万、双轨{DUAL_T:.2f}万、搬迁小计{MOVEC_T:.2f}万、总投资{TOTAL_INV_T:.2f}万；回收期{float(PVALUES[0]["payback"]):.2f}/{float(PVALUES[1]["payback"]):.2f}/{float(PVALUES[2]["payback"]):.2f}月。
- 阻断：事件{len(BLOCKER_ROWS)}起，活跃{BLOCKER_ACTIVE_CNT}起（均P-03）、已解除{len(BLOCKER_ROWS)-BLOCKER_ACTIVE_CNT}起。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_搬迁审批任务书与规则.xlsx、附件02_门店搬迁项目清单.xlsx、附件03_审批材料与客户迁移台账.xlsx、附件04_系统切换与停业双轨台账.xlsx、附件05_投资测算与审批层级矩阵.xlsx
- `deliverables/`（1）：老店搬迁改造开业审批报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 提交门店开业审批 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 提交门店开业审批

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 门店开业筹备工作流 |
| 三级Skill | 提交门店开业审批 |
| 场景 | 老店搬迁改造开业审批：存量客户迁移+新址系统切换+停业窗口成本+双轨期测算+三级审批层级判定 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：开业审批规则执行、投资回收测算计算、门槛指标逐项核对、审批材料齐套性检查、审批建议与层级判定。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 审批基准时点：2026-12-05 18:00；对象：3个老店搬迁改造项目。
- 判定优先级：阻断项→要件完整性→可提交/补正/暂缓；层级独立路由。
- K1材料：8项必备材料全部「有效」；K2门槛：停业≤14/双轨≤30/迁移率≥85%/截止≥15/窗口≤7五项全过；K3迁移方案三要件；K4四链路联调+窗口+回退演练；K5窗口+双轨≤改造开办投资；K6总投资÷月净增≤60月。
- 层级：L3总部（投资≥150万或会员≥10000或旗舰或跨区）、L2区域（投资≥50万或会员≥6000或标准改造或跨商圈）、L1门店（其余）。
- 阻断项：新址消防验收未取得/会员数据迁移安全评估未通过/物业交接清单未签署，活跃状态一票暂缓。

## 与同 s3 姊妹题的实质区隔（wave66 T1/T2/T3）

本题=T3老店搬迁改造：存量门店迁移、停业窗口期成本、双轨运营期测算、三级搬迁审批层级。与T1新建直营店批量开业审批（候选点位投资回收+门槛核对+材料齐套）和T2加盟店开业审批（加盟商资质+统一形象/物料/培训考核+区域督导签字链）在项目来源、审批要素、责任链与判例类型上完全不同；本题不涉及选址评估、加盟审核或新建投资回收测算口径。

## 关键数字（stats.json实算）

- 结论：可提交{CNT["可提交审批"]}（{ids_text["可提交审批"]}）、补正{CNT["补正后提交"]}（{ids_text["补正后提交"]}）、暂缓{CNT["暂缓提交"]}（{ids_text["暂缓提交"]}）；合计{sum(CNT.values())}，闭合差{CLOSURE_DIFFS["project_count"]}。
- 层级：门店{LCNT["门店级审批"]}（{ids_level["门店级审批"]}）、区域{LCNT["区域级审批"]}（{ids_level["区域级审批"]}）、总部{LCNT["总部级审批"]}（{ids_level["总部级审批"]}）。
- 要件：通过{TOTAL_PASS}、未通过{TOTAL_FAIL}，合计{TOTAL_CRIT}；通过数分布为6项{PASS_DIST[6]}家、4项{PASS_DIST[4]}家、1项{PASS_DIST[1]}家。
- 材料：24项=有效{sum(p["mat_ok"] for p in PVALUES)}+待补正{MAT_STATUS_CNT["待补正"]}+未提交{MAT_STATUS_CNT["未提交"]}；链路12条=已通过{sum(p["link_pass"] for p in PVALUES)}+未通过{LINK_STATUS_CNT["未通过"]}。
- 成本：改造开办{INVEST_OPEN_T:.2f}万、窗口{WINDOW_T:.2f}万、双轨{DUAL_T:.2f}万、搬迁小计{MOVEC_T:.2f}万、总投资{TOTAL_INV_T:.2f}万；回收期{float(PVALUES[0]["payback"]):.2f}/{float(PVALUES[1]["payback"]):.2f}/{float(PVALUES[2]["payback"]):.2f}月。
- 阻断：{len(BLOCKER_ROWS)}起事件=活跃{BLOCKER_ACTIVE_CNT}+已解除{len(BLOCKER_ROWS)-BLOCKER_ACTIVE_CNT}；命中{sum(p["blocker_count"] for p in PVALUES)}次、影响{sum(1 for p in PVALUES if p["blocker_count"]>0)}家。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_搬迁审批任务书与规则.xlsx、附件02_门店搬迁项目清单.xlsx、附件03_审批材料与客户迁移台账.xlsx、附件04_系统切换与停业双轨台账.xlsx、附件05_投资测算与审批层级矩阵.xlsx
- deliverables/：老店搬迁改造开业审批报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"approval_base_date":BASE_DATE.isoformat(),
 "thresholds":{"shutdown_max":SHUT_MAX,"dual_max":DUAL_MAX,"rate_min":RATE_MIN,"offset_min":OFFSET_MIN,"window_max":WINDOW_MAX,"payback_max_months":PAYBACK_MAX,"cost_ratio_max":1.0},
 "level_thresholds":{"invest_l3":float(INVEST_L3),"member_l3":MEMBER_L3,"invest_l2":float(INVEST_L2),"member_l2":MEMBER_L2},
 "project_summary":{p["pid"]:dict(name=p["name"],move=p["move"],region=p["region"],circle=p["circle"],reno=p["reno"],
   invest_open=float(p["invest_open"]),members=p["members"],shutdown=p["shutdown"],dual=p["dual"],window=p["window"],
   rate=float(p["rate"]),offset=p["offset"],open_date=p["open_date"].isoformat(),
   window_cost=float(p["window_cost"]),revenue_loss=float(p["revenue_loss"]),dual_cost=float(p["dual_cost"]),
   move_cost=float(p["move_cost"]),ramp_loss=float(p["ramp_loss"]),total_invest=float(p["total_invest"]),
   monthly_delta=float(p["monthly_delta"]),payback_months=float(p["payback"]),cum60=float(p["cum60"]),cost_ratio_pct6=pct6(p["cost_ratio"]),
   mat_ok=p["mat_ok"],mat_fail=p["mat_fail"],link_pass=p["link_pass"],link_fail=p["link_fail"],link_unfallback=p["link_unfallback"],
   gate_fail=p["gate_fail"],criteria_pass_count=p["criteria_pass_count"],failed_criteria=p["failed_criteria"],
   blocker_count=p["blocker_count"],blocker_types=p["blocker_types"],level=p["level"],result=p["result"],
   owner=p["owner"],sla_days=p["sla_days"],due_date=p["due_date"].isoformat()) for p in PVALUES},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp(万元)","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","results":stats["result_counts"],"levels":stats["level_counts"],"criterion_pass_total":TOTAL_PASS,"total_invest_total":stats["total_invest_total"]},ensure_ascii=False))
