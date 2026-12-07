#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037451485974326 年度集中清退批次商家清退条件核验。"""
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

TID = "7709037451485974326"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
FREEZE = date(2026, 11, 30)
ROLLING_START = FREEZE - timedelta(days=364)
BATCH_CLOSE = date(2026, 12, 31)
DORMANCY_MIN = 180
FORCE_POINTS = 12
LICENSE_MIN_DAYS = 30
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"

# 商家主数据：id, 店铺, 发起/申请类型, 最近经营日, 证照剩余天数, 实名状态, 账户状态,
# 未结订单, 在途订单, 售后中, 纠纷中, 待结算金额, 未缴罚款, 退款准备金缺口,
# 未完结赔付, 应缴保证金, 保证金余额, 保证金处置状态
MERCHANT_ROWS = [
 ("M-01","恒贝母婴用品店","平台发起","2026-03-15",220,"正常","正常",0,0,0,0,"0.00","0.00","0.00",0,"50000.00","50000.00","已确认"),
 ("M-02","安哺之家专营店","平台发起","2026-01-28",180,"正常","正常",0,0,0,0,"0.00","0.00","0.00",0,"80000.00","80000.00","已确认"),
 ("M-03","童语优选店","平台发起","2026-05-24",310,"正常","正常",0,0,0,0,"0.00","0.00","0.00",0,"30000.00","30000.00","已确认"),
 ("M-04","初乳时光专营店","平台发起","2025-11-30",420,"正常","正常",0,0,0,0,"0.00","0.00","0.00",0,"50000.00","50000.00","已确认"),
 ("M-05","星贝母婴仓","主动申请","2026-08-02",260,"正常","正常",0,0,0,0,"0.00","0.00","0.00",0,"30000.00","30000.00","已确认"),
 ("M-06","小满婴童用品店","主动申请","2026-05-04",190,"正常","正常",0,0,0,0,"0.00","0.00","0.00",0,"30000.00","30000.00","已确认"),
 ("M-07","禾苗亲子店","主动申请","2026-09-03",330,"正常","正常",0,0,0,0,"0.00","0.00","0.00",0,"50000.00","50000.00","已确认"),
 ("M-08","布谷童趣店","主动申请","2026-04-05",280,"正常","正常",0,0,0,0,"0.00","0.00","0.00",0,"30000.00","30000.00","已确认"),
 ("M-09","蓝湾母婴店","协商意向","2026-04-24",240,"正常","正常",0,0,0,0,"0.00","0.00","0.00",0,"50000.00","50000.00","已确认"),
 ("M-10","甜橙亲子用品店","平台发起","2025-11-05",500,"正常","正常",0,0,0,0,"0.00","0.00","0.00",0,"80000.00","80000.00","已确认"),
 ("M-11","青禾婴童店","协商意向","2026-06-01",210,"正常","正常",0,0,0,0,"0.00","0.00","0.00",0,"30000.00","30000.00","已确认"),
 ("M-12","沐光母婴专营店","平台发起","2025-11-30",460,"正常","正常",0,0,0,0,"0.00","0.00","0.00",0,"50000.00","50000.00","已确认"),
 ("M-13","柚宝生活用品店","平台发起","2026-02-10",175,"正常","正常",0,0,0,0,"0.00","1800.00","500.00",0,"50000.00","50000.00","已确认"),
 ("M-14","暖树亲子店","平台发起","2026-03-01",205,"正常","正常",2,1,1,0,"0.00","0.00","0.00",0,"50000.00","50000.00","已确认"),
 ("M-15","栗子童趣店","平台发起","2026-04-15",12,"异常","正常",0,0,0,0,"0.00","0.00","0.00",0,"30000.00","30000.00","已确认"),
 ("M-16","云朵喂养用品店","平台发起","2026-01-19",260,"正常","正常",0,0,0,0,"0.00","0.00","0.00",2,"50000.00","42000.00","未确认"),
 ("M-17","鹿鸣母婴店","平台发起","2026-08-23",45,"正常","正常",0,0,0,0,"3200.00","0.00","0.00",0,"30000.00","30000.00","已确认"),
 ("M-18","木棉宝贝用品店","平台发起","2026-02-18",300,"正常","正常",0,0,0,0,"0.00","0.00","0.00",0,"50000.00","50000.00","已确认"),
 ("M-19","麦芽亲子店","主动申请","2026-07-10",150,"正常","正常",0,0,0,0,"0.00","0.00","0.00",0,"30000.00","30000.00","已确认"),
 ("M-20","珊瑚母婴店","协商意向","2026-04-30",275,"正常","正常",0,0,0,0,"0.00","0.00","0.00",0,"50000.00","50000.00","已确认"),
]

# 违规台账：case, merchant, date, points, level, status, category, closure
VIOLATION_ROWS = [
 ("V-001","M-01","2026-02-10",6,"一般","有效","商品信息违规","已结案"),
 ("V-002","M-01","2026-06-12",12,"严重","有效","消费者权益违规","已结案"),
 ("V-003","M-02","2026-01-15",12,"严重","有效","消费者权益违规","已结案"),
 ("V-004","M-02","2026-08-21",6,"一般","有效","发货履约违规","已结案"),
 ("V-005","M-02","2025-11-05",12,"严重","有效","消费者权益违规","已结案"),
 ("V-006","M-02","2026-04-30",6,"一般","已撤销","售后服务违规","已撤销"),
 ("V-007","M-02","2026-09-14",6,"一般","有效","商品信息违规","已结案"),
 ("V-008","M-03","2026-03-11",6,"一般","有效","发货履约违规","已结案"),
 ("V-009","M-03","2026-10-01",6,"一般","有效","售后服务违规","已结案"),
 ("V-010","M-04","2026-05-04",4,"一般","有效","商品信息违规","已结案"),
 ("V-011","M-04","2026-07-19",4,"严重","有效","消费者权益违规","已结案"),
 ("V-012","M-06","2026-02-15",2,"一般","有效","发货履约违规","已结案"),
 ("V-013","M-06","2026-08-05",2,"一般","有效","售后服务违规","已结案"),
 ("V-014","M-07","2026-09-01",2,"一般","有效","商品信息违规","已结案"),
 ("V-015","M-09","2026-01-20",3,"一般","有效","交易纠纷违规","已结案"),
 ("V-016","M-09","2026-06-23",3,"一般","有效","售后服务违规","已结案"),
 ("V-017","M-10","2026-04-16",3,"一般","有效","发货履约违规","已结案"),
 ("V-018","M-11","2025-12-20",4,"一般","有效","资质信息违规","已结案"),
 ("V-019","M-11","2026-07-07",4,"一般","有效","售后服务违规","已结案"),
 ("V-020","M-13","2026-03-03",6,"一般","有效","消费者权益违规","已结案"),
 ("V-021","M-13","2026-10-11",6,"一般","有效","发货履约违规","已结案"),
 ("V-022","M-17","2026-02-08",3,"一般","有效","商品信息违规","已结案"),
 ("V-023","M-17","2026-05-22",2,"一般","有效","售后服务违规","已结案"),
 ("V-024","M-18","2026-01-09",6,"一般","有效","消费者权益违规","已结案"),
 ("V-025","M-18","2026-09-18",6,"严重","有效","消费者权益违规","已结案"),
 ("V-026","M-05","2025-10-15",6,"一般","有效","商品信息违规","已结案"),
 ("V-027","M-05","2026-08-10",2,"一般","已撤销","售后服务违规","已撤销"),
 ("V-028","M-08","2025-12-01",3,"一般","有效","发货履约违规","已结案"),
 ("V-029","M-20","2026-06-30",2,"一般","有效","商品信息违规","已结案"),
]

# 否决事件：event, merchant, type, status, start_date, evidence
VETO_ROWS = [
 ("X-001","M-18","司法冻结","进行中","2026-09-12","账户资金被司法冻结，解冻前禁止退出"),
 ("X-002","M-19","平台调查","进行中","2026-10-08","涉嫌资质异常的专项调查未结案"),
 ("X-003","M-20","重大投诉","处理中","2026-10-29","婴幼儿用品安全群体性投诉未完成和解"),
 ("X-004","M-20","证据缺失","未补齐","2026-11-06","协商意向书缺少法定代表人签署页"),
]
VETO_TYPES = ["司法冻结","平台调查","重大投诉","证据缺失"]
CRITERIA = [
 ("C1","清退触发事实","休眠≥180天、滚动违规积分≥12分、主动申请或协商意向任一成立"),
 ("C2","主体资料有效","证照剩余≥30天，实名状态与账户状态均正常"),
 ("C3","交易义务清零","未结订单+在途订单+售后中+纠纷中=0"),
 ("C4","财务义务清零","待结算金额+未缴罚款+退款准备金缺口=0.00"),
 ("C5","保障与保证金处置","未完结赔付=0、保证金缺口=0.00且处置状态已确认"),
 ("C6","无否决项","司法冻结、平台调查、重大投诉、证据缺失合计=0"),
]
RESULT_ORDER = ["强制通道适用","主动通道适用","协商通道适用","条件未满足","否决暂缓"]
CHANNEL_ORDER = ["强制通道适用","主动通道适用","协商通道适用"]
ACTION = {
 "强制通道适用":"发起强制清退审批；冻结新订单并保留消费者赔付额度",
 "主动通道适用":"进入主动退出通道；核对资料归档与保证金退还",
 "协商通道适用":"启动协商清退；签署退出协议并锁定义务清零时点",
 "条件未满足":"补齐未通过要件后复审；暂不进入清退审批",
 "否决暂缓":"暂停清退；待否决项解除并完成证据复核",
}
OWNER = {
 "强制通道适用":"风控运营专员",
 "主动通道适用":"平台清退专员",
 "协商通道适用":"商家运营经理",
 "条件未满足":"商家结算专员",
 "否决暂缓":"合规专员",
}
SLA = {"否决暂缓":5,"强制通道适用":7,"条件未满足":10,"协商通道适用":15,"主动通道适用":20}

VIOLATIONS = []
for case, mid, day, points, level, status, category, closure in VIOLATION_ROWS:
    d0 = dt(day)
    in_window = ROLLING_START <= d0 <= FREEZE
    active = status == "有效" and in_window
    VIOLATIONS.append(dict(case=case,merchant=mid,date=d0,points=points,level=level,status=status,
                           category=category,closure=closure,in_window=in_window,active=active,
                           active_points=points if active else 0,severe_active=1 if active and level=="严重" else 0,
                           exclude_reason="计入" if active else ("状态排除" if status!="有效" else "窗口外排除")))

def veto_count(mid, typ):
    return sum(1 for v in VETO_ROWS if v[1] == mid and v[2] == typ)

def base_channel(m):
    if m["violation_points"] >= FORCE_POINTS or m["severe_count"] > 0:
        return "强制通道适用"
    if m["request_type"] == "主动申请":
        return "主动通道适用"
    return "协商通道适用"

MERCHANTS = {}
for row in MERCHANT_ROWS:
    (mid,shop,req,last,license_days,realname,account,open_orders,transit,aftersales,disputes,
     settlement,penalty,reserve,compensation,dep_req,dep_bal,dep_status) = row
    last_active = dt(last)
    dormancy = (FREEZE - last_active).days
    vrows = [v for v in VIOLATIONS if v["merchant"] == mid and v["active"]]
    points = sum(v["points"] for v in vrows)
    severe = sum(1 for v in vrows if v["level"] == "严重")
    settlement, penalty, reserve = money(settlement), money(penalty), money(reserve)
    dep_req, dep_bal = money(dep_req), money(dep_bal)
    transaction_total = open_orders + transit + aftersales + disputes
    financial_total = money(settlement + penalty + reserve)
    dep_gap = money(max(dep_req - dep_bal, Decimal("0.00")))
    vetoes = {typ:veto_count(mid,typ) for typ in VETO_TYPES}
    veto_hits = sum(vetoes.values())
    m = dict(id=mid,shop=shop,request_type=req,last_active=last_active,dormancy_days=dormancy,
             license_days=license_days,realname=realname,account=account,
             open_orders=open_orders,transit_orders=transit,aftersales_cases=aftersales,dispute_cases=disputes,
             transaction_total=transaction_total,settlement=settlement,unpaid_penalty=penalty,reserve_gap=reserve,
             financial_total=financial_total,compensation_cases=compensation,deposit_required=dep_req,
             deposit_balance=dep_bal,deposit_gap=dep_gap,deposit_status=dep_status,
             judicial_count=vetoes["司法冻结"],investigation_count=vetoes["平台调查"],
             major_complaint_count=vetoes["重大投诉"],evidence_missing_count=vetoes["证据缺失"],
             veto_hits=veto_hits,violation_points=points,severe_count=severe,
             active_case_count=len(vrows))
    crit = {
        "C1": dormancy >= DORMANCY_MIN or points >= FORCE_POINTS or req in ("主动申请","协商意向"),
        "C2": license_days >= LICENSE_MIN_DAYS and realname == "正常" and account == "正常",
        "C3": transaction_total == 0,
        "C4": financial_total == Decimal("0.00"),
        "C5": compensation == 0 and dep_gap == Decimal("0.00") and dep_status == "已确认",
        "C6": veto_hits == 0,
    }
    m["criteria"] = crit
    m["criteria_pass_count"] = sum(1 for ok in crit.values() if ok)
    m["failed_criteria"] = [k for k,ok in crit.items() if not ok]
    first_five_pass = all(crit[k] for k in ("C1","C2","C3","C4","C5"))
    m["candidate_channel"] = base_channel(m) if first_five_pass else "要件未齐"
    if veto_hits > 0:
        result = "否决暂缓"
    elif m["criteria_pass_count"] < 6:
        result = "条件未满足"
    else:
        result = base_channel(m)
    m["result"] = result
    m["action"] = ACTION[result]
    m["owner"] = OWNER[result]
    m["sla_days"] = SLA[result]
    m["due_date"] = FREEZE + timedelta(days=SLA[result])
    m["priority"] = {"否决暂缓":1,"强制通道适用":2,"条件未满足":3,"协商通道适用":4,"主动通道适用":5}[result]
    m["veto_override"] = "无否决" if veto_hits == 0 else ("覆盖" if m["candidate_channel"] != "要件未齐" else "未覆盖")
    MERCHANTS[mid] = m

MVALUES = list(MERCHANTS.values())
CNT = Counter(m["result"] for m in MVALUES)
CRIT_PASS = {k:sum(1 for m in MVALUES if m["criteria"][k]) for k,_n,_d in CRITERIA}
CRIT_FAIL = {k:len(MVALUES)-CRIT_PASS[k] for k,_n,_d in CRITERIA}
TOTAL_CRIT = len(MVALUES) * len(CRITERIA)
TOTAL_PASS = sum(m["criteria_pass_count"] for m in MVALUES)
TOTAL_FAIL = TOTAL_CRIT - TOTAL_PASS
PASS_COUNT_DIST = Counter(m["criteria_pass_count"] for m in MVALUES)
assert len(MVALUES) == 20 and len(VIOLATIONS) == 29 and len(VETO_ROWS) == 4
assert {s:CNT[s] for s in RESULT_ORDER} == {"强制通道适用":4,"主动通道适用":4,"协商通道适用":4,"条件未满足":5,"否决暂缓":3}
assert CRIT_PASS == {"C1":19,"C2":19,"C3":19,"C4":18,"C5":19,"C6":17}
assert TOTAL_CRIT == 120 and TOTAL_PASS == 111 and TOTAL_FAIL == 9
assert PASS_COUNT_DIST == Counter({6:12,5:7,4:1})

ACTIVE_CASES = sum(1 for v in VIOLATIONS if v["active"])
STATUS_EXCLUDED = sum(1 for v in VIOLATIONS if v["status"] != "有效")
WINDOW_EXCLUDED = sum(1 for v in VIOLATIONS if v["status"] == "有效" and not v["in_window"])
ACTIVE_POINTS = sum(v["active_points"] for v in VIOLATIONS)
SEVERE_ACTIVE = sum(v["severe_active"] for v in VIOLATIONS)
assert (ACTIVE_CASES,STATUS_EXCLUDED,WINDOW_EXCLUDED,ACTIVE_POINTS,SEVERE_ACTIVE) == (25,2,2,119,4)
assert ACTIVE_CASES + STATUS_EXCLUDED + WINDOW_EXCLUDED == len(VIOLATIONS)
DORMANCY_VALUES = [m["dormancy_days"] for m in MVALUES]
DORMANCY_HIT = sum(1 for x in DORMANCY_VALUES if x >= DORMANCY_MIN)
assert (min(DORMANCY_VALUES),max(DORMANCY_VALUES),sum(DORMANCY_VALUES),DORMANCY_HIT) == (88,390,4787,16)

TRANS = dict(
    open=sum(m["open_orders"] for m in MVALUES), transit=sum(m["transit_orders"] for m in MVALUES),
    aftersales=sum(m["aftersales_cases"] for m in MVALUES), disputes=sum(m["dispute_cases"] for m in MVALUES))
TRANS_TOTAL = sum(TRANS.values())
FIN = dict(
    settlement=sum((m["settlement"] for m in MVALUES), Decimal("0.00")),
    penalty=sum((m["unpaid_penalty"] for m in MVALUES), Decimal("0.00")),
    reserve=sum((m["reserve_gap"] for m in MVALUES), Decimal("0.00")))
FIN_TOTAL = money(FIN["settlement"] + FIN["penalty"] + FIN["reserve"])
DEP = dict(
    required=sum((m["deposit_required"] for m in MVALUES), Decimal("0.00")),
    balance=sum((m["deposit_balance"] for m in MVALUES), Decimal("0.00")),
    gap=sum((m["deposit_gap"] for m in MVALUES), Decimal("0.00")))
COMP_TOTAL = sum(m["compensation_cases"] for m in MVALUES)
VETO_HIT_TOTAL = sum(m["veto_hits"] for m in MVALUES)
VETO_AFFECTED = sum(1 for m in MVALUES if m["veto_hits"] > 0)
assert (TRANS["open"],TRANS["transit"],TRANS["aftersales"],TRANS["disputes"],TRANS_TOTAL) == (2,1,1,0,4)
assert (FIN["settlement"],FIN["penalty"],FIN["reserve"],FIN_TOTAL) == (Decimal("3200.00"),Decimal("1800.00"),Decimal("500.00"),Decimal("5500.00"))
assert (DEP["required"],DEP["balance"],DEP["gap"],COMP_TOTAL) == (Decimal("900000.00"),Decimal("892000.00"),Decimal("8000.00"),2)
assert DEP["required"] - DEP["balance"] == DEP["gap"]
assert (VETO_HIT_TOTAL,VETO_AFFECTED) == (4,3)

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
sheet_table(wb,"清退任务书",f"{ENTITY} · 年度集中清退批次核验任务书",["项目","内容"],[
 ["核验主体",f"{COMPANY}（平台品牌：{ENTITY}）"],["批次","2026年度集中清退批次；长期休眠与违规累积商家"],["冻结时点","2026-11-30 18:00"],["批次关闭目标","2026-12-31"],
 ["对象","20家商家；每家执行6要件核验"],["输出","年度集中清退条件核验报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112])
sheet_table(wb,"六要件规则",f"{ENTITY} · 清退条件六要件",["要件","名称","执行口径"],[list(x) for x in CRITERIA],[12,24,100])
sheet_table(wb,"否决与通道",f"{ENTITY} · 否决项与通道适用规则",["规则","口径","优先级"],[
 ["否决优先","司法冻结/平台调查/重大投诉/证据缺失任一命中即否决暂缓，不进入任何清退通道","1"],
 ["条件完整","6要件全部通过后才判断通道；任一未通过为条件未满足","2"],
 ["强制通道","滚动365天有效违规积分≥12分或存在有效严重违规","3"],
 ["主动通道","商家提交主动申请且未触发强制条件","4"],
 ["协商通道","未触发强制条件，也无主动申请；平台发起或协商意向可进入协商","5"],
 ["SLA","否决5天/强制7天/补正10天/协商15天/主动20天","执行"],
],[18,96,12])
wb.save(os.path.join(ATT,"附件01_清退任务书与核验规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"商家核验清单",f"{ENTITY} · 20家商家清退核验清单",["商家ID","店铺名称","申请/发起类型","最近经营日","休眠天数","证照剩余天数","实名状态","账户状态"],
 [[m["id"],m["shop"],m["request_type"],m["last_active"],m["dormancy_days"],m["license_days"],m["realname"],m["account"]] for m in MVALUES],
 [12,22,16,14,12,14,12,12],{4:"yyyy-mm-dd",5:INT,6:INT})
sheet_table(wb,"字段口径",f"{ENTITY} · 核验清单字段口径",["字段","说明"],[
 ["最近经营日","最后一次商品上架、订单发货或店铺经营动作的日期，按平台经营日志取最大值"],["休眠天数","冻结日-最近经营日；阈值180天"],["申请/发起类型","主动申请/协商意向/平台发起；类型本身不替代六要件核验"],["主体状态","证照剩余天数、实名状态和账户状态共同构成C2"]],[22,104])
wb.save(os.path.join(ATT,"附件02_商家清退核验清单.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"违规台账",f"{ENTITY} · 滚动365天违规台账",["案例ID","商家ID","违规日期","分值","等级","状态","违规类型","结案状态","窗口内","有效计入"],
 [[v["case"],v["merchant"],v["date"],v["points"],v["level"],v["status"],v["category"],v["closure"],"是" if v["in_window"] else "否","是" if v["active"] else "否"] for v in VIOLATIONS],
 [12,12,14,10,10,12,20,12,10,10],{3:"yyyy-mm-dd",4:INT},
 [f"滚动窗口：{ROLLING_START.isoformat()}至{FREEZE.isoformat()}；状态已撤销或窗口外案例不计入有效积分。"])
sheet_table(wb,"休眠台账",f"{ENTITY} · 休眠天数复算台账",["商家ID","店铺名称","最近经营日","冻结日","休眠天数","休眠门槛命中"],
 [[m["id"],m["shop"],m["last_active"],FREEZE,m["dormancy_days"],"是" if m["dormancy_days"]>=DORMANCY_MIN else "否"] for m in MVALUES],
 [12,22,14,14,12,14],{3:"yyyy-mm-dd",4:"yyyy-mm-dd",5:INT},
 ["休眠天数按日期差逐日计算，不以月份折算；2025-12-01为滚动窗口边界判例。"])
wb.save(os.path.join(ATT,"附件03_休眠违规与处罚台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"交易资金台账",f"{ENTITY} · 交易、资金与保证金台账",["商家ID","未结订单","在途订单","售后中","纠纷中","待结算金额","未缴罚款","退款准备金缺口","未完结赔付","应缴保证金","保证金余额","保证金处置状态"],
 [[m["id"],m["open_orders"],m["transit_orders"],m["aftersales_cases"],m["dispute_cases"],float(m["settlement"]),float(m["unpaid_penalty"]),float(m["reserve_gap"]),m["compensation_cases"],float(m["deposit_required"]),float(m["deposit_balance"]),m["deposit_status"]] for m in MVALUES],
 [12,12,12,12,12,16,16,18,14,16,16,16],{2:INT,3:INT,4:INT,5:INT,6:NUM2,7:NUM2,8:NUM2,9:INT,10:NUM2,11:NUM2},
 ["金额单位均为人民币元；C4要求待结算金额、未缴罚款、退款准备金缺口三项合计为0.00。"])
sheet_table(wb,"清零口径",f"{ENTITY} · 清零与勾稽口径",["项目","口径","闭合要求"],[
 ["交易义务","未结+在途+售后中+纠纷中","分项合计=交易义务合计"],["财务义务","待结算+未缴罚款+准备金缺口","分项合计=财务义务合计"],["保证金","缺口=max(应缴-余额,0)","应缴合计-余额合计=缺口合计"],["消费保障","未完结赔付必须为0且处置已确认","否则C5未通过"]],[20,66,56])
wb.save(os.path.join(ATT,"附件04_订单资金与保证金台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"否决事件台账",f"{ENTITY} · 否决项事件台账",["事件ID","商家ID","否决类型","状态","开始日期","证据摘要"],
 [list(v) for v in VETO_ROWS],[12,12,16,12,14,72],{5:"yyyy-mm-dd"},
 ["四类否决项均一票否决；解除前不得进入强制、主动或协商通道。"])
sheet_table(wb,"通道判定矩阵",f"{ENTITY} · 通道适用判定矩阵",["通道","适用前提","排除条件","SLA天数","主责岗位"],[
 ["强制通道适用","六要件通过且有效违规积分≥12或存在有效严重违规","无否决项",7,"风控运营专员"],
 ["主动通道适用","六要件通过、商家主动申请且未触发强制","无否决项",20,"平台清退专员"],
 ["协商通道适用","六要件通过、未触发强制且无主动申请","无否决项",15,"商家运营经理"],
 ["条件未满足","任一要件未通过且未命中否决","否决项优先",10,"商家结算专员"],
 ["否决暂缓","任一否决项命中","解除前不得清退",5,"合规专员"]],[18,66,28,12,20])
sheet_table(wb,"统计口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["结论分布","强制/主动/协商/条件未满足/否决暂缓互斥","五类合计20"],["要件判定","20家×6要件=120项","通过111+未通过9=120"],["违规台账","有效计入+状态排除+窗口外排除","25+2+2=29"],["交易资金","分项汇总=合计","所有勾稽差=0"],["百分比","数量/20或要件通过数/20","0.000000%"]],[22,62,58])
wb.save(os.path.join(ATT,"附件05_否决项与通道判定矩阵.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="核验结论总览"
ws.cell(1,1,f"{ENTITY} · 年度集中清退批次清退条件核验报告").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [
 (3,"冻结日",FREEZE,"yyyy-mm-dd"),(4,"滚动窗口起点",ROLLING_START,"yyyy-mm-dd"),(5,"批次关闭目标",BATCH_CLOSE,"yyyy-mm-dd"),
 (6,"休眠阈值天数",DORMANCY_MIN,INT),(7,"强制积分阈值",FORCE_POINTS,INT),(8,"证照最少剩余天数",LICENSE_MIN_DAYS,INT)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,11,j,h,bold=True,fill=HDR)
overview=[
 ["核验商家数",("=COUNTA('商家逐项核验'!A4:A23)",20),"年度集中清退批次"],
 ["要件判定项",("=B12*6",120),"20家×6要件"],
 ["要件通过数",("=SUM('商家逐项核验'!AJ4:AJ23)",111),"逐项判定合计"],
 ["强制通道适用",('=COUNTIF(\'商家逐项核验\'!AK4:AK23,"强制通道适用")',4),"三分支之一"],
 ["主动通道适用",('=COUNTIF(\'商家逐项核验\'!AK4:AK23,"主动通道适用")',4),"三分支之一"],
 ["协商通道适用",('=COUNTIF(\'商家逐项核验\'!AK4:AK23,"协商通道适用")',4),"三分支之一"],
 ["条件未满足",('=COUNTIF(\'商家逐项核验\'!AK4:AK23,"条件未满足")',5),"补正后复审"],
 ["否决暂缓",('=COUNTIF(\'商家逐项核验\'!AK4:AK23,"否决暂缓")',3),"一票否决优先"],
 ["通道适用合计",("=SUM(B15:B17)",12),"强制+主动+协商"],
 ["否决项命中",("=SUM('商家逐项核验'!AC4:AC23)",4),"4次命中、3家受影响"],
 ["有效违规积分",("=SUM('商家逐项核验'!F4:F23)",119),"滚动365天、剔除撤销与窗口外"],
 ["交易义务未清",("='交易资金勾稽'!F24",4),"未结/在途/售后/纠纷"],
 ["财务义务未清",("='交易资金勾稽'!J24",5500.0),"待结算+罚款+准备金缺口"],
 ["保证金缺口",("='交易资金勾稽'!N24",8000.0),"应缴-余额"],
]
for i,row in enumerate(overview,12):
    for j,v in enumerate(row,1): put(ws,i,j,v,fmt=NUM2 if i in (24,25) and j==2 else INT if j==2 else None)
autowidth(ws,[26,32,58]); wrap_all(ws,1)

# Violation recalculation sheet
ws=wb.create_sheet("违规休眠复算")
vh=["案例ID","商家ID","违规日期","分值","等级","状态","违规类型","结案状态","窗口内","有效计入","有效积分","严重违规标记","排除原因"]
ws.cell(1,1,f"{ENTITY} · 滚动365天违规与休眠复算").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(vh))
for j,h in enumerate(vh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,v in enumerate(VIOLATIONS,4):
    vals=[v["case"],v["merchant"],v["date"],v["points"],v["level"],v["status"],v["category"],v["closure"],
          (f'=IF(AND(C{row}>=\'核验结论总览\'!$B$4,C{row}<=\'核验结论总览\'!$B$3),1,0)',1 if v["in_window"] else 0),
          (f'=IF(AND(F{row}="有效",I{row}=1),1,0)',1 if v["active"] else 0),
          (f'=IF(J{row}=1,D{row},0)',v["active_points"]),
          (f'=IF(AND(J{row}=1,E{row}="严重"),1,0)',v["severe_active"]),
          (f'=IF(J{row}=1,"计入",IF(F{row}<>"有效","状态排除","窗口外排除"))',v["exclude_reason"])]
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt="yyyy-mm-dd" if j==3 else INT if j in (4,9,10,11,12) else None)
put(ws,35,1,"按商家汇总",bold=True); ws.merge_cells("A35:J35")
sh=["商家ID","滚动有效积分","严重违规数","有效计入案例数","休眠天数","最近经营日","休眠门槛命中","积分门槛命中","申请/发起类型","触发事实命中"]
for j,h in enumerate(sh,1): put(ws,36,j,h,bold=True,fill=HDR)
SNAP="'核验说明'!$A$17:$V$36"
for row,m in enumerate(MVALUES,37):
    vals=[m["id"],
          (f'=SUMIF($B$4:$B$32,A{row},$K$4:$K$32)',m["violation_points"]),
          (f'=SUMIF($B$4:$B$32,A{row},$L$4:$L$32)',m["severe_count"]),
          (f'=SUMIF($B$4:$B$32,A{row},$J$4:$J$32)',m["active_case_count"]),
          (f'=\'核验结论总览\'!$B$3-F{row}',m["dormancy_days"]),
          (f'=IFERROR(VLOOKUP(A{row},{SNAP},4,FALSE),"")',to_excel(m["last_active"])),
          (f'=IF(E{row}>=\'核验结论总览\'!$B$6,1,0)',1 if m["dormancy_days"]>=DORMANCY_MIN else 0),
          (f'=IF(B{row}>=\'核验结论总览\'!$B$7,1,0)',1 if m["violation_points"]>=FORCE_POINTS else 0),
          (f'=IFERROR(VLOOKUP(A{row},{SNAP},3,FALSE),"")',m["request_type"]),
          (f'=IF(OR(G{row}=1,H{row}=1,I{row}="主动申请",I{row}="协商意向"),1,0)',1 if m["criteria"]["C1"] else 0)]
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt="yyyy-mm-dd" if j==6 else INT if j in (2,3,4,5,7,8,10) else None)
put(ws,59,1,"台账闭合校验",bold=True); ws.merge_cells("A59:F59")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,60,j,h,bold=True,fill=HDR)
vchecks=[
 ("案例总数","=COUNTA(A4:A32)",29,"=SUM(J4:J32)+COUNTIF(M4:M32,\"状态排除\")+COUNTIF(M4:M32,\"窗口外排除\")",29,"有效计入+状态排除+窗口外排除"),
 ("有效计入案例","=SUM(J4:J32)",25,"=25",25,"滚动窗口内且状态有效"),
 ("有效违规积分","=SUM(K4:K32)",119,"=SUM('商家逐项核验'!F4:F23)",119,"台账=商家明细"),
 ("严重违规数","=SUM(L4:L32)",4,"=SUM('商家逐项核验'!G4:G23)",4,"仅有效计入案例"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(vchecks,61):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,12,14,10,10,12,20,12,10,10,12,14,18]); wrap_all(ws,1); ws.freeze_panes="A4"

# Merchant criterion detail sheet
ws=wb.create_sheet("商家逐项核验")
headers=["商家ID","店铺名称","申请/发起类型","最近经营日","休眠天数","滚动违规积分","严重违规数","证照剩余天数","实名状态","账户状态","未结订单","在途订单","售后中","纠纷中","交易义务合计","待结算金额","未缴罚款","准备金缺口","财务义务合计","未完结赔付","应缴保证金","保证金余额","保证金缺口","处置状态","司法冻结","平台调查","重大投诉","证据缺失","否决项合计","C1触发事实","C2主体资料","C3交易清零","C4财务清零","C5保障保证金","C6无否决项","通过要件数","最终结论","执行动作","店名长度","扣除否决候选通道","否决覆盖"]
ws.cell(1,1,f"{ENTITY} · 20家商家六要件逐项核验").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
VSUM="'违规休眠复算'!$A$37:$J$56"
for row,m in enumerate(MVALUES,4):
    vals=[m["id"],
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},2,FALSE),"")',m["shop"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},3,FALSE),"")',m["request_type"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},4,FALSE),"")',to_excel(m["last_active"])),
      (f'=IFERROR(VLOOKUP(A{row},{VSUM},5,FALSE),0)',m["dormancy_days"]),
      (f'=IFERROR(VLOOKUP(A{row},{VSUM},2,FALSE),0)',m["violation_points"]),
      (f'=IFERROR(VLOOKUP(A{row},{VSUM},3,FALSE),0)',m["severe_count"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},5,FALSE),0)',m["license_days"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},6,FALSE),"")',m["realname"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},7,FALSE),"")',m["account"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},8,FALSE),0)',m["open_orders"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},9,FALSE),0)',m["transit_orders"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},10,FALSE),0)',m["aftersales_cases"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},11,FALSE),0)',m["dispute_cases"]),
      (f'=SUM(K{row}:N{row})',m["transaction_total"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},12,FALSE),0)',float(m["settlement"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},13,FALSE),0)',float(m["unpaid_penalty"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},14,FALSE),0)',float(m["reserve_gap"])),
      (f'=ROUND(P{row}+Q{row}+R{row},2)',float(m["financial_total"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},15,FALSE),0)',m["compensation_cases"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},16,FALSE),0)',float(m["deposit_required"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},17,FALSE),0)',float(m["deposit_balance"])),
      (f'=MAX(U{row}-V{row},0)',float(m["deposit_gap"])),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},18,FALSE),"")',m["deposit_status"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},19,FALSE),0)',m["judicial_count"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},20,FALSE),0)',m["investigation_count"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},21,FALSE),0)',m["major_complaint_count"]),
      (f'=IFERROR(VLOOKUP(A{row},{SNAP},22,FALSE),0)',m["evidence_missing_count"]),
      (f'=SUM(Y{row}:AB{row})',m["veto_hits"]),
      (f'=IF(OR(E{row}>=\'核验结论总览\'!$B$6,F{row}>=\'核验结论总览\'!$B$7,C{row}="主动申请",C{row}="协商意向"),"通过","未通过")',"通过" if m["criteria"]["C1"] else "未通过"),
      (f'=IF(AND(H{row}>=\'核验结论总览\'!$B$8,I{row}="正常",J{row}="正常"),"通过","未通过")',"通过" if m["criteria"]["C2"] else "未通过"),
      (f'=IF(O{row}=0,"通过","未通过")',"通过" if m["criteria"]["C3"] else "未通过"),
      (f'=IF(S{row}=0,"通过","未通过")',"通过" if m["criteria"]["C4"] else "未通过"),
      (f'=IF(AND(T{row}=0,W{row}=0,X{row}="已确认"),"通过","未通过")',"通过" if m["criteria"]["C5"] else "未通过"),
      (f'=IF(AC{row}=0,"通过","未通过")',"通过" if m["criteria"]["C6"] else "未通过"),
      (f'=COUNTIF(AD{row}:AI{row},"通过")',m["criteria_pass_count"]),
      (f'=IF(AC{row}>0,"否决暂缓",IF(AJ{row}<6,"条件未满足",IF(OR(F{row}>=\'核验结论总览\'!$B$7,G{row}>0),"强制通道适用",IF(C{row}="主动申请","主动通道适用","协商通道适用"))))',m["result"]),
      (f'=IF(AK{row}="强制通道适用","{ACTION["强制通道适用"]}",IF(AK{row}="主动通道适用","{ACTION["主动通道适用"]}",IF(AK{row}="协商通道适用","{ACTION["协商通道适用"]}",IF(AK{row}="条件未满足","{ACTION["条件未满足"]}","{ACTION["否决暂缓"]}"))))',m["action"]),
      (f'=LEN(B{row})',len(m["shop"])),
      (f'=IF(COUNTIF(AD{row}:AH{row},"通过")<5,"要件未齐",IF(OR(F{row}>=\'核验结论总览\'!$B$7,G{row}>0),"强制通道适用",IF(C{row}="主动申请","主动通道适用","协商通道适用")))',m["candidate_channel"]),
      (f'=IF(AC{row}=0,"无否决",IF(AN{row}<>"要件未齐","覆盖","未覆盖"))',m["veto_override"])]
    fmts={4:"yyyy-mm-dd",5:INT,6:INT,7:INT,8:INT,11:INT,12:INT,13:INT,14:INT,15:INT,16:NUM2,17:NUM2,18:NUM2,19:NUM2,20:INT,21:NUM2,22:NUM2,23:NUM2,25:INT,26:INT,27:INT,28:INT,29:INT,36:INT,39:INT}
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=fmts.get(j))
autowidth(ws,[12,22,16,14,12,14,12,14,12,12,10,10,10,10,14,14,14,14,14,12,14,14,14,12,10,10,10,10,12,14,14,14,14,14,14,12,16,56,10,18,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# Criteria and channel statistics
ws=wb.create_sheet("要件统计与通道")
ch=["要件","名称","通过数","未通过数","通过率","未通过商家","证据来源","补正要求"]
ws.cell(1,1,f"{ENTITY} · 六要件统计与通道分布").font=TF; ws.merge_cells("A1:H1")
for j,h in enumerate(ch,1): put(ws,3,j,h,bold=True,fill=HDR)
crit_col={"C1":"AD","C2":"AE","C3":"AF","C4":"AG","C5":"AH","C6":"AI"}
crit_fail_ids={k:"、".join(m["id"] for m in MVALUES if not m["criteria"][k]) or "无" for k,_n,_d in CRITERIA}
crit_source={"C1":"附件02/03；违规休眠复算","C2":"附件02；主体资料字段","C3":"附件04；交易清零台账","C4":"附件04；资金清零台账","C5":"附件04；保证金台账","C6":"附件05；否决事件台账"}
crit_fix={"C1":"补充有效申请/协商证据或等待触发事实成立","C2":"续证并恢复实名/账户正常","C3":"清零未结、在途、售后和纠纷","C4":"完成结算、缴纳罚款并补足准备金","C5":"完结赔付、补足保证金并确认处置","C6":"解除司法/调查/投诉/证据缺口"}
for row,(cid,name,desc) in enumerate(CRITERIA,4):
    vals=[cid,name,(f'=COUNTIF(\'商家逐项核验\'!${crit_col[cid]}$4:${crit_col[cid]}$23,"通过")',CRIT_PASS[cid]),(f'=20-C{row}',CRIT_FAIL[cid]),(f'=C{row}/20',CRIT_PASS[cid]/20),crit_fail_ids[cid],crit_source[cid],crit_fix[cid]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==5 else INT if j in (3,4) else None)
put(ws,11,1,"合计",bold=True); put(ws,11,2,"六要件判定项",bold=True)
put(ws,11,3,("=SUM(C4:C9)",TOTAL_PASS),fmt=INT,bold=True); put(ws,11,4,("=SUM(D4:D9)",TOTAL_FAIL),fmt=INT,bold=True)
put(ws,11,5,("=C11/120",TOTAL_PASS/TOTAL_CRIT),fmt=PCT6,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,13,j,h,bold=True,fill=HDR)
closure_rows=[
 ("要件通过总数","=C11",TOTAL_PASS,"=SUM('商家逐项核验'!AJ4:AJ23)",TOTAL_PASS,"六要件分布=商家逐项合计"),
 ("要件判定项","=20*6",TOTAL_CRIT,"=C11+D11",TOTAL_CRIT,"通过+未通过=120"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(closure_rows,14):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
put(ws,17,1,"最终结论分布",bold=True); ws.merge_cells("A17:H17")
for j,h in enumerate(["最终结论","数量","占比","通道属性","商家ID","主责岗位","SLA天数","说明"],1): put(ws,18,j,h,bold=True,fill=HDR)
ids_by_result={s:"、".join(m["id"] for m in MVALUES if m["result"]==s) for s in RESULT_ORDER}
result_kind={"强制通道适用":"清退通道","主动通道适用":"清退通道","协商通道适用":"清退通道","条件未满足":"补正","否决暂缓":"否决"}
for row,s in enumerate(RESULT_ORDER,19):
    vals=[s,(f'=COUNTIF(\'商家逐项核验\'!$AK$4:$AK$23,A{row})',CNT[s]),(f'=B{row}/20',CNT[s]/20),result_kind[s],ids_by_result[s],OWNER[s],SLA[s],"互斥分类；否决优先"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j in (2,7) else None)
put(ws,24,1,"合计",bold=True); put(ws,24,2,("=SUM(B19:B23)",20),fmt=INT,bold=True); put(ws,24,3,("=SUM(C19:C23)",1.0),fmt=PCT6,bold=True)
put(ws,27,1,"通过要件数分布",bold=True); ws.merge_cells("A27:D27")
for row,(pc,label) in enumerate([(6,"6项通过"),(5,"5项通过"),(4,"4项通过")],28):
    put(ws,row,1,label); put(ws,row,2,(f'=COUNTIF(\'商家逐项核验\'!$AJ$4:$AJ$23,{pc})',PASS_COUNT_DIST[pc]),fmt=INT); put(ws,row,3,(f'=B{row}/20',PASS_COUNT_DIST[pc]/20),fmt=PCT6)
put(ws,31,1,"合计",bold=True); put(ws,31,2,("=SUM(B28:B30)",20),fmt=INT,bold=True)
ratio_values=[CRIT_PASS[k]/20 for k,_n,_d in CRITERIA]
ratio_mean=sum(ratio_values)/len(ratio_values)
ratio_stdev=(sum((x-ratio_mean)**2 for x in ratio_values)/(len(ratio_values)-1))**0.5
put(ws,33,1,"要件通过率样本标准差",bold=True); put(ws,33,2,("=_xlfn.STDEV.S(E4:E9)",ratio_stdev),fmt=PCT6)
autowidth(ws,[18,24,12,12,14,46,34,64]); wrap_all(ws,1)

# Transaction and finance reconciliation
ws=wb.create_sheet("交易资金勾稽")
fh=["商家ID","未结订单","在途订单","售后中","纠纷中","交易义务合计","待结算金额","未缴罚款","准备金缺口","财务义务合计","未完结赔付","应缴保证金","保证金余额","保证金缺口","处置状态","C3交易清零","C4财务清零","C5保障保证金"]
ws.cell(1,1,f"{ENTITY} · 交易、财务与保证金勾稽").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(fh))
for j,h in enumerate(fh,1): put(ws,3,j,h,bold=True,fill=HDR)
source_cols=["A","K","L","M","N","O","P","Q","R","S","T","U","V","W","X","AF","AG","AH"]
for idx,m in enumerate(MVALUES):
    row=idx+4; src=idx+4
    vals=[(f"='商家逐项核验'!{col}{src}", val) for col,val in zip(source_cols,[
        m["id"],m["open_orders"],m["transit_orders"],m["aftersales_cases"],m["dispute_cases"],m["transaction_total"],float(m["settlement"]),float(m["unpaid_penalty"]),float(m["reserve_gap"]),float(m["financial_total"]),m["compensation_cases"],float(m["deposit_required"]),float(m["deposit_balance"]),float(m["deposit_gap"]),m["deposit_status"],"通过" if m["criteria"]["C3"] else "未通过","通过" if m["criteria"]["C4"] else "未通过","通过" if m["criteria"]["C5"] else "未通过"])]
    fmts={2:INT,3:INT,4:INT,5:INT,6:INT,7:NUM2,8:NUM2,9:NUM2,10:NUM2,11:INT,12:NUM2,13:NUM2,14:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,24,1,"合计",bold=True)
for col,val in [(2,TRANS["open"]),(3,TRANS["transit"]),(4,TRANS["aftersales"]),(5,TRANS["disputes"]),(6,TRANS_TOTAL),(7,float(FIN["settlement"])),(8,float(FIN["penalty"])),(9,float(FIN["reserve"])),(10,float(FIN_TOTAL)),(11,COMP_TOTAL),(12,float(DEP["required"])),(13,float(DEP["balance"])),(14,float(DEP["gap"]))]:
    L=get_column_letter(col); put(ws,24,col,(f"=SUM({L}4:{L}23)",val),fmt=NUM2 if col in (7,8,9,10,12,13,14) else INT,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,27,j,h,bold=True,fill=HDR)
fchecks=[
 ("交易分项闭合","=B24+C24+D24+E24",TRANS_TOTAL,"=F24",TRANS_TOTAL,"未结+在途+售后+纠纷=交易合计"),
 ("财务分项闭合","=G24+H24+I24",float(FIN_TOTAL),"=J24",float(FIN_TOTAL),"待结算+罚款+准备金=财务合计"),
 ("保证金闭合","=L24-M24",float(DEP["gap"]),"=N24",float(DEP["gap"]),"应缴-余额=缺口；本批无超额缴纳"),
 ("覆盖商家数","=COUNTA(A4:A23)",20,"=20",20,"20家全覆盖"),
 ("C3通过数",'=COUNTIF(P4:P23,"通过")',19,"=19",19,"仅M-14交易未清零"),
 ("C4通过数",'=COUNTIF(Q4:Q23,"通过")',18,"=18",18,"M-13/M-17财务未清零"),
 ("C5通过数",'=COUNTIF(R4:R23,"通过")',19,"=19",19,"仅M-16保障与保证金未通过"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(fchecks,28):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,12,12,12,12,14,16,16,16,16,14,16,16,16,14,16,16,18]); wrap_all(ws,1)

# Veto verification sheet
ws=wb.create_sheet("否决项核验")
eh=["事件ID","商家ID","否决类型","状态","开始日期","证据摘要","活跃标记"]
ws.cell(1,1,f"{ENTITY} · 否决项事件与商家影响核验").font=TF; ws.merge_cells("A1:M1")
for j,h in enumerate(eh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,v in enumerate(VETO_ROWS,4):
    active=1
    vals=[v[0],v[1],v[2],v[3],dt(v[4]),v[5],(f'=IF(OR(D{row}="进行中",D{row}="处理中",D{row}="未补齐"),1,0)',active)]
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt="yyyy-mm-dd" if j==5 else INT if j==7 else None)
put(ws,10,1,"按商家汇总",bold=True); ws.merge_cells("A10:M10")
mh=["商家ID","司法冻结","平台调查","重大投诉","证据缺失","否决项合计","最终结论","处置","司法商家标记","调查商家标记","投诉商家标记","证据商家标记","任一票决商家"]
for j,h in enumerate(mh,1): put(ws,11,j,h,bold=True,fill=HDR)
for idx,m in enumerate(MVALUES):
    row=idx+12; src=idx+4
    vals=[m["id"]]
    for col,typ,key in [(2,"司法冻结","judicial_count"),(3,"平台调查","investigation_count"),(4,"重大投诉","major_complaint_count"),(5,"证据缺失","evidence_missing_count")]:
        vals.append((f'=COUNTIFS($B$4:$B$7,A{row},$C$4:$C$7,"{typ}",$G$4:$G$7,1)',m[key]))
    vals += [
      (f'=SUM(B{row}:E{row})',m["veto_hits"]),
      (f"='商家逐项核验'!AK{src}",m["result"]),
      (f'=IF(F{row}>0,"否决优先，暂停通道适用","无否决项")',"否决优先，暂停通道适用" if m["veto_hits"]>0 else "无否决项"),
      (f'=IF(B{row}>0,1,0)',1 if m["judicial_count"]>0 else 0),
      (f'=IF(C{row}>0,1,0)',1 if m["investigation_count"]>0 else 0),
      (f'=IF(D{row}>0,1,0)',1 if m["major_complaint_count"]>0 else 0),
      (f'=IF(E{row}>0,1,0)',1 if m["evidence_missing_count"]>0 else 0),
      (f'=IF(F{row}>0,1,0)',1 if m["veto_hits"]>0 else 0)]
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=INT if j in (2,3,4,5,6,9,10,11,12,13) else None)
put(ws,34,1,"否决类型汇总",bold=True); ws.merge_cells("A34:D34")
for j,h in enumerate(["否决类型","命中次数","受影响商家数","受影响占比"],1): put(ws,35,j,h,bold=True,fill=HDR)
vtype_cols={"司法冻结":("B","I"),"平台调查":("C","J"),"重大投诉":("D","K"),"证据缺失":("E","L")}
for row,typ in enumerate(VETO_TYPES,36):
    count_col,flag_col=vtype_cols[typ]
    hit=sum(m[{"司法冻结":"judicial_count","平台调查":"investigation_count","重大投诉":"major_complaint_count","证据缺失":"evidence_missing_count"}[typ]] for m in MVALUES)
    affected=sum(1 for m in MVALUES if m[{"司法冻结":"judicial_count","平台调查":"investigation_count","重大投诉":"major_complaint_count","证据缺失":"evidence_missing_count"}[typ]]>0)
    vals=[typ,(f'=SUM({count_col}12:{count_col}31)',hit),(f'=SUM({flag_col}12:{flag_col}31)',affected),(f'=C{row}/20',affected/20)]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==4 else INT if j in (2,3) else None)
put(ws,40,1,"合计",bold=True); put(ws,40,2,("=SUM(B36:B39)",4),fmt=INT,bold=True); put(ws,40,3,("=SUM(M12:M31)",3),fmt=INT,bold=True); put(ws,40,4,("=C40/20",3/20),fmt=PCT6,bold=True)
put(ws,42,1,"事件闭合",bold=True); put(ws,42,2,("=SUM(F12:F31)",4),fmt=INT); put(ws,42,3,("=SUM(G4:G7)",4),fmt=INT); put(ws,42,4,("=ROUND(B42-C42,2)",0),fmt=INT); put(ws,42,5,(f'=IF(ABS(D42)<0.005,"通过","失败")',"通过"))
autowidth(ws,[12,12,14,12,14,64,12,12,12,12,12,12,14]); wrap_all(ws,1)

# Execution queue
ws=wb.create_sheet("执行队列")
qh=["商家ID","店铺名称","最终结论","通过要件数","否决项","违规积分","休眠天数","SLA天数","处理截止日","主责岗位","执行动作","优先级","候选通道","否决覆盖"]
ws.cell(1,1,f"{ENTITY} · 清退核验执行队列").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(qh))
for j,h in enumerate(qh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,m in enumerate(MVALUES):
    row=idx+4; src=idx+4
    vals=[
      (f"='商家逐项核验'!A{src}",m["id"]),(f"='商家逐项核验'!B{src}",m["shop"]),(f"='商家逐项核验'!AK{src}",m["result"]),(f"='商家逐项核验'!AJ{src}",m["criteria_pass_count"]),
      (f"='商家逐项核验'!AC{src}",m["veto_hits"]),(f"='商家逐项核验'!F{src}",m["violation_points"]),(f"='商家逐项核验'!E{src}",m["dormancy_days"]),
      (f'=IF(C{row}="否决暂缓",5,IF(C{row}="强制通道适用",7,IF(C{row}="条件未满足",10,IF(C{row}="协商通道适用",15,20))))',m["sla_days"]),
      (f"='核验结论总览'!$B$3+H{row}",to_excel(m["due_date"])),
      (f'=IF(C{row}="强制通道适用","风控运营专员",IF(C{row}="主动通道适用","平台清退专员",IF(C{row}="协商通道适用","商家运营经理",IF(C{row}="条件未满足","商家结算专员","合规专员"))))',m["owner"]),
      (f"='商家逐项核验'!AL{src}",m["action"]),
      (f'=IF(C{row}="否决暂缓",1,IF(C{row}="强制通道适用",2,IF(C{row}="条件未满足",3,IF(C{row}="协商通道适用",4,5))))',m["priority"]),
      (f"='商家逐项核验'!AN{src}",m["candidate_channel"]),(f"='商家逐项核验'!AO{src}",m["veto_override"])]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt="yyyy-mm-dd" if j==9 else INT if j in (4,5,6,7,8,12) else None)
put(ws,27,1,"队列闭合",bold=True); ws.merge_cells("A27:D27")
for row,s in enumerate(RESULT_ORDER,28):
    put(ws,row,1,s); put(ws,row,2,(f'=COUNTIF($C$4:$C$23,A{row})',CNT[s]),fmt=INT); put(ws,row,3,(f'=B{row}/20',CNT[s]/20),fmt=PCT6)
put(ws,33,1,"合计",bold=True); put(ws,33,2,("=SUM(B28:B32)",20),fmt=INT,bold=True); put(ws,33,3,("=SUM(C28:C32)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[12,22,16,12,10,12,12,10,14,18,64,10,18,12]); wrap_all(ws,1)

# Audit notes and source snapshots. Positions are contractual for formulas above.
ws=wb.create_sheet("核验说明")
ws.cell(1,1,f"{ENTITY} · 核验说明与源数据快照").font=TF; ws.merge_cells("A1:V1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("优先级","否决项→要件完整性→强制→主动→协商"),
 ("滚动窗口",f"{ROLLING_START.isoformat()}至{FREEZE.isoformat()}，首尾日均计入；已撤销与窗口外案例不计有效积分"),
 ("触发事实",f"休眠≥{DORMANCY_MIN}天、有效违规积分≥{FORCE_POINTS}分、主动申请或协商意向任一成立"),
 ("主体资料",f"证照剩余≥{LICENSE_MIN_DAYS}天，实名与账户均正常"),
 ("清零口径","交易四项合计、财务三项合计均必须为0；金额用Decimal+ROUND_HALF_UP保留2位"),
 ("保证金","缺口=max(应缴-余额,0)，且未完结赔付为0、处置已确认"),
 ("否决项","司法冻结/平台调查/重大投诉/证据缺失任一命中即一票否决"),
 ("统计","百分比格式0.000000%；所有计数与金额勾稽差为0"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(15,1,"商家主数据快照（附件02/04合并只读镜像）").font=TF; ws.merge_cells("A15:V15")
snap_headers=["商家ID","店铺名称","申请/发起类型","最近经营日","证照剩余天数","实名状态","账户状态","未结订单","在途订单","售后中","纠纷中","待结算金额","未缴罚款","准备金缺口","未完结赔付","应缴保证金","保证金余额","处置状态","司法冻结","平台调查","重大投诉","证据缺失"]
for j,h in enumerate(snap_headers,1): put(ws,16,j,h,bold=True,fill=HDR)
for row,m in enumerate(MVALUES,17):
    vals=[m["id"],m["shop"],m["request_type"],m["last_active"],m["license_days"],m["realname"],m["account"],m["open_orders"],m["transit_orders"],m["aftersales_cases"],m["dispute_cases"],float(m["settlement"]),float(m["unpaid_penalty"]),float(m["reserve_gap"]),m["compensation_cases"],float(m["deposit_required"]),float(m["deposit_balance"]),m["deposit_status"],m["judicial_count"],m["investigation_count"],m["major_complaint_count"],m["evidence_missing_count"]]
    fmts={4:"yyyy-mm-dd",5:INT,8:INT,9:INT,10:INT,11:INT,12:NUM2,13:NUM2,14:NUM2,15:INT,16:NUM2,17:NUM2,19:INT,20:INT,21:INT,22:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(39,1,"违规台账快照（附件03只读镜像）").font=TF; ws.merge_cells("A39:H39")
for j,h in enumerate(["案例ID","商家ID","违规日期","分值","等级","状态","违规类型","结案状态"],1): put(ws,40,j,h,bold=True,fill=HDR)
for row,v in enumerate(VIOLATIONS,41):
    vals=[v["case"],v["merchant"],v["date"],v["points"],v["level"],v["status"],v["category"],v["closure"]]
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt="yyyy-mm-dd" if j==3 else INT if j==4 else None)
ws.cell(72,1,"否决事件快照（附件05只读镜像）").font=TF; ws.merge_cells("A72:F72")
for j,h in enumerate(["事件ID","商家ID","否决类型","状态","开始日期","证据摘要"],1): put(ws,73,j,h,bold=True,fill=HDR)
for row,v in enumerate(VETO_ROWS,74):
    vals=[v[0],v[1],v[2],v[3],dt(v[4]),v[5]]
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt="yyyy-mm-dd" if j==5 else None)
ws.cell(80,1,"通道规则快照").font=TF; ws.merge_cells("A80:E80")
for j,h in enumerate(["通道","适用前提","SLA天数","主责岗位","优先级"],1): put(ws,81,j,h,bold=True,fill=HDR)
for row,s in enumerate(RESULT_ORDER,82):
    vals=[s,ACTION[s],SLA[s],OWNER[s],{"否决暂缓":1,"强制通道适用":2,"条件未满足":3,"协商通道适用":4,"主动通道适用":5}[s]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j in (3,5) else None)
autowidth(ws,[22,28,18,16,16,14,14,14,14,14,14,16,16,16,16,16,16,16,14,14,14,14]); wrap_all(ws,1)

# Save and independent readback validation.
name="年度集中清退条件核验报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
detail=wv["商家逐项核验"]
for idx,m in enumerate(MVALUES,4):
    veto=detail.cell(idx,29).value
    pass_count=detail.cell(idx,36).value
    points=detail.cell(idx,6).value
    severe=detail.cell(idx,7).value
    req=detail.cell(idx,3).value
    expected="否决暂缓" if veto>0 else "条件未满足" if pass_count<6 else "强制通道适用" if (points>=FORCE_POINTS or severe>0) else "主动通道适用" if req=="主动申请" else "协商通道适用"
    assert expected == detail.cell(idx,37).value,(idx,expected,detail.cell(idx,37).value)
assert sum(wv["要件统计与通道"].cell(r,3).value for r in range(4,10)) == TOTAL_PASS
assert all(wv["交易资金勾稽"].cell(r,4).value == 0 for r in range(28,35))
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
ids_text={s:"、".join(m["id"] for m in MVALUES if m["result"]==s) for s in RESULT_ORDER}
crit_ids={k:"、".join(m["id"] for m in MVALUES if not m["criteria"][k]) or "无" for k,_n,_d in CRITERIA}
CHANNEL_TOTAL=sum(CNT[s] for s in CHANNEL_ORDER)
RESULT_PCT={s:pct6(D(CNT[s])/D(len(MVALUES))) for s in RESULT_ORDER}
CRIT_PCT={k:pct6(D(CRIT_PASS[k])/D(len(MVALUES))) for k,_n,_d in CRITERIA}
DORM_AVG=sum(DORMANCY_VALUES)/len(DORMANCY_VALUES)
TODAY=date.today().isoformat()

stats_core={
 "merchant_total":len(MVALUES),"criterion_count":len(CRITERIA),"criterion_evaluations":TOTAL_CRIT,
 "criterion_pass_total":TOTAL_PASS,"criterion_fail_total":TOTAL_FAIL,
 "result_counts":{s:CNT[s] for s in RESULT_ORDER},"result_ids":{s:ids_text[s].split("、") if ids_text[s] else [] for s in RESULT_ORDER},
 "result_pct6":RESULT_PCT,"channel_applicable_total":CHANNEL_TOTAL,
 "criteria_pass_counts":CRIT_PASS,"criteria_fail_counts":CRIT_FAIL,"criteria_pass_pct6":CRIT_PCT,"criteria_fail_ids":crit_ids,
 "pass_count_distribution":{str(k):PASS_COUNT_DIST[k] for k in sorted(PASS_COUNT_DIST,reverse=True)},
 "violation_case_total":len(VIOLATIONS),"violation_active_cases":ACTIVE_CASES,"violation_status_excluded":STATUS_EXCLUDED,
 "violation_window_excluded":WINDOW_EXCLUDED,"violation_active_points":ACTIVE_POINTS,"violation_severe_active":SEVERE_ACTIVE,
 "dormancy_min":min(DORMANCY_VALUES),"dormancy_max":max(DORMANCY_VALUES),"dormancy_avg":DORM_AVG,"dormancy_sum":sum(DORMANCY_VALUES),"dormancy_hit_count":DORMANCY_HIT,
 "transaction_open":TRANS["open"],"transaction_transit":TRANS["transit"],"transaction_aftersales":TRANS["aftersales"],"transaction_disputes":TRANS["disputes"],"transaction_total":TRANS_TOTAL,
 "settlement_total":float(FIN["settlement"]),"penalty_total":float(FIN["penalty"]),"reserve_gap_total":float(FIN["reserve"]),"financial_obligation_total":float(FIN_TOTAL),
 "deposit_required_total":float(DEP["required"]),"deposit_balance_total":float(DEP["balance"]),"deposit_gap_total":float(DEP["gap"]),"compensation_cases_total":COMP_TOTAL,
 "veto_hit_total":VETO_HIT_TOTAL,"veto_affected_merchants":VETO_AFFECTED,
 "veto_type_hits":{typ:sum(m[{"司法冻结":"judicial_count","平台调查":"investigation_count","重大投诉":"major_complaint_count","证据缺失":"evidence_missing_count"}[typ]] for m in MVALUES) for typ in VETO_TYPES},
}
CLOSURE_DIFFS={
 "result_count":sum(CNT.values())-len(MVALUES),
 "criterion_count":(TOTAL_PASS+TOTAL_FAIL)-TOTAL_CRIT,
 "criterion_pass_cross":sum(CRIT_PASS.values())-TOTAL_PASS,
 "violation_case_split":ACTIVE_CASES+STATUS_EXCLUDED+WINDOW_EXCLUDED-len(VIOLATIONS),
 "transaction_components":TRANS["open"]+TRANS["transit"]+TRANS["aftersales"]+TRANS["disputes"]-TRANS_TOTAL,
 "financial_components":float(FIN["settlement"]+FIN["penalty"]+FIN["reserve"]-FIN_TOTAL),
 "deposit_bridge":float(DEP["required"]-DEP["balance"]-DEP["gap"]),
 "pass_count_distribution":sum(PASS_COUNT_DIST.values())-len(MVALUES),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

skill_desc="商家清退工作流是「平台商家治理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家清退条件核验、未结订单识别、待结款项测算与清退执行的全链路质量门禁。"
roles="平台清退专员、商家结算专员、风控运营专员、合规专员、财务结算专员、商家运营经理"
ability_options="清退条件逐项核验 ||| 多源证据交叉判定 ||| 清零缺口识别 ||| 否决项判定 ||| 通道适用性判断 ||| 核验报告编制 [6/6]"

prompt=f"""你是{ENTITY}平台清退专员。2026-11-30 18:00为2026年度集中清退批次冻结时点，需对20家长期休眠或违规累积商家逐户核验清退条件，输出《年度集中清退条件核验报告.xlsx》，供强制清退审批、主动退出受理、协商清退排期和补正通知使用。

现提供：附件01清退任务书与核验规则；附件02商家清退核验清单（20家，含申请/发起类型、最近经营日、证照、实名与账户状态）；附件03休眠违规与处罚台账（29条违规案例、滚动365天窗口、撤销与窗口外排除）；附件04订单资金与保证金台账；附件05否决项与通道判定矩阵。

请完成：①按六要件逐户核验：C1触发事实（休眠≥180天、有效违规积分≥12分、主动申请或协商意向任一成立）、C2主体资料有效、C3交易义务清零、C4财务义务清零、C5保障与保证金处置、C6无否决项；②多源交叉复算休眠天数和滚动365天有效违规积分，剔除已撤销与窗口外案例，严重违规单独计数；③识别交易清零缺口（未结/在途/售后/纠纷）、财务清零缺口（待结算/罚款/准备金）与保证金缺口；④否决项一票否决，司法冻结、平台调查、重大投诉、证据缺失任一命中即否决暂缓；⑤在6要件全部通过且无否决后判定通道：违规积分≥12或存在有效严重违规为强制通道，主动申请且未触发强制为主动通道，其余为协商通道；⑥输出逐户结论、未通过要件、候选通道是否被否决覆盖、执行动作、主责岗位、SLA与截止日，并完成计数、交易、资金、保证金和通道分布勾稽。

注意：本题核验清退条件与通道适用，不计算清退后净待结款项，也不执行权限关闭。所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；20家×6要件=120项判定必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《年度集中清退条件核验报告》目标结论
（{ENTITY} · 年度集中清退批次 · 冻结时点2026-11-30 18:00）

一、总体结论
20家商家完成6要件共120项核验，通过111项、未通过9项。最终结论为强制通道适用4家、主动通道适用4家、协商通道适用4家、条件未满足5家、否决暂缓3家；三类可适用清退通道合计12家，五类合计20家，占比为20.000000%/20.000000%/20.000000%/25.000000%/15.000000%。

二、六要件核验
C1触发事实通过19家，仅M-17未通过；C2主体资料通过19家，仅M-15未通过；C3交易清零通过19家，仅M-14未通过；C4财务清零通过18家，M-13/M-17未通过；C5保障与保证金通过19家，仅M-16未通过；C6无否决项通过17家，M-18/M-19/M-20未通过。六要件通过率为95.000000%/95.000000%/95.000000%/90.000000%/95.000000%/85.000000%。

三、多源证据复算
滚动窗口为2025-12-01至2026-11-30。29条违规案例中25条有效计入、2条状态排除、2条窗口外排除；有效违规积分合计119分，有效严重违规4起。20家休眠天数最小88天、最大390天、均值239.35天，16家达到180天阈值。M-02的2025-11-05案例在窗口外，M-05的撤销案例不计入，M-08的2025-12-01边界案例计入。

四、清零缺口
交易义务合计4笔，其中未结2、在途1、售后中1、纠纷0，集中在M-14。财务义务缺口合计5500.00元，其中待结算3200.00元、未缴罚款1800.00元、退款准备金缺口500.00元；M-13有罚款和准备金缺口，M-17有待结算金额。保证金应缴900000.00元、余额892000.00元、缺口8000.00元；M-16另有2起未完结赔付且处置未确认。

五、否决与通道判例
否决项共命中4次、影响3家。M-18司法冻结覆盖其强制候选通道，M-19平台调查覆盖其主动候选通道，M-20重大投诉和证据缺失覆盖其协商候选通道；三户均先否决暂缓，解除后复核。M-01至M-04适用强制通道，M-05至M-08适用主动通道，M-09至M-12适用协商通道。M-13至M-17条件未满足，分别补正财务、交易、主体资料、保证金/赔付、触发事实与财务缺口。

六、交付要求
交付物须保留20家逐户六要件、违规积分、休眠天数、交易资金、保证金、否决事件、候选通道与最终结论；执行队列须给出主责岗位、SLA与截止日。校验表须闭合20家、120项要件、29条违规案例、交易4笔、财务5500.00元、保证金缺口8000.00元、五类结论20家，所有勾稽差为0.00。"""

steps=[
 "锁定口径：以2026-11-30 18:00为冻结时点，滚动窗口为2025-12-01至2026-11-30；六要件、否决项和通道优先级以附件01为准。",
 "复算触发证据：按冻结日-最近经营日计算休眠天数；逐条剔除已撤销和窗口外违规案例，汇总有效积分与严重违规数，判断C1和强制触发。",
 "核验主体与清零：逐户检查证照剩余天数、实名和账户状态；汇总未结/在途/售后/纠纷、待结算/罚款/准备金、赔付/保证金缺口，分别判定C2~C5。",
 "执行否决优先：将司法冻结、平台调查、重大投诉、证据缺失逐户归集，任一命中即否决暂缓；同时保留扣除否决后的候选通道用于复核。",
 "判定通道分支：仅在6要件全部通过且无否决时，按强制→主动→协商顺序适用通道；强制条件为有效违规积分≥12或存在有效严重违规。",
 "编制报告与闭合：输出逐户结论、未通过要件、执行动作、主责岗位、SLA和截止日；复核20家、120项要件、29条案例、交易资金保证金及五类结论勾稽差均为0。",
]

rubrics=[
 ["六要件逐项核验完整且口径正确","20家均须完成C1~C6判定，共120项；通过111项、未通过9项；不得跳过任一要件或用总分替代逐项判定","清退条件是多门禁组合，逐项核验决定后续补正和通道适用","附件01六要件规则、交付物商家逐项核验/要件统计与通道","C1~C6通过数为19/19/19/18/19/17，合计111；判定项120，容差±0","允许调整列顺序，但每项要件、每户结果和证据字段必须可追溯","只给最终清退名单、不列六要件或把六家合一平均——要件核验失败"],
 ["多源证据交叉判定正确","休眠台账、违规台账、主体资料和资金台账须交叉复算；29条违规案例中25条有效计入、2条状态排除、2条窗口外排除","多源交叉可以防止把撤销案例、窗口外案例或单一台账错误带入结论","附件02/03/04/05、交付物违规休眠复算/核验说明","有效积分119分、有效严重违规4起；案例拆分25+2+2=29，容差±0","允许另设证据矩阵，但必须保留案例级排除原因","直接采用商家汇总积分、不剔除撤销或窗口外案例——证据复算错误"],
 ["休眠与违规触发复算正确","休眠天数=冻结日-最近经营日；16家≥180天，最小88、最大390、均值239.35；有效违规积分≥12或严重违规触发强制","长期休眠和违规累积是本批触发事实的核心，边界日和窗口期影响结论","附件03休眠违规台账、交付物违规休眠复算","M-08的2025-12-01边界案例计入；M-02的2025-11-05案例窗口外；均值239.35天，容差±0.01天","允许用文字说明边界，但日期差和滚动窗口不得改变","按月份估算、用当前系统日期或漏算边界案例——触发判定错误"],
 ["交易、财务清零缺口识别正确","交易义务合计4笔=未结2+在途1+售后1+纠纷0；财务缺口5500.00元=待结算3200.00+罚款1800.00+准备金500.00；M-13/M-14/M-17定位准确","清零缺口决定C3/C4，不分项会导致补正通知不可执行","附件04交易资金台账、交付物交易资金勾稽","C3通过19、C4通过18；分项与合计差=0，金额容差±0.01","允许增加账龄或责任方分析，但不得改变四项交易和三项财务口径","只看订单数不看资金、漏掉准备金缺口或金额无法闭合——清零识别失败"],
 ["保证金与消费保障判定正确","应缴保证金900000.00元、余额892000.00元、缺口8000.00元；M-16有2起未完结赔付且处置未确认，C5未通过","保证金与消费者赔付是退出前风险兜底，余额不足或未确认处置不能放行","附件04保证金台账、交付物交易资金勾稽","C5通过19家；应缴-余额-缺口=0，金额容差±0.01","允许并列保证金处置方案，但已确认状态和缺口为硬条件","把保证金余额充足当唯一条件、忽略未完结赔付或处置状态——C5错误"],
 ["否决项判定与优先级正确","否决命中4次、影响3家；M-18司法冻结、M-19平台调查、M-20重大投诉+证据缺失；任一命中均优先于通道适用","否决项是一票否决机制，即使其他五要件和触发事实成立也必须先暂缓","附件05否决事件台账、交付物否决项核验","C6通过17家；事件命中合计4、受影响商家3，容差±0","允许把证据缺失列为核验阻断而非法律否决，但必须同样一票暂缓","先判强制/主动/协商再附带提到否决项，或漏算M-20两次命中——优先级错误"],
 ["通道适用三分支正确","强制4家M-01~M-04、主动4家M-05~M-08、协商4家M-09~M-12；只有6要件全通过且无否决才进入通道判断","通道决定审批链、商家沟通和SLA，不能用申请类型直接替代规则判定","附件01通道规则、交付物商家逐项核验/要件统计与通道","三类各4家、合计12家；强制条件为积分≥12或严重违规，容差±0家","允许列候选通道，但最终通道必须互斥且符合优先级","把平台发起一律判强制、把协商意向当主动申请或忽略严重违规——通道错误"],
 ["条件未满足补正路径正确","M-13财务未清零、M-14交易未清零、M-15主体资料无效、M-16保障/保证金未通过、M-17触发事实与财务未通过；5家均不得进入审批","补正路径把核验结论转化为可执行动作，避免未达标商家误入清退流程","交付物商家逐项核验/执行队列","条件未满足5家；其中5项通过4家、4项通过1家，容差±0","允许按首要阻断项排序，但所有未通过要件必须列全","只写‘材料不齐’、不指出具体要件或把补正户放入通道——补正失败"],
 ["统计闭合、舍入与精度正确","五类结论4/4/4/5/3合计20；六要件111+9=120；交易、财务、保证金桥接差均为0；金额Decimal+ROUND_HALF_UP两位，百分比6位小数","审计报告必须可复算，勾稽差和精度直接影响财务与合规可信度","附件05统计口径、交付物要件统计与通道/交易资金勾稽","占比20.000000%/20.000000%/20.000000%/25.000000%/15.000000%；财务5500.00、保证金缺口8000.00，勾稽差0.00","允许增加更多校验项，但不得改变分母、精度或互斥分类","百分比只保留2位、用银行家舍入、类别重叠或勾稽差非零——统计错误"],
 ["年度清退治理洞察与执行建议（加分项）","提出至少1条基于实算结果的治理建议，如优先处理3家否决暂缓、M-13/M-17财务清零、M-16保证金缺口8000.00元，或将25条有效案例纳入下批预警","加分项考察把核验底稿转化为年度治理和排期决策的能力","交付物核验结论总览、执行队列、否决项核验","建议必须引用具体商家、条数、金额或比例，不得为空泛表述","允许其他等价洞察，如按SLA分层推进或复盘窗口外违规案例","只复述结论、无数据支撑，或建议绕过否决项直接清退——不构成加分"],
]

spec={
 "tid":TID,"s2":"商家清退工作流","s3":"核验商家清退条件","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4,5],
 "qualification":"8年平台商家治理、清退核验与风控运营经验，主导过年度集中清退批次和长期休眠商家治理；熟悉六要件核验、滚动365天违规积分、交易/财务/保证金清零、司法冻结与平台调查一票否决、强制/主动/协商清退通道适用及SLA编排；能够把商家级证据台账转化为可审计、可复算、可执行的清退核验报告。",
 "prompt":prompt,
 "attach_list":"附件01_清退任务书与核验规则.xlsx；附件02_商家清退核验清单.xlsx；附件03_休眠违规与处罚台账.xlsx；附件04_订单资金与保证金台账.xlsx；附件05_否决项与通道判定矩阵.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为清退条件核验不是单表状态检查。附件01固化六要件、否决优先、通道顺序和SLA；附件02提供20家商家的申请类型、最近经营日与主体状态；附件03提供29条违规案例、滚动窗口、撤销/窗口外排除和休眠复算依据；附件04提供交易、财务、赔付与保证金清零数据；附件05提供否决事件、通道矩阵和统计闭合口径。缺任一附件，六要件、否决覆盖、通道分支或金额勾稽均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"年度集中清退条件核验报告.xlsx（deliverables/，8个工作表：核验结论总览/违规休眠复算/商家逐项核验/要件统计与通道/交易资金勾稽/否决项核验/执行队列/核验说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出冻结时点、阈值、结论与风险数字；违规休眠复算保留29条案例的窗口/状态排除和20家积分；逐项核验保留20家×6要件、候选通道和否决覆盖；统计表闭合120项要件与五类结论；交易资金表桥接分项、合计与保证金缺口；否决表核对4次事件命中；执行队列给出岗位、SLA和截止日；说明表保存源数据快照。该底稿是清退审批、补正通知和协商排期的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"平台清退专员"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="清退条件逐项核验 \\|\\|\\| 多源证据交叉判定 \\|\\|\\| 清零缺口识别 \\|\\|\\| 否决项判定 \\|\\|\\| 通道适用性判断 \\|\\|\\| 核验报告编制 [6/6]"
task_md=f'''---
title: 核验商家清退条件 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 核验商家清退条件 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 商家清退工作流 |
| 三级Skill | 核验商家清退条件 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 2026年度集中清退批次。冻结时点为2026-11-30 18:00，对象是20家长期休眠或违规累积商家。任务链路为六要件逐项核验→多源证据复算→清零缺口识别→否决项一票否决→强制/主动/协商通道适用→执行队列与勾稽闭合。

## 与同波其他题区隔

- 本题只做**清退条件核验与通道适用**，不生成完整清退方案，不计算净待结款项，也不执行权限关闭。
- 核心证据是六要件、滚动365天违规积分、休眠天数、交易/财务/保证金清零和四类否决项。
- 通道结论为强制、主动、协商三分支；否决暂缓与条件未满足不属于可用清退通道。
- 场景锚点为年度集中清退批次，不是售假单案处置、商家自主退出材料审核或后台权限操作。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一契约；`ability_pick=[0,1,2,3,4,5]`。能力串保持原文 `[6/6]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 商家：20家；要件：6项/家；判定项：120项，通过111项、未通过9项。
- 最终结论：强制{CNT["强制通道适用"]}、主动{CNT["主动通道适用"]}、协商{CNT["协商通道适用"]}、条件未满足{CNT["条件未满足"]}、否决暂缓{CNT["否决暂缓"]}，合计{sum(CNT.values())}。
- 六要件通过数：C1 {CRIT_PASS["C1"]}、C2 {CRIT_PASS["C2"]}、C3 {CRIT_PASS["C3"]}、C4 {CRIT_PASS["C4"]}、C5 {CRIT_PASS["C5"]}、C6 {CRIT_PASS["C6"]}。
- 违规案例：29条；有效计入{ACTIVE_CASES}、状态排除{STATUS_EXCLUDED}、窗口外排除{WINDOW_EXCLUDED}；有效积分{ACTIVE_POINTS}分、严重违规{SEVERE_ACTIVE}起。
- 休眠：16家≥180天；最小{min(DORMANCY_VALUES)}天、最大{max(DORMANCY_VALUES)}天、均值{DORM_AVG:.2f}天。
- 清零缺口：交易{TRANS_TOTAL}笔；财务{FIN_TOTAL:.2f}元；保证金缺口{DEP["gap"]:.2f}元；未完结赔付{COMP_TOTAL}起。
- 否决：命中{VETO_HIT_TOTAL}次、影响{VETO_AFFECTED}家；M-18/M-19/M-20分别覆盖强制/主动/协商候选通道。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_清退任务书与核验规则.xlsx、附件02_商家清退核验清单.xlsx、附件03_休眠违规与处罚台账.xlsx、附件04_订单资金与保证金台账.xlsx、附件05_否决项与通道判定矩阵.xlsx
- `deliverables/`（1）：年度集中清退条件核验报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 核验商家清退条件 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 核验商家清退条件

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 商家清退工作流 |
| 三级Skill | 核验商家清退条件 |
| 场景 | 年度集中清退批次：长期休眠+违规累积商家6要件核验、否决项、三分支通道适用 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：清退条件逐项核验、多源证据交叉判定、清零缺口识别、否决项判定、通道适用性判断、核验报告编制。
- ability_pick=[0,1,2,3,4,5]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 冻结时点：2026-11-30 18:00；滚动窗口：2025-12-01至2026-11-30。
- 对象：20家商家、29条违规案例、20×6=120项要件判定。
- 判定优先级：否决项→要件完整性→强制→主动→协商。
- C1触发事实：休眠≥180天、有效违规积分≥12分、主动申请或协商意向任一成立。
- 清零口径：交易四项、财务三项、保证金缺口和未完结赔付必须同时闭合。
- 否决项：司法冻结、平台调查、重大投诉、证据缺失任一命中即暂缓。

## 与同波题目的实质区隔

本题是“核验商家清退条件”P1题，不进入后续方案生成、待结款项计算、权限关闭或审批提交。与生成方案类题目相比，本题只判定事实条件、否决阻断和通道适用；与计算待结款项题目相比，本题只识别清零缺口，不计算净待结与保证金退还/罚没；与执行关闭题目相比，本题不操作商品下架、店铺冻结或API密钥吊销。

## 关键数字（stats.json实算）

- 结论：强制{CNT["强制通道适用"]}、主动{CNT["主动通道适用"]}、协商{CNT["协商通道适用"]}、条件未满足{CNT["条件未满足"]}、否决暂缓{CNT["否决暂缓"]}；合计{sum(CNT.values())}，闭合差{CLOSURE_DIFFS["result_count"]}。
- 判例：强制={ids_text["强制通道适用"]}；主动={ids_text["主动通道适用"]}；协商={ids_text["协商通道适用"]}；条件未满足={ids_text["条件未满足"]}；否决={ids_text["否决暂缓"]}。
- 要件：通过{TOTAL_PASS}、未通过{TOTAL_FAIL}，合计{TOTAL_CRIT}；通过数分布为6项{PASS_COUNT_DIST[6]}家、5项{PASS_COUNT_DIST[5]}家、4项{PASS_COUNT_DIST[4]}家。
- 违规：29条案例=有效{ACTIVE_CASES}+状态排除{STATUS_EXCLUDED}+窗口外{WINDOW_EXCLUDED}；有效积分{ACTIVE_POINTS}分、严重违规{SEVERE_ACTIVE}起。
- 休眠：{DORMANCY_HIT}家≥180天；最小{min(DORMANCY_VALUES)}天、最大{max(DORMANCY_VALUES)}天、均值{DORM_AVG:.2f}天。
- 清零：交易{TRANS_TOTAL}笔（未结{TRANS["open"]}/在途{TRANS["transit"]}/售后{TRANS["aftersales"]}/纠纷{TRANS["disputes"]}）；财务{FIN_TOTAL:.2f}元（待结算{FIN["settlement"]:.2f}/罚款{FIN["penalty"]:.2f}/准备金{FIN["reserve"]:.2f}）。
- 保证金：应缴{DEP["required"]:.2f}元、余额{DEP["balance"]:.2f}元、缺口{DEP["gap"]:.2f}元；未完结赔付{COMP_TOTAL}起。
- 否决：命中{VETO_HIT_TOTAL}次、影响{VETO_AFFECTED}家；事件与商家汇总闭合差0。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_清退任务书与核验规则.xlsx、附件02_商家清退核验清单.xlsx、附件03_休眠违规与处罚台账.xlsx、附件04_订单资金与保证金台账.xlsx、附件05_否决项与通道判定矩阵.xlsx
- deliverables/：年度集中清退条件核验报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"freeze_date":FREEZE.isoformat(),"rolling_start":ROLLING_START.isoformat(),"batch_close":BATCH_CLOSE.isoformat(),
 "dormancy_threshold":DORMANCY_MIN,"force_points_threshold":FORCE_POINTS,"license_min_days":LICENSE_MIN_DAYS,
 "merchant_summary":{m["id"]:dict(shop=m["shop"],request_type=m["request_type"],dormancy_days=m["dormancy_days"],violation_points=m["violation_points"],severe_count=m["severe_count"],criteria_pass_count=m["criteria_pass_count"],failed_criteria=m["failed_criteria"],veto_hits=m["veto_hits"],candidate_channel=m["candidate_channel"],result=m["result"],owner=m["owner"],sla_days=m["sla_days"],due_date=m["due_date"].isoformat()) for m in MVALUES},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","results":stats["result_counts"],"criterion_pass_total":TOTAL_PASS,"financial_obligation_total":stats["financial_obligation_total"],"deposit_gap_total":stats["deposit_gap_total"]},ensure_ascii=False))
