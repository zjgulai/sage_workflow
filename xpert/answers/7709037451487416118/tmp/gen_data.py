#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037451487416118 月度例行客服知识版本发布。"""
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

TID = "7709037451487416118"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
VERSION = "KB-2026-11R"
FREEZE = date(2026, 11, 20)
WAVE1_START = date(2026, 11, 24)
OBS_CLOSE = date(2026, 11, 30)
CHANGE_FIELDS_REQUIRED = 8
TEST_TOTAL_REQUIRED = 10
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"
def int_round_decimal(x): return int(D(x).quantize(Decimal("1"), rounding=ROUND_HALF_UP))

CHANNELS = [
    ("APP", "APP客服工作台"),
    ("MINI", "微信小程序客服"),
    ("WEB", "Web帮助中心"),
    ("HOTLINE", "热线客服知识库"),
    ("ES", "西语帮助中心镜像"),
]
CH_NAME = dict(CHANNELS)
CH_KEYS = [x[0] for x in CHANNELS]

# 条目主数据：id, 标题, 变更类型, 影响等级, 敏感标记, 日均咨询量, 责任团队,
# 证据有效数, 证据应备数, 负责人审批, 模板缺失数, Lint错误数,
# 合规阻断数, 红线命中数, 测试通过数, 测试总数,
# 变更日志已填字段, 回滚包就绪, 回滚演练通过, 西语审核状态, 西语严重不一致数, 西语审校签署,
# 当前渠道集合, 目标渠道集合
ENTRY_ROWS = [
 ("KB-001","会员积分到账延迟查询","修订","中","否",6200,"会员运营组",3,3,"是",0,0,0,0,10,10,8,"是","是","通过",0,"是",{"APP","MINI","HOTLINE","ES"},{"APP","MINI","WEB","HOTLINE","ES"}),
 ("KB-002","纸尿裤尺码更换与退换政策","修订","高","是",12500,"售后政策组",4,4,"是",0,0,0,0,10,10,8,"是","是","通过",0,"是",{"APP","MINI","WEB","HOTLINE","ES"},{"APP","MINI","WEB","HOTLINE","ES"}),
 ("KB-003","奶粉批次溯源查询","新增","中","是",5400,"合规风控组",4,4,"是",0,0,0,0,10,10,8,"是","是","通过",0,"是",set(),{"APP","MINI","WEB","HOTLINE","ES"}),
 ("KB-004","大件商品安装预约流程","修订","低","否",2800,"物流体验组",3,3,"是",0,0,0,0,9,10,8,"是","是","通过",0,"是",{"APP","MINI","HOTLINE"},{"APP","MINI","HOTLINE"}),
 ("KB-005","优惠券叠加使用规则","修订","高","是",15800,"会员运营组",4,4,"是",0,0,0,0,10,10,8,"是","是","通过",0,"是",{"APP","MINI","WEB","HOTLINE","ES"},{"APP","MINI","WEB","HOTLINE","ES"}),
 ("KB-006","辅食过敏咨询转接流程","新增","高","是",4300,"售后政策组",4,4,"是",0,0,0,0,10,10,8,"是","是","通过",0,"是",set(),{"APP","WEB","HOTLINE","ES"}),
 ("KB-007","奶瓶消毒与售后检测指引","修订","中","否",3100,"售后政策组",3,3,"是",2,1,0,0,10,10,6,"是","否","通过",0,"是",{"APP","HOTLINE"},{"APP","HOTLINE","ES"}),
 ("KB-008","预售商品尾款支付时间说明","修订","高","是",9300,"财务票据组",4,4,"是",0,0,0,0,10,10,8,"是","是","通过",0,"是",{"APP","MINI","WEB","HOTLINE","ES"},{"APP","MINI","WEB","HOTLINE","ES"}),
 ("KB-009","积分兑换运费券异常处理","新增","低","否",2100,"会员运营组",3,3,"是",0,0,0,0,10,10,8,"是","是","通过",0,"是",set(),{"APP","MINI"}),
 ("KB-010","婴儿车保修范围与检测流程","修订","中","否",3800,"售后政策组",3,3,"是",0,0,0,0,10,10,8,"是","是","通过",0,"是",{"APP","HOTLINE","ES"},{"APP","WEB","HOTLINE","ES"}),
 ("KB-011","退款原路退回时效说明","修订","高","是",18200,"财务票据组",4,4,"是",0,0,0,0,10,10,8,"是","是","通过",0,"是",{"APP","MINI","WEB","HOTLINE","ES"},{"APP","MINI","WEB","HOTLINE","ES"}),
 ("KB-012","母婴用品召回信息登记流程","新增","高","是",1500,"合规风控组",2,4,"否",0,0,0,0,7,10,8,"是","是","通过",0,"是",set(),{"APP","MINI","WEB","HOTLINE","ES"}),
 ("KB-013","地址修改与拦截发货规则","修订","高","否",11400,"物流体验组",3,3,"是",0,0,0,0,10,10,8,"是","是","通过",0,"是",{"APP","MINI","WEB","HOTLINE"},{"APP","MINI","WEB","HOTLINE","ES"}),
 ("KB-014","礼盒定制贺卡内容规范","新增","低","否",900,"会员运营组",3,3,"是",0,0,0,0,10,10,8,"是","是","通过",0,"是",set(),{"MINI","WEB"}),
 ("KB-015","企业采购发票开具流程","修订","中","是",2600,"财务票据组",4,4,"是",0,0,0,0,10,10,8,"是","是","通过",0,"是",{"APP","WEB","HOTLINE"},{"APP","WEB","HOTLINE","ES"}),
 ("KB-016","婴儿食品临期标识与禁售红线","新增","高","是",700,"合规风控组",4,4,"是",0,0,1,1,10,10,5,"否","否","待复核",2,"否",set(),{"APP","MINI","WEB","HOTLINE","ES"}),
 ("KB-017","物流破损补寄流程","修订","中","否",7600,"物流体验组",3,3,"是",0,0,0,0,10,10,8,"是","是","通过",0,"是",{"APP","MINI","WEB","HOTLINE","ES"},{"APP","MINI","WEB","HOTLINE","ES"}),
 ("KB-018","会员等级降级规则说明","废止","中","否",4900,"会员运营组",3,3,"是",0,0,0,0,10,10,8,"是","是","通过",0,"是",{"APP","MINI","WEB","HOTLINE","ES"},set()),
]

GATES = [
 ("G1","事实与政策依据可追溯","证据有效数=证据应备数，且负责人审批为是"),
 ("G2","模板完整与内容质量","模板缺失数=0且Lint错误数=0"),
 ("G3","合规与风险红线","合规阻断数=0且红线命中数=0"),
 ("G4","测试与验收","测试通过数=测试总数，且测试总数=10"),
 ("G5","变更日志与回滚准备","变更日志8项字段完整、回滚包就绪且演练通过"),
 ("G6","西语审核门槛","全部条目母版均执行：西语审核状态=通过、严重不一致数=0且审校签署为是；渠道是否启用单独判定"),
]
WAVE_ORDER = ["第一波5%","第二波30%","第三波100%","暂缓发布"]
RELEASE_WAVES = WAVE_ORDER[:3]
WAVE_RATE = {"第一波5%":Decimal("0.05"),"第二波30%":Decimal("0.30"),"第三波100%":Decimal("1"),"暂缓发布":Decimal("0")}
WAVE_OFFSET = {"第一波5%":0,"第二波30%":1,"第三波100%":2}
WAVE_DUE_OFFSET = {"第一波5%":1,"第二波30%":2,"第三波100%":6}
CHANGE_ORDER = ["新增","修订","废止"]
ACTION_BY_CHANGE = {"新增":"新增生效","修订":"更新生效","废止":"停用下线"}
OWNER_BY_CHANGE = {"新增":"客服知识运营","修订":"知识库管理员","废止":"客服运营经理"}

ENTRIES = []
for row in ENTRY_ROWS:
    (eid,title,change,impact,sensitive,volume,team,ev_valid,ev_required,owner_ok,
     template_missing,lint_errors,compliance_blockers,redline_hits,test_pass,test_total,
     change_fields,rollback_ready,rollback_drill,es_status,es_mismatch,es_signed,current,target) = row
    gates = {
        "G1": ev_valid == ev_required and owner_ok == "是",
        "G2": template_missing == 0 and lint_errors == 0,
        "G3": compliance_blockers == 0 and redline_hits == 0,
        "G4": test_pass == test_total and test_total == TEST_TOTAL_REQUIRED,
        "G5": change_fields == CHANGE_FIELDS_REQUIRED and rollback_ready == "是" and rollback_drill == "是",
        "G6": es_status == "通过" and es_mismatch == 0 and es_signed == "是",
    }
    pass_count = sum(1 for x in gates.values() if x)
    impact_score = {"高":2,"中":1,"低":0}[impact]
    sensitive_score = 2 if sensitive == "是" else 0
    exposure_score = 2 if volume >= 10000 else 1 if volume >= 4000 else 0
    change_score = {"废止":2,"新增":1,"修订":0}[change]
    channel_count = len(target)
    channel_score = 1 if channel_count >= 4 else 0
    risk_score = impact_score + sensitive_score + exposure_score + change_score + channel_score
    admitted = pass_count == 6
    wave = "暂缓发布" if not admitted else "第一波5%" if risk_score <= 2 else "第二波30%" if risk_score <= 5 else "第三波100%"
    rate = WAVE_RATE[wave]
    first_exposure = int_round_decimal(D(volume) * rate)
    start = WAVE1_START + timedelta(days=WAVE_OFFSET[wave]) if admitted else None
    due = WAVE1_START + timedelta(days=WAVE_DUE_OFFSET[wave]) if admitted else None
    e = dict(id=eid,title=title,change_type=change,impact=impact,sensitive=sensitive,daily_volume=volume,team=team,
             evidence_valid=ev_valid,evidence_required=ev_required,owner_approved=owner_ok,
             template_missing=template_missing,lint_errors=lint_errors,compliance_blockers=compliance_blockers,
             redline_hits=redline_hits,test_pass=test_pass,test_total=test_total,
             change_fields=change_fields,rollback_ready=rollback_ready,rollback_drill=rollback_drill,
             es_status=es_status,es_mismatch=es_mismatch,es_signed=es_signed,current=set(current),target=set(target),
             target_channel_count=channel_count,gates=gates,failed_gates=[k for k,v in gates.items() if not v],
             pass_count=pass_count,admitted=admitted,admission="准入发布" if admitted else "暂缓发布",
             impact_score=impact_score,sensitive_score=sensitive_score,exposure_score=exposure_score,
             change_score=change_score,channel_score=channel_score,risk_score=risk_score,wave=wave,
             wave_rate=rate,first_exposure=first_exposure,
             action=ACTION_BY_CHANGE[change] if admitted else "暂缓变更",
             publish_owner=OWNER_BY_CHANGE[change] if admitted else "知识库管理员",
             wave_start=start,obs_due=due)
    ENTRIES.append(e)

TOTAL_ENTRIES = len(ENTRIES)
GATE_EVALUATIONS = TOTAL_ENTRIES * len(GATES)
GATE_PASS = {gid:sum(1 for e in ENTRIES if e["gates"][gid]) for gid,_n,_d in GATES}
GATE_FAIL = {gid:TOTAL_ENTRIES-GATE_PASS[gid] for gid,_n,_d in GATES}
TOTAL_PASS = sum(e["pass_count"] for e in ENTRIES)
TOTAL_FAIL = GATE_EVALUATIONS-TOTAL_PASS
PASS_COUNT_DIST = Counter(e["pass_count"] for e in ENTRIES)
WAVE_CNT = Counter(e["wave"] for e in ENTRIES)
WAVE_VOL = {w:sum(e["daily_volume"] for e in ENTRIES if e["wave"]==w) for w in WAVE_ORDER}
WAVE_EXPOSURE = {w:sum(e["first_exposure"] for e in ENTRIES if e["wave"]==w) for w in WAVE_ORDER}
WAVE_IDS = {w:"、".join(e["id"] for e in ENTRIES if e["wave"]==w) for w in WAVE_ORDER}
ADMITTED_TOTAL = sum(1 for e in ENTRIES if e["admitted"])
BLOCKED_TOTAL = TOTAL_ENTRIES-ADMITTED_TOTAL
BLOCKED_IDS = "、".join(e["id"] for e in ENTRIES if not e["admitted"])
ADMITTED_VOL = sum(e["daily_volume"] for e in ENTRIES if e["admitted"])
BLOCKED_VOL = sum(e["daily_volume"] for e in ENTRIES if not e["admitted"])
TOTAL_VOL = sum(e["daily_volume"] for e in ENTRIES)
TOTAL_FIRST_EXPOSURE = sum(e["first_exposure"] for e in ENTRIES)
EVIDENCE_REQ_TOTAL = sum(e["evidence_required"] for e in ENTRIES)
EVIDENCE_VALID_TOTAL = sum(e["evidence_valid"] for e in ENTRIES)
TEST_CASE_TOTAL = sum(e["test_total"] for e in ENTRIES)
TEST_PASS_TOTAL = sum(e["test_pass"] for e in ENTRIES)
CHANGE_FIELDS_TOTAL = sum(e["change_fields"] for e in ENTRIES)
CHANGE_FIELDS_CAPACITY = TOTAL_ENTRIES*CHANGE_FIELDS_REQUIRED
ES_MISMATCH_TOTAL = sum(e["es_mismatch"] for e in ENTRIES)
CHANGE_CNT = Counter(e["change_type"] for e in ENTRIES)
CHANGE_IDS = {c:"、".join(e["id"] for e in ENTRIES if e["change_type"]==c) for c in CHANGE_ORDER}
IMPACT_CNT = Counter(e["impact"] for e in ENTRIES)
RTO_BY_IMPACT = {"高":30,"中":60,"低":120}
RTO_TOTAL = sum(RTO_BY_IMPACT[e["impact"]] for e in ENTRIES)
RTO_AVG = RTO_TOTAL/TOTAL_ENTRIES
ROLLBACK_READY_CNT = sum(1 for e in ENTRIES if e["rollback_ready"]=="是")
ROLLBACK_DRILL_CNT = sum(1 for e in ENTRIES if e["rollback_drill"]=="是")
ROLLBACK_BOTH_CNT = sum(1 for e in ENTRIES if e["rollback_ready"]=="是" and e["rollback_drill"]=="是")
CHANGE_COMPLETE_CNT = sum(1 for e in ENTRIES if e["change_fields"]==CHANGE_FIELDS_REQUIRED)

CHANNEL_CELLS=[]
for e in ENTRIES:
    for key in CH_KEYS:
        cur = key in e["current"]
        tgt = key in e["target"]
        category = "持续生效" if cur and tgt else "新增生效" if tgt else "计划移除" if cur else "不覆盖"
        if tgt:
            decision = "按计划生效" if e["admitted"] else "维持当前生效" if cur else "暂缓新增生效"
        elif cur:
            decision = "不生效/移除" if e["admitted"] else "暂缓移除，维持当前"
        else:
            decision = "无渠道动作"
        CHANNEL_CELLS.append(dict(id=e["id"],admission=e["admission"],wave=e["wave"],channel_key=key,channel=CH_NAME[key],
                                  current=int(cur),target=int(tgt),category=category,decision=decision,
                                  effective=int(e["admitted"] and tgt),deferred=int((not e["admitted"]) and tgt),
                                  final_live=int(tgt if e["admitted"] else cur),
                                  deferred_addition=int((not e["admitted"]) and (not cur) and tgt),
                                  blocked_continued=int((not e["admitted"]) and cur and tgt),
                                  admitted_addition=int(e["admitted"] and (not cur) and tgt),
                                  admitted_removal=int(e["admitted"] and cur and (not tgt)),
                                  continued=int(cur and tgt),addition=int((not cur) and tgt),removal=int(cur and not tgt),noncoverage=int((not cur) and (not tgt))))
CHANNEL_CATEGORY_CNT=Counter(x["category"] for x in CHANNEL_CELLS)
CHANNEL_TOTAL_CELLS=len(CHANNEL_CELLS)
CHANNEL_CURRENT_TOTAL=sum(x["current"] for x in CHANNEL_CELLS)
CHANNEL_TARGET_TOTAL=sum(x["target"] for x in CHANNEL_CELLS)
CHANNEL_EFFECTIVE_TOTAL=sum(x["effective"] for x in CHANNEL_CELLS)
CHANNEL_DEFERRED_TOTAL=sum(x["deferred"] for x in CHANNEL_CELLS)
CHANNEL_FINAL_LIVE_TOTAL=sum(x["final_live"] for x in CHANNEL_CELLS)
CHANNEL_DEFERRED_ADDITION_TOTAL=sum(x["deferred_addition"] for x in CHANNEL_CELLS)
CHANNEL_BLOCKED_CONTINUED_TOTAL=sum(x["blocked_continued"] for x in CHANNEL_CELLS)
CHANNEL_ADMITTED_ADDITION_TOTAL=sum(x["admitted_addition"] for x in CHANNEL_CELLS)
CHANNEL_ADMITTED_REMOVAL_TOTAL=sum(x["admitted_removal"] for x in CHANNEL_CELLS)
CHANNEL_STATS={}
for key,display in CHANNELS:
    rows=[x for x in CHANNEL_CELLS if x["channel_key"]==key]
    CHANNEL_STATS[key]=dict(channel=display,current=sum(x["current"] for x in rows),target=sum(x["target"] for x in rows),
                            continued=sum(x["continued"] for x in rows),addition=sum(x["addition"] for x in rows),
                            removal=sum(x["removal"] for x in rows),effective=sum(x["effective"] for x in rows),
                            deferred=sum(x["deferred"] for x in rows),noncoverage=sum(x["noncoverage"] for x in rows),
                            final_live=sum(x["final_live"] for x in rows),deferred_addition=sum(x["deferred_addition"] for x in rows),
                            blocked_continued=sum(x["blocked_continued"] for x in rows),admitted_addition=sum(x["admitted_addition"] for x in rows),
                            admitted_removal=sum(x["admitted_removal"] for x in rows))

assert TOTAL_ENTRIES == 18 and len(CHANNEL_CELLS) == 90
assert GATE_PASS == {"G1":17,"G2":17,"G3":17,"G4":16,"G5":16,"G6":17}
assert (GATE_EVALUATIONS,TOTAL_PASS,TOTAL_FAIL) == (108,100,8)
assert PASS_COUNT_DIST == Counter({6:14,4:2,5:1,3:1})
assert {w:WAVE_CNT[w] for w in WAVE_ORDER} == {"第一波5%":3,"第二波30%":5,"第三波100%":6,"暂缓发布":4}
assert (ADMITTED_TOTAL,BLOCKED_TOTAL,TOTAL_VOL,ADMITTED_VOL,BLOCKED_VOL,TOTAL_FIRST_EXPOSURE) == (14,4,113100,105000,8100,75650)
assert {w:(WAVE_VOL[w],WAVE_EXPOSURE[w]) for w in WAVE_ORDER} == {"第一波5%":(6800,340),"第二波30%":(32700,9810),"第三波100%":(65500,65500),"暂缓发布":(8100,0)}
assert (EVIDENCE_REQ_TOTAL,EVIDENCE_VALID_TOTAL,TEST_CASE_TOTAL,TEST_PASS_TOTAL,CHANGE_FIELDS_TOTAL,ES_MISMATCH_TOTAL) == (63,61,180,176,139,2)
assert (CHANGE_CNT["新增"],CHANGE_CNT["修订"],CHANGE_CNT["废止"]) == (6,11,1)
assert (ROLLBACK_READY_CNT,ROLLBACK_DRILL_CNT,ROLLBACK_BOTH_CNT,CHANGE_COMPLETE_CNT) == (17,16,16,16)
assert dict(CHANNEL_CATEGORY_CNT) == {"持续生效":44,"新增生效":28,"不覆盖":13,"计划移除":5}
assert (CHANNEL_CURRENT_TOTAL,CHANNEL_TARGET_TOTAL,CHANNEL_EFFECTIVE_TOTAL,CHANNEL_DEFERRED_TOTAL) == (49,72,56,16)
assert (CHANNEL_FINAL_LIVE_TOTAL,CHANNEL_DEFERRED_ADDITION_TOTAL,CHANNEL_BLOCKED_CONTINUED_TOTAL,CHANNEL_ADMITTED_ADDITION_TOTAL,CHANNEL_ADMITTED_REMOVAL_TOTAL) == (61,11,5,17,5)
assert sum(CHANNEL_CATEGORY_CNT.values()) == CHANNEL_TOTAL_CELLS
assert CHANNEL_EFFECTIVE_TOTAL + CHANNEL_DEFERRED_TOTAL == CHANNEL_TARGET_TOTAL
assert CHANNEL_DEFERRED_ADDITION_TOTAL + CHANNEL_BLOCKED_CONTINUED_TOTAL == CHANNEL_DEFERRED_TOTAL
assert CHANNEL_CURRENT_TOTAL + CHANNEL_ADMITTED_ADDITION_TOTAL - CHANNEL_ADMITTED_REMOVAL_TOTAL == CHANNEL_FINAL_LIVE_TOTAL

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
sheet_table(wb,"发布任务书",f"{ENTITY} · {VERSION} 月度例行客服知识版本发布任务书",["项目","内容"],[
 ["发布主体",f"{COMPANY}（品牌：{ENTITY}）"],["版本号",VERSION],["版本性质","月度例行版本；成熟市场常规量级；非紧急热修、非新市场首发"],["内容冻结时点","2026-11-20 18:00"],["第一波启动","2026-11-24 10:00"],["观察关闭","2026-11-30 18:00"],["对象","18条客服知识条目；每条执行6项准入门槛"],["输出","月度客服知识版本发布报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112])
sheet_table(wb,"准入门槛",f"{ENTITY} · 准入质量门槛定义",["门槛","名称","执行口径"],[list(x) for x in GATES],[12,28,104],
 notes=["六项门槛逐项判定；任一项未通过即暂缓发布。西语审核是既有西语镜像的例行同步门槛，不是新市场冷启动。"])
sheet_table(wb,"灰度与回滚规则",f"{ENTITY} · 灰度分批与回滚规则",["规则","口径","执行要求"],[
 ["风险分","影响等级高/中/低=2/1/0；敏感=2否则0；日均咨询量≥10000=2、≥4000=1、否则0；新增=1、废止=2、修订=0；目标渠道≥4个=1否则0","五项加总"],
 ["第一波5%","准入且风险分≤2","5%流量，观察24小时"],
 ["第二波30%","准入且风险分3~5","30%流量，观察24小时"],
 ["第三波100%","准入且风险分≥6","全量流量，观察至版本关闭"],
 ["暂缓发布","任一准入门槛未通过","不执行新增、变更或移除；现有生效范围保持；修复后纳入下一月度版本"],
 ["回滚触发","错误答案率、升级率或合规告警超过版本基线","按条目单独回滚，高影响30分钟、中影响60分钟、低影响120分钟内完成"],
 ["分层触发","高影响：合规告警或错误答案率超过基线即触发；中影响：错误答案率或升级率连续2小时超过基线；低影响：错误答案率连续4小时超过基线","按影响等级执行"],
 ["首日触达折算","条目日均咨询量×批次流量比例，按ROUND_HALF_UP取整；废止条目表示受影响访问量，不代表新增生效渠道","逐条计算"],
 ["发布动作","新增=新增生效；修订=更新生效；废止=停用下线；暂缓=暂缓变更","按变更类型执行"],
 ["发布主责","新增=客服知识运营；修订=知识库管理员；废止=客服运营经理；暂缓=知识库管理员","按条目执行"],
 ["回滚主责","高影响=合规专员；非高影响废止=客服运营经理；其余=知识库管理员","按条目执行"],
 ["渠道范围","以当前生效与目标生效为输入，派生持续生效、新增生效、计划移除、不覆盖四类互斥范围变化","发布决策分为按计划生效、维持当前生效、暂缓新增生效、不生效/移除、暂缓移除维持当前、无渠道动作；条目×渠道单元必须闭合"]],[20,86,48])
wb.save(os.path.join(ATT,"附件01_发布任务书与准入规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"条目发布清单",f"{ENTITY} · {VERSION} 知识条目发布清单",["条目ID","标题","变更类型","影响等级","敏感标记","日均咨询量","责任团队","当前渠道","目标渠道"],
 [[e["id"],e["title"],e["change_type"],e["impact"],e["sensitive"],e["daily_volume"],e["team"],"、".join(CH_NAME[k] for k in CH_KEYS if k in e["current"]) or "无","、".join(CH_NAME[k] for k in CH_KEYS if k in e["target"]) or "无"] for e in ENTRIES],
 [12,34,12,12,12,14,18,52,52],{6:INT},
 notes=["日均咨询量为版本冻结日前28天均值。目标渠道是业务计划口径，最终生效范围必须经过准入判定。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 发布清单字段口径",["字段","说明"],[
 ["变更类型","新增/修订/废止；废止条目仍需完成变更日志和回滚准备"],["影响等级","按潜在客户影响面分为高/中/低"],["敏感标记","涉及消费者权益、食品安全、支付退款、票据合规或召回时为是"],["当前渠道","版本冻结前已经生效的渠道"],["目标渠道","本版本计划生效或移除后的目标范围"]],[22,108])
wb.save(os.path.join(ATT,"附件02_知识条目发布清单.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"质量证据台账",f"{ENTITY} · 准入质量证据与测试台账",["条目ID","证据有效数","证据应备数","负责人审批","模板缺失数","Lint错误数","合规阻断数","红线命中数","测试通过数","测试总数","西语审核状态","西语严重不一致数","西语审校签署"],
 [[e["id"],e["evidence_valid"],e["evidence_required"],e["owner_approved"],e["template_missing"],e["lint_errors"],e["compliance_blockers"],e["redline_hits"],e["test_pass"],e["test_total"],e["es_status"],e["es_mismatch"],e["es_signed"]] for e in ENTRIES],
 [12,12,12,14,12,12,12,12,12,12,16,18,16],{2:INT,3:INT,5:INT,6:INT,7:INT,8:INT,9:INT,10:INT,12:INT},
 notes=["本表仅提供门槛输入证据，不预先给出门槛结论。测试总数基线为10条用例。"])
sheet_table(wb,"门槛输入说明",f"{ENTITY} · 质量证据字段说明",["字段","说明"],[
 ["证据","有效政策、商品事实或流程依据数量；应备数量按敏感等级确定"],["模板","缺失字段与Lint错误均须为0"],["合规","合规阻断与红线命中均须为0"],["测试","测试通过数必须等于测试总数"],["西语","既有西语帮助中心镜像的例行审核；状态通过、严重不一致为0且审校签署"]],[22,110])
wb.save(os.path.join(ATT,"附件03_质量证据与测试台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
ch_headers=["条目ID"]+[f"当前_{CH_NAME[k]}" for k in CH_KEYS]+[f"目标_{CH_NAME[k]}" for k in CH_KEYS]
ch_rows=[]
for e in ENTRIES:
    ch_rows.append([e["id"]]+[int(k in e["current"]) for k in CH_KEYS]+[int(k in e["target"]) for k in CH_KEYS])
sheet_table(wb,"渠道现状目标矩阵",f"{ENTITY} · 条目×渠道现状与目标矩阵",ch_headers,ch_rows,[12]+[18]*10,{k:INT for k in range(2,12)},
 notes=["1表示覆盖，0表示不覆盖。目标矩阵不等于最终生效矩阵，暂缓条目的目标范围须延迟。"])
sheet_table(wb,"灰度流量矩阵",f"{ENTITY} · 灰度批次流量规则",["批次","风险分范围","流量比例","启动日","观察截止","退出标准"],[
 ["第一波5%","0~2",0.05,"2026-11-24","2026-11-25","错误答案率不高于基线且无合规告警"],
 ["第二波30%","3~5",0.30,"2026-11-25","2026-11-26","升级率不高于基线且无回滚触发"],
 ["第三波100%","≥6",1.00,"2026-11-26","2026-11-30","观察关闭前无未处置告警"],
 ["暂缓发布","任一门槛未通过",0.00,"待定","待定","修复后进入下一月度版本"]],[18,18,14,16,16,62],{3:PCT6})
wb.save(os.path.join(ATT,"附件04_渠道现状与灰度矩阵.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"变更回滚台账",f"{ENTITY} · 变更日志与回滚预案台账",["条目ID","变更类型","变更日志已填字段","变更日志应填字段","回滚包就绪","回滚演练通过","回滚证据位置"],
 [[e["id"],e["change_type"],e["change_fields"],CHANGE_FIELDS_REQUIRED,e["rollback_ready"],e["rollback_drill"],f"release/{VERSION}/{e['id']}/rollback"] for e in ENTRIES],
 [12,12,16,16,14,14,62],{3:INT,4:INT},
 notes=["本表仅提供变更和回滚输入状态，不预先给出准入结论。"])
sheet_table(wb,"必填字段与预案",f"{ENTITY} · 变更日志必填字段与回滚预案要求",["项目","要求"],[
 ["变更日志8字段","变更编号、版本号、变更前摘要、变更后摘要、依据链接、影响渠道、回滚指针、负责人签署"],["回滚包","必须包含上一版本内容、渠道开关、恢复脚本和验证样例"],["演练","发布前完成一次条目级恢复演练"],["触发","错误答案率、升级率或合规告警超过基线即触发"],["RTO","高影响30分钟、中影响60分钟、低影响120分钟"]],[24,112])
wb.save(os.path.join(ATT,"附件05_变更日志与回滚台账.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="发布结论总览"
ws.cell(1,1,f"{ENTITY} · {VERSION} 月度例行客服知识版本发布报告").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [
 (3,"版本号",VERSION,None),(4,"第一波启动日",WAVE1_START,"yyyy-mm-dd"),(5,"内容冻结日",FREEZE,"yyyy-mm-dd"),(6,"观察关闭日",OBS_CLOSE,"yyyy-mm-dd"),
 (7,"变更日志必填字段数",CHANGE_FIELDS_REQUIRED,INT),(8,"单条测试用例基数",TEST_TOTAL_REQUIRED,INT)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,11,j,h,bold=True,fill=HDR)
overview=[
 ["知识条目数",("=COUNTA('条目逐项判定'!A4:A21)",TOTAL_ENTRIES),"发布清单"],
 ["准入发布",('=COUNTIF(\'条目逐项判定\'!AE4:AE21,"准入发布")',ADMITTED_TOTAL),"六门槛全通过"],
 ["暂缓发布",('=COUNTIF(\'条目逐项判定\'!AE4:AE21,"暂缓发布")',BLOCKED_TOTAL),"任一门门槛未通过"],
 ["门槛判定项",("=B12*6",GATE_EVALUATIONS),"18条×6门槛"],
 ["门槛通过数",("=SUM('条目逐项判定'!AD4:AD21)",TOTAL_PASS),"逐项判定合计"],
 ["门槛未通过数",("=B15-B16",TOTAL_FAIL),"判定项-通过数"],
 ["第一波5%条目",('=COUNTIF(\'条目逐项判定\'!AG4:AG21,"第一波5%")',WAVE_CNT["第一波5%"]),"灰度批次"],
 ["第二波30%条目",('=COUNTIF(\'条目逐项判定\'!AG4:AG21,"第二波30%")',WAVE_CNT["第二波30%"]),"灰度批次"],
 ["第三波100%条目",('=COUNTIF(\'条目逐项判定\'!AG4:AG21,"第三波100%")',WAVE_CNT["第三波100%"]),"灰度批次"],
 ["灰度准入合计",("=SUM(B18:B20)",ADMITTED_TOTAL),"三波合计"],
 ["日均咨询总量",("=SUM('条目逐项判定'!F4:F21)",TOTAL_VOL),"18条合计"],
 ["准入条目日均量",('=SUMIF(\'条目逐项判定\'!AE4:AE21,"准入发布",\'条目逐项判定\'!F4:F21)',ADMITTED_VOL),"准入条目合计"],
 ["暂缓条目日均量",('=SUMIF(\'条目逐项判定\'!AE4:AE21,"暂缓发布",\'条目逐项判定\'!F4:F21)',BLOCKED_VOL),"暂缓条目合计"],
 ["首日预计触达量",("=SUM('条目逐项判定'!AI4:AI21)",TOTAL_FIRST_EXPOSURE),"按批次流量比例折算"],
 ["计划目标渠道单元",("=SUM('条目逐项判定'!W4:W21)",CHANNEL_TARGET_TOTAL),"18条×渠道目标"],
 ["准入后有效渠道单元",("=SUM('渠道生效范围'!I4:I93)",CHANNEL_EFFECTIVE_TOTAL),"准入且目标覆盖"],
 ["暂缓目标渠道单元",('=COUNTIFS(\'渠道生效范围\'!B4:B93,"暂缓发布",\'渠道生效范围\'!F4:F93,1)',CHANNEL_DEFERRED_TOTAL),"暂缓且目标覆盖"],
 ["发布后预计生效渠道单元",("=SUM('渠道生效范围'!O4:O93)",CHANNEL_FINAL_LIVE_TOTAL),"准入按目标、暂缓按现状"],
 ["延迟新增渠道单元",("=SUM('渠道生效范围'!P4:P93)",CHANNEL_DEFERRED_ADDITION_TOTAL),"暂缓且当前未覆盖的新增目标"],
 ["变更日志完整条目",("=COUNTIF('条目逐项判定'!Q4:Q21,8)",CHANGE_COMPLETE_CNT),"8字段完整"],
 ["回滚包就绪条目",('=COUNTIF(\'条目逐项判定\'!R4:R21,"是")',ROLLBACK_READY_CNT),"回滚预案"],
 ["回滚演练通过条目",('=COUNTIF(\'条目逐项判定\'!S4:S21,"是")',ROLLBACK_DRILL_CNT),"回滚预案"],
 ["首日触达覆盖率",("=B25/B23",TOTAL_FIRST_EXPOSURE/ADMITTED_VOL),"首日预计触达量/准入日均量"],
]
for i,row in enumerate(overview,12):
    for j,v in enumerate(row,1): put(ws,i,j,v,fmt=PCT6 if i==34 and j==2 else INT if j==2 else None)
put(ws,37,1,"口径说明",bold=True); put(ws,37,2,"本题无资金结算字段；金额勾稽差按空集为0。所有比例输出为0.000000%。")
autowidth(ws,[28,32,62]); wrap_all(ws,1)

ws=wb.create_sheet("条目逐项判定")
headers=["条目ID","标题","变更类型","影响等级","敏感标记","日均咨询量","责任团队","证据有效数","证据应备数","负责人审批","模板缺失数","Lint错误数","合规阻断数","红线命中数","测试通过数","测试总数","变更日志已填字段","回滚包就绪","回滚演练通过","西语审核状态","西语严重不一致数","西语审校签署","目标渠道数","G1事实依据","G2模板质量","G3合规红线","G4测试验收","G5变更回滚","G6西语审核","通过门槛数","准入结论","风险分","灰度批次","批次流量比例","首日预计触达量","发布动作","主责岗位","批次启动日","观察截止日","目标APP","目标小程序","目标Web","目标热线","目标西语","当前APP","当前小程序","当前Web","当前热线","当前西语"]
ws.cell(1,1,f"{ENTITY} · 18条知识条目六门槛逐项判定").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,e in enumerate(ENTRIES,4):
    pass_text={gid:"通过" if e["gates"][gid] else "未通过" for gid,_n,_d in GATES}
    vals=[e["id"],e["title"],e["change_type"],e["impact"],e["sensitive"],e["daily_volume"],e["team"],
      e["evidence_valid"],e["evidence_required"],e["owner_approved"],e["template_missing"],e["lint_errors"],e["compliance_blockers"],e["redline_hits"],e["test_pass"],e["test_total"],e["change_fields"],e["rollback_ready"],e["rollback_drill"],e["es_status"],e["es_mismatch"],e["es_signed"],
      (f'=SUM(AN{row}:AR{row})',e["target_channel_count"]),
      (f'=IF(AND(H{row}=I{row},J{row}="是"),"通过","未通过")',pass_text["G1"]),
      (f'=IF(AND(K{row}=0,L{row}=0),"通过","未通过")',pass_text["G2"]),
      (f'=IF(AND(M{row}=0,N{row}=0),"通过","未通过")',pass_text["G3"]),
      (f'=IF(AND(O{row}=P{row},P{row}=\'发布结论总览\'!$B$8),"通过","未通过")',pass_text["G4"]),
      (f'=IF(AND(Q{row}=\'发布结论总览\'!$B$7,R{row}="是",S{row}="是"),"通过","未通过")',pass_text["G5"]),
      (f'=IF(AND(T{row}="通过",U{row}=0,V{row}="是"),"通过","未通过")',pass_text["G6"]),
      (f'=COUNTIF(X{row}:AC{row},"通过")',e["pass_count"]),
      (f'=IF(AD{row}=6,"准入发布","暂缓发布")',e["admission"]),
      (f'=IF(D{row}="高",2,IF(D{row}="中",1,0))+IF(E{row}="是",2,0)+IF(F{row}>=10000,2,IF(F{row}>=4000,1,0))+IF(C{row}="废止",2,IF(C{row}="新增",1,0))+IF(W{row}>=4,1,0)',e["risk_score"]),
      (f'=IF(AE{row}="暂缓发布","暂缓发布",IF(AF{row}<=2,"第一波5%",IF(AF{row}<=5,"第二波30%","第三波100%")))',e["wave"]),
      (f'=IF(AG{row}="第一波5%",0.05,IF(AG{row}="第二波30%",0.3,IF(AG{row}="第三波100%",1,0)))',float(e["wave_rate"])),
      (f'=ROUND(F{row}*AH{row},0)',e["first_exposure"]),
      (f'=IF(AE{row}="暂缓发布","暂缓变更",IF(C{row}="新增","新增生效",IF(C{row}="修订","更新生效","停用下线")))',e["action"]),
      (f'=IF(AE{row}="暂缓发布","知识库管理员",IF(C{row}="新增","客服知识运营",IF(C{row}="修订","知识库管理员","客服运营经理")))',e["publish_owner"]),
      (f'=IF(AG{row}="暂缓发布","待定",\'发布结论总览\'!$B$4+IF(AG{row}="第一波5%",0,IF(AG{row}="第二波30%",1,2)))',to_excel(e["wave_start"]) if e["wave_start"] else "待定"),
      (f'=IF(AG{row}="暂缓发布","待定",\'发布结论总览\'!$B$4+IF(AG{row}="第一波5%",1,IF(AG{row}="第二波30%",2,6)))',to_excel(e["obs_due"]) if e["obs_due"] else "待定"),
      int("APP" in e["target"]),int("MINI" in e["target"]),int("WEB" in e["target"]),int("HOTLINE" in e["target"]),int("ES" in e["target"]),
      int("APP" in e["current"]),int("MINI" in e["current"]),int("WEB" in e["current"]),int("HOTLINE" in e["current"]),int("ES" in e["current"])]
    fmts={6:INT,8:INT,9:INT,11:INT,12:INT,13:INT,14:INT,15:INT,16:INT,17:INT,21:INT,23:INT,30:INT,32:INT,34:PCT6,35:INT,38:"yyyy-mm-dd",39:"yyyy-mm-dd",40:INT,41:INT,42:INT,43:INT,44:INT,45:INT,46:INT,47:INT,48:INT,49:INT}
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=fmts.get(j))
autowidth(ws,[12,34,10,10,10,12,16,10,10,10,10,10,10,10,10,10,12,10,10,14,12,10,10,12,12,12,12,12,12,10,12,10,14,12,14,14,14,14,14,10,10,10,10,10,10,10,10,10,10]); wrap_all(ws,1); ws.freeze_panes="A4"

ws=wb.create_sheet("质量门槛复算")
qh=["门槛","名称","通过数","未通过数","通过率","未通过条目","证据来源","补正要求"]
ws.cell(1,1,f"{ENTITY} · 六项准入门槛复算").font=TF; ws.merge_cells("A1:H1")
for j,h in enumerate(qh,1): put(ws,3,j,h,bold=True,fill=HDR)
gate_col={"G1":"X","G2":"Y","G3":"Z","G4":"AA","G5":"AB","G6":"AC"}
gate_fail_ids={gid:"、".join(e["id"] for e in ENTRIES if not e["gates"][gid]) or "无" for gid,_n,_d in GATES}
gate_source={"G1":"附件03证据字段","G2":"附件03模板字段","G3":"附件03合规字段","G4":"附件03测试字段","G5":"附件05变更回滚台账","G6":"附件03西语审核字段"}
gate_fix={"G1":"补齐有效证据并取得负责人审批","G2":"补齐模板必填字段并清零Lint错误","G3":"解除合规阻断并清除红线表述","G4":"修复失败用例并重新跑通10条测试","G5":"补齐8项变更字段、回滚包和演练","G6":"完成西语复核、消除严重不一致并签署"}
for row,(gid,name,desc) in enumerate(GATES,4):
    vals=[gid,name,(f'=COUNTIF(\'条目逐项判定\'!${gate_col[gid]}$4:${gate_col[gid]}$21,"通过")',GATE_PASS[gid]),(f'=18-C{row}',GATE_FAIL[gid]),(f'=C{row}/18',GATE_PASS[gid]/18),gate_fail_ids[gid],gate_source[gid],gate_fix[gid]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==5 else INT if j in (3,4) else None)
put(ws,11,1,"合计",bold=True); put(ws,11,2,"六项门槛",bold=True)
put(ws,11,3,("=SUM(C4:C9)",TOTAL_PASS),fmt=INT,bold=True); put(ws,11,4,("=SUM(D4:D9)",TOTAL_FAIL),fmt=INT,bold=True); put(ws,11,5,("=C11/108",TOTAL_PASS/GATE_EVALUATIONS),fmt=PCT6,bold=True)
ratio_values=[GATE_PASS[x[0]]/18 for x in GATES]
ratio_mean=sum(ratio_values)/len(ratio_values)
ratio_stdev=(sum((x-ratio_mean)**2 for x in ratio_values)/(len(ratio_values)-1))**0.5
put(ws,13,1,"门槛通过率样本标准差",bold=True); put(ws,13,2,("=_xlfn.STDEV.S(E4:E9)",ratio_stdev),fmt=PCT6)
put(ws,15,1,"通过门槛数分布",bold=True); ws.merge_cells("A15:D15")
for j,h in enumerate(["通过门槛数","条目数","占比","说明"],1): put(ws,16,j,h,bold=True,fill=HDR)
for row,pc in enumerate([6,5,4,3],17):
    put(ws,row,1,pc,fmt=INT); put(ws,row,2,(f'=COUNTIF(\'条目逐项判定\'!$AD$4:$AD$21,{pc})',PASS_COUNT_DIST[pc]),fmt=INT); put(ws,row,3,(f'=B{row}/18',PASS_COUNT_DIST[pc]/18),fmt=PCT6); put(ws,row,4,"互斥分布")
put(ws,21,1,"合计",bold=True); put(ws,21,2,("=SUM(B17:B20)",TOTAL_ENTRIES),fmt=INT,bold=True); put(ws,21,3,("=SUM(C17:C20)",1.0),fmt=PCT6,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,23,j,h,bold=True,fill=HDR)
qchecks=[
 ("门槛判定项","=18*6",GATE_EVALUATIONS,"=C11+D11",GATE_EVALUATIONS,"通过+未通过=108"),
 ("通过数交叉","=C11",TOTAL_PASS,"=SUM('条目逐项判定'!AD4:AD21)",TOTAL_PASS,"门槛汇总=逐条合计"),
 ("通过率复算","=C11/108",TOTAL_PASS/GATE_EVALUATIONS,"=100/108",TOTAL_PASS/GATE_EVALUATIONS,"百分比按6位小数"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(qchecks,24):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=PCT6 if "率" in name else INT); put(ws,row,3,(rf,rv),fmt=PCT6 if "率" in name else INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},6)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.000001,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[14,28,12,12,14,34,34,66]); wrap_all(ws,1)

ws=wb.create_sheet("灰度分批编排")
wh=["批次","编排规则","流量比例","条目数","条目ID","日均咨询量","首日预计触达量","启动日","观察截止日","退出标准"]
ws.cell(1,1,f"{ENTITY} · 灰度分批编排").font=TF; ws.merge_cells("A1:J1")
for j,h in enumerate(wh,1): put(ws,3,j,h,bold=True,fill=HDR)
wave_rule={"第一波5%":"准入且风险分≤2","第二波30%":"准入且风险分3~5","第三波100%":"准入且风险分≥6","暂缓发布":"任一门门槛未通过"}
wave_exit={"第一波5%":"24小时内错误答案率不高于基线且无合规告警","第二波30%":"24小时内升级率不高于基线且无回滚触发","第三波100%":"观察关闭前无未处置告警","暂缓发布":"修复后进入下一月度版本"}
for row,w in enumerate(WAVE_ORDER,4):
    if w in RELEASE_WAVES:
        start_val=(f"='发布结论总览'!$B$4+{WAVE_OFFSET[w]}",to_excel(WAVE1_START+timedelta(days=WAVE_OFFSET[w])))
        due_val=(f"='发布结论总览'!$B$4+{WAVE_DUE_OFFSET[w]}",to_excel(WAVE1_START+timedelta(days=WAVE_DUE_OFFSET[w])))
    else:
        start_val="待定"; due_val="待定"
    vals=[w,wave_rule[w],float(WAVE_RATE[w]),(f'=COUNTIF(\'条目逐项判定\'!$AG$4:$AG$21,"{w}")',WAVE_CNT[w]),WAVE_IDS[w],
          (f'=SUMIF(\'条目逐项判定\'!$AG$4:$AG$21,"{w}",\'条目逐项判定\'!$F$4:$F$21)',WAVE_VOL[w]),
          (f'=SUMIF(\'条目逐项判定\'!$AG$4:$AG$21,"{w}",\'条目逐项判定\'!$AI$4:$AI$21)',WAVE_EXPOSURE[w]),start_val,due_val,wave_exit[w]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j in (4,6,7) else "yyyy-mm-dd" if j in (8,9) else None)
put(ws,9,1,"合计",bold=True); put(ws,9,4,("=SUM(D4:D7)",TOTAL_ENTRIES),fmt=INT,bold=True); put(ws,9,6,("=SUM(F4:F7)",TOTAL_VOL),fmt=INT,bold=True); put(ws,9,7,("=SUM(G4:G7)",TOTAL_FIRST_EXPOSURE),fmt=INT,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,12,j,h,bold=True,fill=HDR)
wchecks=[
 ("准入批次条目闭合","=SUM(D4:D6)",ADMITTED_TOTAL,'=COUNTIF(\'条目逐项判定\'!AE4:AE21,"准入发布")',ADMITTED_TOTAL,"三波条目=准入发布条目"),
 ("准入流量闭合","=SUM(F4:F6)",ADMITTED_VOL,'=SUMIF(\'条目逐项判定\'!AE4:AE21,"准入发布",\'条目逐项判定\'!F4:F21)',ADMITTED_VOL,"三波日均量=准入日均量"),
 ("总咨询量闭合","=F9",TOTAL_VOL,"=SUM('条目逐项判定'!F4:F21)",TOTAL_VOL,"批次表=逐条明细"),
 ("触达量闭合","=SUM(G4:G6)",TOTAL_FIRST_EXPOSURE,"=SUM('条目逐项判定'!AI4:AI21)",TOTAL_FIRST_EXPOSURE,"三波触达=逐条触达"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(wchecks,13):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
put(ws,18,1,"准入条目批次占比",bold=True); put(ws,18,2,"占全部条目",bold=True); put(ws,18,3,"占准入条目",bold=True)
for row,w in enumerate(RELEASE_WAVES,19):
    put(ws,row,1,w); put(ws,row,2,(f'=D{row-15}/$D$9',WAVE_CNT[w]/TOTAL_ENTRIES),fmt=PCT6); put(ws,row,3,(f'=D{row-15}/SUM($D$4:$D$6)',WAVE_CNT[w]/ADMITTED_TOTAL),fmt=PCT6)
autowidth(ws,[16,28,14,12,54,14,16,14,14,62]); wrap_all(ws,1)

ws=wb.create_sheet("变更日志核验")
chh=["条目ID","变更类型","应填字段数","已填字段数","缺失字段数","字段完成率","回滚包就绪","回滚演练通过","变更回滚门槛","准入结论","版本处置"]
ws.cell(1,1,f"{ENTITY} · 变更日志逐项核验").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(chh))
for j,h in enumerate(chh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,e in enumerate(ENTRIES):
    row=idx+4; src=idx+4
    g5text="通过" if e["gates"]["G5"] else "未通过"
    vals=[(f"='条目逐项判定'!A{src}",e["id"]),(f"='条目逐项判定'!C{src}",e["change_type"]),
          (f"='发布结论总览'!$B$7",CHANGE_FIELDS_REQUIRED),(f"='条目逐项判定'!Q{src}",e["change_fields"]),
          (f'=C{row}-D{row}',CHANGE_FIELDS_REQUIRED-e["change_fields"]),(f'=D{row}/C{row}',e["change_fields"]/CHANGE_FIELDS_REQUIRED),
          (f"='条目逐项判定'!R{src}",e["rollback_ready"]),(f"='条目逐项判定'!S{src}",e["rollback_drill"]),
          (f'=IF(AND(D{row}=C{row},G{row}="是",H{row}="是"),"通过","未通过")',g5text),
          (f"='条目逐项判定'!AE{src}",e["admission"]),(f'=IF(J{row}="准入发布","纳入版本","暂缓修正")',"纳入版本" if e["admitted"] else "暂缓修正")]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==6 else INT if j in (3,4,5) else None)
put(ws,24,1,"变更类型分布",bold=True); ws.merge_cells("A24:E24")
for j,h in enumerate(["变更类型","条目数","占比","条目ID","说明"],1): put(ws,25,j,h,bold=True,fill=HDR)
for row,c in enumerate(CHANGE_ORDER,26):
    put(ws,row,1,c); put(ws,row,2,(f'=COUNTIF($B$4:$B$21,"{c}")',CHANGE_CNT[c]),fmt=INT); put(ws,row,3,(f'=B{row}/18',CHANGE_CNT[c]/18),fmt=PCT6); put(ws,row,4,CHANGE_IDS[c]); put(ws,row,5,"互斥分类")
put(ws,29,1,"合计",bold=True); put(ws,29,2,("=SUM(B26:B28)",TOTAL_ENTRIES),fmt=INT,bold=True); put(ws,29,3,("=SUM(C26:C28)",1.0),fmt=PCT6,bold=True)
for j,h in enumerate(["指标","数值","补充口径"],1): put(ws,32,j,h,bold=True,fill=HDR)
change_metrics=[
 ("变更日志字段已填合计",("=SUM(D4:D21)",CHANGE_FIELDS_TOTAL),INT,f"容量{TOTAL_ENTRIES}×{CHANGE_FIELDS_REQUIRED}={CHANGE_FIELDS_CAPACITY}"),
 ("变更日志字段容量",("=SUM(C4:C21)",CHANGE_FIELDS_CAPACITY),INT,"8字段×18条"),
 ("字段完成率",("=B33/B34",CHANGE_FIELDS_TOTAL/CHANGE_FIELDS_CAPACITY),PCT6,"已填/容量"),
 ("变更回滚门槛通过",('=COUNTIF(I4:I21,"通过")',GATE_PASS["G5"]),INT,"8字段完整+回滚包+演练"),
 ("变更回滚门槛未通过",('=COUNTIF(I4:I21,"未通过")',GATE_FAIL["G5"]),INT,"未通过条目："+gate_fail_ids["G5"]),
]
for row,(name,val,fmt,note) in enumerate(change_metrics,33):
    put(ws,row,1,name); put(ws,row,2,val,fmt=fmt); put(ws,row,3,note)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,40,j,h,bold=True,fill=HDR)
cchecks=[
 ("字段闭合","=B33",CHANGE_FIELDS_TOTAL,"=SUM(D4:D21)",CHANGE_FIELDS_TOTAL,"已填合计=逐条合计"),
 ("容量闭合","=B34",CHANGE_FIELDS_CAPACITY,"=18*8",CHANGE_FIELDS_CAPACITY,"18条×8字段"),
 ("类型闭合","=B29",TOTAL_ENTRIES,"=COUNTA(A4:A21)",TOTAL_ENTRIES,"新增+修订+废止=18"),
 ("门槛闭合","=B36+B37",TOTAL_ENTRIES,"=COUNTA(I4:I21)",TOTAL_ENTRIES,"通过+未通过=18"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(cchecks,41):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,12,12,12,12,14,12,14,14,12,14]); wrap_all(ws,1)

ws=wb.create_sheet("回滚预案核验")
rh=["条目ID","准入结论","影响等级","变更类型","回滚包就绪","回滚演练通过","预案判定","RTO分钟","回滚主责","触发口径","证据位置"]
ws.cell(1,1,f"{ENTITY} · 回滚预案逐项核验").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(rh))
for j,h in enumerate(rh,1): put(ws,3,j,h,bold=True,fill=HDR)
rollback_trigger={"高":"合规告警或错误答案率超过基线即触发","中":"错误答案率或升级率连续2小时超过基线","低":"错误答案率连续4小时超过基线"}
for idx,e in enumerate(ENTRIES):
    row=idx+4; src=idx+4
    ready_both=e["rollback_ready"]=="是" and e["rollback_drill"]=="是"
    vals=[(f"='条目逐项判定'!A{src}",e["id"]),(f"='条目逐项判定'!AE{src}",e["admission"]),(f"='条目逐项判定'!D{src}",e["impact"]),(f"='条目逐项判定'!C{src}",e["change_type"]),
          (f"='条目逐项判定'!R{src}",e["rollback_ready"]),(f"='条目逐项判定'!S{src}",e["rollback_drill"]),
          (f'=IF(AND(E{row}="是",F{row}="是"),"通过","未通过")',"通过" if ready_both else "未通过"),
          (f'=IF(C{row}="高",30,IF(C{row}="中",60,120))',RTO_BY_IMPACT[e["impact"]]),
          (f'=IF(C{row}="高","合规专员",IF(D{row}="废止","客服运营经理","知识库管理员"))',"合规专员" if e["impact"]=="高" else "客服运营经理" if e["change_type"]=="废止" else "知识库管理员"),
          rollback_trigger[e["impact"]],f"release/{VERSION}/{e['id']}/rollback"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j==8 else None)
put(ws,24,1,"回滚指标汇总",bold=True); ws.merge_cells("A24:D24")
for j,h in enumerate(["指标","数值","补充口径"],1): put(ws,25,j,h,bold=True,fill=HDR)
rollback_metrics=[
 ("回滚包就绪",('=COUNTIF(E4:E21,"是")',ROLLBACK_READY_CNT),INT,"KB-016未就绪"),
 ("回滚演练通过",('=COUNTIF(F4:F21,"是")',ROLLBACK_DRILL_CNT),INT,"KB-007、KB-016未通过"),
 ("包与演练双通过",('=COUNTIFS(E4:E21,"是",F4:F21,"是")',ROLLBACK_BOTH_CNT),INT,"任一项缺失即未通过"),
 ("预案判定通过",('=COUNTIF(G4:G21,"通过")',ROLLBACK_BOTH_CNT),INT,"双通过口径"),
 ("RTO合计",("=SUM(H4:H21)",RTO_TOTAL),INT,"分钟"),
 ("RTO均值",("=AVERAGE(H4:H21)",RTO_AVG),NUM2,"分钟"),
]
for row,(name,val,fmt,note) in enumerate(rollback_metrics,26):
    put(ws,row,1,name); put(ws,row,2,val,fmt=fmt); put(ws,row,3,note)
put(ws,34,1,"影响等级分布",bold=True); ws.merge_cells("A34:D34")
for j,h in enumerate(["影响等级","条目数","RTO分钟","占比"],1): put(ws,35,j,h,bold=True,fill=HDR)
for row,impact in enumerate(["高","中","低"],36):
    put(ws,row,1,impact); put(ws,row,2,(f'=COUNTIF($C$4:$C$21,"{impact}")',IMPACT_CNT[impact]),fmt=INT); put(ws,row,3,RTO_BY_IMPACT[impact],fmt=INT); put(ws,row,4,(f'=B{row}/18',IMPACT_CNT[impact]/18),fmt=PCT6)
put(ws,39,1,"合计",bold=True); put(ws,39,2,("=SUM(B36:B38)",TOTAL_ENTRIES),fmt=INT,bold=True); put(ws,39,4,("=SUM(D36:D38)",1.0),fmt=PCT6,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,41,j,h,bold=True,fill=HDR)
rchecks=[
 ("回滚包状态闭合",'=COUNTIF(E4:E21,"是")+COUNTIF(E4:E21,"否")',TOTAL_ENTRIES,"=COUNTA(A4:A21)",TOTAL_ENTRIES,"就绪+未就绪=18"),
 ("演练状态闭合",'=COUNTIF(F4:F21,"是")+COUNTIF(F4:F21,"否")',TOTAL_ENTRIES,"=COUNTA(A4:A21)",TOTAL_ENTRIES,"通过+未通过=18"),
 ("预案判定闭合",'=COUNTIF(G4:G21,"通过")+COUNTIF(G4:G21,"未通过")',TOTAL_ENTRIES,"=COUNTA(G4:G21)",TOTAL_ENTRIES,"判定互斥"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(rchecks,42):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,12,10,10,12,14,12,12,16,54,58]); wrap_all(ws,1)

ws=wb.create_sheet("渠道生效范围")
kh=["条目ID","准入结论","灰度批次","渠道","当前覆盖","目标覆盖","范围变化","发布决策","有效目标单元","暂缓目标单元","持续生效单元","新增生效单元","计划移除单元","不覆盖单元","发布后预计生效单元","延迟新增单元","暂缓持续单元"]
ws.cell(1,1,f"{ENTITY} · 条目×渠道生效范围核验").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(kh))
for j,h in enumerate(kh,1): put(ws,3,j,h,bold=True,fill=HDR)
rownum=4
for eidx,e in enumerate(ENTRIES):
    src=eidx+4
    for key in CH_KEYS:
        x=CHANNEL_CELLS[(rownum-4)]
        vals=[(f"='条目逐项判定'!A{src}",e["id"]),(f"='条目逐项判定'!AE{src}",e["admission"]),(f"='条目逐项判定'!AG{src}",e["wave"]),CH_NAME[key],x["current"],x["target"],
          (f'=IF(AND(E{rownum}=1,F{rownum}=1),"持续生效",IF(AND(E{rownum}=0,F{rownum}=1),"新增生效",IF(AND(E{rownum}=1,F{rownum}=0),"计划移除","不覆盖")))',x["category"]),
          (f'=IF(F{rownum}=1,IF(B{rownum}="准入发布","按计划生效",IF(E{rownum}=1,"维持当前生效","暂缓新增生效")),IF(E{rownum}=1,IF(B{rownum}="准入发布","不生效/移除","暂缓移除，维持当前"),"无渠道动作"))',x["decision"]),
          (f'=IF(AND(B{rownum}="准入发布",F{rownum}=1),1,0)',x["effective"]),
          (f'=IF(AND(B{rownum}="暂缓发布",F{rownum}=1),1,0)',x["deferred"]),
          (f'=IF(AND(E{rownum}=1,F{rownum}=1),1,0)',x["continued"]),
          (f'=IF(AND(E{rownum}=0,F{rownum}=1),1,0)',x["addition"]),
          (f'=IF(AND(E{rownum}=1,F{rownum}=0),1,0)',x["removal"]),
          (f'=IF(AND(E{rownum}=0,F{rownum}=0),1,0)',x["noncoverage"]),
          (f'=IF(B{rownum}="准入发布",F{rownum},E{rownum})',x["final_live"]),
          (f'=IF(AND(B{rownum}="暂缓发布",E{rownum}=0,F{rownum}=1),1,0)',x["deferred_addition"]),
          (f'=IF(AND(B{rownum}="暂缓发布",E{rownum}=1,F{rownum}=1),1,0)',x["blocked_continued"])]
        for j,v in enumerate(vals,1): put(ws,rownum,j,v,fmt=INT if j in (5,6,9,10,11,12,13,14,15,16,17) else None)
        rownum+=1
put(ws,96,1,"按渠道汇总",bold=True); ws.merge_cells("A96:Q96")
sh=["渠道","当前覆盖","目标覆盖","持续生效","新增生效","计划移除","有效目标","暂缓目标","不覆盖","预计生效","延迟新增","暂缓持续"]
for j,h in enumerate(sh,1): put(ws,97,j,h,bold=True,fill=HDR)
for row,(key,display) in enumerate(CHANNELS,98):
    st=CHANNEL_STATS[key]
    vals=[display,
      (f'=SUMIF($D$4:$D$93,"{display}",$E$4:$E$93)',st["current"]),
      (f'=SUMIF($D$4:$D$93,"{display}",$F$4:$F$93)',st["target"]),
      (f'=SUMIF($D$4:$D$93,"{display}",$K$4:$K$93)',st["continued"]),
      (f'=SUMIF($D$4:$D$93,"{display}",$L$4:$L$93)',st["addition"]),
      (f'=SUMIF($D$4:$D$93,"{display}",$M$4:$M$93)',st["removal"]),
      (f'=SUMIF($D$4:$D$93,"{display}",$I$4:$I$93)',st["effective"]),
      (f'=SUMIF($D$4:$D$93,"{display}",$J$4:$J$93)',st["deferred"]),
      (f'=SUMIF($D$4:$D$93,"{display}",$N$4:$N$93)',st["noncoverage"]),
      (f'=SUMIF($D$4:$D$93,"{display}",$O$4:$O$93)',st["final_live"]),
      (f'=SUMIF($D$4:$D$93,"{display}",$P$4:$P$93)',st["deferred_addition"]),
      (f'=SUMIF($D$4:$D$93,"{display}",$Q$4:$Q$93)',st["blocked_continued"])]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j>1 else None)
put(ws,103,1,"合计",bold=True)
for col,val in [(2,CHANNEL_CURRENT_TOTAL),(3,CHANNEL_TARGET_TOTAL),(4,CHANNEL_CATEGORY_CNT["持续生效"]),(5,CHANNEL_CATEGORY_CNT["新增生效"]),(6,CHANNEL_CATEGORY_CNT["计划移除"]),(7,CHANNEL_EFFECTIVE_TOTAL),(8,CHANNEL_DEFERRED_TOTAL),(9,CHANNEL_CATEGORY_CNT["不覆盖"]),(10,CHANNEL_FINAL_LIVE_TOTAL),(11,CHANNEL_DEFERRED_ADDITION_TOTAL),(12,CHANNEL_BLOCKED_CONTINUED_TOTAL)]:
    L=get_column_letter(col); put(ws,103,col,(f"=SUM({L}98:{L}102)",val),fmt=INT,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,106,j,h,bold=True,fill=HDR)
chchecks=[
 ("渠道单元总数","=18*5",CHANNEL_TOTAL_CELLS,"=COUNTA(A4:A93)",CHANNEL_TOTAL_CELLS,"18条×5渠道=90"),
 ("目标单元闭合","=SUM(D98:D102)+SUM(E98:E102)",CHANNEL_TARGET_TOTAL,"=C103",CHANNEL_TARGET_TOTAL,"持续生效+新增生效=目标覆盖"),
 ("当前单元闭合","=SUM(D98:D102)+SUM(F98:F102)",CHANNEL_CURRENT_TOTAL,"=B103",CHANNEL_CURRENT_TOTAL,"持续生效+计划移除=当前覆盖"),
 ("有效与暂缓闭合","=G103+H103",CHANNEL_TARGET_TOTAL,"=C103",CHANNEL_TARGET_TOTAL,"有效目标+暂缓目标=计划目标"),
 ("发布后生效桥接",'=B103+COUNTIFS($B$4:$B$93,"准入发布",$E$4:$E$93,0,$F$4:$F$93,1)-COUNTIFS($B$4:$B$93,"准入发布",$E$4:$E$93,1,$F$4:$F$93,0)',CHANNEL_FINAL_LIVE_TOTAL,"=J103",CHANNEL_FINAL_LIVE_TOTAL,"当前+准入新增-准入移除=预计生效"),
 ("暂缓目标拆分","=K103+L103",CHANNEL_DEFERRED_TOTAL,"=H103",CHANNEL_DEFERRED_TOTAL,"延迟新增+暂缓持续=暂缓目标"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(chchecks,107):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
put(ws,113,1,"范围变化类别",bold=True); ws.merge_cells("A113:D113")
for j,h in enumerate(["类别","单元数","占比","说明"],1): put(ws,114,j,h,bold=True,fill=HDR)
for row,cat in enumerate(["持续生效","新增生效","计划移除","不覆盖"],115):
    put(ws,row,1,cat); put(ws,row,2,(f'=COUNTIF($G$4:$G$93,"{cat}")',CHANNEL_CATEGORY_CNT[cat]),fmt=INT); put(ws,row,3,(f'=B{row}/90',CHANNEL_CATEGORY_CNT[cat]/90),fmt=PCT6); put(ws,row,4,"互斥分类")
put(ws,119,1,"合计",bold=True); put(ws,119,2,("=SUM(B115:B118)",CHANNEL_TOTAL_CELLS),fmt=INT,bold=True); put(ws,119,3,("=SUM(C115:C118)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[12,12,14,22,10,10,14,18,12,12,12,12,12,12,14,12,12]); wrap_all(ws,1); ws.freeze_panes="A4"

ws=wb.create_sheet("核验说明")
ws.cell(1,1,f"{ENTITY} · 核验说明与源数据快照").font=TF; ws.merge_cells("A1:V1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("版本性质","月度例行版本；成熟市场常规量级；不是大促冻结期紧急热修，也不是拉美新市场首次发布"),
 ("准入优先级","六门槛逐项判定；任一未通过即暂缓，不用平均分替代"),
 ("风险分","影响、敏感、咨询量、变更类型、目标渠道广度五项加总"),
 ("灰度顺序","第一波5%→第二波30%→第三波100%；暂缓条目不执行新增、变更或移除，当前生效范围保持"),
 ("西语门槛","既有西语帮助中心镜像的例行同步审核；本题不涉及西语冷启动"),
 ("渠道口径","当前覆盖与目标覆盖形成持续生效、新增生效、计划移除、不覆盖四类互斥单元"),
 ("变更回滚","8字段完整、回滚包就绪、演练通过三者同时成立才通过G5"),
 ("统计精度","百分比格式0.000000%；数量计数闭合；本题无资金字段，金额勾稽差按空集为0"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(15,1,"条目质量输入快照（附件02/03/05合并只读镜像）").font=TF; ws.merge_cells("A15:V15")
snap_headers=["条目ID","标题","变更类型","影响等级","敏感标记","日均咨询量","责任团队","证据有效数","证据应备数","负责人审批","模板缺失数","Lint错误数","合规阻断数","红线命中数","测试通过数","测试总数","变更日志字段","回滚包","回滚演练","西语状态","西语严重不一致","西语签署"]
for j,h in enumerate(snap_headers,1): put(ws,16,j,h,bold=True,fill=HDR)
for row,e in enumerate(ENTRIES,17):
    vals=[e["id"],e["title"],e["change_type"],e["impact"],e["sensitive"],e["daily_volume"],e["team"],e["evidence_valid"],e["evidence_required"],e["owner_approved"],e["template_missing"],e["lint_errors"],e["compliance_blockers"],e["redline_hits"],e["test_pass"],e["test_total"],e["change_fields"],e["rollback_ready"],e["rollback_drill"],e["es_status"],e["es_mismatch"],e["es_signed"]]
    fmts={6:INT,8:INT,9:INT,11:INT,12:INT,13:INT,14:INT,15:INT,16:INT,17:INT,21:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(37,1,"渠道输入快照（附件04只读镜像）").font=TF; ws.merge_cells("A37:K37")
for j,h in enumerate(ch_headers,1): put(ws,38,j,h,bold=True,fill=HDR)
for row,rowvals in enumerate(ch_rows,39):
    for j,v in enumerate(rowvals,1): put(ws,row,j,v,fmt=INT if j>1 else None)
autowidth(ws,[24,38,14,14,14,14,16,14,14,14,14,14,14,14,14,14,14,12,12,14,16,12]); wrap_all(ws,1)

# Save and independent readback validation.
name="月度客服知识版本发布报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
# Recompute admission and waves from read-back fields.
detail=wv["条目逐项判定"]
for idx,e in enumerate(ENTRIES,4):
    pass_count=detail.cell(idx,30).value
    risk=detail.cell(idx,32).value
    expected_admission="准入发布" if pass_count==6 else "暂缓发布"
    expected_wave="暂缓发布" if pass_count<6 else "第一波5%" if risk<=2 else "第二波30%" if risk<=5 else "第三波100%"
    assert expected_admission == detail.cell(idx,31).value,(idx,expected_admission,detail.cell(idx,31).value)
    assert expected_wave == detail.cell(idx,33).value,(idx,expected_wave,detail.cell(idx,33).value)
assert sum(wv["质量门槛复算"].cell(r,3).value for r in range(4,10)) == TOTAL_PASS
assert all(wv["灰度分批编排"].cell(r,4).value == 0 for r in range(13,17))
assert all(wv["变更日志核验"].cell(r,4).value == 0 for r in range(41,45))
assert all(wv["回滚预案核验"].cell(r,4).value == 0 for r in range(42,45))
assert all(wv["渠道生效范围"].cell(r,4).value == 0 for r in range(107,113))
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
GATE_PCT={gid:pct6(D(GATE_PASS[gid])/D(TOTAL_ENTRIES)) for gid,_n,_d in GATES}
WAVE_PCT_TOTAL={w:pct6(D(WAVE_CNT[w])/D(TOTAL_ENTRIES)) for w in WAVE_ORDER}
WAVE_PCT_ADMITTED={w:pct6(D(WAVE_CNT[w])/D(ADMITTED_TOTAL)) for w in RELEASE_WAVES}
BLOCKED_DETAIL="；".join(f"{e['id']}未通过{'/'.join(e['failed_gates'])}" for e in ENTRIES if not e["admitted"])
TODAY=date.today().isoformat()

stats_core={
 "entry_total":TOTAL_ENTRIES,"gate_count":len(GATES),"gate_evaluations":GATE_EVALUATIONS,
 "gate_pass_total":TOTAL_PASS,"gate_fail_total":TOTAL_FAIL,
 "gate_pass_counts":GATE_PASS,"gate_fail_counts":GATE_FAIL,"gate_pass_pct6":GATE_PCT,
 "gate_fail_ids":{gid:"、".join(e["id"] for e in ENTRIES if not e["gates"][gid]) or "无" for gid,_n,_d in GATES},
 "pass_count_distribution":{str(k):PASS_COUNT_DIST[k] for k in sorted(PASS_COUNT_DIST,reverse=True)},
 "admitted_total":ADMITTED_TOTAL,"blocked_total":BLOCKED_TOTAL,"blocked_ids":[e["id"] for e in ENTRIES if not e["admitted"]],
 "wave_counts":{w:WAVE_CNT[w] for w in WAVE_ORDER},"wave_ids":{w:WAVE_IDS[w].split("、") if WAVE_IDS[w] else [] for w in WAVE_ORDER},
 "wave_pct_total":WAVE_PCT_TOTAL,"wave_pct_admitted":WAVE_PCT_ADMITTED,
 "daily_volume_total":TOTAL_VOL,"admitted_daily_volume":ADMITTED_VOL,"blocked_daily_volume":BLOCKED_VOL,
 "wave_daily_volume":WAVE_VOL,"wave_first_exposure":WAVE_EXPOSURE,"first_exposure_total":TOTAL_FIRST_EXPOSURE,
 "first_exposure_rate_pct6":pct6(D(TOTAL_FIRST_EXPOSURE)/D(ADMITTED_VOL)),
 "evidence_required_total":EVIDENCE_REQ_TOTAL,"evidence_valid_total":EVIDENCE_VALID_TOTAL,
 "evidence_valid_rate_pct6":pct6(D(EVIDENCE_VALID_TOTAL)/D(EVIDENCE_REQ_TOTAL)),
 "test_case_total":TEST_CASE_TOTAL,"test_pass_total":TEST_PASS_TOTAL,"test_pass_rate_pct6":pct6(D(TEST_PASS_TOTAL)/D(TEST_CASE_TOTAL)),
 "change_fields_capacity":CHANGE_FIELDS_CAPACITY,"change_fields_total":CHANGE_FIELDS_TOTAL,
 "change_field_completion_pct6":pct6(D(CHANGE_FIELDS_TOTAL)/D(CHANGE_FIELDS_CAPACITY)),
 "change_type_counts":{c:CHANGE_CNT[c] for c in CHANGE_ORDER},"change_type_ids":{c:CHANGE_IDS[c].split("、") if CHANGE_IDS[c] else [] for c in CHANGE_ORDER},
 "rollback_ready_count":ROLLBACK_READY_CNT,"rollback_drill_pass_count":ROLLBACK_DRILL_CNT,"rollback_both_count":ROLLBACK_BOTH_CNT,
 "impact_counts":dict(IMPACT_CNT),"rto_total_minutes":RTO_TOTAL,"rto_avg_minutes":RTO_AVG,
 "es_mismatch_total":ES_MISMATCH_TOTAL,
 "channel_cell_total":CHANNEL_TOTAL_CELLS,"channel_current_total":CHANNEL_CURRENT_TOTAL,"channel_target_total":CHANNEL_TARGET_TOTAL,
 "channel_effective_total":CHANNEL_EFFECTIVE_TOTAL,"channel_deferred_total":CHANNEL_DEFERRED_TOTAL,
 "channel_final_live_total":CHANNEL_FINAL_LIVE_TOTAL,"channel_deferred_addition_total":CHANNEL_DEFERRED_ADDITION_TOTAL,
 "channel_blocked_continued_total":CHANNEL_BLOCKED_CONTINUED_TOTAL,"channel_admitted_addition_total":CHANNEL_ADMITTED_ADDITION_TOTAL,
 "channel_admitted_removal_total":CHANNEL_ADMITTED_REMOVAL_TOTAL,
 "channel_category_counts":{c:CHANNEL_CATEGORY_CNT[c] for c in ["持续生效","新增生效","计划移除","不覆盖"]},
 "channel_category_pct6":{c:pct6(D(CHANNEL_CATEGORY_CNT[c])/D(CHANNEL_TOTAL_CELLS)) for c in ["持续生效","新增生效","计划移除","不覆盖"]},
 "channel_stats":{CH_NAME[k]:CHANNEL_STATS[k] for k in CH_KEYS},
}
CLOSURE_DIFFS={
 "wave_count":sum(WAVE_CNT.values())-TOTAL_ENTRIES,
 "gate_count":(TOTAL_PASS+TOTAL_FAIL)-GATE_EVALUATIONS,
 "gate_pass_cross":sum(GATE_PASS.values())-TOTAL_PASS,
 "pass_count_distribution":sum(PASS_COUNT_DIST.values())-TOTAL_ENTRIES,
 "volume_split":ADMITTED_VOL+BLOCKED_VOL-TOTAL_VOL,
 "wave_volume":sum(WAVE_VOL.values())-TOTAL_VOL,
 "wave_exposure":sum(WAVE_EXPOSURE.values())-TOTAL_FIRST_EXPOSURE,
 "change_type_count":sum(CHANGE_CNT.values())-TOTAL_ENTRIES,
 "channel_category_count":sum(CHANNEL_CATEGORY_CNT.values())-CHANNEL_TOTAL_CELLS,
 "channel_target_split":CHANNEL_EFFECTIVE_TOTAL+CHANNEL_DEFERRED_TOTAL-CHANNEL_TARGET_TOTAL,
 "channel_target_bridge":CHANNEL_CATEGORY_CNT["持续生效"]+CHANNEL_CATEGORY_CNT["新增生效"]-CHANNEL_TARGET_TOTAL,
 "channel_current_bridge":CHANNEL_CATEGORY_CNT["持续生效"]+CHANNEL_CATEGORY_CNT["计划移除"]-CHANNEL_CURRENT_TOTAL,
 "channel_blocked_target_split":CHANNEL_DEFERRED_ADDITION_TOTAL+CHANNEL_BLOCKED_CONTINUED_TOTAL-CHANNEL_DEFERRED_TOTAL,
 "channel_final_live_bridge":CHANNEL_CURRENT_TOTAL+CHANNEL_ADMITTED_ADDITION_TOTAL-CHANNEL_ADMITTED_REMOVAL_TOTAL-CHANNEL_FINAL_LIVE_TOTAL,
 "monetary_amounts":0.0,
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

skill_desc="客服知识与话术工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“商品、政策或高频问题变化”启动，编排原子Skill并交付“形成准确、可用、可追溯的客服知识”。"
roles="客服知识运营、知识库管理员、客服运营经理、客服知识主管、客服培训师"
ability_options="客服知识版本发布 ||| 准入与质量门槛判定 ||| 灰度发布编排 ||| 变更日志与回滚预案 ||| 渠道生效范围管理 ||| 西语审核门槛执行 [6/6]"

prompt=f"""你是{ENTITY}客服知识运营。{COMPANY}计划在2026-11-24启动{VERSION}月度例行客服知识版本发布。内容冻结时点为2026-11-20 18:00，对象是18条成熟市场常规量级知识条目。请输出《月度客服知识版本发布报告.xlsx》，供版本准入评审、灰度发布编排、渠道开关执行、变更追溯和回滚待命使用。

现提供：附件01发布任务书与准入规则；附件02知识条目发布清单；附件03质量证据与测试台账；附件04渠道现状与灰度矩阵；附件05变更日志与回滚台账。

请完成：①按G1事实与政策依据、G2模板质量、G3合规红线、G4测试验收、G5变更日志与回滚准备、G6西语审核，对18条知识条目逐项判定，共108项；任一门门槛未通过即暂缓发布，不得用平均分替代门槛；②复算证据、测试、合规、变更日志、回滚包和西语审校输入，定位KB级失败原因；③按附件01公式计算风险分：影响等级、敏感标记、日均咨询量、变更类型、目标渠道广度五项加总；准入条目按0~2分进第一波5%、3~5分进第二波30%、≥6分进第三波100%；④按条目×渠道复算当前覆盖、目标覆盖、持续生效、新增生效、计划移除、不覆盖，并将暂缓条目的新增目标渠道延迟、现有生效范围保持不动；⑤核验变更日志8字段、回滚包、回滚演练、RTO与触发口径；⑥输出总览、逐条判定、门槛复算、灰度分批、变更日志、回滚预案、渠道生效范围和核验说明，完成全部计数闭合。

注意：本题是月度例行版本发布，不是大促冻结期紧急热修，也不是拉美新市场首次发布；西语审核属于既有西语帮助中心镜像的例行同步门槛。所有百分比保留6位小数，计数必须闭合。18条×6门槛=108项、18条×5渠道=90个渠道单元，所有数字须可由附件01~05独立复算。"""

golden=f"""《月度客服知识版本发布报告》目标结论
（{ENTITY} · {VERSION} · 月度例行版本）

一、总体结论
18条知识条目完成6项准入门槛共108项判定，通过100项、未通过8项。准入发布14条、暂缓发布4条，准入率77.777778%、暂缓率22.222222%。准入条目进入三波灰度：第一波5%共3条（{WAVE_IDS["第一波5%"]}），第二波30%共5条（{WAVE_IDS["第二波30%"]}），第三波100%共6条（{WAVE_IDS["第三波100%"]}）；三波合计14条。暂缓条目为{BLOCKED_IDS}。

二、准入门槛复算
G1事实与政策依据通过17条，仅KB-012未通过；G2模板质量通过17条，仅KB-007未通过；G3合规红线通过17条，仅KB-016未通过；G4测试验收通过16条，KB-004/KB-012未通过；G5变更日志与回滚准备通过16条，KB-007/KB-016未通过；G6西语审核通过17条，仅KB-016未通过。六项通过率分别为94.444444%、94.444444%、94.444444%、88.888889%、88.888889%、94.444444%。通过门槛数分布为6项14条、5项1条、4项2条、3项1条。{BLOCKED_DETAIL}。

三、输入证据复核
证据应备63项、有效61项，完成率96.825397%；测试用例180条、通过176条，通过率97.777778%；变更日志字段容量144项、已填139项，完成率96.527778%；西语严重不一致共2处，集中在KB-016。回滚包就绪17条、演练通过16条、包与演练双通过16条。KB-004为9/10测试通过，KB-012为7/10测试通过且证据2/4；KB-007缺失2个模板字段并缺少通过演练；KB-016有1个合规阻断、1个红线命中、2处西语严重不一致，且变更日志只填5项。

四、灰度编排
18条日均咨询量合计113100，其中准入条目105000、暂缓条目8100。三波准入流量分别为6800、32700、65500；按5%/30%/100%折算的首日预计触达量为340、9810、65500，合计75650，占准入日均量72.047619%。第一波占准入条目21.428571%，第二波35.714286%，第三波42.857143%。风险分、批次、启动日和观察截止日必须逐条一致。

五、渠道生效范围
18条×5渠道共90个单元，其中持续生效44个、新增生效28个、计划移除5个、不覆盖13个，占比分别为48.888889%、31.111111%、5.555556%、14.444444%。计划目标覆盖72个单元；准入后有效目标56个，暂缓目标16个，两者合计72个。暂缓目标中有5个当前已生效并保持现状，11个为延迟新增。发布后预计生效61个单元，桥接为当前49+准入新增17-准入移除5。按渠道看，有效/暂缓目标为APP 12/4、小程序10/3、Web 12/2、热线11/4、西语镜像11/3；预计生效为APP 14、小程序11、Web 12、热线13、西语镜像11。KB-018为废止条目，目标范围为空，体现停用下线而非新增覆盖。

六、变更日志与回滚
变更类型为新增6条、修订11条、废止1条，合计18条。变更日志完整16条，KB-007缺2项、KB-016缺3项。回滚RTO按高/中/低影响分别为30/60/120分钟，合计1020分钟、均值56.67分钟。所有暂缓条目不执行新增、变更或移除，当前已生效渠道范围保持不动，修复后纳入下一月度版本；准入条目按批次观察，触发错误答案率、升级率或合规告警阈值时按条目回滚。

七、交付要求
交付物须保留18条逐条六门槛、风险分、灰度批次、首日触达、渠道单元、变更字段、回滚预案和源数据快照。校验表须闭合108项门槛、14+4=18条结论、3+5+6=14条灰度、90个渠道单元、56+16=72个目标单元、49+17-5=61个发布后预计生效单元、变更类型6+11+1=18条；所有勾稽差为0。"""

steps=[
 "锁定版本口径：确认KB-2026-11R为月度例行版本，冻结时点、三波启动日、观察关闭日、门槛和灰度规则均以附件01为准。",
 "逐项复算准入：逐条核对证据、模板、合规、测试、变更回滚和西语审核输入，形成18条×6门槛的108项判定并定位未通过门槛。",
 "计算发布资格：只有通过全部6项门槛的条目标记为准入发布；任一未通过即暂缓发布，并保留KB级补正原因。",
 "编排灰度批次：按影响等级、敏感标记、咨询量、变更类型和目标渠道广度计算风险分，再映射5%、30%、100%三波，复核流量与首日触达。",
 "核验渠道和回滚：按90个条目×渠道单元识别持续、新增、移除和不覆盖；暂缓条目的新增目标延迟、当前生效范围保持，并核对变更日志、回滚包、演练和RTO。",
 "编制报告并闭合：输出8张工作表，复核108项门槛、18条结论、14条准入、90个渠道单元、72个目标单元、变更类型和回滚指标，所有勾稽差为0。",
]

rubrics=[
 ["六门槛逐项判定完整且口径正确","18条均须完成G1~G6判定，共108项；通过100项、未通过8项；不得用总分、平均分或抽样替代逐条逐门槛判定","准入质量门槛是版本发布的硬门禁，逐项结果决定暂缓、补正和灰度资格","附件01准入门槛、附件03质量证据、交付物条目逐项判定/质量门槛复算","G1~G6通过数为17/17/17/16/16/17，合计100；判定项108，容差±0","允许调整列顺序，但每条、每门门槛、输入证据和结论必须可追溯","只给准入名单、不列六门槛，或把通过率平均后放行未达标条目——门槛核验失败"],
 ["证据、测试、合规与西语输入复算正确","证据应备63/有效61；测试176/180通过；变更日志139/144字段；西语严重不一致2处；不得漏掉负责人审批、审校签署等状态字段","多源输入决定门槛真伪，单看汇总表会掩盖KB-012证据不足和KB-016西语风险","附件03、附件05、交付物质量门槛复算/核验说明","证据有效率96.825397%、测试通过率97.777778%、字段完成率96.527778%，容差±0.000001个百分点","允许增加证据矩阵，但不得改变附件中的原始输入值和门槛公式","直接用条目数当证据数、忽略西语审校签署或把9/10测试当成通过——输入复算错误"],
 ["暂缓与准入判例定位正确","准入14条、暂缓4条；暂缓为KB-004、KB-007、KB-012、KB-016；KB-004/G4，KB-007/G2+G5，KB-012/G1+G4，KB-016/G3+G5+G6","发布资格是后续编排前置条件，错放或漏暂缓会把风险推入生产渠道","交付物条目逐项判定、发布结论总览","通过门槛数分布为6项14条、5项1条、4项2条、3项1条；准入率77.777778%，容差±0","允许按首要阻断项排序，但必须列全所有未通过门槛","只写材料不齐、不定位门槛，或把暂缓条目排入灰度——准入结论错误"],
 ["灰度风险分和分批编排正确","第一波5%为3条KB-009/KB-010/KB-014，第二波30%为5条KB-001/KB-013/KB-015/KB-017/KB-018，第三波100%为6条KB-002/KB-003/KB-005/KB-006/KB-008/KB-011","灰度编排必须同时尊重准入结果和风险分，不能用业务主观顺序替代公式","附件01灰度规则、交付物条目逐项判定/灰度分批编排","三波3/5/6合计14；风险分映射0~2、3~5、≥6，容差±0条","允许增加每条评分拆解列，但五项因子和阈值不得改变","把高风险条目放第一波、遗漏KB-018废止条目的发布动作或用渠道数单独决定批次——编排错误"],
 ["灰度流量与首日触达复算正确","日均咨询总量113100，准入105000、暂缓8100；三波流量6800/32700/65500；首日触达340/9810/65500，合计75650","流量折算是发布风险和观察资源安排的基础，必须按批次比例逐条计算","附件02发布清单、附件04灰度矩阵、交付物灰度分批编排","首日触达覆盖率72.047619%；第一波占准入条目21.428571%、第二波35.714286%、第三波42.857143%，容差±0.000001个百分点","允许用整数触达量展示，但必须使用ROUND_HALF_UP且分项合计闭合","直接把日均量当触达量、不乘批次比例或三波合计不等于75650——流量复算错误"],
 ["渠道生效范围管理正确","90个条目×渠道单元分为持续生效44、新增生效28、计划移除5、不覆盖13；目标覆盖72，准入后有效56、暂缓目标16；暂缓目标中持续5保持现状、延迟新增11；发布后预计生效61","渠道开关决定客户实际可见范围，暂缓条目的新增目标必须延迟但当前生效范围不得误关，废止条目不得被当成新增","附件04渠道矩阵、交付物渠道生效范围","渠道占比48.888889%/31.111111%/5.555556%/14.444444%；56+16=72；49+17-5=61，容差±0","允许输出长表或宽表，但条目×渠道单元、当前/目标/暂缓/预计生效状态必须闭合","把计划目标等同最终生效、把暂缓条目的当前生效范围误关、漏掉KB-018移除范围或渠道分类重叠——范围管理错误"],
 ["变更日志核验正确","新增6条、修订11条、废止1条；变更日志字段容量144、已填139；完整16条，KB-007缺2项、KB-016缺3项","变更日志是版本追溯和审计基础，缺字段会阻断G5并影响后续回滚定位","附件05变更日志台账、交付物变更日志核验","字段完成率96.527778%；类型计数6+11+1=18，容差±0","允许增加字段级明细，但8项必填字段和类型互斥口径不得改变","只统计条目不统计字段、把废止排除在变更日志外或漏算缺失字段——变更核验错误"],
 ["回滚预案与RTO核验正确","回滚包就绪17条、演练通过16条、双通过16条；KB-007演练未通过，KB-016包和演练均未通过；高/中/低RTO为30/60/120分钟","回滚预案是灰度发布的安全边界，只建包不演练不能视为可回滚","附件05回滚台账、交付物回滚预案核验","RTO合计1020分钟、均值56.67分钟；双通过16条，容差±0","允许补充触发阈值矩阵，但包就绪、演练通过、RTO三类信息必须保留","把回滚包存在等同于演练通过、未给高影响条目30分钟RTO或漏掉暂缓条目的回滚风险——预案核验失败"],
 ["统计闭合、舍入精度与交付物可审计性正确","108项门槛、18条结论、14条准入、90个渠道单元、72个目标单元、变更类型和流量均闭合；百分比6位小数；交付物真实公式和OOXML缓存一致","版本发布报告是执行凭证，计数不闭合或公式无缓存会导致审批和渠道执行不可复核","交付物8张工作表及各校验区","所有勾稽差为0；本题无资金结算字段，金额勾稽差按空集为0；准入率77.777778%、触达覆盖率72.047619%；公式缓存回读误差0","允许增加校验项，但不得改变分母、互斥分类或精度","用静态文本冒充公式、百分比只留2位、类别重叠或缓存缺失——可审计性失败"],
 ["月度发布治理洞察与执行建议（加分项）","提出至少1条基于实算结果的建议，如优先修复KB-016的合规/西语/变更三重阻断、单独复测KB-012召回流程、对第三波65500首日触达配置重点观察，或复盘11个延迟新增渠道单元","加分项考察把准入底稿转化为月度版本治理、观察资源配置和下轮修复优先级的能力","交付物发布结论总览、灰度分批编排、渠道生效范围","建议必须引用具体条目、数量、比例或触达量，不得为空泛表述","允许其他等价洞察，如按RTO分层值班或按渠道延迟量安排开关复核","只复述结论、无数据支撑，或建议绕过门槛直接上线——不构成加分"],
]

spec={
 "tid":TID,"s2":"客服知识与话术工作流","s3":"发布客服知识版本","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4,5],
 "qualification":"9年客服知识运营、知识库治理与全渠道发布经验，主导过成熟市场月度知识版本、灰度分批、渠道开关、变更日志和回滚预案建设；熟悉准入质量门槛、政策事实追溯、测试验收、合规红线、既有西语镜像审核、条目×渠道生效范围和RTO编排；能够把多源知识证据转化为可审计、可复算、可执行的版本发布报告。",
 "prompt":prompt,
 "attach_list":"附件01_发布任务书与准入规则.xlsx；附件02_知识条目发布清单.xlsx；附件03_质量证据与测试台账.xlsx；附件04_渠道现状与灰度矩阵.xlsx；附件05_变更日志与回滚台账.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为版本发布不是单表状态检查。附件01固化六门槛、风险分、灰度比例、回滚触发和渠道口径；附件02提供18条知识条目、变更类型、影响等级、咨询量和渠道计划；附件03提供证据、模板、合规、测试与西语审核输入；附件04提供条目×渠道现状/目标矩阵和灰度流量规则；附件05提供变更日志字段、回滚包、演练和证据位置。缺任一附件，准入门槛、灰度批次、渠道范围或回滚核验均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"月度客服知识版本发布报告.xlsx（deliverables/，8个工作表：发布结论总览/条目逐项判定/质量门槛复算/灰度分批编排/变更日志核验/回滚预案核验/渠道生效范围/核验说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出版本、门槛、灰度、渠道、变更和回滚核心结果；逐项判定保留18条×6门槛、风险分、批次、触达和动作；门槛复算闭合108项判定；灰度表核对三波条目、流量和观察窗口；变更表核对8字段和变更类型；回滚表核对包、演练、RTO和触发口径；渠道表逐单元核验90个条目×渠道范围；说明表保存源数据快照。该底稿是发布审批、渠道开关、观察排班和回滚执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"客服知识运营"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text=ability_options.replace("|||","\\|\\|\\|")
task_md=f'''---
title: 发布客服知识版本 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 发布客服知识版本 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 客服知识与话术工作流 |
| 三级Skill | 发布客服知识版本 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 客服知识库 {VERSION} 月度例行版本发布。对象为成熟市场常规量级18条知识条目。任务链路为六项准入质量门槛逐项判定→灰度分批编排→渠道生效范围管理→变更日志核验→回滚预案核验→发布报告闭合。

## 与同 s3 姊妹题区隔

- 本题是**月度例行灰度发布**。版本按正常月度日历推进，不启用冻结期例外。
- T2是大促期间政策错误紧急热修，核心是冻结期例外审批与热修准入。
- T3是拉美新市场知识库首次发布，核心是西语冷启动和新市场渠道扩张。
- 本题的西语审核是既有西语帮助中心镜像的例行同步门槛，不是西语冷启动。
- 本题不包含大促紧急审批链，也不把新市场首发渠道扩张作为判例。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一A契约；`ability_pick=[0,1,2,3,4,5]`。能力串保持原文后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 条目：18条；门槛：6项/条；判定项：{GATE_EVALUATIONS}项，通过{TOTAL_PASS}项、未通过{TOTAL_FAIL}项。
- 发布资格：准入{ADMITTED_TOTAL}条、暂缓{BLOCKED_TOTAL}条；暂缓={BLOCKED_IDS}。
- 门槛通过数：G1 {GATE_PASS["G1"]}、G2 {GATE_PASS["G2"]}、G3 {GATE_PASS["G3"]}、G4 {GATE_PASS["G4"]}、G5 {GATE_PASS["G5"]}、G6 {GATE_PASS["G6"]}。
- 灰度：第一波{WAVE_CNT["第一波5%"]}条、第二波{WAVE_CNT["第二波30%"]}条、第三波{WAVE_CNT["第三波100%"]}条；准入合计{ADMITTED_TOTAL}条。
- 流量：总日均{TOTAL_VOL}、准入{ADMITTED_VOL}、暂缓{BLOCKED_VOL}；首日预计触达{TOTAL_FIRST_EXPOSURE}。
- 渠道：90个单元=持续{CHANNEL_CATEGORY_CNT["持续生效"]}+新增{CHANNEL_CATEGORY_CNT["新增生效"]}+移除{CHANNEL_CATEGORY_CNT["计划移除"]}+不覆盖{CHANNEL_CATEGORY_CNT["不覆盖"]}；目标{CHANNEL_TARGET_TOTAL}=有效{CHANNEL_EFFECTIVE_TOTAL}+暂缓{CHANNEL_DEFERRED_TOTAL}；预计生效{CHANNEL_FINAL_LIVE_TOTAL}、延迟新增{CHANNEL_DEFERRED_ADDITION_TOTAL}。
- 变更：新增{CHANGE_CNT["新增"]}、修订{CHANGE_CNT["修订"]}、废止{CHANGE_CNT["废止"]}；日志字段{CHANGE_FIELDS_TOTAL}/{CHANGE_FIELDS_CAPACITY}。
- 回滚：包就绪{ROLLBACK_READY_CNT}、演练通过{ROLLBACK_DRILL_CNT}、双通过{ROLLBACK_BOTH_CNT}；RTO合计{RTO_TOTAL}分钟。
- 金额：本题无资金结算字段；金额勾稽差按空集为0。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_发布任务书与准入规则.xlsx、附件02_知识条目发布清单.xlsx、附件03_质量证据与测试台账.xlsx、附件04_渠道现状与灰度矩阵.xlsx、附件05_变更日志与回滚台账.xlsx
- `deliverables/`（1）：月度客服知识版本发布报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 发布客服知识版本 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 发布客服知识版本

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 客服知识与话术工作流 |
| 三级Skill | 发布客服知识版本 |
| 场景 | 月度例行版本发布：成熟市场常规量级、六项准入门槛、三波灰度、渠道范围、变更日志与回滚预案 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：客服知识版本发布、准入与质量门槛判定、灰度发布编排、变更日志与回滚预案、渠道生效范围管理、西语审核门槛执行。
- ability_pick=[0,1,2,3,4,5]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 版本：{VERSION}；冻结：2026-11-20 18:00；第一波：2026-11-24；观察关闭：2026-11-30。
- 对象：18条知识条目、18×6=108项门槛判定、18×5=90个条目×渠道单元。
- 准入：任一G1~G6未通过即暂缓发布。
- 灰度：风险分0~2进第一波5%，3~5进第二波30%，≥6进第三波100%。
- 西语：既有西语帮助中心镜像的例行审核，不是新市场冷启动。
- 回滚：变更日志8字段、回滚包、演练通过、RTO和触发口径同时核验。

## 与同 s3 题目的实质区隔

本题是成熟市场月度例行灰度发布。T2是大促紧急热修，核心是冻结期例外审批、热修准入和紧急回滚；T3是拉美新市场首次发布，核心是西语冷启动、多语言首发编排和新渠道扩张。本题不包含冻结期例外审批，也不把拉美首发作为场景；西语门槛仅用于既有镜像的例行同步。

## 关键数字（stats.json实算）

- 结论：准入{ADMITTED_TOTAL}、暂缓{BLOCKED_TOTAL}；合计{TOTAL_ENTRIES}，闭合差{CLOSURE_DIFFS["wave_count"]}。
- 判例：第一波={WAVE_IDS["第一波5%"]}；第二波={WAVE_IDS["第二波30%"]}；第三波={WAVE_IDS["第三波100%"]}；暂缓={WAVE_IDS["暂缓发布"]}。
- 门槛：通过{TOTAL_PASS}、未通过{TOTAL_FAIL}，合计{GATE_EVALUATIONS}；通过门槛数分布为6项{PASS_COUNT_DIST[6]}条、5项{PASS_COUNT_DIST[5]}条、4项{PASS_COUNT_DIST[4]}条、3项{PASS_COUNT_DIST[3]}条。
- 证据：{EVIDENCE_VALID_TOTAL}/{EVIDENCE_REQ_TOTAL}；测试：{TEST_PASS_TOTAL}/{TEST_CASE_TOTAL}；变更字段：{CHANGE_FIELDS_TOTAL}/{CHANGE_FIELDS_CAPACITY}；西语严重不一致{ES_MISMATCH_TOTAL}处。
- 流量：总日均{TOTAL_VOL}，准入{ADMITTED_VOL}，暂缓{BLOCKED_VOL}；首日触达{TOTAL_FIRST_EXPOSURE}，覆盖率{pct6(D(TOTAL_FIRST_EXPOSURE)/D(ADMITTED_VOL))}。
- 渠道：持续{CHANNEL_CATEGORY_CNT["持续生效"]}、新增{CHANNEL_CATEGORY_CNT["新增生效"]}、移除{CHANNEL_CATEGORY_CNT["计划移除"]}、不覆盖{CHANNEL_CATEGORY_CNT["不覆盖"]}；目标{CHANNEL_TARGET_TOTAL}=有效{CHANNEL_EFFECTIVE_TOTAL}+暂缓{CHANNEL_DEFERRED_TOTAL}；预计生效{CHANNEL_FINAL_LIVE_TOTAL}=当前{CHANNEL_CURRENT_TOTAL}+准入新增{CHANNEL_ADMITTED_ADDITION_TOTAL}-准入移除{CHANNEL_ADMITTED_REMOVAL_TOTAL}。
- 变更：新增{CHANGE_CNT["新增"]}、修订{CHANGE_CNT["修订"]}、废止{CHANGE_CNT["废止"]}；回滚包{ROLLBACK_READY_CNT}、演练{ROLLBACK_DRILL_CNT}、双通过{ROLLBACK_BOTH_CNT}。
- 金额：本题无资金结算字段；金额勾稽差按空集为0。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_发布任务书与准入规则.xlsx、附件02_知识条目发布清单.xlsx、附件03_质量证据与测试台账.xlsx、附件04_渠道现状与灰度矩阵.xlsx、附件05_变更日志与回滚台账.xlsx
- deliverables/：月度客服知识版本发布报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"version":VERSION,"freeze_datetime":"2026-11-20 18:00","wave1_start":WAVE1_START.isoformat(),"observation_close":OBS_CLOSE.isoformat(),
 "entry_summary":{e["id"]:dict(title=e["title"],change_type=e["change_type"],impact=e["impact"],daily_volume=e["daily_volume"],gates=e["gates"],failed_gates=e["failed_gates"],pass_count=e["pass_count"],admission=e["admission"],risk_score=e["risk_score"],wave=e["wave"],wave_rate=float(e["wave_rate"]),first_exposure=e["first_exposure"],action=e["action"],target_channels=sorted(e["target"]),current_channels=sorted(e["current"]),wave_start=e["wave_start"].isoformat() if e["wave_start"] else None,obs_due=e["obs_due"].isoformat() if e["obs_due"] else None) for e in ENTRIES},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "monetary_scope":"本题无资金结算字段；金额勾稽差按空集为0",
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"rounding":"Decimal+ROUND_HALF_UP","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","admitted":ADMITTED_TOTAL,"blocked":BLOCKED_TOTAL,"gate_pass_total":TOTAL_PASS,"first_exposure_total":TOTAL_FIRST_EXPOSURE,"channel_effective_total":CHANNEL_EFFECTIVE_TOTAL,"channel_deferred_total":CHANNEL_DEFERRED_TOTAL},ensure_ascii=False))
